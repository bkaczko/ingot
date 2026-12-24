import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { convertXlsx } from "../src/chart-convert/index";
import { DrawingError, deleteDrawing, orderDrawing, placeDrawing } from "../src/drawings";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const DRAWING = "xl/drawings/drawing1.xml", chart = { sheet: "Budget", chart: "xl/charts/chart1.xml" };
const E = 9525;
const xfrm = (tag: string, x: number, y: number, w: number, h: number, more = "", attrs = "") => `<${tag}${attrs} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:off x="${x}" y="${y}"/><a:ext cx="${w}" cy="${h}"/>${more}</${tag}>`;

/** The budget's chart in a group 640 by 400 pixels at C3 (128, 40) whose own coordinates are half the size: the chart at
 *  the left, 320 by 400, and a box at the right. `inner`: the chart in a group of its own inside it. */
async function book(opts: { inner?: boolean; turned?: boolean; alone?: boolean } = {}): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const xml = await zip.file(DRAWING)!.async("string");
	const frame = /<graphicFrame>[\s\S]*<\/graphicFrame>/.exec(xml)![0].replace(/<xfrm\s*\/>|<xfrm>[\s\S]*?<\/xfrm>/, opts.inner ? xfrm("xfrm", 10, 10, 160, 200) : xfrm("xfrm", 0, 0, 160 * E, 200 * E));
	const group = (id: number, x: string, body: string) => `<grpSp><nvGrpSpPr><cNvPr id="${id}" name="Group ${id}"/><cNvGrpSpPr/></nvGrpSpPr><grpSpPr>${x}</grpSpPr>${body}</grpSp>`;
	const space = (x: number, y: number, w: number, h: number) => `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${w}" cy="${h}"/>`;
	const part = opts.inner ? group(8, xfrm("a:xfrm", 0, 0, 160 * E, 200 * E, space(10, 10, 160, 200)), frame) : frame;
	const box = opts.alone ? "" : `<sp><nvSpPr><cNvPr id="3" name="Box"/><cNvSpPr/></nvSpPr><spPr>${xfrm("a:xfrm", 240 * E, 0, 80 * E, 200 * E)}</spPr></sp>`;
	const corner = (tag: string, col: number, row: number) => `<${tag}><col>${col}</col><colOff>0</colOff><row>${row}</row><rowOff>0</rowOff></${tag}>`;
	const anchor = `<oneCellAnchor>${corner("from", 2, 2)}<ext cx="${640 * E}" cy="${400 * E}"/>${group(7, xfrm("a:xfrm", 128 * E, 40 * E, 640 * E, 400 * E, space(0, 0, 320 * E, 200 * E), opts.turned ? ' rot="5400000"' : ""), part + box)}<clientData/></oneCellAnchor>`;
	zip.file(DRAWING, xml.replace(/<(oneCellAnchor|twoCellAnchor)[\s\S]*<\/\1>/, anchor));
	return zip.generateAsync({ type: "uint8array" });
}

const drawn = async (b: Uint8Array) => { const c = (await convertXlsx(b)).charts[0]!; return { at: [c.from!.col, c.from!.row, Math.round(c.from!.x), Math.round(c.from!.y)], w: c.width, h: c.height }; };
/** Where the box is on the sheet, in pixels from the group's cell (C3): it never moves. */
const boxAt = async (b: Uint8Array) => {
	const doc = parseXml(await (await JSZip.loadAsync(b)).file(DRAWING)!.async("string"));
	const el = (p: Element | Document, n: string) => p.getElementsByTagNameNS("*", n)[0]!;
	const g = el(doc, "grpSpPr"), anc = el(doc, "oneCellAnchor"), num = (e: Element, a: string) => Number(e.getAttribute(a));
	const s = Array.from(doc.getElementsByTagNameNS("*", "sp"))[0]!, k = num(el(anc, "ext"), "cx") / num(el(g, "chExt"), "cx"), off = el(el(s, "spPr"), "off");
	const cell = (n: string) => Number(el(anc, n).textContent);
	return Math.round((num(off, "x") - num(el(g, "chOff"), "x")) * k / E + (await colLeft(b, cell("col"))) + cell("colOff") / E);
};
const colLeft = async (b: Uint8Array, col: number) => { const { sheetGrid } = await import("../src/pictures"); const g = sheetGrid(await (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string")); let x = 0; for (let c = 1; c <= col; c++) x += g.col(c); return x; };

test("a chart in a group is drawn in its own part of it", async () => {
	assert.deepEqual(await drawn(await book()), { at: [3, 3, 0, 0], w: 320, h: 400 });
	assert.deepEqual(await drawn(await book({ inner: true })), { at: [3, 3, 0, 0], w: 320, h: 400 });
});

for (const inner of [false, true]) test(`a chart in a group${inner ? " in a group" : ""} moves and resizes alone`, async () => {
	const b = await book({ inner }), was = await boxAt(b);
	// Down and wider, within what the group covers across: only the group's bottom follows.
	const down = await placeDrawing(b, chart, { dx: 0, dy: 40, dw: 60, dh: 0 }, parseXml, serialize);
	const d = await drawn(down);
	assert.deepEqual([d.w, d.h], [380, 400]);
	assert.deepEqual(d.at.slice(0, 3), [3, 3 + 40 / 20, 0]);
	assert.equal(await boxAt(down), was);
	// To the left, past the group's edge, which goes along; and back.
	const left = await placeDrawing(b, chart, { dx: -50, dy: 0, dw: 0, dh: 0 }, parseXml, serialize);
	assert.equal(await boxAt(left), was);
	assert.equal((await drawn(left)).w, 320);
	assert.equal((await drawn(left)).at[0], 2);
	const back = await placeDrawing(left, chart, { dx: 50, dy: 0, dw: 0, dh: 0 }, parseXml, serialize);
	assert.deepEqual(await drawn(back), await drawn(b));
	assert.equal(await boxAt(back), was);
});

test("a chart deleted from its group leaves the other shapes where they are; the last one takes the group", async () => {
	const b = await book(), gone = await deleteDrawing(b, chart, parseXml, serialize);
	const zip = await JSZip.loadAsync(gone), xml = await zip.file(DRAWING)!.async("string");
	assert.doesNotMatch(xml, /graphicFrame/);
	assert.match(xml, /name="Box"/);
	assert.equal(zip.file("xl/charts/chart1.xml"), null);
	assert.equal(await boxAt(gone), await boxAt(b));
	for (const inner of [false, true]) assert.equal((await JSZip.loadAsync(await deleteDrawing(await book({ alone: true, inner }), chart, parseXml, serialize))).file(DRAWING), null);
});

test("a chart comes to the front of its group, and one in a turned group is moved in Excel", async () => {
	const xml = await (await JSZip.loadAsync(await orderDrawing(await book(), chart, "front", parseXml, serialize))).file(DRAWING)!.async("string");
	assert.ok(xml.indexOf('name="Box"') < xml.indexOf("graphicFrame"));
	await assert.rejects(placeDrawing(await book({ turned: true }), chart, { dx: 5, dy: 0, dw: 0, dh: 0 }, parseXml, serialize), DrawingError);
});
