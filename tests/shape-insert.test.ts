import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { deleteDrawing, orderDrawing, placeDrawing } from "../src/drawings";
import { readPictures } from "../src/pictures";
import { SHAPES, insertShape, shapeColors } from "../src/shape-insert";
import type { NewShape, ShapeKind } from "../src/shape-insert";
import { rowsXml, smallBook } from "./small-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)?.async("string") ?? "";
const DRAWING = "xl/drawings/drawing1.xml";
const target = (index: number) => ({ sheet: "S", drawing: DRAWING, index });

const book = () => smallBook({ S: rowsXml({ 1: { A: 1 } }), T: "<sheetData/>" });
const add = (b: Uint8Array, kind: ShapeKind, more: Partial<NewShape> = {}, row = 3, col = 2) => insertShape(b, "S", { row, col }, { kind, text: "", ...shapeColors(kind), ...more }, parseXml, serialize);
const svg = (p: { data: Uint8Array }) => new TextDecoder().decode(p.data);

test("a text box is written as Excel writes one, and drawn at its cell with its text", async () => {
	const b = await add(await book(), "textBox", { text: "Fish & chips\n\n<b>two</b>", fill: "#ffff00", outline: null });
	const xml = await part(b, DRAWING);
	assert.match(xml, /<xdr:twoCellAnchor[^>]*><xdr:from><xdr:col>1<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>2<\/xdr:row>/);
	assert.match(xml, /<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="TextBox 1"\/><xdr:cNvSpPr txBox="1"\/><\/xdr:nvSpPr>/);
	assert.match(xml, /<a:prstGeom prst="rect"><a:avLst\/><\/a:prstGeom><a:solidFill><a:srgbClr val="FFFF00"\/><\/a:solidFill><a:ln w="9525"><a:noFill\/><\/a:ln><\/xdr:spPr><xdr:style>/);
	assert.match(xml, /<a:t>Fish &amp; chips<\/a:t>/);
	assert.match(xml, /<a:p><a:endParaRPr lang="en-US" sz="1100">/);
	assert.match(xml, /<xdr:clientData\/><\/xdr:twoCellAnchor>/);
	// Listed as a sheet's first drawing is.
	assert.match(await part(b, "xl/worksheets/sheet1.xml"), /<drawing [^>]*r:id="rId\d+"\/>/);
	assert.match(await part(b, "[Content_Types].xml"), /drawing1\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.drawing\+xml"/);
	assert.equal(await part(b, "xl/drawings/_rels/drawing1.xml.rels"), "");
	const [p] = await readPictures(b, parseXml);
	assert.deepEqual([p!.sheet, p!.from.col, p!.from.row, p!.width, p!.name], ["S", 2, 3, 240, "TextBox 1"]);
	assert.match(svg(p!), /fill="#ffff00"/);
	assert.match(svg(p!), /Fish &amp; .*&lt;b&gt;two/s);
});

test("each shape is drawn, with an id and name of its own", async () => {
	let b = await book();
	for (const [i, s] of SHAPES.entries()) b = await add(b, s.kind, { text: "Hi" }, 1 + i * 8);
	const pics = await readPictures(b, parseXml);
	assert.deepEqual(pics.map((p) => p.name), ["TextBox 1", "Rectangle 2", "Rectangle: Rounded Corners 3", "Oval 4", "Straight Connector 5", "Straight Arrow Connector 6"]);
	const xml = await part(b, DRAWING);
	assert.deepEqual([...xml.matchAll(/prst="(\w+)"/g)].map((m) => m[1]), ["rect", "rect", "roundRect", "ellipse", "line", "straightConnector1"]);
	assert.equal((xml.match(/<xdr:cxnSp macro="">/g) ?? []).length, 2);
	assert.match(xml, /<a:tailEnd type="triangle"\/><\/a:ln>/);
	// Text reads on its fill: white on blue, black on the text box's white. A line has none.
	assert.match(svg(pics[1]!), /#ffffff/i);
	assert.doesNotMatch(svg(pics[4]!), /<text/);
	// The line and arrow are flat, with room round them for the arrowhead.
	assert.deepEqual(pics.slice(4).map((p) => [p.width, p.height, p.bleed]), [[192, 0, 8], [192, 0, 8]]);
	assert.match(svg(pics[5]!), /^<svg [^>]*width="208" height="16" viewBox="-8 -8 208 16".*M0,0L192,0.*marker-end/);
});

test("they're moved, resized, put behind and deleted like pictures; a line can slope and lie flat again", async () => {
	let b = await add(await add(await book(), "rect", { text: "One" }), "arrow", {}, 10);
	b = await placeDrawing(b, target(0), { dx: 64, dy: 20, dw: 100, dh: -16 }, parseXml, serialize);
	let [rect, arrow] = await readPictures(b, parseXml);
	assert.deepEqual([rect!.from.col, rect!.from.row, rect!.width, rect!.height], [3, 4, 292, 80]);
	assert.match(await part(b, DRAWING), /<a:off x="1219200" y="571500"\/><a:ext cx="2781300" cy="762000"\/>/);
	// Moved, a flat line stays flat.
	b = await placeDrawing(b, target(1), { dx: 10, dy: 5, dw: 0, dh: 0 }, parseXml, serialize);
	arrow = (await readPictures(b, parseXml))[1];
	assert.deepEqual([arrow!.width, arrow!.height], [192, 0]);
	b = await placeDrawing(b, target(1), { dx: 0, dy: 0, dw: 8, dh: 60 }, parseXml, serialize);
	arrow = (await readPictures(b, parseXml))[1];
	assert.deepEqual([arrow!.width, arrow!.height], [200, 60]);
	assert.match(await part(b, DRAWING), /<a:ext cx="1905000" cy="571500"\/>/);
	assert.match(svg(arrow!), /M0,0L200,60/);
	b = await placeDrawing(b, target(1), { dx: 0, dy: 0, dw: 0, dh: -60 }, parseXml, serialize);
	assert.equal((await readPictures(b, parseXml))[1]!.height, 0);
	const behind = await orderDrawing(b, target(1), "back", parseXml, serialize);
	assert.deepEqual((await readPictures(behind, parseXml)).map((p) => p.name), ["Straight Arrow Connector 2", "Rectangle 1"]);
	const left = await deleteDrawing(b, target(0), parseXml, serialize);
	assert.deepEqual((await readPictures(left, parseXml)).map((p) => p.name), ["Straight Arrow Connector 2"]);
	const none = await deleteDrawing(left, target(0), parseXml, serialize);
	assert.equal(await part(none, DRAWING), "");
	assert.doesNotMatch(await part(none, "xl/worksheets/sheet1.xml"), /<drawing/);
});

test("nothing to see, or a colour that isn't one, is refused; text is safe in the file", async () => {
	const b = await book();
	await assert.rejects(add(b, "textBox", { fill: null, outline: null }), /nothing to see/);
	await assert.rejects(add(b, "line", { outline: null }), /nothing to see/);
	await assert.rejects(add(b, "rect", { fill: `red"/>` }), /Pick a colour/);
	const odd = await add(b, "rect", { text: "a\u0001b\r\nc" });
	assert.match(await part(odd, DRAWING), /<a:t>ab<\/a:t>.*<a:t>c<\/a:t>/);
	// More text makes a taller box.
	const tall = (await readPictures(await add(b, "textBox", { text: Array(12).fill("line").join("\n") }), parseXml))[0]!;
	assert.ok(tall.height > 200);
});
