import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { odsToXlsx } from "../src/ods";
import { copyDrawings } from "../src/ods-drawings";
import { saveOds } from "../src/ods-write";
import type { Shift } from "../src/refs";
import { shiftStructure } from "../src/structure";
import { setHidden } from "../src/styles";
import { readWorkbook } from "../src/xlsx";
import type { Sheet } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const copy = (bytes: Uint8Array) => odsToXlsx(bytes, parseXml);
const read = async (ods: Uint8Array) => readWorkbook(await copy(ods), parseXml);
const first = async (ods: Uint8Array): Promise<Sheet> => (await read(ods)).sheets[0]!;
const content = async (bytes: Uint8Array) => (await JSZip.loadAsync(bytes)).file("content.xml")!.async("string");
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"';
const STYLES = '<style:style style:name="r1" style:family="table-row"><style:table-row-properties style:row-height="0.5in" style:use-optimal-row-height="false"/></style:style><style:style style:name="c1" style:family="table-column"><style:table-column-properties style:column-width="2in"/></style:style><style:style style:name="red" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff0000"/></style:style>';
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));

async function ods(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${STYLES}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`);
	zip.file("Pictures/a.png", PNG);
	zip.file("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}
const num = (v: number, more = "", inside = "") => `<table:table-cell office:value-type="float" office:value="${v}"${more}><text:p>${v}</text:p>${inside}</table:table-cell>`;
const row = (cells: string, more = "") => `<table:table-row${more}>${cells}</table:table-row>`;
const table = (inside: string, cols = "<table:table-column/>") => `<table:table table:name="S">${cols}${inside}</table:table>`;
const hide = async (f: Uint8Array, axis: "row" | "col", lines: number[], hidden: boolean) => saveOds(f, await setHidden(await copy(f), "S", axis, lines, hidden, parseXml, serialize), parseXml, serialize);
const shift = async (f: Uint8Array, s: Omit<Shift, "sheet">) => {
	const all = { sheet: "S", ...s } as Shift;
	return saveOds(f, await shiftStructure(await copy(f), all, parseXml, serialize), parseXml, serialize, all);
};

test("hiding a row with a height of its own hides it, and showing it brings the height back", async () => {
	const file = await ods(table(row(num(1)) + row(num(2), ' table:style-name="r1"') + row(num(3))));
	const hidden = await hide(file, "row", [2], true), s = await first(hidden);
	assert.deepEqual([[...s.hiddenRows ?? []], [...s.heights ?? []]], [[2], []]);
	assert.match(await content(hidden), /<table:table-row table:style-name="r1" table:visibility="collapse">/);
	const shown = await first(await hide(hidden, "row", [2], false));
	assert.deepEqual([[...shown.hiddenRows ?? []], [...shown.heights ?? []]], [[], [[2, 48]]]);
	const three = await first(await hide(await hide(file, "row", [1, 2, 3], true), "row", [1, 2, 3], false));
	assert.deepEqual([...three.heights ?? []], [[2, 48]]);
});

test("hiding and showing a column keeps its width", async () => {
	const file = await ods(table(row(num(1) + num(2) + num(3)), '<table:table-column table:style-name="c1" table:number-columns-repeated="3"/>')), was = [...(await first(file)).widths!];
	const hidden = await hide(file, "col", [2], true);
	assert.deepEqual([...(await first(hidden)).hiddenCols!], [2]);
	const shown = await hide(hidden, "col", [2], false);
	assert.deepEqual([...(await first(shown)).widths!].sort(([a], [b]) => a - b), was);
	assert.doesNotMatch(await content(shown), /ingot-co|visibility/);
});

test("deleting the row or column a picture is in moves it to the next, keeping it", async () => {
	const pic = '<draw:frame draw:name="P" svg:width="1in" svg:height="1in" svg:x="0.1in" svg:y="0.1in" table:end-cell-address="S.B5" table:end-x="0.1in" table:end-y="0.1in"><draw:image xlink:href="Pictures/a.png"/></draw:frame>';
	const file = await ods(table(row(num(1) + num(2) + num(3)) + row(num(4) + num(5, "", pic) + num(6)) + row(num(7) + num(8) + num(9)), '<table:table-column table:number-columns-repeated="3"/>'));
	const at = async (f: Uint8Array) => (await copyDrawings(await JSZip.loadAsync(await copy(f)), parseXml))[0]!.map((d) => [d.col, d.row, d.width, d.height]);
	assert.deepEqual(await at(file), [[2, 2, 96, 96]]);
	assert.deepEqual(await at(await shift(file, { axis: "row", at: 2, count: -1 })), [[2, 2, 96, 96]]);
	assert.deepEqual(await at(await shift(file, { axis: "row", at: 2, count: -2 })), [[2, 1, 96, 96]]);
	assert.deepEqual(await at(await shift(file, { axis: "col", at: 2, count: -1 })), [[2, 2, 96, 96]]);
	assert.deepEqual(await at(await shift(file, { axis: "col", at: 2, count: -2 })), [[1, 2, 96, 96]]);
	const saved = await shift(file, { axis: "row", at: 2, count: -1 });
	assert.match(await content(saved), /office:value="8"[^>]*><text:p>8<\/text:p><draw:frame[^>]*end-cell-address="S\.B4"/);
});

test("deleting the first row of a rule's or check's cells leaves the others asking the same", async () => {
	const checked = (a: number, b: number) => row(num(a, ' table:content-validation-name="v"') + num(b));
	const file = await ods('<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-decimal-number() and cell-content()&lt;[.B2]" table:base-cell-address="S.A2"/></table:content-validations>'
		+ table(row(num(0) + num(0)) + checked(1, 2) + checked(1, 3) + checked(1, 4)
			+ '<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.A2:S.A4"><calcext:condition calcext:apply-style-name="Default" calcext:value="formula-is([.B2]&gt;[.$B$4])" calcext:base-cell-address="S.A2"/></calcext:conditional-format></calcext:conditional-formats>'));
	for (const [s, formula, cells] of [[{ axis: "row", at: 2, count: -1 }, "B2", 3], [{ axis: "row", at: 1, count: -2 }, "B1", 2], [{ axis: "row", at: 3, count: -1 }, "B2", 3]] as const) {
		const sheet = await first(await shift(file, s)), r = sheet.validations![0]!;
		assert.equal(r.formula1, formula);
		assert.equal(sheet.conditions![0]!.rules[0]!.formulas[0], `${formula}>$B$${4 + s.count}`);
		assert.equal(sheet.conditions![0]!.ranges[0]!.r2, cells);
	}
	assert.doesNotMatch(await content(await shift(file, { axis: "row", at: 2, count: -1 })), /#REF!/);
});

test("rows and columns typed past the last don't join its group or the ones printed on every page", async () => {
	const type = async (f: Uint8Array, ref: string) => content(await saveOds(f, await applyEdits(await copy(f), [{ sheet: "S", ref, value: 5 }], parseXml, serialize), parseXml, serialize));
	const header = await type(await ods(table(`<table:table-header-rows>${row(num(1))}</table:table-header-rows>`)), "A2");
	assert.match(header, /<\/table:table-row><\/table:table-header-rows><table:table-row>.*office:value="5"/);
	const grouped = await ods(table(`${row(num(1))}<table:table-row-group><table:table-row-group>${row(num(2))}</table:table-row-group>${row(num(3))}</table:table-row-group>`));
	assert.match(await type(grouped, "A6"), /<\/table:table-row-group><table:table-row table:number-rows-repeated="2">.*office:value="5"/);
	const nested = await ods(table(`${row(num(1))}<table:table-row-group><table:table-row-group>${row(num(2))}</table:table-row-group></table:table-row-group>`));
	assert.match(await type(nested, "A3"), /<\/table:table-row-group><\/table:table-row-group><table:table-row>/);
	const wide = await ods(table(row(num(1) + num(2)), '<table:table-column/><table:table-column-group><table:table-column/></table:table-column-group>'));
	const hidden = await content(await hide(wide, "col", [4], true));
	assert.match(hidden, /<\/table:table-column-group><table:table-column\/><table:table-column table:visibility="collapse"\/>/);
});

test("an inserted column leaves its neighbours' widths, when one element covers the rest of the sheet", async () => {
	const file = await ods(table(row(num(1) + num(2)), '<table:table-column table:style-name="c1" table:number-columns-repeated="16384"/>'));
	assert.equal((await first(file)).defaultWidth, 192);
	for (const s of [{ axis: "col", at: 2, count: 1 }, { axis: "col", at: 3, count: -1 }] as const) {
		const saved = await shift(file, s), xml = await content(saved);
		assert.doesNotMatch(xml, /ingot-co/);
		assert.equal((await first(saved)).defaultWidth, 192);
		assert.ok([...xml.matchAll(/<table:table-column [^>]*>/g)].every((m) => m[0].includes('table:style-name="c1"')));
	}
	const corpus = new Uint8Array(readFileSync("tests/fixtures/libreoffice-cond.ods")), name = (await read(corpus)).sheets[0]!.name;
	const s: Shift = { sheet: name, axis: "col", at: 2, count: 1 };
	assert.doesNotMatch(await content(await saveOds(corpus, await shiftStructure(await copy(corpus), s, parseXml, serialize), parseXml, serialize, s)), /ingot-co/);
});

test("inserted rows and columns look like the ones before them, plain cells too, and stay inside a check", async () => {
	const check = ' table:content-validation-name="v"';
	const file = await ods('<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-whole-number() and cell-content()&gt;0" table:base-cell-address="S.A1"/></table:content-validations>'
		+ table(row(num(1, ` table:style-name="red"${check}`) + num(2, ' table:style-name="Default"') + num(3)) + row(num(4, check) + num(5) + num(6)), '<table:table-column/><table:table-column table:default-cell-style-name="red" table:number-columns-repeated="2"/>'));
	for (const s of [{ axis: "row", at: 2, count: 2 }, { axis: "col", at: 2, count: 1 }, { axis: "col", at: 3, count: 1 }] as const) {
		const all: Shift = { sheet: "S", ...s }, edited = await shiftStructure(await copy(file), all, parseXml, serialize), saved = await saveOds(file, edited, parseXml, serialize, all);
		const a = await readWorkbook(edited, parseXml), b = await read(saved);
		for (let r = 1; r <= 4; r++) for (const c of "ABCD") {
			const fill = (wb: typeof a) => { const sh = wb.sheets[0]!; return wb.styles?.[sh.cells.get(`${c}${r}`)?.style ?? sh.blank?.get(`${c}${r}`) ?? 0]?.fill ?? null; };
			assert.equal(fill(b), fill(a), `${s.axis} ${s.at} ${c}${r}`);
		}
	}
	const saved = await shift(file, { axis: "row", at: 2, count: 2 });
	assert.deepEqual((await first(saved)).validations!.map((v) => v.ranges), [[{ r1: 1, c1: 1, r2: 4, c2: 1 }]]);
});

test("an array formula in one cell, and one whose results grew, say how many cells they fill", async () => {
	const file = await ods(table(row(num(1) + num(2) + num(3))));
	const array = async (from: Uint8Array, ref: string, spill: string, values: string) => {
		const zip = await JSZip.loadAsync(await copy(from)), p = "xl/worksheets/sheet1.xml", xml = await zip.file(p)!.async("string");
		zip.file(p, xml.replace("</sheetData>", `<row r="5"><c r="${ref}"><f t="array" ref="${spill}">SUM(A1:C1*2)</f><v>12</v></c>${values}</row></sheetData>`));
		return content(await saveOds(from, await zip.generateAsync({ type: "uint8array" }), parseXml, serialize));
	};
	assert.match(await array(file, "A5", "A5", ""), /table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="1"/);
	assert.match(await array(file, "A5", "A5:B5", '<c r="B5"><v>1</v></c>'), /table:number-matrix-columns-spanned="2" table:number-matrix-rows-spanned="1"/);
});
