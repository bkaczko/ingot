import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { shiftStructure, StructureError } from "../src/structure";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { shiftSqref } from "../src/refs";
import { rowsXml, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = () => new Uint8Array(readFileSync("tests/fixtures/shift-cells.xlsx"));

/** Formulas in E, conditional formats' ranges, column B's values and the two boxes' anchors (from col.row, to col.row). */
async function facts(bytes: Uint8Array, i: number): Promise<string[]> {
	const z = await JSZip.loadAsync(bytes);
	const x = await z.file(`xl/worksheets/sheet${i}.xml`)!.async("string");
	const d = await z.file(`xl/drawings/drawing${i}.xml`)!.async("string");
	return [
		[...x.matchAll(/<c r="(E\d+)"[^>]*><f>([^<]*)<\/f>/g)].map((m) => `${m[1]}=${m[2]}`).join(" "),
		[...x.matchAll(/<conditionalFormatting sqref="([^"]*)"/g)].map((m) => m[1]).join(" | "),
		[...x.matchAll(/<c r="(B\d+)"[^>]*>(?:<f>[^<]*<\/f>)?<v>([^<]*)<\/v>/g)].map((m) => `${m[1]}=${m[2]}`).join(" "),
		[...d.matchAll(/<xdr:from><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)<\/xdr:row>[\s\S]*?<xdr:to><xdr:col>(\d+)<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>(\d+)/g)].map((m) => m.slice(1).join(".")).join(" "),
	];
}

test("insert and delete cells that shift, as Excel for the web does (its own results)", async () => {
	const ins = await shiftStructure(fixture(), { sheet: "Ins", axis: "row", at: 5, count: 1, band: [2, 2] }, parseXml, serialize);
	assert.deepEqual(await facts(ins, 1), [
		"E1=B8 E2=A7 E3=SUM(B1:B11) E4=SUM(A1:C10) E5=SUM(B7:B11) E6=B6 E7=SUM(B2:B3) E8=SUM(A5:B6) E9=SUM(B:B) E10=SUM(5:5)",
		"A1:C4 A5:A10 C5:C10 B5:B11 | B1:B11",
		"B1=1 B2=2 B3=3 B4=4 B6=5 B7=6 B8=7 B9=8 B10=9 B11=10",
		"1.7.2.9 6.6.7.8"]);
	const del = await shiftStructure(fixture(), { sheet: "Del", axis: "row", at: 5, count: -1, band: [2, 2] }, parseXml, serialize);
	assert.deepEqual(await facts(del, 2), [
		"E1=B6 E2=A7 E3=SUM(B1:B9) E4=SUM(A1:C10) E5=SUM(B5:B9) E6=#REF! E7=SUM(B2:B3) E8=SUM(A5:B6) E9=SUM(B:B) E10=SUM(5:5)",
		"A1:C4 A5:A10 C5:C10 B5:B9 | B1:B9",
		"B1=1 B2=2 B3=3 B4=4 B5=6 B6=7 B7=8 B8=9 B9=10",
		"1.5.2.7 6.6.7.8"]);
	// The other sheet is untouched by each.
	assert.deepEqual((await facts(ins, 2))[2], "B1=1 B2=2 B3=3 B4=4 B5=5 B6=6 B7=7 B8=8 B9=9 B10=10");
});

test("cells shift right and left within their rows, and what Excel can't split is refused", async () => {
	const right = await shiftStructure(fixture(), { sheet: "Ins", axis: "col", at: 2, count: 2, band: [3, 4] }, parseXml, serialize);
	const s = (await readWorkbook(right, parseXml)).sheets[0]!;
	const row = (r: number) => ["A", "B", "C", "D", "E", "F", "G"].map((c) => s.cells.get(`${c}${r}`)?.value ?? null);
	assert.deepEqual(row(2), [102, 2, 202, null, null, null, null]);
	assert.equal(s.cells.get("E2")?.formula, "A7");
	assert.deepEqual(row(3).slice(0, 5), [103, null, null, 3, 203]);
	assert.deepEqual(row(4).slice(0, 4), [104, null, null, 4]);
	// Row 3's formula moved two columns right with its cell; its range reaches outside the band, so stays.
	assert.equal(s.cells.get("G3")?.formula, "SUM(B1:B10)");
	assert.deepEqual(shiftSqref("A1:C10", { axis: "col", at: 2, count: 2, band: [3, 4] }), "A1:A10 B1:C2 B5:C10 B3:E4");
	const merged = await applyEdits(fixture(), [], parseXml, serialize);
	const z = await JSZip.loadAsync(merged);
	z.file("xl/worksheets/sheet1.xml", (await z.file("xl/worksheets/sheet1.xml")!.async("string")).replace("<conditionalFormatting", '<mergeCells count="1"><mergeCell ref="A6:B6"/></mergeCells><conditionalFormatting'));
	const withMerge = await z.generateAsync({ type: "uint8array" });
	await assert.rejects(shiftStructure(withMerge, { sheet: "Ins", axis: "row", at: 5, count: 1, band: [2, 2] }, parseXml, serialize), (e: Error) => e instanceof StructureError && /merged cells at A6:B6/.test(e.message));
	// Outside the band, or wholly inside it, a merge is fine.
	await shiftStructure(withMerge, { sheet: "Ins", axis: "row", at: 5, count: 1, band: [3, 3] }, parseXml, serialize);
	const moved = await shiftStructure(withMerge, { sheet: "Ins", axis: "row", at: 5, count: 1, band: [1, 2] }, parseXml, serialize);
	assert.match(await (await JSZip.loadAsync(moved)).file("xl/worksheets/sheet1.xml")!.async("string"), /<mergeCell ref="A7:B7"\/>/);
});

test("a range below deleted cells keeps all of its moved part", async () => {
	const { shiftSqref } = await import("../src/refs");
	const del = { axis: "row" as const, at: 5, count: -2, band: [2, 2] as [number, number] };
	assert.equal(shiftSqref("A8:C10", del), "A8:A10 C8:C10 B6:B8");
	assert.equal(shiftSqref("A6:C10", del), "A6:A10 C6:C10 B5:B8");
	assert.equal(shiftSqref("A1:C10", del), "A1:C4 A5:A10 C5:C10 B5:B8");
});

test("cells shifting across a whole table add or delete table rows or columns, as Excel does", async () => {
	const book = () => new Uint8Array(readFileSync("tests/fixtures/shift-table.xlsx"));
	const look = async (bytes: Uint8Array) => {
		const z = await JSZip.loadAsync(bytes);
		const t = await z.file("xl/tables/table1.xml")!.async("string");
		const x = await z.file("xl/worksheets/sheet1.xml")!.async("string");
		return [/ ref="([^"]+)"/.exec(t)![1], [...x.matchAll(/<c r="([A-Z]+\d+)"[^>]*><f>([^<]*)<\/f>/g)].map((m) => `${m[1]}=${m[2]}`).join(" "), [...x.matchAll(/<c r="(E\d+)"/g)].map((m) => m[1]).join(" ")];
	};
	const shift = (at: number, count: number, band: [number, number]) => shiftStructure(book(), { sheet: "Data", axis: "row", at, count, band }, parseXml, serialize);
	assert.deepEqual(await look(await shift(3, 1, [1, 3])), ["A1:C7", "B9=SUM(B2:B7) C9=SUM(Sales[Price])", "E1 E2 E3 E4 E5 E6"]);
	assert.deepEqual(await look(await shift(3, -1, [1, 3])), ["A1:C5", "B7=SUM(B2:B5) C7=SUM(Sales[Price])", "E1 E2 E3 E4 E5 E6"]);
	await assert.rejects(shift(3, 1, [2, 3]), StructureError);
	// Wider than the table: Excel greys it out.
	await assert.rejects(shift(3, 1, [1, 5]), StructureError);
	await assert.rejects(shift(1, -1, [1, 3]), /header row/);
	// Down its height, a table column goes, and a formula that read it by name shows #REF!, as in Excel.
	const cols = await shiftStructure(book(), { sheet: "Data", axis: "col", at: 3, count: -1, band: [1, 6] }, parseXml, serialize);
	assert.deepEqual((await look(cols)).slice(0, 2), ["A1:B6", "B8=SUM(B2:B6) C8=SUM(#REF!)"]);
});

test("shifting a spilled array's formula away empties its results outside the cells that shift, as in Excel", async () => {
	const z = await JSZip.loadAsync(readFileSync("tests/fixtures/shift-cells.xlsx"));
	const p = "xl/worksheets/sheet1.xml";
	z.file(p, (await z.file(p)!.async("string")).replace('<c r="B5"><v>5</v></c>', '<c r="B5" cm="1"><f t="array" ref="B5:C6">SEQUENCE(2,2)</f><v>1</v></c>'));
	const out = await shiftStructure(await z.generateAsync({ type: "uint8array" }), { sheet: "Ins", axis: "row", at: 5, count: -1, band: [2, 2] }, parseXml, serialize);
	const y = await (await JSZip.loadAsync(out)).file(p)!.async("string");
	const cells = Object.fromEntries([...y.matchAll(/<c r="([BC][4-7])"[^>]*?(?:\/>|>(.*?)<\/c>)/g)].map((m) => [m[1], m[2] ?? ""]));
	assert.equal(cells.C5, "");
	assert.equal(cells.C6, "");
});

test("cells shifting sideways in rows under a filter leave what it filters alone", async () => {
	const book = await smallBook({ S: `${rowsXml({ 1: { A: "Name", B: "City", C: "Qty" }, 2: { A: "x", B: "Rome", C: 1 }, 20: { A: "p", B: "q", C: "r" } })}<autoFilter ref="A1:C2"><filterColumn colId="1"><filters><filter val="Rome"/></filters></filterColumn></autoFilter>` });
	const filter = async (at: number, count: number, band: [number, number]) => /<autoFilter.*<\/autoFilter>/.exec(await (await JSZip.loadAsync(await shiftStructure(book, { sheet: "S", axis: "col", at, count, band }, parseXml, serialize))).file("xl/worksheets/sheet1.xml")!.async("string"))?.[0];
	const same = '<autoFilter ref="A1:C2"><filterColumn colId="1"><filters><filter val="Rome"/></filters></filterColumn></autoFilter>';
	for (const [at, count] of [[2, -1], [1, -1], [2, 2], [3, 2]] as const) assert.equal(await filter(at, count, [20, 20]), same);
	// In its own rows it moves whole.
	assert.equal(await filter(1, 1, [1, 2]), same.replace("A1:C2", "B1:D2"));
});
