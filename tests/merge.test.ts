import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { MergeError, setMerge } from "../src/merge";
import { readWorkbook } from "../src/xlsx";
import { chain, rowsXml, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const budget = () => new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));

test("merging keeps the top-left cell's contents, empties the others and absorbs merges inside", async () => {
	const first = await setMerge(budget(), "Budget", { r1: 1, c1: 2, r2: 1, c2: 3 }, true, parseXml, serialize); // B1:C1
	assert.deepEqual(first.cleared, ["C1"]);
	let wb = await readWorkbook(first.bytes, parseXml);
	let s = wb.sheets[0]!;
	assert.deepEqual(s.merges, [{ r1: 1, c1: 2, r2: 1, c2: 3 }]);
	assert.equal(s.cells.get("B1")?.value, "Jan");
	assert.equal(s.cells.get("C1")?.value ?? null, null);
	// A bigger merge around it takes it in.
	const second = await setMerge(first.bytes, "Budget", { r1: 1, c1: 1, r2: 2, c2: 3 }, true, parseXml, serialize);
	s = (await readWorkbook(second.bytes, parseXml)).sheets[0]!;
	assert.deepEqual(s.merges, [{ r1: 1, c1: 1, r2: 2, c2: 3 }]);
	assert.equal(s.cells.get("A1")?.value, "Category");
	const xml = await (await JSZip.loadAsync(second.bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(xml, /<mergeCells count="1"><mergeCell ref="A1:C2"\/><\/mergeCells>/);
	// Cutting through it, or merging one cell, is refused.
	await assert.rejects(setMerge(second.bytes, "Budget", { r1: 2, c1: 2, r2: 3, c2: 3 }, true, parseXml, serialize), /cut through the merged cells A1:C2/);
	await assert.rejects(setMerge(budget(), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, true, parseXml, serialize), MergeError);
	// Unmerging takes the merge away; the emptied cells stay empty.
	const un = await setMerge(second.bytes, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, false, parseXml, serialize);
	wb = await readWorkbook(un.bytes, parseXml);
	assert.equal(wb.sheets[0]!.merges, undefined);
	assert.doesNotMatch(await (await JSZip.loadAsync(un.bytes)).file("xl/worksheets/sheet1.xml")!.async("string"), /mergeCells/);
	await assert.rejects(setMerge(un.bytes, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, false, parseXml, serialize), /no merged cells/);
});

test("cells in a table or an array formula aren't merged, as in Excel", async () => {
	const zip = await JSZip.loadAsync(budget());
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	zip.file("xl/worksheets/sheet1.xml", sheet.replace(/<c r="E2"([^>]*)>.*?<\/c>/, '<c r="E2"$1><f t="array" ref="E2:E3">B2:B3*2</f><v>0</v></c>'));
	const arr = await zip.generateAsync({ type: "uint8array" });
	await assert.rejects(setMerge(arr, "Budget", { r1: 3, c1: 4, r2: 3, c2: 5 }, true, parseXml, serialize), /array formula/);
});

test("merging over a formula drops the calculation chain, which names its cell", async () => {
	const book = await smallBook({ A: rowsXml({ 1: { A: 1, B: ["2+0", 2] }, 2: { A: 1, B: 2 } }) }, chain('<c r="B1" i="1"/>'));
	const merged = async (row: number) => JSZip.loadAsync((await setMerge(book, "A", { r1: row, c1: 1, r2: row, c2: 2 }, true, parseXml, serialize)).bytes);
	const zip = await merged(1);
	assert.equal(zip.file("xl/calcChain.xml"), null);
	assert.doesNotMatch((await zip.file("[Content_Types].xml")!.async("string")) + (await zip.file("xl/_rels/workbook.xml.rels")!.async("string")), /calcChain/);
	assert.ok((await merged(2)).file("xl/calcChain.xml"), "no formula went, so it stays");
});
