import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { setHidden } from "../src/styles";
import { odsToXlsx } from "../src/ods";
import { saveOds } from "../src/ods-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => readFileSync(`tests/fixtures/${name}`);
const sheetXml = async (data: Uint8Array) => (await JSZip.loadAsync(data)).file("xl/worksheets/sheet1.xml")!.async("string");

async function withSheet(edit: (xml: string) => string, wbEdit = (x: string) => x): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	zip.file("xl/worksheets/sheet1.xml", edit(await zip.file("xl/worksheets/sheet1.xml")!.async("string")));
	zip.file("xl/workbook.xml", wbEdit(await zip.file("xl/workbook.xml")!.async("string")));
	return zip.generateAsync({ type: "uint8array" });
}

test("merged cells, hidden rows, hidden columns and hidden sheets are read, by both readers", async () => {
	const data = await withSheet(
		(x) => x.replace(/<row r="3"/, '<row r="3" hidden="1"').replace(/<sheetData/, '<cols><col min="2" max="3" width="0" hidden="1" customWidth="1"/></cols><sheetData').replace(/<\/sheetData>/, '</sheetData><mergeCells count="2"><mergeCell ref="A1:B1"/><mergeCell ref="$D$5:$C$7"/><mergeCell ref="E9"/></mergeCells>'),
		(x) => x.replace(/(<sheet [^>]*name="Summary")/, '$1 state="hidden"'),
	);
	for (const fast of [true, false]) {
		const wb = await readWorkbook(data, parseXml, { fast });
		const s = findSheet(wb, "Budget")!;
		assert.deepEqual(s.merges, [{ r1: 1, c1: 1, r2: 1, c2: 2 }, { r1: 5, c1: 3, r2: 7, c2: 4 }], "single-cell merges are left out; reversed refs are put right");
		assert.deepEqual([...s.hiddenRows ?? []], [3], `fast: ${fast}`);
		assert.deepEqual([...s.hiddenCols ?? []], [2, 3]);
		assert.equal(s.widths?.has(2) ?? false, false, "a hidden column has no width of its own");
		assert.equal(findSheet(wb, "Summary")!.hidden, true);
		assert.equal(s.hidden, undefined);
	}
});

test("Hide and Unhide save rows and columns, and read back", async () => {
	let data = await setHidden(fixture("ironcalc-budget.xlsx"), "Budget", "row", [2, 40], true, parseXml, serialize);
	data = await setHidden(data, "Budget", "col", [2, 4], true, parseXml, serialize);
	let s = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.deepEqual([...s.hiddenRows!].sort((a, b) => a - b), [2, 40]);
	assert.deepEqual([...s.hiddenCols!].sort((a, b) => a - b), [2, 4]);
	const xml = await sheetXml(data);
	assert.match(xml, /<col min="2" max="2"(?=[^>]*hidden="1")(?=[^>]*width="[\d.]+")/, "a new <col> gets a width, as Excel needs");
	assert.ok(xml.indexOf("<cols>") < xml.indexOf("<sheetData"), "<cols> comes before the cells");
	data = await setHidden(data, "Budget", "row", [2], false, parseXml, serialize);
	data = await setHidden(data, "Budget", "col", [2, 4], false, parseXml, serialize);
	s = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.deepEqual([...s.hiddenRows!], [40]);
	assert.equal(s.hiddenCols?.size ?? 0, 0);
	assert.equal(s.cells.get("B2")?.text, findSheet(await readWorkbook(fixture("ironcalc-budget.xlsx"), parseXml), "Budget")!.cells.get("B2")?.text, "cells are untouched");
});

test("Hide and Unhide save into an .ods file", async () => {
	const ods = fixture("budget.ods");
	const x = await setHidden(await setHidden(await odsToXlsx(ods, parseXml), "Budget", "row", [3], true, parseXml, serialize), "Budget", "col", [2], true, parseXml, serialize);
	const saved = await saveOds(ods, x, parseXml, serialize);
	const content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.match(content, /visibility="collapse"/);
	const s = findSheet(await readWorkbook(await odsToXlsx(saved, parseXml), parseXml), "Budget")!;
	assert.deepEqual([...s.hiddenRows ?? []], [3]);
	assert.deepEqual([...s.hiddenCols ?? []], [2]);
	assert.equal(s.cells.get("A3")?.text, findSheet(await readWorkbook(await odsToXlsx(ods, parseXml), parseXml), "Budget")!.cells.get("A3")?.text);
	// And back.
	const y = await setHidden(await setHidden(await odsToXlsx(saved, parseXml), "Budget", "row", [3], false, parseXml, serialize), "Budget", "col", [2], false, parseXml, serialize);
	const back = findSheet(await readWorkbook(await odsToXlsx(await saveOds(saved, y, parseXml, serialize), parseXml), parseXml), "Budget")!;
	assert.equal(back.hiddenRows?.size ?? 0, 0);
	assert.equal(back.hiddenCols?.size ?? 0, 0);
});
