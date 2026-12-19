import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { badPivot, createPivot, PivotError } from "../src/pivot-create";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

async function source(): Promise<Uint8Array> {
	const rows: (string | number | null)[][] = [["Region", "Kind", "Amt"], ["North", "A", 5], ["south", "B", 12], ["North", "B", 8], ["East", "A", 3], ["South", "A", 1], [null, "A", 2]];
	return applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKL"[j]}${i + 1}`, value }))), parseXml, serialize);
}
const rect = { r1: 1, c1: 10, r2: 7, c2: 12 };
const grid = (sheet: { cells: Map<string, { value: unknown }> }, rows: number, cols: number) =>
	Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => sheet.cells.get(`${"ABCDE"[c]}${r + 3}`)?.value ?? null));

test("a pivot table of one row field and two values: items sorted, case folded, blank last, grand total", async () => {
	const { bytes, sheet } = await createPivot(await source(), { sheet: "Net Worth", rect, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }, { field: 2, fn: "count" }] }, parseXml, serialize);
	assert.equal(sheet, "Sheet3");
	const wb = await readWorkbook(bytes, parseXml);
	const s = wb.sheets.find((x) => x.name === sheet)!;
	// As Excel for the web lays it out: the values under a "Values" heading.
	assert.deepEqual(grid(s, 7, 3), [[null, "Values", null], ["Row Labels", "Sum of Amt", "Count of Amt"], ["East", 3, 1], ["North", 13, 2], ["south", 13, 2], ["(blank)", 2, 1], ["Grand Total", 31, 6]]);
	assert.deepEqual(wb.sheets.map((x) => x.name), ["Budget", "Net Worth", "Sheet3"]);
	assert.match(await (await import("jszip")).default.loadAsync(bytes).then((z) => z.file("xl/pivotTables/pivotTable1.xml")!.async("string")), /<location ref="A3:C9" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"\/>/);
	// Refresh finds nothing to change: the layout and the values agree.
	assert.equal((await refreshPivots(bytes, parseXml, serialize)).report.changed, 0);
});

test("a pivot table of one value", async () => {
	const { bytes, sheet } = await createPivot(await source(), { sheet: "Net Worth", rect, rows: [1], cols: [], values: [{ field: 0, fn: "count" }] }, parseXml, serialize);
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	assert.deepEqual(grid(s, 4, 2), [["Row Labels", "Count of Region"], ["A", 3], ["B", 2], ["Grand Total", 5]]);
});

test("a pivot table with a column field", async () => {
	const { bytes, sheet } = await createPivot(await source(), { sheet: "Net Worth", rect, rows: [0], cols: [1], values: [{ field: 2, fn: "max" }] }, parseXml, serialize);
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	assert.deepEqual(grid(s, 7, 4), [["Max of Amt", "Column Labels", null, null], ["Row Labels", "A", "B", "Grand Total"], ["East", 3, null, 3], ["North", 5, 8, 8], ["south", 1, 12, 12], ["(blank)", 2, null, 2], ["Grand Total", 5, 12, 12]]);
});

test("what a new pivot table can't be", async () => {
	const h = ["Region", "Kind", "Amt"];
	assert.match(badPivot({ sheet: "S", rect, rows: [], cols: [], values: [{ field: 2, fn: "sum" }] }, h) ?? "", /rows/);
	assert.match(badPivot({ sheet: "S", rect, rows: [0], cols: [], values: [] }, h) ?? "", /summarise/);
	assert.match(badPivot({ sheet: "S", rect, rows: [0], cols: [1], values: [{ field: 2, fn: "sum" }, { field: 2, fn: "max" }] }, h) ?? "", /one value/);
	assert.match(badPivot({ sheet: "S", rect, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }] }, ["Region", "", "Amt"]) ?? "", /no heading/);
	await assert.rejects(createPivot(await source(), { sheet: "Nope", rect, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }] }, parseXml, serialize), PivotError);
});

test("columns with the same heading are refused, and a field with blanks isn't marked as numbers only", async () => {
	const rows: (string | number | null)[][] = [["Amt", "amt", "Qty"], [1, 5, 2], [2, 6, null], [1, 7, 4]];
	const data = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKL"[j]}${i + 1}`, value }))), parseXml, serialize);
	await assert.rejects(createPivot(data, { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 4, c2: 12 }, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize), /Column K has the same heading/);
	const { bytes } = await createPivot(data, { sheet: "Net Worth", rect: { r1: 1, c1: 11, r2: 4, c2: 12 }, rows: [1], cols: [], values: [{ field: 0, fn: "sum" }] }, parseXml, serialize);
	const cache = await (await import("jszip")).default.loadAsync(bytes).then((z) => z.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"));
	assert.match(cache, /<cacheField name="Qty" numFmtId="0"><sharedItems containsString="0" containsNumber="1"/);
});

test("dates a pivot table's rows come from show as dates", async () => {
	const { applyNumberFormats } = await import("../src/styles");
	const rows: (string | number)[][] = [["Day", "Amt"], [46023, 5], [46024, 7], [46023, 1]];
	let data = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JK"[j]}${i + 1}`, value }))), parseXml, serialize);
	data = await applyNumberFormats(data, "Net Worth", new Map([["J2", "yyyy-mm-dd"], ["J3", "yyyy-mm-dd"], ["J4", "yyyy-mm-dd"]]), parseXml, serialize);
	const { bytes, sheet } = await createPivot(data, { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 4, c2: 11 }, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize);
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	assert.deepEqual([s.cells.get("A4")?.text, s.cells.get("A5")?.text, s.cells.get("B4")?.value], ["2026-01-01", "2026-01-02", 6]);
});
