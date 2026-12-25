import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync, writeFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyNumberFormats } from "../src/styles";
import { groupField } from "../src/pivot-dates";
import { createPivot, makeFilter } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", HEADS = ["Region", "Kind", "Amt", "Cost"];
const rows = [["East", "A", 10, 4], ["East", "B", 20, 5], ["North", "A", 5, 1], ["North", "C", 7, 7], ["South", "B", 1, 3], ["West", "A", 40, 10], ["West", "B", 2, 2]];
const put = (data: Uint8Array, at: number, list: (string | number | null)[][]) => applyEdits(data, list.flatMap((row, i) => row.map((value, j) => ({ sheet: S, ref: `${"JKLM"[j]}${at + i}`, value }))), parseXml, serialize);
const source = () => put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [HEADS, ...rows]);
const spec = (over: Partial<PivotSpec> = {}): PivotSpec => ({ sheet: S, rect: { r1: 1, c1: 10, r2: rows.length + 1, c2: 13 }, rows: [0, 1], cols: [], values: [{ field: 2, fn: "sum" }], ...over });
const grid = async (data: Uint8Array, name: string, width = 2) => {
	const s = (await readWorkbook(data, parseXml)).sheets.find((x) => x.name === name)!, out: unknown[][] = [];
	for (let r = 1; r <= 60; r++) { const row = Array.from({ length: width }, (_, c) => s.cells.get(`${"ABCDEFGH"[c]}${r}`)?.value ?? null); if (row.some((v) => v !== null)) out.push(row); }
	return out;
};
const text = async (d: Uint8Array, like: RegExp) => { const z = await JSZip.loadAsync(d); return z.file(Object.keys(z.files).find((n) => like.test(n))!)!.async("string"); };
const quiet = async (d: Uint8Array) => { const r = (await refreshPivots(d, parseXml, serialize)).report; assert.deepEqual([r.changed, r.skipped, r.newItems, r.relaid], [0, [], [], []]); };
const at = async (d: Uint8Array, sheet: string, row = 4) => { const f = await pivotFieldsAt(d, sheet, row, 1, parseXml); assert.ok(typeof f !== "string", String(f)); return f; };

test("rows sorted by a value, each level in its own group, kept by Refresh and a change", async () => {
	const { bytes, sheet } = await createPivot(await source(), spec({ sorts: [{ field: 0, down: true, measure: 0 }, { field: 1, down: false, measure: 0 }] }), parseXml, serialize);
	const want = [["Row Labels", "Sum of Amt"], ["West", 42], ["B", 2], ["A", 40], ["East", 30], ["A", 10], ["B", 20], ["North", 12], ["A", 5], ["C", 7], ["South", 1], ["B", 1], ["Grand Total", 85]];
	assert.deepEqual(await grid(bytes, sheet), want);
	assert.match(await text(bytes, /pivotTable\d+\.xml$/), /sortType="descending"[^>]*>.*?<autoSortScope>/);
	await quiet(bytes);
	const f = await at(bytes, sheet);
	assert.deepEqual(f.spec.sorts, [{ field: 0, down: true, measure: 0 }, { field: 1, down: false, measure: 0 }]);
	const same = await changePivot(bytes, sheet, 4, 1, f.spec, parseXml, serialize);
	assert.deepEqual(await grid(same.bytes, sheet), want);
	const more = await refreshPivots(await put(bytes, 6, [["South", "B", 100, 3]]), parseXml, serialize);
	assert.deepEqual((await grid(more.bytes, sheet)).slice(1, 3), [["South", 100], ["B", 100]]);
	const none = await changePivot(bytes, sheet, 4, 1, { ...f.spec, sorts: [] }, parseXml, serialize);
	assert.deepEqual((await grid(none.bytes, sheet)).map((r) => r[0]), ["Row Labels", "West", "B", "A", "East", "B", "A", "North", "A", "C", "South", "B", "Grand Total"], "its items stay in the order they were in");
	await quiet(none.bytes);
	const next = await at(none.bytes, sheet), kept = await changePivot(none.bytes, sheet, 4, 1, { ...next.spec, grandRow: false }, parseXml, serialize);
	assert.equal(next.spec.sorts, undefined);
	assert.deepEqual((await grid(kept.bytes, sheet)).map((r) => r[0]).slice(0, 4), ["Row Labels", "West", "B", "A"]);
	const down = await changePivot(bytes, sheet, 4, 1, { ...f.spec, rows: [0], sorts: [{ field: 0, down: true }] }, parseXml, serialize);
	assert.deepEqual((await grid(down.bytes, sheet)).map((r) => r[0]), ["Row Labels", "West", "South", "North", "East", "Grand Total"]);
	await quiet(down.bytes);
});

test("columns sorted by the second of two values, with a top filter and a collapsed item", async () => {
	const { bytes, sheet } = await createPivot(await source(), spec({ rows: [1], cols: [0], values: [{ field: 2, fn: "sum" }, { field: 3, fn: "sum" }], sorts: [{ field: 0, down: true, measure: 1 }] }), parseXml, serialize);
	assert.deepEqual((await grid(bytes, sheet, 8))[1]!.filter((v) => v !== null), ["West", "East", "North", "South"]);
	await quiet(bytes);
	const top = await createPivot(await source(), spec({ sorts: [{ field: 0, down: false, measure: 0 }], filters: [makeFilter(0, 0, "2", 0)] }), parseXml, serialize);
	const shut = await changePivot(top.bytes, top.sheet, 4, 1, "toggle", parseXml, serialize);
	assert.deepEqual(await grid(shut.bytes, top.sheet), [["Row Labels", "Sum of Amt"], ["East", 30], ["West", 42], ["A", 40], ["B", 2], ["Grand Total", 72]]);
	await quiet(shut.bytes);
	await assert.rejects(createPivot(await source(), spec({ sorts: [{ field: 0, down: true, measure: 3 }] }), parseXml, serialize), /sorted by/);
	await assert.rejects(createPivot(await source(), spec({ values: [{ field: 2, fn: "sum", show: { as: "runTotal", base: 0 } }], sorts: [{ field: 0, down: true, measure: 0 }] }), parseXml, serialize), /running total/);
});

test("items with the same total keep the order they were in, as in Excel", async () => {
	const tied = await put(await source(), 2, [["East", "A", 21, 4], ["East", "B", 21, 5]]);
	const { bytes, sheet } = await createPivot(tied, spec({ sorts: [{ field: 0, down: true, measure: 0 }, { field: 1, down: true, measure: 0 }] }), parseXml, serialize);
	assert.deepEqual((await grid(bytes, sheet)).map((r) => r[0]).slice(1, 7), ["East", "A", "B", "West", "A", "B"]);
	// West was first when it had more.
	const now = await refreshPivots(await put(await refreshPivots(await put(bytes, 8, [["West", "B", 3, 2]]), parseXml, serialize).then((r) => r.bytes), 8, [["West", "B", 2, 2]]), parseXml, serialize);
	const names = ["West", "A", "B", "East", "A", "B"];
	assert.deepEqual((await grid(now.bytes, sheet)).map((r) => r[0]).slice(1, 7), names);
	const f = await at(now.bytes, sheet), same = await changePivot(now.bytes, sheet, 4, 1, { ...f.spec, grandRow: false }, parseXml, serialize);
	assert.deepEqual((await grid(same.bytes, sheet)).map((r) => r[0]).slice(1, 7), names);
	await quiet(same.bytes);
});

test("write sort samples for Excel", { skip: !process.env["SAMPLES"] }, async () => {
	const out = process.env["SAMPLES"]!;
	writeFileSync(`${out}/130-sort-rows.xlsx`, (await createPivot(await source(), spec({ sorts: [{ field: 0, down: true, measure: 0 }, { field: 1, down: false, measure: 0 }] }), parseXml, serialize)).bytes);
	writeFileSync(`${out}/130-sort-cols.xlsx`, (await createPivot(await source(), spec({ rows: [1], cols: [0], values: [{ field: 2, fn: "sum" }, { field: 3, fn: "sum" }], sorts: [{ field: 0, down: true, measure: 1 }] }), parseXml, serialize)).bytes);
});

test("Excel's classic layout is kept, one value under Total, and left for the compact one", async () => {
	const { bytes, sheet, path } = await createPivot(await source(), spec({ layout: "tabular", subtotals: "off" }), parseXml, serialize, undefined);
	const f = await at(bytes, sheet), place = { ...f.place, row: 1, options: { ...f.place.options, gridDropZones: "1" } };
	void path;
	const base = await source(), two = await createPivot(base, { ...f.spec, rows: [0] }, parseXml, serialize, { ...place, sheet: "Budget", row: 60, col: 1, name: "Classic" });
	const rowsAt = async (d: Uint8Array) => { const s = (await readWorkbook(d, parseXml)).sheets.find((x) => x.name === "Budget")!; return [62, 63, 64, 68].map((r) => ["A", "B"].map((c) => s.cells.get(`${c}${r}`)?.value ?? null)); };
	assert.deepEqual(await rowsAt(two.bytes), [["Sum of Amt", null], ["Region", "Total"], ["East", 30], ["Grand Total", 85]]);
	assert.match(await text(two.bytes, /pivotTable\d+\.xml$/), /gridDropZones="1".*firstHeaderRow="2" firstDataRow="2" firstDataCol="1"/s);
	await quiet(two.bytes);
	const g = await pivotFieldsAt(two.bytes, "Budget", 63, 1, parseXml);
	assert.ok(typeof g !== "string", String(g));
	if (process.env["SAMPLES"]) writeFileSync(`${process.env["SAMPLES"]}/130-classic.xlsx`, two.bytes);
	const both = await changePivot(two.bytes, "Budget", 63, 1, { ...g.spec, cols: [1] }, parseXml, serialize);
	assert.match(await text(both.bytes, /pivotTable\d+\.xml$/), /gridDropZones="1".*firstHeaderRow="1" firstDataRow="2"/s);
	const compact = await changePivot(two.bytes, "Budget", 63, 1, { ...g.spec, layout: "compact" }, parseXml, serialize);
	assert.doesNotMatch(await text(compact.bytes, /pivotTable\d+\.xml$/), /gridDropZones/);
	await quiet(compact.bytes);
});

test("date groups are sorted by a value or label, the field asked for and no other, and stay so", async () => {
	const dates = [["When", "Kind", "Amt", "Cost"], [45306, "A", 10, 4], [45361, "B", 30, 5], [45371, "A", 200, 1], [45448, "C", 50, 7]] as (string | number)[][];
	const book = await applyNumberFormats(await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, dates), S, new Map([2, 3, 4, 5].map((r) => [`J${r}`, "m/d/yyyy"])), parseXml, serialize);
	const days = groupField(4, 0, "days"), months = groupField(4, 0, "months"), years = groupField(4, 0, "years");
	const make = (over: Partial<PivotSpec>) => createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 5, c2: 13 }, rows: [months], cols: [], values: [{ field: 2, fn: "sum" }], ...over }, parseXml, serialize);
	const labels = async (d: Uint8Array, sheet: string) => (await grid(d, sheet)).slice(1, -1).map((r) => r[0]);
	const { bytes, sheet } = await make({ rows: [months, 1], sorts: [{ field: months, down: true, measure: 0 }] });
	const want = ["Mar", "A", "B", "Jun", "C", "Jan", "A"];
	assert.deepEqual(await labels(bytes, sheet), want);
	assert.match(await text(bytes, /pivotTable\d+\.xml$/), /<autoSortScope>/);
	await quiet(bytes);
	const f = await at(bytes, sheet);
	assert.deepEqual(await labels((await changePivot(bytes, sheet, 4, 1, f.spec, parseXml, serialize)).bytes, sheet), want);
	const last = await make({ sorts: [{ field: months, down: true }] });
	assert.deepEqual(await labels(last.bytes, last.sheet), ["Jun", "Mar", "Jan"]);
	// The days' number is that of a field the file adds for the other groups.
	const three = await make({ rows: [years, months, days], sorts: [{ field: days, down: true, measure: 0 }] });
	assert.deepEqual(await labels(three.bytes, three.sheet), ["2024", "Jan", "15-Jan", "Mar", "20-Mar", "10-Mar", "Jun", "5-Jun"]);
});

test("a sort by a value on a field that isn't in the table doesn't stop a change", async () => {
	const made = await createPivot(await source(), spec({ rows: [1], sorts: [{ field: 0, down: true, measure: 0 }] }), parseXml, serialize);
	const f = await at(made.bytes, made.sheet);
	const r = await changePivot(made.bytes, made.sheet, 4, 1, { ...f.spec, values: [{ field: 2, fn: "sum", show: { as: "runTotal", base: 1 } }] }, parseXml, serialize);
	assert.equal((await grid(r.bytes, made.sheet)).length, 5);
});
