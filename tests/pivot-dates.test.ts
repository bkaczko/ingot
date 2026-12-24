import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync, writeFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyNumberFormats } from "../src/styles";
import { badPivot, createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";
import { dateColumns, groupField } from "../src/pivot-dates";
import type { DateUnit } from "../src/pivot-dates";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const serial = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d) / 86400000 + 25569;
const S = "Net Worth", W = 3;
const rows: [number, string, number][] = [
	[serial(2024, 1, 5), "N", 1], [serial(2024, 1, 20) + 0.75, "S", 2], [serial(2024, 2, 29), "N", 4], [serial(2024, 12, 31) + 0.999, "S", 8],
	[serial(2025, 1, 1), "N", 16], [serial(2025, 5, 9), "S", 32], [serial(2025, 11, 30), "N", 64],
];
async function put(data: Uint8Array, at: number, list: (string | number | null)[][]): Promise<Uint8Array> {
	const out = await applyEdits(data, list.flatMap((row, i) => row.map((value, j) => ({ sheet: S, ref: `${"JKL"[j]}${at + i}`, value }))), parseXml, serialize);
	return applyNumberFormats(out, S, new Map(list.flatMap((r, i): [string, string][] => (typeof r[0] === "number" ? [[`J${at + i}`, "m/d/yyyy"]] : []))), parseXml, serialize);
}
const source = async (n = rows.length) => put(await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [["Date", "Region", "Amt"]]), 2, rows.slice(0, n));
const g = (u: DateUnit) => groupField(W, 0, u);
const spec = (over: Partial<PivotSpec> = {}, r2 = rows.length + 1): PivotSpec => ({ sheet: S, rect: { r1: 1, c1: 10, r2, c2: 12 }, rows: [g("years"), g("months")], cols: [], values: [{ field: 2, fn: "sum" }], ...over });
const grid = async (data: Uint8Array, name: string, width = 2) => {
	const s = (await readWorkbook(data, parseXml)).sheets.find((x) => x.name === name)!;
	const out: unknown[][] = [];
	for (let r = 1; r <= 60; r++) { const row = Array.from({ length: width }, (_, c) => s.cells.get(`${"ABCDEFGH"[c]}${r}`)?.value ?? null); if (row.some((v) => v !== null)) out.push(row); }
	return out;
};
const part = async (data: Uint8Array, like: RegExp) => { const z = await JSZip.loadAsync(data); const n = Object.keys(z.files).filter((x) => like.test(x)); return Promise.all(n.map((x) => z.file(x)!.async("string"))); };
const cacheOf = async (d: Uint8Array) => (await part(d, /pivotCacheDefinition\d+\.xml$/))[0]!;
const MONTHS2 = [["2024", 15], ["Jan", 3], ["Feb", 4], ["Dec", 8], ["2025", 112], ["Jan", 16], ["May", 32], ["Nov", 64], ["Grand Total", 127]];

test("dates grouped by year and month, in the order of time, saved as Excel saves groups", async () => {
	const { bytes, sheet } = await createPivot(await source(), spec(), parseXml, serialize);
	assert.deepEqual(await grid(bytes, sheet), [["Row Labels", "Sum of Amt"], ...MONTHS2]);
	const cache = await cacheOf(bytes);
	assert.match(cache, /<cacheField name="Date" numFmtId="14"><sharedItems [^>]*containsDate="1"[^>]*minDate="2024-01-05T00:00:00" maxDate="2025-12-01T00:00:00" count="7">/);
	assert.match(cache, /<fieldGroup par="3" base="0"><rangePr groupBy="months" startDate="2024-01-05T00:00:00" endDate="2025-12-01T00:00:00"\/><groupItems count="14"><s v="&lt;1\/5\/2024"\/><s v="Jan"\/>/);
	assert.match(cache, /<cacheField name="Years \(Date\)" numFmtId="0" databaseField="0"><fieldGroup base="0"><rangePr groupBy="years"[^>]*\/><groupItems count="4"><s v="&lt;1\/5\/2024"\/><s v="2024"\/><s v="2025"\/><s v="&gt;12\/1\/2025"\/>/);
	const r = await refreshPivots(bytes, parseXml, serialize);
	assert.deepEqual([r.report.changed, r.report.skipped, r.report.newItems, r.report.relaid], [0, [], [], []]);
});

test("quarters across, years as a filter, days, a count of the dates and a running total", async () => {
	const a = await createPivot(await source(), spec({ rows: [1], cols: [g("quarters")], pages: [g("years")], values: [{ field: 0, fn: "count" }] }), parseXml, serialize);
	assert.deepEqual((await grid(a.bytes, a.sheet, 6)).slice(0, 6), [["Years (Date)", "(All)", null, null, null, null], ["Count of Date", "Column Labels", null, null, null, null], ["Row Labels", "Qtr1", "Qtr2", "Qtr4", "Grand Total", null], ["N", 3, null, 1, 4, null], ["S", 1, 1, 1, 3, null], ["Grand Total", 4, 1, 2, 7, null]]);
	const b = await createPivot(await source(), spec({ rows: [g("days")] }), parseXml, serialize);
	assert.deepEqual((await grid(b.bytes, b.sheet)).slice(1), [["1-Jan", 16], ["5-Jan", 1], ["20-Jan", 2], ["29-Feb", 4], ["9-May", 32], ["30-Nov", 64], ["31-Dec", 8], ["Grand Total", 127]]);
	const c = await createPivot(await source(), spec({ rows: [g("years")], values: [{ field: 2, fn: "sum", show: { as: "runTotal", base: g("years") } }] }), parseXml, serialize);
	assert.deepEqual((await grid(c.bytes, c.sheet)).slice(1), [["2024", 15], ["2025", 127], ["Grand Total", null]]);
});

test("a grouped pivot table's fields can be read, changed and ungrouped", async () => {
	const { bytes, sheet } = await createPivot(await source(), spec(), parseXml, serialize);
	const got = await pivotFieldsAt(bytes, sheet, 4, 1, parseXml);
	assert.ok(typeof got !== "string", String(got));
	assert.deepEqual([got.spec.rows, got.dates, got.headings], [[g("years"), g("months")], [0], ["Date", "Region", "Amt"]]);
	const same = await changePivot(bytes, sheet, 4, 1, got.spec, parseXml, serialize);
	assert.deepEqual((await grid(same.bytes, sheet)).slice(1), MONTHS2);
	const finer = await changePivot(bytes, sheet, 4, 1, { ...got.spec, rows: [g("years"), g("quarters"), g("months")] }, parseXml, serialize);
	assert.deepEqual((await grid(finer.bytes, sheet)).slice(1, 8), [["2024", 15], ["Qtr1", 7], ["Jan", 3], ["Feb", 4], ["Qtr4", 8], ["Dec", 8], ["2025", 112]]);
	const years = await changePivot(finer.bytes, sheet, 4, 1, { ...got.spec, rows: [g("years")] }, parseXml, serialize);
	assert.deepEqual((await grid(years.bytes, sheet)).slice(1), [["2024", 15], ["2025", 112], ["Grand Total", 127]]);
	const raw = await changePivot(years.bytes, sheet, 4, 1, { ...got.spec, rows: [0] }, parseXml, serialize);
	assert.equal((await grid(raw.bytes, sheet)).length, rows.length + 2);
	assert.doesNotMatch(await cacheOf(raw.bytes), /fieldGroup/);
});

test("Refresh gives a new year its rows, before and after those it has, on every pivot table of the cache", async () => {
	const made = await createPivot(await source(), spec(), parseXml, serialize);
	// Two more rows, in the pivot table's cells.
	const more = await put(made.bytes, 7, [[serial(2022, 3, 3), "N", 100], [serial(2026, 7, 4), "S", 200]]);
	const r = await refreshPivots(more, parseXml, serialize);
	assert.deepEqual([r.report.skipped, r.report.newItems, r.report.relaid.length], [[], [], 1]);
	assert.deepEqual((await grid(r.bytes, made.sheet)).slice(1), [["2022", 100], ["Mar", 100], ["2024", 15], ["Jan", 3], ["Feb", 4], ["Dec", 8], ["2025", 16], ["Jan", 16], ["2026", 200], ["Jul", 200], ["Grand Total", 331]]);
	assert.match(await cacheOf(r.bytes), /<s v="2022"\/><s v="2023"\/><s v="2024"\/><s v="2025"\/><s v="2026"\/>/);
	assert.match(await cacheOf(r.bytes), /groupBy="years" startDate="2022-03-03T00:00:00" endDate="2026-07-05T00:00:00"/);
	const again = await refreshPivots(r.bytes, parseXml, serialize);
	assert.deepEqual([again.report.changed, again.report.relaid], [0, []]);
	assert.equal(typeof await pivotFieldsAt(r.bytes, made.sheet, 4, 1, parseXml), "object");
});

test("only columns of dates are offered, and a field isn't there both grouped and not", async () => {
	const wb = await readWorkbook(await source(), parseXml), s = wb.sheets.find((x) => x.name === S)!;
	assert.deepEqual(dateColumns(s, spec().rect, wb.styles), [0]);
	assert.deepEqual(dateColumns(s, { ...spec().rect, r2: 12 }, wb.styles), [0], "empty cells don't matter");
	assert.deepEqual(dateColumns(s, { ...spec().rect, r1: 20, r2: 25 }, wb.styles), []);
	assert.match(badPivot(spec({ rows: [0, g("years")] }), ["Date", "Region", "Amt"])!, /both as it is and grouped/);
	assert.match(badPivot(spec({ rows: [g("years")], cols: [g("years")] }), ["Date", "Region", "Amt"])!, /^Date \(years\) is picked twice/);
	const text = await put(await source(), 4, [["soon"]]);
	await assert.rejects(createPivot(text, spec(), parseXml, serialize), /aren't dates/);
});

test("write samples for Excel", { skip: !process.env["SAMPLES"] }, async () => {
	const dir = process.env["SAMPLES"]!, base = await source();
	const a = await createPivot(base, spec({ rows: [g("years"), g("quarters"), g("months")], cols: [1] }), parseXml, serialize);
	writeFileSync(`${dir}/121-group-ymq.xlsx`, a.bytes);
	const b = await createPivot(base, spec({ rows: [g("days")], pages: [g("years")], layout: "tabular" }), parseXml, serialize);
	writeFileSync(`${dir}/121-group-days.xlsx`, b.bytes);
	const m = await createPivot(base, spec(), parseXml, serialize);
	const r = await refreshPivots(await put(m.bytes, 7, [[serial(2022, 3, 3), "N", 100], [serial(2026, 7, 4), "S", 200]]), parseXml, serialize);
	writeFileSync(`${dir}/121-group-grown.xlsx`, r.bytes);
});

test("the first group keeps what was chosen for it when the earliest date changes", async () => {
	const base = await put(await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [["Date", "Region", "Amt"]]), 2, [[serial(2024, 2, 3), "N", 1], [null, "S", 2], [serial(2025, 3, 3), "N", 4], [serial(2026, 5, 3), "S", 8]]);
	const made = await createPivot(base, spec({}, 5), parseXml, serialize);
	// The group of empty dates collapsed, and 2025 hidden, as Excel saves it.
	const z = await JSZip.loadAsync((await changePivot(made.bytes, made.sheet, 4, 1, "toggle", parseXml, serialize)).bytes), name = Object.keys(z.files).find((n) => /pivotTable\d+\.xml$/.test(n))!;
	const fields = (await z.file(name)!.async("string")).split("<pivotField ");
	fields[fields.length - 1] = fields.at(-1)!.replace('<item x="2"/>', '<item h="1" x="2"/>');
	z.file(name, fields.join("<pivotField "));
	let data = (await refreshPivots(await z.generateAsync({ type: "uint8array" }), parseXml, serialize)).bytes;
	data = (await refreshPivots(await put(data, 2, [[serial(2024, 1, 3)]]), parseXml, serialize)).bytes;
	const total = async (d: Uint8Array) => (await grid(d, made.sheet)).at(-1);
	assert.deepEqual(await total(data), ["Grand Total", 11]);
	const f = await pivotFieldsAt(data, made.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const changed = await changePivot(data, made.sheet, 4, 1, { ...f.spec, values: [...f.spec.values, { field: 2, fn: "count" }] }, parseXml, serialize);
	assert.deepEqual((await grid(changed.bytes, made.sheet, 3)).at(-1), ["Grand Total", 11, 3]);
	assert.match((await part(changed.bytes, /pivotTable\d+\.xml$/)).at(-1)!, /<item sd="0" x="0"\/>/);
});
