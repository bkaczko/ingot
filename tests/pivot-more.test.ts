import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync, writeFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyNumberFormats } from "../src/styles";
import { PIVOT_FILTERS, badPivot, createPivot, filterKind, filterText, makeFilter } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";
import { calcNumber, groupField } from "../src/pivot-dates";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", W = 4, HEADS = ["Region", "Kind", "Amt", "Cost"];
const rows = [["East", "A", 10, 4], ["East", "B", 20, 5], ["North", "A", 5, 1], ["North", "C", 7, 7], ["South", "B", 1, 3], ["West", "A", 40, 10], ["West", "B", 2, 2]];
type V = string | number | null;
const put = (data: Uint8Array, at: number, list: V[][]) => applyEdits(data, list.flatMap((row, i) => row.map((value, j) => ({ sheet: S, ref: `${"JKLM"[j]}${at + i}`, value }))), parseXml, serialize);
const source = () => put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [HEADS, ...rows]);
const spec = (over: Partial<PivotSpec> = {}): PivotSpec => ({ sheet: S, rect: { r1: 1, c1: 10, r2: rows.length + 1, c2: 13 }, rows: [0, 1], cols: [], values: [{ field: 2, fn: "sum" }], ...over });
const grid = async (data: Uint8Array, name: string, width = 2) => {
	const s = (await readWorkbook(data, parseXml)).sheets.find((x) => x.name === name)!, out: unknown[][] = [];
	for (let r = 1; r <= 60; r++) { const row = Array.from({ length: width }, (_, c) => s.cells.get(`${"ABCDEFGH"[c]}${r}`)?.value ?? null); if (row.some((v) => v !== null)) out.push(row); }
	return out;
};
const text = async (d: Uint8Array, like: RegExp) => { const z = await JSZip.loadAsync(d); return z.file(Object.keys(z.files).find((n) => like.test(n))!)!.async("string"); };
const DEF = /pivotTable\d+\.xml$/;
const quiet = async (d: Uint8Array) => { const r = (await refreshPivots(d, parseXml, serialize)).report; assert.deepEqual([r.changed, r.skipped, r.newItems, r.relaid, r.refiltered], [0, [], [], [], []]); };
const at = async (d: Uint8Array, sheet: string, row = 4, col = 1) => { const f = await pivotFieldsAt(d, sheet, row, col, parseXml); assert.ok(typeof f !== "string", String(f)); return f; };

test("an item is collapsed and expanded, keeps its total, and stays collapsed through a refresh and a change", async () => {
	const { bytes, sheet } = await createPivot(await source(), spec(), parseXml, serialize);
	const all = await grid(bytes, sheet);
	assert.deepEqual((await at(bytes, sheet)).item, { field: "region", keys: ["seast"], closed: false, label: "East" });
	assert.equal((await at(bytes, sheet, 5)).item, undefined, "an inner item has nothing inside it");
	const shut = await changePivot(bytes, sheet, 4, 1, "toggle", parseXml, serialize);
	const want = [["Row Labels", "Sum of Amt"], ["East", 30], ["North", 12], ["A", 5], ["C", 7], ["South", 1], ["B", 1], ["West", 42], ["A", 40], ["B", 2], ["Grand Total", 85]];
	assert.deepEqual(await grid(shut.bytes, sheet), want);
	assert.match(await text(shut.bytes, DEF), /<item sd="0" x="0"\/>/);
	await quiet(shut.bytes);
	const more = await refreshPivots(await put(shut.bytes, 3, [["East", "Z", 21, 5], ["North", "D", 5, 1]]), parseXml, serialize);
	assert.deepEqual((await grid(more.bytes, sheet)).slice(1, 5), [["East", 31], ["North", 12], ["C", 7], ["D", 5]]);
	const f = await at(shut.bytes, sheet);
	assert.equal(f.item?.closed, true);
	const off = await changePivot(shut.bytes, sheet, 4, 1, { ...f.spec, subtotals: "off" }, parseXml, serialize);
	assert.deepEqual((await grid(off.bytes, sheet)).slice(1, 4), [["East", 30], ["North", null], ["A", 5]]);
	await quiet(off.bytes);
	const open = await changePivot(shut.bytes, sheet, 4, 1, "toggle", parseXml, serialize);
	assert.deepEqual(await grid(open.bytes, sheet), all);
});

test("a column item is collapsed", async () => {
	const { bytes, sheet } = await createPivot(await source(), spec({ rows: [1], cols: [0], values: [{ field: 2, fn: "sum" }], pages: [] }), parseXml, serialize);
	void bytes; void sheet;
	const two = await createPivot(await source(), spec({ rows: [3], cols: [0, 1] }), parseXml, serialize);
	const shut = await changePivot(two.bytes, two.sheet, 4, 2, "toggle", parseXml, serialize);
	assert.deepEqual((await grid(shut.bytes, two.sheet, 5)).slice(1, 3), [["Row Labels", "East", "North", null, "North Total"].map((v, i) => (i === 0 ? null : v)), ["Row Labels", null, "A", "C", null]]);
	await quiet(shut.bytes);
});

test("filters by a value, the top items or a label, kept when the fields change and followed by Refresh", async () => {
	const made = async (kind: string, t: string, over: Partial<PivotSpec> = {}) => {
		const k = PIVOT_FILTERS.findIndex((x) => x.label === kind), f = makeFilter(0, k, t);
		assert.deepEqual([filterKind(f), filterText(f)], [k, t]);
		const r = await createPivot(await source(), spec({ rows: [0], filters: [f], ...over }), parseXml, serialize);
		await quiet(r.bytes);
		return { ...r, items: (await grid(r.bytes, r.sheet)).slice(1).map((x) => x[0]) };
	};
	assert.deepEqual((await made("Top items", "2")).items, ["East", "West", "Grand Total"]);
	assert.deepEqual((await made("Bottom items", "1")).items, ["South", "Grand Total"]);
	assert.deepEqual((await made("Value at least", "12")).items, ["East", "North", "West", "Grand Total"]);
	assert.deepEqual((await made("Value less than", "12")).items, ["South", "Grand Total"]);
	assert.deepEqual((await made("Label contains", "st")).items, ["East", "West", "Grand Total"]);
	assert.deepEqual((await made("Label doesn't contain", "st")).items, ["North", "South", "Grand Total"]);
	assert.deepEqual((await made("Label ends with", "th")).items, ["North", "South", "Grand Total"]);
	assert.deepEqual((await made("Label begins with", "Q")).items, ["Grand Total"]);
	const top = await made("Top items", "2", { rows: [0, 1] }), f = await at(top.bytes, top.sheet);
	assert.equal(filterText(f.spec.filters![0]!), "2");
	const next = await changePivot(top.bytes, top.sheet, 4, 1, { ...f.spec, rows: [0] }, parseXml, serialize);
	assert.deepEqual(await grid(next.bytes, top.sheet), [["Row Labels", "Sum of Amt"], ["East", 30], ["West", 42], ["Grand Total", 72]]);
	const r = await refreshPivots(await put(next.bytes, 6, [["South", "B", 100, 3]]), parseXml, serialize);
	assert.deepEqual((await grid(r.bytes, top.sheet)).slice(1), [["South", 100], ["West", 42], ["Grand Total", 142]]);
	assert.match(badPivot(spec({ filters: [makeFilter(0, 0, "0")] }), HEADS)!, /whole number above 0/);
	assert.match(badPivot(spec({ filters: [makeFilter(0, 2, "")] }), HEADS)!, /Fill in Region's filter/);
	assert.match(badPivot(spec({ rows: [1], filters: [makeFilter(0, 2, "3")] }), HEADS)!, /isn't in the rows or columns/);
});

test("a calculated field sums the fields it names, then works out its formula", async () => {
	const calculated = [{ name: "Margin", formula: "=(Amt-Cost)/Amt" }, { name: "Twice", formula: "Margin*2" }];
	const values: PivotSpec["values"] = [{ field: 2, fn: "sum" }, { field: calcNumber(W, 0), fn: "sum" }];
	const { bytes, sheet } = await createPivot(await source(), spec({ rows: [0], values, calculated }), parseXml, serialize);
	assert.deepEqual((await grid(bytes, sheet, 3)).slice(-5).map((r) => r.map((v) => (typeof v === "number" ? Number(v.toFixed(6)) : v))), [["East", 30, 0.7], ["North", 12, 0.333333], ["South", 1, -2], ["West", 42, 0.714286], ["Grand Total", 85, 0.623529]]);
	assert.match(await text(bytes, /pivotCacheDefinition\d+\.xml$/), /<cacheField name="Margin" numFmtId="0" formula="\(Amt-Cost\)\/Amt" databaseField="0"\/>/);
	await quiet(bytes);
	const f = await at(bytes, sheet, 5);
	assert.deepEqual([f.spec.calculated, f.spec.values.map((v) => v.field)], [[{ name: "Margin", formula: "(Amt-Cost)/Amt" }, { name: "Twice", formula: "Margin*2" }], [2, calcNumber(W, 0)]]);
	const next = await changePivot(bytes, sheet, 5, 1, { ...f.spec, rows: [1], values: [{ field: calcNumber(W, 1), fn: "sum" }] }, parseXml, serialize);
	assert.equal((await grid(next.bytes, sheet))[0]![1], "Sum of Twice");
	await quiet(next.bytes);
	const bad = (c: PivotSpec["calculated"]) => badPivot(spec({ calculated: c }), HEADS) ?? "";
	assert.match(bad([{ name: "Amt", formula: "1" }]), /already a field named Amt/);
	assert.match(bad([{ name: "X", formula: "" }]), /Fill in X's formula, like =Region\*2/);
	assert.match(bad([{ name: "X", formula: "X+1" }]), /refers to itself/);
	assert.notEqual(bad([{ name: "X", formula: "Amt+" }]), "");
	assert.notEqual(bad([{ name: "X", formula: "Nope*2" }]), "");
});

test("dates with empty cells are grouped, the empty ones first, as Excel puts them", async () => {
	const d = (y: number, m: number) => Date.UTC(y, m - 1, 3) / 86400000 + 25569;
	let data = await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [["Date", "Kind", "Amt", "Cost"], [d(2024, 2), "A", 1, 1], [null, "B", 2, 1], [d(2025, 3), "A", 4, 1]]);
	data = await applyNumberFormats(data, S, new Map([["J2", "m/d/yyyy"], ["J4", "m/d/yyyy"]]), parseXml, serialize);
	const { bytes, sheet } = await createPivot(data, spec({ rect: { r1: 1, c1: 10, r2: 4, c2: 13 }, rows: [groupField(W, 0, "years"), groupField(W, 0, "months")] }), parseXml, serialize);
	assert.deepEqual((await grid(bytes, sheet)).slice(1), [["<2/3/2024", 2], ["(blank)", 2], ["2024", 1], ["Feb", 1], ["2025", 4], ["Mar", 4], ["Grand Total", 7]]);
	await quiet(bytes);
	assert.equal((await at(bytes, sheet)).dates.join(), "0");
});

test("write samples for Excel", { skip: !process.env["SAMPLES"] }, async () => {
	const dir = process.env["SAMPLES"]!, save = async (n: string, s: Partial<PivotSpec>, toggle = false) => {
		const m = await createPivot(await source(), spec(s), parseXml, serialize);
		writeFileSync(`${dir}/123-${n}.xlsx`, toggle ? (await changePivot(m.bytes, m.sheet, 4, 1, "toggle", parseXml, serialize)).bytes : m.bytes);
	};
	await save("collapsed", {}, true);
	await save("top2", { filters: [makeFilter(0, 0, "2")] });
	await save("value", { rows: [0], filters: [makeFilter(0, 3, "12")] });
	await save("label", { rows: [0], filters: [makeFilter(0, 7, "st")] });
	await save("calc", { rows: [0], calculated: [{ name: "Margin", formula: "(Amt-Cost)/Amt" }], values: [{ field: 2, fn: "sum" }, { field: calcNumber(W, 0), fn: "sum" }] });
});

test("a calculated field's heading and format go with it when another is removed, or it's renamed", async () => {
	const two = [{ name: "Margin", formula: "(Amt-Cost)/Amt" }, { name: "Twice", formula: "Amt*2" }], c = (i: number) => ({ field: calcNumber(W, i), fn: "sum" as const });
	const made = await createPivot(await source(), spec({ rows: [0], calculated: two, values: [{ field: 2, fn: "sum" }, c(0), c(1)] }), parseXml, serialize);
	const z = await JSZip.loadAsync(made.bytes), name = Object.keys(z.files).find((n) => DEF.test(n))!;
	z.file(name, (await z.file(name)!.async("string")).replace('name="Sum of Twice"', 'name="Double" numFmtId="4"'));
	const data = await z.generateAsync({ type: "uint8array" }), f = await at(data, made.sheet);
	const less = await changePivot(data, made.sheet, 4, 1, { ...f.spec, calculated: [two[1]!], values: [f.spec.values[0]!, c(0)] }, parseXml, serialize);
	assert.deepEqual((await grid(less.bytes, made.sheet, 3)).slice(1, 3), [["Row Labels", "Sum of Amt", "Double"], ["East", 30, 60]]);
	assert.match(await text(less.bytes, DEF), /<dataField name="Double"[^>]*numFmtId="4"/);
	const named = await changePivot(data, made.sheet, 4, 1, { ...f.spec, calculated: [{ name: "Net", formula: "Amt-Cost" }, two[1]!] }, parseXml, serialize);
	assert.deepEqual((await grid(named.bytes, made.sheet, 4))[1], ["Row Labels", "Sum of Amt", "Sum of Net", "Double"]);
});

test("label filters take ~ as it is, and go by the names items were given", async () => {
	const kind = (l: string) => PIVOT_FILTERS.findIndex((k) => k.label === l);
	const odd = await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [HEADS, ["a~b", "A", 1, 1], ["~x", "B", 2, 1], ["a*b", "A", 4, 1], ["axb", "C", 8, 1], ["a?b", "B", 16, 1], ["w.z", "A", 32, 1], ["wyz", "B", 64, 1]]);
	const kept = async (label: string, t: string) => { const m = await createPivot(odd, spec({ rows: [0], filters: [makeFilter(0, kind(label), t)] }), parseXml, serialize); await quiet(m.bytes); return (await grid(m.bytes, m.sheet)).slice(1, -1).map((r) => r[0]).sort(); };
	assert.deepEqual(await kept("Label contains", "~"), ["a~b", "~x"].sort());
	assert.deepEqual(await kept("Label contains", "a*"), ["a*b"]);
	assert.deepEqual(await kept("Label ends with", "?b"), ["a?b"]);
	assert.deepEqual(await kept("Label contains", "w."), ["w.z"]);
	assert.equal((await kept("Label doesn't contain", "~")).length, 5);
	const made = await createPivot(await source(), spec({ rows: [0] }), parseXml, serialize);
	const z = await JSZip.loadAsync(made.bytes), name = Object.keys(z.files).find((n) => DEF.test(n))!;
	z.file(name, (await z.file(name)!.async("string")).replace('<item x="0"/>', '<item n="Zed" x="0"/>'));
	const data = await applyEdits(await z.generateAsync({ type: "uint8array" }), [{ sheet: made.sheet, ref: "A4", value: "Zed" }], parseXml, serialize), f = await at(data, made.sheet);
	const zed = await changePivot(data, made.sheet, 4, 1, { ...f.spec, filters: [makeFilter(0, kind("Label contains"), "Zed")] }, parseXml, serialize);
	assert.deepEqual((await grid(zed.bytes, made.sheet)).slice(1), [["Zed", 30], ["Grand Total", 30]]);
	await quiet(zed.bytes);
	const none = await changePivot(data, made.sheet, 4, 1, { ...f.spec, filters: [makeFilter(0, kind("Label contains"), "East")] }, parseXml, serialize);
	assert.deepEqual((await grid(none.bytes, made.sheet)).slice(1).map((x) => x[0]), ["Grand Total"]);
	await quiet(none.bytes);
});

test("a filter inside a collapsed item gives no notice, and its number is written as Excel does", async () => {
	const top = PIVOT_FILTERS.findIndex((k) => k.label === "Top items"), over = PIVOT_FILTERS.findIndex((k) => k.label === "Value greater than");
	const made = await createPivot(await source(), spec({ filters: [makeFilter(1, top, "1")] }), parseXml, serialize);
	const shut = await changePivot(made.bytes, made.sheet, 4, 1, "toggle", parseXml, serialize);
	assert.deepEqual((await grid(shut.bytes, made.sheet)).slice(1, 4), [["East", 20], ["North", 7], ["C", 7]]);
	await quiet(shut.bytes);
	assert.match(makeFilter(0, top, "0x2").auto, /<top10 val="2" filterVal="2"\/>/);
	assert.match(makeFilter(0, over, " 0x2 ").auto, / val="2"/);
	assert.equal(filterText(makeFilter(0, over, "")), "");
	assert.equal(filterText(makeFilter(0, over, "-")), "-");
});

test("Refresh follows Excel's label filters on items renamed to numbers and on date groups", async () => {
	const withFilter = async (d: Uint8Array, change: (x: string) => string) => { const z = await JSZip.loadAsync(d), name = Object.keys(z.files).find((n) => DEF.test(n))!; z.file(name, change(await z.file(name)!.async("string"))); return z.generateAsync({ type: "uint8array" }); };
	const caption = (type: string, op: string, val: string) => (x: string) => x.replace(/(<pivotTableStyleInfo[^>]*\/>)/, `$1<filters count="1"><filter fld="0" type="${type}" evalOrder="-1" id="1" stringValue1="${val}"><autoFilter ref="A1"><filterColumn colId="0"><customFilters><customFilter operator="${op}" val="${val}"/></customFilters></filterColumn></autoFilter></filter></filters>`);
	const base = await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [HEADS, [5, "A", 1, 1], [7, "B", 2, 1], [9, "A", 4, 1]]);
	const made = await createPivot(base, spec({ rows: [0], rect: { r1: 1, c1: 10, r2: 4, c2: 13 } }), parseXml, serialize);
	const seven = await withFilter(made.bytes, (x) => caption("captionGreaterThan", "greaterThan", "6")(x.replace('<item x="1"/>', '<item n="8" x="1"/>')));
	assert.deepEqual((await grid((await refreshPivots(seven, parseXml, serialize)).bytes, made.sheet)).at(-1), ["Grand Total", 6]);
	const day = (m: number) => Date.UTC(2024, m - 1, 3) / 86400000 + 25569;
	const dates = await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), 1, [HEADS, [day(1), "A", 1, 1], [day(2), "B", 2, 1], [day(3), "A", 4, 1]]);
	const months = await createPivot(dates, spec({ rows: [groupField(W, 0, "months")], rect: { r1: 1, c1: 10, r2: 4, c2: 13 } }), parseXml, serialize);
	const feb = await refreshPivots(await withFilter(months.bytes, caption("captionEqual", "equal", "Feb")), parseXml, serialize);
	assert.deepEqual((await grid(feb.bytes, months.sheet)).slice(1), [["Feb", 2], ["Grand Total", 2]]);
});
