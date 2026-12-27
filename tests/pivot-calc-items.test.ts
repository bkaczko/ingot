// Calculated items ("Two" = East + West): refreshed as Excel for the web refreshes them. The numbers here are its own.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";
import { applyEdits } from "../src/xlsx-write";
import { readWorkbook } from "../src/xlsx";
const p = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document, z = (d: Document) => new XMLSerializer().serializeToString(d as never);

const S = "Net Worth";
const ROWS: (string | number)[][] = [["Region", "Kind", "Shop", "Amt", "Cost"], ["East", "A", "x", 10, 1], ["West", "A", "x", 20, 3], ["East", "B", "y", 5, 2], ["North", "B", "x", 7, 4], ["West", "B", "y", 3, 6], ["East", "A", "y", 100, 50], ["North", "A", "y", 1, 9], ["South", "C", "x", 50, 5]];
type Items = [string, string][];
const TWO: Items = [["Two", "East+West"]];
const esc = (t: string) => t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
const edits = (rows: (string | number)[][], from: number) => rows.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMN"[c]}${from + i}`, value })));

/** A pivot table with calculated items as desktop Excel saves them, not worked out yet, refreshed by Ingot. */
async function refreshed(spec: Partial<PivotSpec>, items: Map<number, Items>, o: { fix?: (def: string) => string; more?: (string | number)[][]; cache?: (c: string) => string } = {}) {
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), edits(ROWS, 1), p, z);
	const made = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 9, c2: 14 }, rows: [0], cols: [], values: [{ field: 3, fn: "sum" }], ...spec }, p, z);
	const zip = await JSZip.loadAsync(made.bytes), cn = Object.keys(zip.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!, tn = Object.keys(zip.files).find((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n))!;
	let cache = await zip.file(cn)!.async("string"), def = await zip.file(tn)!.async("string"), list = "";
	for (const [f, its] of items) {
		let k = -1, first = 0;
		cache = cache.replace(/<sharedItems([^>]*)>(.*?)<\/sharedItems>/g, (all, at: string, inner: string) => {
			if (++k !== f) return all;
			first = (inner.match(/<[a-z] /g) ?? []).length;
			return `<sharedItems${at.replace(/count="\d+"/, `count="${first + its.length}"`)}>${inner}${its.map(([n]) => `<s v="${n}" f="1"/>`).join("")}</sharedItems>`;
		});
		list += its.map(([, formula], i) => `<calculatedItem formula="${esc(formula)}"><pivotArea cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference field="${f}" count="1"><x v="${first + i}"/></reference></references></pivotArea></calculatedItem>`).join("");
		k = -1;
		def = def.replace(/<pivotField\b[^>]*?(?:\/>|>.*?<\/pivotField>)/gs, (all) => (++k !== f ? all : all.replace(/((?:<item t="[^>]*>)*)<\/items>/, (_, t: string) => `${its.map((_x, i) => `<item f="1" x="${first + i}"/>`).join("")}${t}</items>`)));
	}
	cache = cache.replace("</cacheFields>", `</cacheFields><calculatedItems count="${(list.match(/<calculatedItem /g) ?? []).length}">${list}</calculatedItems>`);
	if (o.more) cache = cache.replace('ref="J1:N9"', `ref="J1:N${9 + o.more.length}"`);
	zip.file(cn, o.cache ? o.cache(cache) : cache);
	zip.file(tn, o.fix ? o.fix(def) : def);
	let bytes: Uint8Array = await zip.generateAsync({ type: "uint8array" });
	if (o.more) bytes = await applyEdits(bytes, edits(o.more, 10), p, z);
	const { bytes: out, report } = await refreshPivots(bytes, p, z);
	const cells = (await readWorkbook(out, p)).sheets.find((s) => s.name === made.sheet)!.cells, after = await JSZip.loadAsync(out);
	const lines: string[] = [];
	for (let r = 3; r < 40; r++) {
		const line = [..."ABCDEFGH"].map((c) => cells.get(`${c}${r}`)?.value ?? "").map((v) => (typeof v === "number" ? Math.round(v * 1e6) / 1e6 : v)).join(" ").trimEnd();
		if (line) lines.push(line);
	}
	return { lines, skipped: report.skipped, cache: await after.file(cn)!.async("string") };
}
const show = async (...a: Parameters<typeof refreshed>) => { const r = await refreshed(...a); assert.deepEqual(r.skipped, []); return r.lines; };
const only = (f: number, items: Items) => new Map([[f, items]]);

test("a calculated item gets its row, column and place in the totals", async () => {
	const T = only(0, TWO);
	assert.deepEqual(await show({}, T), ["Row Labels Sum of Amt", "East 115", "North 8", "South 50", "West 23", "Two 138", "Grand Total 334"]);
	// Beside kinds it has nothing of, it shows 0.
	assert.deepEqual(await show({ cols: [1] }, T), ["Sum of Amt Column Labels", "Row Labels A B C Grand Total", "East 110 5  115", "North 1 7  8", "South   50 50", "West 20 3  23", "Two 130 8 0 138", "Grand Total 261 23 50 334"]);
	// Inside two other fields it's under every pair of their items, those with no rows too (shop y has no kind C).
	assert.deepEqual(await show({ rows: [2, 1, 0] }, T), ["Row Labels Sum of Amt", "x 117", "A 60", "East 10", "West 20", "Two 30", "B 7", "North 7", "Two 0", "C 50", "South 50", "Two 0", "y 217", "A 201", "East 100", "North 1", "Two 100", "B 16", "East 5", "West 3", "Two 8", "C 0", "Two 0", "Grand Total 334"]);
});

test("calculated items go by how the value is summarised and shown", async () => {
	const T = only(0, TWO), v = (fn: string, as?: unknown) => ({ values: [{ field: 3, fn, ...(as ? { show: as } : {}) }] as never });
	assert.deepEqual((await show({ cols: [1], ...v("min") }, T)).slice(-2), ["Two 30 8 0 0", "Grand Total 1 3 0 0"]);
	assert.deepEqual((await show({ cols: [1], ...v("product") }, T)).slice(-2), ["Two 1020 8 0 0", "Grand Total 20400000 840 0 0"]);
	assert.deepEqual((await show({ cols: [1], ...v("countNums") }, T)).slice(-2), ["Two 3 2 0 5", "Grand Total 7 5 1 13"]);
	assert.deepEqual((await show(v("sum", { as: "runTotal", base: 0 }), T)).slice(-3), ["West 196", "Two 334", "Grand Total"]);
	assert.deepEqual((await show(v("sum", { as: "difference", base: 0, item: "East" }), T)).slice(-3), ["West -92", "Two 23", "Grand Total"]);
	assert.deepEqual((await show({ cols: [1], ...v("sum", { as: "percentOfTotal" }) }, T)).slice(-2), ["Two 0.389222 0.023952 0 0.413174", "Grand Total 0.781437 0.068862 0.149701 1"]);
});

test("where two calculated items cross, the later one decides", async () => {
	const prod: Items = [["Prod", "East*West"]], ab: Items = [["AB", "A-B"]];
	assert.equal((await show({ cols: [1] }, new Map([[0, prod], [1, ab]])))[6], "Prod 2200 15 0 2185 4400");
	assert.equal((await show({ cols: [1] }, new Map([[1, ab], [0, prod]])))[6], "Prod 2200 15 0 1785 4000");
});

test("hidden items, filters and calculated items", async () => {
	// A hidden calculated item is left out of the table and its totals, and others may still use it.
	const hide = (d: string) => d.replace('<item f="1" x="4"/>', '<item f="1" h="1" x="4"/>');
	assert.deepEqual((await show({ cols: [1] }, only(0, [["Two", "East+West"], ["Three", "Two+North"]]), { fix: hide })).slice(-2), ["Three 131 15 0 146", "Grand Total 262 30 50 342"]);
	// Filtered to shop y, kind C stays for the calculated item alone.
	const page = (d: string) => d.replace('fld="2"', 'fld="2" item="1"');
	assert.deepEqual((await show({ cols: [1], pages: [2] }, only(0, TWO), { fix: page })).slice(-5), ["East 100 5  105", "North 1   1", "West  3  3", "Two 100 8 0 108", "Grand Total 201 16 0 217"]);
	// Over the table, showing all, its calculated items don't count.
	assert.deepEqual(await show({ rows: [1], pages: [0] }, only(0, TWO)), ["Row Labels Sum of Amt", "A 131", "B 15", "C 50", "Grand Total 196"]);
});

test("formulas of calculated items read as Excel reads them", async () => {
	const last = async (items: Items) => (await show({}, only(0, items))).slice(5);
	assert.deepEqual(await last([["Next", "Region[-1]"], ["Second", "Region[2]"], ["Third", "Region[East]*2"]]), ["Next 23", "Second 8", "Third 230", "Grand Total 457"]);
	assert.deepEqual(await last([["Late", "Early*2"], ["Early", "'East'*10%"]]), ["Late 23", "Early 11.5", "Grand Total 230.5"]);
	assert.deepEqual(await last([["Me", "Me+1"]]), ["Me #REF!", "Grand Total #REF!"]);
	assert.deepEqual(await last([["Word", 'IF(East>1,"yes","no")'], ["Bool", "East>West"]]), ["Word #VALUE!", "Bool 1", "Grand Total #VALUE!"]);
});

test("new data beside calculated items: theirs keep their places and new items go last", async () => {
	const r = await refreshed({ rows: [1, 0] }, only(0, TWO), { more: [["Alps", "D", "z", 9, 1], ["East", "D", "x", 4, 1]] });
	assert.deepEqual(r.skipped, []);
	assert.deepEqual(r.lines.slice(-6), ["Two 0", "D 17", "East 4", "Two 4", "Alps 9", "Grand Total 351"]);
	assert.match(r.cache, /<sharedItems count="6"><s v="East"\/><s v="West"\/><s v="North"\/><s v="South"\/><s v="Two" f="1"\/><s v="Alps"\/><\/sharedItems>/);
});

test("calculated items Excel wouldn't allow, or Ingot can't read, are left as they are with the reason", async () => {
	const why = async (spec: Partial<PivotSpec>, items: Items) => (await refreshed(spec, only(0, items))).skipped.join();
	assert.match(await why({ values: [{ field: 3, fn: "average" }] }, TWO), /only go with Sum, Count, Max, Min and Product/);
	assert.match(await why({}, [["Bad", "Eastt+1"]]), /"Bad" refers to "Eastt", which isn't one of its items/);
	assert.match(await why({}, [["Bad", "Kind[A]"]]), /"Bad" goes by the field Kind, not its own/);
	assert.match(await why({}, [["Bad", "Region[9]"]]), /"Bad" refers to an item that isn't there/);
	assert.match((await refreshed({}, only(0, TWO), { more: [["two", "A", "x", 9, 1]] })).skipped.join(), /an item with the name of its calculated item "Two"/);
	assert.match((await refreshed({ rows: [1], pages: [0] }, only(0, TWO), { fix: (d) => d.replace('fld="0"', 'fld="0" item="4"') })).skipped.join(), /a calculated item is picked in its filter/);
});

/** A pivot table Ingot makes with calculated items, then changes, as its lines; and its parts. */
async function made(spec: Partial<PivotSpec>, change?: (s: PivotSpec) => PivotSpec) {
	const rows = ROWS.map((r, i) => [...r.slice(0, 4), i === 0 ? "Year" : i % 2 ? 2024 : 2025]);
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), edits(rows, 1), p, z);
	const m = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 9, c2: 14 }, rows: [0], cols: [], values: [{ field: 3, fn: "sum" }], ...spec }, p, z);
	let bytes = m.bytes;
	if (change) {
		const got = await pivotFieldsAt(bytes, m.sheet, 3, 1, p, z);
		if (typeof got === "string") throw new Error(got);
		bytes = (await changePivot(bytes, m.sheet, 3, 1, change(got.spec), p, z)).bytes;
	}
	const again = await refreshPivots(bytes, p, z);
	assert.deepEqual([again.report.skipped, again.report.changed, again.report.relaid], [[], 0, []]);
	const cells = (await readWorkbook(bytes, p)).sheets.find((s) => s.name === m.sheet)!.cells, zip = await JSZip.loadAsync(bytes);
	const lines = Array.from({ length: 20 }, (_, r) => [..."ABCDEFGH"].map((c) => cells.get(`${c}${r + 3}`)?.value ?? "").join(" ").trimEnd()).filter(Boolean);
	const part = async (re: RegExp) => zip.file(Object.keys(zip.files).find((n) => re.test(n))!)!.async("string");
	return { lines, cache: await part(/pivotCacheDefinition\d+\.xml$/), def: await part(/pivotTables\/pivotTable\d+\.xml$/) };
}
const coasts = { field: 0, name: "Two", formula: "=East+West" };

test("calculated items made in Ingot, and a table with them changed", async () => {
	assert.deepEqual((await made({ items: [coasts] })).lines, ["Row Labels Sum of Amt", "East 115", "North 8", "South 50", "West 23", "Two 138", "Grand Total 334"]);
	const two = await made({ items: [coasts] }, (s) => ({ ...s, cols: [1], items: [...s.items!, { field: 1, name: "AB", formula: "A-B" }] }));
	assert.deepEqual(two.lines, ["Sum of Amt Column Labels", "Row Labels A B C AB Grand Total", "East 110 5  105 220", "North 1 7  -6 2", "South   50 0 50", "West 20 3  17 40", "Two 130 8 0 122 260", "Grand Total 261 23 50 238 572"]);
	assert.match(two.cache, /<calculatedItems count="2"><calculatedItem formula="East\+West">/);
	assert.deepEqual((await made({ items: [coasts] }, (s) => ({ ...s, items: [] }))).lines.slice(-2), ["West 23", "Grand Total 196"]);
	// Sorted, it goes where its label or total puts it.
	assert.deepEqual((await made({ items: [coasts], sorts: [{ field: 0, down: true }] })).lines.slice(1, 4), ["West 23", "Two 138", "South 50"]);
	assert.deepEqual((await made({ items: [coasts], sorts: [{ field: 0, down: true, measure: 0 }] })).lines.slice(1, 4), ["Two 138", "East 115", "South 50"]);
});

test("a calculated item of numbers, and one whose field isn't in the table, are written as Excel wants them", async () => {
	const years = await made({ cols: [4], items: [{ field: 4, name: "Change", formula: "='2025'-'2024'" }] });
	assert.equal(years.lines[2], "East 15 100 85 200");
	// Excel repairs a file that says such a column has only numbers, and one that doesn't list the items of a field left out.
	assert.match(years.cache, /<sharedItems containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="2024" maxValue="2025" count="3">/);
	const off = await made({ items: [coasts] }, (s) => ({ ...s, rows: [1] }));
	assert.deepEqual(off.lines, ["Row Labels Sum of Amt", "A 131", "B 15", "C 50", "Grand Total 196"]);
	assert.match(off.def, /<pivotFields count="5"><pivotField showAll="0"><items count="6">.*?<item f="1" x="4"\/>/);
	// Back in the table, it's there again.
	assert.ok((await made({ rows: [1, 0], items: [coasts] })).lines.includes("Two 130"));
});

test("calculated items that can't be are refused with the reason", async () => {
	const no = (spec: Partial<PivotSpec>, why: RegExp) => assert.rejects(made({ items: [coasts], ...spec }), why);
	await no({ values: [{ field: 3, fn: "average" }] }, /only go with/);
	await no({ values: [{ field: 3, fn: "sum" }, { field: 3, fn: "max" }] }, /only once/);
	await no({ rows: [1], pages: [0] }, /can't be a filter over the pivot table/);
	await no({ cols: [4], numberGroups: [{ field: 4, step: 10 }] }, /can't have grouped fields/);
	await no({ items: [{ field: 0, name: "west", formula: "East" }] }, /already has an item named west/);
	await no({ items: [{ field: 0, name: "Q", formula: "Eest*2" }] }, /Calculated item Q refers to "Eest", which isn't one of its items/);
	await no({ items: [{ field: 0, name: " ", formula: "East" }] }, /Give Region's calculated item a name/);
	await no({ items: [{ field: 0, name: "Q", formula: "=" }] }, /Fill in Q's formula/);
});

test("a calculated item saved without a formula stays empty, as in Excel", async () => {
	const none = (c: string) => c.replace('<calculatedItem formula="0">', "<calculatedItem>");
	const items: Items = [["Two", "East+West"], ["Formula1", "0"]];
	const r = await refreshed({}, only(0, items), { cache: none });
	assert.deepEqual([r.skipped, r.lines], [[], ["Row Labels Sum of Amt", "East 115", "North 8", "South 50", "West 23", "Two 138", "Formula1", "Grand Total 334"]]);
	// Another formula takes it as 0.
	assert.ok((await show({}, only(0, [["Formula1", "0"], ["Plus", "Formula1+East"]]), { cache: none })).includes("Plus 115"));
});

test("calculated fields beside calculated items go by the sums of the fields they read, as in Excel", async () => {
	const calculated = [{ name: "Part", formula: "Amt*Cost/100" }], values: PivotSpec["values"] = [{ field: 3, fn: "sum" }, { field: 4, fn: "sum" }, { field: 5, fn: "sum" }];
	const lines = await show({ values, calculated }, only(0, TWO)), num = (at: string) => lines.find((l) => l.startsWith(at))!.split(" ").slice(-3).map(Number);
	for (const at of ["East", "West", "Two", "Grand Total"]) { const [amt, cost, part] = num(at); assert.ok(Math.abs(part! - amt! * cost! / 100) < 1e-6, at); }
	assert.deepEqual(num("Two").slice(0, 2), [0, 1].map((i) => num("East")[i]! + num("West")[i]!));
	// Its fields needn't be values of the table.
	assert.deepEqual((await show({ values: [{ field: 5, fn: "sum" }], calculated }, only(0, TWO))).map((l) => l.split(" ").pop()), ["Part", ...lines.slice(-6).map((l) => l.split(" ").pop())]);
	assert.match((await refreshed({ values, calculated: [{ name: "Part", formula: "Region+Amt" }] }, only(0, TWO))).skipped.join(), /a calculated field that reads one of its rows or columns/);
});
