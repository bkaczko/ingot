import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { refreshPivots } from "../src/pivot-refresh";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (doc: Document) => new XMLSerializer().serializeToString(doc as never);
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const value = async (bytes: Uint8Array, sheet: string, ref: string) => (await readWorkbook(bytes, parseXml)).sheets.find((s) => s.name === sheet)!.cells.get(ref)?.value ?? null;

test("Refresh works a pivot table's values out again from its cells, as Excel does", async () => {
	// Its first price was changed to 101 after Excel last refreshed: the table still shows 100.
	const before = fixture("pivot-stale.xlsx");
	assert.equal(await value(before, "Sheet2", "C4"), 100);
	const { bytes, report } = await refreshPivots(before, parseXml, serialize);
	assert.deepEqual([report.tables, report.changed, report.skipped, report.newItems], [1, 1, [], []]);
	assert.equal(await value(bytes, "Sheet2", "C4"), 101);
	// Excel reads the cells again on open, so its own copy of the records catches up.
	const zip = await JSZip.loadAsync(bytes);
	assert.match(await zip.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"), /refreshOnLoad="1"/);

	// A price changed in Ingot, and a new name: its value changes, and the new item gets a row, sorted in.
	const edited = await applyEdits(bytes, [{ sheet: "Sheet1", ref: "C3", value: 250 }, { sheet: "Sheet1", ref: "A6", value: "X9" }], parseXml, serialize);
	const again = await refreshPivots(edited, parseXml, serialize);
	assert.deepEqual([again.report.newItems, again.report.relaid], [[], ["PivotTable1"]]);
	const sheet = (await readWorkbook(again.bytes, parseXml)).sheets.find((x) => x.name === "Sheet2")!;
	assert.ok([...sheet.cells.values()].some((c) => c.value === "X9") && [...sheet.cells.values()].some((c) => c.value === 250));
	// Up to date: nothing changes.
	assert.equal((await refreshPivots(again.bytes, parseXml, serialize)).report.changed, 0);
});

test("Refresh matches what Excel showed for pivot tables grouped by date and by number range", async () => {
	for (const name of ["pivot-dategroup.xlsx", "pivot-numgroup.xlsx"]) {
		const { report } = await refreshPivots(fixture(name), parseXml, serialize, { fromCache: true });
		assert.ok(report.tables >= 1, name);
		assert.deepEqual(report.skipped, [], name);
		assert.equal(report.changed, 0, name);
	}
});

test("a pivot table's slicer filters it: the pick is saved and the pivot table refreshed", async () => {
	const { pickPivotSlicer } = await import("../src/pivot-refresh");
	// Slicer_Team shows team 1 picked; PivotTable2 counts its events (25 in all).
	const before = fixture("pivot-slicer.xlsx");
	assert.equal(await value(before, "Pie Charts", "B11"), 25);
	const both = await pickPivotSlicer(before, "Slicer_Team", [0, 1], parseXml, serialize);
	// Events only the other team has get rows, and the total is under them.
	const wb = await readWorkbook(both.bytes, parseXml), table = wb.pivots!.find((p) => p.sheet === "Pie Charts" && p.ref.startsWith("A3:"))!;
	const end = Number(/\d+$/.exec(table.ref)![0]);
	assert.ok(end > 11, table.ref);
	assert.deepEqual([await value(both.bytes, "Pie Charts", `A${end}`), await value(both.bytes, "Pie Charts", `B${end}`)], ["Grand Total", 39]);
	const zip = await JSZip.loadAsync(both.bytes);
	assert.match(await zip.file("xl/slicerCaches/slicerCache1.xml")!.async("string"), /<i x="0" s="1"\/><i x="1" s="1"\/><i x="2" nd="1"\/>/);
	assert.match(await zip.file("xl/pivotTables/pivotTable2.xml")!.async("string"), /<item x="0"\/><item x="1"\/><item h="1" x="2"\/>/);
	// Back to team 1 alone: Excel's values again.
	const back = await pickPivotSlicer(both.bytes, "Slicer_Team", [1], parseXml, serialize);
	for (const [ref, v] of [["B4", 2], ["B5", 5], ["B11", 25]] as const) assert.equal(await value(back.bytes, "Pie Charts", ref), v);
});

test("Show values as: each kind worked out as Excel shows it, empty cells and missing base items included", async () => {
	// Rows 5-10: Boston, NYC (East), Fargo (North), LA, Reno, SF (West); row 11 the grand total. Columns C-E: Feb, Jan,
	// Mar; F the grand total. Reno has no Feb.
	const { bytes, report } = await refreshPivots(fixture("pivot-showas.xlsx"), parseXml, serialize);
	assert.deepEqual(report.skipped, []);
	const at = async (sheet: string, ref: string) => value(bytes, sheet, ref);
	const near = async (sheet: string, ref: string, want: number) => {
		const v = await at(sheet, ref);
		assert.ok(typeof v === "number" && Math.abs(v - want) < 5e-5, `${sheet}!${ref}: ${String(v)}, not ${want}`);
	};
	// An item with nothing counts as 0 against its total.
	await near("row", "C9", 0);
	await near("col", "C9", 0);
	await near("index", "D9", 2.6767);
	// % of Feb: Reno has no Feb, so its row is empty; the grand total column has no month to compare.
	await near("pctMonth", "D5", 0.4833);
	await near("pctMonth", "D11", 0.9627);
	for (const ref of ["C9", "D9", "E9", "F5"]) assert.equal(await at("pctMonth", ref), null, ref);
	// Difference from Jan: an empty Feb is 0 less its Jan; as a %, #NULL!.
	assert.equal(await at("diffMonth", "C9"), -51);
	assert.equal(await at("pdiffMonth", "C9"), "#NULL!");
	await near("pdiffMonth", "C8", -26);
	assert.equal(await at("pdiffMonth", "D5"), null);
	// % of the next month: the last is its own (100%).
	assert.equal(await at("pctNext", "E5"), 1);
	assert.equal(await at("pctNext", "C9"), "#NULL!");
	// % of NYC, by city: NYC is only in East, so the other regions' cities show #N/A.
	await near("pctCity", "C5", -3.75);
	assert.equal(await at("pctCity", "C6"), 1);
	assert.equal(await at("pctCity", "C7"), "#N/A");
	// Difference from West, by region: East's and North's cities have no West row.
	assert.equal(await at("diffRegion", "C5"), "#N/A");
	assert.equal(await at("diffRegion", "C8"), null);
	// Running totals by month and, within each region, by city.
	assert.equal(await at("runMonth", "C9"), 0);
	assert.equal(await at("runCity", "C6"), 44);
	assert.equal(await at("runCity", "C7"), 53);

	// Excel 2010's kinds.
	const x14 = (await refreshPivots(fixture("pivot-showas-x14.xlsx"), parseXml, serialize)).bytes;
	const at14 = async (sheet: string, ref: string) => value(x14, sheet, ref);
	const near14 = async (sheet: string, ref: string, want: number) => {
		const v = await at14(sheet, ref);
		assert.ok(typeof v === "number" && Math.abs(v - want) < 5e-5, `${sheet}!${ref}: ${String(v)}, not ${want}`);
	};
	await near14("total", "C5", 1.3636); // % of parent row
	await near14("total", "C9", 0);
	assert.equal(await at14("total", "C11"), 1);
	await near14("row", "C5", 0.3727); // % of parent column
	await near14("col", "C8", 0.3472); // % of parent total (region)
	assert.equal(await at14("col", "C11"), null);
	assert.equal(await at14("index", "D8"), 3); // rank largest to smallest, by city
	assert.equal(await at14("index", "C9"), null);
	await near14("runMonth", "D10", 0.8674); // % running total, by month
	assert.equal(await at14("runCity", "C10"), 3); // rank smallest to largest, by month
});

test("calculated fields: worked out from the sums, as Excel does, not record by record", async () => {
	const { salesPivot, withCalcField } = await import("./pivot-book");
	// Rows by region; Sum of Amt and Sum of Qty in B and C; the calculated field in D.
	const made = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }, { field: 4, fn: "sum" }] }, parseXml, serialize);
	const bytes = await withCalcField(made.bytes, "Per unit", "Amt/ Qty", { sheet: made.sheet, ref: "D4" }, parseXml, serialize);
	const { bytes: out, report } = await refreshPivots(bytes, parseXml, serialize);
	assert.deepEqual(report.skipped, []);
	// East 3/4; North (5+8+2)/(1+3+6); South 13/7; the grand total 31/21 (not the sum of the rows).
	const got = await Promise.all(["D5", "D6", "D7", "D8"].map((r) => value(out, made.sheet, r)));
	assert.deepEqual(got, [3 / 4, 15 / 10, 13 / 7, 31 / 21]);
	assert.equal((await refreshPivots(out, parseXml, serialize)).report.changed, 0);
	// Another calculated field can be named, and division by a zero sum is #DIV/0!.
	const two = await withCalcField(bytes, "Twice", "'Per unit'*2+0/(Qty-Qty)", { sheet: made.sheet, ref: "E4" }, parseXml, serialize);
	const r2 = await refreshPivots(two, parseXml, serialize);
	assert.equal(await value(r2.bytes, made.sheet, "E5"), "#DIV/0!");
	// A field it doesn't have, or a function Ingot can't work out: left for Excel.
	const bad = await withCalcField(made.bytes, "Odd", "Amt*Price", { sheet: made.sheet, ref: "D4" }, parseXml, serialize);
	assert.match((await refreshPivots(bad, parseXml, serialize)).report.skipped[0] ?? "", /"Odd" refers to "Price"/);
	const fn = await withCalcField(made.bytes, "Odd", "VLOOKUP(Amt,1,2)", { sheet: made.sheet, ref: "D4" }, parseXml, serialize);
	assert.match((await refreshPivots(fn, parseXml, serialize)).report.skipped[0] ?? "", /uses VLOOKUP/);
});

test("calculated fields: formulas as Excel saves them", async () => {
	const { parseCalc, evalCalc } = await import("../src/pivot-refresh");
	const fields = ["Name", "Field A", "Field B", "b", "c"];
	const sums = [0, 24, 6, 54, 63];
	const run = (f: string) => {
		const n = parseCalc(f, fields);
		if (typeof n === "string") return n;
		return evalCalc(n, (i) => sums[i]!);
	};
	assert.equal(run("'Field A'*20"), 480);
	assert.equal(run("SUM('Field A', 'Field B')"), 30);
	assert.equal(run("'Name'*2"), 0);
	assert.equal(run("2/0"), "#DIV/0!");
	assert.equal(run("  b* c"), 3402);
	assert.equal(run("IF(b>c,1,-1)+ROUND(c/b,2)*100"), 116);
	assert.equal(run("-b^2"), 2916);
	assert.equal(run("50%*b"), 27);
	assert.match(String(run("b*(c")), /bracket/);
});

test("value and top-10 filters: each item's total decides what shows, within each outer item", async () => {
	const { salesPivot, withFilter, valueFilterXml } = await import("./pivot-book");
	// Regions' Sum of Amt: East 3, North 15, South 13.
	const one = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const greater = (n: number) => valueFilterXml(0, "valueGreaterThan", 0, `<customFilters><customFilter operator="greaterThan" val="${n}"/></customFilters>`);
	// Every region passes "more than 2": what's shown is right, nothing to report.
	const passing = await withFilter(one.bytes, greater(2));
	let r = await refreshPivots(passing, parseXml, serialize);
	assert.deepEqual([r.report.changed, r.report.refiltered, r.report.skipped], [0, [], []]);
	// East's Amt edited to 1: it no longer passes "more than 2". Its row goes and the total leaves it out.
	r = await refreshPivots(await applyEdits(passing, [{ sheet: "Net Worth", ref: "M5", value: 1 }], parseXml, serialize), parseXml, serialize);
	const shown = async () => (await Promise.all(["A4", "A5", "A6", "A7", "B6"].map((ref) => value(r.bytes, one.sheet, ref)))).join();
	assert.deepEqual([r.report.refiltered, r.report.relaid, await shown()], [[], ["PivotTable1"], "North,South,Grand Total,,28"]);
	assert.equal((await refreshPivots(r.bytes, parseXml, serialize)).bytes, r.bytes);
	// Top 2 regions shown when all three are: East goes, and isn't in the total.
	r = await refreshPivots(await withFilter(one.bytes, valueFilterXml(0, "count", 0, `<top10 val="2" filterVal="2"/>`)), parseXml, serialize);
	assert.deepEqual([r.report.refiltered, await shown()], [[], "North,South,Grand Total,,28"]);
	// The top 10 of three: all of them.
	r = await refreshPivots(await withFilter(one.bytes, valueFilterXml(0, "count", 0, `<top10 val="10" filterVal="10"/>`)), parseXml, serialize);
	assert.deepEqual([r.report.refiltered, r.report.changed], [[], 0]);
	// The top 50 percent: North (15 of 31), then South gets there.
	r = await refreshPivots(await withFilter(one.bytes, valueFilterXml(0, "percent", 0, `<top10 percent="1" val="50" filterVal="50"/>`)), parseXml, serialize);
	assert.deepEqual([r.report.refiltered, await shown()], [[], "North,South,Grand Total,,28"]);
	// The bottom items making up a sum of 3: East alone.
	r = await refreshPivots(await withFilter(one.bytes, valueFilterXml(0, "sum", 0, `<top10 top="0" val="3" filterVal="3"/>`)), parseXml, serialize);
	assert.deepEqual([r.report.refiltered, await value(r.bytes, one.sheet, "A4"), await value(r.bytes, one.sheet, "B5")], [[], "East", 3]);
	// Between 4 and 14: South only... North is 15.
	r = await refreshPivots(await withFilter(one.bytes, valueFilterXml(0, "valueBetween", 0, `<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="4"/><customFilter operator="lessThanOrEqual" val="14"/></customFilters>`)), parseXml, serialize);
	assert.deepEqual([r.report.refiltered, await value(r.bytes, one.sheet, "A4"), await value(r.bytes, one.sheet, "B5")], [[], "South", 13]);

	// On the inner field, the top 1 kind within each region: North B (8 of 15), South B (12), East A.
	const nested = await salesPivot({ rows: [0, 1], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	r = await refreshPivots(await withFilter(nested.bytes, valueFilterXml(1, "count", 0, `<top10 val="1" filterVal="1"/>`)), parseXml, serialize);
	assert.deepEqual([r.report.refiltered, r.report.relaid], [[], ["PivotTable1"]]);
	// Each region's line shows its kinds that pass: North's is B alone, 8.
	assert.deepEqual(await Promise.all(["A4", "A5", "A6", "B6", "A7", "B7", "A8", "A9", "A10", "B10"].map((ref) => value(r.bytes, nested.sheet, ref))), ["East", "A", "North", 8, "B", 8, "South", "B", "Grand Total", 23]);
});

test("calculated items are still left for Excel", async () => {
	const { salesPivot } = await import("./pivot-book");
	const one = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const zip = await JSZip.loadAsync(one.bytes);
	const def = await zip.file("xl/pivotTables/pivotTable1.xml")!.async("string");
	zip.file("xl/pivotTables/pivotTable1.xml", def.replace('<item t="default"/>', '<item f="1" x="3"/><item t="default"/>'));
	const { report } = await refreshPivots(await zip.generateAsync({ type: "uint8array" }), parseXml, serialize);
	assert.match(report.skipped[0] ?? "", /calculated items/);
});

test("a column only a calculated field reads, renamed: left for Excel rather than read as 0", async () => {
	const { salesPivot, withCalcField } = await import("./pivot-book");
	const made = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const bytes = await withCalcField(made.bytes, "Per unit", "Amt/ Qty", { sheet: made.sheet, ref: "C4" }, parseXml, serialize);
	assert.deepEqual((await refreshPivots(bytes, parseXml, serialize)).report.skipped, []);
	const renamed = await applyEdits(bytes, [{ sheet: "Net Worth", ref: "N1", value: "Units" }], parseXml, serialize);
	assert.match((await refreshPivots(renamed, parseXml, serialize)).report.skipped[0] ?? "", /renamed or removed/);
});

/** A pivot table Ingot makes of these cells (J1 on Net Worth), its definition and cache then changed as given. */
async function pivotOf(rows: (string | number | null)[][], spec: { rows: number[]; cols?: number[]; pages?: number[]; values: { field: number; fn: "sum" | "average" | "count" | "countNums" | "max" }[] }, change?: { def?: (x: string) => string; cache?: (x: string) => string }) {
	const { createPivot } = await import("../src/pivot-create");
	const data = await applyEdits(fixture("openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((v, j) => ({ sheet: "Net Worth", ref: `${"JKLM"[j]}${i + 1}`, value: v }))), parseXml, serialize);
	const { bytes, sheet } = await createPivot(data, { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: rows.length, c2: 9 + rows[0]!.length }, cols: [], ...spec }, parseXml, serialize);
	const zip = await JSZip.loadAsync(bytes);
	for (const [name, f] of [["xl/pivotTables/pivotTable1.xml", change?.def], ["xl/pivotCache/pivotCacheDefinition1.xml", change?.cache]] as const) if (f) zip.file(name, f(await zip.file(name)!.async("string")));
	return { bytes: await zip.generateAsync({ type: "uint8array" }), sheet };
}

test("an error among a pivot table's values shows as its value, as in Excel; a count counts it, and text that reads like one isn't one", async () => {
	const { bytes, sheet } = await pivotOf([["Region", "Amt"], ["North", 5], ["North", 7], ["South", 2]], { rows: [0], values: (["sum", "average", "count", "countNums"] as const).map((fn) => ({ field: 1, fn })) });
	const row = async (b: Uint8Array, r: number) => Promise.all(["B", "C", "D", "E"].map((c) => value(b, sheet, `${c}${r}`)));
	const bad = (await refreshPivots(await applyEdits(bytes, [{ sheet: "Net Worth", ref: "K3", formula: "1/0", value: "#DIV/0!" }], parseXml, serialize), parseXml, serialize)).bytes;
	assert.deepEqual([await row(bad, 5), await row(bad, 6), await row(bad, 7)], [["#DIV/0!", "#DIV/0!", 2, 1], [2, 2, 1, 1], ["#DIV/0!", "#DIV/0!", 3, 2]]);
	assert.equal((await readWorkbook(bad, parseXml)).sheets.find((s) => s.name === sheet)!.cells.get("B5")!.error, true);
	const words = (await refreshPivots(await applyEdits(bytes, [{ sheet: "Net Worth", ref: "K3", value: "#DIV/0!" }], parseXml, serialize), parseXml, serialize)).bytes;
	assert.deepEqual(await row(words, 5), [5, 5, 2, 1]);
	// Shown as a % of the total or a running total, it stays one.
	for (const [showAs, want] of [["percentOfTotal", ["#DIV/0!", "#DIV/0!", "#DIV/0!"]], ["runTotal", ["#DIV/0!", "#DIV/0!"]]] as const) {
		const as = await pivotOf([["Region", "Amt"], ["North", 5], ["South", 2]], { rows: [0], values: [{ field: 1, fn: "sum" }] }, { def: (x) => x.replace('<dataField name="Sum of Amt"', `<dataField name="Sum of Amt" showDataAs="${showAs}"`) });
		const b = (await refreshPivots(await applyEdits(as.bytes, [{ sheet: "Net Worth", ref: "K2", formula: "1/0", value: "#DIV/0!" }], parseXml, serialize), parseXml, serialize)).bytes;
		assert.deepEqual(await Promise.all(want.map((_, i) => value(b, as.sheet, `B${4 + i}`))), [...want], showAs);
	}
	// A calculated field's sums take the error too.
	const { calcField } = await import("../src/pivot-refresh");
	const calc = calcField(1, ["Amt", "Twice"], [null, "Amt*2"], [0, 1]);
	assert.ok(typeof calc !== "string");
	assert.equal(calc.run([[3], Object.assign(["#N/A"], { errors: new Set([0]) })]), "#N/A");
	assert.equal(calc.run([[3], ["#N/A"]]), 6);
});

test("dates grouped by a number of days are counted into their groups from the first day", async () => {
	const items = ["&lt;1/1/2024", "1/1/2024 - 1/7/2024", "1/8/2024 - 1/14/2024", "1/15/2024 - 1/16/2024", "&gt;1/16/2024"];
	const { bytes, sheet } = await pivotOf([["Day", "Amt"], [45292, 1], [45298, 2], [45299, 4], [45306, 16]], { rows: [0], values: [{ field: 1, fn: "sum" }] }, {
		cache: (x) => x.replace(/<cacheField name="Day".*?<\/cacheField>/, `<cacheField name="Day" numFmtId="14"><sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0"/><fieldGroup base="0"><rangePr groupBy="days" startDate="2024-01-01T00:00:00" endDate="2024-01-16T00:00:00" groupInterval="7"/><groupItems count="5">${items.map((i) => `<s v="${i}"/>`).join("")}</groupItems></fieldGroup></cacheField>`),
		def: (x) => x.replace(/<items count.*?<\/items>/, `<items count="6">${items.map((_, i) => `<item x="${i}"/>`).join("")}<item t="default"/></items>`).replace(/<rowItems.*?<\/rowItems>/, '<rowItems count="4"><i><x v="1"/></i><i><x v="2"/></i><i><x v="3"/></i><i t="grand"><x/></i></rowItems>'),
	});
	const r = await refreshPivots(bytes, parseXml, serialize);
	assert.deepEqual(await Promise.all(["B4", "B5", "B6", "B7"].map((c) => value(r.bytes, sheet, c))), [3, 4, 16, 23]);
	assert.deepEqual(r.report.newItems, []);
	// A day past the last group is new to Excel, which adds a group for it.
	const later = await refreshPivots(await applyEdits(bytes, [{ sheet: "Net Worth", ref: "J2", value: 45400 }], parseXml, serialize), parseXml, serialize);
	assert.deepEqual(later.report.newItems, ["Day: 45400"]);
});

test("a slicer on a filter field changes the filter's own pick and what its cell says", async () => {
	const { pickPivotSlicer } = await import("../src/pivot-refresh");
	const { bytes, sheet } = await pivotOf([["Region", "Kind", "Amt"], ["North", "A", 5], ["South", "B", 12], ["North", "B", 8], ["East", "A", 3]], { rows: [1], pages: [0], values: [{ field: 2, fn: "sum" }] }, { def: (x) => x.replace('<pageField fld="0"', '<pageField fld="0" item="1"') });
	const zip = await JSZip.loadAsync(bytes);
	const tab = new RegExp(`<sheet [^>]*name="${sheet}"[^>]*>`).exec(await zip.file("xl/workbook.xml")!.async("string"))![0];
	zip.file("xl/slicerCaches/slicerCache1.xml", `<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="S" sourceName="Region"><pivotTables><pivotTable tabId="${/sheetId="(\d+)"/.exec(tab)![1]}" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="1"><items count="3"><i x="2"/><i x="0" s="1"/><i x="1"/></items></tabular></data></slicerCacheDefinition>`);
	const start = await zip.generateAsync({ type: "uint8array" });
	// The grand total, wherever the kinds left put it.
	const total = async (b: Uint8Array) => { const cells = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!.cells; return cells.get([...cells].find(([, c]) => c.value === "Grand Total")![0].replace("A", "B"))!.value; };
	const pick = async (items: number[]) => {
		const { bytes: b } = await pickPivotSlicer(start, "S", items, parseXml, serialize);
		const def = await (await JSZip.loadAsync(b)).file("xl/pivotTables/pivotTable1.xml")!.async("string");
		return [await value(b, sheet, "B1"), await total(b), /<pageField [^>]*?( item="\d+")?(?: hier="-1")?\/>/.exec(def)![1]?.trim(), (def.match(/ h="1"/g) ?? []).length, def.includes("multipleItemSelectionAllowed")];
	};
	assert.deepEqual(await pick([1]), ["South", 12, 'item="2"', 0, false]);
	assert.deepEqual(await pick([1, 2]), ["(Multiple Items)", 15, undefined, 1, true]);
	assert.deepEqual(await pick([0, 1, 2]), ["(All)", 28, undefined, 0, false]);
});

test("line breaks in items and headings match, as Excel saves them", async () => {
	const { bytes, sheet } = await pivotOf([["Re\ngion", "Amt"], ["No\nrth", 5], ["South", 2]], { rows: [0], values: [{ field: 1, fn: "sum" }] });
	assert.equal(await value(bytes, sheet, "B4"), 5);
	const cache = await (await JSZip.loadAsync(bytes)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
	assert.match(cache, /<cacheField name="Re_x000a_gion"/);
	assert.match(cache, /<s v="No_x000a_rth"\/>/);
	const r = await refreshPivots(await applyEdits(bytes, [{ sheet: "Net Worth", ref: "K2", value: 6 }], parseXml, serialize), parseXml, serialize);
	assert.deepEqual([await value(r.bytes, sheet, "B4"), r.report.newItems, r.report.skipped], [6, [], []]);
});

test("items that come together for the first time are reported when Ingot can't lay the pivot table out, but not under a collapsed or a new item", async () => {
	const rows = [["Region", "Kind", "Amt"], ["North", "A", 5], ["South", "B", 12], ["North", "B", 8], ["East", "A", 3]];
	const spec = { rows: [0, 1], values: [{ field: 2, fn: "sum" as const }] };
	// The classic layout with compact fields: Ingot leaves its rows as they are.
	const { bytes } = await pivotOf(rows, spec, { def: (x) => x.replace("<pivotTableDefinition ", '<pivotTableDefinition gridDropZones="1" ') });
	const newItems = async (b: Uint8Array, ref: string, v: string) => (await refreshPivots(await applyEdits(b, [{ sheet: "Net Worth", ref, value: v }], parseXml, serialize), parseXml, serialize)).report.newItems;
	assert.deepEqual(await newItems(bytes, "K5", "B"), ["Region > Kind: East > B"]);
	assert.deepEqual(await newItems(bytes, "K5", "C"), ["Kind: C"]);
	// East collapsed: its line has none under it.
	const closed = await pivotOf(rows, spec, { def: (x) => x.replace('<item x="2"/>', '<item sd="0" x="2"/>').replace(/<i><x\/><\/i><i r="1"><x\/><\/i>/, "<i><x/></i>") });
	assert.match(await (await JSZip.loadAsync(closed.bytes)).file("xl/pivotTables/pivotTable1.xml")!.async("string"), /<rowItems count="\d+"><i><x\/><\/i><i><x v="1"\/><\/i>/);
	assert.deepEqual(await newItems(closed.bytes, "K5", "B"), []);
});
