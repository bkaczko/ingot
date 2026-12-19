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

	// A price changed in Ingot, and a new name: its value changes, and the new item is reported for Excel to lay out.
	const edited = await applyEdits(bytes, [{ sheet: "Sheet1", ref: "C3", value: 250 }, { sheet: "Sheet1", ref: "A6", value: "X9" }], parseXml, serialize);
	const again = await refreshPivots(edited, parseXml, serialize);
	assert.equal(await value(again.bytes, "Sheet2", "C5"), 250);
	assert.deepEqual(again.report.newItems, ["Name: X9"]);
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
	const total = await value(both.bytes, "Pie Charts", "B11");
	assert.ok(typeof total === "number" && total > 25);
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
