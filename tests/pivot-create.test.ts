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
	assert.equal(badPivot({ sheet: "S", rect, rows: [0], cols: [1], values: [{ field: 2, fn: "sum" }, { field: 2, fn: "max" }] }, h), null);
	assert.equal(badPivot({ sheet: "S", rect, rows: [0], cols: [1, 2], values: [{ field: 2, fn: "sum" }] }, h), null);
	assert.match(badPivot({ sheet: "S", rect, rows: [0, 1], cols: [1], values: [{ field: 2, fn: "sum" }] }, h) ?? "", /Kind is picked twice/);
	assert.match(badPivot({ sheet: "S", rect, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }], pages: [0] }, h) ?? "", /Region is picked twice/);
	assert.match(badPivot({ sheet: "S", rect, rows: [], cols: [1], values: [{ field: 2, fn: "sum" }] }, h) ?? "", /rows/);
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

/** Region, Kind, Year, Amt, Qty: six records. */
async function wide(): Promise<Uint8Array> {
	const rows: (string | number | null)[][] = [["Region", "Kind", "Year", "Amt", "Qty"], ["North", "A", 2024, 5, 1], ["South", "B", 2024, 12, 2], ["North", "B", 2025, 8, 3], ["East", "A", 2025, 3, 4], ["South", "A", 2024, 1, 5], ["North", "A", 2025, 2, 6]];
	return applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKLMN"[j]}${i + 1}`, value }))), parseXml, serialize);
}
const wideRect = { r1: 1, c1: 10, r2: 7, c2: 14 };
const table = (sheet: { cells: Map<string, { value: unknown }> }, from: number, rows: number, cols: number) =>
	Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => sheet.cells.get(`${"ABCDEFGH"[c]}${r + from}`)?.value ?? null));

test("two row fields, a column field, two values and a filter: laid out as Excel's compact form", async () => {
	const { bytes, sheet } = await createPivot(await wide(), { sheet: "Net Worth", rect: wideRect, rows: [0, 1], cols: [2], values: [{ field: 3, fn: "sum" }, { field: 4, fn: "count" }], pages: [4] }, parseXml, serialize);
	const wb = await readWorkbook(bytes, parseXml);
	const s = wb.sheets.find((x) => x.name === sheet)!;
	assert.deepEqual(table(s, 1, 14, 7), [
		["Qty", "(All)", null, null, null, null, null],
		[null, null, null, null, null, null, null],
		[null, "Column Labels", null, null, null, null, null],
		[null, 2024, null, 2025, null, "Total Sum of Amt", "Total Count of Qty"],
		["Row Labels", "Sum of Amt", "Count of Qty", "Sum of Amt", "Count of Qty", null, null],
		["East", null, null, 3, 1, 3, 1],
		["A", null, null, 3, 1, 3, 1],
		["North", 5, 1, 10, 2, 15, 3],
		["A", 5, 1, 2, 1, 7, 2],
		["B", null, null, 8, 1, 8, 1],
		["South", 13, 2, null, null, 13, 2],
		["A", 1, 1, null, null, 1, 1],
		["B", 12, 1, null, null, 12, 1],
		["Grand Total", 18, 3, 13, 3, 31, 6],
	]);
	// Outer items to the left, inner ones a step in.
	const look = (ref: string) => wb.styles?.[(s.cells.get(ref) as { style?: number }).style ?? 0];
	assert.deepEqual([look("A8")?.align, look("A8")?.indent, look("A9")?.align, look("A9")?.indent, look("A14")?.align], ["left", undefined, "left", 1, "left"]);
	const xml = await (await import("jszip")).default.loadAsync(bytes).then((z) => z.file("xl/pivotTables/pivotTable1.xml")!.async("string"));
	assert.match(xml, /<location ref="A3:G14" firstHeaderRow="1" firstDataRow="3" firstDataCol="1" rowPageCount="1" colPageCount="1"\/>/);
	assert.match(xml, /<rowFields count="2"><field x="0"\/><field x="1"\/><\/rowFields><rowItems count="9"><i><x\/><\/i><i r="1"><x\/><\/i><i><x v="1"\/><\/i><i r="1"><x\/><\/i><i r="1"><x v="1"\/><\/i><i><x v="2"\/><\/i><i r="1"><x\/><\/i><i r="1"><x v="1"\/><\/i><i t="grand"><x\/><\/i><\/rowItems>/);
	assert.match(xml, /<colFields count="2"><field x="2"\/><field x="-2"\/><\/colFields><colItems count="6"><i><x\/><x\/><\/i><i r="1" i="1"><x v="1"\/><\/i><i><x v="1"\/><x\/><\/i><i r="1" i="1"><x v="1"\/><\/i><i t="grand"><x\/><\/i><i t="grand" i="1"><x\/><\/i><\/colItems>/);
	assert.match(xml, /<pageFields count="1"><pageField fld="4" hier="-1"\/><\/pageFields><dataFields count="2">/);
	assert.match(xml, /<pivotField axis="axisPage" dataField="1" showAll="0"><items count="7">/);
	// Refresh works out the same values.
	assert.equal((await refreshPivots(bytes, parseXml, serialize)).report.changed, 0);
});

test("three row fields nest a step in each; two filters push the table down a row", async () => {
	const { bytes, sheet } = await createPivot(await wide(), { sheet: "Net Worth", rect: wideRect, rows: [2, 0, 1], cols: [], values: [{ field: 3, fn: "sum" }], pages: [4, 3] }, parseXml, serialize);
	const wb = await readWorkbook(bytes, parseXml);
	const s = wb.sheets.find((x) => x.name === sheet)!;
	assert.deepEqual(table(s, 1, 4, 2), [["Qty", "(All)"], ["Amt", "(All)"], [null, null], ["Row Labels", "Sum of Amt"]]);
	assert.deepEqual(table(s, 5, 4, 2), [[2024, 18], ["North", 5], ["A", 5], ["South", 13]]);
	const indent = (ref: string) => wb.styles?.[(s.cells.get(ref) as { style?: number }).style ?? 0]?.indent ?? 0;
	assert.deepEqual(["A5", "A6", "A7"].map(indent), [0, 1, 2]);
	assert.equal(s.cells.get("A17")?.value, "Grand Total");
	assert.equal(s.cells.get("B17")?.value, 31);
	assert.equal((await refreshPivots(bytes, parseXml, serialize)).report.changed, 0);
});

test("each value of a nested pivot table is the sum of its records", async () => {
	const rows: (string | number)[][] = [["A", "B", "C", "V"]];
	// A fixed spread of records over three fields.
	for (let i = 0; i < 40; i++) rows.push([`a${i % 3}`, `b${(i * 7) % 4}`, `c${(i * 5) % 3}`, (i * 13) % 17]);
	const data = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKLM"[j]}${i + 1}`, value }))), parseXml, serialize);
	const { bytes, sheet } = await createPivot(data, { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 41, c2: 13 }, rows: [0, 1], cols: [2], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	const recs = rows.slice(1);
	const cols = ["c0", "c1", "c2"];
	let a = "";
	for (let r = 5; s.cells.get(`A${r}`)?.value !== "Grand Total"; r++) {
		const label = String(s.cells.get(`A${r}`)!.value);
		if (label.startsWith("a")) a = label;
		cols.forEach((c, k) => {
			const want = recs.filter((x) => x[0] === a && (label.startsWith("a") || x[1] === label) && x[2] === c).reduce((t, x) => t + Number(x[3]), 0);
			const has = recs.some((x) => x[0] === a && (label.startsWith("a") || x[1] === label) && x[2] === c);
			assert.equal(s.cells.get(`${"BCD"[k]}${r}`)?.value ?? null, has ? want : null, `${label} ${c}`);
		});
	}
});

test("two values of the same name are told apart, as in Excel", async () => {
	const { bytes, sheet } = await createPivot(await source(), { sheet: "Net Worth", rect, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }, { field: 2, fn: "sum" }] }, parseXml, serialize);
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	assert.deepEqual([s.cells.get("B4")?.value, s.cells.get("C4")?.value], ["Sum of Amt", "Sum of Amt2"]);
});

test("nested column fields with their subtotals, and Excel's other summary functions, as Excel for the web lays them out", async () => {
	const rows: (string | number | null)[][] = [["Region", "Kind", "Year", "Amt"],
		["North", "A", 2025, 5], ["South", "B", 2026, 12], ["North", "B", 2025, 8], ["East", "A", 2026, 3], ["South", "A", 2025, 1],
		["North", "A", 2026, 7], ["East", "B", 2025, 4], ["South", "B", 2025, 6], ["North", "B", 2026, 2], ["East", "A", 2025, 9]];
	const src = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKLM"[j]}${i + 1}`, value }))), parseXml, serialize);
	const r4 = { r1: 1, c1: 10, r2: rows.length, c2: 13 };
	const wide = (sheet: { cells: Map<string, { value: unknown }> }, n: number, m: number) =>
		Array.from({ length: n }, (_, r) => Array.from({ length: m }, (_, c) => {
			const v = sheet.cells.get(`${String.fromCharCode(65 + c)}${r + 3}`)?.value ?? null;
			return typeof v === "number" ? Math.round(v * 1e6) / 1e6 : v;
		}));
	const nested = await createPivot(src, { sheet: "Net Worth", rect: r4, rows: [0], cols: [1, 2], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const s1 = (await readWorkbook(nested.bytes, parseXml)).sheets.find((x) => x.name === nested.sheet)!;
	assert.deepEqual(wide(s1, 7, 8), [
		["Sum of Amt", "Column Labels", null, null, null, null, null, null],
		[null, "A", null, "A Total", "B", null, "B Total", "Grand Total"],
		["Row Labels", 2025, 2026, null, 2025, 2026, null, null],
		["East", 9, 3, 12, 4, null, 4, 16], ["North", 5, 7, 12, 8, 2, 10, 22], ["South", 1, null, 1, 6, 12, 18, 19], ["Grand Total", 15, 10, 25, 18, 14, 32, 57]]);
	const xml = await (await import("jszip")).default.loadAsync(nested.bytes).then((z) => z.file("xl/pivotTables/pivotTable1.xml")!.async("string"));
	assert.match(xml, /<location ref="A3:H9" firstHeaderRow="1" firstDataRow="3" firstDataCol="1"\/>/);
	assert.match(xml, /<colFields count="2"><field x="1"\/><field x="2"\/><\/colFields><colItems count="7"><i><x\/><x\/><\/i><i r="1"><x v="1"\/><\/i><i t="default"><x\/><\/i><i><x v="1"\/><x\/><\/i><i r="1"><x v="1"\/><\/i><i t="default"><x v="1"\/><\/i><i t="grand"><x\/><\/i><\/colItems>/);
	assert.equal((await refreshPivots(nested.bytes, parseXml, serialize)).report.changed, 0);
	// Two values under two column fields: each item's subtotal for each value, named by both.
	const two = await createPivot(src, { sheet: "Net Worth", rect: r4, rows: [0], cols: [1, 2], values: [{ field: 3, fn: "sum" }, { field: 3, fn: "count" }] }, parseXml, serialize);
	const s2 = (await readWorkbook(two.bytes, parseXml)).sheets.find((x) => x.name === two.sheet)!;
	assert.deepEqual(wide(s2, 4, 15).slice(1), [
		[null, "A", null, null, null, "A Sum of Amt", "A Count of Amt", "B", null, null, null, "B Sum of Amt", "B Count of Amt", "Total Sum of Amt", "Total Count of Amt"],
		[null, 2025, null, 2026, null, null, null, 2025, null, 2026, null, null, null, null, null],
		["Row Labels", "Sum of Amt", "Count of Amt", "Sum of Amt", "Count of Amt", null, null, "Sum of Amt", "Count of Amt", "Sum of Amt", "Count of Amt", null, null, null, null]]);
	assert.equal((await refreshPivots(two.bytes, parseXml, serialize)).report.changed, 0);
	const fns = await createPivot(src, { sheet: "Net Worth", rect: r4, rows: [1], cols: [], values: [{ field: 3, fn: "stdDevp" }, { field: 3, fn: "var" }, { field: 3, fn: "varp" }, { field: 3, fn: "product" }, { field: 3, fn: "countNums" }] }, parseXml, serialize);
	const s3 = (await readWorkbook(fns.bytes, parseXml)).sheets.find((x) => x.name === fns.sheet)!;
	assert.deepEqual(wide(s3, 5, 6), [[null, "Values", null, null, null, null], ["Row Labels", "StdDevp of Amt", "Var of Amt", "Varp of Amt", "Product of Amt", "Count of Amt"],
		["A", 2.828427, 10, 8, 945, 5], ["B", 3.44093, 14.8, 11.84, 4608, 5], ["Grand Total", 3.226453, 11.566667, 10.41, 4354560, 10]]);
});

test("a new pivot table leaves the workbook's others alone, even one that can't be refreshed", async () => {
	const JSZip = (await import("jszip")).default;
	const spec = { sheet: "Net Worth", rect, rows: [0], cols: [], values: [{ field: 2, fn: "sum" as const }] };
	const first = await createPivot(await source(), spec, parseXml, serialize);
	const edited = await applyEdits(first.bytes, [{ sheet: "Net Worth", ref: "L2", value: 500 }], parseXml, serialize);
	const both = await createPivot(edited, { ...spec, rows: [1] }, parseXml, serialize);
	const total = async (b: Uint8Array, sheet: string, ref: string) => (await readWorkbook(b, parseXml)).sheets.find((s) => s.name === sheet)!.cells.get(ref)!.value;
	assert.deepEqual([await total(both.bytes, first.sheet, "B8"), await total(both.bytes, both.sheet, "B6")], [31, 526]);
	const zip = await JSZip.loadAsync(edited);
	const cache = "xl/pivotCache/pivotCacheDefinition1.xml";
	zip.file(cache, (await zip.file(cache)!.async("string")).replace(/<cacheSource.*?<\/cacheSource>/, '<cacheSource type="external" connectionId="1"/>'));
	assert.equal(await total((await createPivot(await zip.generateAsync({ type: "uint8array" }), { ...spec, rows: [1] }, parseXml, serialize)).bytes, both.sheet, "B6"), 526);
});

test("a date over a column names its field as it shows, and a value's name isn't a heading's", async () => {
	const { applyNumberFormats } = await import("../src/styles");
	const rows: (string | number)[][] = [["Region", 45292, "Sum of 1/1/2024"], ["North", 5, 1], ["South", 2, 1]];
	let data = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKL"[j]}${i + 1}`, value }))), parseXml, serialize);
	data = await applyNumberFormats(data, "Net Worth", new Map([["K1", "m/d/yyyy"]]), parseXml, serialize);
	const { bytes, sheet } = await createPivot(data, { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 3, c2: 12 }, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize);
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	assert.deepEqual(grid(s, 4, 2), [["Row Labels", "Sum of 1/1/20242"], ["North", 5], ["South", 2], ["Grand Total", 7]]);
	const { report } = await refreshPivots(bytes, parseXml, serialize);
	assert.deepEqual([report.changed, report.skipped], [0, []]);
	// The field an earlier version named by the bare number is still found.
	const zip = await (await import("jszip")).default.loadAsync(bytes);
	const cache = "xl/pivotCache/pivotCacheDefinition1.xml";
	zip.file(cache, (await zip.file(cache)!.async("string")).replace('cacheField name="1/1/2024"', 'cacheField name="45292"'));
	assert.deepEqual((await refreshPivots(await zip.generateAsync({ type: "uint8array" }), parseXml, serialize)).report.skipped, []);
	const { pivotFieldsAt } = await import("../src/pivot-change");
	const f = await pivotFieldsAt(bytes, sheet, 3, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual(f.headings, ["Region", "1/1/2024", "Sum of 1/1/2024"]);
});
