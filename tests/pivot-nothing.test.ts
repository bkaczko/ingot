// Filters by hand, over the table and by slicers that leave nothing in the data. What's left was checked against Excel for the web.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readFileSync } from "fs";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { pickPivotSlicer, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { ruledPivot } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", ROWS = [["Region", "Kind", "Amt", "Qty"], ["North", "A", 1, 1], ["South", "B", 2, 2], ["East", "A", 4, 3], ["West", "A", 8, 4]], DEF = "xl/pivotTables/pivotTable1.xml";
const put = (b: Uint8Array, edits: [string, string | number][]) => applyEdits(b, edits.map(([ref, value]) => ({ sheet: S, ref, value })), parseXml, serialize);
async function book(over: Partial<PivotSpec> = {}) {
	return createPivot(await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((v, j): [string, string | number] => [`${"JKLM"[j]}${i + 1}`, v]))), { sheet: S, rect: { r1: 1, c1: 10, r2: 5, c2: 13 }, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }], ...over }, parseXml, serialize);
}
async function lines(b: Uint8Array, sheet: string) {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	for (let r = 1; r < 20; r++) { const l = ["A", "B", "C", "D"].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join("|").replace(/\|+$/, ""); if (l) out.push(l); }
	return out;
}
/** Leaves out all of a field's items but one, as Excel's filter by hand does. */
async function only(b: Uint8Array, field: number, item: string) {
	const zip = await JSZip.loadAsync(b), cache = await zip.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"), def = await zip.file(DEF)!.async("string");
	const xs = [...cache.match(/<cacheField .*?<\/cacheField>/gs)![field]!.matchAll(/<s v="([^"]*)"/g)].map((x) => x[1]), pf = def.match(/<pivotField\b[^>]*?(?:\/>|>.*?<\/pivotField>)/gs)![field]!;
	zip.file(DEF, def.replace(pf, pf.replace(/<item x="(\d+)"\/>/g, (m, x: string) => (xs[Number(x)] === item ? m : `<item h="1" x="${x}"/>`)).replace("<pivotField ", '<pivotField multipleItemSelectionAllowed="1" ')));
	return zip.generateAsync({ type: "uint8array" });
}
const refresh = (b: Uint8Array) => refreshPivots(b, parseXml, serialize);

void test("a filter that leaves nothing empties its pivot table, which fills again", async () => {
	for (const [over, field, item, away, back, empty] of [
		[{}, 0, "East", [["J4", "South"]], [["J4", "East"]], ["Row Labels|Sum of Amt", "Grand Total"]],
		[{ cols: [1] }, 1, "A", [["K2", "B"], ["K4", "B"], ["K5", "B"]], [["K2", "A"], ["K4", "A"], ["K5", "A"]], ["Sum of Amt|Column Labels", "Row Labels|Grand Total", "Grand Total"]],
		[{ pages: [1] }, 1, "B", [["K3", "A"]], [["K3", "B"]], ["Kind|(Multiple Items)", "Row Labels|Sum of Amt", "Grand Total"]],
	] as [Partial<PivotSpec>, number, string, [string, string][], [string, string][], string[]][]) {
		const m = await book(over), full = await refresh(await only(m.bytes, field, item)), was = await lines(full.bytes, m.sheet);
		const none = await refresh(await put(full.bytes, away));
		assert.deepEqual([(await lines(none.bytes, m.sheet)).map((l) => l.replace("(All)", "(Multiple Items)")), none.report.relaid, none.report.skipped], [empty, ["PivotTable1"], []], item);
		assert.equal((await refresh(none.bytes)).report.changed, 0);
		const again = await refresh(await put(none.bytes, back));
		assert.deepEqual([await lines(again.bytes, m.sheet), again.report.skipped], [was, []], item);
	}
});

void test("one without grand totals fills again too", async () => {
	for (const cols of [[], [1]]) {
		const m = await book({ cols, grandRow: false, grandCol: false }), full = await refresh(await only(m.bytes, 0, "East")), was = await lines(full.bytes, m.sheet);
		const none = await refresh(await put(full.bytes, [["J4", "South"]])), again = await refresh(await put(none.bytes, [["J4", "East"]]));
		assert.ok(!(await lines(none.bytes, m.sheet)).join().includes("East"));
		assert.deepEqual([none.report.skipped, again.report.skipped, await lines(again.bytes, m.sheet)], [[], [], was]);
	}
});

void test("slicers that leave nothing between them do too", async () => {
	const m = await book({ rows: [3] });
	let b = await insertPivotSlicers(m.bytes, m.sheet, 4, 1, [0, 1], parseXml, serialize);
	const pick = async (field: string, k: number[]) => {
		const zip = await JSZip.loadAsync(b);
		for (const n of Object.keys(zip.files).filter((x) => /slicerCaches\/[^/]+\.xml$/.test(x))) { const d = parseXml(await zip.file(n)!.async("string")).documentElement; if (d.getAttribute("sourceName") === field) b = (await pickPivotSlicer(b, d.getAttribute("name")!, k, parseXml, serialize)).bytes; }
		return lines(b, m.sheet);
	};
	assert.deepEqual(await pick("Region", [0]), ["Row Labels|Sum of Amt", "1|1", "Grand Total|1"]);
	assert.deepEqual(await pick("Kind", [1]), ["Row Labels|Sum of Amt", "Grand Total"]);
	assert.deepEqual(await pick("Region", [1]), ["Row Labels|Sum of Amt", "2|2", "Grand Total|2"]);
});

void test("an item picked over the table that's gone from the data is said to be", async () => {
	const m = await book({ pages: [1] }), zip = await JSZip.loadAsync(m.bytes), def = await zip.file(DEF)!.async("string");
	zip.file(DEF, def.replace('<pageField fld="1"', '<pageField fld="1" item="1"'));
	const b = (await refresh(await zip.generateAsync({ type: "uint8array" }))).bytes, r = await refresh(await put(b, [["K3", "A"]]));
	assert.match(r.report.skipped.join(), /the item picked in its filter, B, isn't in its data any more/);
	assert.deepEqual(await lines(r.bytes, m.sheet), await lines(b, m.sheet));
});

void test("one that filters empty between them still changes", async () => {
	const m = await book({ rows: [0, 1] }), b = (await refresh(await only(await only(m.bytes, 0, "East"), 1, "B"))).bytes;
	assert.deepEqual(await lines(b, m.sheet), ["Row Labels|Sum of Amt", "Grand Total"]);
	const f = await pivotFieldsAt(b, m.sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof f !== "string", String(f));
	for (const [spec, bare, east] of [
		[{ rows: [0], cols: [1] }, ["Sum of Amt|Column Labels", "Row Labels|Grand Total", "Grand Total"], ["Sum of Amt|Column Labels", "Row Labels|B|Grand Total", "East|4|4", "Grand Total|4|4"]],
		[{ rows: [1, 0], layout: "tabular" }, ["Kind|Region|Sum of Amt", "Grand Total"], ["Kind|Region|Sum of Amt", "B|East|4", "B Total||4", "Grand Total||4"]],
		[{ rows: [1], pages: [0] }, ["Region|East", "Row Labels|Sum of Amt", "Grand Total"], ["Region|East", "Row Labels|Sum of Amt", "B|4", "Grand Total|4"]],
	] as [Partial<PivotSpec>, string[], string[]][]) {
		const next = (await changePivot(b, m.sheet, 4, 1, { ...f.spec, ...spec }, parseXml, serialize)).bytes;
		assert.deepEqual(await lines(next, m.sheet), bare, JSON.stringify(spec));
		assert.equal((await refresh(next)).report.changed, 0);
		assert.deepEqual(await lines((await refresh(await put(next, [["K4", "B"]]))).bytes, m.sheet), east, JSON.stringify(spec));
	}
	// One whose only item shown is gone would have none to show: it's left as it is.
	const one = await book(), gone = (await refresh(await put((await refresh(await only(one.bytes, 0, "East"))).bytes, [["J4", "South"]]))).bytes, g = await pivotFieldsAt(gone, one.sheet, 4, 1, parseXml);
	assert.ok(typeof g !== "string", String(g));
	await assert.rejects(changePivot(gone, one.sheet, 4, 1, { ...g.spec, cols: [1] }, parseXml, serialize), /the filter on Region shows aren't in the data/);
});

void test("a slicer on its own rows can empty it, and fill it again", async () => {
	const two = await book();
	let b = await insertPivotSlicers(two.bytes, two.sheet, 4, 1, [0, 1], parseXml, serialize);
	const pick = async (field: string, k: number[]) => {
		const zip = await JSZip.loadAsync(b);
		for (const n of Object.keys(zip.files).filter((x) => /slicerCaches\/[^/]+\.xml$/.test(x))) { const d = parseXml(await zip.file(n)!.async("string")).documentElement; if (d.getAttribute("sourceName") === field) b = (await pickPivotSlicer(b, d.getAttribute("name")!, k, parseXml, serialize)).bytes; }
		return lines(b, two.sheet);
	};
	assert.deepEqual(await pick("Kind", [1]), ["Row Labels|Sum of Amt", "South|2", "Grand Total|2"]);
	assert.deepEqual(await pick("Region", [0]), ["Row Labels|Sum of Amt", "Grand Total"]);
	assert.deepEqual(await pick("Kind", [0]), ["Row Labels|Sum of Amt", "North|1", "Grand Total|1"]);
});

void test("a table with headings over several columns is emptied and fills again too", async () => {
	const m = await book({ cols: [1], layout: "outline", grandCol: false, values: [{ field: 2, fn: "sum" }, { field: 3, fn: "sum" }] });
	const b = (await refresh(await only(m.bytes, 0, "East"))).bytes, full = await lines(b, m.sheet);
	const away = await refresh(await put(b, [["J4", "South"]]));
	assert.deepEqual([away.report.skipped, (await lines(away.bytes, m.sheet)).at(-1)], [[], "Grand Total"]);
	assert.deepEqual(await lines((await refresh(await put(away.bytes, [["J4", "East"]]))).bytes, m.sheet), full);
});

void test("a table's conditional formats are there again when it fills", async () => {
	const { bytes, sheet } = await ruledPivot(parseXml, serialize), cells = async (b: Uint8Array) => { const zip = await JSZip.loadAsync(b); return (await Promise.all(Object.keys(zip.files).filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).map((n) => zip.file(n)!.async("string")))).flatMap((x) => [...x.matchAll(/<conditionalFormatting[^>]*pivot="1"[^>]*sqref="([^"]*)"|<conditionalFormatting[^>]*sqref="([^"]*)"[^>]*pivot="1"/g)].map((q) => q[1] ?? q[2])); };
	const b = (await refresh(await only(bytes, 0, "East"))).bytes, before = await cells(b), at: string[] = [], src = (await readWorkbook(b, parseXml)).sheets.find((s) => s.name === S)!;
	for (let r = 1; r < 30; r++) if (src.cells.get(`J${r}`)?.value === "East") at.push(`J${r}`);
	const none = (await refresh(await put(b, at.map((ref) => [ref, "West"])))).bytes;
	assert.ok(!(await lines(none, sheet)).includes("East"));
	assert.equal(before.length, 3);
	assert.deepEqual(await cells((await refresh(await put(none, at.map((ref) => [ref, "East"])))).bytes), before);
});

void test("a filter that picks all the data has for a while stays when fields change", async () => {
	const m = await book({ rows: [1], pages: [0] }), zip = await JSZip.loadAsync(m.bytes), def = await zip.file(DEF)!.async("string");
	const xs = [...(await zip.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string")).match(/<cacheField name="Region".*?<\/cacheField>/s)![0].matchAll(/<s v="([^"]*)"/g)].map((x) => x[1]), items = [...def.match(/<pivotField\b[^>]*>.*?<\/pivotField>/s)![0].matchAll(/<item x="(\d+)"/g)].map((x) => xs[Number(x[1])]);
	zip.file(DEF, def.replace('<pageField fld="0"', `<pageField fld="0" item="${items.indexOf("West")}"`));
	const west = (await refresh(await put(await zip.generateAsync({ type: "uint8array" }), [["J2", "West"], ["J3", "West"], ["J4", "West"]]))).bytes;
	const f = await pivotFieldsAt(west, m.sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof f !== "string");
	const changed = (await changePivot(west, m.sheet, 4, 1, { ...f.spec, layout: "tabular" }, parseXml, serialize)).bytes;
	const back = await lines((await refresh(await put(changed, [["J2", "North"], ["J3", "South"], ["J4", "East"]]))).bytes, m.sheet);
	assert.deepEqual([back[0], back.at(-1)], ["Region|West", "Grand Total|8"]);
});

void test("an item with no data gets its line when a slicer shows it again", async () => {
	const m = await book(), zip = await JSZip.loadAsync(m.bytes);
	zip.file(DEF, (await zip.file(DEF)!.async("string")).replace(/ showAll="0"/g, ""));
	let b = await insertPivotSlicers(await zip.generateAsync({ type: "uint8array" }), m.sheet, 4, 1, [0, 1], parseXml, serialize);
	const cache = await (await JSZip.loadAsync(b)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"), regions = [...cache.match(/<cacheField name="Region".*?<\/cacheField>/s)![0].matchAll(/<s v="([^"]*)"/g)].map((x) => x[1]), at = (n: string) => regions.indexOf(n);
	const pick = async (name: string, k: number[]) => { b = (await pickPivotSlicer(b, name, k, parseXml, serialize)).bytes; return lines(b, m.sheet); };
	await pick("Slicer_Kind", [1]);
	assert.deepEqual(await pick("Slicer_Region", [at("South")]), ["Row Labels|Sum of Amt", "South|2", "Grand Total|2"]);
	assert.deepEqual(await pick("Slicer_Region", [at("South"), at("East")]), ["Row Labels|Sum of Amt", "East", "South|2", "Grand Total|2"]);
	assert.deepEqual(await pick("Slicer_Kind", [0, 1]), ["Row Labels|Sum of Amt", "East|4", "South|2", "Grand Total|6"]);
	assert.ok(typeof (await pivotFieldsAt(b, m.sheet, 4, 1, parseXml, serialize)) !== "string");
});

void test("the last group of numbers stays picked when a smaller number comes", async () => {
	const m = await book({ pages: [3], numberGroups: [{ field: 3, step: 1, end: 3 }] }), zip = await JSZip.loadAsync(await put(m.bytes, [])), def = await zip.file(DEF)!.async("string");
	const n = [...def.match(/<pivotField\b[^>]*axis="axisPage".*?<\/pivotField>/s)![0].matchAll(/<item x=/g)].length;
	zip.file(DEF, def.replace('<pageField fld="3"', `<pageField fld="3" item="${n - 1}"`));
	const last = await zip.generateAsync({ type: "uint8array" }), sum = async (b: Uint8Array) => (await lines((await refresh(b)).bytes, m.sheet)).at(-1);
	const before = await sum(last);
	assert.equal(await sum(await put(last, [["M2", 0]])), before);
});
