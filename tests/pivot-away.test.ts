// Pivot tables whose data is in another workbook: changed from the copy of it in the file, which stays true to them.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changePivot, pivotFieldsAt, pivotItemsAt } from "../src/pivot-change";
import type { PivotSpec } from "../src/pivot-create";
import { groupField } from "../src/pivot-dates";
import { withGroup } from "../src/pivot-picked";
import { pickPivotSlicer, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { SALES_ROWS, movedAway, salesPivot } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const DATA = SALES_ROWS.slice(1);
/** The sales by region with a slicer for Kind, their data in Sales.xlsx and nowhere in this workbook's cells. */
async function book() {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const sliced = await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize);
	const empty = await applyEdits(sliced, SALES_ROWS.flatMap((r, i) => r.map((_, j) => ({ sheet: "Net Worth", ref: `${"JKLMN"[j]}${i + 1}`, value: null }))), parseXml, serialize);
	return { bytes: await movedAway(empty, DATA, "file:///C:/Work/Sales%202024.xlsx", parseXml), sheet };
}
async function lines(b: Uint8Array, sheet: string) {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	for (let r = 3; s.cells.get(`A${r}`); r++) out.push(["A", "B", "C"].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join("|").replace(/\|+$/, ""));
	return out;
}
/** Its data is still the other workbook's, and the copy says what it did, by the lists of items there are now. */
async function sound(b: Uint8Array) {
	const zip = await JSZip.loadAsync(b), names = Object.keys(zip.files), text = (n: string) => zip.file(n)!.async("string"), CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
	assert.deepEqual(names.filter((n) => /pivotdata|pivotCache(Definition|Records)[2-9]/i.test(n)), []);
	for (const n of ["xl/workbook.xml", "xl/_rels/workbook.xml.rels", "[Content_Types].xml"]) assert.doesNotMatch(await text(n), /pivot ?data/i);
	const xml = await text(CACHE), cache = parseXml(xml);
	assert.match(xml, /<worksheetSource [^>]*sheet="Sales"[^>]*r:id="rId2"/);
	assert.match(xml, /<pivotCacheDefinition [^>]*r:id="rId1"/);
	assert.doesNotMatch(xml, /refreshOnLoad|saveData/);
	assert.match(await text("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"), /Target="file:\/\/\/C:\/Work\/Sales%202024.xlsx"/);
	assert.match(await text("[Content_Types].xml"), /pivotCacheRecords1\.xml/);
	const lists = Array.from(cache.getElementsByTagNameNS("*", "sharedItems")).map((l) => Array.from(l.childNodes) as Element[]);
	const rows = Array.from(parseXml(await text("xl/pivotCache/pivotCacheRecords1.xml")).getElementsByTagNameNS("*", "r")).map((r) => (Array.from(r.childNodes) as Element[]).map((e, f) => {
		assert.equal(e.localName === "x", lists[f]!.length > 0);
		return (e.localName === "x" ? lists[f]![Number(e.getAttribute("v"))]! : e).getAttribute("v");
	}));
	assert.deepEqual(rows, DATA.map((r) => r.map(String)));
}

void test("the fields of a pivot table on another workbook change, from the copy of its data", async () => {
	const { bytes, sheet } = await book(), f = await pivotFieldsAt(bytes, sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual([f.away, f.headings, f.spec.rows], ["Sales 2024.xlsx, Sales!A1:E7", SALES_ROWS[0], [0]]);
	const change = async (b: Uint8Array, to: Partial<PivotSpec>) => { const next = (await changePivot(b, sheet, 4, 1, { ...f.spec, ...to }, parseXml, serialize)).bytes; await sound(next); return next; };
	assert.deepEqual(await lines(await change(bytes, {}), sheet), ["Row Labels|Sum of Amt", "East|3", "North|15", "South|13", "Grand Total|31"]);
	// Numbers that had no list of items get one, and the copy goes by it; and a calculated field.
	let b = await change(bytes, { rows: [3], values: [{ field: 4, fn: "sum" }] });
	assert.deepEqual(await lines(b, sheet), ["Row Labels|Sum of Qty", "1|5", "2|6", "3|4", "5|1", "8|3", "12|2", "Grand Total|21"]);
	b = await change(b, { rows: [3], numberGroups: [{ field: 3, step: 5, start: 0 }], calculated: [{ name: "Each", formula: "Amt/Qty" }] });
	assert.deepEqual(await lines(b, sheet), ["Row Labels|Sum of Amt", "0-4|6", "5-9|13", "10-14|12", "Grand Total|31"]);
	b = await change(b, { rows: [2] });
	assert.deepEqual(await lines(b, sheet), ["Row Labels|Sum of Amt", "2024|18", "2025|13", "Grand Total|31"]);
	// Refresh has nothing here to read, and leaves it be.
	const r = await refreshPivots(b, parseXml, serialize);
	assert.deepEqual([r.report.changed, r.report.skipped.length], [0, 1]);
});

void test("its slicer filters it, and its items are grouped and collapsed", async () => {
	const { bytes, sheet } = await book(), picked = (await pickPivotSlicer(bytes, "Slicer_Kind", [0], parseXml, serialize)).bytes;
	await sound(picked);
	assert.deepEqual(await lines(picked, sheet), ["Row Labels|Sum of Amt", "East|3", "North|7", "South|1", "Grand Total|11"]);
	const p = await pivotItemsAt(picked, sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof p !== "string", String(p));
	const groups = withGroup(p, "Coast", p.items.slice(0, 2).map((i) => i.key));
	assert.ok(typeof groups !== "string");
	const grouped = (await changePivot(picked, sheet, 4, 1, { groups }, parseXml, serialize)).bytes;
	await sound(grouped);
	assert.deepEqual(await lines(grouped, sheet), ["Row Labels|Sum of Amt", "Coast|10", "East|3", "North|7", "South|1", "South|1", "Grand Total|11"]);
	const closed = (await changePivot(grouped, sheet, 4, 1, "toggle", parseXml, serialize)).bytes;
	await sound(closed);
	assert.deepEqual(await lines(closed, sheet), ["Row Labels|Sum of Amt", "Coast|10", "South|1", "South|1", "Grand Total|11"]);
	const all = (await pickPivotSlicer(closed, "Slicer_Kind", [0, 1], parseXml, serialize)).bytes;
	await sound(all);
	assert.deepEqual(await lines(all, sheet), ["Row Labels|Sum of Amt", "Coast|18", "South|13", "South|13", "Grand Total|31"]);
	const f = await pivotFieldsAt(all, sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof f !== "string" && f.grouped.join() === String(groupField(5, 0, "group")));
});

void test("without a copy of its data it's left to Excel", async () => {
	const { bytes, sheet } = await book(), zip = await JSZip.loadAsync(bytes);
	zip.remove("xl/pivotCache/pivotCacheRecords1.xml");
	assert.match(String(await pivotFieldsAt(await zip.generateAsync({ type: "uint8array" }), sheet, 4, 1, parseXml, serialize)), /summarises another workbook/);
});
