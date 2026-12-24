// Pivot tables over awkward data: long numbers, times, errors, empty text, headings that differ by a space, tables with
// totals, protected sheets and Strict workbooks.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import type { CellValue, Workbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import type { CellEdit } from "../src/xlsx-write";
import { createPivot, tableSource } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { headingIndexes, lockedPivots, pickPivotSlicer, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { duplicateSheet } from "../src/sheet-copy";
import { salesBook, salesPivot } from "./pivot-book";
import { strictly } from "./slicer-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const DEF = "xl/pivotTables/pivotTable1.xml", CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)!.async("string");
const patch = async (b: Uint8Array, changes: Record<string, (x: string) => string>) => {
	const zip = await JSZip.loadAsync(b);
	for (const [name, f] of Object.entries(changes)) zip.file(name, f(await zip.file(name)!.async("string")));
	return zip.generateAsync({ type: "uint8array" });
};
const edit = (b: Uint8Array, edits: Omit<CellEdit, "sheet">[], sheet = "Net Worth") => applyEdits(b, edits.map((e) => ({ sheet, ...e })), parseXml, serialize);
const set = (b: Uint8Array, cells: Record<string, CellValue>, sheet?: string) => edit(b, Object.entries(cells).map(([ref, value]) => ({ ref, value })), sheet);
const refresh = (b: Uint8Array) => refreshPivots(b, parseXml, serialize);
/** A workbook with `rows` from P1 of its data sheet, and a pivot table of the first column by the sum of the last. */
async function made(rows: CellValue[][], spec: Partial<PivotSpec> = {}) {
	const cells = Object.fromEntries(rows.flatMap((r, i) => r.map((v, j): [string, CellValue] => [`${"PQRS"[j]!}${i + 1}`, v])));
	const width = rows[0]!.length;
	return createPivot(await set(await salesBook(parseXml, serialize), cells), { sheet: "Net Worth", rect: { r1: 1, c1: 16, r2: rows.length, c2: 15 + width }, rows: [0], cols: [], values: [{ field: width - 1, fn: "sum" }], ...spec }, parseXml, serialize);
}
/** The pivot table's lines under its headings: labels and values. */
async function lines(b: Uint8Array, sheet: string, from = 4): Promise<CellValue[][]> {
	const wb = await readWorkbook(b, parseXml), s = wb.sheets.find((x) => x.name === sheet)!;
	const m = /^([A-Z]+)\d+:([A-Z]+)(\d+)$/.exec(wb.pivots!.find((p) => p.sheet === sheet)!.ref)!;
	const cols = "ABCDEFGH".slice(0, "ABCDEFGH".indexOf(m[2]!) + 1).split("");
	return Array.from({ length: Number(m[3]) - from + 1 }, (_, i) => cols.map((c) => s.cells.get(`${c}${from + i}`)?.value ?? null));
}

void test("long numbers are items of their own, and small changes to big totals are written", async () => {
	const p = await made([["Order", "Amt"], [4155550101, 5000000000], [4155550102, 10], [0.1 + 0.2, 1], [0.3, 2]]);
	assert.deepEqual((await lines(p.bytes, p.sheet)).map((l) => l[1]), [3, 5000000000, 10, 5000000013]);
	const r = await refresh(await set(p.bytes, { Q2: 5000000003 }));
	assert.deepEqual((await lines(r.bytes, p.sheet)).map((l) => l[1]), [3, 5000000003, 10, 5000000016]);
	const more = await refresh(await set(r.bytes, { P3: 4155550103 }));
	assert.deepEqual((await lines(more.bytes, p.sheet)).map((l) => l[0]), [0.1 + 0.2, 4155550101, 4155550103, "Grand Total"]);
});

/** The first field's items as dates, the way Excel keeps a column of dates: to the second. */
const asDates = (b: Uint8Array) => patch(b, { [CACHE]: (x) => x.replace(/<sharedItems[^>]*>(.*?)<\/sharedItems>/, (_, items: string) =>
	`<sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2025-01-01T00:00:00" maxDate="2027-01-01T00:00:00" count="3">${items.replace(/<n v="([^"]*)"\/>/g, (_n, v: string) => `<d v="${new Date(Math.round((Number(v) - 25569) * 86400) * 1000).toISOString().slice(0, 19)}"/>`)}</sharedItems>`) });

void test("a date with part of a second is the item the cache has to the second", async () => {
	const p = await made([["When", "Amt"], [46000.123456789, 1], [46001, 10], [46002, 100]]);
	const same = await refresh(await asDates(p.bytes));
	assert.equal(same.report.changed, 0);
	const r = await refresh(await set(await asDates(p.bytes), { P3: 46020.123456789 }));
	assert.deepEqual([r.report.skipped, r.report.relaid], [[], ["PivotTable1"]]);
	assert.deepEqual((await lines(r.bytes, p.sheet)).map((l) => l[1]), [1, 100, 10, 111]);
});

void test("a pivot table made from a table reads it by name, without its totals", async () => {
	const tables = [{ name: "Sales", sheet: "Data", ref: "B2:D6", columns: ["a", "b", "c"], headerRows: 1, totalsRows: 1 }] as unknown as Workbook["tables"];
	const at = (r1: number, c1: number, r2 = r1, c2 = c1) => tableSource(tables, "Data", { r1, c1, r2, c2 });
	const whole = { source: "Sales", rect: { r1: 2, c1: 2, r2: 5, c2: 4 } };
	assert.deepEqual([at(3, 3), at(6, 2), at(2, 2, 6, 4), at(2, 2, 5, 4)], [whole, whole, whole, whole]);
	assert.deepEqual([at(8, 3), at(2, 2, 4, 3), tableSource(tables, "Other", { r1: 3, c1: 3, r2: 3, c2: 3 })], [null, null, null]);
	const p = await createPivot(await salesBook(parseXml, serialize), { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 7, c2: 14 }, source: "Sales", rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize).catch((e: Error) => e.message);
	// It's the name that's read: there is no such table here.
	assert.match(String(p), /its source "Sales" isn't in the workbook/);
});

void test("difference from the previous item steps over items gone from the data", async () => {
	const show = (as: string) => ({ field: 1, fn: "sum" as const, show: { as, base: 0 } });
	const p = await made([["K", "Amt"], ["a", 4], ["b", 9], ["c", 18]], { values: [{ field: 1, fn: "sum" }, show("difference"), show("percentDiff")] });
	const r = await refresh(await set(p.bytes, { P3: "c" }));
	assert.deepEqual(await lines(r.bytes, p.sheet, 5), [["a", 4, null, null], ["c", 27, 23, 5.75], ["Grand Total", 31, null, null]]);
});

void test("a filter that takes in new items keeps them", async () => {
	const p = await made([["K", "Amt"], ["a", 1], ["b", 2], ["c", 4]]);
	const hidden = await patch(p.bytes, { [DEF]: (x) => x.replace('axis="axisRow"', 'axis="axisRow" includeNewItemsInFilter="1" multipleItemSelectionAllowed="1"').replace('<item x="2"/>', '<item h="1" x="2"/>') });
	const r = await refresh(await set(hidden, { P3: "new" }));
	assert.deepEqual(await lines(r.bytes, p.sheet), [["a", 1], ["new", 2], ["Grand Total", 3]]);
	// Without it, new items stay out, as in Excel.
	const shut = await refresh(await set(await patch(hidden, { [DEF]: (x) => x.replace(' includeNewItemsInFilter="1"', "") }), { P3: "new" }));
	assert.deepEqual(await lines(shut.bytes, p.sheet), [["a", 1], ["Grand Total", 1]]);
});

void test("the slicers of every pivot table on a cache list its new items", async () => {
	const p = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const s = await insertPivotSlicers(p.bytes, p.sheet, 4, 1, [0], parseXml, serialize);
	const copy = await duplicateSheet(s, p.sheet, parseXml, serialize);
	const r = await refresh(await set(copy.bytes, { J2: "West" }));
	const zip = await JSZip.loadAsync(r.bytes), caches = Object.keys(zip.files).filter((n) => /slicerCaches\/[^/]+\.xml$/.test(n));
	assert.equal(caches.length, 2);
	for (const c of caches) assert.match(await part(r.bytes, c), /<items count="4">.*<i x="3" s="1"\/><\/items>/);
	// A pivot table that filters the field leaves the item out, and so does its slicer.
	const names = await Promise.all(caches.map(async (c) => /name="(Slicer[^"]*)"/.exec(await part(copy.bytes, c))![1]!));
	const picked = await pickPivotSlicer(copy.bytes, names[1]!, [0], parseXml, serialize);
	const two = await refresh(await set(picked.bytes, { J2: "West" }));
	const items = await Promise.all(caches.map(async (c) => /<i x="3"[^>]*>/.exec(await part(two.bytes, c))?.[0]));
	assert.deepEqual(items, ['<i x="3" s="1"/>', '<i x="3"/>']);
});

void test("headings that differ by a space around them are two fields", async () => {
	const heads = ["Amt", "Amt ", "K"].map((text) => ({ text, raw: text }));
	assert.deepEqual(headingIndexes(heads, ["Amt ", "Amt", "k"]), [1, 0, 2]);
	assert.deepEqual(headingIndexes([heads[0]!, heads[2]!], ["Amt", "Amt ", " K"]), [0, -1, 1]);
	const p = await made([["Amt", "Amt2", "K"], [1, 100, "a"], [2, 200, "b"]], { rows: [2], values: [{ field: 0, fn: "sum" }, { field: 1, fn: "sum" }] });
	const spaced = await patch(await set(p.bytes, { Q1: "Amt " }), { [CACHE]: (x) => x.replace('name="Amt2"', 'name="Amt "') });
	const r = await refresh(spaced);
	assert.deepEqual(await lines(r.bytes, p.sheet, 5), [["a", 1, 100], ["b", 2, 200], ["Grand Total", 3, 300]]);
});

/** A cell with a formula that gives empty text. */
const emptyText = (ref: string) => (x: string) => x.replace(new RegExp(`<c r="${ref}"[^>]*?(?:/>|>.*?</c>)`), `<c r="${ref}" t="str"><f>""</f><v></v></c>`);
async function dataPart(b: Uint8Array): Promise<string> {
	const zip = await JSZip.loadAsync(b);
	for (const n of Object.keys(zip.files)) if (/worksheets\/[^/]+\.xml$/.test(n) && /<c r="P1"/.test(await zip.file(n)!.async("string"))) return n;
	throw new Error("no data sheet");
}

void test("empty cells and empty text are counted once each when the cache has both", async () => {
	const p = await made([["K", "Amt"], ["a", 1], ["b", 10], ["c", 100]]);
	let b = await patch(p.bytes, { [CACHE]: (x) => x.replace('<s v="b"/>', "<m/>").replace('<s v="c"/>', '<s v=""/>') });
	b = await set(b, { P3: null });
	b = await patch(b, { [await dataPart(b)]: emptyText("P4") });
	b = await set(b, { A5: "(blank)", A6: null }, p.sheet);
	const r = await refresh(b);
	assert.deepEqual(await lines(r.bytes, p.sheet), [["a", 1], ["(blank)", 10], [null, 100], ["Grand Total", 111]]);
});

void test("Count counts empty text, not empty cells", async () => {
	const p = await made([["K", "Amt"], ["a", 1], ["a", 2], ["a", null]], { values: [{ field: 1, fn: "count" }] });
	const r = await refresh(await patch(p.bytes, { [await dataPart(p.bytes)]: emptyText("Q2") }));
	assert.deepEqual(await lines(r.bytes, p.sheet), [["a", 2], ["Grand Total", 2]]);
});

void test("an error and the text that reads the same are two items", async () => {
	const start = await made([["K", "Amt"], ["a", 1], ["b", 2]]);
	const b = await edit(start.bytes, [{ ref: "P2", value: "#N/A", error: true }, { ref: "P3", value: "#N/A" }]);
	const r = await refresh(b);
	assert.deepEqual((await lines(r.bytes, start.sheet)).map((l) => l[1]), [1, 2, 3]);
	assert.match(await part(r.bytes, CACHE), /<e v="#N\/A"\/><s v="#N\/A"\/>/);
	const p = await createPivot(b, { sheet: "Net Worth", rect: { r1: 1, c1: 16, r2: 3, c2: 17 }, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize);
	assert.deepEqual((await lines(p.bytes, p.sheet)).map((l) => l[1]), [1, 2, 3]);
});

void test("a protected sheet keeps its pivot tables from slicers and refreshes", async () => {
	const p = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const zip = await JSZip.loadAsync(p.bytes), rels = Object.keys(zip.files).filter((n) => /worksheets\/_rels\/.+\.rels$/.test(n));
	let sheet = "";
	for (const n of rels) if (/pivotTable1\.xml/.test(await zip.file(n)!.async("string"))) sheet = n.replace("_rels/", "").replace(/\.rels$/, "");
	const locked = async (allow: string) => lockedPivots(await readWorkbook(await patch(p.bytes, { [sheet]: (x) => x.replace("</sheetData>", `</sheetData><sheetProtection sheet="1"${allow}/>`) }), parseXml))?.name;
	assert.deepEqual([await locked(""), await locked(' pivotTables="0"'), lockedPivots(await readWorkbook(p.bytes, parseXml))], [p.sheet, undefined, undefined]);
});

void test("a pivot table made, refreshed and changed in a Strict workbook is Strict", async () => {
	const spec: PivotSpec = { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 7, c2: 14 }, rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] };
	const p = await createPivot(await strictly(await salesBook(parseXml, serialize)), spec, parseXml, serialize);
	const strict = async (b: Uint8Array) => {
		const zip = await JSZip.loadAsync(b);
		for (const n of Object.keys(zip.files).filter((x) => /pivot[^/]*\.(xml|rels)$/i.test(x) || /workbook\.xml/.test(x))) assert.doesNotMatch(await zip.file(n)!.async("string"), /schemas\.openxmlformats\.org\/(spreadsheetml|officeDocument)/, n);
	};
	await strict(p.bytes);
	const r = await refresh(await set(p.bytes, { J2: "West" }));
	await strict(r.bytes);
	assert.deepEqual(r.report.relaid, ["PivotTable1"]);
	const got = await pivotFieldsAt(r.bytes, p.sheet, 4, 1, parseXml);
	assert.ok(typeof got !== "string", String(got));
	const c = await changePivot(r.bytes, p.sheet, 4, 1, { ...got.spec, rows: [1], cols: [0] }, parseXml, serialize);
	await strict(c.bytes);
	assert.deepEqual((await lines(c.bytes, p.sheet)).map((l) => l[0]), ["Row Labels", "A", "B", "Grand Total"]);
});
