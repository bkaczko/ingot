// Refresh All: pivot tables whose data is in another workbook, and those another program wrote but never laid out.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyNumberFormats } from "../src/styles";
import { changePivot, pivotFieldsAt, pivotItemsAt } from "../src/pivot-change";
import { withGroup } from "../src/pivot-picked";
import { pickPivotSlicer } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { refreshAll } from "../src/pivot-refresh-all";
import type { AwayBook } from "../src/pivot-refresh-all";
import { SALES, SALES_ROWS, movedAway, salesBook, salesPivot } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const LINK = "file:///C:/Work/Sales%202024.xlsx", DATA = SALES_ROWS.slice(1);
type Rows = (string | number | null)[][];
/** Sales 2024.xlsx: the sales on a sheet named Sales, as they are now. */
async function sales(rows: Rows, dates = false): Promise<AwayBook> {
	const blank = await salesBook(parseXml, serialize), wb = await readWorkbook(blank, parseXml), first = wb.sheets[0]!;
	let b = await applyEdits(blank, [...[...first.cells.keys()].map((ref) => ({ sheet: first.name, ref, value: null })), ...rows.flatMap((r, i) => r.map((v, j) => ({ sheet: first.name, ref: `${"ABCDEF"[j]}${i + 1}`, value: v, style: 0 })))], parseXml, serialize);
	if (dates) b = await applyNumberFormats(b, first.name, new Map(rows.slice(1).map((_, i) => [`C${i + 2}`, "m/d/yyyy"])), parseXml, serialize);
	const book = await readWorkbook(b, parseXml);
	book.sheets[0]!.name = "Sales";
	return { name: "Sales 2024.xlsx", book };
}
async function away(spec: Partial<PivotSpec> = {}, change?: (b: Uint8Array, sheet: string) => Promise<Uint8Array>) {
	const { bytes: first, sheet } = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }], ...spec }, parseXml, serialize), bytes = change ? await change(first, sheet) : first;
	const empty = await applyEdits(bytes, SALES_ROWS.flatMap((r, i) => r.map((_, j) => ({ sheet: "Net Worth", ref: `${"JKLMN"[j]}${i + 1}`, value: null }))), parseXml, serialize);
	return { bytes: await movedAway(empty, DATA, LINK, parseXml), sheet };
}
async function lines(b: Uint8Array, sheet: string, cols = "ABC") {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	for (let r = 3; r < 30; r++) { const t = [...cols].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join("|").replace(/\|+$/, ""); if (t) out.push(t); }
	return out;
}
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)?.async("string");
/** What the file's copy of the data says, by its lists of items. */
async function copy(b: Uint8Array): Promise<(string | null)[][]> {
	const cache = (await part(b, "xl/pivotCache/pivotCacheDefinition1.xml"))!, records = (await part(b, "xl/pivotCache/pivotCacheRecords1.xml"))!;
	assert.match(cache, /<worksheetSource [^>]*sheet="Sales"[^>]*r:id="rId2"/);
	assert.doesNotMatch(cache, /refreshOnLoad|saveData/);
	const lists = Array.from(parseXml(cache).getElementsByTagNameNS("*", "sharedItems")).map((l) => { const own = Array.from(l.childNodes) as Element[]; if (own.length) assert.equal(l.getAttribute("count"), String(own.length)); return own; });
	// Excel has every item of a field in the pivot table, its groups and its slicers.
	const def = parseXml((await part(b, "xl/pivotTables/pivotTable1.xml"))!), slicer = await part(b, "xl/slicerCaches/slicerCache1.xml");
	const cfs = Array.from(parseXml(cache).getElementsByTagNameNS("*", "cacheField"));
	Array.from(def.getElementsByTagNameNS("*", "pivotField")).forEach((pf, f) => {
		const xs = Array.from(pf.getElementsByTagNameNS("*", "item")).filter((i) => i.getAttribute("x") !== null).length, groups = cfs[f]!.getElementsByTagNameNS("*", "groupItems")[0];
		if (xs) assert.equal(xs, groups ? groups.getElementsByTagNameNS("*", "s").length : lists[f]!.length, `field ${f}`);
	});
	for (const g of Array.from(parseXml(cache).getElementsByTagNameNS("*", "discretePr"))) assert.equal(g.getElementsByTagNameNS("*", "x").length, lists[Number((g.parentNode as Element).getAttribute("base"))]!.length);
	if (slicer) assert.equal((slicer.match(/<(?:\w+:)?i /g) ?? []).length, lists[1]!.length);
	const rows = Array.from(parseXml(records).getElementsByTagNameNS("*", "r"));
	assert.match(cache, new RegExp(`recordCount="${rows.length}"`));
	return rows.map((r) => (Array.from(r.childNodes) as Element[]).map((e, f) => (e.localName === "x" ? lists[f]![Number(e.getAttribute("v"))]! : e).getAttribute("v")));
}
const refresh = async (b: Uint8Array, book: AwayBook) => refreshAll(b, new Map([[LINK, book]]), parseXml, serialize);

void test("a pivot table on another workbook is refreshed from it, with the copy of its data", async () => {
	const { bytes, sheet } = await away();
	// Nothing new: the file stays as it is.
	const none = await refresh(bytes, await sales(SALES_ROWS));
	assert.equal(none.bytes, bytes);
	assert.deepEqual([none.report.tables, none.report.changed, none.report.skipped], [1, 0, []]);
	// A value changed, and a column moved.
	const swapped = SALES_ROWS.map((r) => [r[1]!, r[0]!, ...r.slice(2)]);
	swapped[1]![3] = 100;
	const one = await refresh(bytes, await sales(swapped));
	assert.deepEqual(await lines(one.bytes, sheet), ["Row Labels|Sum of Amt", `East|${await sumOf("East", swapped)}`, `North|${await sumOf("North", swapped)}`, `South|${await sumOf("South", swapped)}`, `Grand Total|${swapped.slice(1).reduce((n, r) => n + Number(r[3]), 0)}`]);
	assert.deepEqual(await copy(one.bytes), swapped.slice(1).map((r) => [r[1], r[0], ...r.slice(2)].map(String)));
	// A row's region is new: it gets a row of its own, and the copy can be laid out another way.
	const west = SALES_ROWS.map((r) => [...r]);
	west[1]![0] = "West";
	west[2]![1] = "C";
	const two = await refresh(bytes, await sales(west));
	assert.deepEqual(two.report.relaid, ["PivotTable1"]);
	assert.ok((await lines(two.bytes, sheet)).some((l) => l.startsWith("West|")));
	assert.deepEqual(await copy(two.bytes), west.slice(1).map((r) => r.map(String)));
	const f = await pivotFieldsAt(two.bytes, sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof f !== "string", String(f));
	const kinds = await changePivot(two.bytes, sheet, 4, 1, { ...f.spec, rows: [1] }, parseXml, serialize);
	assert.deepEqual((await lines(kinds.bytes, sheet)).map((l) => l.split("|")[0]), ["Row Labels", "A", "B", "C", "Grand Total"]);
	assert.deepEqual((await refresh(two.bytes, await sales(west))).bytes, two.bytes);
});
const sumOf = async (region: string, rows: Rows) => rows.slice(1).filter((r) => r[1] === region).reduce((n, r) => n + Number(r[3]), 0);

void test("a table in the other workbook brings the rows added to it, and dates stay dates", async () => {
	const { bytes, sheet } = await away(), zip = await JSZip.loadAsync(bytes), CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
	zip.file(CACHE, (await zip.file(CACHE)!.async("string")).replace(/<worksheetSource[^>]*>/, `<worksheetSource name="Sales" r:id="rId2"/>`));
	const rows: Rows = [...SALES_ROWS.map((r, i) => (i ? [r[0]!, r[1]!, 45300 + i, r[3]!, r[4]!] : r)), ["West", null, 45400, 50, 2]], from = await sales(rows, true);
	assert.ok("book" in from);
	from.book.tables = [{ name: "Sales", sheet: "Sales", ref: `A1:E${rows.length}`, totalsRows: 0 } as never];
	const r = await refresh(await zip.generateAsync({ type: "uint8array" }), from);
	assert.deepEqual(r.report.skipped, []);
	assert.ok((await lines(r.bytes, sheet)).includes("West|50"));
	const cache = (await part(r.bytes, CACHE))!, records = (await part(r.bytes, "xl/pivotCache/pivotCacheRecords1.xml"))!;
	assert.match(cache, /<worksheetSource name="Sales" r:id="rId2"\/>/);
	assert.match(cache, /containsNonDate="0" containsDate="1" containsString="0" minDate="2024-01-10T00:00:00" maxDate="2024-04-18T00:00:00"/);
	assert.match(cache, /containsBlank="1"/);
	assert.match(cache + records, /<d v="2024-04-18T00:00:00"\/>/);
	assert.equal((records.match(/<r>/g) ?? []).length, rows.length - 1);
});

void test("items its filters leave out are in its lists, groups and slicers too", async () => {
	const { bytes, sheet } = await away({}, (b, s) => insertPivotSlicers(b, s, 4, 1, [1], parseXml, serialize));
	const picked = (await pickPivotSlicer(bytes, "Slicer_Kind", [0], parseXml, serialize)).bytes, p = await pivotItemsAt(picked, sheet, 4, 1, parseXml, serialize);
	assert.ok(typeof p !== "string", String(p));
	const groups = withGroup(p, "Coast", p.items.slice(0, 2).map((i) => i.key));
	assert.ok(typeof groups !== "string");
	const grouped = (await changePivot(picked, sheet, 4, 1, { groups }, parseXml, serialize)).bytes;
	const r = await refresh(grouped, await sales([...SALES_ROWS.slice(0, -1), ["Far", "C", 2024, 7, 1]]));
	assert.deepEqual(r.report.skipped, []);
	assert.deepEqual(await lines(r.bytes, sheet), ["Row Labels|Sum of Amt", "Coast|8", "East|3", "North|5", "South|1", "South|1", "Grand Total|9"]);
	assert.deepEqual((await copy(r.bytes)).at(-1), ["Far", "C", "2024", "7", "1"]);
	// And once its kind is picked, it's there.
	const far = await lines((await pickPivotSlicer(r.bytes, "Slicer_Kind", [0, 2], parseXml, serialize)).bytes, sheet);
	assert.ok(far.includes("Far|7"), far.join("; "));
});

void test("one that can't be refreshed says why and stays as it is", async () => {
	const { bytes } = await away(), headless = SALES_ROWS.map((r, i) => (i ? r : ["Area", ...r.slice(1)]));
	const lost = await refresh(bytes, await sales(headless));
	assert.equal(lost.bytes, bytes);
	assert.deepEqual(lost.report.skipped, ["PivotTable1: in Sales 2024.xlsx, its column Region was renamed or removed"]);
	const gone = await refresh(bytes, { why: "its data is in Sales 2024.xlsx, which isn't in the vault" });
	assert.deepEqual([gone.bytes === bytes, gone.report.skipped], [true, ["PivotTable1: its data is in Sales 2024.xlsx, which isn't in the vault"]]);
});

void test("a file that keeps no copy of the data is refreshed too", async () => {
	const { bytes, sheet } = await away(), zip = await JSZip.loadAsync(bytes), CACHE = "xl/pivotCache/pivotCacheDefinition1.xml", RELS = "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels";
	zip.remove("xl/pivotCache/pivotCacheRecords1.xml");
	zip.file(CACHE, (await zip.file(CACHE)!.async("string")).replace(' r:id="rId1"', ' saveData="0"'));
	zip.file(RELS, (await zip.file(RELS)!.async("string")).replace(/<Relationship Id="rId1"[^>]*>/, ""));
	zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace(/<Override PartName="\/xl\/pivotCache\/pivotCacheRecords1[^>]*>/, ""));
	const rows = SALES_ROWS.map((r) => [...r]);
	rows[1]![3] = 100;
	const r = await refresh(await zip.generateAsync({ type: "uint8array" }), await sales(rows));
	assert.ok(r.report.changed > 0);
	assert.ok((await lines(r.bytes, sheet)).at(-1)!.endsWith(`|${rows.slice(1).reduce((n, x) => n + Number(x[3]), 0)}`));
	const names = Object.keys((await JSZip.loadAsync(r.bytes)).files);
	assert.deepEqual(names.filter((n) => /pivotdata|pivotCacheRecords/i.test(n)), []);
	assert.match((await part(r.bytes, CACHE))!, /saveData="0"/);
});

void test("a pivot table another program wrote but never laid out is laid out", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [1], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize), want = await lines(bytes, sheet, "ABCD");
	const zip = await JSZip.loadAsync(bytes), DEF = "xl/pivotTables/pivotTable1.xml", CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
	zip.file(DEF, (await zip.file(DEF)!.async("string")).replace(/<location ref="[^"]*"/, '<location ref="A3"').replace(/<items [^]*?<\/items>/g, '<items count="1"><item t="default"/></items>').replace(/<(row|col)Items[^]*?<\/\1Items>/g, ""));
	zip.file(CACHE, (await zip.file(CACHE)!.async("string")).replace(/<sharedItems[^]*?(?:\/>|<\/sharedItems>)(?=<\/cacheField>)/g, "<sharedItems/>"));
	const bare = await applyEdits(await zip.generateAsync({ type: "uint8array" }), [...(await readWorkbook(bytes, parseXml)).sheets.find((s) => s.name === sheet)!.cells.keys()].map((ref) => ({ sheet, ref, value: null })), parseXml, serialize);
	assert.deepEqual(await lines(bare, sheet), []);
	const r = await refreshAll(bare, new Map(), parseXml, serialize);
	assert.deepEqual([r.report.relaid, r.report.skipped], [["PivotTable1"], []]);
	assert.deepEqual(await lines(r.bytes, sheet, "ABCD"), want);
	assert.deepEqual((await refreshAll(r.bytes, new Map(), parseXml, serialize)).report.relaid, []);
});

test("a pivot table that can't be read doesn't stop the others", async () => {
	const spec = { sheet: "Net Worth", rect: SALES, rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] } as unknown as PivotSpec;
	const good = await createPivot(await salesBook(parseXml, serialize), spec, parseXml, serialize), bad = await createPivot(good.bytes, { ...spec, rows: [1] }, parseXml, serialize);
	const zip = await JSZip.loadAsync(bad.bytes);
	zip.file(bad.path, (await zip.file(bad.path)!.async("string")).replace(/<pivotFields.*?<\/pivotFields>/, "").replace(/<location ref="[^"]*"/, '<location ref="H50"'));
	const r = await refreshAll(await zip.generateAsync({ type: "uint8array" }), new Map(), parseXml, serialize);
	assert.deepEqual([r.report.tables, r.report.skipped], [2, [`${bad.sheet}: its rows or columns can't be read`]]);
});

void test("the copy's lists say what they hold, those gone from the data too, and odd text stays as it is", async () => {
	const { bytes, sheet } = await away({ rows: [0], pages: [4] }), list = async (b: Uint8Array, name: string) => new RegExp(`<cacheField name="${name}"[^>]*>(<sharedItems.*?</sharedItems>)`).exec((await part(b, "xl/pivotCache/pivotCacheDefinition1.xml"))!)![1]!;
	const to = (v: string | number | null, region = "East") => sales(SALES_ROWS.map((r, i) => (i === 1 ? [region, r[1]!, r[2]!, r[3]!, v] : r)) as Rows);
	// Text among the numbers, then gone: the list still has it, and says so.
	const text = await refresh(bytes, await to("none")), gone = await refresh(text.bytes, await to(7));
	for (const b of [text.bytes, gone.bytes]) {
		const l = await list(b, "Qty");
		assert.match(l, /<s v="none"\/>/);
		assert.match(l, /containsMixedTypes="1"/);
		assert.doesNotMatch(l, /containsString="0"|containsSemiMixedTypes="0"/);
	}
	// The same for a blank, which is listed once when it comes back.
	const blank = await refresh(bytes, await to(null)), full = await refresh(blank.bytes, await to(7)), back = await refresh(full.bytes, await to(null));
	for (const b of [blank.bytes, full.bytes, back.bytes]) {
		const l = await list(b, "Qty");
		assert.match(l, /containsBlank="1"/);
		assert.equal(l.match(/<m\/>/g)!.length, 1);
	}
	// What looks like Excel's own code for a character is text here.
	const odd = await refresh(bytes, await to(1, "Order_x0020_Date"));
	assert.ok((await lines(odd.bytes, sheet)).includes("Order_x0020_Date|5"), String(await lines(odd.bytes, sheet)));
	assert.match(await list(odd.bytes, "Region"), /v="Order_x005F_x0020_Date"/);
});
