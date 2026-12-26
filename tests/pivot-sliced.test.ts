// Changing the fields of a pivot table that slicers or timelines filter: they stay on it, and go on filtering it.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { colToIndex, readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changePivot, pivotFieldsAt, pivotItemsAt } from "../src/pivot-change";
import type { PivotSpec } from "../src/pivot-create";
import { createPivot } from "../src/pivot-create";
import { groupField } from "../src/pivot-dates";
import { withGroup } from "../src/pivot-picked";
import { pickPivotSlicer, pickTimeline, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { insertTimeline } from "../src/timeline-insert";
import { SALES, salesPivot } from "./pivot-book";
import { NS, rowsXml, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const SUM = [{ field: 3, fn: "sum" as const }];
const at = (ref: string) => { const m = /^([A-Z]+)(\d+)/.exec(ref)!; return [Number(m[2]), colToIndex(m[1]!)] as const; };
const pivots = async (b: Uint8Array) => (await readWorkbook(b, parseXml)).pivots!;
/** The cells of a pivot table, row by row. */
async function shown(b: Uint8Array, sheet: string, k = 0): Promise<string[]> {
	const wb = await readWorkbook(b, parseXml), p = wb.pivots!.filter((x) => x.sheet === sheet)[k]!, m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(p.ref)!, s = wb.sheets.find((x) => x.name === sheet)!;
	return Array.from({ length: Number(m[4]) - Number(m[2]) + 1 }, (_, r) => Array.from({ length: colToIndex(m[3]!) - colToIndex(m[1]!) + 1 }, (_x, c) => String(s.cells.get(`${String.fromCharCode(64 + colToIndex(m[1]!) + c)}${Number(m[2]) + r}`)?.value ?? "")).join("|"));
}
async function change(b: Uint8Array, sheet: string, to: Partial<PivotSpec>, k = 0) {
	const p = (await pivots(b)).filter((x) => x.sheet === sheet)[k]!, [r, c] = at(p.ref), got = await pivotFieldsAt(b, sheet, r, c, parseXml);
	assert.ok(typeof got !== "string", String(got));
	return (await changePivot(b, sheet, r, c, { ...got.spec, ...to }, parseXml, serialize)).bytes;
}
/** Every reference between the parts that tie a pivot table to its cache and slicers. */
async function sound(b: Uint8Array) {
	const zip = await JSZip.loadAsync(b), names = Object.keys(zip.files).filter((n) => !n.endsWith("/")), text = (n: string) => zip.file(n)!.async("string");
	const wb = await text("xl/workbook.xml"), rels = await text("xl/_rels/workbook.xml.rels"), types = await text("[Content_Types].xml");
	const caches = [...wb.matchAll(/<pivotCache [^>]*>/g)].map((m) => ({ id: /cacheId="(\d+)"/.exec(m[0])![1], rid: /r:id="([^"]+)"/.exec(m[0])![1] }));
	const parts = names.filter((n) => /pivotCacheDefinition\d+\.xml$/.test(n));
	assert.equal(caches.length, parts.length);
	for (const m of types.matchAll(/PartName="\/([^"]+)"/g)) assert.ok(names.includes(m[1]!), `${m[1]} is typed but missing`);
	for (const n of names.filter((x) => /pivotTables\/pivotTable\d+\.xml$/.test(x))) {
		const def = parseXml(await text(n)).documentElement, target = /pivotCacheDefinition\d+\.xml/.exec(await text(n.replace("pivotTables/", "pivotTables/_rels/") + ".rels"))![0];
		const rid = [...rels.matchAll(/<Relationship [^>]*>/g)].find((m) => m[0].includes(target))![0];
		assert.equal(def.getAttribute("cacheId"), caches.find((c) => rid.includes(`Id="${c.rid}"`))!.id);
		const cache = parseXml(await text(`xl/pivotCache/${target}`)).documentElement, fields = Array.from(cache.getElementsByTagNameNS("*", "cacheField"));
		Array.from(def.getElementsByTagNameNS("*", "pivotField")).filter((x) => (x.parentNode as Element).localName === "pivotFields").forEach((pf, f) => {
			const xs = Array.from(pf.getElementsByTagNameNS("*", "item")).filter((it) => it.hasAttribute("x")).map((it) => Number(it.getAttribute("x")));
			const all = Array.from((fields[f]!.getElementsByTagNameNS("*", "groupItems")[0] ?? fields[f]!.getElementsByTagNameNS("*", "sharedItems")[0])?.childNodes ?? []).length;
			if (xs.length) assert.deepEqual([...xs].sort((a, b) => a - b), Array.from({ length: all }, (_, i) => i), `field ${f} of ${n}`);
		});
		// A slicer's picks are the items its pivot table shows.
		for (const s of names.filter((x) => /slicerCaches\/.*\.xml$/.test(x))) {
			const el = parseXml(await text(s)).documentElement;
			if (!Array.from(el.getElementsByTagNameNS("*", "pivotTable")).some((p) => p.getAttribute("name") === def.getAttribute("name"))) continue;
			const f = fields.findIndex((x) => x.getAttribute("name") === el.getAttribute("sourceName")), pf = Array.from(def.getElementsByTagNameNS("*", "pivotField")).filter((x) => (x.parentNode as Element).localName === "pivotFields")[f]!;
			const page = Array.from(def.getElementsByTagNameNS("*", "pageField")).find((p) => p.getAttribute("fld") === String(f))?.getAttribute("item"), items = Array.from(pf.getElementsByTagNameNS("*", "item"));
			const on = page ? [items[Number(page)]!.getAttribute("x")] : items.filter((it) => it.hasAttribute("x") && it.getAttribute("h") !== "1").map((it) => it.getAttribute("x"));
			assert.deepEqual(Array.from(el.getElementsByTagNameNS("*", "i")).filter((i) => i.getAttribute("s") === "1").map((i) => i.getAttribute("x")).sort(), on.sort(), `${s} and ${n}`);
			assert.ok((await text(`xl/pivotCache/${target}`)).includes(`pivotCacheId="${/pivotCacheId="(\d+)"/.exec(await text(s))![1]}"`));
		}
	}
	const wrong = (await refreshPivots(b, parseXml, serialize)).report;
	assert.deepEqual([wrong.changed, wrong.skipped, wrong.newItems, wrong.relaid], [0, [], [], []]);
}

void test("a slicer goes on filtering a pivot table whose fields change", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	// Slicers on a field off the table (Kind) and one on it (Region).
	let b = await insertPivotSlicers(bytes, sheet, 4, 1, [0, 1], parseXml, serialize);
	b = (await pickPivotSlicer(b, "Slicer_Kind", [0], parseXml, serialize)).bytes;
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Amt", "East|3", "North|7", "South|1", "Grand Total|11"]);
	await sound(b);
	// Years for the rows: still only Kind A, with Region gone from the table.
	b = await change(b, sheet, { rows: [2] });
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Amt", "2024|6", "2025|5", "Grand Total|11"]);
	await sound(b);
	// Both slicers still work, on fields that aren't on it.
	b = (await pickPivotSlicer(b, "Slicer_Region", [0], parseXml, serialize)).bytes;
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Amt", "2024|5", "2025|2", "Grand Total|7"]);
	b = (await pickPivotSlicer(b, "Slicer_Kind", [0, 1], parseXml, serialize)).bytes;
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Amt", "2024|5", "2025|10", "Grand Total|15"]);
	await sound(b);
	// And with their fields as rows, columns and a filter over the table.
	b = await change(b, sheet, { rows: [0], cols: [1] });
	assert.deepEqual(await shown(b, sheet), ["Sum of Amt|Column Labels||", "Row Labels|A|B|Grand Total", "North|7|8|15", "Grand Total|7|8|15"]);
	await sound(b);
	b = await change(b, sheet, { rows: [2], cols: [1], pages: [0] });
	assert.deepEqual(await shown(b, sheet), ["Sum of Amt|Column Labels||", "Row Labels|A|B|Grand Total", "2024|5||5", "2025|2|8|10", "Grand Total|7|8|15"]);
	await sound(b);
	b = (await pickPivotSlicer(b, "Slicer_Region", [0, 1, 2], parseXml, serialize)).bytes;
	assert.equal((await shown(b, sheet)).at(-1), "Grand Total|11|20|31");
	await sound(b);
});

void test("pivot tables sharing a slicer and a cache each change alone", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	let b = await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize);
	// A second pivot table on the same cache and slicer, as Excel makes by copying the first.
	const zip = await JSZip.loadAsync(b), def = await zip.file("xl/pivotTables/pivotTable1.xml")!.async("string"), rels = Object.keys(zip.files).find((n) => /worksheets\/_rels\//.test(n) && n.endsWith(".rels") && (zip.file(n) !== null))!;
	let of = rels;
	for (const n of Object.keys(zip.files)) if (/worksheets\/_rels\/.*\.rels$/.test(n) && (await zip.file(n)!.async("string")).includes("pivotTable1.xml")) of = n;
	zip.file("xl/pivotTables/pivotTable2.xml", def.replace(/ name="PivotTable1"/, ' name="PivotTable2"').replace('ref="A3:B7"', 'ref="A20:B24"'));
	zip.file("xl/pivotTables/_rels/pivotTable2.xml.rels", await zip.file("xl/pivotTables/_rels/pivotTable1.xml.rels")!.async("string"));
	zip.file(of, (await zip.file(of)!.async("string")).replace("</Relationships>", '<Relationship Id="rIdTwo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>'));
	zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace("</Types>", '<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>'));
	const slicer = Object.keys(zip.files).find((n) => /slicerCaches\/.*\.xml$/.test(n))!;
	zip.file(slicer, (await zip.file(slicer)!.async("string")).replace(/<pivotTable tabId="(\d+)" name="PivotTable1"\/>/, '$&<pivotTable tabId="$1" name="PivotTable2"/>'));
	const cells = await shown(b, sheet);
	b = await applyEdits(await zip.generateAsync({ type: "uint8array" }), cells.flatMap((l, r) => l.split("|").map((v, c) => ({ sheet, ref: `${"AB"[c]}${20 + r}`, value: v !== "" && Number.isFinite(Number(v)) ? Number(v) : v }))), parseXml, serialize);
	await sound(b);
	const two = (await pivots(b)).findIndex((p) => p.ref === "A20:B24"), one = 1 - two;
	b = await change(b, sheet, { rows: [2], values: [{ field: 4, fn: "sum" }] }, two);
	const second = async () => shown(b, sheet, (await pivots(b)).findIndex((p) => p.ref.startsWith("A20"))), first = async () => shown(b, sheet, (await pivots(b)).findIndex((p) => p.ref.startsWith("A3")));
	assert.deepEqual([await first(), await second()], [cells, ["Row Labels|Sum of Qty", "2024|8", "2025|13", "Grand Total|21"]], String(one));
	await sound(b);
	b = (await pickPivotSlicer(b, "Slicer_Kind", [1], parseXml, serialize)).bytes;
	assert.deepEqual([await first(), await second()], [["Row Labels|Sum of Amt", "North|8", "South|12", "Grand Total|20"], ["Row Labels|Sum of Qty", "2024|2", "2025|3", "Grand Total|5"]]);
	await sound(b);
});

const STYLES = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;
void test("a timeline goes on filtering a pivot table whose fields change", async () => {
	const rows = rowsXml({ 1: { A: "When", B: "Fruit", C: "Qty" }, 2: { A: 45306, B: "Apple", C: 1 }, 3: { A: 45361, B: "Pear", C: 2 }, 4: { A: 45371, B: "Apple", C: 3 }, 5: { A: 45448, B: "Pear", C: 4 } });
	const book = await smallBook({ S: rows.replace(/<c r="A([2-9])"/g, `<c r="A$1" s="1"`) }, { wbRels: [["rId70", "styles", "styles.xml"]], parts: { "xl/styles.xml": STYLES }, types: `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` });
	const made = await createPivot(book, { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 3 }, rows: [1], cols: [], values: [{ field: 2, fn: "sum" }] }, parseXml, serialize), sheet = made.sheet;
	let b = await insertTimeline(made.bytes, sheet, 4, 1, 0, 2, parseXml, serialize);
	const cache = /name="(NativeTimeline_[^"]+)"/.exec(await (await JSZip.loadAsync(b)).file("xl/timelineCaches/timelineCache1.xml")!.async("string"))![1]!;
	b = await change(b, sheet, { values: [{ field: 2, fn: "sum" }, { field: 2, fn: "count" }] });
	await sound(b);
	b = (await pickTimeline(b, cache, "2024-03-01", "2024-03-31", parseXml, serialize)).bytes;
	assert.deepEqual(await shown(b, sheet), ["|Values|", "Row Labels|Sum of Qty|Count of Qty", "Apple|3|1", "Pear|2|1", "Grand Total|5|2"]);
	b = await change(b, sheet, { values: [{ field: 2, fn: "max" }], grandRow: false });
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Max of Qty", "Apple|3", "Pear|2"]);
	const zip = await JSZip.loadAsync(b), def = await zip.file(Object.keys(zip.files).find((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n))!)!.async("string");
	assert.match(def, /<filters count="1"><filter [^>]*fld="0" type="dateBetween".*useWholeDay="1"/s);
	await sound(b);
	// The dates themselves for the rows.
	b = await change(b, sheet, { rows: [0], grandRow: true });
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Max of Qty", "45361|2", "45371|3", "Grand Total|3"]);
	await sound(b);
	// A date the cache hasn't listed goes in it, and the timeline filters it.
	const later = await change(await applyEdits(b, [{ sheet: "S", ref: "A2", value: 45380 }], parseXml, serialize), sheet, {});
	await sound(later);
	assert.deepEqual(await shown(later, sheet), ["Row Labels|Max of Qty", "45361|2", "45371|3", "45380|1", "Grand Total|3"]);
	assert.match(await (await JSZip.loadAsync(later)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"), /<d v="2024-03-29T00:00:00"/);
	b = (await pickTimeline(b, cache, null, null, parseXml, serialize)).bytes;
	assert.equal((await shown(b, sheet)).length, 6);
	await sound(b);
	// Dates grouped by month and year beside the timeline on them.
	b = await change(b, sheet, { rows: [groupField(3, 0, "years"), groupField(3, 0, "months")], values: [{ field: 2, fn: "sum" }] });
	await sound(b);
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Qty", "2024|10", "Jan|1", "Mar|5", "Jun|4", "Grand Total|10"]);
	b = (await pickTimeline(b, cache, "2024-03-01", "2024-03-31", parseXml, serialize)).bytes;
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Qty", "2024|5", "Mar|5", "Grand Total|5"]);
	await sound(b);
	b = await change(b, sheet, { rows: [1] });
	await sound(b);
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Qty", "Apple|3", "Pear|2", "Grand Total|5"]);
});

void test("what its slicers can't follow is said", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const b = await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize);
	const more = await applyEdits(b, [{ sheet: "Net Worth", ref: `K${SALES.r2}`, value: "C" }], parseXml, serialize);
	// A new item joins the slicer, picked as the others are: with a filter on, it's left out.
	const all = await change(more, sheet, { rows: [2] });
	await sound(all);
	assert.equal((await shown(all, sheet)).at(-1), "Grand Total|31");
	const cache = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("xl/slicerCaches/slicerCache1.xml")!.async("string");
	assert.match((await cache(all)).replace(/ xmlns="[^"]*"/g, ""), /<items count="3"><i x="0" s="1"\/><i x="1" s="1"\/><i x="2" s="1"\/><\/items>/);
	const picked = await change((await pickPivotSlicer(more, "Slicer_Kind", [0], parseXml, serialize)).bytes, sheet, { rows: [2] });
	await sound(picked);
	assert.match((await cache(picked)).replace(/ xmlns="[^"]*"/g, ""), /<i x="2"\/><\/items>/);
});

void test("Excel's own pivot table with a slicer changes and goes on with it", async () => {
	const data = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx")), fresh = (await refreshPivots(data, parseXml, serialize)).bytes;
	const both = async (b: Uint8Array) => { const list = (await pivots(b)).filter((p) => p.sheet === "Pie Charts"); return (await Promise.all(list.map((_, k) => shown(b, "Pie Charts", k)))).map((x) => x.join("\n")).sort(); };
	// The same fields again give what a refresh does, chart and slicer kept.
	let b = data;
	for (const top of ["A3:", "A20:"]) b = await change(b, "Pie Charts", {}, (await pivots(b)).filter((p) => p.sheet === "Pie Charts").findIndex((p) => p.ref.startsWith(top)));
	assert.deepEqual(await both(b), await both(fresh));
	const parts = async (x: Uint8Array, like: RegExp) => { const zip = await JSZip.loadAsync(x); return Promise.all(Object.keys(zip.files).filter((n) => like.test(n)).sort().map((n) => zip.file(n)!.async("string"))); };
	assert.deepEqual(await parts(b, /slicerCaches\/.*\.xml$/), await parts(fresh, /slicerCaches\/.*\.xml$/));
});

void test("a filter that hides only the blank goes once there are no blanks", async () => {
	// Excel's own file, whose data changed after it was saved: "O" and the blanks are 0 and "N/A" now. As Excel for the web opens it.
	const data = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	const at = async (b: Uint8Array) => { const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === "Pie Charts")!; return Array.from({ length: 11 }, (_, i) => `${String(s.cells.get(`A${20 + i}`)?.value ?? "")}|${Math.round(Number(s.cells.get(`B${20 + i}`)?.value) * 100)}`).slice(1); };
	const want = ["6|23", "11|13", "13|13", "16|8", "18|3", "19|10", "20|10", "0|3", "N/A|18", "Grand Total|100"];
	assert.deepEqual(await at((await refreshPivots(data, parseXml, serialize)).bytes), want);
	// Hiding another item too, the filter stays and the new items are left out.
	const zip = await JSZip.loadAsync(data), path = "xl/pivotTables/pivotTable1.xml", xml = await zip.file(path)!.async("string");
	zip.file(path, xml.replace('<item x="8"/>', '<item h="1" x="8"/>'));
	assert.deepEqual(await at((await refreshPivots(await zip.generateAsync({ type: "uint8array" }), parseXml, serialize)).bytes), ["6|32", "11|18", "13|18", "18|4", "19|14", "20|14", "Grand Total|100", "|NaN", "|NaN", "|NaN"]);
});

/** Groups items of the field at a pivot table's cell, by their labels; none ungroups the group there. */
async function pick(b: Uint8Array, sheet: string, label: string, name: string, labels: string[], k = 0) {
	const p = (await pivots(b)).filter((x) => x.sheet === sheet)[k]!, [r, c] = at(p.ref), row = r + (await shown(b, sheet, k)).findIndex((l) => l.startsWith(`${label}|`));
	const f = await pivotItemsAt(b, sheet, row, c, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const groups = withGroup(f, name, f.items.filter((i) => labels.includes(i.label)).map((i) => i.key), f.group);
	assert.ok(typeof groups !== "string", String(groups));
	return (await changePivot(b, sheet, row, c, { groups }, parseXml, serialize)).bytes;
}
/** A second pivot table on the first's cache and slicers, 17 rows down, as Excel makes by copying it. */
async function twin(b: Uint8Array, sheet: string) {
	const zip = await JSZip.loadAsync(b), path = Object.keys(zip.files).find((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n))!, def = await zip.file(path)!.async("string"), file = path.split("/").pop()!, cells = await shown(b, sheet);
	const down = /<location ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"/.exec(def)!, ref = `${down[1]}${Number(down[2]) + 17}:${down[3]}${Number(down[4]) + 17}`;
	zip.file("xl/pivotTables/pivotTable99.xml", def.replace(/(<pivotTableDefinition[^>]*?) name="[^"]*"/, '$1 name="Twin"').replace(/(<location ref=")[^"]*/, `$1${ref}`));
	zip.file("xl/pivotTables/_rels/pivotTable99.xml.rels", await zip.file(`xl/pivotTables/_rels/${file}.rels`)!.async("string"));
	for (const n of Object.keys(zip.files)) if (/worksheets\/_rels\/.*\.rels$/.test(n)) { const x = await zip.file(n)!.async("string"); if (x.includes(file)) zip.file(n, x.replace("</Relationships>", '<Relationship Id="rIdTwin" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable99.xml"/></Relationships>')); }
	zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace("</Types>", '<Override PartName="/xl/pivotTables/pivotTable99.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>'));
	for (const n of Object.keys(zip.files)) if (/slicerCaches\/.*\.xml$/.test(n)) zip.file(n, (await zip.file(n)!.async("string")).replace(/<pivotTable tabId="(\d+)" name="[^"]*"\/>/, '$&<pivotTable tabId="$1" name="Twin"/>'));
	return applyEdits(await zip.generateAsync({ type: "uint8array" }), cells.flatMap((l, r) => l.split("|").map((v, c) => ({ sheet, ref: `${"ABCDEF"[c]}${20 + r}`, value: v !== "" && Number.isFinite(Number(v)) ? Number(v) : v }))), parseXml, serialize);
}

void test("items are grouped by hand beside slicers", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	let b = await insertPivotSlicers(bytes, sheet, 4, 1, [0, 1], parseXml, serialize);
	const before = await shown(b, sheet);
	b = await pick(b, sheet, "East", "Coast", ["East", "North"]);
	await sound(b);
	assert.deepEqual(await shown(b, sheet), ["Row Labels|Sum of Amt", "Coast|18", "East|3", "North|15", "South|13", "South|13", "Grand Total|31"]);
	// Both slicers filter it still, the one on the items grouped too.
	const a = (await pickPivotSlicer(b, "Slicer_Kind", [0], parseXml, serialize)).bytes;
	assert.deepEqual(await shown(a, sheet), ["Row Labels|Sum of Amt", "Coast|10", "East|3", "North|7", "South|1", "South|1", "Grand Total|11"]);
	await sound(a);
	const r = (await pickPivotSlicer(b, "Slicer_Region", [0], parseXml, serialize)).bytes;
	assert.deepEqual(await shown(r, sheet), ["Row Labels|Sum of Amt", "Coast|15", "North|15", "Grand Total|15"]);
	await sound(r);
	// An item that's new is a group by itself, and in the slicer; with one picked there, it's left out.
	const isle = async (x: Uint8Array) => { const n = (await refreshPivots(await applyEdits(x, [{ sheet: "Net Worth", ref: `J${SALES.r2}`, value: "Isle" }], parseXml, serialize), parseXml, serialize)).bytes; await sound(n); return shown(n, sheet); };
	const all = await isle(b);
	assert.equal(all.filter((l) => l.startsWith("Isle|")).length, 2, all.join());
	assert.equal(all.at(-1), "Grand Total|31");
	assert.ok(!(await isle(r)).some((l) => l.startsWith("Isle")));
	// Another group, one taken apart, and none left.
	b = await pick(b, sheet, "South", "Rest", ["South", "East"]);
	await sound(b);
	assert.ok((await shown(b, sheet)).includes("Rest|16"), (await shown(b, sheet)).join());
	for (const g of ["Rest", "Coast"]) { b = await pick(b, sheet, g, g, []); await sound(b); }
	assert.deepEqual(await shown(b, sheet), before);
	const cache = await (await JSZip.loadAsync(b)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
	assert.doesNotMatch(cache, /fieldGroup|databaseField/);
});

void test("numbers, dates and calculated fields are grouped and added beside slicers", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	let b = await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize);
	b = await change(b, sheet, { rows: [3], numberGroups: [{ field: 3, step: 5 }] });
	await sound(b);
	const ranges = await shown(b, sheet);
	assert.equal(ranges.at(-1), "Grand Total|31");
	b = await change(b, sheet, { numberGroups: [{ field: 3, step: 10, start: 0 }] });
	await sound(b);
	assert.notDeepEqual(await shown(b, sheet), ranges);
	b = await change(b, sheet, { rows: [0], numberGroups: [], calculated: [{ name: "Double", formula: "=Amt*2" }], values: [{ field: 3, fn: "sum" }] });
	await sound(b);
	const p = (await pivots(b))[0]!, got = await pivotFieldsAt(b, sheet, ...at(p.ref), parseXml);
	assert.ok(typeof got !== "string", String(got));
	assert.deepEqual(got.spec.calculated?.map((c) => c.name), ["Double"]);
	b = await pick(b, sheet, "East", "Coast", ["East", "North"]);
	await sound(b);
	// The calculated field goes, and the groups after it move up.
	b = await change(b, sheet, { calculated: [] });
	await sound(b);
	assert.ok((await shown(b, sheet)).includes("Coast|18"));
	b = (await pickPivotSlicer(b, "Slicer_Kind", [0], parseXml, serialize)).bytes;
	assert.equal((await shown(b, sheet)).at(-1), "Grand Total|11");
	await sound(b);
});

void test("groups change beside another pivot table on the same slicer, unless it uses them", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	let b = await twin(await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize), sheet);
	await sound(b);
	const which = async (x: Uint8Array, twin: boolean) => (await pivots(x)).filter((p) => p.sheet === sheet).findIndex((p) => p.ref.startsWith("A20") === twin), other = await shown(b, sheet, await which(b, true));
	b = await pick(b, sheet, "East", "Coast", ["East", "North"], await which(b, false));
	await sound(b);
	assert.deepEqual([(await shown(b, sheet, await which(b, false)))[1], await shown(b, sheet, await which(b, true))], ["Coast|18", other]);
	// Both use the groups: neither changes them alone.
	const both = await pick(b, sheet, "East", "Coast", ["East", "North"], await which(b, true)).catch((e: Error) => e.message);
	assert.match(String(both), /another pivot table on the same data uses Region2/);
	b = (await pickPivotSlicer(b, "Slicer_Kind", [0], parseXml, serialize)).bytes;
	assert.deepEqual([(await shown(b, sheet, await which(b, false))).at(-1), (await shown(b, sheet, await which(b, true))).at(-1)], ["Grand Total|11", "Grand Total|11"]);
	await sound(b);
	b = await pick(b, sheet, "Coast", "Coast", [], await which(b, false));
	await sound(b);
});

void test("groups a slicer shows aren't changed under it", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [3], cols: [], values: SUM }, parseXml, serialize), b = await insertPivotSlicers(bytes, sheet, 4, 1, [3], parseXml, serialize);
	await assert.rejects(change(b, sheet, { numberGroups: [{ field: 3, step: 5 }] }), /a slicer filters it by Amt/);
});
