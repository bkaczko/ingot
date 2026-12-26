import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { deleteDrawing, placeDrawing } from "../src/drawings";
import { groupField } from "../src/pivot-dates";
import { readPictures } from "../src/pictures";
import { createPivot } from "../src/pivot-create";
import { pickTimeline, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { duplicateSheet } from "../src/sheet-copy";
import { deleteTimeline } from "../src/timeline-delete";
import { insertTimeline, timelineFields, usualLevel } from "../src/timeline-insert";
import { indexToCol, readWorkbook } from "../src/xlsx";
import type { PivotSpec } from "../src/pivot-create";
import { NS, rowsXml, smallBook } from "./small-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)?.async("string") ?? "";
const names = async (b: Uint8Array) => Object.values((await JSZip.loadAsync(b)).files).filter((f) => !f.dir).map((f) => f.name).sort();

const STYLES = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;

/** Sheet S: When (15 January, 10 March, 20 March and 5 June 2024), Fruit and Qty; and a new pivot table on it. */
async function pivot(spec: Partial<PivotSpec> = {}, edit: (sheet: string) => string = (s) => s): Promise<{ bytes: Uint8Array; sheet: string }> {
	const rows = rowsXml({ 1: { A: "When", B: "Fruit", C: "Qty" }, 2: { A: 45306, B: "Apple", C: 1 }, 3: { A: 45361, B: "Pear", C: 2 }, 4: { A: 45371, B: "Apple", C: 3 }, 5: { A: 45448, B: "Pear", C: 4 } });
	const book = await smallBook({ S: edit(rows.replace(/<c r="A([2-9])"/g, `<c r="A$1" s="1"`)) }, { wbRels: [["rId70", "styles", "styles.xml"]], parts: { "xl/styles.xml": STYLES }, types: `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` });
	return createPivot(book, { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 3 }, rows: [1], cols: [], values: [{ field: 2, fn: "sum" }], ...spec }, parseXml, serialize);
}

const shownOf = async (b: Uint8Array) => (await readPictures(b, parseXml, await readWorkbook(b, parseXml))).filter((p) => p.slicer?.timeline);
/** The pivot table's cells, as "Apple 4". */
const lines = async (b: Uint8Array, sheet: string) => {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!;
	return Array.from({ length: 12 }, (_, r) => [1, 2, 3].map((c) => s.cells.get(`${indexToCol(c)}${r + 3}`)?.text ?? "").join(" ").trim()).filter(Boolean);
};

test("a new timeline is listed everywhere Excel lists one, drawn, and filters", async () => {
	const { bytes, sheet } = await pivot();
	const got = await timelineFields(bytes, sheet, 4, 1, parseXml);
	assert.deepEqual(got, { name: "PivotTable1", fields: [{ field: 0, name: "When", from: 2024, to: 2024 }] });
	const b = await insertTimeline(bytes, sheet, 4, 1, 0, 2, parseXml, serialize);
	assert.match(await part(b, "xl/workbook.xml"), /<definedName name="NativeTimeline_When">#N\/A<\/definedName>.*<ext uri="\{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9\}"[^>]*><x15:timelineCacheRefs><x15:timelineCacheRef [^>]*r:id="rId\d+"\/><\/x15:timelineCacheRefs><\/ext><\/extLst><\/workbook>/);
	const sheetPart = (await names(b)).filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).at(-1)!;
	assert.match(await part(b, sheetPart), /<drawing [^>]*\/><extLst><ext uri="\{7E03D99C-DC04-49d9-9315-930204A7B6E9\}"[^>]*><x15:timelineRefs><x15:timelineRef [^>]*r:id="rId\d+"\/>/);
	assert.match(await part(b, "xl/_rels/workbook.xml.rels"), /Type="http:\/\/schemas\.microsoft\.com\/office\/2011\/relationships\/timelineCache" Target="timelineCaches\/timelineCache1\.xml"/);
	const types = await part(b, "[Content_Types].xml");
	assert.match(types, /timeline1\.xml" ContentType="application\/vnd\.ms-excel\.timeline\+xml"/);
	assert.match(types, /timelineCache1\.xml" ContentType="application\/vnd\.ms-excel\.timelineCache\+xml"/);
	// The cache it reads has an id of its own, the same as the timeline names, and holds dates.
	const cache = await part(b, "xl/pivotCache/pivotCacheDefinition1.xml"), own = await part(b, "xl/timelineCaches/timelineCache1.xml");
	const id = /pivotCacheId="(\d+)"/.exec(own)![1]!;
	assert.ok(cache.includes(`<x14:pivotCacheDefinition pivotCacheId="${id}"/>`));
	assert.match(cache, /name="When" numFmtId="14"><sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2024-01-15T00:00:00" maxDate="2024-06-06T00:00:00"\/>/);
	assert.match(own, /filterType="unknown"><bounds startDate="2024-01-01T00:00:00" endDate="2025-01-01T00:00:00"\/>/);

	const [pic] = await shownOf(b);
	assert.equal(pic!.slicer!.buttons.length, 12);
	assert.ok(pic!.slicer!.buttons.every((x) => x.picked) && pic!.from.col >= 2);
	assert.deepEqual(await lines(b, sheet), await lines(bytes, sheet));
	const march = pic!.slicer!.buttons[2]!;
	const picked = await pickTimeline(b, pic!.slicer!.timeline!, march.start!, march.end!, parseXml, serialize);
	assert.deepEqual(picked.report.skipped, []);
	assert.deepEqual((await shownOf(picked.bytes))[0]!.slicer!.buttons.flatMap((x, i) => (x.picked ? [i] : [])), [2]);
	assert.deepEqual((await lines(picked.bytes, sheet)).slice(1), ["Apple 3", "Pear 2", "Grand Total 5"]);
	// Moved like any drawing, then deleted, which lets the dates go.
	const drawing = (await names(b)).find((n) => /drawings\/drawing\d+\.xml$/.test(n))!, target = { sheet, drawing, index: 0 };
	const moved = await placeDrawing(picked.bytes, target, { x: 400, y: 200, w: 352, h: 144 }, parseXml, serialize);
	assert.ok((await shownOf(moved))[0]!.from.row > pic!.from.row);
	const gone = (await deleteTimeline(moved, target, "NativeTimeline_When", parseXml, serialize)).bytes;
	assert.ok(!(await names(gone)).some((n) => /timeline/i.test(n)));
	assert.doesNotMatch(await part(gone, "xl/workbook.xml"), /imeline/);
	assert.deepEqual(await lines(gone, sheet), await lines(bytes, sheet));
});

test("one on the pivot table's own rows of dates, or on grouped dates, filters them", async () => {
	for (const spec of [{ rows: [0] }, { rows: [groupField(3, 0, "months")] }, { rows: [groupField(3, 0, "years"), groupField(3, 0, "months")] }]) {
		const { bytes, sheet } = await pivot(spec);
		const got = await timelineFields(bytes, sheet, 4, 1, parseXml);
		assert.ok(typeof got !== "string", `${JSON.stringify(spec)}: ${JSON.stringify(got)}`);
		assert.deepEqual(got.fields.map((f) => [f.name, f.from, f.to]), [["When", 2024, 2024]]);
		const b = await insertTimeline(bytes, sheet, 4, 1, got.fields[0]!.field, 1, parseXml, serialize);
		// Its cells are as they were, and a refresh finds nothing new.
		assert.deepEqual((await refreshPivots(b, parseXml, serialize)).report.newItems, []);
		assert.deepEqual(await lines(b, sheet), await lines(bytes, sheet));
		const r = await pickTimeline(b, "NativeTimeline_When", "2024-01-01", "2024-03-31", parseXml, serialize);
		assert.deepEqual(r.report.skipped, []);
		assert.match((await lines(r.bytes, sheet)).at(-1)!, /^Grand Total 6$/);
	}
});

test("a second timeline of the same dates shares the first one's cache; with a slicer, both share the pivot cache's id", async () => {
	const { bytes, sheet } = await pivot();
	let b = await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize);
	b = await insertTimeline(b, sheet, 4, 1, 0, 2, parseXml, serialize);
	b = await insertTimeline(b, sheet, 4, 1, 0, 0, parseXml, serialize);
	const all = await names(b);
	assert.equal(all.filter((n) => /timelineCaches\/timelineCache/.test(n)).length, 1);
	assert.equal(all.filter((n) => /timelines\/timeline/.test(n)).length, 1);
	assert.match(await part(b, "xl/timelines/timeline1.xml"), /name="When" .*level="2".*name="When 1" .*level="0"/);
	const id = async (n: string) => /pivotCacheId="(\d+)"/.exec(await part(b, n))![1];
	assert.equal(await id("xl/timelineCaches/timelineCache1.xml"), await id("xl/slicerCaches/slicerCache1.xml"));
	assert.equal(((await part(b, "xl/pivotCache/pivotCacheDefinition1.xml")).match(/<x14:pivotCacheDefinition/g) ?? []).length, 1);
	assert.deepEqual((await shownOf(b)).map((p) => p.slicer!.buttons.length), [12, 1]);
	const left = await deleteDrawing(b, { sheet, drawing: all.find((n) => /drawings\/drawing\d/.test(n))!, index: 1 }, parseXml, serialize);
	assert.deepEqual((await shownOf(left)).map((p) => p.slicer!.buttons.length), [1]);
});

test("only columns that hold nothing but dates can have one, which starts at the finest level that fits", async () => {
	const { bytes, sheet } = await pivot({}, (s) => s.replace(/<c r="A3" s="1"><v>[^<]*<\/v><\/c>/, `<c r="A3" t="inlineStr"><is><t>soon</t></is></c>`));
	assert.match(String(await timelineFields(bytes, sheet, 4, 1, parseXml)), /no column of dates/);
	await assert.rejects(insertTimeline(bytes, sheet, 4, 1, 0, 2, parseXml, serialize), /column of dates/);
	const ok = await pivot();
	assert.match(String(await timelineFields(ok.bytes, "S", 1, 1, parseXml)), /Select a cell of a pivot table/);
	await assert.rejects(insertTimeline(ok.bytes, ok.sheet, 4, 1, 2, 2, parseXml, serialize), /column of dates/);
	// An empty cell among the dates is fine.
	const gap = await pivot({}, (s) => s.replace(/<c r="A3" s="1"><v>[^<]*<\/v><\/c>/, ""));
	assert.match(await part(await insertTimeline(gap.bytes, gap.sheet, 4, 1, 0, 2, parseXml, serialize), "xl/pivotCache/pivotCacheDefinition1.xml"), /name="When" numFmtId="14"><sharedItems containsNonDate="0" containsDate="1" containsString="0" containsBlank="1" minDate/);
	assert.deepEqual([1, 2, 3, 4, 9, 40].map((n) => usualLevel({ from: 2000, to: 1999 + n })), [2, 1, 1, 0, 0, 0]);
	await assert.rejects(insertTimeline(ok.bytes, ok.sheet, 4, 1, 0, 4, parseXml, serialize), /Pick years, quarters, months or days/);
});

test("a timeline of days opens at the first date, scrolls, and picks a day or a span of them", async () => {
	const { bytes, sheet } = await pivot({}, (s) => s.replace("<v>45371</v>", "<v>45371.6</v>"));
	const b = await insertTimeline(bytes, sheet, 4, 1, 0, 3, parseXml, serialize);
	assert.match(await part(b, "xl/timelines/timeline1.xml"), /level="3" selectionLevel="3" scrollPosition="2024-01-15T00:00:00"\/>/);
	const [p] = await shownOf(b);
	assert.equal(p!.width, 408);
	assert.deepEqual(p!.slicer!.buttons.map((x) => x.start), Array.from({ length: 14 }, (_, i) => `2024-01-${15 + i}`));
	assert.equal(p!.slicer!.buttons[0]!.text, "15 Jan 2024");
	// 20 March, at 2:24 pm, is a day's click away.
	const r = await pickTimeline(b, "NativeTimeline_When", "2024-03-20", "2024-03-20", parseXml, serialize);
	assert.deepEqual((await lines(r.bytes, sheet)).slice(1), ["Apple 3", "Grand Total 3"]);
	assert.match(await part(r.bytes, "xl/timelineCaches/timelineCache1.xml"), /<selection startDate="2024-03-20T00:00:00" endDate="2024-03-20T00:00:00"\/>/);
	// Shown again, it's scrolled to what's picked.
	assert.deepEqual((await shownOf(r.bytes))[0]!.slicer!.buttons.map((x) => [x.start, x.picked]).slice(0, 2), [["2024-03-20", true], ["2024-03-21", false]]);
	const span = await pickTimeline(b, "NativeTimeline_When", "2024-03-10", "2024-03-20", parseXml, serialize);
	assert.deepEqual((await lines(span.bytes, sheet)).slice(1), ["Apple 3", "Pear 2", "Grand Total 5"]);
	assert.equal((await shownOf(span.bytes))[0]!.slicer!.buttons.filter((x) => x.picked).length, 11);
	// Months fit whole, so there's nothing to scroll.
	assert.doesNotMatch(await part(await insertTimeline(bytes, sheet, 4, 1, 0, 2, parseXml, serialize), "xl/timelines/timeline1.xml"), /scrollPosition/);
});

test("a pick of days that ends on the 1st shows whole on a timeline of months too", async () => {
	const { bytes, sheet } = await pivot();
	let b = await insertTimeline(bytes, sheet, 4, 1, 0, 3, parseXml, serialize);
	b = await insertTimeline(b, sheet, 4, 1, 0, 2, parseXml, serialize);
	const r = await pickTimeline(b, "NativeTimeline_When", "2024-01-15", "2024-03-01", parseXml, serialize);
	const months = (await shownOf(r.bytes))[1]!.slicer!;
	assert.deepEqual(months.buttons.filter((x) => x.picked).map((x) => x.start), ["2024-01-01", "2024-02-01", "2024-03-01"]);
});

test("a copied sheet's timeline filters the copy's own pivot table, and the sheet's own timeline the sheet's", async () => {
	const { bytes, sheet } = await pivot();
	const one = await insertTimeline(await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize), sheet, 4, 1, 0, 2, parseXml, serialize);
	const { bytes: b, name } = await duplicateSheet(one, sheet, parseXml, serialize);
	const shown = await shownOf(b);
	assert.deepEqual(shown.map((p) => [p.sheet, p.name, p.slicer!.timeline]), [[sheet, "When", "NativeTimeline_When"], [name, "When", "NativeTimeline_When1"]]);
	assert.deepEqual((await readPictures(b, parseXml, await readWorkbook(b, parseXml))).filter((p) => p.slicer?.pivot).map((p) => [p.sheet, p.slicer!.pivot]), [[sheet, "Slicer_Fruit"], [name, "Slicer_Fruit1"]]);
	const wb = await part(b, "xl/workbook.xml");
	assert.equal(wb.match(/<x15:timelineCacheRef /g)!.length, 2);
	assert.match(wb, /<definedName name="NativeTimeline_When">#N\/A<\/definedName><definedName name="NativeTimeline_When1">#N\/A/);
	assert.match(await part(b, "xl/timelines/timeline2.xml"), /<timeline name="When 1" cache="NativeTimeline_When1" caption="When"/);
	const types = await part(b, "[Content_Types].xml"), ids = [...(await part(b, "xl/_rels/workbook.xml.rels")).matchAll(/ Id="([^"]+)"/g)].map((m) => m[1]);
	assert.ok(["timelines/timeline2.xml", "timelineCaches/timelineCache2.xml"].every((n) => types.includes(`/xl/${n}"`)) && new Set(ids).size === ids.length);
	const tab = (n: string) => new RegExp(`name="${n.replace(/[()]/g, "\\$&")}" sheetId="(\\d+)"`).exec(wb)![1];
	assert.match(await part(b, "xl/timelineCaches/timelineCache2.xml"), new RegExp(`<pivotTable tabId="${tab(name)}"`));
	const all = await lines(b, sheet);
	const picked = (await pickTimeline(b, "NativeTimeline_When1", "2024-03-01", "2024-03-31", parseXml, serialize)).bytes;
	assert.deepEqual(await lines(picked, sheet), all);
	assert.notDeepEqual(await lines(picked, name), all);
	assert.deepEqual((await lines(picked, name)).slice(1), ["Apple 3", "Pear 2", "Grand Total 5"]);
	// A copy of the copy, filtered as it is.
	const again = await duplicateSheet(picked, name, parseXml, serialize);
	assert.deepEqual(await lines(again.bytes, again.name), await lines(picked, name));
	assert.equal(new Set((await shownOf(again.bytes)).map((p) => p.slicer!.timeline)).size, 3);
});
