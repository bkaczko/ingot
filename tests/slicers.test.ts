import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readPictures } from "../src/pictures";
import { readSlicer, readTimeline, slicerSvg, periodCount, timelineLabel, timelinePeriods, timelineSvg, timelineView, timelineWindow } from "../src/slicers";
import { readWorkbook } from "../src/xlsx";
import { tableSlicerBook } from "./slicer-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;

test("a pivot table's slicer shows its cache's values, the picked ones shaded", async () => {
	const bytes = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	const pics = (await readPictures(bytes, parseXml, await readWorkbook(bytes, parseXml))).filter((p) => p.mime === "image/svg+xml");
	assert.deepEqual(pics.map((p) => p.name), ["Team", "Team"]);
	const one = await readSlicer(await JSZip.loadAsync(bytes), "Team", parseXml);
	// ETV isn't picked, Opp is; the blank has no data and the slicer hides those.
	assert.deepEqual(one!.items.map((i) => [i.text, i.picked]), [["ETV", false], ["Opp", true]]);
	assert.ok(pics[0]!.width > 100 && pics[0]!.height > 100);
});

test("a table's slicer shows the column's values, picked by the table's filter; its stand-in isn't drawn", async () => {
	const bytes = await tableSlicerBook();
	const wb = await readWorkbook(bytes, parseXml);
	const slicer = await readSlicer(await JSZip.loadAsync(bytes), "Fruit", parseXml, wb);
	assert.deepEqual(slicer!.items.map((i) => [i.text, i.picked]), [["Apple", true], ["Pear", false], ["Plum", false]]);
	assert.equal(slicer!.columns, 2);
	assert.deepEqual(slicer!.table, { name: "T", sheet: "S", col: 1 });
	const pics = await readPictures(bytes, parseXml, wb);
	assert.equal(pics.length, 1);
	const svg = new TextDecoder().decode(pics[0]!.data);
	assert.match(svg, />Apple</);
	assert.doesNotMatch(svg, /represents/);
	// Its buttons, two to a row under the caption, for a click to filter the table.
	assert.deepEqual(pics[0]!.slicer!.buttons.map((b) => [b.text, b.picked, Math.round(b.x), Math.round(b.y)]), [["Apple", true, 8, 34], ["Pear", false, Math.round(pics[0]!.slicer!.buttons[1]!.x), 34], ["Plum", false, 8, Math.round(34 + 25.33 + 4)]]);
	assert.match(slicerSvg(slicer!, 200, 120), /<text[^>]*>Fruit<\/text>/);
});

test("a timeline shows its periods, the picked span shaded, and says what's picked", async () => {
	const X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
	const zip = new JSZip();
	zip.file("xl/timelines/timeline1.xml", `<timelines xmlns="${X15}"><timeline name="Date" cache="NativeTimeline_Date" caption="Date" level="2" selectionLevel="2"/></timelines>`);
	zip.file("xl/timelineCaches/timelineCache1.xml", `<timelineCacheDefinition xmlns="${X15}" name="NativeTimeline_Date" sourceName="Date"><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="1" filterType="dateBetween"><selection startDate="2024-03-01T00:00:00" endDate="2024-06-01T00:00:00"/><bounds startDate="2024-01-01T00:00:00" endDate="2025-01-01T00:00:00"/></state></timelineCacheDefinition>`);
	const t = (await readTimeline(zip, "Date", parseXml))!;
	assert.equal(timelineLabel(t), "Mar 2024 - May 2024");
	const periods = timelinePeriods(t);
	assert.deepEqual([periods.length, periods[0]!.label, periods[11]!.label, periods[0]!.group], [12, "JAN", "DEC", "2024"]);
	const svg = timelineSvg(t, 600, 140);
	// Twelve months, three of them (Mar, Apr, May) in the accent colour.
	assert.equal((svg.match(/fill="#4472C4"\/>/g) ?? []).length, 3);
	assert.match(svg, /MONTHS ▾/);
	zip.file("xl/timelineCaches/timelineCache1.xml", `<timelineCacheDefinition xmlns="${X15}" name="NativeTimeline_Date" sourceName="Date"><state pivotCacheId="1"><bounds startDate="2023-01-01T00:00:00" endDate="2025-01-01T00:00:00"/></state></timelineCacheDefinition>`);
	const all = (await readTimeline(zip, "Date", parseXml))!;
	assert.equal(timelineLabel(all), "All Periods");
	assert.equal(timelinePeriods(all).length, 24);
});

test("a timeline of a century of days makes only the ones in view, and scrolls to any", () => {
	const d = (s: string) => new Date(`${s}T00:00:00Z`);
	const t = { caption: "When", level: 3, bounds: { start: d("1925-01-01"), end: d("2024-12-31") }, picked: null, showHeader: true, showSelectionLabel: true, showTimeLevel: true };
	assert.equal(periodCount(t), 36525);
	const v = timelineView(t, 352, 144);
	assert.deepEqual([v.buttons.length, v.buttons[0]!.start, v.bar], [12, "1925-01-01", { y: 104, h: 34, first: 0, last: 36513, page: 12 }]);
	assert.ok(v.svg.length < 6000);
	// Past either end is the end.
	assert.deepEqual([timelineView(t, 352, 144, undefined, 1e9).buttons.at(-1)!.start, timelineView(t, 352, 144, undefined, -5).buttons[0]!.start], ["2024-12-31", "1925-01-01"]);
	assert.equal(timelineView({ ...t, scroll: d("2024-02-27") }, 352, 144).buttons[2]!.start, "2024-02-29");
	assert.deepEqual([timelineWindow({ ...t, picked: { start: d("2000-01-05"), end: d("2000-01-06") } }, 352).first, timelineWindow({ ...t, scroll: d("2000-01-01"), picked: { start: d("2000-01-05"), end: d("2000-01-06") } }, 352).first], [27397, 27393]);
	// Every level counts its periods as it lists them, whatever day the dates start on.
	for (const level of [0, 1, 2, 3]) for (const start of ["2023-01-01", "2023-05-17", "2022-12-31"]) {
		const x = { ...t, level, bounds: { start: d(start), end: d("2024-08-09") } }, all = timelinePeriods(x);
		assert.equal(all.length, periodCount(x));
		assert.ok(all[0]!.start <= x.bounds.start && all[0]!.end >= x.bounds.start && all.at(-1)!.start <= x.bounds.end && all.at(-1)!.end >= x.bounds.end, `${level} ${start}`);
		assert.ok(all.every((p, i) => !i || p.start.getTime() === all[i - 1]!.end.getTime() + 86_400_000));
	}
	// The month that's nearly over doesn't write over the next one's name; a timeline too short for its bar has none.
	const at = (first: number) => [...timelineView(t, 352, 144, undefined, first).svg.matchAll(/>([A-Z]{3} \d{4})</g)].map((m) => m[1]);
	assert.deepEqual([at(0), at(30), at(25)], [["JAN 1925"], ["FEB 1925"], ["JAN 1925", "FEB 1925"]]);
	assert.equal(timelineView(t, 352, 110).bar, null);
});

test("a slicer on a grouped field shows its groups, not the dates under them", async () => {
	const zip = await JSZip.loadAsync(new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx")));
	const names = Object.keys(zip.files).filter((n) => /pivotCacheDefinition[^/]*\.xml$/.test(n));
	let hit = 0;
	for (const n of names) {
		const xml = await zip.file(n)!.async("string");
		const out = xml.replace(/(<cacheField name="Team"[^>]*>)([\s\S]*?)(<\/cacheField>)/, (_m, a: string, items: string, z: string) => { hit++; return `${a}${items}<fieldGroup base="0"><groupItems count="2"><s v="Jan"/><s v="Feb"/></groupItems></fieldGroup>${z}`; });
		zip.file(n, out);
	}
	assert.ok(hit);
	const slicer = await readSlicer(zip, "Team", parseXml);
	assert.ok(slicer!.items.length && slicer!.items.every((i) => ["Jan", "Feb", ""].includes(i.text)), JSON.stringify(slicer!.items));
});
