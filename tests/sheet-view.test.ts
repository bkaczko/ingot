import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { openingZoom, savedView, setHeadings, setZoom, zoomed } from "../src/sheet-view";
import { readWorkbook } from "../src/xlsx";
import { smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const sheet = (view: string) => `<worksheet><sheetViews>${view}</sheetViews><sheetData/></worksheet>`;
const xmlOf = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string");

test("a sheet's saved zoom and headings are read from its first view, and only when they're set", () => {
	assert.deepEqual(savedView("<worksheet><sheetData/></worksheet>"), {});
	assert.deepEqual(savedView(sheet('<sheetView zoomScale="100" showRowColHeaders="1" workbookViewId="0"/>')), {});
	assert.deepEqual(savedView(sheet('<sheetView zoomScale="70" zoomScaleNormal="85" workbookViewId="0"/>')), { zoom: 70 });
	assert.deepEqual(savedView(sheet('<x:sheetView showRowColHeaders="false" zoomScale="150"><pane/></x:sheetView>')), { zoom: 150, headingsOff: true });
	// Saved in Page Break Preview at 60%: the grid's own zoom is the other one, which may not be set.
	assert.deepEqual(savedView(sheet('<sheetView view="pageBreakPreview" zoomScale="60" zoomScaleNormal="80"/>')), { zoom: 80 });
	assert.deepEqual(savedView(sheet('<sheetView view="pageLayout" zoomScale="60"/>')), {});
	assert.deepEqual(savedView(sheet('<sheetView zoomScale="5"/>')), {}, "not one Excel takes");
	assert.deepEqual(savedView(sheet('<sheetView zoomScale="big"/>')), {});
});

test("a sheet opens at its zoom, which a phone keeps readable, and sizes come out in whole pixels", () => {
	assert.deepEqual([undefined, 40, 85, 200].map((z) => openingZoom(z, false)), [1, 0.4, 0.85, 2]);
	assert.deepEqual([undefined, 40, 85, 200].map((z) => openingZoom(z, true)), [1, 0.75, 0.85, 1.25]);
	assert.deepEqual([zoomed(20.5, 1), zoomed(19, 0.7), zoomed(0, 2), zoomed(1, 0.1)], [20.5, 13, 0, 1]);
});

test("Show headings and Hide headings are saved as Excel's View > Headings, leaving the rest of the view", async () => {
	const book = await smallBook({ S: '<sheetPr/><sheetViews><sheetView showGridLines="0" showRowColHeaders="0" zoomScale="85" workbookViewId="0"><selection activeCell="B2" sqref="B2"/></sheetView></sheetViews><sheetData/>' });
	const s = (await readWorkbook(book, parseXml)).sheets[0]!;
	assert.deepEqual([s.zoom, s.headingsOff, s.hides], [85, true, { grid: true, zeros: false }]);
	const on = await setHeadings(book, "S", true, parseXml, serialize);
	assert.match(await xmlOf(on), /<sheetView showGridLines="0" zoomScale="85" workbookViewId="0"><selection activeCell="B2" sqref="B2"\/><\/sheetView>/);
	assert.equal((await readWorkbook(on, parseXml)).sheets[0]!.headingsOff, undefined);
	assert.match(await xmlOf(await setHeadings(on, "S", false, parseXml, serialize)), /showRowColHeaders="0"/);
	// A sheet with no view yet gets one, in its place.
	const bare = await setHeadings(await smallBook({ S: "<sheetPr/><dimension ref=\"A1\"/><sheetFormatPr defaultRowHeight=\"15\"/><sheetData/>" }), "S", false, parseXml, serialize);
	assert.match(await xmlOf(bare), /<dimension ref="A1"\/><sheetViews><sheetView workbookViewId="0" showRowColHeaders="0"\/><\/sheetViews><sheetFormatPr/);
});

test("Zoom… is saved as the grid's own zoom, leaving the rest of the view", async () => {
	const at = async (view: string, percent: number) => {
		const out = await setZoom(await smallBook({ S: `${view}<sheetData/>` }), "S", percent, parseXml, serialize);
		return { xml: /<sheetViews>.*<\/sheetViews>/.exec(await xmlOf(out))![0], zoom: (await readWorkbook(out, parseXml)).sheets[0]!.zoom };
	};
	assert.deepEqual(await at('<sheetViews><sheetView showGridLines="0" zoomScale="150" workbookViewId="0"><selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>', 75), { xml: '<sheetViews><sheetView showGridLines="0" zoomScale="75" workbookViewId="0" zoomScaleNormal="75"><selection activeCell="B2" sqref="B2"/></sheetView></sheetViews>', zoom: 75 });
	assert.equal((await at('<sheetViews><sheetView zoomScale="150" zoomScaleNormal="150" workbookViewId="0"/></sheetViews>', 100)).zoom, undefined, "back to the usual size");
	// Page Break Preview keeps its own zoom.
	assert.deepEqual(await at('<sheetViews><sheetView view="pageBreakPreview" zoomScale="60" zoomScaleNormal="80" workbookViewId="0"/></sheetViews>', 125), { xml: '<sheetViews><sheetView view="pageBreakPreview" zoomScale="60" zoomScaleNormal="125" workbookViewId="0"/></sheetViews>', zoom: 125 });
	assert.deepEqual(await at("", 90), { xml: '<sheetViews><sheetView workbookViewId="0" zoomScale="90" zoomScaleNormal="90"/></sheetViews>', zoom: 90 });
});
