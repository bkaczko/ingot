import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { xlsToXlsx, xlsbToXlsx } from "../src/xls";
import { readCharts } from "../src/chart-read";
import { readPictures } from "../src/pictures";
import { readWorkbook } from "../src/xlsx";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));

test("an .xlsb workbook's charts, text boxes and WordArt come across to .xlsx", async () => {
	const x = xlsbToXlsx(fixture("xlsb-drawing.xlsb"));
	const zip = await JSZip.loadAsync(x);
	assert.match(await zip.file("xl/worksheets/sheet1.xml")!.async("string"), /<drawing r:id="rIdIngotDrawing1"/);
	assert.ok(zip.file("xl/charts/chart1.xml") && zip.file("xl/charts/style1.xml") && zip.file("xl/drawings/drawing1.xml"));
	const types = await zip.file("[Content_Types].xml")!.async("string");
	assert.match(types, /\/xl\/charts\/chart1.xml" ContentType="application\/vnd.openxmlformats-officedocument.drawingml.chart\+xml"/);
	const charts = await readCharts(x);
	assert.equal(charts.length, 1);
	assert.equal(charts[0]!.title, "myChartTitle");
	assert.equal((await readPictures(x, parseXml, await readWorkbook(x, parseXml))).length, 2);
});

test("an .xlsb chart sheet's chart comes across", async () => {
	const x = xlsbToXlsx(fixture("xlsb-chartsheet.xlsb"));
	const charts = await readCharts(x);
	assert.deepEqual(charts.map((c) => c.sheet), ["Chart"]);
});

test("an .xls workbook's chart comes across, pointing at the same cells", async () => {
	const x = xlsToXlsx(fixture("xls-chart.xls"));
	const zip = await JSZip.loadAsync(x);
	const xml = await zip.file("xl/charts/chart1.xml")!.async("string");
	assert.match(xml, /<c:lineChart>/);
	assert.deepEqual([...xml.matchAll(/<c:val><c:numRef><c:f>([^<]+)</g)].map((m) => m[1]), ["Sheet1!$A$1:$A$6", "Sheet1!$B$1:$B$6"]);
	assert.deepEqual([...xml.matchAll(/<c:tx><c:v>([^<]+)</g)].map((m) => m[1]), ["1st Column", "2nd Column"]);
	assert.deepEqual([...xml.matchAll(/<a:ln w="\d+"><a:solidFill><a:srgbClr val="(\w+)"/g)].map((m) => m[1]), ["666699", "993366"]);
	const charts = await readCharts(x);
	assert.deepEqual(charts.map((c) => c.sheet), ["Sheet2"]);
});

test("an .xls chart's kind and title come across, an untyped title taking its series' name as in Excel", async () => {
	const charts = await readCharts(xlsToXlsx(fixture("xls-twocharts.xls")));
	assert.deepEqual(charts.map((c) => [c.sheet, c.types?.join("+"), c.title]), [["Graph1", "scatterChart", "taux"], ["Graph2", "lineChart", "TEST"]]);
});

test("an .xls workbook's pictures come across: bitmaps as they are, metafiles unpacked", async () => {
	const x = xlsToXlsx(fixture("xls-pictures.xls"));
	const zip = await JSZip.loadAsync(x);
	const media = Object.keys(zip.files).filter((k) => k.startsWith("xl/media/")).map((k) => k.split(".").pop()).sort();
	assert.deepEqual(media, ["emf", "jpeg", "png", "wmf"]);
	const emf = await zip.file(/\.emf$/)[0]!.async("uint8array");
	assert.equal(new DataView(emf.buffer, emf.byteOffset).getUint32(40, true), 0x464d4520); // " EMF"
	// Metafiles stay in the file for Excel; the view draws what a browser can (the PNG and the JPEG).
	const pictures = await readPictures(x, parseXml, await readWorkbook(x, parseXml));
	assert.deepEqual(pictures.map((p) => p.mime).sort(), ["image/jpeg", "image/png"]);
});
