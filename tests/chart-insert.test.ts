import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { insertChart } from "../src/chart-insert";
import { readCharts } from "../src/chart-read";
import { readWorkbook } from "../src/xlsx";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (doc: Document) => new XMLSerializer().serializeToString(doc as never);
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));

/** One sheet with a small table and no drawing yet. */
async function plain(): Promise<Uint8Array> {
	const zip = new JSZip();
	const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	zip.file("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="Sales" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	const t = (r: string, v: string) => `<c r="${r}" t="inlineStr"><is><t>${v}</t></is></c>`;
	zip.file("xl/worksheets/sheet1.xml", `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">${t("A1", "Month")}${t("B1", "North")}${t("C1", "South")}</row><row r="2">${t("A2", "Jan")}<c r="B2"><v>10</v></c><c r="C2"><v>4</v></c></row><row r="3">${t("A3", "Feb")}<c r="B3"><v>12</v></c><c r="C3"><v>7</v></c></row></sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`);
	return zip.generateAsync({ type: "uint8array" });
}

test("a new chart of the picked cells, with its own drawing, beside them", async () => {
	const before = await plain();
	const { bytes, part } = await insertChart(before, "Sales", "Sales!A1:C3", "column", "By month", await readWorkbook(before, parseXml), parseXml, serialize);
	assert.equal(part, "xl/charts/chart1.xml");
	const zip = await JSZip.loadAsync(bytes);
	assert.match(await zip.file("xl/worksheets/sheet1.xml")!.async("string"), /<pageMargins[^>]*\/><drawing [^>]*r:id="rId1"\/><\/worksheet>/);
	assert.match(await zip.file("[Content_Types].xml")!.async("string"), /PartName="\/xl\/charts\/chart1.xml"[^>]*drawingml.chart\+xml".*PartName="\/xl\/drawings\/drawing1.xml"/);
	const drawing = await zip.file("xl/drawings/drawing1.xml")!.async("string");
	assert.match(drawing, /<xdr:from><xdr:col>4<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>0<\/xdr:row>/);
	assert.match(await zip.file("xl/drawings/_rels/drawing1.xml.rels")!.async("string"), /Target="..\/charts\/chart1.xml"/);
	const [chart] = await readCharts(bytes);
	const series = chart!.option!.series as { name: string; type: string; data: unknown[] }[];
	assert.deepEqual(series.map((s) => [s.name, s.type]), [["North", "bar"], ["South", "bar"]]);
	assert.equal(chart!.anchor?.startsWith("E1"), true);
});

test("a chart goes into the sheet's own drawing when it has one, alongside the others", async () => {
	const before = fixture("openpyxl-budget.xlsx");
	const wb = await readWorkbook(before, parseXml);
	const { bytes, part } = await insertChart(before, "Budget", "Budget!A1:B4", "pie", "", wb, parseXml, serialize);
	assert.equal(part, "xl/charts/chart2.xml");
	const charts = await readCharts(bytes);
	assert.equal(charts.length, 2);
	assert.equal((charts[1]!.option!.series as { type: string }[])[0]!.type, "pie");
	const zip = await JSZip.loadAsync(bytes);
	assert.equal(Object.keys(zip.files).filter((n) => /^xl\/drawings\/drawing\d+\.xml$/.test(n)).length, 1);
});

test("cells with nothing to chart are refused", async () => {
	const before = await plain();
	await assert.rejects(insertChart(before, "Sales", "Sales!A1:A3", "line", "", await readWorkbook(before, parseXml), parseXml, serialize));
});

test("a chart changes to one of the newer kinds and back, in the same place, with the parts Excel needs", async () => {
	const before = fixture("openpyxl-budget.xlsx");
	const wb = await readWorkbook(before, parseXml);
	const { editChart, chartFactsIn } = await import("../src/chart-edit");
	const toWaterfall = await editChart(before, "xl/charts/chart1.xml", { kind: "waterfall", data: "Budget!A1:B4", title: "Steps" }, wb, parseXml, serialize);
	let zip = await JSZip.loadAsync(toWaterfall);
	assert.equal(zip.file("xl/charts/chart1.xml"), null);
	const cx = await zip.file("xl/charts/chartEx1.xml")!.async("string");
	assert.match(cx, /layoutId="waterfall"/);
	assert.match(cx, /<cx:f>_xlchart\.v1\.\d+<\/cx:f>/);
	assert.ok(zip.file("xl/charts/style1.xml") && zip.file("xl/charts/colors1.xml"));
	assert.match(await zip.file("xl/drawings/drawing1.xml")!.async("string"), /<mc:Choice[^>]*Requires="cx1"><xdr:graphicFrame[\s\S]*chartex"[\s\S]*r:id="rId1"/);
	assert.match(await zip.file("xl/drawings/_rels/drawing1.xml.rels")!.async("string"), /relationships\/chartEx" Target="..\/charts\/chartEx1.xml"/);
	const types = await zip.file("[Content_Types].xml")!.async("string");
	assert.match(types, /chartEx1.xml" ContentType="application\/vnd.ms-office.chartex\+xml"/);
	assert.doesNotMatch(types, /charts\/chart1.xml/);
	assert.match(await zip.file("xl/workbook.xml")!.async("string"), /_xlchart\.v1\.\d+" hidden="1">Budget!\$B\$2:\$B\$4/);
	const facts = await chartFactsIn(toWaterfall, "xl/charts/chartEx1.xml", parseXml);
	assert.deepEqual([facts.kind, facts.data, facts.title], ["waterfall", "Budget!A1:B4", "Steps"]);
	const [drawn] = await readCharts(toWaterfall);
	assert.ok(drawn!.option);

	// A funnel, then back to a pie: the newer chart's part, style and names go.
	const toFunnel = await editChart(toWaterfall, "xl/charts/chartEx1.xml", { kind: "funnel" }, await readWorkbook(toWaterfall, parseXml), parseXml, serialize);
	const back = await editChart(toFunnel, "xl/charts/chartEx2.xml", { kind: "pie" }, await readWorkbook(toFunnel, parseXml), parseXml, serialize);
	zip = await JSZip.loadAsync(back);
	assert.deepEqual(Object.keys(zip.files).filter((n) => /^xl\/charts\/[^/]+\.xml$/.test(n)), ["xl/charts/chart1.xml"]);
	assert.doesNotMatch(await zip.file("xl/workbook.xml")!.async("string"), /_xlchart/);
	assert.match(await zip.file("xl/drawings/drawing1.xml")!.async("string"), /<xdr:graphicFrame[^>]*><xdr:nvGraphicFramePr>[\s\S]*drawingml\/2006\/chart"><c:chart /);
	const [pie] = await readCharts(back);
	assert.equal((pie!.option!.series as { type: string }[])[0]!.type, "pie");
	assert.equal(pie!.title, "Steps");
});

test("Insert chart makes one of the newer kinds", async () => {
	const before = await plain();
	const { bytes, part } = await insertChart(before, "Sales", "Sales!A1:B3", "treemap", "", await readWorkbook(before, parseXml), parseXml, serialize);
	assert.equal(part, "xl/charts/chartEx1.xml");
	const [chart] = await readCharts(bytes);
	assert.ok(chart!.types.includes("treemap") || JSON.stringify(chart!.option).includes("treemap"));
});
