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

test("a scatter chart takes its X values from the first column, as markers alone; stacking and trendlines change as Excel's do", async () => {
	const { editChart, chartFactsIn } = await import("../src/chart-edit");
	const before = await plain();
	const wb = await readWorkbook(before, parseXml);
	const made = await insertChart(before, "Sales", "Sales!B1:C3", "scatter", "", wb, parseXml, serialize);
	const xml = await (await JSZip.loadAsync(made.bytes)).file(made.part)!.async("string");
	assert.match(xml, /<c:scatterChart><c:scatterStyle val="lineMarker"\/><c:varyColors val="0"\/><c:ser><c:idx val="0"\/><c:order val="0"\/><c:tx>.*<c:spPr><a:ln w="25400" cap="rnd"><a:noFill\/><a:round\/><\/a:ln><\/c:spPr><c:marker><c:symbol val="circle"\/><c:size val="5"\/><\/c:marker><c:xVal><c:numRef><c:f>Sales!\$B\$2:\$B\$3<\/c:f>.*<c:yVal><c:numRef><c:f>Sales!\$C\$2:\$C\$3<\/c:f>.*<c:smooth val="0"\/><\/c:ser>/);
	assert.equal((xml.match(/<c:valAx>/g) ?? []).length, 2);
	let facts = await chartFactsIn(made.bytes, made.part, parseXml);
	assert.equal(facts.kind, "scatter");
	assert.equal(facts.look?.trendline, false);
	let bytes = await editChart(made.bytes, made.part, { trendline: true }, wb, parseXml, serialize);
	assert.match(await (await JSZip.loadAsync(bytes)).file(made.part)!.async("string"), /<c:dLbls>|<c:trendline><c:spPr><a:ln w="19050" cap="rnd"><a:prstDash val="sysDot"\/><\/a:ln><\/c:spPr><c:trendlineType val="linear"\/><c:dispRSqr val="0"\/><c:dispEq val="0"\/><\/c:trendline><c:xVal>/);
	assert.equal((await chartFactsIn(bytes, made.part, parseXml)).look?.trendline, true);
	// To a column chart and back: made again each time, in the same place.
	bytes = await editChart(bytes, made.part, { kind: "column" }, wb, parseXml, serialize);
	const [col] = await readCharts(bytes);
	assert.equal(col!.option!.series && (col!.option!.series as { type: string }[])[0]!.type, "bar");
	const colPart = Object.keys((await JSZip.loadAsync(bytes)).files).find((n) => /charts\/chart\d+\.xml$/.test(n))!;
	facts = await chartFactsIn(bytes, colPart, parseXml);
	assert.equal(facts.kind, "column");
	assert.equal(facts.look?.stacking, "clustered");
	bytes = await editChart(bytes, colPart, { stacking: "percentStacked" }, wb, parseXml, serialize);
	const stacked = await (await JSZip.loadAsync(bytes)).file(colPart)!.async("string");
	assert.match(stacked, /<c:grouping val="percentStacked"\/>/);
	assert.match(stacked, /<c:overlap val="100"\/>/);
	assert.match(stacked, /<c:valAx>.*<c:numFmt formatCode="0%" sourceLinked="1"\/>/);
	facts = await chartFactsIn(bytes, colPart, parseXml);
	assert.equal(facts.look?.stacking, "percentStacked");
	assert.equal(facts.look?.trendline, undefined, "stacked charts have no trendlines");
	await assert.rejects(editChart(bytes, colPart, { trendline: true }, wb, parseXml, serialize));
	bytes = await editChart(bytes, colPart, { stacking: "clustered" }, wb, parseXml, serialize);
	const back = await (await JSZip.loadAsync(bytes)).file(colPart)!.async("string");
	assert.match(back, /<c:grouping val="clustered"\/>.*<c:overlap val="-27"\/>/);
	assert.match(back, /<c:numFmt formatCode="General" sourceLinked="1"\/><c:majorTickMark/);
});

test("stacked bars keep no labels at their outside end, which Excel has no place for", async () => {
	const { editChart } = await import("../src/chart-edit");
	const before = await plain();
	const wb = await readWorkbook(before, parseXml);
	const made = await insertChart(before, "Sales", "Sales!A1:C3", "column", "", wb, parseXml, serialize);
	const change = async (labels: string, how: Parameters<typeof editChart>[2]) => {
		const zip = await JSZip.loadAsync(made.bytes);
		zip.file(made.part, (await zip.file(made.part)!.async("string")).replaceAll("<c:cat>", `<c:dLbls><c:dLblPos val="${labels}"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls><c:cat>`));
		const out = await editChart(await zip.generateAsync({ type: "uint8array" }), made.part, how, wb, parseXml, serialize);
		return ((await (await JSZip.loadAsync(out)).file(made.part)!.async("string")).match(/<c:dLblPos val="\w+"\/>/g) ?? []).length;
	};
	assert.equal(await change("outEnd", { stacking: "stacked" }), 0);
	assert.equal(await change("outEnd", { kind: "bar", stacking: "percentStacked" }), 0);
	assert.equal(await change("inEnd", { stacking: "stacked" }), 2);
	assert.equal(await change("outEnd", { kind: "bar" }), 2);
});

test("a chart made again as another of the older kinds keeps its look, and any kind its name and alt text", async () => {
	const { editChart, chartFactsIn } = await import("../src/chart-edit");
	const before = await plain();
	const wb = await readWorkbook(before, parseXml);
	const made = await insertChart(before, "Sales", "Sales!A1:C3", "column", "", wb, parseXml, serialize);
	let bytes = await editChart(made.bytes, made.part, { legend: "right", labels: true, colors: ["#ff0000", "#00ff00"], axes: { min: "0", max: "50", catTitle: "Month", valTitle: "Cost" } }, wb, parseXml, serialize);
	let zip = await JSZip.loadAsync(bytes);
	const drawing = "xl/drawings/drawing1.xml";
	zip.file(drawing, (await zip.file(drawing)!.async("string")).replace(/name="Chart \d+"/, 'name="My &quot;big&quot; chart" descr="Rent &amp; food"'));
	bytes = await zip.generateAsync({ type: "uint8array" });
	const named = async () => { zip = await JSZip.loadAsync(bytes); assert.match(await zip.file(drawing)!.async("string"), /<xdr:cNvPr id="\d+" name="My &quot;big&quot; chart" descr="Rent &amp; food"\/>/); };
	const partNow = async () => Object.keys((await JSZip.loadAsync(bytes)).files).find((n) => /^xl\/charts\/chart(?:Ex)?\d+\.xml$/.test(n))!;
	const look = async () => { const l = (await chartFactsIn(bytes, await partNow(), parseXml)).look!; return [l.colors.map((c) => c.color), l.labels, l.legend, l.axes]; };
	const kept = [["#ff0000", "#00ff00"], true, "right", { min: "0", max: "50", catTitle: "Month", valTitle: "Cost" }];
	assert.deepEqual(await look(), kept);
	for (const kind of ["scatter", "column"] as const) {
		bytes = await editChart(bytes, await partNow(), { kind }, wb, parseXml, serialize);
		assert.deepEqual(await look(), kept, kind);
		await named();
		const [chart] = await readCharts(bytes);
		assert.ok(chart!.option, kind);
	}
	bytes = await editChart(bytes, await partNow(), { kind: "waterfall", data: "Sales!A1:B3" }, wb, parseXml, serialize);
	await named();
});

test("columns of words aren't charted as numbers: those before the numbers label them, a level each, and an empty one waits for its own", async () => {
	const { applyEdits } = await import("../src/xlsx-write");
	const rows: (string | number | null)[][] = [["Region", "Kind", "Amt", "Next", "Note"], ["North", "A", 5, null, "x"], ["North", "B", 8, null, "y"], ["South", "A", 3, null, null]];
	const data = await applyEdits(await plain(), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Sales", ref: `${"FGHIJ"[j]}${i + 1}`, value }))), parseXml, serialize);
	const { bytes, part } = await insertChart(data, "Sales", "Sales!F1:J4", "column", "", await readWorkbook(data, parseXml), parseXml, serialize);
	const refs = [...(await (await JSZip.loadAsync(bytes)).file(part)!.async("string")).matchAll(/<c:f>(.*?)<\/c:f>/g)].map((m) => m[1]);
	assert.deepEqual(refs, ["Sales!$H$1", "Sales!$F$2:$G$4", "Sales!$H$2:$H$4", "Sales!$I$1", "Sales!$F$2:$G$4", "Sales!$I$2:$I$4"]);
	// One row of them charts the same way.
	const wide = await insertChart(data, "Sales", "Sales!F1:H2", "column", "", await readWorkbook(data, parseXml), parseXml, serialize);
	const across = [...(await (await JSZip.loadAsync(wide.bytes)).file(wide.part)!.async("string")).matchAll(/<c:f>(.*?)<\/c:f>/g)].map((m) => m[1]);
	assert.deepEqual(across, ["Sales!$H$1", "Sales!$F$2:$G$2", "Sales!$H$2"]);
});
