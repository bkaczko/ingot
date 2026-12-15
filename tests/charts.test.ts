import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { applyEdits } from "../src/xlsx-write";
import { hasCharts, readCharts } from "../src/chart-read";
import type { ChartResult } from "../src/chart-read";
import { notDrawn } from "../src/charts";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));

/** The numbers a chart's first series draws. */
function values(chart: ChartResult | undefined): unknown[] {
	const series = (chart?.option?.series as { data: unknown[] }[] | undefined)?.[0];
	return (series?.data ?? []).map((d) => (d !== null && typeof d === "object" && "value" in d ? (d as { value: unknown }).value : d));
}

test("finds charts from the zip's list of parts", () => {
	assert.equal(hasCharts(fixture("openpyxl-budget.xlsx")), true);
	assert.equal(hasCharts(fixture("ironcalc-budget.xlsx")), false);
});

test("reads a chart, where it's placed, and its data", async () => {
	const charts = await readCharts(fixture("openpyxl-budget.xlsx"));
	assert.equal(charts.length, 1);
	const chart = charts[0]!;
	assert.equal(chart.sheet, "Budget");
	assert.match(chart.anchor ?? "", /^G2(:|$)/);
	assert.ok(chart.width >= 200 && chart.height >= 150);
	assert.deepEqual(chart.types, ["barChart"]);
	assert.deepEqual(values(chart), [1500, 420.5, 200]);
	assert.equal(notDrawn(chart), null);
	assert.deepEqual(await readCharts(fixture("ironcalc-budget.xlsx")), []);
});

test("a chart shows its cells as edited", async () => {
	const edited = await applyEdits(fixture("openpyxl-budget.xlsx"), [{ sheet: "Budget", ref: "B3", value: 999 }], parseXml, serialize);
	const [chart] = await readCharts(edited);
	assert.deepEqual(values(chart), [1500, 999, 200]);
});

test("uses the values saved with a chart when its cells can't be read", async () => {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const xml = await zip.file("xl/charts/chart1.xml")!.async("string");
	const cache = "<numCache><formatCode>General</formatCode><ptCount val=\"3\"/><pt idx=\"0\"><v>7</v></pt><pt idx=\"1\"><v>8</v></pt><pt idx=\"2\"><v>9</v></pt></numCache>";
	zip.file("xl/charts/chart1.xml", xml.replace("<f>'Budget'!$B$2:$B$4</f>", `<f>[2]Other!$B$2:$B$4</f>${cache}`));
	const [chart] = await readCharts(await zip.generateAsync({ type: "uint8array" }));
	assert.deepEqual(values(chart), [7, 8, 9]);
});

test("says why a chart isn't drawn", () => {
	const base: ChartResult = { part: "xl/charts/chartEx1.xml", sheet: "S", anchor: "A1", name: null, title: "Sales", width: 400, height: 300, types: ["sunburst"], warnings: [], option: { series: [{ type: "sunburst" }] } };
	assert.match(notDrawn(base) ?? "", /can't draw this kind of chart/);
	assert.match(notDrawn({ ...base, option: null }) ?? "", /couldn't be read/);
	assert.equal(notDrawn({ ...base, option: { series: [{ type: "bar" }, { type: "line" }] } }), null);
});

test("a series named by its cells shows their text as formatted", async () => {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const xml = await zip.file("xl/charts/chart1.xml")!.async("string");
	// A2:B2 is "Rent" and 1500 in a currency format.
	zip.file("xl/charts/chart1.xml", xml.replace("<f>'Budget'!B1</f>", "<f>'Budget'!$A$2:$B$2</f>"));
	const [chart] = await readCharts(await zip.generateAsync({ type: "uint8array" }));
	const series = (chart?.option?.series as { name: string }[])[0]!;
	assert.equal(series.name, "Rent $1,500.00");
});

test("a chart is placed as far into its cell as Excel places it", async () => {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const path = "xl/drawings/drawing1.xml";
	const xml = (await zip.file(path)!.async("string"))
		.replace(/(<(?:xdr:)?from>[\s\S]*?<(?:xdr:)?colOff>)\d+/, "$1" + 30 * 9525)
		.replace(/(<(?:xdr:)?from>[\s\S]*?<(?:xdr:)?rowOff>)\d+/, "$1" + 15 * 9525);
	zip.file(path, xml);
	const [chart] = await readCharts(await zip.generateAsync({ type: "uint8array" }));
	assert.deepEqual(chart?.from, { col: 7, row: 2, x: 30, y: 15 });
});

/** The fixture with February's food bill (B3) saved as other XML. */
async function withB3(cell: string, row = '<row r="3">'): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const path = "xl/worksheets/sheet1.xml";
	const xml = (await zip.file(path)!.async("string")).replace('<row r="3">', row).replace(/<c r="B3"[^>]*>.*?<\/c>/, cell);
	zip.file(path, xml);
	return zip.generateAsync({ type: "uint8array" });
}

test("reads cells as Excel draws them: errors, empty text and hidden rows", async () => {
	const draw = async (data: Uint8Array) => values((await readCharts(data))[0]);
	// #N/A leaves a gap; any other error is drawn as 0.
	assert.deepEqual(await draw(await withB3('<c r="B3" t="e"><v>#N/A</v></c>')), [1500, null, 200]);
	assert.deepEqual(await draw(await withB3('<c r="B3" t="e"><v>#DIV/0!</v></c>')), [1500, 0, 200]);
	// A formula giving "" is text, drawn as 0, and the cells are still read (the chart saved 420.5 there).
	assert.deepEqual(await draw(await withB3('<c r="B3" t="str"><f>IF(C3&gt;0,"",1)</f><v></v></c>')), [1500, 0, 200]);
	// A hidden row's value isn't drawn.
	assert.deepEqual(await draw(await withB3('<c r="B3"><v>999</v></c>', '<row r="3" hidden="1">')), [1500, 200]);
});

/** The fixture with its chart XML changed by `edit`. */
async function withChart(edit: (xml: string) => string): Promise<ChartResult> {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const xml = await zip.file("xl/charts/chart1.xml")!.async("string");
	zip.file("xl/charts/chart1.xml", edit(xml));
	const [chart] = await readCharts(await zip.generateAsync({ type: "uint8array" }));
	return chart!;
}
type Item = { value: unknown; label?: { show?: boolean; formatter?: string }; itemStyle?: { color?: string } };
const items = (chart: ChartResult, i = 0) => ((chart.option?.series as { data: Item[] }[])[i]!.data);
const C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"';

test("labels Excel takes from a cell range show that text", async () => {
	const chart = await withChart((x) => x.replace("<val>", `<dLbls><showVal val="0"/><extLst><ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" ${C15}><c15:showDataLabelsRange val="1"/></ext></extLst></dLbls><val>`)
		.replace("</val></ser>", `</val><extLst><ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" ${C15}><c15:datalabelsRange><c15:f>Budget!$C$2:$C$4</c15:f><c15:dlblRangeCache><ptCount val="3"/><pt idx="0"><v>high</v></pt><pt idx="2"><v>low</v></pt></c15:dlblRangeCache></c15:datalabelsRange></ext></extLst></ser>`));
	assert.deepEqual(items(chart).map((d) => d.label?.formatter), ["high", "", "low"]);
});

test("a single point can show or hide its own label", async () => {
	const one = await withChart((x) => x.replace("<val>", '<dLbls><dLbl><idx val="1"/><showVal val="1"/><showCatName val="0"/></dLbl><showVal val="0"/></dLbls><val>'));
	assert.deepEqual(items(one).map((d) => d.label?.show), [false, true, false]);
	const hidden = await withChart((x) => x.replace("<val>", '<dLbls><dLbl><idx val="0"/><delete val="1"/></dLbl><showVal val="1"/></dLbls><val>'));
	assert.deepEqual(items(hidden).map((d) => d.label?.show), [false, true, true]);
});

test("a point with no fill is drawn see-through", async () => {
	const chart = await withChart((x) => x.replace("<val>", '<dPt><idx val="2"/><spPr><a:noFill/></spPr></dPt><val>'));
	assert.equal(items(chart)[2]!.itemStyle?.color, "transparent");
});

test("an automatic axis scales as Excel's does", async () => {
	type Axis = { min?: number; max?: number; interval?: number };
	const scale = (a: Axis) => [a.min, a.max, a.interval];
	// 1,500 at most: 5% headroom makes 1,575, and the step is the smallest 1, 2 or 5 that needs no more than 10.
	const chart = await withChart((x) => x);
	assert.deepEqual(scale(chart.option?.yAxis as Axis), [0, 1600, 200]);
	const fixed = await withChart((x) => x.replace('<valAx><axId val="100" /><scaling>', '<valAx><axId val="100" /><scaling><max val="2000"/>'));
	assert.deepEqual(scale(fixed.option?.yAxis as Axis), [0, 2000, 200]);
	// Excel for the web drew these: highest 14 on 0 to 16 by 2, highest 8 on 0 to 9 by 1, 5 on 0 to 6 by 1.
	for (const [top, want] of [[14, [0, 16, 2]], [8, [0, 9, 1]], [5, [0, 6, 1]]] as const) {
		const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
		const path = "xl/worksheets/sheet1.xml";
		zip.file(path, (await zip.file(path)!.async("string")).replace(/<c r="B([234])"[^>]*>.*?<\/c>/g, (_, r: string) => `<c r="B${r}"><v>${r === "2" ? top : 1}</v></c>`));
		const [c] = await readCharts(await zip.generateAsync({ type: "uint8array" }));
		assert.deepEqual(scale(c!.option?.yAxis as Axis), want, `highest ${top}`);
	}
});

test("a stock chart draws its high-low lines", async () => {
	const chart = await withChart((x) => {
		const ser = /<ser>.*<\/ser>/.exec(x)![0];
		const two = ser + ser.replace('<idx val="0" /><order val="0" />', '<idx val="1" /><order val="1" />').replace("$B$2:$B$4", "$C$2:$C$4");
		return x.replace(/<barChart>.*<gapWidth val="150" \/>/, `<stockChart>${two}<hiLowLines/>`).replace("</barChart>", "</stockChart>");
	});
	const series = chart.option?.series as { type: string; data: unknown[] }[];
	const hl = series.find((s) => s.type === "custom");
	assert.ok(hl, "high-low series");
	assert.equal(hl.data.length, 3);
});
