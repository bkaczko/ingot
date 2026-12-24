import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { Deflate, deflateRaw } from "pako/lib/deflate";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { applyEdits } from "../src/xlsx-write";
import { hasCharts, readCharts } from "../src/chart-read";
import type { ChartResult } from "../src/chart-read";
import { chartShapes, notDrawn } from "../src/charts";
import { decodeRing } from "../src/chart-convert/geo";
import { readWorkbook } from "../src/xlsx";
import { NEWER_KINDS, SURFACE_ROW, chartKindsBook, encodeRing, mapCache, mapChartEx, solidChart, surfaceLiteral, treeChartEx, withChartEx } from "./chart-kinds";
import { solidOption } from "../src/chart-3d";
import { prepare } from "../src/chart-convert/index";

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
	const base: ChartResult = { part: "xl/charts/chartEx1.xml", sheet: "S", anchor: "A1", name: null, title: "Sales", width: 400, height: 300, types: ["regionMap"], warnings: [], option: { series: [{ type: "map" }] } };
	assert.match(notDrawn(base) ?? "", /can't draw this kind of chart/);
	assert.match(notDrawn({ ...base, option: null }) ?? "", /couldn't be read/);
	assert.equal(notDrawn({ ...base, option: { series: [{ type: "bar" }, { type: "line" }] } }), null);
	for (const type of ["treemap", "sunburst", "boxplot", "heatmap"]) assert.equal(notDrawn({ ...base, option: { series: [{ type }] } }), null);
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

test("draws Excel 2016's treemap, sunburst and box charts, and a chart sheet's chart", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const charts = await readCharts(book);
	for (const { layout, row } of NEWER_KINDS) {
		const chart = charts.find((c) => c.types.includes(layout as never));
		assert.ok(chart, layout);
		assert.equal(chart.sheet, "Budget");
		assert.match(chart.anchor ?? "", new RegExp(`^G${row + 1}(:|$)`));
		assert.equal(notDrawn(chart), null, layout);
	}
	// A surface chart, seen from above: January and February by category, coloured by which $500 band they fall in.
	const surface = charts.find((c) => c.types.includes("surfaceChart" as never));
	assert.ok(surface);
	assert.match(surface.anchor ?? "", new RegExp(`^G${SURFACE_ROW + 1}(:|$)`));
	assert.equal(notDrawn(surface), null);
	const heat = (surface.option!.series as { type: string; data: number[][] }[])[0]!;
	assert.equal(heat.type, "heatmap");
	assert.deepEqual(heat.data, [[0, 0, 1500], [1, 0, 420.5], [2, 0, 200], [0, 1, 1500], [1, 1, 380.25], [2, 1, 260]]);
	const bands = (surface.option!.visualMap as { pieces: { gte: number }[] }).pieces.map((p) => p.gte);
	assert.deepEqual(bands, [1500, 1000, 500, 0]);
	assert.equal((surface.option!.legend as { show: boolean }).show, false);
	const sheetChart = charts.find((c) => c.sheet === "Chart1");
	assert.ok(sheetChart);
	assert.equal(sheetChart.anchor, null);
	assert.equal(notDrawn(sheetChart), null);
	assert.deepEqual(values(sheetChart), [1500, 420.5, 200]);
	const wb = await readWorkbook(book, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Budget", "Net Worth"]);
	assert.deepEqual(wb.chartSheets?.map((c) => [c.name, c.at, c.page?.landscape]), [["Chart1", 1, true]]);
});

test("a name scoped to a sheet after a chart sheet stays with that sheet; one scoped to a chart sheet is left out", async () => {
	const book = await chartKindsBook(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")));
	const zip = await JSZip.loadAsync(book);
	let xml = await zip.file("xl/workbook.xml")!.async("string");
	const defs = `<definedName name="Total" localSheetId="2">'Net Worth'!$B$2</definedName><definedName name="OnChart" localSheetId="1">Budget!$A$1</definedName><definedName name="First" localSheetId="0">Budget!$A$1</definedName>`;
	xml = /<definedNames>/.test(xml) ? xml.replace("<definedNames>", `<definedNames>${defs}`) : xml.replace("</sheets>", `</sheets><definedNames>${defs}</definedNames>`);
	zip.file("xl/workbook.xml", xml);
	const wb = await readWorkbook(await zip.generateAsync({ type: "uint8array" }), parseXml);
	const scoped = Object.fromEntries(wb.names.filter((n) => ["Total", "OnChart", "First"].includes(n.name)).map((n) => [n.name, n.scope]));
	assert.deepEqual(scoped, { Total: 1, First: 0 });
});

test("saving an edit or a formula keeps every chart, chart sheet and drawing part byte for byte", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const before = await JSZip.loadAsync(book);
	const kept = Object.keys(before.files).filter((p) => !before.files[p]!.dir && /^xl\/(charts|chartsheets|drawings)\/|^\[Content_Types\]\.xml$/.test(p));
	assert.ok(kept.length >= 10, kept.join(" "));
	for (const edits of [[{ sheet: "Budget", ref: "B3", value: 999 }], [{ sheet: "Net Worth", ref: "A9", value: 1, formula: "SUM(Budget!B2:B4)" }]]) {
		const after = await JSZip.loadAsync(await applyEdits(book, edits, parseXml, serialize));
		for (const p of kept) assert.equal(await after.file(p)!.async("string"), await before.file(p)!.async("string"), p);
	}
});

test("surface charts: negatives, equal values, blanks, odd axes, band colours, the 3-D kind", async () => {
	type Surface = { data: number[][]; pieces: { gte: number; lt?: number; lte?: number; label: string; color: string }[] };
	const draw = async (o: Parameters<typeof surfaceLiteral>[0], outside: number[] = []): Promise<Surface> => {
		const charts = await readCharts(await chartKindsBook(fixture("openpyxl-budget.xlsx"), surfaceLiteral(o)));
		const c = charts.find((x) => x.types.some((t) => /surface/.test(t)))!;
		assert.ok(c, "surface chart read");
		assert.equal(notDrawn(c), null);
		const heat = (c.option!.series as { type: string; data: number[][] }[]).find((s) => s.type === "heatmap")!;
		const pieces = (c.option!.visualMap as { pieces: Surface["pieces"] }).pieces;
		// Every value falls in exactly one band, and the bands don't overlap or leave gaps.
		// (Past a fixed minimum or maximum, the surface is cut off, as Excel cuts it.)
		for (const [, , v] of heat.data) assert.equal(pieces.filter((p) => v! >= p.gte && (p.lt !== undefined ? v! < p.lt : v! <= p.lte!)).length, outside.includes(v!) ? 0 : 1, `value ${v}`);
		const asc = [...pieces].reverse();
		asc.slice(1).forEach((p, i) => assert.ok(Math.abs(p.gte - (asc[i]!.lt ?? asc[i]!.lte!)) < 1e-9, "bands meet"));
		assert.ok(pieces.length >= 1 && pieces.length <= 40);
		return { data: heat.data, pieces };
	};

	// Negatives and positives: the bands run from below zero.
	let s = await draw({ rows: [[-35, 10, 80], [-5, 0, 42]] });
	assert.ok(s.pieces.at(-1)!.gte < -35 + 1e-9 && s.pieces[0]!.lte! >= 80);
	// All negative.
	s = await draw({ rows: [[-1, -2], [-3, -4]] });
	assert.ok(s.pieces.at(-1)!.gte <= -4 && s.pieces[0]!.lte! >= -1);
	// Every value the same, and all zero.
	s = await draw({ rows: [[7, 7], [7, 7]] });
	assert.equal(s.data.length, 4);
	s = await draw({ rows: [[0, 0], [0, 0]] });
	assert.equal(s.data.length, 4);
	// Blanks are left out, not drawn as zero; one series alone.
	s = await draw({ rows: [[1, null, 3]] });
	assert.deepEqual(s.data, [[0, 0, 1], [2, 0, 3]]);
	// Tiny values, and fractions with a percent format.
	s = await draw({ rows: [[0.001, 0.004], [0.002, 0.003]] });
	assert.ok(s.pieces[0]!.lte! >= 0.004);
	s = await draw({ rows: [[0.1, 0.25], [0.5, 0.9]], fmt: "0%" });
	assert.match(s.pieces[0]!.label, /%/);
	// A major unit so small it would make thousands of bands: a sensible one instead.
	s = await draw({ rows: [[0, 1000]], valAx: `<c:scaling><c:orientation val="minMax"/></c:scaling><c:majorUnit val="0.01"/>` });
	assert.ok(s.pieces.length <= 40);
	// A fixed min and max, with a value outside them; a max below the min.
	s = await draw({ rows: [[5, 50, 500]], valAx: `<c:scaling><c:orientation val="minMax"/><c:max val="100"/><c:min val="0"/></c:scaling><c:majorUnit val="25"/>` }, [500]);
	assert.deepEqual(s.pieces.map((p) => p.gte), [75, 50, 25, 0]);
	await draw({ rows: [[1, 2]], valAx: `<c:scaling><c:orientation val="minMax"/><c:max val="0"/><c:min val="10"/></c:scaling>` }, [1, 2]);
	// The file's own band colours, then automatic ones.
	s = await draw({ rows: [[0, 1500]], valAx: `<c:scaling><c:orientation val="minMax"/></c:scaling><c:majorUnit val="500"/>`, bandFmts: `<c:bandFmt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="123456"/></a:solidFill></c:spPr></c:bandFmt>` });
	assert.equal(s.pieces.at(-1)!.color.toLowerCase(), "#123456");
	assert.notEqual(s.pieces.at(-2)!.color.toLowerCase(), "#123456");
	// The 3-D kind and the wireframe kind draw the same way.
	await draw({ rows: [[1, 2], [3, 4]], tag: "surface3DChart" });
	await draw({ rows: [[1, 2], [3, 4]], wireframe: true });
});

test("draws an Excel map chart from the region outlines saved in it", async () => {
	// Bing's published example.
	assert.deepEqual(decodeRing("vx1vilihnM6hR7mEl2Q"), [[-110.72522, 35.89431], [-110.72578, 35.89393], [-110.72606, 35.89374], [-110.72662, 35.89337]]);
	assert.equal(decodeRing("!"), null);
	const CX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
	const square = (x: number, y: number) => [[x, y], [x + 1, y], [x + 1, y + 1], [x, y + 1], [x, y]];
	const cache = `<cx:geoCache xmlns:cx="${CX}"><cx:clear>`
		+ ["Rent", "Food", "Fun"].map((name, i) => `<cx:geoData entityId="E${i}" entityName="${name} land"><cx:geoPolygons><cx:geoPolygon polygonId="1" numPoints="5" pcaRings="1,${encodeRing(square(i * 2, 0))}"/></cx:geoPolygons></cx:geoData>`).join("")
		+ `</cx:clear></cx:geoCache>`;
	const zipped = (bytes: Uint8Array) => Buffer.from(bytes).toString("base64");
	// Office's stream is raw DEFLATE, sometimes flushed without a last block.
	const flushed = new Deflate({ raw: true });
	flushed.push(new TextEncoder().encode(cache), 2);
	const kinds = [`<cx:clear>${cache.replace(/^<cx:geoCache[^>]*><cx:clear>|<\/cx:clear><\/cx:geoCache>$/g, "")}</cx:clear>`, `<cx:binary>${zipped(deflateRaw(new TextEncoder().encode(cache)))}</cx:binary>`, `<cx:binary>${zipped(flushed.result as Uint8Array)}</cx:binary>`];
	for (const kind of kinds) {
		const zip = await JSZip.loadAsync(await chartKindsBook(fixture("openpyxl-budget.xlsx")));
		zip.file("xl/charts/chartEx1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cx:chartSpace xmlns:cx="${CX}"><cx:chartData><cx:data id="0">`
			+ `<cx:strDim type="cat"><cx:f>_xlchart.v1.0</cx:f></cx:strDim><cx:numDim type="colorVal"><cx:f>_xlchart.v1.2</cx:f></cx:numDim>`
			+ `<cx:strDim type="entityId"><cx:lvl ptCount="3"><cx:pt idx="0">E0</cx:pt><cx:pt idx="1">E1</cx:pt><cx:pt idx="2">E9</cx:pt></cx:lvl></cx:strDim>`
			+ `</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="regionMap"><cx:dataId val="0"/>`
			+ `<cx:layoutPr><cx:geography projectionType="mercator" cultureLanguage="en-US" cultureRegion="US">${kind.startsWith("<cx:clear>") ? `<cx:geoCache provider="x">${kind}</cx:geoCache>` : `<cx:geoCache provider="x">${kind}</cx:geoCache>`}</cx:geography></cx:layoutPr>`
			+ `</cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`);
		const charts = await readCharts(await zip.generateAsync({ type: "uint8array" }));
		const map = charts.find((c) => c.types.includes("regionMap" as never))!;
		assert.equal(notDrawn(map), null, kind.slice(0, 12));
		const series = (map.option!.series as { type: string; data: { name: string; value: number; label?: { formatter: string } }[] }[])[0]!;
		assert.equal(series.type, "map");
		// The third point's region isn't in the cache, so it's left off, as Excel leaves off a place it can't find.
		assert.deepEqual(series.data.map((d) => [d.name, d.value, d.label?.formatter]), [["E0", 1500, "Rent"], ["E1", 420.5, "Food"]]);
		const shapes = map.option!["x-geojson"] as { features: { properties: { name: string }; geometry: { coordinates: number[][][][] } }[] };
		assert.deepEqual(shapes.features[1]!.geometry.coordinates, [[square(2, 0)]]);
	}
});

test("3-D charts keep their flat drawing and draw in 3-D as Excel views them", async () => {
	const solid = async (kind: string, extra = "", view?: string) => {
		const charts = await readCharts(await chartKindsBook(fixture("openpyxl-budget.xlsx"), solidChart(kind, extra, view)));
		const chart = charts.find((c) => c.part.endsWith("chart3.xml"))!;
		assert.equal(notDrawn(chart), null, kind);
		return { chart, gl: solidOption(prepare(chart.option!)) as Record<string, any> | null };
	};
	const types = (gl: Record<string, any> | null) => (gl?.series as { type: string }[]).map((s) => s.type);

	const bar = await solid("bar", '<c:barDir val="col"/><c:grouping val="standard"/>');
	assert.equal((bar.chart.option!.series as { type: string }[])[0]!.type, "bar", "the flat drawing stays, for where WebGL isn't");
	assert.deepEqual(types(bar.gl), ["bar3D", "bar3D"]);
	assert.deepEqual(bar.gl!.series[1].data, [[0, 1, 1500], [1, 1, 380.25], [2, 1, 260]], "each series a row deeper");
	assert.deepEqual([bar.gl!.grid3D.viewControl.alpha, bar.gl!.grid3D.viewControl.beta, bar.gl!.grid3D.viewControl.projection], [15, 20, "perspective"]);
	assert.deepEqual(bar.gl!.xAxis3D.data, ["Rent", "Food", "Fun"]);
	assert.deepEqual(bar.gl!.yAxis3D.data, ["Jan", "Feb"]);

	const percent = await solid("bar", '<c:barDir val="col"/><c:grouping val="percentStacked"/><c:overlap val="100"/>');
	assert.deepEqual(percent.gl!.series.map((s: { stack: string; data: number[][] }) => [s.stack, s.data[0]![2]]), [["all", 50], ["all", 50]]);
	assert.equal((await solid("bar", '<c:barDir val="bar"/><c:grouping val="clustered"/>')).gl, null, "horizontal 3-D bars stay flat");

	assert.deepEqual(types((await solid("line", '<c:grouping val="standard"/>')).gl), ["line3D", "line3D"]);
	const area = await solid("area", '<c:grouping val="stacked"/>');
	assert.deepEqual(types(area.gl), ["surface", "surface"]);
	const top = area.gl!.series[1].parametricEquation;
	assert.equal(top.z(1, 1), 420.5 + 380.25, "stacked areas sit on the one below");
	assert.equal(top.z(0.5, 0), (1500 + 420.5) / 2, "and run straight between categories");

	const pie = await solid("pie", '<c:varyColors val="1"/>', `<c:view3D><c:rotX val="30"/><c:rotY val="0"/><c:rAngAx val="0"/><c:perspective val="0"/></c:view3D>`);
	assert.deepEqual(pie.gl!.series.map((s: { name: string }) => s.name), ["Rent", "Food", "Fun"]);
	assert.equal(pie.gl!.grid3D.viewControl.projection, "orthographic");
	const rent = pie.gl!.series[0].parametricEquation;
	assert.ok(Math.abs(rent.x(0.15, 1) - Math.cos(Math.PI / 2 - (1500 / 2120.5) * Math.PI * 2)) < 1e-9, "the first slice starts at twelve o'clock, clockwise");

	const surface = await solid("surface", '<c:wireframe val="0"/>');
	const sheet = surface.gl!.series[0];
	assert.equal(sheet.type, "surface");
	assert.equal(sheet.data.length, sheet.dataShape[0] * sheet.dataShape[1]);
	assert.deepEqual(sheet.data[0], [0, 0, 1500]);
	assert.deepEqual(sheet.data.at(-1), [2, 1, 260]);
	assert.ok(surface.gl!.visualMap.pieces.length >= 2, "coloured by Excel's value bands");
	const wire = await solid("surface", '<c:wireframe val="1"/>');
	assert.deepEqual(types(wire.gl), ["line3D", "line3D", "line3D", "line3D", "line3D"], "a wireframe is its two rows and three columns of lines");
});

test("a trendline shows its equation and R² by its end when Excel's chart says to", async () => {
	const chart = await withChart((x) => x.replace("<val>", '<trendline><trendlineType val="linear"/><dispRSqr val="1"/><dispEq val="1"/><trendlineLbl><numFmt formatCode="General" sourceLinked="0"/></trendlineLbl></trendline><val>'));
	const series = chart.option?.series as { name?: string; markPoint?: { data: { coord: unknown[]; label: { formatter: string } }[] } }[];
	const line = series.find((s) => s.markPoint)!;
	// 1500, 420.5 and 200 at 1, 2 and 3: y = -650x + 2006.8, R² = 0.87295.
	assert.equal(line.markPoint!.data[0]!.label.formatter, "y = -650x + 2006.8\nR² = 0.87295");
	assert.deepEqual(line.markPoint!.data[0]!.coord, [2, 56.83333333]);
	const poly = await withChart((x) => x.replace("<val>", '<trendline><trendlineType val="poly"/><order val="2"/><dispEq val="1"/></trendline><val>'));
	const label = (poly.option?.series as { markPoint?: { data: { label: { formatter: string } }[] } }[]).find((s) => s.markPoint)!.markPoint!.data[0]!.label.formatter;
	assert.match(label, /^y = \d+(\.\d+)?x² - \d+(\.\d+)?x \+ \d+(\.\d+)?$/);
	assert.ok(!chart.warnings?.some((w) => /trendline equation/.test(w)));
});

test("a treemap's or sunburst's shapes take their own colours, numbered through the tree, and pass them inside", async () => {
	const red = '<cx:dataPt idx="0"><cx:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></cx:spPr></cx:dataPt>';
	const green = '<cx:dataPt idx="3"><cx:spPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></cx:spPr></cx:dataPt>';
	const plain = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	for (const layout of ["treemap", "sunburst"] as const) {
		const auto = chartShapes((await readCharts(await withChartEx(plain, treeChartEx(layout)))).find((c) => c.part === "xl/charts/chartEx1.xml")!)!;
		const chart = (await readCharts(await withChartEx(plain, treeChartEx(layout, red + green)))).find((c) => c.part === "xl/charts/chartEx1.xml")!;
		assert.equal(notDrawn(chart), null);
		const shapes = chartShapes(chart)!;
		// A branch, then the shapes inside it: as Excel numbers them (HR 0, Salary 1, Recruiters 2, Managers 3…).
		assert.deepEqual(shapes.slice(0, 7).map((x) => x.name), ["HR", "HR / Salary", "HR / Salary / Recruiters", "HR / Salary / Managers", "HR / Training", "HR / Training / Workshops", "IT"]);
		assert.equal(shapes.length, 15);
		const colour = Object.fromEntries(shapes.map((x) => [x.name, x.color]));
		// HR is red, and so is all of it but Managers, which has its own green.
		for (const n of ["HR", "HR / Salary", "HR / Salary / Recruiters", "HR / Training", "HR / Training / Workshops"]) assert.equal(colour[n], "#ff0000", `${layout} ${n}`);
		assert.equal(colour["HR / Salary / Managers"], "#00b050", layout);
		// The other branches keep Excel's own colours.
		for (const x of auto.filter((a) => !a.name.startsWith("HR"))) assert.equal(colour[x.name], x.color, x.name);
		assert.notEqual(auto.find((x) => x.name === "IT")!.color, "#ff0000");
	}
});

test("a map's colour scale is its series', with a midpoint and places of its own; its legend and values show as set", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const draw = async (o: Parameters<typeof mapChartEx>[0]) => (await readCharts(await withChartEx(book, mapChartEx({ cache: mapCache(), ...o })))).find((c) => c.part === "xl/charts/chartEx1.xml")!;
	const scale = (c: ChartResult) => c.option!.visualMap as { show?: boolean; inRange: { color: string[] }; right?: number; bottom?: number; orient?: string };
	// Excel's two colours, at the lowest and highest values.
	const two = await draw({ series: '<cx:valueColors><cx:minColor><a:srgbClr val="FFFFFF"/></cx:minColor><cx:midColor><a:srgbClr val="00FF00"/></cx:midColor><cx:maxColor><a:srgbClr val="0000FF"/></cx:maxColor></cx:valueColors><cx:valueColorPositions count="2"><cx:min><cx:extremeValue/></cx:min><cx:max><cx:extremeValue/></cx:max></cx:valueColorPositions>' });
	assert.equal(notDrawn(two), null);
	assert.deepEqual(scale(two).inRange.color, ["#FFFFFF", "#0000FF"]);
	// No legend: no scale shown.
	assert.equal(scale(two).show, false);
	// Three colours, the middle one halfway.
	const three = await draw({ series: '<cx:valueColors><cx:minColor><a:srgbClr val="FFFFFF"/></cx:minColor><cx:midColor><a:srgbClr val="00FF00"/></cx:midColor><cx:maxColor><a:srgbClr val="0000FF"/></cx:maxColor></cx:valueColors><cx:valueColorPositions count="3"><cx:min><cx:extremeValue/></cx:min><cx:mid><cx:percent val="50"/></cx:mid><cx:max><cx:extremeValue/></cx:max></cx:valueColorPositions>', legend: '<cx:legend pos="b" align="ctr" overlay="0"/>' });
	assert.deepEqual(scale(three).inRange.color, ["#FFFFFF", "#00FF00", "#0000FF"]);
	assert.equal(scale(three).orient, "horizontal");
	assert.equal(scale(three).bottom, 8);
	// The middle at a number: green sits at 15 of 10 to 30, a quarter of the way.
	const placed = await draw({ series: '<cx:valueColors><cx:minColor><a:srgbClr val="FFFFFF"/></cx:minColor><cx:midColor><a:srgbClr val="00FF00"/></cx:midColor><cx:maxColor><a:srgbClr val="0000FF"/></cx:maxColor></cx:valueColors><cx:valueColorPositions count="3"><cx:min><cx:extremeValue/></cx:min><cx:mid><cx:number val="15"/></cx:mid><cx:max><cx:extremeValue/></cx:max></cx:valueColorPositions>', legend: '<cx:legend pos="r"/>' });
	const cs = scale(placed).inRange.color;
	assert.equal(cs.length, 21);
	assert.deepEqual([cs[0], cs[5], cs[20]], ["#FFFFFF", "#00FF00", "#0000FF"]);
	assert.equal(scale(placed).right, 10);
	// Names off, values on: each region shows its value alone.
	const values = await draw({ series: '<cx:dataLabels><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>', layout: '<cx:regionLabelLayout val="none"/>' });
	const data = (values.option!.series as { data: { name: string; label?: { formatter?: string } }[] }[])[0]!.data;
	assert.deepEqual(data.map((d) => d.label?.formatter), ["10", "30", "20"]);
	// An older file's colours in layoutPr still count.
	const old = await draw({ layout: '<cx:valueColors><cx:minColor><a:srgbClr val="FF0000"/></cx:minColor><cx:maxColor><a:srgbClr val="00FF00"/></cx:maxColor></cx:valueColors>' });
	assert.deepEqual(scale(old).inRange.color, ["#FF0000", "#00FF00"]);
});
