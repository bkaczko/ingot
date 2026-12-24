import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { CHART_KINDS, ChartEditError, ChartKind, chartFacts, chartFactsIn, editChart, editChartXml, seriesFrom } from "../src/chart-edit";
import { readCharts } from "../src/chart-read";
import { readWorkbook } from "../src/xlsx";
import { chartKindsBook, mapCache, mapChartEx, treeChartEx, withChartEx } from "./chart-kinds";
import { chartShapes } from "../src/charts";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const PART = "xl/charts/chart1.xml";

const chartXml = async (bytes: Uint8Array, part = PART) => (await JSZip.loadAsync(bytes)).file(part)!.async("string");

// The schema's order for each plot element and series (ECMA-376 Part 1, dml-chart.xsd), written out apart from the code.
const ORDER: Record<string, string[]> = {
	barChart: ["barDir", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"],
	lineChart: ["grouping", "varyColors", "ser", "dLbls", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "axId", "extLst"],
	areaChart: ["grouping", "varyColors", "ser", "dLbls", "dropLines", "axId", "extLst"],
	pieChart: ["varyColors", "ser", "dLbls", "firstSliceAng", "extLst"],
	doughnutChart: ["varyColors", "ser", "dLbls", "firstSliceAng", "holeSize", "extLst"],
};
const SER: Record<string, string[]> = {
	barChart: ["idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"],
	lineChart: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "extLst"],
	areaChart: ["idx", "order", "tx", "spPr", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "extLst"],
	pieChart: ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"],
	doughnutChart: ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"],
};
const PLOT_AREA = ["layout", "*chart", "*ax", "dTable", "spPr", "extLst"];
const CHART = ["title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea", "legend", "plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"];

function inOrder(el: Element, order: string[], what: string): void {
	const rank = (n: string) => order.findIndex((o) => o === n || (o.startsWith("*") && n.toLowerCase().endsWith(o.slice(1)) && n !== "dTable"));
	let last = -1;
	for (const k of Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1)) {
		const r = rank(k.localName);
		assert.ok(r >= 0, `${what}: ${k.localName} isn't allowed`);
		assert.ok(r >= last, `${what}: ${k.localName} is out of order`);
		last = r;
	}
}

/** The chart part is shaped as Excel's schema says, and its axes are the ones its plot uses. */
function valid(xml: string): Document {
	const doc = parseXml(xml);
	const kids = (el: Element, name?: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
	const chart = kids(doc.documentElement, "chart")[0]!;
	inOrder(chart, CHART, "chart");
	const area = kids(chart, "plotArea")[0]!;
	inOrder(area, PLOT_AREA, "plotArea");
	const groups = kids(area).filter((k) => k.localName in ORDER);
	assert.equal(groups.length, 1);
	const g = groups[0]!;
	inOrder(g, ORDER[g.localName]!, g.localName);
	const sers = kids(g, "ser");
	sers.forEach((s, i) => inOrder(s, SER[g.localName]!, `${g.localName} series ${i}`));
	// Series numbers unique.
	assert.equal(new Set(sers.map((s) => kids(s, "idx")[0]!.getAttribute("val"))).size, sers.length);
	const used = kids(g, "axId").map((a) => a.getAttribute("val"));
	const axes = kids(area).filter((k) => /Ax$/.test(k.localName));
	if (g.localName === "pieChart" || g.localName === "doughnutChart") {
		assert.equal(used.length, 0);
		assert.equal(axes.length, 0);
	} else {
		assert.equal(used.length, 2);
		assert.deepEqual(axes.map((a) => kids(a, "axId")[0]!.getAttribute("val")).sort(), [...used].sort());
		// Each axis crosses the other.
		for (const a of axes) assert.ok(used.includes(kids(a, "crossAx")[0]!.getAttribute("val")));
	}
	return doc;
}

async function budget() {
	const bytes = fixture("openpyxl-budget.xlsx");
	return { bytes, wb: await readWorkbook(bytes, parseXml) };
}

const edit = async (bytes: Uint8Array, change: Parameters<typeof editChart>[2]) => editChart(bytes, PART, change, await readWorkbook(bytes, parseXml), parseXml, serialize);
const drawn = async (bytes: Uint8Array) => (await readCharts(bytes)).find((c) => c.part === PART)!;
const seriesTypes = (c: Awaited<ReturnType<typeof drawn>>) => (c.option!.series as { type: string }[]).map((s) => s.type);

test("a chart's facts: its title, kind and the cells it charts", async () => {
	const { bytes } = await budget();
	assert.deepEqual(await chartFactsIn(bytes, PART, parseXml), {
		title: "", kind: "column", data: "Budget!B1:B4",
		look: { colors: [{ name: "Series 1", color: "" }], slices: false, labels: false, legend: "right", axes: { min: "", max: "", catTitle: "", valTitle: "" }, stacking: "clustered", trendline: false },
	});
	await assert.rejects(chartFactsIn(bytes, "xl/charts/chart9.xml", parseXml), ChartEditError);
});

test("titles: set, kept formatting, special characters, several lines, cleared", async () => {
	const { bytes } = await budget();
	for (const title of ["Monthly budget", "Rent & food <2026> \"quoted\" 'single'", "Ünïcödé 予算 📊", "First line\nSecond line", " spaced "]) {
		const out = await edit(bytes, { title });
		valid(await chartXml(out));
		assert.equal(chartFacts(await chartXml(out), parseXml).title, title);
		assert.equal((await drawn(out)).title, title.replace("\n", " ").trim() === "" ? null : (await drawn(out)).title);
		assert.ok(((await drawn(out)).title ?? "").includes(title.split("\n")[0]!.trim()), title);
	}
	// Cleared: gone, and no title made from the series' name either.
	const titled = await edit(bytes, { title: "Monthly budget" });
	const cleared = await edit(titled, { title: "" });
	const xml = await chartXml(cleared);
	valid(xml);
	assert.equal(chartFacts(xml, parseXml).title, "");
	assert.match(xml, /autoTitleDeleted val="1"/);
	assert.equal((await drawn(cleared)).title ?? null, null);
	// A title's font, size and colour stay when its text changes.
	const styled = (await chartXml(titled)).replace(/<a:r><a:t>/, '<a:r><a:rPr sz="2400" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>');
	const zip = await JSZip.loadAsync(titled);
	zip.file(PART, styled);
	const restyled = await edit(await zip.generateAsync({ type: "uint8array" }), { title: "New words" });
	assert.match(await chartXml(restyled), /<a:rPr sz="2400" b="1">.*<a:t>New words<\/a:t>/);
	// A title from a cell becomes typed text.
	const linked = (await chartXml(bytes)).replace("<chart>", "<chart><title><tx><strRef><f>Budget!$A$1</f><strCache><ptCount val=\"1\"/><pt idx=\"0\"><v>Category</v></pt></strCache></strRef></tx><overlay val=\"0\"/></title>");
	const z2 = await JSZip.loadAsync(bytes);
	z2.file(PART, linked);
	const lb = await z2.generateAsync({ type: "uint8array" });
	assert.equal((await chartFactsIn(lb, PART, parseXml)).title, "Category");
	const relinked = await chartXml(await edit(lb, { title: "Typed" }));
	valid(relinked);
	assert.doesNotMatch(relinked, /strRef><f>Budget!\$A\$1/);
	// The same title again changes nothing.
	assert.equal(await chartXml(await edit(titled, { title: "Monthly budget" })), await chartXml(titled));
});

test("kinds: every change between column, bar, line, area, pie and doughnut stays valid and draws", async () => {
	const { bytes } = await budget();
	const wide = await edit(bytes, { data: "Budget!A1:C4" });
	const ECHARTS: Record<ChartKind, string> = { column: "bar", bar: "bar", line: "line", area: "line", pie: "pie", doughnut: "pie" };
	for (const a of CHART_KINDS) {
		const first = await edit(wide, { kind: a.kind });
		valid(await chartXml(first));
		for (const b of CHART_KINDS) {
			const out = await edit(first, { kind: b.kind });
			const xml = await chartXml(out);
			valid(xml);
			assert.equal(chartFacts(xml, parseXml).kind, b.kind, `${a.kind} → ${b.kind}`);
			// The data is kept.
			assert.equal(chartFacts(xml, parseXml).data, "Budget!A1:C4", `${a.kind} → ${b.kind}`);
			const c = await drawn(out);
			assert.ok(c.option, `${a.kind} → ${b.kind} draws`);
			assert.ok(seriesTypes(c).every((t) => t === ECHARTS[b.kind]), `${a.kind} → ${b.kind}: ${seriesTypes(c)}`);
		}
	}
	// A bar chart lies on its side: categories up the left.
	const bar = await chartXml(await edit(wide, { kind: "bar" }));
	assert.match(bar, /<barDir val="bar"\/>/);
	assert.match(bar, /<catAx>.*<axPos val="l"\/>.*<\/catAx>/);
	// Stacked stays stacked.
	const stacked = (await chartXml(wide)).replace('<grouping val="clustered" />', '<grouping val="stacked" />').replace('<grouping val="clustered"/>', '<grouping val="stacked"/>');
	const z = await JSZip.loadAsync(wide);
	z.file(PART, stacked);
	const line = await chartXml(await edit(await z.generateAsync({ type: "uint8array" }), { kind: "line" }));
	assert.match(line, /<grouping val="stacked"\/>/);
	const back = await chartXml(await edit(await edit(await z.generateAsync({ type: "uint8array" }), { kind: "line" }), { kind: "column" }));
	assert.match(back, /<grouping val="stacked"\/>.*<overlap val="100"\/>/);
});

test("data: series down columns or along rows, headings, quoted sheets, numbers as categories", async () => {
	const { bytes } = await budget();
	// Two series (Jan, Feb) of three categories.
	let out = await edit(bytes, { data: "Budget!A1:C4" });
	valid(await chartXml(out));
	let c = await drawn(out);
	assert.deepEqual((c.option!.series as { name: string }[]).map((s) => s.name), ["Jan", "Feb"]);
	assert.deepEqual((c.option!.series as { data: unknown[] }[]).map((s) => s.data.map((d) => (typeof d === "object" && d ? (d as { value: unknown }).value : d))), [[1500, 420.5, 200], [1500, 380.25, 260]]);
	assert.equal(chartFacts(await chartXml(out), parseXml).data, "Budget!A1:C4");
	// More columns than rows: one series per row.
	out = await edit(bytes, { data: "Budget!A1:C2" });
	valid(await chartXml(out));
	c = await drawn(out);
	assert.deepEqual((c.option!.series as { name: string }[]).map((s) => s.name), ["Rent"]);
	// $ signs, lower case and spaces are fine; the stored references are absolute.
	out = await edit(bytes, { data: " budget!$a$1:$b$4 " });
	assert.match(await chartXml(out), /Budget!\$B\$2:\$B\$4/);
	// A sheet whose name needs quotes.
	out = await edit(bytes, { data: "'Net Worth'!A1:B3" });
	valid(await chartXml(out));
	assert.match(await chartXml(out), /'Net Worth'!\$B\$1/);
	// No headings: plain numbers.
	out = await edit(bytes, { data: "Budget!B2:C4" });
	valid(await chartXml(out));
	assert.equal((await drawn(out)).option !== null, true);
	// Fewer series than before drops the rest; more adds them, each its own number.
	const three = await edit(bytes, { data: "Budget!A1:C4" });
	const one = await edit(three, { data: "Budget!A1:B4" });
	assert.equal((await chartXml(one)).match(/<ser>/g)?.length, 1);
	valid(await chartXml(one));
	// Data and kind at once.
	out = await edit(bytes, { data: "Budget!A1:C4", kind: "pie", title: "Spend" });
	valid(await chartXml(out));
	const { look: _look, ...spend } = chartFacts(await chartXml(out), parseXml);
	assert.deepEqual(spend, { title: "Spend", kind: "pie", data: "Budget!A1:C4" });
});

test("data: wrong ranges are refused with a reason, and the file isn't touched", async () => {
	const { bytes } = await budget();
	for (const [range, why] of [["A1:C4", /which sheet/], ["Nope!A1:C4", /no sheet named "Nope"/], ["Budget!", /isn't a range/], ["banana", /isn't a range/], ["Budget!A1:A1", /no numbers/], ["Budget!A1:A4", /no numbers/], ["Budget!A1:XFD1048576", /too many/], ["Budget!A1:B1", /no numbers/]] as const) {
		await assert.rejects(edit(bytes, { data: range }), (e: Error) => e instanceof ChartEditError && why.test(e.message), range);
	}
});

test("other kinds of chart: cells change in place, kind by making the chart again", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const wb = await readWorkbook(book, parseXml);
	// A newer kind (treemap and the like).
	const cx = "xl/charts/chartEx1.xml";
	assert.equal((await chartFactsIn(book, cx, parseXml)).kind, "treemap");
	const titled = await editChart(book, cx, { title: "Spending map" }, wb, parseXml, serialize);
	assert.equal((await chartFactsIn(titled, cx, parseXml)).title, "Spending map");
	assert.equal((await readCharts(titled)).find((c) => c.part === cx)!.title, "Spending map");
	const cleared = await editChart(titled, cx, { title: "" }, wb, parseXml, serialize);
	assert.equal((await chartFactsIn(cleared, cx, parseXml)).title, "");
	const pie = await editChart(book, cx, { kind: "pie" }, wb, parseXml, serialize);
	assert.ok((await readCharts(pie)).some((c) => (c.option?.series as { type: string }[] | undefined)?.[0]?.type === "pie" && c.part !== cx));
	// A surface chart: its cells change in place, and its kind by making it again.
	const surface = "xl/charts/chart3.xml";
	const sf = await chartFactsIn(book, surface, parseXml);
	assert.equal(sf.kind, null);
	assert.equal(sf.current, "Contour");
	const sd = await editChart(book, surface, { data: "Budget!A1:B4" }, wb, parseXml, serialize);
	assert.equal((await chartFactsIn(sd, surface, parseXml)).data, "Budget!A1:B4");
	validOther(await chartXml(sd, surface));
	const st = await editChart(book, surface, { title: "Bands" }, wb, parseXml, serialize);
	assert.equal((await chartFactsIn(st, surface, parseXml)).title, "Bands");
	const sl = await editChart(book, surface, { kind: "line" }, wb, parseXml, serialize);
	assert.ok((await readCharts(sl)).some((c) => c.part !== surface && (c.option?.series as { type: string }[] | undefined)?.[0]?.type === "line"));
	// A chart combining two kinds: each keeps its series, and more join the last.
	const xml = (await chartXml(book)).replace("</barChart>", '</barChart><lineChart><grouping val="standard"/><varyColors val="0"/><ser><idx val="5"/><order val="5"/><tx><strRef><f>Budget!$C$1</f></strRef></tx><cat><strRef><f>Budget!$A$2:$A$4</f></strRef></cat><val><numRef><f>Budget!$C$2:$C$4</f></numRef></val></ser><axId val="10"/><axId val="100"/></lineChart>');
	const facts = chartFacts(xml, parseXml);
	assert.equal(facts.kind, null);
	assert.equal(facts.current, "Combined");
	assert.equal(facts.why, undefined);
	assert.equal(facts.mixed, "combo");
	// Made another kind in place: all its series become that kind, on one pair of axes.
	const pied = editChartXml(xml, { kind: "pie" }, wb, parseXml, serialize);
	valid(pied);
	assert.equal(chartFacts(pied, parseXml).kind, "pie");
	const both = parseXml(editChartXml(xml, { data: "Budget!A1:D4" }, wb, parseXml, serialize));
	const groupSeries = (d: Document, tag: string) => Array.from(d.getElementsByTagNameNS("*", tag)).flatMap((g) => Array.from(g.getElementsByTagNameNS("*", "ser")).map((s) => s.getElementsByTagNameNS("*", "f")[0]?.textContent));
	assert.deepEqual(groupSeries(both, "barChart"), ["Budget!$B$1"]);
	assert.deepEqual(groupSeries(both, "lineChart"), ["Budget!$C$1", "Budget!$D$1"]);
	validOther(serialize(both));
	// Fewer series than kinds: the kind left with none goes.
	const one = parseXml(editChartXml(xml, { data: "Budget!A1:B4" }, wb, parseXml, serialize));
	assert.equal(one.getElementsByTagNameNS("*", "lineChart").length, 0);
	validOther(serialize(one));
});

/** A part of a kind Ingot doesn't list is shaped as the schema says: series parts in order, unique series numbers, and
 *  axes the plot uses. */
const SER_SCHEMA: Record<string, string[]> = {
	...SER, bar3DChart: SER.barChart!, line3DChart: SER.lineChart!, stockChart: SER.lineChart!, area3DChart: SER.areaChart!, pie3DChart: SER.pieChart!, ofPieChart: SER.pieChart!,
	radarChart: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "cat", "val", "extLst"],
	scatterChart: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "smooth", "extLst"],
	bubbleChart: ["idx", "order", "tx", "spPr", "invertIfNegative", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "bubbleSize", "bubble3D", "extLst"],
	surfaceChart: ["idx", "order", "tx", "spPr", "cat", "val", "extLst"], surface3DChart: ["idx", "order", "tx", "spPr", "cat", "val", "extLst"],
};
function validOther(xml: string): void {
	const doc = parseXml(xml);
	const kidsOf = (el: Element) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
	const area = doc.getElementsByTagNameNS(C, "plotArea")[0]!;
	const groups = kidsOf(area).filter((k) => k.localName in SER_SCHEMA);
	assert.ok(groups.length > 0);
	const idx = new Set<string>();
	for (const g of groups) {
		const sers = kidsOf(g).filter((k) => k.localName === "ser");
		assert.ok(sers.length > 0, `${g.localName} has no series`);
		sers.forEach((s, i) => { inOrder(s, SER_SCHEMA[g.localName]!, `${g.localName} series ${i}`); idx.add(kidsOf(s)[0]!.getAttribute("val")!); });
		// Series come together, after the group's own settings.
		const names = kidsOf(g).map((k) => k.localName);
		assert.equal(names.lastIndexOf("ser") - names.indexOf("ser") + 1, sers.length, `${g.localName}: series apart`);
		for (const id of kidsOf(g).filter((k) => k.localName === "axId")) assert.ok(kidsOf(area).some((a) => /Ax$/.test(a.localName) && kidsOf(a)[0]!.getAttribute("val") === id.getAttribute("val")), "axis missing");
	}
	assert.equal(idx.size, groups.reduce((n, g) => n + kidsOf(g).filter((k) => k.localName === "ser").length, 0), "series numbers repeat");
}

test("scatter, bubble and stock charts: X values first, sizes by turns, and prices kept to their number", async () => {
	const { bytes, wb } = await budget();
	const zip = await JSZip.loadAsync(bytes);
	const base = await zip.file(PART)!.async("string");
	const plot = (inner: string) => base.replace(/<barChart>[\s\S]*<\/barChart>/, inner);
	const scatter = plot('<scatterChart><scatterStyle val="lineMarker"/><varyColors val="0"/><ser><idx val="0"/><order val="0"/><xVal><numRef><f>Budget!$B$2:$B$4</f></numRef></xVal><yVal><numRef><f>Budget!$C$2:$C$4</f></numRef></yVal><smooth val="0"/></ser><axId val="10"/><axId val="100"/></scatterChart>');
	assert.equal(chartFacts(scatter, parseXml).kind, "scatter");
	assert.equal(chartFacts(scatter, parseXml).data, "Budget!B2:C4");
	const sx = editChartXml(scatter, { data: "Budget!B1:D4" }, wb, parseXml, serialize);
	validOther(sx);
	const sd = parseXml(sx);
	const fs = (tag: string) => Array.from(sd.getElementsByTagNameNS("*", tag)).map((e) => e.getElementsByTagNameNS("*", "f")[0]?.textContent);
	assert.deepEqual(fs("xVal"), ["Budget!$B$2:$B$4", "Budget!$B$2:$B$4"]);
	assert.deepEqual(fs("yVal"), ["Budget!$C$2:$C$4", "Budget!$D$2:$D$4"]);
	// Made again as a line chart from the same cells.
	zip.file(PART, scatter);
	const sbytes = await zip.generateAsync({ type: "uint8array" });
	const line = await editChart(sbytes, PART, { kind: "line" }, wb, parseXml, serialize);
	assert.ok((await readCharts(line)).some((c) => (c.option?.series as { type: string }[] | undefined)?.[0]?.type === "line"));
	// A bubble chart: X, then Y and size for each series.
	const bubble = plot('<bubbleChart><varyColors val="0"/><ser><idx val="0"/><order val="0"/><xVal><numRef><f>Budget!$B$2:$B$4</f></numRef></xVal><yVal><numRef><f>Budget!$C$2:$C$4</f></numRef></yVal><bubbleSize><numRef><f>Budget!$D$2:$D$4</f></numRef></bubbleSize><bubble3D val="0"/></ser><axId val="10"/><axId val="100"/></bubbleChart>');
	const bx = editChartXml(bubble, { data: "Budget!B1:D4" }, wb, parseXml, serialize);
	validOther(bx);
	assert.match(bx, /<bubbleSize><numRef><f>Budget!\$D\$2:\$D\$4<\/f>/);
	assert.throws(() => editChartXml(bubble, { data: "Budget!B2:C4" }, wb, parseXml, serialize), /sizes/);
	// A stock chart's prices stay three.
	const stock = plot(`<stockChart>${["B", "C", "D"].map((c, i) => `<ser><idx val="${i}"/><order val="${i}"/><cat><strRef><f>Budget!$A$2:$A$4</f></strRef></cat><val><numRef><f>Budget!$${c}$2:$${c}$4</f></numRef></val></ser>`).join("")}<hiLowLines/><axId val="10"/><axId val="100"/></stockChart>`);
	assert.equal(chartFacts(stock, parseXml).current, "Stock");
	assert.equal(chartFacts(stock, parseXml).mixed, "stockHlc");
	validOther(editChartXml(stock, { data: "Budget!A1:D4" }, wb, parseXml, serialize));
	assert.throws(() => editChartXml(stock, { data: "Budget!A1:C4" }, wb, parseXml, serialize), /3 columns of prices/);
	// Series with labels of their own (two scatters, each with its X values) aren't one block, as in Excel.
	const two = plot('<scatterChart><scatterStyle val="lineMarker"/><varyColors val="0"/><ser><idx val="0"/><order val="0"/><xVal><numRef><f>Budget!$A$2:$A$4</f></numRef></xVal><yVal><numRef><f>Budget!$B$2:$B$4</f></numRef></yVal></ser><ser><idx val="1"/><order val="1"/><xVal><numRef><f>Budget!$C$2:$C$4</f></numRef></xVal><yVal><numRef><f>Budget!$D$2:$D$4</f></numRef></yVal></ser><axId val="10"/><axId val="100"/></scatterChart>');
	assert.equal(chartFacts(two, parseXml).data, "");
	assert.equal(chartFacts(two, parseXml).loose, true);
	// A block typed for it takes the place of all its series, and lets it be another kind.
	const one = editChartXml(two, { data: "Budget!B1:D4" }, wb, parseXml, serialize);
	validOther(one);
	assert.equal(chartFacts(one, parseXml).data, "Budget!B1:D4");
	assert.equal(chartFacts(one, parseXml).loose, undefined);
	zip.file(PART, two);
	const loose = await zip.generateAsync({ type: "uint8array" });
	await assert.rejects(editChart(loose, PART, { kind: "column" }, wb, parseXml, serialize), /Type the cells to chart in Data/);
	const remade = await editChart(loose, PART, { kind: "column", data: "Budget!A1:C4" }, wb, parseXml, serialize);
	const part = Object.keys((await JSZip.loadAsync(remade)).files).find((n) => /charts\/chart\d+\.xml$/.test(n))!;
	const facts = await chartFactsIn(remade, part, parseXml);
	assert.deepEqual([facts.kind, facts.data], ["column", "Budget!A1:C4"]);
});

test("the rest of the file is kept as it was", async () => {
	const { bytes } = await budget();
	const out = await edit(bytes, { title: "T", kind: "line", data: "Budget!A1:C4" });
	const [a, b] = await Promise.all([JSZip.loadAsync(bytes), JSZip.loadAsync(out)]);
	assert.deepEqual(Object.keys(b.files).sort(), Object.keys(a.files).sort());
	for (const name of Object.keys(a.files)) if (name !== PART && !a.files[name]!.dir) assert.equal(await b.file(name)!.async("string"), await a.file(name)!.async("string"), name);
	// And the workbook still reads, with the same cells.
	const [w1, w2] = await Promise.all([readWorkbook(bytes, parseXml), readWorkbook(out, parseXml)]);
	assert.deepEqual([...w2.sheets[0]!.cells.keys()], [...w1.sheets[0]!.cells.keys()]);
	// The chart part keeps its own namespace style (openpyxl writes it unprefixed).
	assert.doesNotMatch(await chartXml(out), /xmlns:c=/);
});

test("prefixed chart parts, as Excel writes them, stay prefixed", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const wb = await readWorkbook(book, parseXml);
	const xml = editChartXml(await chartXml(book, "xl/charts/chart3.xml"), { title: "X" }, wb, parseXml, serialize);
	assert.match(xml, /<c:title><c:tx><c:rich>/);
	assert.doesNotMatch(xml, /<title/);
	assert.ok(C);
});

test("date categories are kept as numbers with their format, as Excel caches them", () => {
	// A blank corner, dates down column A (Jan and Feb 2024), amounts in B and C.
	const cells: Record<string, string | number | null> = { "1,1": null, "1,2": "Rent", "1,3": "Food", "2,1": 45292, "3,1": 45323, "2,2": 10, "3,2": 11, "2,3": 5, "3,3": 6 };
	const series = seriesFrom({
		sheet: "S", r0: 1, c0: 1, r1: 3, c1: 3,
		value: (r, c) => cells[`${r},${c}`] ?? null,
		text: (r, c) => (c === 1 && r > 1 ? (r === 2 ? "Jan-24" : "Feb-24") : String(cells[`${r},${c}`] ?? "")),
		format: (r, c) => (c === 1 ? "mmm-yy" : "General"),
	});
	assert.equal(series.length, 2);
	assert.deepEqual(series[0]!.cats, { ref: "S!$A$2:$A$3", texts: ["Jan-24", "Feb-24"], numbers: true, values: [45292, 45323], format: "mmm-yy" });
});

test("rewritten series drop newer Excel's extras, and a pie's legend settings don't carry to a column chart", async () => {
	const { bytes, wb } = await budget();
	const EXT = '<c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}" xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart"><c16:uniqueId val="{00000000-0001-0000-0000-000000000000}"/></c:ext></c:extLst>';
	let xml = (await chartXml(bytes)).replace(/<\/(?:c:)?ser>/, (end) => `${EXT.replace(/c:/g, end.startsWith("</c:") ? "c:" : "")}${end}`);
	const two = editChartXml(xml, { data: "Budget!A1:C4" }, wb, parseXml, serialize);
	valid(two);
	assert.ok(!two.includes("uniqueId"), "no copied unique id");
	// A pie with its second slice hidden from the legend, then made a column chart: no series is hidden.
	xml = editChartXml(xml, { kind: "pie" }, wb, parseXml, serialize).replace(/<((?:c:)?)legendPos([^>]*)\/>/, '<$1legendPos$2/><$1legendEntry><$1idx val="1"/><$1delete val="1"/></$1legendEntry>');
	const column = editChartXml(xml, { kind: "column", data: "Budget!A1:C4" }, wb, parseXml, serialize);
	valid(column);
	assert.ok(!/legendEntry/.test(column));
});

test("the look: series colours, data labels, legend and axes, kept to the schema and drawn", async () => {
	const { bytes } = await budget();
	const styled = await edit(bytes, { colors: ["#00aa55"], labels: true, legend: "bottom", axes: { min: "100", max: "2000", catTitle: "Category", valTitle: "Amount" } });
	valid(await chartXml(styled));
	const look = (await chartFactsIn(styled, PART, parseXml)).look!;
	assert.deepEqual(look, { colors: [{ name: "Series 1", color: "#00aa55" }], slices: false, labels: true, legend: "bottom", axes: { min: "100", max: "2000", catTitle: "Category", valTitle: "Amount" }, stacking: "clustered", trendline: false });
	const chart = await drawn(styled);
	const series = (chart.option!.series as { itemStyle: { color: string }; label?: { show: boolean } }[])[0]!;
	assert.equal(series.itemStyle.color.toLowerCase(), "#00aa55");
	assert.equal(series.label?.show, true);
	const y = chart.option!.yAxis as { min: number; max: number; name: string }, x = chart.option!.xAxis as { name: string };
	assert.deepEqual([y.min, y.max, y.name, x.name], [100, 2000, "Amount", "Category"]);
	assert.ok("bottom" in (chart.option!.legend as object));
	// The value axis title reads upwards, as Excel writes it.
	const titles = [...(await chartXml(styled)).matchAll(/<(?:c:)?(catAx|valAx)>.*?<a:bodyPr([^>]*)\/>.*?<\/(?:c:)?\1>/gs)].map((m) => [m[1], m[2]]);
	assert.deepEqual(titles, [["catAx", ""], ["valAx", ' rot="-5400000" vert="horz"']]);

	// And back: automatic limits, no titles, labels or legend.
	const plain = await edit(styled, { labels: false, legend: "none", axes: { min: "", max: "", catTitle: "", valTitle: "" } });
	valid(await chartXml(plain));
	const back = (await chartFactsIn(plain, PART, parseXml)).look!;
	assert.deepEqual([back.labels, back.legend, back.axes], [false, "none", { min: "", max: "", catTitle: "", valTitle: "" }]);
	assert.equal((await drawn(plain)).option!.legend && ((await drawn(plain)).option!.legend as { show: boolean }).show, false);
	// Wrong limits are refused, and the file isn't touched.
	await assert.rejects(edit(bytes, { axes: { min: "10", max: "5" } }), /less than the maximum/);
	await assert.rejects(edit(bytes, { axes: { max: "lots" } }), /must be a number/);
	await assert.rejects(edit(bytes, { kind: "line", colors: ["#ff0000"] }), /kind or data first/);
});

test("the look: a pie's slices, a line's colour and markers", async () => {
	const { bytes } = await budget();
	const pie = await edit(bytes, { kind: "pie" });
	const facts = (await chartFactsIn(pie, PART, parseXml)).look!;
	assert.equal(facts.slices, true);
	assert.equal(facts.axes, null);
	assert.equal(facts.colors.length, 3);
	const painted = await edit(pie, { colors: [null, "#123456", "#abcdef"] });
	valid(await chartXml(painted));
	assert.deepEqual((await chartFactsIn(painted, PART, parseXml)).look!.colors.map((c) => c.color), ["", "#123456", "#abcdef"]);
	const slices = ((await drawn(painted)).option!.series as { data: { itemStyle: { color: string } }[] }[])[0]!.data.map((d) => d.itemStyle.color.toLowerCase());
	assert.deepEqual(slices.slice(1), ["#123456", "#abcdef"]);
	// Painting the first slice later puts its point before the others, as the schema orders them by number.
	const first = await chartXml(await edit(painted, { colors: ["#ff0000", null, null] }));
	valid(first);
	assert.deepEqual([...first.matchAll(/<(?:c:)?dPt><(?:c:)?idx val="(\d)"/g)].map((m) => m[1]), ["0", "1", "2"]);

	const line = await edit(bytes, { kind: "line" });
	const xml = (await chartXml(line)).replace(/(<tx>.*?<\/tx>(?:<spPr>.*?<\/spPr>)?)/s, '$1<marker><symbol val="circle"/><size val="5"/></marker>');
	const zip = await JSZip.loadAsync(line);
	zip.file(PART, xml);
	const marked = await zip.generateAsync({ type: "uint8array" });
	const red = await edit(marked, { colors: ["#ff0000"] });
	const out = await chartXml(red);
	valid(out);
	assert.match(out, /<spPr><a:ln><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill>/, "a line takes the colour as its outline");
	assert.match(out, /<marker><symbol val="circle"\/><size val="5"\/><spPr><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><a:ln><a:solidFill><a:srgbClr val="FF0000"\/>/, "and its markers too");
	assert.equal(((await drawn(red)).option!.series as { lineStyle: { color: string } }[])[0]!.lineStyle.color.toLowerCase(), "#ff0000");
});

test("the look of other classic charts changes too", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const wb = await readWorkbook(book, parseXml);
	const surface = "xl/charts/chart3.xml";
	const facts = await chartFactsIn(book, surface, parseXml);
	assert.equal(facts.kind, null);
	assert.ok(facts.look);
	const titled = await editChart(book, surface, { axes: { valTitle: "Amount" }, legend: "top" }, wb, parseXml, serialize);
	assert.deepEqual([(await chartFactsIn(titled, surface, parseXml)).look!.axes!.valTitle, (await chartFactsIn(titled, surface, parseXml)).look!.legend], ["Amount", "top"]);
	const cx = "xl/charts/chartEx1.xml";
	assert.ok((await chartFactsIn(book, cx, parseXml)).look);
});

test("newer kinds: the cells they chart change, in the workbook's hidden names and the chart's own copy", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const wb = await readWorkbook(book, parseXml);
	const cx = "xl/charts/chartEx1.xml";
	const facts = await chartFactsIn(book, cx, parseXml);
	assert.equal(facts.data, "Budget!A1:B4");
	assert.equal(facts.kind, "treemap");
	const moved = await editChart(book, cx, { data: "Budget!A1:C4" }, wb, parseXml, serialize).catch((e: Error) => e);
	// Two columns of numbers: a treemap draws one.
	assert.ok(moved instanceof ChartEditError && /one column/.test(moved.message));
	const feb = await editChart(book, cx, { data: "Budget!A2:A4" }, wb, parseXml, serialize).catch((e: Error) => e);
	assert.ok(feb instanceof ChartEditError && /no numbers/.test(feb.message));
	const out = await editChart(book, cx, { data: "Budget!$A$1:$B$3" }, wb, parseXml, serialize);
	const zip = await JSZip.loadAsync(out);
	const names = await zip.file("xl/workbook.xml")!.async("string");
	const xml = await zip.file(cx)!.async("string");
	// The other charts keep their names and cells; this one has its own.
	assert.match(names, /_xlchart\.v1\.2" hidden="1">Budget!\$B\$2:\$B\$4</);
	assert.match(names, /_xlchart\.v1\.3" hidden="1">Budget!\$A\$2:\$A\$3</);
	assert.match(names, /_xlchart\.v1\.4" hidden="1">Budget!\$B\$2:\$B\$3</);
	assert.doesNotMatch(xml, /_xlchart\.v1\.[012]</);
	assert.equal((await chartFactsIn(out, cx, parseXml)).data, "Budget!A1:B3");
	assert.equal((await chartFactsIn(out, "xl/charts/chartEx2.xml", parseXml)).data, "Budget!A1:B4");
	// Drawn from the new copy: two boxes.
	const drawnCx = (await readCharts(out)).find((c) => c.part === cx)!;
	assert.equal(JSON.stringify(drawnCx.option).match(/"value":/g)?.length, 2);
	// A box and whisker chart takes several columns, one series each, named by the first row.
	const box = "xl/charts/chartEx3.xml";
	const two = await editChart(book, box, { data: "Budget!B1:C4" }, await readWorkbook(book, parseXml), parseXml, serialize);
	const boxXml = await (await JSZip.loadAsync(two)).file(box)!.async("string");
	assert.equal(boxXml.match(/<cx:series /g)?.length, 2);
	assert.equal(boxXml.match(/<cx:data /g)?.length, 2);
	assert.match(boxXml, /<cx:v>Feb<\/cx:v>/);
	// Each series its own id, and no hidden name left pointing at old cells.
	const ids = boxXml.match(/uniqueId="[^"]*"/g) ?? [];
	assert.equal(new Set(ids).size, ids.length);
	assert.equal((await chartFactsIn(two, box, parseXml)).data, "Budget!B1:C4");
	assert.equal((await readCharts(two)).find((c) => c.part === box)!.warnings.length, 0);
});

test("newer kinds: their colours, labels, legend and value axis change, as Excel keeps them", async () => {
	const book = await chartKindsBook(fixture("openpyxl-budget.xlsx"));
	const wb = await readWorkbook(book, parseXml);
	const box = "xl/charts/chartEx3.xml", tree = "xl/charts/chartEx1.xml";
	const before = await chartFactsIn(book, box, parseXml);
	assert.deepEqual(before.look, { colors: [{ name: "Jan", color: "" }], slices: false, labels: false, legend: "none", axes: { min: "", max: "", catTitle: "", valTitle: "" } });
	const out = await editChart(book, box, { colors: ["#C00000"], labels: true, legend: "bottom", axes: { min: "0", max: "2000", catTitle: "Item", valTitle: "Spend" } }, wb, parseXml, serialize);
	const after = await chartFactsIn(out, box, parseXml);
	assert.deepEqual(after.look, { colors: [{ name: "Jan", color: "#c00000" }], slices: false, labels: true, legend: "bottom", axes: { min: "0", max: "2000", catTitle: "Item", valTitle: "Spend" } });
	// In the order Excel's schema sets: a series' fill before its labels, its labels before its data.
	const xml = await (await JSZip.loadAsync(out)).file(box)!.async("string");
	assert.match(xml, /<cx:tx>.*<\/cx:tx><cx:spPr><a:solidFill><a:srgbClr val="C00000"\/><\/a:solidFill><\/cx:spPr><cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"\/><\/cx:dataLabels><cx:dataId/);
	assert.match(xml, /<cx:valScaling min="0" max="2000"\/><cx:title><cx:tx><cx:txData><cx:v>Spend<\/cx:v>/);
	assert.match(xml, /<\/cx:plotArea><cx:legend pos="b" align="ctr" overlay="0"\/><\/cx:chart>/);
	// Drawn as changed.
	const drawn = JSON.stringify((await readCharts(out)).find((c) => c.part === box)!.option);
	assert.match(drawn, /"min":0,"max":2000/);
	assert.match(drawn, /#C00000/i);
	// Back to automatic, and no legend or labels.
	const undone = await editChart(out, box, { labels: false, legend: "none", axes: { min: "", max: "", valTitle: "" } }, wb, parseXml, serialize);
	assert.deepEqual((await chartFactsIn(undone, box, parseXml)).look?.axes, { min: "", max: "", catTitle: "Item", valTitle: "" });
	assert.equal((await chartFactsIn(undone, box, parseXml)).look?.legend, "none");
	const bad = await editChart(book, box, { axes: { max: "lots" } }, wb, parseXml, serialize).catch((e: Error) => e);
	assert.ok(bad instanceof ChartEditError && /must be a number/.test(bad.message));
	// A treemap colours by branch and has no axes: labels and legend only.
	const t = await chartFactsIn(book, tree, parseXml);
	assert.deepEqual([t.look?.colors, t.look?.axes], [[], null]);
	const labelled = await editChart(book, tree, { labels: true }, wb, parseXml, serialize);
	assert.match(await (await JSZip.loadAsync(labelled)).file(tree)!.async("string"), /<cx:dataLabels pos="inEnd"><cx:visibility seriesName="0" categoryName="1" value="1"\/>/);
	const noAxis = await editChart(book, tree, { axes: { min: "1" } }, wb, parseXml, serialize).catch((e: Error) => e);
	assert.ok(noAxis instanceof ChartEditError);
});

/** The children of a newer chart's first series, by name. */
const seriesKids = (xml: string) => Array.from(parseXml(xml).getElementsByTagNameNS(CXNS, "series")[0]!.childNodes).filter((n) => n.nodeType === 1).map((n) => (n as Element).localName);
const CXNS = "http://schemas.microsoft.com/office/drawing/2014/chartex";
const CX_SERIES = ["tx", "spPr", "valueColors", "valueColorPositions", "dataPt", "dataLabels", "dataId", "layoutPr", "axisId", "extLst"];
const inSchemaOrder = (names: string[], order: string[]) => names.every((n, i) => i === 0 || order.indexOf(names[i - 1]!) <= order.indexOf(n));

test("a treemap's and sunburst's shapes take colours of their own, numbered as Excel numbers them", async () => {
	const cx = "xl/charts/chartEx1.xml";
	for (const layout of ["treemap", "sunburst"] as const) {
		const book = await withChartEx(await chartKindsBook(fixture("openpyxl-budget.xlsx")), treeChartEx(layout, '<cx:dataPt idx="3"><cx:spPr><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></cx:spPr></cx:dataPt>'));
		const wb = await readWorkbook(book, parseXml);
		const shapes = chartShapes((await readCharts(book)).find((c) => c.part === cx)!)!;
		const facts = await chartFactsIn(book, cx, parseXml, shapes);
		assert.equal(facts.look?.shapes, true);
		assert.equal(facts.look?.colors.length, 15);
		assert.deepEqual(facts.look?.colors[3], { name: "HR / Salary / Managers", color: "#00b050", auto: "#00b050" });
		assert.deepEqual(facts.look?.colors[1]!.color, "");
		// Without the drawn shapes, no colours to offer (as before).
		assert.deepEqual((await chartFactsIn(book, cx, parseXml)).look?.colors, []);
		// HR's whole branch red, and IT (the 7th shape) blue; Managers keeps its green.
		const colors: (string | null)[] = Array(15).fill(null);
		colors[0] = "#ff0000";
		colors[6] = "#0070C0";
		const out = await editChart(book, cx, { colors }, wb, parseXml, serialize);
		const xml = await (await JSZip.loadAsync(out)).file(cx)!.async("string");
		// In idx order, after the name and before the labels, as the schema orders a series.
		assert.ok(inSchemaOrder(seriesKids(xml), CX_SERIES), seriesKids(xml).join());
		assert.deepEqual(Array.from(xml.matchAll(/<cx:dataPt idx="(\d+)"><cx:spPr><a:solidFill><a:srgbClr val="(\w+)"\/><\/a:solidFill><\/cx:spPr><\/cx:dataPt>/g), (m) => [m[1], m[2]]), [["0", "FF0000"], ["3", "00B050"], ["6", "0070C0"]]);
		const drawn = Object.fromEntries(chartShapes((await readCharts(out)).find((c) => c.part === cx)!)!.map((x) => [x.name, x.color]));
		assert.equal(drawn["HR / Training / Workshops"], "#ff0000");
		assert.equal(drawn["HR / Salary / Managers"], "#00b050");
		assert.equal(drawn["IT / Software / Licenses"], "#0070c0");
		// A shape coloured again keeps one dataPt.
		const again = await editChart(out, cx, { colors: [null, null, null, "#123456"] }, wb, parseXml, serialize);
		const xml2 = await (await JSZip.loadAsync(again)).file(cx)!.async("string");
		assert.equal(xml2.match(/<cx:dataPt idx="3">/g)?.length, 1);
		assert.match(xml2, /<cx:dataPt idx="3"><cx:spPr><a:solidFill><a:srgbClr val="123456"\/>/);
		assert.ok(inSchemaOrder(seriesKids(xml2), CX_SERIES));
	}
});

test("a map's legend, labels and colour scale change; its cells don't", async () => {
	const cx = "xl/charts/chartEx1.xml";
	const book = await withChartEx(await chartKindsBook(fixture("openpyxl-budget.xlsx")), mapChartEx({ cache: mapCache(), legend: '<cx:legend pos="r" align="min" overlay="0"/>',
		series: '<cx:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></cx:spPr><cx:valueColors><cx:minColor><a:srgbClr val="D9E1F2"/></cx:minColor><cx:maxColor><a:srgbClr val="1F4E79"/></cx:maxColor></cx:valueColors><cx:valueColorPositions count="2"><cx:min><cx:extremeValue/></cx:min><cx:max><cx:extremeValue/></cx:max></cx:valueColorPositions>' }));
	const wb = await readWorkbook(book, parseXml);
	const facts = await chartFactsIn(book, cx, parseXml);
	assert.match(facts.why ?? "", /Bing/);
	assert.deepEqual(facts.look, {
		colors: [{ name: "Lowest values", color: "#d9e1f2" }, { name: "Midpoint", color: "" }, { name: "Highest values", color: "#1f4e79" }],
		slices: false, labels: false, legend: "right", axes: null, map: { labels: "bestFitOnly", scale: 2, min: "", mid: "", max: "" },
	});
	const cells = await editChart(book, cx, { data: "Budget!A1:B4" }, wb, parseXml, serialize).catch((e: Error) => e);
	assert.ok(cells instanceof ChartEditError && /Bing/.test(cells.message));
	const out = await editChart(book, cx, { legend: "bottom", labels: true, colors: [null, null, "#C00000"], map: { labels: "showAll", scale: 3, min: "5", mid: "40%", max: "" } }, wb, parseXml, serialize);
	const xml = await (await JSZip.loadAsync(out)).file(cx)!.async("string");
	assert.ok(inSchemaOrder(seriesKids(xml), CX_SERIES), seriesKids(xml).join());
	// The midpoint takes a colour between the ends, so three colours are there for Excel to use.
	assert.match(xml, /<cx:valueColors><cx:minColor><a:srgbClr val="D9E1F2"\/><\/cx:minColor><cx:midColor><a:srgbClr val="CD7179"\/><\/cx:midColor><cx:maxColor><a:srgbClr val="C00000"\/><\/cx:maxColor><\/cx:valueColors>/);
	assert.match(xml, /<cx:valueColorPositions count="3"><cx:min><cx:number val="5"\/><\/cx:min><cx:mid><cx:percent val="40"\/><\/cx:mid><cx:max><cx:extremeValue\/><\/cx:max><\/cx:valueColorPositions>/);
	assert.match(xml, /<cx:dataLabels><cx:visibility seriesName="0" categoryName="0" value="1"\/><\/cx:dataLabels><cx:dataId val="0"\/><cx:layoutPr><cx:regionLabelLayout val="showAll"\/><cx:geography /);
	assert.match(xml, /<cx:legend pos="b" align="min" overlay="0"\/>/);
	const after = await chartFactsIn(out, cx, parseXml);
	assert.deepEqual(after.look?.map, { labels: "showAll", scale: 3, min: "5", mid: "40%", max: "" });
	assert.deepEqual([after.look?.labels, after.look?.legend, after.look?.colors.map((c) => c.color)], [true, "bottom", ["#d9e1f2", "#cd7179", "#c00000"]]);
	// Drawn as changed: values on the regions, the scale at the bottom.
	const drawn = (await readCharts(out)).find((c) => c.part === cx)!;
	assert.equal((drawn.option!.visualMap as { bottom: number }).bottom, 8);
	assert.deepEqual((drawn.option!.series as { data: { label: { formatter: string } }[] }[])[0]!.data.map((d) => d.label.formatter), ["France\n10", "Germany\n30", "Spain\n20"]);
	// Back to two colours at the ends, no legend, no names.
	const back = await editChart(out, cx, { legend: "none", map: { labels: "none", scale: 2, min: "", mid: "" } }, wb, parseXml, serialize);
	const xml2 = await (await JSZip.loadAsync(back)).file(cx)!.async("string");
	assert.match(xml2, /<cx:valueColorPositions count="2"><cx:min><cx:extremeValue\/><\/cx:min><cx:max><cx:extremeValue\/><\/cx:max><\/cx:valueColorPositions>/);
	assert.doesNotMatch(xml2, /<cx:legend/);
	assert.equal((await chartFactsIn(back, cx, parseXml)).look?.map?.labels, "none");
	// A map with nothing set gets its labels' place and scale made.
	const bare = await withChartEx(await chartKindsBook(fixture("openpyxl-budget.xlsx")), mapChartEx({ cache: mapCache() }).replace(/<cx:layoutPr>.*<\/cx:layoutPr>/, ""));
	const made = await editChart(bare, cx, { colors: ["#ffffff", null, "#000000"], map: { labels: "none", max: "90%" } }, wb, parseXml, serialize);
	const xml3 = await (await JSZip.loadAsync(made)).file(cx)!.async("string");
	assert.ok(inSchemaOrder(seriesKids(xml3), CX_SERIES), seriesKids(xml3).join());
	assert.match(xml3, /<cx:valueColors><cx:minColor><a:srgbClr val="FFFFFF"\/><\/cx:minColor><cx:maxColor><a:srgbClr val="000000"\/><\/cx:maxColor><\/cx:valueColors><cx:valueColorPositions count="2"><cx:min><cx:extremeValue\/><\/cx:min><cx:max><cx:percent val="90"\/><\/cx:max><\/cx:valueColorPositions>/);
	assert.match(xml3, /<cx:dataId val="0"\/><cx:layoutPr><cx:regionLabelLayout val="none"\/><\/cx:layoutPr><\/cx:series>/);
	// Wrong places are refused with a reason.
	for (const [bad, why] of [[{ min: "low" }, /number or a percent/], [{ max: "120%" }, /0% to 100%/]] as const) {
		const e = await editChart(book, cx, { map: bad }, wb, parseXml, serialize).catch((x: Error) => x);
		assert.ok(e instanceof ChartEditError && why.test(e.message), String(e));
	}
	// Only a map has these.
	const notMap = await editChart(await chartKindsBook(fixture("openpyxl-budget.xlsx")), cx, { map: { labels: "none" } }, wb, parseXml, serialize).catch((x: Error) => x);
	assert.ok(notMap instanceof ChartEditError);
});
