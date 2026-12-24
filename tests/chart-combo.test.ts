// Combos and the second axis, stock charts, every kind of trendline, and labels in several levels: made, read back into the
// Edit chart window's terms, and kept when something else changes.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { AnyKind, CHART_KINDS, ChartChange, ChartEditError, SeriesPlace, TRENDS, Trend, chartFactsIn, editChart } from "../src/chart-edit";
import { insertChart } from "../src/chart-insert";
import { odfChart, odsChartChange } from "../src/ods-chart";
import { readCharts } from "../src/chart-read";
import { prepare } from "../src/chart-convert/runtime";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const kids = (el: Element, name?: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
const val = (el: Element | undefined) => el?.getAttribute("val") ?? null;

// The schema's orders (ECMA-376 Part 1, dml-chart.xsd), written out apart from the code.
const LINE_SER = ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "extLst"];
const GROUPS: Record<string, { group: string[]; ser: string[] }> = {
	barChart: { group: ["barDir", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"], ser: ["idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"] },
	lineChart: { group: ["grouping", "varyColors", "ser", "dLbls", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "axId", "extLst"], ser: LINE_SER },
	areaChart: { group: ["grouping", "varyColors", "ser", "dLbls", "dropLines", "axId", "extLst"], ser: ["idx", "order", "tx", "spPr", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "extLst"] },
	stockChart: { group: ["ser", "dLbls", "dropLines", "hiLowLines", "upDownBars", "axId", "extLst"], ser: LINE_SER },
	pieChart: { group: ["varyColors", "ser", "dLbls", "firstSliceAng", "extLst"], ser: ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"] },
	doughnutChart: { group: ["varyColors", "ser", "dLbls", "firstSliceAng", "holeSize", "extLst"], ser: ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"] },
	scatterChart: { group: ["scatterStyle", "varyColors", "ser", "dLbls", "axId", "extLst"], ser: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "smooth", "extLst"] },
};
const AX_HEAD = ["axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt"];
const AXES: Record<string, string[]> = {
	catAx: [...AX_HEAD, "auto", "lblAlgn", "lblOffset", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "extLst"],
	dateAx: [...AX_HEAD, "auto", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit", "extLst"],
	valAx: [...AX_HEAD, "crossBetween", "majorUnit", "minorUnit", "dispUnits", "extLst"],
};
const TRENDLINE = ["name", "spPr", "trendlineType", "order", "period", "forward", "backward", "intercept", "dispRSqr", "dispEq", "trendlineLbl", "extLst"];

function inOrder(el: Element, order: string[]): void {
	let last = -1;
	for (const k of kids(el)) {
		const at = order.indexOf(k.localName);
		assert.ok(at >= 0, `${el.localName}: ${k.localName} isn't allowed`);
		assert.ok(at >= last, `${el.localName}: ${k.localName} is out of order`);
		last = at;
	}
}

/** The chart is shaped as Excel's schema and Excel itself want: parts in order, one plot element for each kind on each
 *  axis, each with a pair of axes that cross each other, and no axis left over. */
function valid(xml: string): Document {
	const doc = parseXml(xml);
	const area = doc.getElementsByTagNameNS("*", "plotArea")[0]!;
	// The plot elements, then the axes, each in any order among themselves.
	const ranks = kids(area).map((k) => rank(k.localName));
	assert.deepEqual(ranks, [...ranks].sort((a, b) => a - b));
	const groups = kids(area).filter((k) => k.localName in GROUPS), axes = kids(area).filter((k) => k.localName in AXES);
	const seen = new Set<string>(), numbers: string[] = [], used = new Set<string>();
	for (const g of groups) {
		inOrder(g, GROUPS[g.localName]!.group);
		for (const s of kids(g, "ser")) {
			inOrder(s, GROUPS[g.localName]!.ser);
			numbers.push(val(kids(s, "idx")[0])!);
			for (const t of kids(s, "trendline")) inOrder(t, TRENDLINE);
		}
		assert.ok(kids(g, "ser").length, "a kind with no series");
		const ids = kids(g, "axId").map((a) => val(a)!);
		const key = `${g.localName} ${ids.join()}`;
		assert.ok(!seen.has(key), `${key} twice`);
		seen.add(key);
		for (const id of ids) used.add(id);
	}
	assert.equal(new Set(numbers).size, numbers.length, "series numbers repeat");
	assert.deepEqual(axes.map((a) => val(kids(a, "axId")[0])).sort(), [...used].sort());
	for (const a of axes) {
		inOrder(a, AXES[a.localName]!);
		const other = axes.find((x) => val(kids(x, "axId")[0]) === val(kids(a, "crossAx")[0]));
		assert.equal(val(kids(other!, "crossAx")[0]), val(kids(a, "axId")[0]));
	}
	return doc;
}
const rank = (n: string) => (n === "layout" ? 0 : n in GROUPS ? 1 : n in AXES ? 2 : ["dTable", "spPr", "extLst"].indexOf(n) + 3);

/** A workbook with one sheet, Data, of these cells. A number in a "date" column takes a date format. */
async function book(rows: (string | number | null)[][], dates = false): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	const styles = await zip.file("xl/styles.xml")!.async("string");
	const at = Number(/<cellXfs count="(\d+)"/.exec(styles)![1]);
	zip.file("xl/styles.xml", styles.replace(/<cellXfs count="\d+"/, `<cellXfs count="${at + 1}"`).replace("</cellXfs>", '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>'));
	const cell = (v: string | number | null, r: number, c: number) => (v === null ? "" : typeof v === "number" ? `<c r="${"ABCDEFGH"[c]}${r + 1}"${dates && c === 0 ? ` s="${at}"` : ""}><v>${v}</v></c>` : `<c r="${"ABCDEFGH"[c]}${r + 1}" t="inlineStr"><is><t>${v}</t></is></c>`);
	zip.file("xl/worksheets/sheet1.xml", sheet.replace(/<sheetData>[\s\S]*<\/sheetData>/, `<sheetData>${rows.map((row, r) => `<row r="${r + 1}">${row.map((v, c) => cell(v, r, c)).join("")}</row>`).join("")}</sheetData>`).replace(/<(mergeCells|conditionalFormatting|dataValidations|autoFilter)[\s\S]*?<\/\1>/g, ""));
	return zip.generateAsync({ type: "uint8array" });
}

/** A chart being changed: its file, and its part wherever it is now. */
class Chart {
	part = "";
	constructor(public bytes: Uint8Array) {}
	static async make(bytes: Uint8Array, range: string, kind: AnyKind): Promise<Chart> {
		const chart = new Chart(bytes);
		const made = await insertChart(bytes, "Budget", range, kind, "", await readWorkbook(bytes, parseXml), parseXml, serialize);
		[chart.bytes, chart.part] = [made.bytes, made.part];
		valid(await chart.xml());
		return chart;
	}
	async xml(): Promise<string> { return (await JSZip.loadAsync(this.bytes)).file(this.part)!.async("string"); }
	async put(change: (xml: string) => string): Promise<void> {
		const zip = await JSZip.loadAsync(this.bytes);
		zip.file(this.part, change(await this.xml()));
		this.bytes = await zip.generateAsync({ type: "uint8array" });
	}
	async edit(change: ChartChange): Promise<this> {
		const was = new Set(Object.keys((await JSZip.loadAsync(this.bytes)).files));
		this.bytes = await editChart(this.bytes, this.part, change, await readWorkbook(this.bytes, parseXml), parseXml, serialize);
		const now = Object.keys((await JSZip.loadAsync(this.bytes)).files);
		if (!now.includes(this.part)) this.part = now.find((n) => /^xl\/charts\/chart(Ex)?\d+\.xml$/.test(n) && !was.has(n))!;
		if (!/chartEx/.test(this.part)) valid(await this.xml());
		return this;
	}
	facts() { return chartFactsIn(this.bytes, this.part, parseXml); }
	async look() { return (await this.facts()).look!; }
	async drawn() { return (await readCharts(this.bytes)).find((c) => c.part === this.part)!; }
	/** Each series as "Name kind axis", in the file's order. */
	async places() { const l = await this.look(); return l.series?.map((p, i) => `${l.colors[i]!.name} ${p.kind}${p.second ? " second" : ""}`); }
}
const refused = (p: Promise<unknown>, why: RegExp) => assert.rejects(p, (e: Error) => e instanceof ChartEditError && why.test(e.message));
const place = (text: string): SeriesPlace => ({ kind: text.split(" ")[0] as SeriesPlace["kind"], second: text.endsWith("second") });

const SALES = [["Month", "Rent", "Food", "Share"], ["Jan", 100, 40, 0.4], ["Feb", 110, 45, 0.41], ["Mar", 120, 42, 0.35], ["Apr", 115, 50, 0.43]];
const sales = () => book(SALES);

test("a new combo: columns, with the last series a line on a second axis, as Excel writes it", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "combo");
	const doc = valid(await chart.xml());
	const area = doc.getElementsByTagNameNS("*", "plotArea")[0]!;
	assert.deepEqual(kids(area).map((k) => k.localName), ["layout", "barChart", "lineChart", "catAx", "valAx", "valAx", "catAx"]);
	const [, , , , , value, cat] = kids(area) as Element[];
	const one = (el: Element | undefined, name: string) => val(kids(el!, name)[0]);
	assert.deepEqual([one(value, "axPos"), one(value, "crosses"), one(value, "delete"), kids(value!, "majorGridlines").length], ["r", "max", "0", 0]);
	assert.deepEqual([one(cat, "delete"), one(cat, "crossAx")], ["1", one(value, "axId")]);
	assert.deepEqual(kids(kids(area, "lineChart")[0]!, "ser").map((s) => [one(s, "idx"), one(s, "order")]), [["2", "2"]]);
	// Read back for the window.
	const facts = await chart.facts();
	assert.deepEqual([facts.kind, facts.mixed, facts.data], [null, "combo", "Budget!A1:D5"]);
	assert.deepEqual(await chart.places(), ["Rent column", "Food column", "Share line second"]);
	assert.deepEqual(facts.look!.axes2, { min: "", max: "", valTitle: "" });
	// Drawn with the line on its own axis, at the right.
	const { option } = await chart.drawn();
	assert.deepEqual((option!.series as { type: string; yAxisIndex: number }[]).map((s) => [s.type, s.yAxisIndex]), [["bar", 0], ["bar", 0], ["line", 1]]);
	assert.equal((option!.yAxis as { position?: string }[])[1]!.position, "right");
	// One column of numbers can't be two kinds.
	await refused(Chart.make(await sales(), "Budget!A1:B5", "combo"), /two or more columns/);
});

test("each series takes any kind on either axis, and comes back, keeping its number, order, colour and labels", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "column");
	await chart.edit({ colors: ["#112233", "#445566", "#778899"], labels: true });
	const colours = async () => Object.fromEntries((await chart.look()).colors.map((c) => [c.name, c.color]));
	const kept = await colours();
	// The order the window lists them in is the file's, which the kinds change: areas, columns, lines, then the second axis's.
	const set = async (to: Record<string, string>) => chart.edit({ series: (await chart.look()).colors.map((c) => place(to[c.name]!)) });
	for (const [to, listed, tags] of [
		[{ Rent: "line", Food: "column", Share: "area" }, ["Share area", "Food column", "Rent line"], "areaChart,barChart,lineChart"],
		[{ Rent: "column second", Food: "column", Share: "line second" }, ["Food column", "Rent column second", "Share line second"], "barChart,barChart,lineChart"],
		[{ Rent: "line", Food: "line second", Share: "line" }, ["Rent line", "Share line", "Food line second"], "lineChart,lineChart"],
		[{ Rent: "column", Food: "column", Share: "column" }, ["Rent column", "Food column", "Share column"], "barChart"],
	] as const) {
		await set(to);
		assert.deepEqual(await chart.places(), listed);
		const doc = parseXml(await chart.xml());
		assert.equal(kids(doc.getElementsByTagNameNS("*", "plotArea")[0]!).map((k) => k.localName).filter((n) => n.endsWith("Chart")).join(), tags);
		assert.equal(doc.getElementsByTagNameNS("*", "valAx").length, listed.some((l) => l.endsWith("second")) ? 2 : 1);
		assert.deepEqual(await colours(), kept);
		assert.equal((await chart.look()).labels, true);
		const orders = Object.fromEntries(Array.from(doc.getElementsByTagNameNS("*", "ser")).map((s) => [val(kids(s, "order")[0]), s.getElementsByTagNameNS("*", "v")[0]!.textContent]));
		assert.deepEqual(orders, { 0: "Rent", 1: "Food", 2: "Share" });
		assert.ok((await chart.drawn()).option);
		assert.equal((await chart.facts()).data, "Budget!A1:D5");
	}
	assert.equal((await chart.facts()).kind, "column");
	// The columns stand between the gridlines whatever they came from.
	assert.match(await chart.xml(), /<c:crossBetween val="between"\/>/);
	// What can't be: every series on the second axis, too few, or together with another kind or data.
	const all = (p: string) => [place(p), place(p), place(p)];
	await refused(chart.edit({ series: all("line second") }), /at least one series on the main axis/);
	await refused(chart.edit({ series: [place("line")] }), /changed since/);
	await refused(chart.edit({ series: all("line"), kind: "area" }), /first/);
	await refused(chart.edit({ series: all("line"), data: "Budget!A1:C5" }), /first/);
	const bar = await Chart.make(await sales(), "Budget!A1:D5", "bar");
	assert.equal((await bar.look()).series, undefined);
	await refused(bar.edit({ series: all("line") }), /column, line or area/);
});

test("a combo keeps its kinds and axes when its look, title or data change", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "combo");
	const made = ["Rent column", "Food column", "Share line second"];
	await chart.edit({ title: "Costs", legend: "top", labels: true, colors: [null, null, "#aa0000"], axes: { min: "0", max: "200", valTitle: "Amount", catTitle: "Month" }, axes2: { min: "0", max: "1", valTitle: "Share of all" }, trendline: true });
	assert.deepEqual(await chart.places(), made);
	let look = await chart.look();
	assert.deepEqual(look.axes, { min: "0", max: "200", catTitle: "Month", valTitle: "Amount" });
	assert.deepEqual(look.axes2, { min: "0", max: "1", valTitle: "Share of all" });
	assert.deepEqual([look.labels, look.legend, look.trendline, look.colors[2]!.color], [true, "top", true, "#aa0000"]);
	const y = (await chart.drawn()).option!.yAxis as { min: number; max: number; name: string }[];
	assert.deepEqual(y.map((a) => [a.min, a.max, a.name]), [[0, 200, "Amount"], [0, 1, "Share of all"]]);
	// Fewer rows; a column out of the middle; back again; other cells altogether.
	await chart.edit({ data: "Budget!A1:D3" });
	assert.deepEqual(await chart.places(), made);
	look = await chart.look();
	assert.deepEqual([look.axes2, look.colors[2]!.color], [{ min: "0", max: "1", valTitle: "Share of all" }, "#aa0000"]);
	chart.bytes = await applyEdits(chart.bytes, SALES.flatMap((row, i) => row.map((value, j) => ({ sheet: "Budget", ref: `${"MNOP"[j]}${i + 21}`, value }))), parseXml, serialize);
	await chart.edit({ data: "Budget!M21:P25" });
	assert.deepEqual(await chart.places(), made);
	assert.equal((await chart.facts()).data, "Budget!M21:P25");
	// Without the line's column, the second axis goes and it's a column chart again.
	await chart.edit({ data: "Budget!M21:O25" });
	assert.deepEqual([(await chart.facts()).kind, (await chart.look()).axes2], ["column", undefined]);
	await refused(chart.edit({ axes2: { max: "3" } }), /no second axis/);
});

test("when only the second axis's series are left, its axes become the main ones", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:C5", "column");
	await chart.edit({ series: [place("column second"), place("line")] });
	assert.deepEqual(await chart.places(), ["Food line", "Rent column second"]);
	await chart.edit({ data: "Budget!A1:B5" });
	const xml = await chart.xml();
	assert.equal((await chart.facts()).kind, "column");
	assert.match(xml, /<c:valAx>.*<c:axPos val="l"\/><c:majorGridlines\/>.*<c:crosses val="autoZero"\/>/);
	assert.doesNotMatch(xml, /<c:delete val="1"\/>/);
});

test("the legend's hidden entries follow their series when the kinds change", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "column");
	await chart.put((x) => x.replace('<c:legendPos val="b"/>', '<c:legendPos val="b"/><c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>'));
	// Rent, first and hidden, is a line now, so it's listed last.
	await chart.edit({ series: [place("line"), place("column"), place("column")] });
	assert.deepEqual(await chart.places(), ["Food column", "Share column", "Rent line"]);
	assert.match(await chart.xml(), /<c:legendEntry><c:idx val="2"\/>/);
});

test("a stacked chart's series can be a line on the second axis; the rest stay stacked", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "column");
	await chart.edit({ stacking: "stacked" });
	await chart.edit({ series: [place("column"), place("column"), place("line second")] });
	const xml = await chart.xml();
	assert.match(xml, /<c:barChart><c:barDir val="col"\/><c:grouping val="stacked"\/>/);
	assert.match(xml, /<c:lineChart><c:grouping val="standard"\/>/);
	assert.equal((await chart.look()).trendline, false, "the line can have one");
	await chart.edit({ trendline: true });
	assert.equal((await chart.xml()).match(/<c:trendline>/g)!.length, 1);
	// A combo made elsewhere with one shared set of categories (openpyxl) is read and changed too.
	const shared = await Chart.make(await sales(), "Budget!A1:D5", "combo");
	await shared.put((x) => {
		const ids = [...x.matchAll(/<c:axId val="(\d+)"\/><c:scaling>/g)].map((m) => m[1]!);
		const [cat, , , cat2] = ids;
		return x.replace(/<c:catAx>(?:(?!<c:catAx>).)*<c:delete val="1"\/>.*?<\/c:catAx>/, "").replaceAll(`<c:axId val="${cat2}"/>`, `<c:axId val="${cat}"/>`).replaceAll(`<c:crossAx val="${cat2}"/>`, `<c:crossAx val="${cat}"/>`);
	});
	assert.deepEqual(await shared.places(), ["Rent column", "Food column", "Share line second"]);
	assert.equal((await shared.look()).axes2?.valTitle, "");
});

const PRICES = [["Date", "Open", "High", "Low", "Close"], [46023, 20, 25, 18, 24], [46024, 24, 27, 22, 23], [46027, 23, 26, 20, 25], [46028, 25, 31, 24, 30]];
const prices = () => book(PRICES, true);

test("stock charts: high-low-close and open-high-low-close, as Excel makes them", async () => {
	const ohlc = await Chart.make(await prices(), "Budget!A1:E5", "stockOhlc");
	let xml = await ohlc.xml();
	assert.match(xml, /<\/c:ser><c:hiLowLines>.*<\/c:hiLowLines><c:upDownBars><c:gapWidth val="150"\/><c:upBars>.*<\/c:upBars><c:downBars>.*<\/c:downBars><\/c:upDownBars><c:axId/);
	assert.equal(xml.match(/<a:ln w="28575" cap="rnd"><a:noFill\/>/g)!.length, 4);
	// Dates run along a date axis, in the cells' own format.
	assert.match(xml, /<c:dateAx>.*<c:numFmt formatCode="[^"]*[ymd][^"]*" sourceLinked="1"\/>.*<c:baseTimeUnit val="days"\/><\/c:dateAx>/);
	assert.match(xml, /<c:cat><c:numRef><c:f>Budget!\$A\$2:\$A\$5<\/c:f>/);
	const facts = await ohlc.facts();
	assert.deepEqual([facts.kind, facts.mixed, facts.current, facts.data], [null, "stockOhlc", "Stock", "Budget!A1:E5"]);
	assert.ok(facts.look!.colors.every((c) => c.unseen), "no colours to pick for lines that aren't drawn");
	const drawn = (await ohlc.drawn()).option!.series as { "x-renderItem"?: string; data: unknown[] }[];
	assert.deepEqual(drawn.map((s) => s["x-renderItem"]).filter(Boolean), ["errorBar", "upDown"]);
	assert.deepEqual(drawn.find((s) => s["x-renderItem"] === "upDown")!.data.map((d) => (d as unknown[]).slice(1)), [[20, 24], [24, 23], [23, 25], [25, 30]]);

	// High-low-close: the close is a dot.
	const hlc = await Chart.make(await book(PRICES.map((r) => [r[0]!, ...r.slice(2)]), true), "Budget!A1:D5", "stockHlc");
	xml = await hlc.xml();
	assert.doesNotMatch(xml, /upDownBars/);
	assert.deepEqual([...xml.matchAll(/<c:symbol val="(\w+)"\/>/g)].map((m) => m[1]), ["none", "none", "dot"]);
	assert.equal((await hlc.facts()).mixed, "stockHlc");

	// The wrong number of columns is refused, and says what's wanted.
	await refused(Chart.make(await prices(), "Budget!A1:D5", "stockOhlc"), /open-high-low-close chart takes 4 columns.*have 3/);
	await refused(Chart.make(await prices(), "Budget!A1:E5", "stockHlc"), /high-low-close chart takes 3 columns.*have 4/);
	await refused(ohlc.edit({ data: "Budget!A1:D5" }), /4 columns of prices/);
	// Two days of prices are wider than long, but still a column each.
	const short = await Chart.make(await prices(), "Budget!A1:E3", "stockOhlc");
	assert.deepEqual((await short.look()).colors.map((c) => c.name), ["Open", "High", "Low", "Close"]);
	const turned = await Chart.make(await prices(), "Budget!A1:E3", "column");
	await turned.edit({ kind: "stockOhlc" });
	assert.deepEqual((await turned.look()).colors.map((c) => c.name), ["Open", "High", "Low", "Close"]);
	// One kind of stock chart from the other, with its own cells.
	await turned.edit({ kind: "stockHlc", data: "Budget!C1:E5" });
	assert.deepEqual([(await turned.facts()).mixed, (await turned.look()).colors.length], ["stockHlc", 3]);
	// Words for days have no date axis.
	const words = await Chart.make(await book([["Day", "High", "Low", "Close"], ["Mon", 3, 1, 2], ["Tue", 4, 2, 3]]), "Budget!A1:D3", "stockHlc");
	assert.match(await words.xml(), /<c:catAx>/);
});

test("a stock chart keeps its lines and bars when something else changes, and becomes other kinds and back", async () => {
	const chart = await Chart.make(await prices(), "Budget!A1:E5", "stockOhlc");
	await chart.edit({ title: "Price", legend: "none", axes: { min: "10", valTitle: "Dollars" } });
	await chart.edit({ data: "Budget!A1:E4" });
	assert.equal((await chart.facts()).mixed, "stockOhlc");
	assert.match(await chart.xml(), /<c:hiLowLines><c:spPr>.*<c:upDownBars><c:gapWidth/);
	assert.deepEqual([(await chart.facts()).title, (await chart.look()).axes], ["Price", { min: "10", max: "", catTitle: "", valTitle: "Dollars" }]);
	// As lines, they show again.
	await chart.edit({ kind: "line" });
	assert.equal((await chart.facts()).kind, "line");
	assert.doesNotMatch(await chart.xml(), /noFill|hiLowLines|upDownBars/);
	await chart.edit({ kind: "stockOhlc" });
	assert.equal((await chart.facts()).mixed, "stockOhlc");
	await chart.edit({ kind: "stockHlc", data: "Budget!B1:E5" }).then(() => assert.fail(), (e: Error) => assert.match(e.message, /takes 3 columns/));
	await chart.edit({ kind: "column" });
	assert.equal((await chart.facts()).title, "Price");
	// Trendlines and separate kinds aren't a stock chart's.
	const again = await Chart.make(await prices(), "Budget!A1:E5", "stockOhlc");
	await refused(again.edit({ trendline: { type: "linear" } }), /aren't stacked/);
	await refused(again.edit({ series: [place("line")] }), /column, line or area/);
	assert.deepEqual([(await again.look()).trendline, (await again.look()).series], [undefined, undefined]);
});

test("every kind changes to a combo and a stock chart and back, keeping its cells", async () => {
	const start = await prices();
	const kinds: AnyKind[] = [...CHART_KINDS.map((k) => k.kind), "scatter", "combo", "stockOhlc"];
	for (const a of kinds) for (const b of ["combo", "stockOhlc", "bar", "pie"] as const) {
		const chart = await Chart.make(start, "Budget!A1:E5", a);
		if (a !== b) await chart.edit({ kind: b });
		const facts = await chart.facts();
		assert.equal(facts.kind ?? facts.mixed, b, `${a} to ${b}`);
		assert.equal(facts.data, "Budget!A1:E5", `${a} to ${b}`);
		assert.ok((await chart.drawn()).option, `${a} to ${b}`);
	}
	// One of the newer kinds, made again.
	const box = await Chart.make(start, "Budget!B1:E5", "boxWhisker");
	await box.edit({ kind: "combo" });
	assert.equal((await box.facts()).mixed, "combo");
	await refused(box.edit({ kind: "scatter", series: [place("line")] }), /first/);
});

test("trendlines: every kind Excel has, read back, drawn, changed and taken off", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:C5", "column");
	assert.deepEqual([(await chart.look()).trendline, (await chart.look()).trend], [false, undefined]);
	const extra: Record<string, [Partial<Trend>, string]> = { poly: [{ order: 3 }, '<c:order val="3"/>'], movingAvg: [{ period: 3 }, '<c:period val="3"/>'] };
	for (const { type } of TRENDS) {
		const [more, xml] = extra[type] ?? [{}, ""];
		await chart.edit({ trendline: { type, ...more } });
		assert.equal((await chart.xml()).split(`<c:trendlineType val="${type}"/>${xml}<c:dispRSqr val="0"/>`).length, 3, type);
		assert.deepEqual((await chart.look()).trend, { type, ...more });
		const drawn = await chart.drawn();
		assert.equal((drawn.option!.series as unknown[]).length, 4, `${type} is drawn`);
		assert.deepEqual(drawn.warnings, []);
	}
	// Changing anything else keeps them, in a combo too.
	await chart.edit({ trendline: { type: "poly", order: 4 } });
	await chart.edit({ title: "T", kind: "line", labels: true });
	await chart.edit({ data: "Budget!A1:C4" });
	await chart.edit({ kind: "area" });
	await chart.edit({ kind: "combo" });
	assert.deepEqual((await chart.look()).trend, { type: "poly", order: 4 });
	await chart.edit({ trendline: false });
	assert.doesNotMatch(await chart.xml(), /trendline/);
	// Scatter charts too.
	const xy = await Chart.make(await sales(), "Budget!B1:C5", "scatter");
	await xy.edit({ trendline: { type: "power" } });
	assert.deepEqual((await xy.look()).trend, { type: "power" });
	assert.equal(((await xy.drawn()).option!.series as unknown[]).length, 2);
});

test("trendlines: what Excel can't draw is refused with a reason, and nothing changes", async () => {
	const chart = await Chart.make(await book([["M", "Up", "Loss"], ["a", 1, 5], ["b", 2, -1], ["c", 4, 3]]), "Budget!A1:C4", "line");
	const before = await chart.xml();
	await refused(chart.edit({ trendline: { type: "exp" } }), /an exponential trendline through Loss.*zero or less/);
	await refused(chart.edit({ trendline: { type: "power" } }), /a power trendline through Loss/);
	for (const order of [1, 7, 2.5, NaN]) await refused(chart.edit({ trendline: { type: "poly", order } }), /from 2 to 6/);
	for (const period of [1, NaN]) await refused(chart.edit({ trendline: { type: "movingAvg", period } }), /from 2 to 255/);
	await refused(chart.edit({ trendline: { type: "movingAvg", period: 3 } }), /it has 3, and the period must be less/);
	assert.equal(await chart.xml(), before);
	await chart.edit({ trendline: { type: "log" } });
	// X values of zero have no logarithm.
	const xy = await Chart.make(await book([["X", "Y"], [0, 3], [1, 5], [2, 6]]), "Budget!A1:B4", "scatter");
	await refused(xy.edit({ trendline: { type: "log" } }), /X values of zero/);
	const pie = await Chart.make(await sales(), "Budget!A1:B5", "pie");
	await refused(pie.edit({ trendline: true }), /aren't stacked/);
});

test("trendlines that differ are left as they are until one is picked, and keep their look and name", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:C5", "column");
	const tl = '<c:trendline><c:name>Trend A</c:name><c:spPr><a:ln w="38100"/></c:spPr><c:trendlineType val="linear"/><c:forward val="1"/><c:intercept val="0"/><c:dispRSqr val="1"/><c:dispEq val="1"/><c:trendlineLbl><c:tx><c:rich><a:bodyPr/><a:p/></c:rich></c:tx><c:numFmt formatCode="0.0" sourceLinked="0"/></c:trendlineLbl></c:trendline>';
	await chart.put((x) => x.replace("<c:cat>", `${tl}<c:cat>`));
	assert.deepEqual([(await chart.look()).trendline, (await chart.look()).trend], [false, "mixed"]);
	await chart.edit({ title: "Same" });
	assert.ok((await chart.xml()).includes(tl));
	await chart.edit({ trendline: { type: "log" } });
	let xml = await chart.xml();
	assert.match(xml, /<c:trendline><c:name>Trend A<\/c:name><c:spPr><a:ln w="38100"\/><\/c:spPr><c:trendlineType val="log"\/><c:forward val="1"\/><c:dispRSqr val="1"\/><c:dispEq val="1"\/><c:trendlineLbl><c:numFmt/);
	assert.deepEqual((await chart.look()).trend, { type: "log" });
	await chart.edit({ trendline: { type: "movingAvg", period: 2 } });
	xml = await chart.xml();
	assert.match(xml, /<c:trendlineType val="movingAvg"\/><c:period val="2"\/><c:dispRSqr val="0"\/><c:dispEq val="0"\/><\/c:trendline>/);
});

const LEVELS = [[null, null, "Rent", "Food"], ["East", "Q1", 10, 4], [null, "Q2", 12, 5], [null, "Q3", 9, 7], ["West", "Q1", 14, 3], [null, "Q2", 11, 6]];

test("two columns of labels: a level each, as Excel keeps them, read back and drawn in rows", async () => {
	const chart = await Chart.make(await book(LEVELS), "Budget!A1:D6", "column");
	const xml = await chart.xml();
	const pt = (i: number, t: string) => `<c:pt idx="${i}"><c:v>${t}</c:v></c:pt>`;
	assert.ok(xml.includes(`<c:cat><c:multiLvlStrRef><c:f>Budget!$A$2:$B$6</c:f><c:multiLvlStrCache><c:ptCount val="5"/><c:lvl>${["Q1", "Q2", "Q3", "Q1", "Q2"].map((t, i) => pt(i, t)).join("")}</c:lvl><c:lvl>${pt(0, "East")}${pt(3, "West")}</c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`), xml);
	assert.equal((await chart.facts()).data, "Budget!A1:D6");
	type Axis = { data?: string[]; type: string; offset?: number; axisLabel: { formatter?: (v: unknown, i: number) => string; customValues?: number[] }; axisTick: { customValues?: number[] } };
	const axes = async () => prepare((await chart.drawn()).option).xAxis as Axis[];
	let [main, outer] = await axes();
	assert.deepEqual(main!.data, ["East Q1", "East Q2", "East Q3", "West Q1", "West Q2"]);
	assert.deepEqual(main!.data!.map((v, i) => main!.axisLabel.formatter!(v, i)), ["Q1", "Q2", "Q3", "Q1", "Q2"]);
	assert.deepEqual(outer!.axisTick.customValues, [0, 3, 5]);
	assert.deepEqual(outer!.axisLabel.customValues!.map((v) => outer!.axisLabel.formatter!(v, 0)), ["East", "West"]);
	// A label that changes in its cell shows, though the chart's own copy is older.
	chart.bytes = await applyEdits(chart.bytes, [{ sheet: "Budget", ref: "A5", value: "North" }], parseXml, serialize);
	[main, outer] = await axes();
	assert.equal(main!.data![4], "North Q2");
	// The levels stay through other kinds, a combo and new cells; a pie names its slices with both.
	await chart.edit({ kind: "combo" });
	await chart.edit({ data: "Budget!A1:D5" });
	assert.equal((await chart.facts()).data, "Budget!A1:D5");
	assert.equal((await chart.xml()).match(/<c:multiLvlStrRef>/g)!.length, 2);
	await chart.edit({ kind: "pie", data: "Budget!A1:C6" });
	assert.deepEqual((await chart.look()).colors.map((c) => c.name), ["East Q1", "East Q2", "East Q3", "North Q1", "North Q2"]);
	// Sideways bars hang them at the left.
	const bar = await Chart.make(await book(LEVELS), "Budget!A1:D6", "bar");
	assert.equal(((await bar.drawn()).option!.yAxis as { position?: string }[])[1]!.position, "left");
});

test("levels of numbers stay levels, and labels across the top work the same way", async () => {
	// Years beside months, both numbers: labels because the corner's empty, and the chart had them so.
	const rows = [[null, null, "Rent"], ["2025", "Nov", 10], [null, "Dec", 12], ["2026", "Jan", 9], [null, "Feb", 8]];
	const chart = await Chart.make(await book(rows), "Budget!A1:C5", "line");
	chart.bytes = await applyEdits(chart.bytes, ["B2", "B3", "B4", "B5"].map((ref, i) => ({ sheet: "Budget", ref, value: [11, 12, 1, 2][i]! })), parseXml, serialize);
	await chart.edit({ data: "Budget!A1:C4" });
	assert.match(await chart.xml(), /<c:cat><c:multiLvlStrRef><c:f>Budget!\$A\$2:\$B\$4</);
	assert.equal((await chart.look()).colors.length, 1);
	const across = await Chart.make(await book([[null, "East", null, "West", null, null], [null, "Q1", "Q2", "Q1", "Q2", "Q3"], ["Rent", 1, 2, 3, 4, 5], ["Food", 5, 4, 3, 2, 1]]), "Budget!A1:F4", "column");
	assert.match(await across.xml(), /<c:multiLvlStrRef><c:f>Budget!\$B\$1:\$F\$2</);
	assert.equal((await across.facts()).data, "Budget!A1:F4");
	assert.deepEqual(((await across.drawn()).option!.xAxis as { data: string[] }[])[0]!.data, ["East Q1", "East Q2", "West Q1", "West Q2", "West Q3"]);
});

test(".ods files: the new kinds are refused rather than written wrongly, and two columns of labels go as they are", async () => {
	const names = new Map([["budget", "Budget"]]);
	const save = async (c: Chart) => odfChart(await c.xml(), names, { width: 10, height: 6 }, parseXml);
	const column = await (await Chart.make(await sales(), "Budget!A1:D5", "column")).xml();
	for (const kind of ["combo", "stockHlc"] as const) {
		const made = await Chart.make(await sales(), "Budget!A1:D5", kind), xml = await made.xml();
		await assert.rejects(save(made), /column, bar, line, area, pie and doughnut charts/);
		// Nor can a chart the file has become one; one it has already keeps all but its title.
		assert.throws(() => odsChartChange(column, xml, names, parseXml), /column, bar, line, area, pie and doughnut charts/);
		assert.deepEqual(odsChartChange(xml, xml.replace('<c:autoTitleDeleted val="1"/>', '<c:title><c:tx><c:rich><a:p><a:r><a:t>New</a:t></a:r></a:p></c:rich></c:tx></c:title>'), names, parseXml), { title: "New" });
	}
	const levels = await save(await Chart.make(await book(LEVELS), "Budget!A1:D6", "column"));
	assert.match(levels.content, /<chart:categories table:cell-range-address="Budget\.\$A\$2:\.\$B\$6"\/>/);
});

test("areas are drawn behind columns and lines, and labels show without markers", async () => {
	const drawn = async (kind: AnyKind, ...changes: ChartChange[]) => {
		const chart = await Chart.make(await sales(), "Budget!A1:D5", kind);
		for (const c of changes) await chart.edit(c);
		return (await chart.drawn()).option!.series as { type: string; z?: number; symbol?: string; showSymbol?: boolean; label?: { show?: boolean }; areaStyle?: object }[];
	};
	for (const stacking of ["clustered", "stacked"] as const) assert.deepEqual((await drawn("area", { stacking })).map((s) => s.z), [1, 1, 1]);
	const combo = await drawn("column", { series: ["area", "column", "line"].map(place) }, { labels: true });
	assert.deepEqual(combo.map((s) => [s.type, !!s.areaStyle, s.z ?? 2]), [["line", true, 1], ["bar", false, 2], ["line", false, 2]]);
	// One on the second axis is in front, as in Excel.
	assert.deepEqual((await drawn("column", { series: ["column", "column", "area second"].map(place) })).map((s) => s.z ?? 2), [2, 2, 2]);
	for (const s of [...combo.filter((x) => x.type === "line"), ...await drawn("line", { labels: true })]) assert.deepEqual([s.label?.show, s.showSymbol, s.symbol], [true, true, "circle"]);
	assert.ok((await drawn("line")).every((s) => s.symbol === "none"), "no points without labels");
});

test("unnamed series keep their numbers when their kinds change", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "column");
	await chart.put((xml) => xml.replace(/<c:tx>.*?<\/c:tx>/gs, ""));
	assert.deepEqual(await chart.places(), ["Series 1 column", "Series 2 column", "Series 3 column"]);
	await chart.edit({ series: ["line", "column", "column"].map(place) });
	assert.deepEqual((await chart.places())!.sort(), ["Series 1 line", "Series 2 column", "Series 3 column"]);
	assert.notEqual((await chart.places())![0], "Series 1 line", "the file's order changed");
});

test("a combined chart whose cells aren't one block is still known as one", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:D5", "combo");
	const { mixed } = await chart.facts();
	assert.equal(mixed, "combo");
	await chart.put((xml) => xml.replace(/\$D\$2:\$D\$5/, "$D$3:$D$5"));
	const loose = await chart.facts();
	assert.deepEqual([loose.loose, loose.mixed], [true, "combo"]);
});

test("a chart made a newer kind lists the type of its links", async () => {
	const chart = await Chart.make(await sales(), "Budget!A1:B5", "column"), ct = "[Content_Types].xml";
	const zip = await JSZip.loadAsync(chart.bytes);
	zip.file(ct, (await zip.file(ct)!.async("string")).replace(/<Default [^>]*Extension="rels"[^>]*\/>/, ""));
	chart.bytes = await zip.generateAsync({ type: "uint8array" });
	await chart.edit({ kind: "waterfall" });
	assert.equal((await (await JSZip.loadAsync(chart.bytes)).file(ct)!.async("string")).match(/Extension="rels"/g)?.length, 1);
});
