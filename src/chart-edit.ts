// Changes an Excel chart's title, kind, data and look, in the chart's own part of the file. Everything else in the chart
// (its fonts, number formats, other settings) is kept, so the file opens in Excel as the same chart with those changes.
// Kinds change only between Excel's flat column, bar, line, area, pie and doughnut charts, with one kind per chart;
// data changes only for those too. The look (series colours, data labels, legend, axis limits and titles) changes for
// any of Excel's classic charts, and for the newer kinds (a treemap's or sunburst's shapes take colours of their own).
// A map's look changes (its legend, labels and colour scale), but not its cells: Excel finds its places with Bing.
// The title of any chart can change.
import JSZip from "jszip";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { indexToCol, parseTarget } from "./xlsx";
import { isDateFormat } from "./format";
import type { CellValue, Workbook } from "./xlsx";
import { newerKindOf, remakeChart } from "./chart-kind";
import { fromStrict, isStrict, transitionally } from "./strict";

const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const CX = "http://schemas.microsoft.com/office/drawing/2014/chartex";

export type ChartKind = "column" | "bar" | "line" | "area" | "pie" | "doughnut";
/** Excel's newer kinds (Excel 2016's chartex charts). */
export type NewerKind = "waterfall" | "funnel" | "histogram" | "pareto" | "boxWhisker" | "treemap" | "sunburst";
/** A scatter chart, made and changed with its X values in its first column (or the labels down the side). */
export type AnyKind = ChartKind | "scatter" | NewerKind;
export const SCATTER = { kind: "scatter" as const, label: "Scatter" };

/** Column, bar, line and area charts side by side (or over each other for lines and areas), stacked, or stacked to 100%. */
export type Stacking = "clustered" | "stacked" | "percentStacked";
export const STACKINGS: { stacking: Stacking; label: string }[] = [
	{ stacking: "clustered", label: "Side by side" },
	{ stacking: "stacked", label: "Stacked" },
	{ stacking: "percentStacked", label: "Stacked to 100%" },
];
export const NEWER_KINDS_LIST: { kind: NewerKind; label: string }[] = [
	{ kind: "waterfall", label: "Waterfall" },
	{ kind: "funnel", label: "Funnel" },
	{ kind: "histogram", label: "Histogram" },
	{ kind: "pareto", label: "Pareto" },
	{ kind: "boxWhisker", label: "Box and whisker" },
	{ kind: "treemap", label: "Treemap" },
	{ kind: "sunburst", label: "Sunburst" },
];
export const isNewerKind = (k: string | null | undefined): k is NewerKind => NEWER_KINDS_LIST.some((x) => x.kind === k);
export const CHART_KINDS: { kind: ChartKind; label: string }[] = [
	{ kind: "column", label: "Column" },
	{ kind: "bar", label: "Bar" },
	{ kind: "line", label: "Line" },
	{ kind: "area", label: "Area" },
	{ kind: "pie", label: "Pie" },
	{ kind: "doughnut", label: "Doughnut" },
];

export type LegendPlace = "right" | "bottom" | "top" | "left" | "none";
export const LEGEND_PLACES: { place: LegendPlace; label: string }[] = [
	{ place: "right", label: "Right" },
	{ place: "bottom", label: "Bottom" },
	{ place: "top", label: "Top" },
	{ place: "left", label: "Left" },
	{ place: "none", label: "None" },
];

/** How a map names its regions: not at all, where they fit, or all of them. */
export type MapLabels = "none" | "bestFitOnly" | "showAll";
export const MAP_LABELS: { labels: MapLabels; label: string }[] = [
	{ labels: "none", label: "None" },
	{ labels: "bestFitOnly", label: "Best fit only" },
	{ labels: "showAll", label: "Show all" },
];

/** A map's region names and colour scale. The colours themselves are the look's `colors`: lowest, midpoint, highest. */
export interface MapLook {
	labels: MapLabels;
	/** Two colours, or three with a midpoint. */
	scale: 2 | 3;
	/** Where the lowest, middle and highest colours sit: "" for the lowest or highest value (the middle: halfway),
	 *  a number, or a percent like "25%". */
	min: string;
	mid: string;
	max: string;
}

export interface AxisChange {
	/** The value axis's lowest and highest values; "" for automatic. */
	min?: string;
	max?: string;
	/** The axes' titles; "" for none. */
	catTitle?: string;
	valTitle?: string;
}

export interface ChartChange {
	/** The new title; "" for none. Left as it is when not given. */
	title?: string;
	kind?: AnyKind;
	/** The cells to chart, as "Budget!A1:C4": series down the columns or along the rows, as Excel picks them. */
	data?: string;
	/** A colour ("#rrggbb") for each series, or each slice of a pie; null leaves one as it is. */
	colors?: (string | null)[];
	/** Values shown on the points, or not. */
	labels?: boolean;
	legend?: LegendPlace;
	axes?: AxisChange;
	/** A map's region names and colour scale. */
	map?: Partial<MapLook>;
	/** A column, bar, line or area chart's stacking. */
	stacking?: Stacking;
	/** A straight trendline on every series (column, bar, line and scatter charts not stacked), or none. */
	trendline?: boolean;
}

/** A chart's look, as it is in the file. */
export interface ChartLook {
	/** Each series (or each slice, for a pie) and its colour: "#rrggbb" as the file sets it, or "" for Excel's own.
	 *  `auto`: the colour drawn when the file sets none, where it's known. */
	colors: { name: string; color: string; auto?: string }[];
	/** Whether `colors` are a pie's slices. */
	slices: boolean;
	/** Whether `colors` are a treemap's or sunburst's shapes, each branch before the shapes inside it. */
	shapes?: boolean;
	/** A map's region names and colour scale (its `colors` are the scale's). */
	map?: MapLook;
	labels: boolean;
	legend: LegendPlace;
	/** null for a chart without axes (a pie). */
	axes: { min: string; max: string; catTitle: string; valTitle: string } | null;
	/** A column, bar, line or area chart's stacking. */
	stacking?: Stacking;
	/** Whether every series has a straight trendline; undefined where a chart can't have one. */
	trendline?: boolean;
}

/** What can be changed about a chart, as it is in the file. */
export interface ChartFacts {
	title: string;
	/** null when it isn't one of the kinds Ingot lists (a combined, 3-D or scatter chart, a map…). */
	kind: AnyKind | null;
	/** What it is, when it isn't one of the kinds listed (Scatter, 3-D column, Combined…): its cells can change, and its
	 *  kind by making it again as one of those. */
	current?: string;
	/** The cells it charts, when they form one block; "" when they don't. */
	data: string;
	/** Why the kind and data can't be changed, when they can't. */
	why?: string;
	/** Only the classic kinds are offered (an .ods file has no form for the newer ones). */
	classicOnly?: boolean;
	/** null for a chart whose look Ingot doesn't change. */
	look: ChartLook | null;
	/** A newer kind of chart (treemap, waterfall…) whose cells can change, though its kind can't. */
	dataOnly?: boolean;
	/** Of its look, only the legend can change (an .ods file's chart, whose look stays LibreOffice's). */
	legendOnly?: boolean;
}

export class ChartEditError extends Error {}

const kids = (el: Element, ns?: string, name?: string): Element[] =>
	Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!ns || (n as Element).namespaceURI === ns) && (!name || (n as Element).localName === name));
const kid = (el: Element | undefined | null, ns: string, name: string): Element | undefined => (el ? kids(el, ns, name)[0] : undefined);
const val = (el: Element | undefined | null): string | null => el?.getAttribute("val") ?? null;

/** A new element in a namespace, under the prefix the part already uses for it. */
function make(doc: Document, ns: string, name: string, attrs: Record<string, string> = {}, ...children: (Element | string)[]): Element {
	const root = doc.documentElement;
	// The part's own default namespace needs no prefix (openpyxl writes charts that way).
	const prefix = root.namespaceURI === ns && !root.prefix ? null : root.lookupPrefix(ns) ?? (ns === C ? "c" : ns === A ? "a" : "cx");
	const el = doc.createElementNS(ns, prefix ? `${prefix}:${name}` : name);
	for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
	for (const c of children) el.appendChild(typeof c === "string" ? doc.createTextNode(c) : c);
	return el;
}

/** Takes an element out of its part. */
function drop(el: Element | undefined | null): void {
	el?.parentNode?.removeChild(el);
}

/** Inserts `el` into `parent` before the first child named in `before` (the elements the schema puts after it). */
function insertBefore(parent: Element, el: Element, before: string[]): void {
	const at = kids(parent).find((k) => before.includes(k.localName));
	parent.insertBefore(el, at ?? null);
}

const PLOT_KINDS = ["barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart", "doughnutChart", "ofPieChart", "scatterChart", "bubbleChart", "radarChart", "stockChart", "surfaceChart", "surface3DChart"];
const AXES = ["catAx", "valAx", "dateAx", "serAx"];

function plotGroups(doc: Document): { area: Element; groups: Element[] } | null {
	const chart = kid(doc.documentElement, C, "chart");
	const area = kid(chart, C, "plotArea");
	if (!area) return null;
	return { area, groups: kids(area, C).filter((k) => PLOT_KINDS.includes(k.localName)) };
}

function kindOf(group: Element): ChartKind | null {
	switch (group.localName) {
		case "barChart": return val(kid(group, C, "barDir")) === "bar" ? "bar" : "column";
		case "lineChart": return "line";
		case "areaChart": return "area";
		case "pieChart": return "pie";
		case "doughnutChart": return "doughnut";
		default: return null;
	}
}

/** The text of a title (rich text or the cached text of a cell it shows). */
function titleText(title: Element | undefined): string {
	if (!title) return "";
	// The words are in its tx; a txPr beside it formats them, and in a newer chart may repeat older words. A title
	// without a tx (as Ingot 0.3.0 and earlier made newer charts) has its words only there.
	const tx = kids(title).find((k) => k.localName === "tx");
	if (tx) title = tx;
	const ts = Array.from(title.getElementsByTagNameNS(A, "p")).map((p) => Array.from(p.getElementsByTagNameNS(A, "t")).map((t) => t.textContent ?? "").join(""));
	if (ts.length) return ts.join("\n");
	return Array.from(title.getElementsByTagNameNS(C, "v")).concat(Array.from(title.getElementsByTagNameNS(CX, "v"))).map((v) => v.textContent ?? "").join("");
}

export function quoteSheet(name: string): string {
	return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** The block of cells a chart's series cover, when they're one block. */
function dataOf(...groups: Element[]): string {
	const fs: string[] = [];
	const labels = new Set<string>();
	for (const group of groups) {
		for (const ser of kids(group, C, "ser")) {
			for (const part of ["tx", "cat", "val", "xVal", "yVal", "bubbleSize"]) {
				const f = kid(ser, C, part)?.getElementsByTagNameNS(C, "f")[0]?.textContent;
				if (f) fs.push(f);
				if (f && (part === "cat" || part === "xVal")) labels.add(f.replace(/\$/g, "").toLowerCase());
			}
		}
	}
	// Series with labels of their own (a second axis's) aren't one block's, as Excel's Select Data finds too.
	return labels.size > 1 ? "" : blockOf(fs);
}

/** What a chart Ingot doesn't list is, in Excel's words. */
function otherKind(groups: Element[]): string {
	if (groups.length > 1) return "Combined";
	const g = groups[0]!;
	const dir = val(kid(g, C, "barDir")) === "bar" ? "bar" : "column";
	switch (g.localName) {
		case "bar3DChart": return `3-D ${dir}`;
		case "line3DChart": return "3-D line";
		case "area3DChart": return "3-D area";
		case "pie3DChart": return "3-D pie";
		case "ofPieChart": return val(kid(g, C, "ofPieType")) === "bar" ? "Bar of pie" : "Pie of pie";
		case "scatterChart": return "Scatter";
		case "bubbleChart": return "Bubble";
		case "radarChart": return "Radar";
		case "stockChart": return "Stock";
		case "surfaceChart": return "Contour";
		case "surface3DChart": return "Surface";
		default: return "Chart";
	}
}

/** The one block of cells some references fill, or "" when they don't fill one. */
export function blockOf(fs: string[]): string {
	const refs: { sheet: string; r0: number; c0: number; r1: number; c1: number }[] = [];
	for (const f of fs) {
		const t = parseTarget(f.replace(/\$/g, ""));
		// Not one block of one sheet of this workbook: several ranges, or cells in another workbook ([1]Data!A1).
		if (!t?.sheet || f.includes(",") || t.sheet.startsWith("[")) return "";
		refs.push({ sheet: t.sheet.replace(/^'(.*)'$/, "$1").replace(/''/g, "'"), r0: t.start.row, c0: t.start.col, r1: t.end.row, c1: t.end.col });
	}
	if (!refs.length || refs.some((r) => r.sheet !== refs[0]!.sheet)) return "";
	const r0 = Math.min(...refs.map((r) => r.r0)), c0 = Math.min(...refs.map((r) => r.c0));
	const r1 = Math.max(...refs.map((r) => r.r1)), c1 = Math.max(...refs.map((r) => r.c1));
	// One block only if the parts fill it: no cells between them left out.
	const covered = new Set<string>();
	for (const r of refs) for (let y = r.r0; y <= r.r1; y++) for (let x = r.c0; x <= r.c1; x++) covered.add(`${y},${x}`);
	const corner = covered.has(`${r0},${c0}`) ? 0 : 1;
	if (covered.size + corner !== (r1 - r0 + 1) * (c1 - c0 + 1)) return "";
	return `${quoteSheet(refs[0]!.sheet)}!${indexToCol(c0)}${r0}:${indexToCol(c1)}${r1}`;
}

export function chartFacts(xml: string, parseXml: ParseXml): ChartFacts {
	// A Strict Open XML workbook's chart, read in the usual form.
	if (/purl\.oclc\.org\/ooxml/.test(xml)) xml = fromStrict(xml, true);
	const doc = parseXml(xml);
	if (doc.documentElement.namespaceURI === CX) {
		const why = cxLayout(doc) === "regionMap" ? MAP_CELLS : "Only the title of this kind of chart can be changed in Ingot.";
		return { title: titleText(kid(kid(doc.documentElement, CX, "chart"), CX, "title")), kind: null, data: "", why, look: chartExLook(doc) };
	}
	const chart = kid(doc.documentElement, C, "chart");
	const title = titleText(kid(chart, C, "title"));
	const plot = plotGroups(doc);
	const group = plot?.groups.length === 1 ? plot.groups[0]! : null;
	// A scatter chart is listed as one when it's plain (markers and lines, not a combined chart).
	// (A scatter whose series each have X values of their own isn't one block: it's kept as it is, like other kinds.)
	const kind: AnyKind | null = group ? (group.localName === "scatterChart" ? (dataOf(group) || !kids(group, C, "ser").length ? "scatter" : null) : kindOf(group)) : null;
	const look = plot?.groups.length ? lookOf(doc) : null;
	if (!group || !kind) {
		const groups = plot?.groups ?? [];
		if (!groups.length) return { title, kind: null, data: "", why: "This chart has nothing in it to change but its title.", look };
		const data = dataOf(...groups);
		if (!data) return { title, kind: null, data: "", current: otherKind(groups), why: "This chart's cells aren't one block, so they can't be changed in Ingot.", look };
		return { title, kind: null, data, current: otherKind(groups), look };
	}
	return { title, kind, data: dataOf(group), look };
}

// ---------- the title ----------

export function setTitle(doc: Document, text: string): void {
	if (doc.documentElement.namespaceURI === CX) return setChartExTitle(doc, text);
	const chart = kid(doc.documentElement, C, "chart")!;
	const old = kid(chart, C, "title");
	let deleted = kid(chart, C, "autoTitleDeleted");
	if (!text) {
		drop(old);
		// Without this, Excel titles a chart of one series with the series' name.
		if (!deleted) {
			deleted = make(doc, C, "autoTitleDeleted");
			insertBefore(chart, deleted, ["pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea"]);
		}
		deleted.setAttribute("val", "1");
		return;
	}
	const title = titleFor(doc, old, text);
	if (old) chart.replaceChild(title, old);
	else chart.insertBefore(title, chart.firstChild);
	if (deleted) deleted.setAttribute("val", "0");
}

/** A <c:title> of `text`, keeping the old title's formatting (font, size, colour), place, overlay and look. */
function titleFor(doc: Document, old: Element | undefined, text: string): Element {
	const oldRich = old ? kid(kid(old, C, "tx"), C, "rich") : undefined;
	const oldP = oldRich ? kid(oldRich, A, "p") : undefined;
	const pPr = oldP ? kid(oldP, A, "pPr") : undefined;
	const rPr = oldP ? kid(kid(oldP, A, "r"), A, "rPr") : undefined;
	const rich = make(doc, C, "rich", {},
		(oldRich && kid(oldRich, A, "bodyPr")?.cloneNode(true) as Element) || make(doc, A, "bodyPr"),
		(oldRich && kid(oldRich, A, "lstStyle")?.cloneNode(true) as Element) || make(doc, A, "lstStyle"),
		...text.split("\n").map((line) => {
			const p = make(doc, A, "p");
			if (pPr) p.appendChild(pPr.cloneNode(true));
			const r = make(doc, A, "r");
			if (rPr) r.appendChild(rPr.cloneNode(true));
			r.appendChild(make(doc, A, "t", {}, line));
			p.appendChild(r);
			return p;
		}));
	const title = make(doc, C, "title", {}, make(doc, C, "tx", {}, rich));
	// Its place, overlay and look stay as they were.
	if (old) for (const k of kids(old)) if (k.localName !== "tx") title.appendChild(k.cloneNode(true));
	if (!kid(title, C, "overlay")) insertBefore(title, make(doc, C, "overlay", { val: "0" }), ["spPr", "txPr", "extLst"]);
	return title;
}

function setChartExTitle(doc: Document, text: string): void {
	const chart = kid(doc.documentElement, CX, "chart")!;
	const old = kid(chart, CX, "title");
	if (!text) {
		drop(old);
		return;
	}
	const title = make(doc, CX, "title", { pos: "t", align: "ctr", overlay: "0" }, make(doc, CX, "tx", {}, make(doc, CX, "txData", {}, make(doc, CX, "v", {}, text))));
	if (old) {
		for (const a of Array.from(old.attributes)) title.setAttribute(a.name, a.value);
		for (const k of kids(old)) {
			if (k.localName === "tx") continue;
			const copy = k.cloneNode(true) as Element;
			// Excel repeats the words in the title's formatting; they follow the new title.
			if (k.localName === "txPr") {
				let put = false;
				for (const p of Array.from(copy.getElementsByTagNameNS(A, "p"))) {
					const runs = Array.from(p.getElementsByTagNameNS(A, "r"));
					const t = runs[0] && !put ? Array.from(runs[0].getElementsByTagNameNS(A, "t"))[0] : undefined;
					runs.slice(t ? 1 : 0).forEach((r) => r.parentNode!.removeChild(r));
					if (t) { t.textContent = text; put = true; }
				}
			}
			title.appendChild(copy);
		}
		chart.replaceChild(title, old);
	} else chart.insertBefore(title, chart.firstChild);
}

// ---------- the kind ----------

/** Each kind's plot element, its settings in schema order, and the parts of a series it can have, in order. */
const SHAPES: Record<ChartKind, { tag: string; group: string[]; ser: string[] }> = {
	column: { tag: "barChart", group: ["barDir", "grouping", "varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "axId", "extLst"], ser: ["idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "shape", "extLst"] },
	bar: { tag: "barChart", group: [], ser: [] },
	line: { tag: "lineChart", group: ["grouping", "varyColors", "ser", "dLbls", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "axId", "extLst"], ser: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "extLst"] },
	area: { tag: "areaChart", group: ["grouping", "varyColors", "ser", "dLbls", "dropLines", "axId", "extLst"], ser: ["idx", "order", "tx", "spPr", "pictureOptions", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "extLst"] },
	pie: { tag: "pieChart", group: ["varyColors", "ser", "dLbls", "firstSliceAng", "extLst"], ser: ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"] },
	doughnut: { tag: "doughnutChart", group: ["varyColors", "ser", "dLbls", "firstSliceAng", "holeSize", "extLst"], ser: ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"] },
};
SHAPES.bar = SHAPES.column;
const ROUND = (k: ChartKind) => k === "pie" || k === "doughnut";

/** Data label positions each kind allows; a label kept at any other would make Excel repair the file. */
const LABEL_POS: Record<ChartKind, string[]> = {
	column: ["ctr", "inEnd", "inBase", "outEnd"],
	bar: ["ctr", "inEnd", "inBase", "outEnd"],
	line: ["ctr", "l", "r", "t", "b"],
	area: [],
	pie: ["ctr", "inEnd", "outEnd", "bestFit"],
	doughnut: [],
};

/** `stacked`: bars on top of each other have no outside end to label. */
function fixLabels(el: Element, kind: ChartKind, stacked = false): void {
	for (const pos of Array.from(el.getElementsByTagNameNS(C, "dLblPos"))) if (!LABEL_POS[kind].includes(val(pos) ?? "") || (stacked && val(pos) === "outEnd")) drop(pos);
	if (!ROUND(kind)) for (const l of Array.from(el.getElementsByTagNameNS(C, "showLeaderLines"))) l.setAttribute("val", "0");
}

function setKind(doc: Document, kind: ChartKind): void {
	const { area, groups } = plotGroups(doc)!;
	const old = groups[0]!;
	const from = kindOf(old)!;
	if (from === kind) return;
	const shape = SHAPES[kind];
	const group = make(doc, C, shape.tag);
	const keep = (name: string) => kids(old, C, name).map((k) => k.cloneNode(true) as Element);
	const grouping = val(kid(old, C, "grouping")) ?? (from === "column" || from === "bar" ? "clustered" : "standard");
	const stacked = grouping === "stacked" || grouping === "percentStacked" ? grouping : null;
	const round = ROUND(kind), wasRound = ROUND(from);
	// The legend's own settings mean slices on a pie and series on other kinds, so they don't carry across.
	if (round !== wasRound) {
		const legend = kid(kid(doc.documentElement, C, "chart"), C, "legend");
		if (legend) for (const e of kids(legend, C, "legendEntry")) drop(e);
	}
	for (const name of shape.group) {
		if (name === "barDir") group.appendChild(make(doc, C, "barDir", { val: kind === "bar" ? "bar" : "col" }));
		else if (name === "grouping") group.appendChild(make(doc, C, "grouping", { val: stacked ?? (shape.tag === "barChart" ? "clustered" : "standard") }));
		else if (name === "varyColors") group.appendChild(make(doc, C, "varyColors", { val: round ? "1" : "0" }));
		else if (name === "ser") kids(old, C, "ser").forEach((s, i) => group.appendChild(reshapeSeries(doc, s, kind, round !== wasRound, i, !!stacked)));
		else if (name === "dLbls") for (const d of keep("dLbls")) { fixLabels(d, kind, !!stacked); group.appendChild(d); }
		else if (name === "gapWidth") group.appendChild(kid(old, C, "gapWidth")?.cloneNode(true) as Element ?? make(doc, C, "gapWidth", { val: "150" }));
		else if (name === "overlap") { if (stacked) group.appendChild(make(doc, C, "overlap", { val: "100" })); }
		else if (name === "marker" && kind === "line") group.appendChild(make(doc, C, "marker", { val: "1" }));
		else if (name === "firstSliceAng") group.appendChild(kid(old, C, "firstSliceAng")?.cloneNode(true) as Element ?? make(doc, C, "firstSliceAng", { val: "0" }));
		else if (name === "holeSize") group.appendChild(make(doc, C, "holeSize", { val: "50" }));
		else if (name === "axId" && !round) for (const id of axisIds(doc, area, old, kind)) group.appendChild(make(doc, C, "axId", { val: id }));
	}
	area.replaceChild(group, old);
	if (round) for (const ax of kids(area, C).filter((k) => AXES.includes(k.localName))) drop(ax);
	else {
		for (const ax of kids(area, C).filter((k) => AXES.includes(k.localName))) {
			// A bar chart's categories run up the left side; a column chart's along the bottom.
			const pos = kid(ax, C, "axPos");
			const isCat = ax.localName !== "valAx";
			if (pos) pos.setAttribute("val", (kind === "bar") === isCat ? "l" : "b");
			// Lines and areas start at the first category's middle; bars between categories, as Excel draws them.
			const between = kid(ax, C, "crossBetween");
			if (between) between.setAttribute("val", kind === "area" ? "midCat" : "between");
		}
	}
	// A pie chart has no axes, so their gridlines and the data table go too.
	if (round) drop(kid(area, C, "dTable"));
}

/** The two axes a chart with axes uses: its own, or new ones when it had none (it was a pie). */
function axisIds(doc: Document, area: Element, old: Element, kind: ChartKind): string[] {
	const ids = kids(old, C, "axId").map(val).filter((v): v is string => !!v);
	if (ids.length === 2) return ids;
	const taken = new Set(Array.from(doc.getElementsByTagNameNS(C, "axId")).map(val));
	let n = 500000000;
	const fresh = () => { while (taken.has(String(n))) n++; taken.add(String(n)); return String(n); };
	const cat = fresh(), value = fresh();
	const common = (id: string, cross: string, pos: string) => [
		make(doc, C, "axId", { val: id }), make(doc, C, "scaling", {}, make(doc, C, "orientation", { val: "minMax" })), make(doc, C, "delete", { val: "0" }), make(doc, C, "axPos", { val: pos }),
	];
	const tail = (cross: string) => [make(doc, C, "majorTickMark", { val: "out" }), make(doc, C, "minorTickMark", { val: "none" }), make(doc, C, "tickLblPos", { val: "nextTo" }), make(doc, C, "crossAx", { val: cross }), make(doc, C, "crosses", { val: "autoZero" })];
	const catAx = make(doc, C, "catAx", {}, ...common(cat, value, kind === "bar" ? "l" : "b"), make(doc, C, "numFmt", { formatCode: "General", sourceLinked: "1" }), ...tail(value),
		make(doc, C, "auto", { val: "1" }), make(doc, C, "lblAlgn", { val: "ctr" }), make(doc, C, "lblOffset", { val: "100" }), make(doc, C, "noMultiLvlLbl", { val: "0" }));
	const valAx = make(doc, C, "valAx", {}, ...common(value, cat, kind === "bar" ? "b" : "l"), make(doc, C, "majorGridlines"), make(doc, C, "numFmt", { formatCode: "General", sourceLinked: "1" }), ...tail(cat),
		make(doc, C, "crossBetween", { val: kind === "area" ? "midCat" : "between" }));
	insertBefore(area, catAx, ["dTable", "spPr", "extLst"]);
	insertBefore(area, valAx, ["dTable", "spPr", "extLst"]);
	return [cat, value];
}

/** A series rebuilt with only the parts the new kind has, in its order. Between round and straight kinds its colour goes,
 *  as a pie's slices each take their own. */
function reshapeSeries(doc: Document, ser: Element, kind: ChartKind, dropLook: boolean, at: number, stacked = false): Element {
	const out = make(doc, C, "ser");
	for (const name of SHAPES[kind].ser) {
		// A series some app saved without its number or place gets them, as Excel needs both.
		if ((name === "idx" || name === "order") && !kid(ser, C, name)) {
			out.appendChild(make(doc, C, name, { val: val(kid(ser, C, name === "idx" ? "order" : "idx")) ?? String(at) }));
			continue;
		}
		// An empty category or value list (no cells, no numbers) is left out rather than kept empty.
		if ((name === "cat" || name === "val") && kid(ser, C, name) && !kids(kid(ser, C, name)!).length) continue;
		if (dropLook && (name === "spPr" || name === "dPt")) continue;
		// Per-kind extras (Excel's own extensions among them) don't carry over.
		if (name === "extLst" || name === "shape" || name === "pictureOptions") continue;
		if (name === "marker" && kind === "line") {
			out.appendChild(kid(ser, C, "marker")?.cloneNode(true) as Element ?? make(doc, C, "marker", {}, make(doc, C, "symbol", { val: "none" })));
			continue;
		}
		if (name === "smooth" && kind === "line") {
			out.appendChild(make(doc, C, "smooth", { val: val(kid(ser, C, "smooth")) ?? "0" }));
			continue;
		}
		if (name === "invertIfNegative" && (kind === "column" || kind === "bar")) {
			out.appendChild(make(doc, C, "invertIfNegative", { val: "0" }));
			continue;
		}
		for (const k of kids(ser, C, name)) {
			const copy = k.cloneNode(true) as Element;
			// A data point's look in one kind (a marker, a bubble) isn't another's.
			if (name === "dPt") for (const sub of kids(copy, C).filter((x) => !["idx", "spPr", "explosion"].includes(x.localName) || (x.localName === "explosion" && !ROUND(kind)))) drop(sub);
			if (name === "dLbls") fixLabels(copy, kind, stacked);
			if (name === "errBars" && kids(out, C, "errBars").length && kind !== "area") continue;
			out.appendChild(copy);
		}
	}
	return out;
}

// ---------- the data ----------

type Grid = { sheet: string; r0: number; c0: number; r1: number; c1: number; value: (r: number, c: number) => string | number | boolean | null; text: (r: number, c: number) => string; format: (r: number, c: number) => string };

function grid(range: string, wb: Workbook): Grid {
	const t = parseTarget(range.replace(/\$/g, ""));
	if (!t) throw new ChartEditError(`"${range}" isn't a range of cells, like Budget!A1:C4.`);
	const sheet = wb.sheets.find((s) => s.name.toLowerCase() === (t.sheet ?? "").toLowerCase());
	if (!t.sheet) throw new ChartEditError("Say which sheet the cells are on, like Budget!A1:C4.");
	if (!sheet) throw new ChartEditError(`There's no sheet named "${t.sheet}".`);
	const cells = (t.end.row - t.start.row + 1) * (t.end.col - t.start.col + 1);
	if (cells > 100000) throw new ChartEditError("That's too many cells to chart.");
	const at = (r: number, c: number) => sheet.cells.get(`${indexToCol(c)}${r}`);
	return {
		sheet: sheet.name, r0: t.start.row, c0: t.start.col, r1: t.end.row, c1: t.end.col,
		value: (r, c) => { const cell = at(r, c); return cell?.error ? null : cell?.value ?? null; },
		text: (r, c) => at(r, c)?.text ?? "",
		format: (r, c) => { const s = at(r, c)?.style; return (s !== undefined && wb.styles?.[s]?.fmt) || "General"; },
	};
}

const C15 = "http://schemas.microsoft.com/office/drawing/2012/chart";

/**
 * A series' label cells (c15:datalabelsRange) moved to the rows (or columns) its new values take, with their texts, as
 * an extLst to put back; null when it had none, or they don't line up with the values.
 */
function labelRange(ser: Element, valsRef: string, wb: Workbook): Element | null {
	const range = ser.getElementsByTagNameNS(C15, "datalabelsRange")[0];
	const f = range?.getElementsByTagNameNS(C15, "f")[0];
	const from = parseTarget((f?.textContent ?? "").replace(/\$/g, "")), vals = parseTarget(valsRef.replace(/\$/g, ""));
	if (!range || !f || !from || !vals) return null;
	const sheet = wb.sheets.find((x) => x.name.toLowerCase() === (from.sheet ?? vals.sheet ?? "").toLowerCase());
	if (!sheet) return null;
	const down = vals.start.col === vals.end.col && from.start.col === from.end.col;
	const across = vals.start.row === vals.end.row && from.start.row === from.end.row;
	if (!down && !across) return null;
	const cells: [number, number][] = [];
	if (down) for (let r = vals.start.row; r <= vals.end.row; r++) cells.push([r, from.start.col]);
	else for (let c = vals.start.col; c <= vals.end.col; c++) cells.push([from.start.row, c]);
	const doc = ser.ownerDocument;
	const at = (r: number, c: number) => `$${indexToCol(c)}$${r}`;
	const name = /^[A-Za-z_][\w.]*$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`;
	f.textContent = `${name}!${at(...cells[0]!)}:${at(...cells[cells.length - 1]!)}`;
	const old = range.getElementsByTagNameNS(C15, "dlblRangeCache")[0];
	const prefix = range.prefix ? `${range.prefix}:` : "";
	const cache = doc.createElementNS(C15, `${prefix}dlblRangeCache`);
	cache.appendChild(make(doc, C, "ptCount", { val: String(cells.length) }));
	cells.forEach(([r, c], i) => {
		const text = sheet.cells.get(`${indexToCol(c)}${r}`)?.text ?? "";
		if (text) cache.appendChild(make(doc, C, "pt", { idx: String(i) }, make(doc, C, "v", {}, text)));
	});
	if (old) range.replaceChild(cache, old);
	else range.appendChild(cache);
	const ext = range.parentNode as Element;
	const list = make(doc, C, "extLst");
	list.appendChild(ext.cloneNode(true));
	return list;
}

/** Series from a block of cells, as Excel makes them from a selection: one per column when there are at least as many
 *  rows as columns, else one per row; a first row or column of text names the series and labels the categories. */
export function seriesFrom(g: Grid, hint: { byCol?: boolean; labels?: boolean } = {}): { name?: { ref: string; text: string }; cats?: { ref: string; texts: string[]; numbers: boolean; values: (number | null)[]; format: string }; vals: { ref: string; values: (number | null)[]; format: string } }[] {
	const rows = g.r1 - g.r0 + 1, cols = g.c1 - g.c0 + 1;
	// A chart whose cells change keeps its series running the way they did, and its labels, as Excel's Select Data does.
	// Columns of words beside the numbers don't count towards which way they run.
	const wordy = (vs: CellValue[]) => vs.some((v) => typeof v === "string" && v !== "" && !/^#[A-Z][A-Z0-9/_]*[!?A]$/.test(v)) && !vs.some((v) => typeof v === "number" || typeof v === "boolean");
	const notes = Array.from({ length: cols - 1 }, (_, i) => g.c0 + 1 + i).filter((c) => wordy(Array.from({ length: rows - 1 }, (_, i) => g.value(g.r0 + 1 + i, c)))).length;
	const byCol = hint.byCol ?? rows >= cols - notes;
	const isText = (r: number, c: number) => typeof g.value(r, c) === "string";
	const blank = (r: number, c: number) => g.value(r, c) === null;
	// The corner blank, or text across the first row (down the first column), means it holds headings.
	const corner = blank(g.r0, g.c0);
	let headRow = rows > 1 && (corner || Array.from({ length: cols - 1 }, (_, i) => g.c0 + 1 + i).some((c) => isText(g.r0, c)));
	let headCol = cols > 1 && (corner || Array.from({ length: rows - 1 }, (_, i) => g.r0 + 1 + i).some((r) => isText(r, g.c0)));
	if (cols === 1 && rows > 1 && isText(g.r0, g.c0)) headRow = true;
	if (rows === 1 && cols > 1 && isText(g.r0, g.c0)) headCol = true;
	// Dates down the side (across the top) label the categories, as in Excel.
	const dates = (cells: [number, number][]) => cells.length > 0 && cells.every(([r, c]) => typeof g.value(r, c) === "number" && isDateFormat(g.format(r, c)));
	const from = (a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);
	if (byCol && cols > 1 && !headCol && dates(from(g.r0 + (headRow ? 1 : 0), g.r1).map((r) => [r, g.c0]))) headCol = true;
	if (!byCol && rows > 1 && !headRow && dates(from(g.c0 + (headCol ? 1 : 0), g.c1).map((c) => [g.r0, c]))) headRow = true;
	if (hint.labels !== undefined) {
		if (byCol) headCol = hint.labels && cols > 1;
		else headRow = hint.labels && rows > 1;
	}
	// Columns (rows) of words aren't series. Before the numbers they're labels, of which the last, the innermost, is
	// used (Excel shows them all, a level each). An empty one stays: it may be formulas with no saved results yet.
	const wordsIn = (byCol: boolean) => (line: number) => wordy(byCol
		? from(g.r0 + (headRow ? 1 : 0), g.r1).map((r) => g.value(r, line))
		: from(g.c0 + (headCol ? 1 : 0), g.c1).map((c) => g.value(line, c)));
	const lastLabel = (at: number, end: number, words: (line: number) => boolean) => {
		while (at + 1 < end && words(at + 1)) at++;
		return at;
	};
	const labelCol = headCol ? lastLabel(g.c0, g.c1, wordsIn(true)) : g.c0;
	const labelRow = headRow && !byCol ? lastLabel(g.r0, g.r1, wordsIn(false)) : g.r0;
	const ref = (ra: number, ca: number, rb: number, cb: number) => `${quoteSheet(g.sheet)}!$${indexToCol(ca)}$${ra}${ra === rb && ca === cb ? "" : `:$${indexToCol(cb)}$${rb}`}`;
	const dr0 = headRow ? labelRow + 1 : g.r0, dc0 = headCol ? labelCol + 1 : g.c0;
	if (dr0 > g.r1 || dc0 > g.c1) throw new ChartEditError("Those cells have headings but no values to chart.");
	const out: ReturnType<typeof seriesFrom> = [];
	const lines = (byCol ? from(dc0, g.c1) : from(dr0, g.r1)).filter((line) => !wordsIn(byCol)(line));
	if (lines.length > 255) throw new ChartEditError("A chart can have at most 255 series.");
	const anyNumber = lines.some((line) => (byCol ? Array.from({ length: g.r1 - dr0 + 1 }, (_, i) => g.value(dr0 + i, line)) : Array.from({ length: g.c1 - dc0 + 1 }, (_, i) => g.value(line, dc0 + i))).some((v) => typeof v === "number"));
	if (!anyNumber) throw new ChartEditError("Those cells have no numbers to chart.");
	for (const line of lines) {
		const pts = byCol ? Array.from({ length: g.r1 - dr0 + 1 }, (_, i) => [dr0 + i, line] as const) : Array.from({ length: g.c1 - dc0 + 1 }, (_, i) => [line, dc0 + i] as const);
		const head = byCol ? (headRow ? [g.r0, line] as const : null) : (headCol ? [line, labelCol] as const : null);
		const catCells = byCol ? (headCol ? pts.map(([r]) => [r, labelCol] as const) : null) : (headRow ? pts.map(([, c]) => [labelRow, c] as const) : null);
		const first = pts[0]!, last = pts[pts.length - 1]!;
		out.push({
			name: head ? { ref: ref(head[0], head[1], head[0], head[1]), text: g.text(head[0], head[1]) } : undefined,
			cats: catCells ? {
				ref: ref(catCells[0]![0], catCells[0]![1], catCells[catCells.length - 1]![0], catCells[catCells.length - 1]![1]),
				texts: catCells.map(([r, c]) => g.text(r, c)),
				numbers: catCells.every(([r, c]) => typeof g.value(r, c) === "number"),
				values: catCells.map(([r, c]) => { const v = g.value(r, c); return typeof v === "number" ? v : null; }),
				format: g.format(catCells[0]![0], catCells[0]![1]),
			} : undefined,
			vals: {
				ref: ref(first[0], first[1], last[0], last[1]),
				values: pts.map(([r, c]) => { const v = g.value(r, c); return typeof v === "number" ? v : typeof v === "boolean" ? Number(v) : null; }),
				format: g.format(first[0], first[1]),
			},
		});
	}
	return out;
}

function cache(doc: Document, tag: "strCache" | "numCache", items: (string | number | null)[], format?: string): Element {
	const el = make(doc, C, tag);
	if (tag === "numCache") el.appendChild(make(doc, C, "formatCode", {}, format ?? "General"));
	el.appendChild(make(doc, C, "ptCount", { val: String(items.length) }));
	items.forEach((v, i) => { if (v !== null && v !== "") el.appendChild(make(doc, C, "pt", { idx: String(i) }, make(doc, C, "v", {}, String(v)))); });
	return el;
}

/** Each plot element's series parts, in the schema's order. */
const SER_ORDER: Record<string, string[]> = {
	barChart: SHAPES.column.ser, bar3DChart: SHAPES.column.ser,
	lineChart: SHAPES.line.ser, line3DChart: SHAPES.line.ser, stockChart: SHAPES.line.ser,
	areaChart: SHAPES.area.ser, area3DChart: SHAPES.area.ser,
	pieChart: SHAPES.pie.ser, pie3DChart: SHAPES.pie.ser, ofPieChart: SHAPES.pie.ser, doughnutChart: SHAPES.pie.ser,
	radarChart: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "cat", "val", "extLst"],
	scatterChart: ["idx", "order", "tx", "spPr", "marker", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "smooth", "extLst"],
	bubbleChart: ["idx", "order", "tx", "spPr", "invertIfNegative", "dPt", "dLbls", "trendline", "errBars", "xVal", "yVal", "bubbleSize", "bubble3D", "extLst"],
	surfaceChart: ["idx", "order", "tx", "spPr", "cat", "val", "extLst"], surface3DChart: ["idx", "order", "tx", "spPr", "cat", "val", "extLst"],
};
/** What comes before a plot element's series. */
const GROUP_HEAD = ["barDir", "grouping", "varyColors", "radarStyle", "scatterStyle", "ofPieType", "wireframe", "ser"];
type Made = ReturnType<typeof seriesFrom>[number];

/** The chart's series made again from `range`, as Excel's Select Data does: each kind of a combined chart keeps as
 *  many series as it had, and any more join the last. A scatter's first column holds the X values (a bubble's then
 *  Y and size by turns), and a stock chart's series are its prices, so their number can't change. */
function setData(doc: Document, range: string, wb: Workbook, like: Document = doc): void {
	const { area, groups } = plotGroups(doc)!;
	if (groups.some((g) => !SER_ORDER[g.localName])) throw new ChartEditError("This kind of chart's data can't be changed in Ingot.");
	// Which way the series ran, and whether they had labels (a scatter's X values).
	// (`like`: the chart this one is made again from, as another kind.)
	const likeGroups = plotGroups(like)?.groups ?? [];
	const first = likeGroups.map((g) => kids(g, C, "ser")[0]).find(Boolean);
	const ref = (part: string) => first && kid(first, C, part)?.getElementsByTagNameNS(C, "f")[0]?.textContent;
	const span = parseTarget((ref("val") ?? ref("yVal") ?? "").replace(/\$/g, ""));
	const g = grid(range, wb);
	// The same cells keep running the same way (along rows, say, for a square block); other cells are looked at afresh.
	const same = likeGroups.length > 0 && dataOf(...likeGroups).toLowerCase() === blockOf([range.trim()]).toLowerCase();
	const byCol = !same ? undefined : span && span.start.row !== span.end.row ? true : span && span.start.col !== span.end.col ? false : undefined;
	// Labels the chart had from the new cells' first column (row) stay labels, numbers or not.
	const cats = parseTarget((ref("cat") ?? ref("xVal") ?? "").replace(/\$/g, ""));
	const labels = cats && (byCol ?? true) ? (cats.start.col === g.c0 && cats.end.col === g.c0 ? true : undefined)
		: cats && cats.start.row === g.r0 && cats.end.row === g.r0 ? true : undefined;
	let made: Made[] = seriesFrom(g, { byCol, labels });
	const xy = groups.find((g) => g.localName === "scatterChart" || g.localName === "bubbleChart");
	const bubble = xy?.localName === "bubbleChart";
	// The X values of a scatter: the labels down the side, else the first column of numbers.
	let xs: Made["cats"] | undefined;
	if (xy) {
		xs = made[0]?.cats;
		if (!xs && made.length > 1) {
			const first = made.shift()!;
			xs = { ref: first.vals.ref, texts: first.vals.values.map((v) => (v === null ? "" : String(v))), numbers: true, values: first.vals.values, format: first.vals.format };
		}
	}
	let sizes: Made[] = [];
	if (bubble) {
		if (made.length % 2) throw new ChartEditError("A bubble chart's cells are X values, then a column of Y values and one of sizes for each series.");
		sizes = made.filter((_, i) => i % 2 === 1);
		made = made.filter((_, i) => i % 2 === 0);
	}
	const olds = groups.map((g) => kids(g, C, "ser"));
	const stock = groups.find((g) => g.localName === "stockChart");
	if (stock && made.length !== olds.flat().length) {
		throw new ChartEditError(`A stock chart's cells are its dates, then ${kids(stock, C, "ser").length} columns of prices${groups.length > 1 ? " and its volumes" : ""}.`);
	}
	// Which kind each new series joins: the one whose series had its place in the cells (its column, or row), else the
	// last kind's.
	const place = (ser: Element) => {
		const t = parseTarget((kid(ser, C, "val") ?? kid(ser, C, "yVal"))?.getElementsByTagNameNS(C, "f")[0]?.textContent?.replace(/\$/g, "") ?? "");
		return t ? (byCol === false ? t.start.row - g.r0 : t.start.col - g.c0) : null;
	};
	const at = new Map<number, number>();
	groups.forEach((gr, gi) => olds[gi]!.forEach((ser) => { const p = place(ser); if (p !== null && !at.has(p)) at.set(p, gi); }));
	const lastGroup = groups.length - 1;
	const groupOf = made.map((s, i) => {
		const t = parseTarget(s.vals.ref.replace(/\$/g, ""));
		const p = t ? (byCol === false ? t.start.row - g.r0 : t.start.col - g.c0) : null;
		return (p !== null ? at.get(p) : undefined) ?? (at.size ? lastGroup : Math.min(i, lastGroup));
	});
	const counts = groups.map(() => 0);
	for (const [i, s] of made.entries()) {
		const gi = groupOf[i]!, group = groups[gi]!, order = SER_ORDER[group.localName]!;
		const j = counts[gi]!;
		counts[gi] = j + 1;
		const old = olds[gi]!;
		const template = old[j] ?? old[old.length - 1];
		const ser = template ? template.cloneNode(true) as Element : make(doc, C, "ser");
		// A new series takes Excel's next colour, not a copy of the last one's.
		if (!old[j]) for (const k of kids(ser, C).filter((x) => ["spPr", "dPt", "dLbls", "trendline", "errBars"].includes(x.localName))) drop(k);
		// Labels taken from cells (Excel 2013's "Value From Cells") follow the series to its new rows or columns.
		const fromCells = old[j] ? labelRange(ser, s.vals.ref, wb) : null;
		// Newer Excel's other extras name the series (a unique id a copy would share), so they go.
		for (const k of kids(ser, C).filter((x) => ["idx", "order", "tx", "cat", "val", "xVal", "yVal", "bubbleSize", "extLst"].includes(x.localName))) drop(k);
		if (fromCells) ser.appendChild(fromCells);
		// Labels left without their cells would show "[CELLRANGE]".
		else for (const e of Array.from(ser.getElementsByTagNameNS(C15, "showDataLabelsRange"))) e.parentNode?.parentNode?.removeChild(e.parentNode);
		// Points past the new data's end would point at nothing.
		for (const p of kids(ser, C, "dPt")) if (Number(val(kid(p, C, "idx"))) >= s.vals.values.length) drop(p);
		for (const l of kids(ser, C, "dLbls").flatMap((d) => kids(d, C, "dLbl"))) if (Number(val(kid(l, C, "idx"))) >= s.vals.values.length) drop(l);
		const after = (name: string) => order.slice(order.indexOf(name) + 1);
		ser.insertBefore(make(doc, C, "order", { val: String(i) }), ser.firstChild);
		ser.insertBefore(make(doc, C, "idx", { val: String(i) }), ser.firstChild);
		if (s.name) insertBefore(ser, make(doc, C, "tx", {}, make(doc, C, "strRef", {}, make(doc, C, "f", {}, s.name.ref), cache(doc, "strCache", [s.name.text]))), after("tx"));
		const labels = (cats: NonNullable<Made["cats"]>) => cats.numbers
			// Numbers (dates too) as numbers, with their format, as Excel caches them; not as they're shown.
			? make(doc, C, "numRef", {}, make(doc, C, "f", {}, cats.ref), cache(doc, "numCache", cats.values, cats.format))
			: make(doc, C, "strRef", {}, make(doc, C, "f", {}, cats.ref), cache(doc, "strCache", cats.texts));
		const numbers = (v: Made["vals"]) => make(doc, C, "numRef", {}, make(doc, C, "f", {}, v.ref), cache(doc, "numCache", v.values, v.format));
		if (order.includes("xVal")) {
			if (xs) insertBefore(ser, make(doc, C, "xVal", {}, labels(xs)), after("xVal"));
			insertBefore(ser, make(doc, C, "yVal", {}, numbers(s.vals)), after("yVal"));
			if (order.includes("bubbleSize")) insertBefore(ser, make(doc, C, "bubbleSize", {}, numbers(sizes[i]!.vals)), after("bubbleSize"));
		} else {
			if (s.cats) insertBefore(ser, make(doc, C, "cat", {}, labels(s.cats)), after("cat"));
			insertBefore(ser, make(doc, C, "val", {}, numbers(s.vals)), after("val"));
		}
		if (old[j]) group.replaceChild(ser, old[j]);
		else {
			const last = kids(group, C, "ser").pop();
			if (last) group.insertBefore(ser, last.nextSibling);
			else group.insertBefore(ser, kids(group).find((k) => !GROUP_HEAD.includes(k.localName)) ?? null);
		}
	}
	groups.forEach((g, gi) => { for (const s of olds[gi]!.slice(counts[gi])) drop(s); });
	// A kind left with no series goes, and the axes only it used.
	const empty = groups.filter((g) => !kids(g, C, "ser").length);
	if (empty.length && empty.length < groups.length) {
		for (const g of empty) drop(g);
		const used = new Set(plotGroups(doc)!.groups.flatMap((g) => kids(g, C, "axId").map(val)));
		for (const ax of kids(area, C).filter((k) => AXES.includes(k.localName))) if (!used.has(val(kid(ax, C, "axId")))) drop(ax);
	}
	// The legend's own settings name series by number (slices, on a pie); past the new ones they'd point at nothing.
	const round = groups.length === 1 && ROUND_GROUPS.includes(groups[0]!.localName);
	const entries = round ? made[0]?.vals.values.length ?? 0 : made.length;
	const legend = kid(kid(doc.documentElement, C, "chart"), C, "legend");
	if (legend) for (const e of kids(legend, C, "legendEntry")) if (Number(val(kid(e, C, "idx"))) >= entries) drop(e);
	// The file's own copy of the cells (an embedded workbook) no longer matches; Excel reads the cells themselves.
	drop(kid(doc.documentElement, C, "externalData"));
}

/** The chart's part, changed. */
export function editChartXml(xml: string, change: ChartChange, wb: Workbook, parseXml: ParseXml, serialize: SerializeXml, like?: string): string {
	const doc = parseXml(xml);
	const facts = chartFacts(xml, parseXml);
	if ((change.kind && change.kind !== facts.kind) || change.data) {
		if (!facts.kind && !(facts.current && facts.data && !change.kind)) throw new ChartEditError(facts.why ?? "This chart's kind and data can't be changed in Ingot.");
	}
	// Data first, so the series are shaped for the new kind after.
	if (change.data && change.data !== facts.data) setData(doc, change.data, wb, like ? parseXml(like) : doc);
	if (change.kind && change.kind !== facts.kind) {
		if (isNewerKind(change.kind) || change.kind === "scatter" || facts.kind === "scatter") throw new ChartEditError("That kind is made by changing the chart in its file, not its part.");
		setKind(doc, change.kind);
	}
	if (change.stacking) setStacking(doc, change.stacking);
	if (change.trendline !== undefined) setTrendlines(doc, change.trendline);
	if (change.title !== undefined && change.title !== facts.title) setTitle(doc, change.title);
	if (change.map) throw new ChartEditError("Only a map has region names and a colour scale.");
	if (change.colors || change.labels !== undefined || change.legend || change.axes) {
		if (!facts.look) throw new ChartEditError("Only the title of this kind of chart can be changed in Ingot.");
		if (change.colors?.some((c) => c !== null) && ((change.kind && change.kind !== facts.kind) || change.data)) {
			throw new ChartEditError("Save the new kind or data first, then change the colours.");
		}
		setLook(doc, change, facts.look);
	}
	return serialize(doc);
}

/** The file with one chart changed. */
export async function editChart(bytes: Uint8Array, part: string, change: ChartChange, wb: Workbook, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	// In a Strict Open XML workbook, changed in the usual form and written back in the Strict one.
	if (await isStrict(bytes)) return transitionally(bytes, (plain) => editChart(plain, part, change, wb, parseXml, serialize));
	const zip = await JSZip.loadAsync(bytes);
	const name = Object.keys(zip.files).find((n) => n.replace(/^\//, "").toLowerCase() === part.toLowerCase());
	if (!name) throw new ChartEditError("The chart isn't in the file anymore.");
	const xml = (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "");
	// To or from one of the newer kinds: the chart is made again of that kind, in the same place.
	const newer = parseXml(xml).documentElement.namespaceURI === CX;
	const now = newer ? newerKindOf(parseXml(xml)) : chartFacts(xml, parseXml).kind;
	// To or from a kind Ingot doesn't list (scatter, 3-D…), likewise: its cells charted again as the new kind.
	if (change.kind && change.kind !== now && (newer || isNewerKind(change.kind) || !now || change.kind === "scatter" || now === "scatter")) {
		if (change.colors || change.labels !== undefined || change.legend || change.axes || change.map || change.stacking || change.trendline !== undefined) throw new ChartEditError("Save the new kind first, then change its look.");
		return (await remakeChart(bytes, part, change.kind, wb, parseXml, serialize, { data: change.data, title: change.title })).bytes;
	}
	if (newer) {
		const doc = parseXml(xml);
		const names = await chartNames(zip, parseXml);
		const current = blockOf(chartExRefs(doc).map((f) => names.get(f.toLowerCase())?.textContent?.trim() ?? f));
		if (change.data && change.data !== current) {
			if (change.colors?.some((c) => c !== null)) throw new ChartEditError("Save the new kind or data first, then change the colours.");
			// Names the file's other newer charts use.
			const shared = new Set<string>();
			for (const other of Object.keys(zip.files).filter((n) => n !== name && /chartex\d*\.xml$/i.test(n))) {
				for (const f of chartExRefs(parseXml(await zip.file(other)!.async("string")))) shared.add(f.toLowerCase());
			}
			const set = setChartExData(doc, change.data, wb, names, shared);
			const wbXml = await zip.file(WORKBOOK_PART)?.async("string");
			if (!wbXml) throw new ChartEditError("The workbook's part is missing.");
			zip.file(WORKBOOK_PART, setNames(wbXml, set, parseXml, serialize));
		}
		if (change.title !== undefined && change.title !== chartFacts(xml, parseXml).title) setTitle(doc, change.title);
		if (change.colors || change.labels !== undefined || change.legend || change.axes || change.map) setChartExLook(doc, change);
		zip.file(name, serialize(doc), { createFolders: false });
		return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
	}
	zip.file(name, editChartXml(xml, change, wb, parseXml, serialize), { createFolders: false });
	// A chart with a relationship to its own embedded copy of the data keeps the relationship: Excel ignores it once the
	// chart no longer points at it (externalData), and the embedded part stays harmless.
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** The facts about one chart in a file. `shapes`: a treemap's or sunburst's shapes as Ingot draws them, each branch
 *  before the shapes inside it, so each can take a colour of its own. */
export async function chartFactsIn(bytes: Uint8Array, part: string, parseXml: ParseXml, shapes?: { name: string; color: string }[]): Promise<ChartFacts> {
	const zip = await JSZip.loadAsync(bytes);
	const name = Object.keys(zip.files).find((n) => n.replace(/^\//, "").toLowerCase() === part.toLowerCase());
	if (!name) throw new ChartEditError("The chart isn't in the file anymore.");
	const xml = (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "");
	let facts = chartFacts(xml, parseXml);
	const doc = parseXml(xml);
	if (doc.documentElement.namespaceURI !== CX) return facts;
	if (shapes?.length && facts.look && CX_INSIDE.has(cxLayout(doc))) facts = { ...facts, look: { ...facts.look, colors: shapeColours(doc, shapes), shapes: true } };
	// A map keeps Bing's finding of its places, which other cells would leave out of date.
	if (Array.from(doc.getElementsByTagNameNS(CX, "series")).some((x) => x.getAttribute("layoutId") === "regionMap")) return facts;
	const names = await chartNames(zip, parseXml);
	const data = blockOf(chartExRefs(doc).map((f) => names.get(f.toLowerCase())?.textContent?.trim() ?? f));
	const kind = newerKindOf(doc);
	if (data && kind) return { ...facts, kind, data, why: undefined };
	return data ? { ...facts, data, dataOnly: true, why: undefined } : { ...facts, why: "This chart's cells aren't one block, so they can't be changed in Ingot." };
}

// ---------- the newer kinds' data ----------

export const WORKBOOK_PART = "xl/workbook.xml";

/** The workbook's names, by lowercase name: a newer chart's parts name their cells by hidden names (_xlchart.v1.0). */
export async function chartNames(zip: JSZip, parseXml: ParseXml): Promise<Map<string, Element>> {
	const xml = await zip.file(WORKBOOK_PART)?.async("string");
	const out = new Map<string, Element>();
	if (!xml) return out;
	const doc = parseXml(xml.replace(/^\uFEFF/, ""));
	for (const d of Array.from(doc.getElementsByTagNameNS("*", "definedName"))) if (!d.getAttribute("localSheetId")) out.set((d.getAttribute("name") ?? "").toLowerCase(), d);
	return out;
}

/** The references (or names) a newer chart's data and series names use. */
export function chartExRefs(doc: Document): string[] {
	return Array.from(doc.getElementsByTagNameNS(CX, "f")).map((f) => f.textContent?.trim() ?? "").filter(Boolean);
}

/** Kinds that draw one column of numbers. */
const ONE_SERIES = ["waterfall", "funnel", "treemap", "sunburst", "regionMap", "paretoLine"];
/** Kinds that need labels to draw. */
const LABELLED = ["treemap", "sunburst", "regionMap", "funnel", "waterfall"];

/**
 * A newer chart pointed at other cells: leading columns of text label it (several for a treemap's or sunburst's levels),
 * each column of numbers after them is a series, and a first row of text names the series. The cells go in the
 * workbook's hidden names, as Excel keeps them, and in the chart's own copy. Returns the names to set.
 */
export function setChartExData(doc: Document, range: string, wb: Workbook, names: Map<string, Element>, shared: Set<string>): Map<string, string> {
	const g = grid(range, wb);
	const isNum = (r: number, c: number) => typeof g.value(r, c) === "number";
	const cols = Array.from({ length: g.c1 - g.c0 + 1 }, (_, i) => g.c0 + i);
	const corner = g.value(g.r0, g.c0) === null;
	const headRow = g.r1 > g.r0 && (corner || cols.some((c) => typeof g.value(g.r0, c) === "string" && Array.from({ length: g.r1 - g.r0 }, (_, i) => g.r0 + 1 + i).some((r) => isNum(r, c))));
	const dr0 = g.r0 + (headRow ? 1 : 0);
	if (dr0 > g.r1) throw new ChartEditError("Those cells have headings but nothing to chart.");
	const rows = Array.from({ length: g.r1 - dr0 + 1 }, (_, i) => dr0 + i);
	const numeric = cols.map((c) => rows.some((r) => isNum(r, c)));
	const firstNum = numeric.indexOf(true);
	if (firstNum < 0) throw new ChartEditError("Those cells have no numbers to chart.");
	if (numeric.slice(firstNum).includes(false)) throw new ChartEditError("Put the labels in the columns before the numbers.");
	const labelCols = cols.slice(0, firstNum), valueCols = cols.slice(firstNum);

	const region = kid(kid(kid(doc.documentElement, CX, "chart"), CX, "plotArea"), CX, "plotAreaRegion");
	const series = region ? kids(region, CX, "series") : [];
	if (!series.length) throw new ChartEditError("This chart has no series to change.");
	const layouts = series.map((x) => x.getAttribute("layoutId") ?? "");
	if (layouts.some((l) => ONE_SERIES.includes(l)) && valueCols.length !== 1) throw new ChartEditError("This kind of chart draws one column of numbers: pick its labels and one column of numbers.");
	if (layouts.some((l) => LABELLED.includes(l)) && !labelCols.length) throw new ChartEditError("This kind of chart needs a column of labels before the numbers.");
	if (layouts.includes("regionMap")) throw new ChartEditError(MAP_CELLS);
	if (layouts.some((l) => l === "paretoLine") && series.length !== 2) throw new ChartEditError("This chart's series can't be changed in Ingot.");

	const chartData = kid(doc.documentElement, CX, "chartData")!;
	const datas = () => kids(chartData, CX, "data");
	const dataFor = (ser: Element) => datas().find((d) => d.getAttribute("id") === val(kid(ser, CX, "dataId")));
	const set = new Map<string, string>();
	let next = Math.max(-1, ...[...names.keys(), ...chartExRefs(doc).map((f) => f.toLowerCase())].map((n) => Number(/^_xlchart\.v1\.(\d+)$/.exec(n)?.[1] ?? -1))) + 1;
	// A part's cells, in the name it already has or a new one.
	const point = (f: Element | undefined, parent: Element, ref: string) => {
		let el = f;
		if (!el) {
			el = make(doc, CX, "f");
			parent.insertBefore(el, parent.firstChild);
		}
		el.removeAttribute("dir");
		let name = el.textContent?.trim() ?? "";
		// Its own name: one another chart also uses would move that chart too.
		if (!/^_xlchart\./i.test(name) || shared.has(name.toLowerCase()) || set.has(name)) name = `_xlchart.v1.${next++}`;
		while (el.firstChild) el.removeChild(el.firstChild);
		el.appendChild(doc.createTextNode(name));
		set.set(name, ref);
	};
	const ref = (r0: number, c0: number, r1: number, c1: number) => `${quoteSheet(g.sheet)}!$${indexToCol(c0)}$${r0}${r0 === r1 && c0 === c1 ? "" : `:$${indexToCol(c1)}$${r1}`}`;
	const level = (pts: (string | number | null)[], format?: string) => {
		const lvl = make(doc, CX, "lvl", { ptCount: String(pts.length), ...format ? { formatCode: format } : {} });
		pts.forEach((v, i) => { if (v !== null && v !== "") lvl.appendChild(make(doc, CX, "pt", { idx: String(i) }, String(v))); });
		return lvl;
	};

	// The series: each column of numbers has one (the pareto line goes with its columns).
	const main = series.filter((x) => x.getAttribute("layoutId") !== "paretoLine");
	for (const [k, c] of valueCols.entries()) {
		let ser = main[k];
		if (!ser) {
			// Another series like the last, with its own data and Excel's next colour.
			const last = main[main.length - 1]!;
			ser = last.cloneNode(true) as Element;
			for (const x of kids(ser, CX).filter((e) => ["spPr", "dataPt", "dataLabels"].includes(e.localName))) drop(x);
			const data = dataFor(last)!.cloneNode(true) as Element;
			const id = String(Math.max(...datas().map((d) => Number(d.getAttribute("id") ?? 0))) + 1);
			data.setAttribute("id", id);
			for (const f of Array.from(data.getElementsByTagNameNS(CX, "f"))) { while (f.firstChild) f.removeChild(f.firstChild); }
			chartData.appendChild(data);
			kid(ser, CX, "dataId")?.setAttribute("val", id);
			ser.setAttribute("formatIdx", String(k));
			// Its own id: Excel tells series apart by it.
			if (ser.hasAttribute("uniqueId")) ser.setAttribute("uniqueId", `{${crypto.randomUUID().toUpperCase()}}`);
			last.parentNode!.insertBefore(ser, last.nextSibling);
			main.push(ser);
		}
		const data = dataFor(ser);
		if (!data) throw new ChartEditError("This chart's data can't be changed in Ingot.");
		// Its labels: the leaf column first, as Excel keeps a treemap's levels.
		let cat = kids(data, CX, "strDim").find((d) => d.getAttribute("type") === "cat");
		if (labelCols.length) {
			if (!cat) {
				cat = make(doc, CX, "strDim", { type: "cat" });
				data.insertBefore(cat, data.firstChild);
			}
			for (const l of kids(cat, CX, "lvl")) drop(l);
			point(kid(cat, CX, "f"), cat, ref(dr0, labelCols[0]!, g.r1, labelCols[labelCols.length - 1]!));
			for (const lc of [...labelCols].reverse()) cat.appendChild(level(rows.map((r) => g.text(r, lc))));
		} else drop(cat);
		const num = kids(data, CX, "numDim")[0];
		if (!num) throw new ChartEditError("This chart's data can't be changed in Ingot.");
		for (const l of kids(num, CX, "lvl")) drop(l);
		point(kid(num, CX, "f"), num, ref(dr0, c, g.r1, c));
		num.appendChild(level(rows.map((r) => { const v = g.value(r, c); return typeof v === "number" ? v : null; }), g.format(dr0, c)));
		// Its name, from the first row.
		const owners = [ser, ...series.filter((x) => x.getAttribute("layoutId") === "paretoLine" && x.getAttribute("ownerIdx") === String(series.indexOf(ser)))];
		for (const o of owners) {
			// The name it had, kept for the new cells.
			const old = kid(kid(kid(o, CX, "tx"), CX, "txData"), CX, "f")?.textContent?.trim() ?? "";
			drop(kid(o, CX, "tx"));
			if (headRow) {
				const f = make(doc, CX, "f", {}, old);
				const tx = make(doc, CX, "tx", {}, make(doc, CX, "txData", {}, f, make(doc, CX, "v", {}, g.text(g.r0, c))));
				o.insertBefore(tx, o.firstChild);
				point(f, f.parentNode as Element, ref(g.r0, c, g.r0, c));
			}
		}
	}
	// Series past the columns go, with their data.
	for (const ser of main.slice(valueCols.length)) {
		const data = dataFor(ser);
		drop(ser);
		if (data && !kids(region!, CX, "series").some((x) => dataFor(x) === data)) drop(data);
	}
	return set;
}

/** The workbook's part with hidden names pointed at new cells (made when new). */
export function setNames(xml: string, set: Map<string, string>, parseXml: ParseXml, serialize: SerializeXml): string {
	const doc = parseXml(xml.replace(/^\uFEFF/, ""));
	const root = doc.documentElement, ns = root.namespaceURI;
	let list = Array.from(root.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "definedNames");
	if (!list) {
		list = doc.createElementNS(ns, "definedNames");
		// After the sheets, where the schema puts it.
		const after = Array.from(root.childNodes).find((n) => n.nodeType === 1 && ["calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"].includes((n as Element).localName));
		root.insertBefore(list, after ?? null);
	}
	const have = new Map(Array.from(list.childNodes).filter((n): n is Element => n.nodeType === 1 && !(n as Element).getAttribute("localSheetId")).map((d) => [(d.getAttribute("name") ?? "").toLowerCase(), d]));
	for (const [name, ref] of set) {
		let d = have.get(name.toLowerCase());
		if (!d) {
			d = doc.createElementNS(ns, "definedName");
			d.setAttribute("name", name);
			d.setAttribute("hidden", "1");
			list.appendChild(d);
		}
		while (d.firstChild) d.removeChild(d.firstChild);
		d.appendChild(doc.createTextNode(ref));
	}
	return serialize(doc);
}

// ---------- the look ----------

/** Where each part goes in a series, for the parts the look adds: the parts the schema puts after them. */
const AFTER_SPPR = ["invertIfNegative", "pictureOptions", "marker", "explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst"];
const AFTER_DPT = ["dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst"];
const AFTER_DLBLS = AFTER_DPT.slice(1);
const AFTER_AXIS_TITLE = ["numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt", "crossBetween", "auto", "lblAlgn", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "dispUnits", "extLst"];
/** Kinds whose series are lines, coloured by their outline rather than a fill. */
const LINES = ["lineChart", "scatterChart", "radarChart", "stockChart"];
const ROUND_GROUPS = ["pieChart", "pie3DChart", "doughnutChart", "ofPieChart"];
const LEGEND_POS: Record<Exclude<LegendPlace, "none">, string> = { right: "r", bottom: "b", top: "t", left: "l" };
const FILLS = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

function allSeries(doc: Document): { ser: Element; group: Element }[] {
	return (plotGroups(doc)?.groups ?? []).flatMap((group) => kids(group, C, "ser").map((ser) => ({ ser, group })));
}

/** A pie's slices take their own colours: one round chart of one series. */
function slicesOf(doc: Document): { ser: Element; count: number; names: string[] } | null {
	const groups = plotGroups(doc)?.groups ?? [];
	const ser = groups.length === 1 && ROUND_GROUPS.includes(groups[0]!.localName) ? kids(groups[0]!, C, "ser") : [];
	const one = ser.length === 1 ? ser[0] : undefined;
	if (!one) return null;
	const names = cachedTexts(kid(one, C, "cat"));
	const values = kid(one, C, "val");
	const target = parseTarget((values?.getElementsByTagNameNS(C, "f")[0]?.textContent ?? "").replace(/\$/g, ""));
	const cells = target ? (target.end.row - target.start.row + 1) * (target.end.col - target.start.col + 1) : 0;
	const count = Number(val(values?.getElementsByTagNameNS(C, "ptCount")[0])) || cells || names.length;
	return { ser: one, count, names };
}

function cachedTexts(el: Element | undefined): string[] {
	const out: string[] = [];
	if (!el) return out;
	for (const pt of Array.from(el.getElementsByTagNameNS(C, "pt"))) out[Number(pt.getAttribute("idx")) || 0] = kid(pt, C, "v")?.textContent ?? "";
	return Array.from(out, (t) => t ?? "");
}

function seriesName(ser: Element, i: number): string {
	const tx = kid(ser, C, "tx");
	return cachedTexts(tx)[0] ?? (kid(tx, C, "v")?.textContent || `Series ${i + 1}`);
}

/** The colour a look element sets, as "#rrggbb", or "" when it leaves it to Excel. */
function colorIn(spPr: Element | undefined, line: boolean): string {
	return hexOf(kid(line ? kid(spPr, A, "ln") : spPr, A, "solidFill"));
}

function hexOf(fill: Element | undefined): string {
	const v = kid(fill, A, "srgbClr")?.getAttribute("val");
	return v && /^[0-9A-Fa-f]{6}$/.test(v) ? `#${v.toLowerCase()}` : "";
}

/** Puts a solid colour ("#rrggbb", or a fill to copy) into an <a:spPr> (or its outline, for a line), in place of the
 *  fill it had. */
function paint(doc: Document, spPr: Element, color: string | Element, line: boolean): void {
	let holder = spPr;
	if (line) {
		let ln = kid(spPr, A, "ln");
		// A line set to no line stays hidden: a scatter chart of markers alone.
		if (ln && kid(ln, A, "noFill")) return;
		if (!ln) {
			ln = make(doc, A, "ln");
			insertBefore(spPr, ln, ["effectLst", "effectDag", "scene3d", "sp3d", "extLst"]);
		}
		holder = ln;
	}
	for (const k of kids(holder, A)) if (FILLS.includes(k.localName)) drop(k);
	const fill = typeof color === "string" ? make(doc, A, "solidFill", {}, make(doc, A, "srgbClr", { val: color.replace("#", "").toUpperCase() })) : color.cloneNode(true) as Element;
	insertBefore(holder, fill, line ? ["prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"] : ["ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"]);
}

/** Colours a series: its fill, or for a line its outline and the markers it draws. */
function paintSeries(doc: Document, ser: Element, group: Element, color: string | Element): void {
	const line = LINES.includes(group.localName);
	paint(doc, spPrOf(doc, ser, AFTER_SPPR), color, line);
	// A line's markers take its colour too, where they're drawn.
	const marker = kid(ser, C, "marker");
	if (line && marker && val(kid(marker, C, "symbol")) !== "none") {
		const spPr = spPrOf(doc, marker, ["extLst"]);
		paint(doc, spPr, color, false);
		paint(doc, spPr, color, true);
	}
}

function spPrOf(doc: Document, parent: Element, after: string[]): Element {
	let spPr = kid(parent, C, "spPr");
	if (!spPr) {
		spPr = make(doc, C, "spPr");
		insertBefore(parent, spPr, after);
	}
	return spPr;
}

/** Shows values on a series' points, or not. */
function labelSeries(doc: Document, ser: Element, on: boolean): void {
	const old = kid(ser, C, "dLbls");
	if (!on) {
		drop(old);
		return;
	}
	const showVal = old && !kid(old, C, "delete") ? kid(old, C, "showVal") : undefined;
	if (showVal) {
		showVal.setAttribute("val", "1");
		return;
	}
	const fresh = make(doc, C, "dLbls", {}, ...["showLegendKey", "showVal", "showCatName", "showSerName", "showPercent", "showBubbleSize"].map((n) => make(doc, C, n, { val: n === "showVal" ? "1" : "0" })));
	if (old) ser.replaceChild(fresh, old);
	else insertBefore(ser, fresh, AFTER_DLBLS);
}

function labelsShown(doc: Document): boolean {
	const series = allSeries(doc);
	return series.length > 0 && series.every(({ ser, group }) => {
		const own = kid(ser, C, "dLbls") ?? kid(group, C, "dLbls");
		return !!own && !kid(own, C, "delete") && val(kid(own, C, "showVal")) === "1";
	});
}

/** The chart's value axis and category axis (for a scatter chart, its up-and-down and its along axes). */
function axesOf(doc: Document): { value?: Element; category?: Element } {
	const plot = plotGroups(doc);
	const group = plot?.groups.find((g) => kids(g, C, "axId").length >= 2);
	if (!plot || !group) return {};
	const ids = kids(group, C, "axId").map(val);
	const axes = kids(plot.area, C).filter((a) => AXES.includes(a.localName) && ids.includes(val(kid(a, C, "axId"))));
	const values = axes.filter((a) => a.localName === "valAx");
	if (values.length === 2) {
		const upright = (a: Element) => ["l", "r"].includes(val(kid(a, C, "axPos")) ?? "");
		return { value: values.find(upright) ?? values[1], category: values.find((a) => !upright(a)) ?? values[0] };
	}
	return { value: values[0], category: axes.find((a) => a.localName === "catAx" || a.localName === "dateAx") };
}

function lookOf(doc: Document): ChartLook {
	const slices = slicesOf(doc);
	let colors: ChartLook["colors"];
	if (slices) {
		const points = new Map(kids(slices.ser, C, "dPt").map((p) => [Number(val(kid(p, C, "idx"))), p]));
		colors = Array.from({ length: slices.count }, (_, i) => ({ name: slices.names[i] || `Slice ${i + 1}`, color: colorIn(kid(points.get(i), C, "spPr"), false) }));
	} else {
		colors = allSeries(doc).map(({ ser, group }, i) => ({ name: seriesName(ser, i), color: hexOf(colourOf(ser, group)) }));
	}
	const legend = kid(kid(doc.documentElement, C, "chart"), C, "legend");
	const pos = legend ? val(kid(legend, C, "legendPos")) ?? "r" : null;
	const place: LegendPlace = pos === null ? "none" : pos === "b" ? "bottom" : pos === "t" ? "top" : pos === "l" ? "left" : "right";
	const { value, category } = axesOf(doc);
	const scaling = kid(value, C, "scaling");
	const axes = value ? {
		min: val(kid(scaling, C, "min")) ?? "", max: val(kid(scaling, C, "max")) ?? "",
		catTitle: titleText(kid(category, C, "title")), valTitle: titleText(kid(value, C, "title")),
	} : null;
	const plot = plotGroups(doc);
	const only = plot?.groups.length === 1 ? plot.groups[0]! : null;
	const grouping = only && ["barChart", "lineChart", "areaChart"].includes(only.localName) ? val(kid(only, C, "grouping")) ?? "standard" : null;
	const stacking: Stacking | undefined = grouping === null ? undefined : grouping === "stacked" || grouping === "percentStacked" ? grouping : "clustered";
	const series = allSeries(doc).map((x) => x.ser);
	const trendline = only && canTrend(only) && series.length ? series.every((ser) => kids(ser, C, "trendline").length > 0) : undefined;
	return { colors, slices: !!slices, labels: labelsShown(doc), legend: place, axes, ...(stacking ? { stacking } : {}), ...(trendline !== undefined ? { trendline } : {}) };
}

/** Excel draws trendlines on unstacked column, bar, line and scatter charts. */
function canTrend(group: Element): boolean {
	if (group.localName === "scatterChart") return true;
	const g = val(kid(group, C, "grouping")) ?? "standard";
	return (group.localName === "barChart" || group.localName === "lineChart") && g !== "stacked" && g !== "percentStacked";
}

/** Sets a column, bar, line or area chart's stacking, as Excel's chart kinds do: bars stacked overlap fully, and a 100%
 *  chart's value axis shows percents. */
function setStacking(doc: Document, stacking: Stacking): void {
	const plot = plotGroups(doc);
	const group = plot?.groups.length === 1 ? plot.groups[0]! : null;
	if (!plot || !group || !["barChart", "lineChart", "areaChart"].includes(group.localName)) throw new ChartEditError("Only column, bar, line and area charts stack.");
	const bars = group.localName === "barChart";
	const was = val(kid(group, C, "grouping")) ?? "standard";
	const now = stacking === "clustered" ? (bars ? "clustered" : "standard") : stacking;
	if (was === now) return;
	let grouping = kid(group, C, "grouping");
	if (!grouping) {
		grouping = make(doc, C, "grouping");
		insertBefore(group, grouping, ["varyColors", "ser", "dLbls", "gapWidth", "overlap", "serLines", "dropLines", "hiLowLines", "upDownBars", "marker", "smooth", "axId", "extLst"]);
	}
	grouping.setAttribute("val", now);
	// Bars on top of each other have no outside end: Excel repairs a file that puts labels there.
	if (bars && stacking !== "clustered") for (const pos of Array.from(group.getElementsByTagNameNS(C, "dLblPos"))) if (val(pos) === "outEnd") drop(pos);
	if (bars) {
		drop(kid(group, C, "overlap"));
		insertBefore(group, make(doc, C, "overlap", { val: stacking === "clustered" ? "-27" : "100" }), ["serLines", "axId", "extLst"]);
	}
	// Stacked series can't have trendlines in Excel.
	if (stacking !== "clustered") for (const ser of kids(group, C, "ser")) for (const t of kids(ser, C, "trendline")) drop(t);
	const { value } = axesOf(doc);
	const fmt = kid(value, C, "numFmt");
	if (stacking === "percentStacked") {
		if (fmt) { fmt.setAttribute("formatCode", "0%"); fmt.setAttribute("sourceLinked", "1"); }
		else if (value) insertBefore(value, make(doc, C, "numFmt", { formatCode: "0%", sourceLinked: "1" }), ["majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"]);
	} else if (was === "percentStacked" && fmt?.getAttribute("formatCode") === "0%") fmt.setAttribute("formatCode", "General");
}

/** A straight trendline on every series, as Excel's Chart Elements › Trendline adds, or none. */
function setTrendlines(doc: Document, on: boolean): void {
	const plot = plotGroups(doc);
	const group = plot?.groups.length === 1 ? plot.groups[0]! : null;
	if (on && (!group || !canTrend(group))) throw new ChartEditError("Excel draws trendlines on column, bar, line and scatter charts that aren't stacked.");
	for (const { ser } of allSeries(doc)) {
		const had = kids(ser, C, "trendline");
		if (!on) { for (const t of had) drop(t); continue; }
		if (had.length) continue;
		const ln = make(doc, A, "ln", { w: "19050", cap: "rnd" }, make(doc, A, "solidFill", {}, make(doc, A, "schemeClr", { val: "accent1" })), make(doc, A, "prstDash", { val: "sysDot" }));
		// Each series' line in its own colour, as Excel draws it, when the series sets one.
		const own = colorIn(kid(ser, C, "spPr"), LINES.includes(group!.localName)) || colorIn(kid(ser, C, "spPr"), false);
		if (own) kid(ln, A, "solidFill")!.replaceChild(make(doc, A, "srgbClr", { val: own.replace("#", "").toUpperCase() }), kid(kid(ln, A, "solidFill"), A, "schemeClr")!);
		else drop(kid(ln, A, "solidFill"));
		const t = make(doc, C, "trendline", {}, make(doc, C, "spPr", {}, ln), make(doc, C, "trendlineType", { val: "linear" }), make(doc, C, "dispRSqr", { val: "0" }), make(doc, C, "dispEq", { val: "0" }));
		insertBefore(ser, t, ["errBars", "cat", "val", "xVal", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst"]);
	}
}

/** A new scatter chart's series as Excel's "Scatter" draws them: markers, no lines. */
export function markersOnly(doc: Document): void {
	for (const ser of Array.from(doc.getElementsByTagNameNS(C, "ser"))) {
		if (!kid(ser, C, "spPr")) insertBefore(ser, make(doc, C, "spPr", {}, make(doc, A, "ln", { w: "25400", cap: "rnd" }, make(doc, A, "noFill"), make(doc, A, "round"))), AFTER_SPPR);
		if (!kid(ser, C, "marker")) insertBefore(ser, make(doc, C, "marker", {}, make(doc, C, "symbol", { val: "circle" }), make(doc, C, "size", { val: "5" })), AFTER_SPPR.slice(AFTER_SPPR.indexOf("marker") + 1));
		if (!kid(ser, C, "smooth")) insertBefore(ser, make(doc, C, "smooth", { val: "0" }), ["bubbleSize", "bubble3D", "extLst"]);
	}
}

function setLook(doc: Document, change: ChartChange, look: ChartLook): void {
	if (change.colors) {
		const slices = slicesOf(doc);
		if (slices) {
			const points = new Map(kids(slices.ser, C, "dPt").map((p) => [Number(val(kid(p, C, "idx"))), p]));
			change.colors.forEach((color, i) => {
				if (!color || i >= slices.count) return;
				let point = points.get(i);
				if (!point) {
					point = make(doc, C, "dPt", {}, make(doc, C, "idx", { val: String(i) }), make(doc, C, "bubble3D", { val: "0" }));
					// Points go in order of their idx, after any before them.
					const next = kids(slices.ser, C, "dPt").find((p) => Number(val(kid(p, C, "idx"))) > i);
					slices.ser.insertBefore(point, next ?? kids(slices.ser).find((k) => AFTER_DPT.includes(k.localName)) ?? null);
				}
				paint(doc, spPrOf(doc, point, ["pictureOptions", "extLst"]), color, false);
			});
		} else {
			allSeries(doc).forEach(({ ser, group }, i) => {
				const color = change.colors![i];
				if (color) paintSeries(doc, ser, group, color);
			});
		}
	}
	if (change.labels !== undefined && change.labels !== look.labels) {
		for (const group of plotGroups(doc)?.groups ?? []) drop(kid(group, C, "dLbls"));
		for (const { ser } of allSeries(doc)) labelSeries(doc, ser, change.labels);
	}
	if (change.legend && change.legend !== look.legend) setLegend(doc, change.legend);
	if (change.axes) setAxes(doc, change.axes, look);
}

/** A series' own colour: its fill or line, or its markers' when it's markers alone. */
function colourOf(ser: Element, group: Element): Element | undefined {
	const spPr = kid(ser, C, "spPr");
	if (!LINES.includes(group.localName)) return kid(spPr, A, "solidFill");
	const ln = kid(spPr, A, "ln");
	return ln && kid(ln, A, "noFill") ? kid(kid(kid(ser, C, "marker"), C, "spPr"), A, "solidFill") : kid(ln, A, "solidFill");
}

/**
 * Gives a chart made again as another kind the look its old part had, as Excel's Change Chart Type keeps it: each
 * series' colour, its data labels, the legend, and the axes' titles and limits, where the new kind has them.
 */
export function carryLook(from: Document, to: Document): void {
	const olds = allSeries(from), news = allSeries(to);
	const round = (x: { group: Element }[]) => x.length > 0 && ROUND_GROUPS.includes(x[0]!.group.localName);
	const kind = news[0] ? kindOf(news[0].group) ?? "line" : null;
	if (!kind) return;
	// A pie's colours are its slices', not its series'.
	const alike = round(olds) === round(news);
	// The same cells keep their look (a scatter chart may take the first series as its X values); other cells, by place.
	const valuesOf = (ser: Element) => (kid(ser, C, "val") ?? kid(ser, C, "yVal"))?.getElementsByTagNameNS(C, "f")[0]?.textContent ?? "";
	const cells = new Map(olds.map((o) => [valuesOf(o.ser), o]));
	const same = news.some((n) => cells.has(valuesOf(n.ser)));
	news.forEach(({ ser, group }, i) => {
		const old = same ? cells.get(valuesOf(ser)) : olds[i];
		if (!old) return;
		const count = Number(val((kid(ser, C, "val") ?? kid(ser, C, "yVal"))?.getElementsByTagNameNS(C, "ptCount")[0])) || 0;
		const colour = alike && !round(news) ? colourOf(old.ser, old.group) : undefined;
		if (colour) paintSeries(to, ser, group, to.importNode(colour, true));
		const points = alike && round(news) ? kids(old.ser, C, "dPt") : [];
		for (const p of points) {
			if (Number(val(kid(p, C, "idx"))) >= count) continue;
			const copy = to.importNode(p, true);
			for (const k of kids(copy, C)) if (!["idx", "bubble3D", "explosion", "spPr"].includes(k.localName)) drop(k);
			insertBefore(ser, copy, AFTER_DPT);
		}
		const labels = kid(old.ser, C, "dLbls") ?? kid(old.group, C, "dLbls");
		if (!labels) return;
		const copy = to.importNode(labels, true);
		// Labels that show cells of their own need Excel's extension, which names the old series.
		for (const l of kids(copy, C, "dLbl")) if (l.getElementsByTagNameNS(A, "fld").length || Number(val(kid(l, C, "idx"))) >= count) drop(l);
		for (const e of [...Array.from(copy.getElementsByTagNameNS(C, "extLst")), ...round(news) ? [] : Array.from(copy.getElementsByTagNameNS(C, "leaderLines"))]) drop(e);
		fixLabels(copy, kind);
		drop(kid(ser, C, "dLbls"));
		insertBefore(ser, copy, AFTER_DLBLS);
	});
	const chart = kid(to.documentElement, C, "chart")!;
	const legend = kid(kid(from.documentElement, C, "chart"), C, "legend");
	drop(kid(chart, C, "legend"));
	if (legend) {
		const copy = to.importNode(legend, true);
		// Its entries are numbered by series, or by slices on a pie.
		if (!alike || olds.length !== news.length) for (const e of kids(copy, C, "legendEntry")) drop(e);
		drop(kid(copy, C, "extLst"));
		insertBefore(chart, copy, ["plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"]);
	}
	const was = axesOf(from), now = axesOf(to);
	const percents = olds.some(({ group }) => val(kid(group, C, "grouping")) === "percentStacked");
	for (const [a, b, isValue] of [[was.category, now.category, false], [was.value, now.value, true]] as const) {
		if (!a || !b) continue;
		const title = kid(a, C, "title");
		if (title) {
			const copy = to.importNode(title, true);
			drop(kid(b, C, "title"));
			insertBefore(b, copy, AFTER_AXIS_TITLE);
			// Turned the way the new axis runs.
			const body = copy.getElementsByTagNameNS(A, "bodyPr")[0], up = upright(to, b, isValue);
			if (body && up !== upright(from, a, isValue)) {
				if (up) { body.setAttribute("rot", "-5400000"); body.setAttribute("vert", "horz"); } else body.setAttribute("rot", "0");
			}
		}
		// Limits only between axes of numbers, and not from a 100% chart's percents.
		const scale = kid(b, C, "scaling");
		if (percents || !scale || a.localName !== "valAx" || b.localName !== "valAx") continue;
		for (const name of ["max", "min"]) {
			const v = val(kid(kid(a, C, "scaling"), C, name));
			if (v !== null) insertBefore(scale, make(to, C, name, { val: v }), name === "max" ? ["min", "extLst"] : ["extLst"]);
		}
	}
}

function setLegend(doc: Document, place: LegendPlace): void {
	const chart = kid(doc.documentElement, C, "chart")!;
	let legend = kid(chart, C, "legend");
	if (place === "none") {
		drop(legend);
		return;
	}
	if (!legend) {
		legend = make(doc, C, "legend", {}, make(doc, C, "overlay", { val: "0" }));
		insertBefore(chart, legend, ["plotVisOnly", "dispBlanksAs", "showDLblsOverMax", "extLst"]);
	}
	let pos = kid(legend, C, "legendPos");
	if (!pos) {
		pos = make(doc, C, "legendPos");
		legend.insertBefore(pos, legend.firstChild);
	}
	pos.setAttribute("val", LEGEND_POS[place]);
	// A legend placed by hand stays where it was put; a new place means Excel's own layout for it.
	drop(kid(legend, C, "layout"));
}

/** Whether an axis stands up the chart's side: the value axis, unless the bars lie flat; for a scatter chart, as placed. */
function upright(doc: Document, axis: Element, isValue: boolean): boolean {
	const groups = plotGroups(doc)?.groups ?? [];
	if (groups.some((g) => g.localName === "scatterChart" || g.localName === "bubbleChart")) return ["l", "r"].includes(val(kid(axis, C, "axPos")) ?? "");
	const flat = groups.some((g) => val(kid(g, C, "barDir")) === "bar");
	return isValue !== flat;
}

/** A number as an axis limit, or why it isn't one. */
function limit(text: string, name: string): number | null {
	const t = text.trim();
	if (!t) return null;
	const n = Number(t);
	if (!Number.isFinite(n)) throw new ChartEditError(`The ${name} must be a number, or empty for automatic.`);
	return n;
}

function setAxes(doc: Document, change: AxisChange, look: ChartLook): void {
	const { value, category } = axesOf(doc);
	if (!value || !look.axes) throw new ChartEditError("This chart has no axes.");
	const min = change.min !== undefined ? limit(change.min, "minimum") : limit(look.axes.min, "minimum");
	const max = change.max !== undefined ? limit(change.max, "maximum") : limit(look.axes.max, "maximum");
	if (min !== null && max !== null && min >= max) throw new ChartEditError("The minimum must be less than the maximum.");
	if (change.min !== undefined || change.max !== undefined) {
		let scaling = kid(value, C, "scaling");
		if (!scaling) {
			scaling = make(doc, C, "scaling", {}, make(doc, C, "orientation", { val: "minMax" }));
			insertBefore(value, scaling, ["delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "extLst"]);
		}
		for (const [name, n, after] of [["max", max, ["min", "extLst"]], ["min", min, ["extLst"]]] as const) {
			drop(kid(scaling, C, name));
			if (n !== null) insertBefore(scaling, make(doc, C, name, { val: String(n) }), [...after]);
		}
		// A logarithmic axis can't start at zero or below.
		if (kid(scaling, C, "logBase") && ((min !== null && min <= 0) || (max !== null && max <= 0))) throw new ChartEditError("A logarithmic axis needs limits above zero.");
	}
	for (const [axis, text, old] of [[category, change.catTitle, look.axes.catTitle], [value, change.valTitle, look.axes.valTitle]] as const) {
		if (text === undefined || text === old) continue;
		if (!axis) throw new ChartEditError("This chart has no category axis.");
		const was = kid(axis, C, "title");
		if (!text) {
			drop(was);
			continue;
		}
		const title = titleFor(doc, was, text);
		// A new title on an upright axis reads upwards, as Excel writes it.
		const bodyPr = title.getElementsByTagNameNS(A, "bodyPr")[0];
		if (!was && bodyPr && upright(doc, axis, axis === value)) {
			bodyPr.setAttribute("rot", "-5400000");
			bodyPr.setAttribute("vert", "horz");
		}
		if (was) axis.replaceChild(title, was);
		else insertBefore(axis, title, AFTER_AXIS_TITLE);
	}
}

// ---------- the newer kinds' look ----------

const cxKids = (el: Element | undefined, name: string): Element[] => (el ? kids(el, CX, name) : []);
const cxKid = (el: Element | undefined, name: string): Element | undefined => cxKids(el, name)[0];

/** Puts `el` in `parent` where the schema's order wants it: before the first child named in `before`. */
function placeCx(parent: Element, el: Element, before: string[]): void {
	parent.insertBefore(el, kids(parent).find((k) => before.includes(k.localName)) ?? null);
}

// The orders of a series' children, a data label's and an axis's.
const CX_AFTER_SPPR = ["valueColors", "valueColorPositions", "dataPt", "dataLabels", "dataId", "layoutPr", "axisId", "extLst"];
const CX_AFTER_LABELS = ["dataId", "layoutPr", "axisId", "extLst"];
const CX_AFTER_VISIBILITY = ["separator", "dataLabel", "dataLabelHidden", "extLst"];
const CX_AFTER_TITLE = ["units", "majorGridlines", "minorGridlines", "majorTickMarks", "minorTickMarks", "tickLabels", "numFmt", "spPr", "txPr", "extLst"];
/** Kinds drawn in a colour per series; a treemap and sunburst colour by branch, and a map by value. */
const CX_COLOURED = new Set(["boxWhisker", "clusteredColumn", "funnel", "waterfall"]);
/** Kinds with a value axis. */
const CX_AXES = new Set(["boxWhisker", "clusteredColumn", "funnel", "waterfall"]);
/** Kinds whose labels sit inside their shapes and name their categories. */
const CX_INSIDE = new Set(["treemap", "sunburst"]);

/** A newer chart's series, but the line a pareto chart adds to its columns. */
function cxSeries(doc: Document): Element[] {
	return Array.from(doc.getElementsByTagNameNS(CX, "series")).filter((s) => s.getAttribute("layoutId") !== "paretoLine");
}
const cxLayout = (doc: Document): string => cxSeries(doc)[0]?.getAttribute("layoutId") ?? "";

function cxAxes(doc: Document): { cat?: Element; val?: Element } {
	const all = Array.from(doc.getElementsByTagNameNS(CX, "axis"));
	return { cat: all.find((a) => cxKid(a, "catScaling")), val: all.find((a) => cxKid(a, "valScaling")) };
}

function cxAxisTitle(ax: Element | undefined): string {
	const t = cxKid(ax, "title");
	const v = cxKid(cxKid(cxKid(t, "tx"), "txData"), "v");
	return v ? v.textContent ?? "" : Array.from(t?.getElementsByTagNameNS(A, "t") ?? []).map((x) => x.textContent).join("");
}

const MAP_CELLS = "A map's cells and places can't be changed in Ingot: Excel finds the places with Bing. Do it in Excel.";
const SCALE = ["minColor", "midColor", "maxColor"];
const CX_AFTER_POSITIONS = ["dataPt", "dataLabels", "dataId", "layoutPr", "axisId", "extLst"];
const CX_AFTER_LAYOUT = ["axisId", "extLst"];
const CX_AFTER_REGION_LABELS = ["visibility", "aggregation", "binning", "geography", "statistics", "subtotals", "extLst"];

/** The "#rrggbb" an spPr's solid fill sets, or "". */
function cxFill(sp: Element | undefined): string {
	const fill = sp ? kids(sp, A, "solidFill")[0] : undefined;
	const c = fill ? kids(fill, A, "srgbClr")[0] : undefined;
	const v = c?.getAttribute("val") ?? "";
	return /^[0-9A-Fa-f]{6}$/.test(v) ? `#${v.toLowerCase()}` : "";
}

/** A series' points coloured on their own, by idx. */
function cxPoints(s: Element | undefined): Map<number, Element> {
	return new Map(cxKids(s, "dataPt").map((p) => [Number(p.getAttribute("idx")), p]));
}

/** A treemap's or sunburst's shapes and the colours the file gives them. */
function shapeColours(doc: Document, shapes: { name: string; color: string }[]): ChartLook["colors"] {
	const points = cxPoints(cxSeries(doc)[0]);
	return shapes.map((x, i) => ({ name: x.name, color: cxFill(cxKid(points.get(i), "spPr")), auto: x.color }));
}

/** A colour scale's colour, as "#rrggbb" when it's set as one, or "". */
function scaleColour(el: Element | undefined): string {
	const c = el ? kids(el, A, "srgbClr")[0] : undefined;
	const v = c?.getAttribute("val") ?? "";
	return /^[0-9A-Fa-f]{6}$/.test(v) ? `#${v.toLowerCase()}` : "";
}

/** Where one of a map's colours sits, as the look shows it. */
function scaleAt(el: Element | undefined): string {
	const num = cxKid(el, "number"), pct = cxKid(el, "percent");
	if (num) return num.getAttribute("val") ?? "";
	if (pct) return `${pct.getAttribute("val") ?? "0"}%`;
	return "";
}

function mapLook(s: Element): MapLook {
	const layout = cxKid(cxKid(s, "layoutPr"), "regionLabelLayout")?.getAttribute("val");
	const vc = cxKid(s, "valueColors"), vp = cxKid(s, "valueColorPositions");
	const scale = vp ? (vp.getAttribute("count") === "3" ? 3 : 2) : cxKid(vc, "midColor") ? 3 : 2;
	return {
		labels: layout === "none" || layout === "showAll" ? layout : "bestFitOnly",
		scale, min: scaleAt(cxKid(vp, "min")), mid: scaleAt(cxKid(vp, "mid")), max: scaleAt(cxKid(vp, "max")),
	};
}

function chartExLook(doc: Document): ChartLook | null {
	const kind = cxLayout(doc);
	if (!kind) return null;
	const series = cxSeries(doc);
	const dl = cxKid(series[0], "dataLabels");
	const pos = cxKid(cxKid(doc.documentElement, "chart"), "legend")?.getAttribute("pos");
	const legend: LegendPlace = pos === undefined ? "none" : pos === "b" ? "bottom" : pos === "t" ? "top" : pos === "l" ? "left" : "right";
	const labels = !!dl && cxKid(dl, "visibility")?.getAttribute("value") !== "0";
	if (kind === "regionMap") {
		const vc = cxKid(series[0], "valueColors");
		const names = ["Lowest values", "Midpoint", "Highest values"];
		return { colors: SCALE.map((t, i) => ({ name: names[i]!, color: scaleColour(cxKid(vc, t)) })), slices: false, labels, legend, axes: null, map: mapLook(series[0]!) };
	}
	const { cat, val } = cxAxes(doc);
	const scaling = cxKid(val, "valScaling");
	const bound = (k: string) => {
		const v = scaling?.getAttribute(k);
		return v && v !== "auto" ? v : "";
	};
	return {
		colors: CX_COLOURED.has(kind) ? series.map((s, i) => ({ name: cxKid(cxKid(cxKid(s, "tx"), "txData"), "v")?.textContent || `Series ${i + 1}`, color: cxFill(cxKid(s, "spPr")) })) : [],
		slices: false,
		labels,
		legend,
		axes: CX_AXES.has(kind) && val ? { min: bound("min"), max: bound("max"), catTitle: cxAxisTitle(cat), valTitle: cxAxisTitle(val) } : null,
	};
}

/** Puts a solid colour into a newer chart's spPr, in place of the fill it had. */
function cxPaint(doc: Document, sp: Element, c: string): void {
	for (const f of kids(sp, A).filter((k) => FILLS.includes(k.localName))) sp.removeChild(f);
	// The fill goes after the shape's geometry, if it has any, as DrawingML orders them.
	const after = kids(sp, A).find((k) => !["xfrm", "custGeom", "prstGeom"].includes(k.localName));
	sp.insertBefore(make(doc, A, "solidFill", {}, make(doc, A, "srgbClr", { val: c.slice(1).toUpperCase() })), after ?? null);
}

/** Colours one shape of a treemap or sunburst: its dataPt, in order of idx, after the colour scale and before the labels. */
function paintShape(doc: Document, s: Element, idx: number, c: string): void {
	let point = cxPoints(s).get(idx);
	if (!point) {
		point = make(doc, CX, "dataPt", { idx: String(idx) });
		const next = cxKids(s, "dataPt").find((p) => Number(p.getAttribute("idx")) > idx);
		if (next) s.insertBefore(point, next);
		else placeCx(s, point, ["dataLabels", "dataId", "layoutPr", "axisId", "extLst"]);
	}
	let sp = cxKid(point, "spPr");
	if (!sp) {
		sp = make(doc, CX, "spPr");
		point.insertBefore(sp, point.firstChild);
	}
	cxPaint(doc, sp, c);
}

/** One end (or the middle) of a map's colour scale: "" for the lowest or highest value, a number, or a percent. */
function scalePosition(doc: Document, tag: "min" | "mid" | "max", text: string): Element {
	const t = text.trim();
	const name = tag === "min" ? "lowest colour" : tag === "mid" ? "midpoint" : "highest colour";
	if (!t) return make(doc, CX, tag, {}, tag === "mid" ? make(doc, CX, "percent", { val: "50" }) : make(doc, CX, "extremeValue"));
	const pct = t.endsWith("%");
	const n = Number(pct ? t.slice(0, -1).trim() : t);
	if (!Number.isFinite(n)) throw new ChartEditError(`The ${name}'s place must be a number or a percent like 50%, or empty for ${tag === "mid" ? "halfway" : `the ${tag === "min" ? "lowest" : "highest"} value`}.`);
	if (pct && (n < 0 || n > 100)) throw new ChartEditError(`The ${name}'s percent must be from 0% to 100%.`);
	return make(doc, CX, tag, {}, make(doc, CX, pct ? "percent" : "number", { val: String(n) }));
}

/** A map's region names and colour scale. */
function setMap(doc: Document, s: Element, change: Partial<MapLook>, colors: (string | null)[] | undefined): void {
	const was = mapLook(s);
	const want: MapLook = { ...was, ...change };
	if (change.labels && change.labels !== was.labels) {
		let lp = cxKid(s, "layoutPr");
		if (!lp) {
			lp = make(doc, CX, "layoutPr");
			placeCx(s, lp, CX_AFTER_LAYOUT);
		}
		let rl = cxKid(lp, "regionLabelLayout");
		if (!rl) {
			rl = make(doc, CX, "regionLabelLayout");
			placeCx(lp, rl, CX_AFTER_REGION_LABELS);
		}
		rl.setAttribute("val", change.labels);
	}
	// The colours: only those picked change; a scale made three colours gets a midpoint between its ends.
	let vc = cxKid(s, "valueColors");
	const fill = [...(colors ?? [])];
	if (want.scale === 3 && !cxKid(vc, "midColor") && !fill[1]) {
		const lo = fill[0] || scaleColour(cxKid(vc, "minColor")), hi = fill[2] || scaleColour(cxKid(vc, "maxColor"));
		if (lo && hi) fill[1] = mix(lo, hi);
	}
	if (fill.some((c) => c)) {
		if (!vc) {
			vc = make(doc, CX, "valueColors");
			placeCx(s, vc, ["valueColorPositions", ...CX_AFTER_POSITIONS]);
		}
		SCALE.forEach((t, i) => {
			const c = fill[i];
			if (!c) return;
			if (!/^#[0-9a-f]{6}$/i.test(c)) throw new ChartEditError(`"${c}" isn't a colour.`);
			const old = cxKid(vc, t);
			const el = make(doc, CX, t, {}, make(doc, A, "srgbClr", { val: c.slice(1).toUpperCase() }));
			if (old) vc!.replaceChild(el, old);
			else placeCx(vc!, el, SCALE.slice(i + 1));
		});
	}
	// The places: written whole, as Excel writes them, once any of them (or the number of colours) changes.
	if (want.scale !== was.scale || want.min !== was.min || want.mid !== was.mid || want.max !== was.max) {
		const vp = make(doc, CX, "valueColorPositions", { count: String(want.scale) }, scalePosition(doc, "min", want.min));
		if (want.scale === 3) vp.appendChild(scalePosition(doc, "mid", want.mid));
		vp.appendChild(scalePosition(doc, "max", want.max));
		const old = cxKid(s, "valueColorPositions");
		if (old) s.replaceChild(vp, old);
		else placeCx(s, vp, CX_AFTER_POSITIONS);
	}
}

/** Halfway between two "#rrggbb" colours. */
function mix(a: string, b: string): string {
	const ch = (h: string, i: number) => parseInt(h.slice(1 + i * 2, 3 + i * 2), 16);
	return "#" + [0, 1, 2].map((i) => Math.round((ch(a, i) + ch(b, i)) / 2).toString(16).padStart(2, "0")).join("");
}

function setChartExLook(doc: Document, change: ChartChange): void {
	const kind = cxLayout(doc);
	if (!kind) throw new ChartEditError("Only the title of this kind of chart can be changed in Ingot.");
	const series = cxSeries(doc);
	const isMap = kind === "regionMap";
	if (change.map && !isMap) throw new ChartEditError("Only a map has region names and a colour scale.");
	if (isMap) {
		if (change.map || change.colors) setMap(doc, series[0]!, change.map ?? {}, change.colors);
	} else {
		change.colors?.forEach((c, i) => {
			if (!c) return;
			if (!/^#[0-9a-f]{6}$/i.test(c)) throw new ChartEditError(`"${c}" isn't a colour.`);
			// A treemap's or sunburst's colours are its shapes', numbered through the tree.
			if (CX_INSIDE.has(kind)) return series[0] && paintShape(doc, series[0], i, c);
			const s = series[i];
			if (!s || !CX_COLOURED.has(kind)) return;
			let sp = cxKid(s, "spPr");
			if (!sp) {
				sp = make(doc, CX, "spPr");
				placeCx(s, sp, CX_AFTER_SPPR);
			}
			cxPaint(doc, sp, c);
		});
	}
	if (change.labels !== undefined) {
		for (const s of series) {
			let dl = cxKid(s, "dataLabels");
			if (!dl) {
				if (!change.labels) continue;
				// A map's values sit on their regions, where Excel puts them.
				dl = make(doc, CX, "dataLabels", isMap ? {} : { pos: CX_INSIDE.has(kind) ? "inEnd" : "outEnd" });
				placeCx(s, dl, CX_AFTER_LABELS);
			}
			let v = cxKid(dl, "visibility");
			if (!v) {
				v = make(doc, CX, "visibility", { seriesName: "0", categoryName: CX_INSIDE.has(kind) ? "1" : "0", value: "0" });
				placeCx(dl, v, CX_AFTER_VISIBILITY);
			}
			v.setAttribute("value", change.labels ? "1" : "0");
		}
	}
	if (change.legend) {
		const chart = cxKid(doc.documentElement, "chart")!;
		const lg = cxKid(chart, "legend");
		if (change.legend === "none") {
			if (lg) chart.removeChild(lg);
		} else if (lg) lg.setAttribute("pos", LEGEND_POS[change.legend]);
		else placeCx(chart, make(doc, CX, "legend", { pos: LEGEND_POS[change.legend], align: "ctr", overlay: "0" }), ["extLst"]);
	}
	if (change.axes && Object.keys(change.axes).length) {
		const { cat, val } = cxAxes(doc);
		if (!val || !CX_AXES.has(kind)) throw new ChartEditError("This kind of chart has no value axis.");
		const scaling = cxKid(val, "valScaling")!;
		for (const k of ["min", "max"] as const) {
			const v = change.axes[k]?.trim();
			if (v === undefined) continue;
			if (v === "") scaling.removeAttribute(k);
			else if (!Number.isFinite(Number(v))) throw new ChartEditError(`The value axis ${k}imum must be a number.`);
			else scaling.setAttribute(k, String(Number(v)));
		}
		for (const [ax, t] of [[cat, change.axes.catTitle], [val, change.axes.valTitle]] as const) {
			if (!ax || t === undefined) continue;
			const old = cxKid(ax, "title");
			if (old) ax.removeChild(old);
			if (t !== "") placeCx(ax, make(doc, CX, "title", {}, make(doc, CX, "tx", {}, make(doc, CX, "txData", {}, make(doc, CX, "v", {}, t)))), CX_AFTER_TITLE);
		}
	}
}
