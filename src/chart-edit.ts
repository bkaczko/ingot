// Changes an Excel chart's title, kind, data and look, in the chart's own part of the file. Everything else in the chart
// (its fonts, number formats, other settings) is kept, so the file opens in Excel as the same chart with those changes.
// Kinds change only between Excel's flat column, bar, line, area, pie and doughnut charts, with one kind per chart;
// data changes only for those too. The look (series colours, data labels, legend, axis limits and titles) changes for
// any of Excel's classic charts. The title of any chart can change, the newer kinds' (treemap, waterfall…) included.
import JSZip from "jszip";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { indexToCol, parseTarget } from "./xlsx";
import type { Workbook } from "./xlsx";

const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const CX = "http://schemas.microsoft.com/office/drawing/2014/chartex";

export type ChartKind = "column" | "bar" | "line" | "area" | "pie" | "doughnut";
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
	kind?: ChartKind;
	/** The cells to chart, as "Budget!A1:C4": series down the columns or along the rows, as Excel picks them. */
	data?: string;
	/** A colour ("#rrggbb") for each series, or each slice of a pie; null leaves one as it is. */
	colors?: (string | null)[];
	/** Values shown on the points, or not. */
	labels?: boolean;
	legend?: LegendPlace;
	axes?: AxisChange;
}

/** A chart's look, as it is in the file. */
export interface ChartLook {
	/** Each series (or each slice, for a pie) and its colour: "#rrggbb" as the file sets it, or "" for Excel's own. */
	colors: { name: string; color: string }[];
	/** Whether `colors` are a pie's slices. */
	slices: boolean;
	labels: boolean;
	legend: LegendPlace;
	/** null for a chart without axes (a pie). */
	axes: { min: string; max: string; catTitle: string; valTitle: string } | null;
}

/** What can be changed about a chart, as it is in the file. */
export interface ChartFacts {
	title: string;
	/** null when its kind and data can't be changed here (a combined, 3-D, scatter or newer kind of chart). */
	kind: ChartKind | null;
	/** The cells it charts, when they form one block; "" when they don't. */
	data: string;
	/** Why the kind and data can't be changed, when they can't. */
	why?: string;
	/** null for the newer kinds of chart, whose look Ingot doesn't change. */
	look: ChartLook | null;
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
	const ts = Array.from(title.getElementsByTagNameNS(A, "p")).map((p) => Array.from(p.getElementsByTagNameNS(A, "t")).map((t) => t.textContent ?? "").join(""));
	if (ts.length) return ts.join("\n");
	return Array.from(title.getElementsByTagNameNS(C, "v")).concat(Array.from(title.getElementsByTagNameNS(CX, "v"))).map((v) => v.textContent ?? "").join("");
}

function quoteSheet(name: string): string {
	return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** The block of cells a chart's series cover, when they're one block. */
function dataOf(group: Element): string {
	const refs: { sheet: string; r0: number; c0: number; r1: number; c1: number }[] = [];
	for (const ser of kids(group, C, "ser")) {
		for (const part of ["tx", "cat", "val"]) {
			const f = kid(ser, C, part)?.getElementsByTagNameNS(C, "f")[0]?.textContent;
			if (!f) continue;
			const t = parseTarget(f.replace(/\$/g, ""));
			// Not one block of one sheet of this workbook: several ranges, or cells in another workbook ([1]Data!A1).
			if (!t?.sheet || f.includes(",") || t.sheet.startsWith("[")) return "";
			refs.push({ sheet: t.sheet, r0: t.start.row, c0: t.start.col, r1: t.end.row, c1: t.end.col });
		}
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
	const doc = parseXml(xml);
	if (doc.documentElement.namespaceURI === CX) {
		return { title: titleText(kid(kid(doc.documentElement, CX, "chart"), CX, "title")), kind: null, data: "", why: "Only the title of this kind of chart can be changed in Ingot.", look: null };
	}
	const chart = kid(doc.documentElement, C, "chart");
	const title = titleText(kid(chart, C, "title"));
	const plot = plotGroups(doc);
	const group = plot?.groups.length === 1 ? plot.groups[0]! : null;
	const kind = group ? kindOf(group) : null;
	const look = plot?.groups.length ? lookOf(doc) : null;
	if (!group || !kind) {
		const why = (plot?.groups.length ?? 0) > 1 ? "This chart combines kinds, so its kind and data can't be changed in Ingot." : "This kind of chart's kind and data can't be changed in Ingot.";
		return { title, kind: null, data: "", why, look };
	}
	return { title, kind, data: dataOf(group), look };
}

// ---------- the title ----------

function setTitle(doc: Document, text: string): void {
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
		for (const k of kids(old)) if (k.localName !== "tx") title.appendChild(k.cloneNode(true));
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

function fixLabels(el: Element, kind: ChartKind): void {
	for (const pos of Array.from(el.getElementsByTagNameNS(C, "dLblPos"))) if (!LABEL_POS[kind].includes(val(pos) ?? "")) drop(pos);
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
		else if (name === "ser") kids(old, C, "ser").forEach((s, i) => group.appendChild(reshapeSeries(doc, s, kind, round !== wasRound, i)));
		else if (name === "dLbls") for (const d of keep("dLbls")) { fixLabels(d, kind); group.appendChild(d); }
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
function reshapeSeries(doc: Document, ser: Element, kind: ChartKind, dropLook: boolean, at: number): Element {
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
			if (name === "dLbls") fixLabels(copy, kind);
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

/** Series from a block of cells, as Excel makes them from a selection: one per column when there are at least as many
 *  rows as columns, else one per row; a first row or column of text names the series and labels the categories. */
export function seriesFrom(g: Grid): { name?: { ref: string; text: string }; cats?: { ref: string; texts: string[]; numbers: boolean; values: (number | null)[]; format: string }; vals: { ref: string; values: (number | null)[]; format: string } }[] {
	const rows = g.r1 - g.r0 + 1, cols = g.c1 - g.c0 + 1;
	const byCol = rows >= cols;
	const isText = (r: number, c: number) => typeof g.value(r, c) === "string";
	const blank = (r: number, c: number) => g.value(r, c) === null;
	// The corner blank, or text across the first row (down the first column), means it holds headings.
	const corner = blank(g.r0, g.c0);
	let headRow = rows > 1 && (corner || Array.from({ length: cols - 1 }, (_, i) => g.c0 + 1 + i).some((c) => isText(g.r0, c)));
	let headCol = cols > 1 && (corner || Array.from({ length: rows - 1 }, (_, i) => g.r0 + 1 + i).some((r) => isText(r, g.c0)));
	if (cols === 1 && rows > 1 && isText(g.r0, g.c0)) headRow = true;
	if (rows === 1 && cols > 1 && isText(g.r0, g.c0)) headCol = true;
	const ref = (ra: number, ca: number, rb: number, cb: number) => `${quoteSheet(g.sheet)}!$${indexToCol(ca)}$${ra}${ra === rb && ca === cb ? "" : `:$${indexToCol(cb)}$${rb}`}`;
	const dr0 = g.r0 + (headRow ? 1 : 0), dc0 = g.c0 + (headCol ? 1 : 0);
	if (dr0 > g.r1 || dc0 > g.c1) throw new ChartEditError("Those cells have headings but no values to chart.");
	const out: ReturnType<typeof seriesFrom> = [];
	const lines = byCol ? Array.from({ length: g.c1 - dc0 + 1 }, (_, i) => dc0 + i) : Array.from({ length: g.r1 - dr0 + 1 }, (_, i) => dr0 + i);
	if (lines.length > 255) throw new ChartEditError("A chart can have at most 255 series.");
	const anyNumber = lines.some((line) => (byCol ? Array.from({ length: g.r1 - dr0 + 1 }, (_, i) => g.value(dr0 + i, line)) : Array.from({ length: g.c1 - dc0 + 1 }, (_, i) => g.value(line, dc0 + i))).some((v) => typeof v === "number"));
	if (!anyNumber) throw new ChartEditError("Those cells have no numbers to chart.");
	for (const line of lines) {
		const pts = byCol ? Array.from({ length: g.r1 - dr0 + 1 }, (_, i) => [dr0 + i, line] as const) : Array.from({ length: g.c1 - dc0 + 1 }, (_, i) => [line, dc0 + i] as const);
		const head = byCol ? (headRow ? [g.r0, line] as const : null) : (headCol ? [line, g.c0] as const : null);
		const catCells = byCol ? (headCol ? pts.map(([r]) => [r, g.c0] as const) : null) : (headRow ? pts.map(([, c]) => [g.r0, c] as const) : null);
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

function setData(doc: Document, range: string, wb: Workbook): void {
	const { groups } = plotGroups(doc)!;
	const group = groups[0]!;
	const kind = kindOf(group)!;
	const made = seriesFrom(grid(range, wb));
	const old = kids(group, C, "ser");
	// Series numbers are the chart's own, unique across it.
	for (const [i, s] of made.entries()) {
		const template = old[i] ?? old[old.length - 1];
		const ser = template ? template.cloneNode(true) as Element : make(doc, C, "ser");
		// A new series takes Excel's next colour, not a copy of the last one's.
		if (!old[i]) for (const k of kids(ser, C).filter((x) => ["spPr", "dPt", "dLbls", "trendline", "errBars"].includes(x.localName))) drop(k);
		// Newer Excel's extras name the series (a unique id a copy would share) and its old cells (label ranges), so they go.
		for (const k of kids(ser, C).filter((x) => ["idx", "order", "tx", "cat", "val", "extLst"].includes(x.localName))) drop(k);
		// Points past the new data's end would point at nothing.
		for (const p of kids(ser, C, "dPt")) if (Number(val(kid(p, C, "idx"))) >= s.vals.values.length) drop(p);
		for (const l of kids(ser, C, "dLbls").flatMap((d) => kids(d, C, "dLbl"))) if (Number(val(kid(l, C, "idx"))) >= s.vals.values.length) drop(l);
		ser.insertBefore(make(doc, C, "order", { val: String(i) }), ser.firstChild);
		ser.insertBefore(make(doc, C, "idx", { val: String(i) }), ser.firstChild);
		if (s.name) {
			const tx = make(doc, C, "tx", {}, make(doc, C, "strRef", {}, make(doc, C, "f", {}, s.name.ref), cache(doc, "strCache", [s.name.text])));
			ser.insertBefore(tx, ser.childNodes[2] ?? null);
		}
		const after = SHAPES[kind].ser.slice(SHAPES[kind].ser.indexOf("cat") + 1);
		if (s.cats) {
			const ref = s.cats.numbers
				// Numbers (dates too) as numbers, with their format, as Excel caches them; not as they're shown.
				? make(doc, C, "numRef", {}, make(doc, C, "f", {}, s.cats.ref), cache(doc, "numCache", s.cats.values, s.cats.format))
				: make(doc, C, "strRef", {}, make(doc, C, "f", {}, s.cats.ref), cache(doc, "strCache", s.cats.texts));
			insertBefore(ser, make(doc, C, "cat", {}, ref), after);
		}
		const valEl = make(doc, C, "val", {}, make(doc, C, "numRef", {}, make(doc, C, "f", {}, s.vals.ref), cache(doc, "numCache", s.vals.values, s.vals.format)));
		insertBefore(ser, valEl, SHAPES[kind].ser.slice(SHAPES[kind].ser.indexOf("val") + 1));
		if (i < old.length) group.replaceChild(ser, old[i]!);
		else insertBefore(group, ser, SHAPES[kind].group.slice(SHAPES[kind].group.indexOf("ser") + 1));
	}
	for (const s of old.slice(made.length)) drop(s);
	// The legend's own settings name series by number (slices, on a pie); past the new ones they'd point at nothing.
	const entries = kind === "pie" || kind === "doughnut" ? made[0]?.vals.values.length ?? 0 : made.length;
	const legend = kid(kid(doc.documentElement, C, "chart"), C, "legend");
	if (legend) for (const e of kids(legend, C, "legendEntry")) if (Number(val(kid(e, C, "idx"))) >= entries) drop(e);
	// The file's own copy of the cells (an embedded workbook) no longer matches; Excel reads the cells themselves.
	drop(kid(doc.documentElement, C, "externalData"));
}

/** The chart's part, changed. */
export function editChartXml(xml: string, change: ChartChange, wb: Workbook, parseXml: ParseXml, serialize: SerializeXml): string {
	const doc = parseXml(xml);
	const facts = chartFacts(xml, parseXml);
	if ((change.kind && change.kind !== facts.kind) || change.data) {
		if (!facts.kind) throw new ChartEditError(facts.why ?? "This chart's kind and data can't be changed in Ingot.");
	}
	// Data first, so the series are shaped for the new kind after.
	if (change.data && change.data !== facts.data) setData(doc, change.data, wb);
	if (change.kind && change.kind !== facts.kind) setKind(doc, change.kind);
	if (change.title !== undefined && change.title !== facts.title) setTitle(doc, change.title);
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
	const zip = await JSZip.loadAsync(bytes);
	const name = Object.keys(zip.files).find((n) => n.replace(/^\//, "").toLowerCase() === part.toLowerCase());
	if (!name) throw new ChartEditError("The chart isn't in the file anymore.");
	const xml = (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "");
	zip.file(name, editChartXml(xml, change, wb, parseXml, serialize), { createFolders: false });
	// A chart with a relationship to its own embedded copy of the data keeps the relationship: Excel ignores it once the
	// chart no longer points at it (externalData), and the embedded part stays harmless.
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** The facts about one chart in a file. */
export async function chartFactsIn(bytes: Uint8Array, part: string, parseXml: ParseXml): Promise<ChartFacts> {
	const zip = await JSZip.loadAsync(bytes);
	const name = Object.keys(zip.files).find((n) => n.replace(/^\//, "").toLowerCase() === part.toLowerCase());
	if (!name) throw new ChartEditError("The chart isn't in the file anymore.");
	return chartFacts((await zip.file(name)!.async("string")).replace(/^\uFEFF/, ""), parseXml);
}

// ---------- the look ----------

/** Where each part goes in a series, for the parts the look adds: the parts the schema puts after them. */
const AFTER_SPPR = ["invertIfNegative", "pictureOptions", "marker", "explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst"];
const AFTER_DPT = ["dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst"];
const AFTER_DLBLS = AFTER_DPT.slice(1);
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
	const holder = line ? kid(spPr, A, "ln") : spPr;
	const rgb = kid(kid(holder, A, "solidFill"), A, "srgbClr");
	const v = rgb?.getAttribute("val");
	return v && /^[0-9A-Fa-f]{6}$/.test(v) ? `#${v.toLowerCase()}` : "";
}

/** Puts a solid colour into an <a:spPr> (or its outline, for a line), in place of the fill it had. */
function paint(doc: Document, spPr: Element, color: string, line: boolean): void {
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
	const fill = make(doc, A, "solidFill", {}, make(doc, A, "srgbClr", { val: color.replace("#", "").toUpperCase() }));
	insertBefore(holder, fill, line ? ["prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"] : ["ln", "effectLst", "effectDag", "scene3d", "sp3d", "extLst"]);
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
		colors = allSeries(doc).map(({ ser, group }, i) => ({ name: seriesName(ser, i), color: colorIn(kid(ser, C, "spPr"), LINES.includes(group.localName)) }));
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
	return { colors, slices: !!slices, labels: labelsShown(doc), legend: place, axes };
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
				if (!color) return;
				const line = LINES.includes(group.localName);
				paint(doc, spPrOf(doc, ser, AFTER_SPPR), color, line);
				// A line's markers take its colour too, where they're drawn.
				const marker = kid(ser, C, "marker");
				if (line && marker && val(kid(marker, C, "symbol")) !== "none") {
					const spPr = spPrOf(doc, marker, ["extLst"]);
					paint(doc, spPr, color, false);
					paint(doc, spPr, color, true);
				}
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
		else insertBefore(axis, title, ["numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt", "crossBetween", "auto", "lblAlgn", "lblOffset", "baseTimeUnit", "majorUnit", "majorTimeUnit", "minorUnit", "minorTimeUnit", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "dispUnits", "extLst"]);
	}
}
