// A chart inserted in Ingot, saved into an .ods file as LibreOffice keeps one: an embedded chart object ("Object 1")
// whose series read the sheet's cells, in a frame anchored to a cell. Made from the Excel chart Ingot added to its
// .xlsx copy of the file: column, bar, line, area, pie and doughnut charts.
import JSZip from "jszip";
import type { ParseXml } from "./xlsx";
import { indexToCol, relsPath, resolveTarget } from "./xlsx";
import { chartFacts, isNewerKind } from "./chart-edit";
import type { ChartKind, LegendPlace } from "./chart-edit";

const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const kids = (el: Element | undefined, local: string): Element[] => (el ? Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === local) : []);
const kid = (el: Element | undefined, local: string): Element | undefined => kids(el, local)[0];
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export class OdsChartError extends Error {}

/** A chart new in the edited copy: its sheet (by position), the cells its frame spans (from 1), and its XML. */
export interface NewChart { sheet: number; from: { row: number; col: number }; to: { row: number; col: number }; xml: string }

async function files(data: Uint8Array): Promise<{ zip: JSZip; find: (p: string) => string | undefined; text: (p: string) => Promise<string | null> }> {
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((n, e) => e.dir || names.set(n.replace(/^\//, "").toLowerCase(), n));
	const find = (p: string) => names.get(p.replace(/^\//, "").toLowerCase());
	const text = async (p: string) => { const n = find(p); return n ? (await zip.file(n)!.async("string")).replace(/^\uFEFF/, "") : null; };
	return { zip, find, text };
}

/** The charts in `edited` that `base` (the file as Ingot first read it) didn't have, with their places. */
export async function newCharts(base: Uint8Array, edited: Uint8Array, parseXml: ParseXml): Promise<NewChart[]> {
	const was = await files(base), now = await files(edited);
	const fresh = (path: string) => !was.find(path);
	const rels = async (part: string) => {
		const xml = await now.text(relsPath(part));
		return xml ? Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship")).map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	const wbXml = await now.text("xl/workbook.xml");
	if (!wbXml) return [];
	const wbRels = await rels("xl/workbook.xml");
	const out: NewChart[] = [];
	const sheets = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "sheet"));
	for (const [index, s] of sheets.entries()) {
		const rid = s.getAttributeNS(NS_REL, "id") ?? s.getAttribute("r:id");
		const part = wbRels.find((r) => r.id === rid)?.target;
		if (!part) continue;
		for (const d of (await rels(part)).filter((r) => r.type.endsWith("/drawing"))) {
			const xml = await now.text(d.target);
			if (!xml) continue;
			const drels = await rels(d.target);
			const doc = parseXml(xml);
			for (const anchor of Array.from(doc.documentElement.childNodes).filter((n): n is Element => n.nodeType === 1)) {
				const chart = anchor.getElementsByTagNameNS(C, "chart")[0];
				const target = chart ? drels.find((r) => r.id === (chart.getAttributeNS(NS_REL, "id") ?? chart.getAttribute("r:id")))?.target : undefined;
				if (!target || !fresh(target)) continue;
				const point = (el: Element | undefined) => ({ col: Number(kid(el, "col")?.textContent ?? 0) + 1, row: Number(kid(el, "row")?.textContent ?? 0) + 1 });
				const from = point(kid(anchor, "from"));
				let to = point(kid(anchor, "to"));
				if (anchor.localName === "oneCellAnchor") {
					const ext = kid(anchor, "ext");
					// Excel's default column (64 px) and row (20 px), in EMU.
					to = { col: from.col + Math.max(1, Math.round(Number(ext?.getAttribute("cx") ?? 0) / 609600)), row: from.row + Math.max(1, Math.round(Number(ext?.getAttribute("cy") ?? 0) / 190500)) };
				}
				const chartXml = await now.text(target);
				if (chartXml) out.push({ sheet: index, from, to, xml: chartXml });
			}
		}
	}
	return out;
}

/** An Excel reference ("Budget!$B$2:$B$4") as OpenDocument's ("Budget.$B$2:.$B$4"), with the file's own sheet name. */
export function odfRange(f: string, sheetName: ReadonlyMap<string, string>): string {
	const m = /^(?:'((?:[^']|'')+)'|([^!']+))!(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$/i.exec(f.trim());
	if (!m) throw new OdsChartError(`The chart's cells (${f}) can't be saved in an .ods file.`);
	const excel = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]!;
	const own = sheetName.get(excel.toLowerCase()) ?? excel;
	const q = /^[A-Za-z_][A-Za-z0-9_]*$/.test(own) ? own : `'${own.replace(/'/g, "''")}'`;
	return `${q}.${m[3]}${m[4] ? `:.${m[4]}` : ""}`;
}

/** The kinds saved, by Excel's chart element. */
const KINDS: Record<string, string> = { barChart: "chart:bar", lineChart: "chart:line", areaChart: "chart:area", pieChart: "chart:circle", doughnutChart: "chart:ring" };

/** An Excel chart's XML as an OpenDocument chart object's content.xml, and the cells it reads. */
export function odfChart(chartXml: string, sheetName: ReadonlyMap<string, string>, size: { width: number; height: number }, parseXml: ParseXml): { content: string; ranges: string[] } {
	const doc = parseXml(chartXml);
	const plot = doc.getElementsByTagNameNS(C, "plotArea")[0];
	const charts = Array.from(plot?.childNodes ?? []).filter((n): n is Element => n.nodeType === 1 && /Chart$/.test((n as Element).localName));
	const kind = charts[0];
	if (!kind || charts.length > 1 || !KINDS[kind.localName]) throw new OdsChartError("Ingot can save column, bar, line, area, pie and doughnut charts in .ods files. Pick one of those, or convert the file to .xlsx (in the file's menu).");
	const cls = KINDS[kind.localName]!;
	const grouping = kid(kind, "grouping")?.getAttribute("val") ?? "standard";
	const vertical = kind.localName === "barChart" && kid(kind, "barDir")?.getAttribute("val") === "bar";
	const f = (el: Element | undefined) => el?.getElementsByTagNameNS(C, "f")[0]?.textContent?.trim() || null;
	const series = kids(kind, "ser").map((s) => {
		const values = f(kid(s, "val"));
		if (!values) throw new OdsChartError("A series of the chart has no cells to read, which an .ods file can't hold.");
		return { values: odfRange(values, sheetName), label: f(kid(s, "tx")), cats: f(kid(s, "cat")) };
	});
	if (!series.length) throw new OdsChartError("The chart has no series to save.");
	const title = Array.from(doc.getElementsByTagNameNS(C, "title")).find((t) => (t.parentNode as Element)?.localName === "chart");
	const titleText = title ? Array.from(title.getElementsByTagNameNS(A, "t")).map((t) => t.textContent ?? "").join("") : "";
	const legend = doc.getElementsByTagNameNS(C, "legend")[0];
	const legendPos = ({ b: "bottom", t: "top", l: "start", r: "end", tr: "top-end" } as Record<string, string>)[kid(legend, "legendPos")?.getAttribute("val") ?? "r"] ?? "end";
	const cats = series[0]!.cats ? odfRange(series[0]!.cats, sheetName) : null;
	const ranges = [...(cats ? [cats] : []), ...series.flatMap((s) => [s.values, ...(s.label ? [odfRange(s.label, sheetName)] : [])])];
	const round = kind.localName === "pieChart" || kind.localName === "doughnutChart";
	const ns = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"';
	const props = [`chart:vertical="${vertical}"`, grouping === "stacked" ? 'chart:stacked="true"' : "", grouping === "percentStacked" ? 'chart:percentage="true"' : "", kind.localName === "lineChart" ? 'chart:symbol-type="none"' : ""].filter(Boolean).join(" ");
	// LibreOffice reads a pie's labels from its x axis' categories too, as it saves them.
	const axes = round ? (cats ? `<chart:axis chart:dimension="x" chart:name="primary-x"><chart:categories table:cell-range-address="${esc(cats)}"/></chart:axis><chart:axis chart:dimension="y" chart:name="primary-y"/>` : "")
		: `<chart:axis chart:dimension="x" chart:name="primary-x" chart:style-name="ax">${cats ? `<chart:categories table:cell-range-address="${esc(cats)}"/>` : ""}</chart:axis><chart:axis chart:dimension="y" chart:name="primary-y" chart:style-name="ax"><chart:grid chart:style-name="gd" chart:class="major"/></chart:axis>`;
	// Excel's colours, so the chart looks as it did in Ingot; a pie's slices take LibreOffice's own.
	const PALETTE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
	const line = kind.localName === "lineChart";
	const seriesStyles = round ? "" : series.map((_, i) => `<style:style style:name="s${i}" style:family="chart"><style:graphic-properties ${line ? `svg:stroke-width="0.07cm" svg:stroke-color="${PALETTE[i % 6]}"` : `draw:stroke="none" draw:fill="solid" draw:fill-color="${PALETTE[i % 6]}"`}/></style:style>`).join("");
	const seriesXml = series.map((s, i) => `<chart:series${round ? "" : ` chart:style-name="s${i}"`} chart:values-cell-range-address="${esc(s.values)}"${s.label ? ` chart:label-cell-address="${esc(odfRange(s.label, sheetName))}"` : ""} chart:class="${cls === "chart:ring" ? "chart:circle" : cls}">${round && cats ? `<chart:domain table:cell-range-address="${esc(cats)}"/>` : ""}</chart:series>`).join("");
	const content = `<?xml version="1.0" encoding="UTF-8"?>\n<office:document-content ${ns} office:version="1.3"><office:automatic-styles><style:style style:name="ch1" style:family="chart"><style:chart-properties ${props}/></style:style>`
		+ '<style:style style:name="ax" style:family="chart"><style:chart-properties chart:display-label="true" chart:tick-marks-major-outer="false"/><style:graphic-properties svg:stroke-color="#d9d9d9"/><style:text-properties fo:font-size="9pt"/></style:style>'
		+ '<style:style style:name="gd" style:family="chart"><style:graphic-properties svg:stroke-color="#d9d9d9"/></style:style>'
		+ '<style:style style:name="wl" style:family="chart"><style:graphic-properties draw:stroke="none" draw:fill="none"/></style:style>'
		+ `${seriesStyles}</office:automatic-styles><office:body><office:chart>`
		+ `<chart:chart svg:width="${size.width.toFixed(3)}cm" svg:height="${size.height.toFixed(3)}cm" chart:class="${cls}">`
		+ (titleText ? `<chart:title><text:p>${esc(titleText)}</text:p></chart:title>` : "")
		+ (legend ? `<chart:legend chart:legend-position="${legendPos}"/>` : "")
		+ `<chart:plot-area chart:style-name="ch1" table:cell-range-address="${esc(ranges.join(" "))}">${axes}${seriesXml}<chart:wall chart:style-name="wl"/></chart:plot-area>`
		+ `</chart:chart></office:chart></office:body></office:document-content>`;
	return { content, ranges };
}

/** LibreOffice's default column width and row height, in cm, for a frame's size. */
export const ODS_COL_CM = 2.258, ODS_ROW_CM = 0.452;

export function endCell(sheet: string, to: { row: number; col: number }): string {
	const q = /^[A-Za-z_][A-Za-z0-9_]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
	return `${q}.${indexToCol(to.col)}${to.row}`;
}

// ---------- changing a chart the file has ----------

const CH = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
const OTABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const OTEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const OSTYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const OOFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const DRAW_NS = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";

/** What changed about a chart, as an .ods chart object holds it. Only what's given changes. */
export interface OdsChartChange {
	/** "" for no title. */
	title?: string;
	kind?: ChartKind;
	grouping?: "standard" | "stacked" | "percentStacked";
	legend?: LegendPlace;
	/** Each series' cells in OpenDocument's form, and the categories all of them share. */
	series?: { values: string; label: string | null }[];
	cats?: string | null;
}

/** The series of an Excel chart part: each one's cells (Excel's form), and the first one's categories. */
function seriesOf(doc: Document): { values: string; label: string | null; cats: string | null }[] {
	const f = (el: Element | undefined) => el?.getElementsByTagNameNS(C, "f")[0]?.textContent?.trim() || null;
	const plot = doc.getElementsByTagNameNS(C, "plotArea")[0];
	return Array.from(plot?.childNodes ?? []).filter((n): n is Element => n.nodeType === 1 && /Chart$/.test((n as Element).localName))
		.flatMap((g) => kids(g, "ser")).map((ser) => ({ values: f(kid(ser, "val")) ?? f(kid(ser, "yVal")) ?? "", label: f(kid(ser, "tx")), cats: f(kid(ser, "cat")) ?? f(kid(ser, "xVal")) }));
}

/**
 * How an .ods file's chart was changed in Ingot, from its Excel part in the copy before (`was`) and after (`now`): null
 * when nothing an .ods chart object keeps changed. Throws OdsChartError for a change it can't keep.
 */
export function odsChartChange(was: string, now: string, sheetName: ReadonlyMap<string, string>, parseXml: ParseXml): OdsChartChange | null {
	if (was === now) return null;
	const a = chartFacts(was, parseXml), b = chartFacts(now, parseXml);
	const out: OdsChartChange = {};
	if (a.title !== b.title) out.title = b.title;
	if ((a.look?.legend ?? "none") !== (b.look?.legend ?? "none")) out.legend = b.look?.legend ?? "none";
	const da = parseXml(was), db = parseXml(now);
	const grouping = (d: Document) => {
		const g = d.getElementsByTagNameNS(C, "grouping")[0]?.getAttribute("val") ?? "standard";
		return g === "stacked" || g === "percentStacked" ? g : "standard";
	};
	// A kind Ingot doesn't list (scatter, bubble, radar) keeps its kind and cells: only its title and legend are offered.
	if (!a.kind || a.kind === "scatter") return Object.keys(out).length ? out : null;
	if (a.kind !== b.kind || grouping(da) !== grouping(db)) {
		if (!b.kind || isNewerKind(b.kind) || b.kind === "scatter") throw new OdsChartError("Ingot can save column, bar, line, area, pie and doughnut charts in .ods files. Pick one of those, or convert the file to .xlsx (in the file's menu).");
		out.kind = b.kind;
		out.grouping = grouping(db);
	}
	const sa = seriesOf(da), sb = seriesOf(db);
	if (JSON.stringify(sa) !== JSON.stringify(sb)) {
		if (!sb.length || sb.some((x) => !x.values)) throw new OdsChartError("A series of the chart has no cells to read, which an .ods file can't hold.");
		out.series = sb.map((x) => ({ values: odfRange(x.values, sheetName), label: x.label ? odfRange(x.label, sheetName) : null }));
		out.cats = sb[0]!.cats ? odfRange(sb[0]!.cats, sheetName) : null;
	}
	// Colours, data labels and axes aren't offered for an .ods chart; a change to them alone isn't kept.
	return Object.keys(out).length ? out : null;
}

const CLASSES: Record<ChartKind, string> = { column: "chart:bar", bar: "chart:bar", line: "chart:line", area: "chart:area", pie: "chart:circle", doughnut: "chart:ring" };

/**
 * Changes a chart object's content.xml in place, keeping LibreOffice's own styling: the title, the kind, the legend and
 * the cells it reads. Returns the cells it reads now, for the frame's list, when they changed.
 */
export function changeOdsChart(doc: Document, change: OdsChartChange): string[] | null {
	const chart = doc.getElementsByTagNameNS(CH, "chart")[0];
	const plot = chart ? doc.getElementsByTagNameNS(CH, "plot-area")[0] : undefined;
	if (!chart || !plot) throw new OdsChartError("The chart's object in the file is damaged, so it can't be changed.");
	const root = doc.documentElement;
	const make = (ns: string, local: string, fallback: string) => {
		let prefix = root.lookupPrefix(ns);
		if (!prefix) {
			prefix = fallback;
			root.setAttributeNS("http://www.w3.org/2000/xmlns/", `xmlns:${prefix}`, ns);
		}
		return doc.createElementNS(ns, `${prefix}:${local}`);
	};
	const set = (el: Element, ns: string, local: string, value: string, fallback: string) => {
		const prefix = root.lookupPrefix(ns) ?? el.lookupPrefix(ns) ?? fallback;
		el.setAttributeNS(ns, `${prefix}:${local}`, value);
	};
	const own = (el: Element, local: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).namespaceURI === CH && (n as Element).localName === local);
	if (change.title !== undefined) {
		const title = own(chart, "title")[0];
		if (!change.title) title?.parentNode?.removeChild(title);
		else {
			const t = title ?? chart.insertBefore(make(CH, "title", "chart"), chart.firstChild);
			// The text changes; its look and place stay.
			const p = Array.from(t.childNodes).find((n) => n.nodeType === 1 && (n as Element).localName === "p") as Element | undefined;
			while (t.firstChild) t.removeChild(t.firstChild);
			const para = p ? (p.cloneNode(false) as Element) : make(OTEXT, "p", "text");
			change.title.split("\n").forEach((line, i) => {
				if (i) para.appendChild(make(OTEXT, "line-break", "text"));
				para.appendChild(doc.createTextNode(line));
			});
			t.appendChild(para);
		}
	}
	if (change.legend !== undefined) {
		let legend = own(chart, "legend")[0];
		if (change.legend === "none") legend?.parentNode?.removeChild(legend);
		else {
			if (!legend) {
				legend = make(CH, "legend", "chart");
				// After the title and subtitle, before the plot area, as the format orders them.
				chart.insertBefore(legend, plot);
			}
			set(legend, CH, "legend-position", ({ right: "end", left: "start", top: "top", bottom: "bottom" } as const)[change.legend], "chart");
			// LibreOffice places it on its side again.
			legend.removeAttributeNS(SVG, "x");
			legend.removeAttributeNS(SVG, "y");
			legend.removeAttributeNS(CH, "legend-align");
		}
	}
	const round = (cls: string | null) => cls === "chart:circle" || cls === "chart:ring";
	const was = chart.getAttributeNS(CH, "class");
	if (change.kind) {
		const cls = CLASSES[change.kind];
		set(chart, CH, "class", cls, "chart");
		for (const s of own(plot, "series")) {
			// A doughnut's rings are LibreOffice's circle series.
			if (s.hasAttributeNS(CH, "class")) set(s, CH, "class", cls === "chart:ring" ? "chart:circle" : cls, "chart");
			// A pie's slices have looks of their own, which would colour each column apart; they don't carry across.
			if (round(was) !== round(cls)) for (const p of own(s, "data-point")) s.removeChild(p);
		}
		// The plot area's style says which way bars go and whether they're stacked.
		const styles = doc.getElementsByTagNameNS(OOFFICE, "automatic-styles")[0] ?? root.insertBefore(make(OOFFICE, "automatic-styles", "office"), root.firstChild);
		let name = plot.getAttributeNS(CH, "style-name");
		let style = name ? Array.from(styles.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).getAttributeNS(OSTYLE, "name") === name) : undefined;
		if (!style) {
			for (let k = 1; !name || Array.from(doc.getElementsByTagNameNS(OSTYLE, "style")).some((st) => st.getAttributeNS(OSTYLE, "name") === name); k++) name = `ingot-plot${k}`;
			style = make(OSTYLE, "style", "style");
			set(style, OSTYLE, "name", name, "style");
			set(style, OSTYLE, "family", "chart", "style");
			styles.appendChild(style);
			set(plot, CH, "style-name", name, "chart");
		}
		let props = Array.from(style.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "chart-properties");
		if (!props) props = style.insertBefore(make(OSTYLE, "chart-properties", "style"), style.firstChild);
		const flag = (local: string, on: boolean) => {
			if (on) set(props, CH, local, "true", "chart");
			else props.removeAttributeNS(CH, local);
		};
		flag("vertical", change.kind === "bar");
		flag("stacked", change.grouping === "stacked");
		flag("percentage", change.grouping === "percentStacked");
		// A line's points as LibreOffice's own new line chart has them: none.
		if (change.kind === "line" && !props.hasAttributeNS(CH, "symbol-type")) set(props, CH, "symbol-type", "none", "chart");
		// Kinds with axes need them: a pie Ingot made has none.
		if (!round(cls)) {
			for (const dim of ["x", "y"]) {
				if (own(plot, "axis").some((x) => x.getAttributeNS(CH, "dimension") === dim)) continue;
				const axis = make(CH, "axis", "chart");
				set(axis, CH, "dimension", dim, "chart");
				set(axis, CH, "name", `primary-${dim}`, "chart");
				plot.insertBefore(axis, own(plot, "series")[0] ?? null);
			}
		}
	}
	if (!change.series) return null;
	// The series: each existing one reads its new cells, keeping its look; one more takes the last one's, without its colour.
	const series = own(plot, "series");
	// LibreOffice's own colours for series, in order.
	const PALETTE = ["#004586", "#ff420e", "#ffd320", "#579d1c", "#7e0021", "#83caff", "#314004", "#aecf00", "#4b1f6f", "#ff950e", "#c5000b", "#0084d1"];
	const styleOf = (name: string | null) => (name ? Array.from(doc.getElementsByTagNameNS(OSTYLE, "style")).find((st) => st.getAttributeNS(OSTYLE, "name") === name) : undefined);
	if (!series.length) {
		// All its cells were deleted, and its series with them: it starts again with a plain one.
		const cls = chart.getAttributeNS(CH, "class"), el = make(CH, "series", "chart"), axes = own(plot, "axis");
		set(el, CH, "class", cls === "chart:ring" ? "chart:circle" : cls || "chart:bar", "chart");
		plot.insertBefore(el, axes.length ? axes[axes.length - 1]!.nextSibling : plot.firstChild);
		if (!round(cls)) {
			const styles = doc.getElementsByTagNameNS(OOFFICE, "automatic-styles")[0] ?? root.insertBefore(make(OOFFICE, "automatic-styles", "office"), root.firstChild);
			const st = make(OSTYLE, "style", "style"), look = make(OSTYLE, "graphic-properties", "style");
			let name = "";
			for (let k = 1; !name || styleOf(name); k++) name = `ingot-series${k}`;
			set(st, OSTYLE, "name", name, "style");
			set(st, OSTYLE, "family", "chart", "style");
			set(look, DRAW_NS, "fill-color", PALETTE[0]!, "draw");
			if (cls === "chart:line") {
				set(look, SVG, "stroke-color", PALETTE[0]!, "svg");
				set(look, SVG, "stroke-width", "0.08cm", "svg");
			} else set(look, DRAW_NS, "stroke", "none", "draw");
			st.appendChild(look);
			styles.appendChild(st);
			set(el, CH, "style-name", name, "chart");
		}
		series.push(el);
	}
	const last = series[series.length - 1]!;
	const ranges: string[] = [];
	if (change.cats) ranges.push(change.cats);
	change.series.forEach((x, i) => {
		let el = series[i];
		if (!el) {
			el = last.cloneNode(true) as Element;
			for (const p of own(el, "data-point")) el.removeChild(p);
			// The last one's look in a colour of its own.
			const like = styleOf(el.getAttributeNS(CH, "style-name"));
			if (like) {
				const st = like.cloneNode(true) as Element;
				let name = "";
				for (let k = 1; !name || styleOf(name); k++) name = `ingot-series${k}`;
				set(st, OSTYLE, "name", name, "style");
				const g = Array.from(st.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "graphic-properties");
				const color = PALETTE[i % PALETTE.length]!;
				if (g?.hasAttributeNS(DRAW_NS, "fill-color")) set(g, DRAW_NS, "fill-color", color, "draw");
				if (g?.hasAttributeNS(SVG, "stroke-color") && change.kind === "line") set(g, SVG, "stroke-color", color, "svg");
				else if (g?.hasAttributeNS(SVG, "stroke-color") && !g.hasAttributeNS(DRAW_NS, "fill-color")) set(g, SVG, "stroke-color", color, "svg");
				like.parentNode!.insertBefore(st, like.nextSibling);
				set(el, CH, "style-name", name, "chart");
			} else el.removeAttributeNS(CH, "style-name");
			// After the series before it, so added series keep their order.
			const prev = series[series.length - 1]!;
			plot.insertBefore(el, prev.nextSibling);
			series.push(el);
		}
		set(el, CH, "values-cell-range-address", x.values, "chart");
		if (x.label) set(el, CH, "label-cell-address", x.label, "chart");
		else el.removeAttributeNS(CH, "label-cell-address");
		for (const d of own(el, "domain")) {
			if (change.cats) set(d, OTABLE, "cell-range-address", change.cats, "table");
			else el.removeChild(d);
		}
		ranges.push(x.values, ...(x.label ? [x.label] : []));
	});
	for (const el of series.slice(change.series.length)) plot.removeChild(el);
	// The categories, on the x axis.
	const xAxis = own(plot, "axis").find((a) => a.getAttributeNS(CH, "dimension") === "x");
	const cats = xAxis ? own(xAxis, "categories")[0] : undefined;
	if (change.cats && xAxis) {
		const c = cats ?? xAxis.appendChild(make(CH, "categories", "chart"));
		set(c, OTABLE, "cell-range-address", change.cats, "table");
	} else if (cats) cats.parentNode!.removeChild(cats);
	if (plot.hasAttributeNS(OTABLE, "cell-range-address")) set(plot, OTABLE, "cell-range-address", ranges.join(" "), "table");
	return ranges;
}
