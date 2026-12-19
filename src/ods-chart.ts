// A chart inserted in Ingot, saved into an .ods file as LibreOffice keeps one: an embedded chart object ("Object 1")
// whose series read the sheet's cells, in a frame anchored to a cell. Made from the Excel chart Ingot added to its
// .xlsx copy of the file: column, bar, line, area, pie and doughnut charts.
import JSZip from "jszip";
import type { ParseXml } from "./xlsx";
import { indexToCol, relsPath, resolveTarget } from "./xlsx";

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
function odfRange(f: string, sheetName: ReadonlyMap<string, string>): string {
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
	const seriesXml = series.map((s, i) => `<chart:series${round ? "" : ` chart:style-name="s${i}"`} chart:values-cell-range-address="${esc(s.values)}"${s.label ? ` chart:label-cell-address="${esc(odfRange(s.label, sheetName))}"` : ""} chart:class="${cls}">${round && cats ? `<chart:domain table:cell-range-address="${esc(cats)}"/>` : ""}</chart:series>`).join("");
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
