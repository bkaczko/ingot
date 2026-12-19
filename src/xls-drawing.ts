// The pictures and charts of an old Excel workbook (.xls), which SheetJS doesn't read, as the .xlsx parts that hold
// them: pictures from the workbook's Office drawing records (their images in its picture store, each placed by its
// anchor), and charts from each chart's own records (its kind, series and title), as DrawingML charts. [MS-XLS] 2.4.168
// (MsoDrawingGroup), 2.4.166 (MsoDrawing), 2.4.181 (Obj), the chart records of 2.4; [MS-ODRAW] for the drawings.
import { Inflate } from "pako/lib/inflate";
import { formulaText, xlsGlobals } from "./xls-rules";
import type { Globals } from "./xls-rules";

/** One sheet's drawing as .xlsx parts: the drawing, its relationships, and the parts it brings (images, charts). */
export interface XlsSheetDrawing {
	path: string;
	drawing: string;
	rels: string;
	parts: { path: string; data: Uint8Array; type?: string }[];
}

interface Anchor { col1: number; dx1: number; row1: number; dy1: number; col2: number; dx2: number; row2: number; dy2: number }
type Shape = { anchor: Anchor; picture?: number; chart?: XlsChart };

interface XlsSeries { fill?: string; line?: string; lineWidth?: number; noLine?: boolean; order?: number; child?: boolean; cache?: { values?: (number | string)[]; cats?: (number | string)[] }; name?: string; nameRef?: string; values?: string; cats?: string; bubbles?: string; group: number }
type GroupKind = "bar" | "line" | "pie" | "doughnut" | "area" | "scatter" | "bubble" | "radar";
interface XlsGroup { threeD?: boolean; kind: GroupKind; horizontal: boolean; grouping: "clustered" | "standard" | "stacked" | "percentStacked"; gap: number; overlap: number; hole: number }
export interface XlsChart { title?: string; hasTitle?: boolean; view3d?: { rotX: number; rotY: number; depth: number; perspective: boolean }; series: XlsSeries[]; groups: XlsGroup[]; legend: string | null }

const MEDIA: Record<number, { ext: string; header: number; meta?: boolean }> = {
	0x46a: { ext: "jpeg", header: 17 }, 0x46b: { ext: "jpeg", header: 33 }, 0x6e2: { ext: "jpeg", header: 17 }, 0x6e3: { ext: "jpeg", header: 33 },
	0x6e0: { ext: "png", header: 17 }, 0x6e1: { ext: "png", header: 33 },
	0x7a8: { ext: "bmp", header: 17 }, 0x7a9: { ext: "bmp", header: 33 },
	0x6e4: { ext: "tiff", header: 17 }, 0x6e5: { ext: "tiff", header: 33 },
	0x3d4: { ext: "emf", header: 50, meta: true }, 0x3d5: { ext: "emf", header: 66, meta: true },
	0x216: { ext: "wmf", header: 50, meta: true }, 0x217: { ext: "wmf", header: 66, meta: true },
};
const CONTENT: Record<string, string> = { jpeg: "image/jpeg", png: "image/png", bmp: "image/bmp", tiff: "image/tiff", emf: "image/x-emf", wmf: "image/x-wmf" };

/** Office drawing records (header: version and instance, type, length), calling `visit` for each, into containers. */
function escher(buf: Uint8Array, start: number, end: number, visit: (type: number, inst: number, at: number, len: number) => boolean | void): void {
	const v = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
	for (let at = start; at + 8 <= end;) {
		const verInst = v.getUint16(at, true), type = v.getUint16(at + 2, true), len = v.getUint32(at + 4, true);
		const body = at + 8, stop = Math.min(end, body + len);
		const skip = visit(type, verInst >> 4, body, stop - body);
		if ((verInst & 0xf) === 0xf && !skip) escher(buf, body, stop, visit);
		at = body + len;
	}
}

/** An image from the picture store as a file: a bitmap's bytes as they are, a DIB with a file header, a metafile unpacked. */
function blipFile(buf: Uint8Array, at: number, len: number, inst: number): { ext: string; data: Uint8Array } | null {
	const m = MEDIA[inst];
	if (!m || len <= m.header) return null;
	let data: Uint8Array = buf.slice(at + m.header, at + len);
	if (m.meta) {
		// The metafile header's last bytes say whether it's deflated (0) or not (0xFE).
		if (buf[at + m.header - 2] === 0) {
			try {
				const inf = new Inflate({ raw: false });
				inf.push(data, true);
				if (inf.err || !(inf.result instanceof Uint8Array)) return null;
				data = inf.result;
			} catch {
				return null;
			}
		}
	}
	if (m.ext === "bmp") {
		// A DIB is a .bmp without the file header: its size, and where the pixels start after the palette.
		const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
		if (data.length < 40) return null;
		const head = dv.getUint32(0, true), bits = dv.getUint16(14, true), used = dv.getUint32(32, true);
		const colours = used || (bits <= 8 ? 1 << bits : 0);
		const file = new Uint8Array(14 + data.length);
		const fv = new DataView(file.buffer);
		file[0] = 0x42; file[1] = 0x4d;
		fv.setUint32(2, file.length, true);
		fv.setUint32(10, 14 + head + colours * 4, true);
		file.set(data, 14);
		data = file;
	}
	return { ext: m.ext, data };
}

/** The images of the workbook's picture store, by position (a shape's pib counts from 1). */
function pictureStore(group: Uint8Array): ({ ext: string; data: Uint8Array } | null)[] {
	const out: ({ ext: string; data: Uint8Array } | null)[] = [];
	const v = new DataView(group.buffer, group.byteOffset, group.byteLength);
	escher(group, 0, group.length, (type, _inst, at, len) => {
		if (type !== 0xf007) return;
		// FBSE: 36 bytes, the name, then the image's own record.
		const size = v.getUint32(at + 20, true), nameLen = group[at + 33] ?? 0;
		const b = at + 36 + nameLen;
		if (!size || b + 8 > at + len) { out.push(null); return true; }
		const inst = v.getUint16(b, true) >> 4, blen = v.getUint32(b + 4, true);
		out.push(blipFile(group, b + 8, Math.min(blen, at + len - b - 8), inst));
		return true;
	});
	return out;
}

/** Text in a chart record: a count, a flag for two-byte characters, then the characters. */
function chartText(buf: Uint8Array, at: number, end: number, count: number): string {
	const wide = (buf[at] ?? 0) & 1;
	let s = "";
	for (let k = 0; k < count && at + 1 + (k + 1) * (wide ? 2 : 1) <= end; k++) s += String.fromCharCode(wide ? buf[at + 1 + 2 * k]! | (buf[at + 2 + 2 * k]! << 8) : buf[at + 1 + k]!);
	return s;
}

/** A chart's own records (from its BOF to its EOF) read into its kind, series and title. */
function readChart(buf: Uint8Array, start: number, end: number, g: Globals): XlsChart {
	const v = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
	const chart: XlsChart = { series: [], groups: [], legend: null };
	const stack: number[] = [];
	let last = 0, series: XlsSeries | null = null, group: XlsGroup | null = null;
	let text: { link: number; s: string } | null = null;
	let wantName = false;
	const all: XlsSeries[] = [];
	let cacheKind = 0;
	let seriesFormat = false;
	const hex = (at: number) => [buf[at]!, buf[at + 1]!, buf[at + 2]!].map((b) => b.toString(16).padStart(2, "0")).join("").toUpperCase();
	const ref = (at: number, cce: number) => {
		try {
			return formulaText(buf.slice(at, at + cce), g, { row: 0, col: 0 });
		} catch {
			return undefined;
		}
	};
	for (let at = start; at + 4 <= end;) {
		const type = v.getUint16(at, true), len = v.getUint16(at + 2, true), d = at + 4;
		const inSeries = stack[stack.length - 1] === 0x1003;
		const inText = stack.includes(0x1025);
		switch (type) {
			case 0x1033: stack.push(last); break; // BEGIN
			case 0x1034: { // END
				const opened = stack.pop();
				if (opened === 0x1006) seriesFormat = false;
				if (opened === 0x1025 && text) {
					if (text.link === 1) { chart.hasTitle = true; if (text.s) chart.title = text.s; }
					text = null;
				}
				if (opened === 0x1003) series = null;
				break;
			}
			case 0x1003: series = { group: 0 }; all.push(series); break;
			case 0x104a: if (inSeries && series) series.child = true; break; // SERPARENT: a trendline or error bars
			case 0x1006: // DATAFORMAT: the series' own look follows, in its BEGIN and END
				seriesFormat = inSeries && !!series && len >= 6 && v.getUint16(d, true) === 0xffff;
				if (seriesFormat) series!.order = v.getUint16(d + 4, true);
				break;
			case 0x1007: if (seriesFormat && series && stack[stack.length - 1] === 0x1006 && len >= 10) { // LINEFORMAT
				const lns = v.getUint16(d + 4, true), we = v.getInt16(d + 6, true), auto = v.getUint16(d + 8, true) & 1;
				if (lns === 5) series.noLine = true;
				else if (!auto) { series.line = hex(d); series.lineWidth = we === -1 ? 0.25 : [0.75, 1.5, 2.25, 3][we] ?? 0.75; }
			} break;
			case 0x100a: if (seriesFormat && series && stack[stack.length - 1] === 0x1006 && len >= 12) { // AREAFORMAT
				const fls = v.getUint16(d + 8, true), auto = v.getUint16(d + 10, true) & 1;
				if (!auto && fls === 1) series.fill = hex(d);
			} break;
			case 0x1065: if (len >= 2) cacheKind = v.getUint16(d, true); break; // SIINDEX
			case 0x0203: case 0x0204: if ((cacheKind === 1 || cacheKind === 2) && len >= 8) { // NUMBER, LABEL: the chart's own copy of its data
				const row = v.getUint16(d, true), col = v.getUint16(d + 2, true), s = all[col];
				if (s && row < 32000) {
					const value = type === 0x0203 ? (len >= 14 ? v.getFloat64(d + 6, true) : NaN) : chartText(buf, d + 8, d + len, v.getUint16(d + 6, true));
					const list = ((s.cache ??= {})[cacheKind === 1 ? "values" : "cats"] ??= []);
					list[row] = value;
				}
			} break;
			case 0x1051: if (inSeries && series && len >= 8) { // AI
				const id = buf[d]!, rt = buf[d + 1]!, cce = v.getUint16(d + 6, true);
				const f = rt === 2 && cce ? ref(d + 8, cce) : undefined;
				if (id === 0) { if (f) series.nameRef = f; wantName = rt === 1; } else if (id === 1) series.values = f;
				else if (id === 2) series.cats = f;
				else if (id === 3) series.bubbles = f;
			} break;
			case 0x100d: if (len >= 3) { // SERIESTEXT
				const s = chartText(buf, d + 3, d + len, buf[d + 2]!);
				if (inText && text) text.s = s;
				else if (series && wantName) { series.name = s; wantName = false; }
			} break;
			case 0x1045: if (inSeries && series && len >= 2) series.group = v.getUint16(d, true); break; // SERTOCRT
			case 0x1025: text = { link: 0, s: "" }; break; // TEXT
			case 0x1027: if (text && len >= 2) text.link = v.getUint16(d, true); break; // OBJECTLINK
			case 0x1014: group = { kind: "bar", horizontal: false, grouping: "clustered", gap: 150, overlap: 0, hole: 0 }; chart.groups.push(group); break; // CHARTFORMAT
			case 0x1017: if (group && len >= 6) { // BAR
				const flags = v.getUint16(d + 4, true);
				Object.assign(group, { kind: "bar", horizontal: !!(flags & 1), grouping: flags & 4 ? "percentStacked" : flags & 2 ? "stacked" : "clustered", overlap: -v.getInt16(d, true), gap: v.getUint16(d + 2, true) });
			} break;
			case 0x1018: case 0x101a: if (group && len >= 2) { // LINE, AREA
				const flags = v.getUint16(d, true);
				Object.assign(group, { kind: type === 0x1018 ? "line" : "area", grouping: flags & 2 ? "percentStacked" : flags & 1 ? "stacked" : "standard" });
			} break;
			case 0x1019: if (group && len >= 4) { const hole = v.getUint16(d + 2, true); Object.assign(group, { kind: hole ? "doughnut" : "pie", hole }); } break; // PIE
			case 0x101b: if (group) Object.assign(group, { kind: len >= 6 && v.getUint16(d + 4, true) & 1 ? "bubble" : "scatter" }); break; // SCATTER
			case 0x103e: case 0x1040: if (group) group.kind = "radar"; break; // RADAR, RADARAREA
			case 0x103a: if (group && len >= 14) { // CHART3D
				group.threeD = true;
				chart.view3d ??= { rotY: v.getInt16(d, true), rotX: v.getInt16(d + 2, true), depth: v.getUint16(d + 6, true), perspective: !!(v.getUint16(d + 12, true) & 1) };
			} break;
			case 0x1015: if (len >= 17) chart.legend = ["b", "r", "t", "r", "l"][buf[d + 16]!] ?? "r"; break; // LEGEND
			default: break;
		}
		last = type;
		at = d + len;
	}
	const bad = (f?: string) => !f || f.includes("#REF!");
	for (const s of all) {
		if (s.child) continue;
		if (bad(s.cats)) s.cats = undefined;
		if (bad(s.nameRef)) s.nameRef = undefined;
		if (bad(s.values)) {
			s.values = undefined;
			// A series whose cells can't be named (another workbook) keeps the values it last showed.
			if (!s.cache?.values?.some((x) => typeof x === "number")) continue;
		}
		chart.series.push(s);
	}
	chart.series.sort((a, b) => (a.order ?? 0) - (b.order ?? 0));
	return chart;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** A chart as DrawingML, its series pointing at the same cells. */
export function chartXml(chart: XlsChart): string | null {
	const used = chart.groups.map((_, i) => chart.series.filter((s) => s.group === i && (s.values || s.cache?.values)));
	if (!used.some((s) => s.length)) return null;
	let idx = 0;
	const axes = '<c:axId val="500000001"/><c:axId val="500000002"/>';
	const ser = (s: XlsSeries, kind: GroupKind) => {
		const i = idx++;
		const tx = s.nameRef ? `<c:tx><c:strRef><c:f>${esc(s.nameRef)}</c:f></c:strRef></c:tx>` : s.name ? `<c:tx><c:v>${esc(s.name)}</c:v></c:tx>` : "";
		const xy = kind === "scatter" || kind === "bubble";
		const lit = (tag: string, list: (number | string)[] | undefined, num: boolean) => {
			if (!list?.length) return "";
			const pts = Array.from({ length: list.length }, (_, k) => list[k]).map((x, k) => (x === undefined || (typeof x === "number" && !isFinite(x)) ? "" : `<c:pt idx="${k}"><c:v>${esc(String(x))}</c:v></c:pt>`)).join("");
			return num ? `<c:${tag}><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${list.length}"/>${pts}</c:numLit></c:${tag}>` : `<c:${tag}><c:strLit><c:ptCount val="${list.length}"/>${pts}</c:strLit></c:${tag}>`;
		};
		const catLit = !s.cats && s.cache?.cats && !s.values ? lit(xy ? "xVal" : "cat", s.cache.cats, xy || s.cache.cats.every((x) => typeof x === "number")) : "";
		const cat = catLit || (s.cats ? (xy ? `<c:xVal><c:numRef><c:f>${esc(s.cats)}</c:f></c:numRef></c:xVal>` : `<c:cat><c:strRef><c:f>${esc(s.cats)}</c:f></c:strRef></c:cat>`) : "");
		const val = !s.values ? lit(xy ? "yVal" : "val", s.cache!.values, true) : xy ? `<c:yVal><c:numRef><c:f>${esc(s.values)}</c:f></c:numRef></c:yVal>` : `<c:val><c:numRef><c:f>${esc(s.values)}</c:f></c:numRef></c:val>`;
		const extra = kind === "bar" ? '<c:invertIfNegative val="0"/>' : kind === "line" || kind === "scatter" || kind === "radar" ? "" : "";
		const bubble = kind === "bubble" ? (s.bubbles ? `<c:bubbleSize><c:numRef><c:f>${esc(s.bubbles)}</c:f></c:numRef></c:bubbleSize><c:bubble3D val="0"/>` : "") : "";
		const tail = kind === "line" || kind === "scatter" ? '<c:smooth val="0"/>' : "";
		// The series' colours where Excel's weren't automatic (a pie's slices keep their own).
		const lined = kind === "line" || kind === "scatter" || kind === "radar";
		const ln = s.noLine ? "<a:ln><a:noFill/></a:ln>" : s.line ? `<a:ln w="${Math.round((s.lineWidth ?? 0.75) * 12700)}"><a:solidFill><a:srgbClr val="${s.line}"/></a:solidFill></a:ln>` : "";
		const fill = !lined && s.fill && kind !== "pie" && kind !== "doughnut" ? `<a:solidFill><a:srgbClr val="${s.fill}"/></a:solidFill>` : "";
		const spPr = fill || (ln && kind !== "pie" && kind !== "doughnut") ? `<c:spPr>${fill}${kind === "pie" || kind === "doughnut" ? "" : ln}</c:spPr>` : "";
		return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${spPr}${extra}${cat}${val}${bubble}${tail}</c:ser>`;
	};
	let needsAxes = false, xy = false, horizontal = false;
	const groups = chart.groups.map((g, k) => {
		const list = used[k]!;
		if (!list.length) return "";
		const body = list.map((s) => ser(s, g.kind)).join("");
		switch (g.kind) {
			case "bar": needsAxes = true; horizontal ||= g.horizontal;
				if (g.threeD) return `<c:bar3DChart><c:barDir val="${g.horizontal ? "bar" : "col"}"/><c:grouping val="${g.grouping}"/><c:varyColors val="0"/>${body}<c:gapWidth val="${g.gap}"/><c:shape val="box"/>${axes}<c:axId val="500000003"/></c:bar3DChart>`;
				return `<c:barChart><c:barDir val="${g.horizontal ? "bar" : "col"}"/><c:grouping val="${g.grouping}"/><c:varyColors val="0"/>${body}<c:gapWidth val="${g.gap}"/>${g.grouping !== "clustered" ? '<c:overlap val="100"/>' : g.overlap ? `<c:overlap val="${Math.max(-100, Math.min(100, g.overlap))}"/>` : ""}${axes}</c:barChart>`;
			case "line": needsAxes = true; if (g.threeD) return `<c:line3DChart><c:grouping val="${g.grouping}"/><c:varyColors val="0"/>${body}${axes}<c:axId val="500000003"/></c:line3DChart>`;
				return `<c:lineChart><c:grouping val="${g.grouping}"/><c:varyColors val="0"/>${body}<c:marker val="1"/>${axes}</c:lineChart>`;
			case "area": needsAxes = true; if (g.threeD) return `<c:area3DChart><c:grouping val="${g.grouping}"/><c:varyColors val="0"/>${body}${axes}<c:axId val="500000003"/></c:area3DChart>`;
				return `<c:areaChart><c:grouping val="${g.grouping}"/><c:varyColors val="0"/>${body}${axes}</c:areaChart>`;
			case "pie": if (g.threeD) return `<c:pie3DChart><c:varyColors val="1"/>${body}</c:pie3DChart>`;
				return `<c:pieChart><c:varyColors val="1"/>${body}<c:firstSliceAng val="0"/></c:pieChart>`;
			case "doughnut": return `<c:doughnutChart><c:varyColors val="1"/>${body}<c:firstSliceAng val="0"/><c:holeSize val="${Math.max(10, Math.min(90, g.hole))}"/></c:doughnutChart>`;
			case "scatter": needsAxes = true; xy = true; return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${body}${axes}</c:scatterChart>`;
			case "bubble": needsAxes = true; xy = true; return `<c:bubbleChart><c:varyColors val="0"/>${body}${axes}</c:bubbleChart>`;
			case "radar": needsAxes = true; return `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${body}${axes}</c:radarChart>`;
		}
	}).join("");
	const ax = (tag: string, id: number, cross: number, pos: string, grid: boolean) =>
		`<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>${grid ? "<c:majorGridlines/>" : ""}<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/>${tag === "catAx" ? '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>' : '<c:crossBetween val="between"/>'}</c:${tag}>`;
	const deep = chart.groups.some((g, k) => g.threeD && used[k]!.length && g.kind !== "pie");
	const serAx = deep ? `<c:serAx><c:axId val="500000003"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/></c:serAx>` : "";
	const axesXml = needsAxes ? ax(xy ? "valAx" : "catAx", 500000001, 500000002, horizontal ? "l" : "b", false) + ax("valAx", 500000002, 500000001, horizontal ? "b" : "l", true) + serAx : "";
	const v3 = chart.view3d && chart.groups.some((g, k) => g.threeD && used[k]!.length)
		? `<c:view3D><c:rotX val="${Math.max(-90, Math.min(90, chart.view3d.rotX))}"/><c:rotY val="${((chart.view3d.rotY % 360) + 360) % 360}"/><c:rAngAx val="${chart.view3d.perspective ? 0 : 1}"/></c:view3D>`
		: "";
	const title = !chart.title && chart.hasTitle ? '<c:title><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>' : chart.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${esc(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>';
	const legend = chart.legend ? `<c:legend><c:legendPos val="${chart.legend}"/><c:overlay val="0"/></c:legend>` : "";
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>${title}${v3}<c:plotArea><c:layout/>${groups}${axesXml}</c:plotArea>${legend}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}

/** A sheet's column widths and row heights in EMU, for turning an anchor's fractions of a cell into offsets. */
export interface CellSizes { col: (c: number) => number; row: (r: number) => number }
const DEFAULT_SIZES: CellSizes = { col: () => 64 * 9525, row: () => 20 * 9525 };

/**
 * Each worksheet's pictures and charts, by its place in `sheetNames`, as .xlsx parts numbered from `first` (the
 * drawing, chart and image numbers to start at). Sheets with none are left out.
 */
export function readXlsDrawings(stream: Uint8Array, sheetNames: string[], sizesOf: (sheet: number) => CellSizes = () => DEFAULT_SIZES): Map<number, XlsSheetDrawing> {
	const out = new Map<number, XlsSheetDrawing>();
	const globals = xlsGlobals(stream, sheetNames);
	if (!globals) return out;
	const v = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const record = (at: number) => (at + 4 <= stream.length ? { type: v.getUint16(at, true), length: v.getUint16(at + 2, true) } : null);

	// The picture store: MSODRAWINGGROUP and the CONTINUE records after it.
	const groupParts: Uint8Array[] = [];
	for (let at = 0, r = record(0), inGroup = false; r; r = record(at)) {
		if (r.type === 0x000a) break;
		if (r.type === 0x00eb) { groupParts.push(stream.subarray(at + 4, at + 4 + r.length)); inGroup = true; } else if (r.type === 0x003c && inGroup) groupParts.push(stream.subarray(at + 4, at + 4 + r.length));
		else inGroup = false;
		at += 4 + r.length;
	}
	const group = new Uint8Array(groupParts.reduce((n, p) => n + p.length, 0));
	groupParts.reduce((o, p) => (group.set(p, o), o + p.length), 0);
	const store = group.length ? pictureStore(group) : [];

	let chartNo = 1, imageNo = 1, drawingNo = 1;
	const imagePaths = new Map<number, string>();
	globals.starts.forEach((start, sheet) => {
		const kind = globals.kinds[sheet];
		const name = sheetNames[sheet];
		if (name === undefined || (kind !== 0 && kind !== 2) || start <= 0 || start >= stream.length) return;
		// The sheet's drawing data, its objects' kinds, and its charts, in order.
		const draw: Uint8Array[] = [];
		const objs: number[] = [];
		const charts: XlsChart[] = [];
		let depth = 0;
		for (let at = start, r = record(at); r; r = record(at)) {
			const d = at + 4;
			if (r.type === 0x0809) {
				depth++;
				if (depth === 2 || (depth === 1 && kind === 2)) {
					// A chart: its records up to its own EOF.
					let e = d + r.length, inner = 1;
					for (let q = record(e); q && inner; q = record(e)) {
						if (q.type === 0x0809) inner++;
						if (q.type === 0x000a) inner--;
						e += 4 + q.length;
					}
					charts.push(readChart(stream, d + r.length, e, globals.g));
					if (depth === 1) break;
					depth--;
					at = e;
					continue;
				}
			} else if (r.type === 0x000a) {
				depth--;
				if (depth <= 0) break;
			} else if (depth === 1 && r.type === 0x00ec) draw.push(stream.subarray(d, d + r.length));
			else if (depth === 1 && r.type === 0x005d && r.length >= 6 && v.getUint16(d, true) === 0x15) objs.push(v.getUint16(d + 4, true));
			at = d + r.length;
		}
		const shapes: Shape[] = [];
		if (kind === 2) {
			// A chart sheet: its chart fills the sheet's first screen.
			if (charts[0]) shapes.push({ anchor: { col1: 0, dx1: 0, row1: 0, dy1: 0, col2: 15, dx2: 0, row2: 30, dy2: 0 }, chart: charts[0] });
		} else {
			const data = new Uint8Array(draw.reduce((n, p) => n + p.length, 0));
			draw.reduce((o, p) => (data.set(p, o), o + p.length), 0);
			const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
			// Every shape but the sheet's own first one (the patriarch) has an object record, in the same order.
			let n = -1, chartAt = 0;
			escher(data, 0, data.length, (type, _inst, at, len) => {
				if (type !== 0xf004) return;
				let anchor: Anchor | null = null, pib = 0, patriarch = false;
				escher(data, at, at + len, (t, _i, a, l) => {
					if (t === 0xf00a && l >= 8) patriarch = !!(dv.getUint32(a + 4, true) & 0x4);
					else if (t === 0xf010 && l >= 18) anchor = { col1: dv.getUint16(a + 2, true), dx1: dv.getUint16(a + 4, true), row1: dv.getUint16(a + 6, true), dy1: dv.getUint16(a + 8, true), col2: dv.getUint16(a + 10, true), dx2: dv.getUint16(a + 12, true), row2: dv.getUint16(a + 14, true), dy2: dv.getUint16(a + 16, true) };
					else if (t === 0xf00b) {
						const count = _i;
						for (let k = 0; k < count && a + 6 * k + 6 <= a + l; k++) if ((dv.getUint16(a + 6 * k, true) & 0x3fff) === 0x0104) pib = dv.getUint32(a + 6 * k + 2, true);
					}
					return t === 0xf003 || t === 0xf004; // not into a group's own shapes
				});
				if (patriarch) return true;
				n++;
				const ot = objs[n];
				if (ot === 5) {
					const c = charts[chartAt++];
					if (anchor && c) shapes.push({ anchor, chart: c });
				} else if (ot === 8 && anchor && pib > 0) shapes.push({ anchor, picture: pib });
				return true;
			});
		}
		if (!shapes.length) return;

		const sizes = sizesOf(sheet);
		// Where an anchor's corner is, in .xlsx terms: a cell and an offset into it, the .xls's 1/1024 of a column and 1/256 of a row.
		const corner = (col: number, dx: number, row: number, dy: number) =>
			`<xdr:col>${col}</xdr:col><xdr:colOff>${Math.round((Math.min(dx, 1024) / 1024) * sizes.col(col))}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${Math.round((Math.min(dy, 256) / 256) * sizes.row(row))}</xdr:rowOff>`;
		const rels: string[] = [];
		const parts: XlsSheetDrawing["parts"] = [];
		const anchors: string[] = [];
		shapes.forEach((s, k) => {
			const a = s.anchor;
			const from = `<xdr:from>${corner(a.col1, a.dx1, a.row1, a.dy1)}</xdr:from><xdr:to>${corner(a.col2, a.dx2, a.row2, a.dy2)}</xdr:to>`;
			const rid = `rId${k + 1}`;
			if (s.picture) {
				const img = store[s.picture - 1];
				if (!img) return;
				let path = imagePaths.get(s.picture);
				if (!path) {
					path = `xl/media/image${imageNo++}.${img.ext}`;
					imagePaths.set(s.picture, path);
					parts.push({ path, data: img.data });
				}
				rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${path.split("/").pop()}"/>`);
				anchors.push(`<xdr:twoCellAnchor editAs="oneCell">${from}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${k + 2}" name="Picture ${k + 1}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`);
			} else if (s.chart) {
				const xml = chartXml(s.chart);
				if (!xml) return;
				const path = `xl/charts/chart${chartNo++}.xml`;
				parts.push({ path, data: new TextEncoder().encode(xml), type: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml" });
				rels.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/${path.split("/").pop()}"/>`);
				anchors.push(`<xdr:twoCellAnchor>${from}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="Chart ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`);
			}
		});
		if (!anchors.length) return;
		const drawingPath = `xl/drawings/drawing${drawingNo++}.xml`;
		out.set(sheet, {
			path: drawingPath,
			drawing: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors.join("")}</xdr:wsDr>`,
			rels: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`,
			parts,
		});
	});
	return out;
}

export const XLS_MEDIA_TYPES = CONTENT;
