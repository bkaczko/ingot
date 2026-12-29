// Cell formats: reading what a workbook's styles look like, and changing them. A change adds the fonts, fills and
// formats it needs to the file's style list (reusing ones already there) and points the cells at them; every other
// part of the file is copied as it was.
import JSZip from "jszip";
import { indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import { MAX_COL, MAX_ROW } from "./refs";
import type { ParseXml } from "./xlsx";
import { columnStyles, newCellStyle } from "./xlsx-write";
import type { SerializeXml } from "./xlsx-write";

/** How a cell looks, from the file's style list. Colours are CSS "#rrggbb". */
export interface CellStyle {
	/** Number format code ("General", "0.00%", "yyyy-mm-dd"). */
	fmt: string;
	bold?: true;
	italic?: true;
	underline?: true;
	strike?: true;
	color?: string;
	fill?: string;
	/** A format's (a dxf's) solid fill, which a filter by cell colour goes by. */
	solidFill?: string;
	align?: "left" | "center" | "right";
	/** Up and down in the cell; bottom, Excel's usual, is left out. */
	valign?: "top" | "center";
	wrap?: true;
	/** Shrink to fit: text too wide for its cell is made smaller. */
	shrink?: true;
	/** Text turned this many degrees, -90 to 90, counter-clockwise as Excel's Orientation; 255 for letters stacked downward. */
	rotate?: number;
	/** Steps of indent from the side the text is aligned to (Excel's Indent, about a character and a half each). */
	indent?: number;
	/** Font size in points, when it isn't the workbook's usual size. */
	size?: number;
	/** The workbook's usual font size in points, to show `size` relative to it. */
	baseSize: number;
	/** Font name, when it isn't the workbook's usual font. */
	font?: string;
	/** The workbook's usual font name. */
	baseFont?: string;
	border?: Borders;
	/** A line corner to corner: `down` from top left to bottom right, `up` from bottom left to top right. */
	diagonal?: { up?: true; down?: true; line: BorderLine };
	/** Can be changed on a protected sheet (Format Cells › Protection › Locked turned off). */
	unlocked?: true;
	/** In a pivot table's format: the lines between the cells of its area, when they have ones of their own. */
	inner?: { vertical?: BorderLine; horizontal?: BorderLine };
}

export type Side = "top" | "right" | "bottom" | "left";
/** One edge of a cell's border: Excel's line style ("thin", "medium", "thick", "double", "dashed", "dotted"…) and colour. */
export interface BorderLine { style: string; color?: string }
export type Borders = Partial<Record<Side, BorderLine>>;

/** Border buttons, as Excel's Borders menu has them. */
export type BorderPreset = "all" | "outside" | "thick-outside" | "top" | "bottom" | "left" | "right" | "thick-bottom" | "double-bottom" | "top-double-bottom" | "diagonal-down" | "diagonal-up" | "none";

/** A change to the selected cells' format. Fields left out stay as they are. */
export interface FormatChange {
	/** Steps to add to each cell's own indent (negative to take away). */
	indentBy?: number;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	/** "#rrggbb", or null for the automatic colour. */
	color?: string | null;
	/** "#rrggbb", or null for no fill. */
	fill?: string | null;
	align?: "left" | "center" | "right" | null;
	/** Up and down; null (or "bottom") for Excel's usual bottom. */
	valign?: "top" | "center" | "bottom" | null;
	wrap?: boolean;
	/** Degrees, -90 to 90, or 255 for stacked; null or 0 for level. */
	rotate?: number | null;
	/** Steps of indent, 0 to 250; null or 0 for none. */
	indent?: number | null;
	/** Can't be changed on a protected sheet. */
	locked?: boolean;
	numFmt?: string;
	/** Font size in points, or null for the workbook's usual size. */
	size?: number | null;
	/** Font name, or null for the workbook's usual font. */
	font?: string | null;
	/** Borders around or inside the range. */
	borders?: BorderPreset;
	/** Back to the workbook's default format. */
	clear?: boolean;
}

export const BUILTIN_FORMATS: Record<number, string> = {
	0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 12: "# ?/?", 13: "# ??/??",
	14: "yyyy-mm-dd", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
	20: "h:mm", 21: "h:mm:ss", 22: "yyyy-mm-dd h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
	39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 41: "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)", 42: "_(\"$\"* #,##0_);_(\"$\"* (#,##0);_(\"$\"* \"-\"_);_(@_)",
	43: "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)", 44: "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)",
	5: "\"$\"#,##0_);(\"$\"#,##0)", 6: "\"$\"#,##0_);[Red](\"$\"#,##0)", 7: "\"$\"#,##0.00_);(\"$\"#,##0.00)", 8: "\"$\"#,##0.00_);[Red](\"$\"#,##0.00)",
	45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
};

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STYLES_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";

// ---------- reading ----------

/** Excel's 64 indexed colours, for files that use the old palette. */
const INDEXED = [
	"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000", "00FF00",
	"0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
	"9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF",
	"800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
	"3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300",
	"993300", "993366", "333399", "333333",
];

/** Office's default theme colours, for files without a theme part: lt1, dk1, lt2, dk2, accent1–6, hlink, folHlink. */
const DEFAULT_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72"];

/** The theme's colours in the order cells refer to them: lt1, dk1, lt2, dk2, accents, hyperlinks. */
export function themeColors(doc: Document | null): string[] {
	const scheme = doc ? all(doc, "clrScheme")[0] : undefined;
	if (!scheme) return DEFAULT_THEME;
	const get = (name: string) => {
		const el = children(scheme).find((c) => c.localName === name);
		const v = el ? children(el)[0] : undefined;
		return (v?.getAttribute("val") && v.localName === "srgbClr" ? v.getAttribute("val") : v?.getAttribute("lastClr")) ?? null;
	};
	const order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
	return order.map((n, i) => get(n) ?? DEFAULT_THEME[i]!);
}

/**
 * A <color> element as CSS, or undefined for automatic. `role` says where it's used, for the theme colours that are
 * really "the usual text" (dark 1) or "the usual background" (light 1): those stay automatic, so they follow
 * Obsidian's light or dark theme.
 */
function cssColor(el: Element | undefined, theme: string[], role: "text" | "fill" | "tab"): string | undefined {
	if (!el || el.getAttribute("auto") === "1") return undefined;
	let hex: string | null = null;
	const rgb = el.getAttribute("rgb"), th = el.getAttribute("theme"), ix = el.getAttribute("indexed");
	if (rgb) hex = rgb.length === 8 ? rgb.slice(2) : rgb;
	else if (th !== null) {
		const n = Number(th);
		if ((role === "text" && n === 1) || (role === "fill" && n === 0)) {
			if (!Number(el.getAttribute("tint") ?? 0)) return undefined;
		}
		hex = theme[n] ?? null;
	} else if (ix !== null) hex = INDEXED[Number(ix)] ?? null;
	if (!hex || !/^[0-9A-Fa-f]{6}$/.test(hex)) return undefined;
	const tint = Number(el.getAttribute("tint") ?? 0);
	return `#${(tint ? applyTint(hex, tint) : hex).toLowerCase()}`;
}

/** A sheet's tab colour (Tab Color), as CSS, from its <sheetPr><tabColor>. */
export function readTabColor(xml: string, theme: string[], parseXml: (xml: string) => Document): string | undefined {
	const data = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	const m = /<(?:\w+:)?tabColor\b((?:\s+[\w:]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*\/?>/.exec(data < 0 ? xml : xml.slice(0, data));
	if (!m) return undefined;
	// Only the colour's own attributes: any other (a prefixed one) would need its namespace.
	const own = [...m[1]!.matchAll(/\s(rgb|theme|tint|indexed|auto)\s*=\s*("[^"]*"|'[^']*')/g)].map((a) => ` ${a[1]}=${a[2]}`).join("");
	return cssColor(parseXml(`<c${own}/>`).documentElement, theme, "tab");
}

/** One run of a cell's rich text: its words, and what of the font differs from the cell's own. */
export interface RichRun {
	text: string;
	bold?: true;
	italic?: true;
	underline?: true;
	strike?: true;
	color?: string;
	/** Points. */
	size?: number;
	font?: string;
	vert?: "superscript" | "subscript";
	/** The run has its own font (rPr), which Excel uses whole: what it leaves out is off, not the cell's. */
	own?: true;
}

/**
 * The runs of a shared or inline string (<si>/<is>) with their own fonts, or undefined when it's plain (no runs, or one
 * without a font). Phonetic guides (furigana) are left out, as Excel shows them only when asked.
 */
export function richRuns(si: Element, theme: string[], text: (t: string) => string): RichRun[] | undefined {
	const runs = children(si, "r");
	if (!runs.length) return undefined;
	const out: RichRun[] = [];
	for (const r of runs) {
		const run: RichRun = { text: text(children(r, "t").map((t) => t.textContent ?? "").join("")) };
		const pr = children(r, "rPr")[0];
		if (pr) {
			run.own = true;
			const on = (name: string) => {
				const el = children(pr, name)[0];
				return !!el && !["0", "false"].includes(el.getAttribute("val") ?? "1");
			};
			if (on("b")) run.bold = true;
			if (on("i")) run.italic = true;
			if (on("strike")) run.strike = true;
			const u = children(pr, "u")[0];
			if (u && u.getAttribute("val") !== "none") run.underline = true;
			const color = cssColor(children(pr, "color")[0], theme, "text");
			if (color) run.color = color;
			const sz = Number(children(pr, "sz")[0]?.getAttribute("val"));
			if (sz > 0) run.size = sz;
			const font = children(pr, "rFont")[0]?.getAttribute("val");
			if (font) run.font = font;
			const vert = children(pr, "vertAlign")[0]?.getAttribute("val");
			if (vert === "superscript" || vert === "subscript") run.vert = vert;
		}
		if (run.text) out.push(run);
	}
	return out.length > 1 || (out[0] && Object.keys(out[0]).length > 1) ? out : undefined;
}

/** Excel's tint: lightens (positive) or darkens (negative) a colour's lightness. */
function applyTint(hex: string, tint: number): string {
	const [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255) as [number, number, number];
	const max = Math.max(r, g, b), min = Math.min(r, g, b);
	let h = 0, s = 0, l = (max + min) / 2;
	if (max !== min) {
		const d = max - min;
		s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
		h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
		h /= 6;
	}
	l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
	const hue = (p: number, q: number, t: number) => {
		if (t < 0) t += 1;
		if (t > 1) t -= 1;
		if (t < 1 / 6) return p + (q - p) * 6 * t;
		if (t < 1 / 2) return q;
		if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
		return p;
	};
	let out: number[];
	if (!s) out = [l, l, l];
	else {
		const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
		out = [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)];
	}
	return out.map((x) => Math.round(Math.min(1, Math.max(0, x)) * 255).toString(16).padStart(2, "0")).join("");
}

/**
 * Replaces each choice between an app's own markup and the standard's with the standard's. Hancom Office writes fonts
 * this way, and each is one entry of the list.
 */
function settleAlternates(doc: Document): void {
	for (const alt of all(doc, "AlternateContent")) {
		const pick = children(alt, "Fallback")[0] ?? children(alt, "Choice")[0];
		for (const el of pick ? children(pick) : []) alt.parentNode?.insertBefore(el, alt);
		alt.parentNode?.removeChild(alt);
	}
}

/** Every cell format in a workbook's style list, by index. */
export function readStyleSheet(doc: Document | null, theme: Document | null): CellStyle[] {
	if (!doc) return [];
	settleAlternates(doc);
	const colors = themeColors(theme);
	const custom = new Map<number, string>();
	// Only <numFmts> under the stylesheet root; <dxf> (conditional formats) has its own numFmt elements.
	const numFmts = children(doc.documentElement, "numFmts")[0];
	for (const nf of numFmts ? children(numFmts, "numFmt") : []) custom.set(Number(nf.getAttribute("numFmtId")), nf.getAttribute("formatCode") ?? "General");
	const fontsEl = children(doc.documentElement, "fonts")[0], fillsEl = children(doc.documentElement, "fills")[0], bordersEl = children(doc.documentElement, "borders")[0];
	const fonts = fontsEl ? children(fontsEl, "font") : [];
	const fills = fillsEl ? children(fillsEl, "fill") : [];
	const borders = bordersEl ? children(bordersEl, "border") : [];
	const baseSize = fontSize(fonts[0]) ?? 11;
	const baseFont = fontName(fonts[0]);
	const xfsEl = children(doc.documentElement, "cellXfs")[0] ?? all(doc, "cellXfs")[0];
	if (!xfsEl) return [];
	const fontCache = new Map<number, Partial<CellStyle>>(), fillCache = new Map<number, string | undefined>();
	const font = (i: number): Partial<CellStyle> => {
		let f = fontCache.get(i);
		if (f) return f;
		f = {};
		const el = fonts[i];
		if (el) {
			const on = (name: string) => {
				const c = children(el, name)[0];
				const v = c?.getAttribute("val");
				return !!c && v !== "0" && v !== "false" && v !== "none";
			};
			if (on("b")) f.bold = true;
			if (on("i")) f.italic = true;
			if (on("u")) f.underline = true;
			if (on("strike")) f.strike = true;
			const color = cssColor(children(el, "color")[0], colors, "text");
			if (color) f.color = color;
			const size = fontSize(el);
			if (size && size !== baseSize) f.size = size;
			const name = fontName(el);
			if (name && name !== baseFont) f.font = name;
		}
		fontCache.set(i, f);
		return f;
	};
	const fill = (i: number): string | undefined => {
		if (fillCache.has(i)) return fillCache.get(i);
		const p = fills[i] ? children(fills[i], "patternFill")[0] : undefined;
		let css: string | undefined;
		const type = p?.getAttribute("patternType");
		// A pattern other than solid (stripes, dots) shows as its main colour.
		if (p && type && type !== "none" && type !== "gray125") css = cssColor(children(p, "fgColor")[0], colors, "fill");
		else if (p && type === null && children(p, "fgColor")[0]) css = cssColor(children(p, "fgColor")[0], colors, "fill");
		const gradient = fills[i] ? children(fills[i], "gradientFill")[0] : undefined;
		if (!css && gradient) css = cssColor(all(gradient, "color")[0], colors, "fill");
		fillCache.set(i, css);
		return css;
	};
	const diagonalCache = new Map<number, CellStyle["diagonal"]>();
	const diagonal = (i: number): CellStyle["diagonal"] => {
		if (diagonalCache.has(i)) return diagonalCache.get(i);
		const el = borders[i];
		const d = el ? children(el, "diagonal")[0] : undefined;
		const style = d?.getAttribute("style");
		const flag = (name: string) => el?.getAttribute(name) === "1" || el?.getAttribute(name) === "true";
		let out: CellStyle["diagonal"];
		if (d && style && style !== "none" && (flag("diagonalUp") || flag("diagonalDown"))) {
			const line: BorderLine = { style };
			const color = cssColor(children(d, "color")[0], colors, "text");
			if (color) line.color = color;
			out = { line };
			if (flag("diagonalUp")) out.up = true;
			if (flag("diagonalDown")) out.down = true;
		}
		diagonalCache.set(i, out);
		return out;
	};
	const borderCache = new Map<number, Borders | undefined>();
	const border = (i: number): Borders | undefined => {
		if (borderCache.has(i)) return borderCache.get(i);
		let out: Borders | undefined;
		const el = borders[i];
		for (const c of el ? children(el) : []) {
			const side = SIDE_NAMES[c.localName];
			const style = c.getAttribute("style");
			if (!side || !style || style === "none") continue;
			const line: BorderLine = { style };
			const color = cssColor(children(c, "color")[0], colors, "text");
			if (color) line.color = color;
			(out ??= {})[side] = line;
		}
		borderCache.set(i, out);
		return out;
	};
	return children(xfsEl, "xf").map((xf) => {
		const id = Number(xf.getAttribute("numFmtId") ?? 0);
		const s: CellStyle = { fmt: custom.get(id) ?? BUILTIN_FORMATS[id] ?? "General", baseSize, ...font(Number(xf.getAttribute("fontId") ?? 0)) };
		if (baseFont) s.baseFont = baseFont;
		const f = fill(Number(xf.getAttribute("fillId") ?? 0));
		if (f) s.fill = f;
		const b = border(Number(xf.getAttribute("borderId") ?? 0));
		if (b) s.border = b;
		const d = diagonal(Number(xf.getAttribute("borderId") ?? 0));
		if (d) s.diagonal = d;
		const al = children(xf, "alignment")[0];
		const h = al?.getAttribute("horizontal");
		if (h === "left" || h === "right" || h === "center") s.align = h;
		else if (h === "centerContinuous" || h === "distributed" || h === "justify") s.align = h === "centerContinuous" ? "center" : "left";
		if (al?.getAttribute("wrapText") === "1" || al?.getAttribute("wrapText") === "true") s.wrap = true;
		else if (al?.getAttribute("shrinkToFit") === "1" || al?.getAttribute("shrinkToFit") === "true") s.shrink = true;
		const v = al?.getAttribute("vertical");
		if (v === "top" || v === "center") s.valign = v;
		else if (v === "justify" || v === "distributed") s.valign = "center";
		const turn = Number(al?.getAttribute("textRotation") ?? 0);
		if (turn === 255) s.rotate = 255;
		else if (turn > 0 && turn <= 90) s.rotate = turn;
		else if (turn > 90 && turn <= 180) s.rotate = 90 - turn;
		// Excel indents only text aligned left, right or distributed.
		const indent = Number(al?.getAttribute("indent") ?? 0);
		if (indent > 0 && indent <= 250 && ["left", "right", "distributed"].includes(al?.getAttribute("horizontal") ?? "")) s.indent = Math.round(indent);
		const locked = children(xf, "protection")[0]?.getAttribute("locked");
		if (locked === "0" || locked === "false") s.unlocked = true;
		return s;
	});
}

/** The formats conditional formatting rules apply (<dxfs>): only what each sets. */
export function readDxfs(doc: Document | null, theme: Document | null): Partial<CellStyle>[] {
	const dxfs = doc ? children(doc.documentElement, "dxfs")[0] : undefined;
	if (!dxfs) return [];
	const colors = themeColors(theme);
	return children(dxfs, "dxf").map((dxf) => readDxf(dxf, colors));
}

/** What one format of a rule (a <dxf>, or an <x14:dxf> kept with its rule) sets. */
export function readDxf(dxf: Element, colors: string[]): Partial<CellStyle> {
	const out: Partial<CellStyle> = {};
	const font = children(dxf, "font")[0];
	if (font) {
		const flag = (name: string) => {
			const c = children(font, name)[0];
			if (!c) return undefined;
			const v = c.getAttribute("val");
			return v !== "0" && v !== "false" && v !== "none";
		};
		if (flag("b")) out.bold = true;
		if (flag("i")) out.italic = true;
		if (flag("u")) out.underline = true;
		if (flag("strike")) out.strike = true;
		// Explicitly off, so a rule can take bold away (kept as false and applied as normal weight).
		if (flag("b") === false) (out as Record<string, unknown>).bold = false;
		if (flag("i") === false) (out as Record<string, unknown>).italic = false;
		const color = cssColor(children(font, "color")[0], colors, "text");
		if (color) out.color = color;
	}
	// A rule's solid fill is its background colour (bgColor), unlike a cell's.
	const p = children(dxf, "fill")[0] ? children(children(dxf, "fill")[0]!, "patternFill")[0] : undefined;
	if (p && p.getAttribute("patternType") !== "none") {
		const fill = cssColor(children(p, "bgColor")[0], colors, "fill") ?? cssColor(children(p, "fgColor")[0], colors, "fill");
		if (fill) out.fill = fill;
		// A filter by colour saves the colour, a cell's or its text's, as a fill's foreground.
		const solid = cssColor(children(p, "fgColor")[0], colors, "fill");
		if (solid) out.solidFill = solid;
	}
	const nf = children(dxf, "numFmt")[0]?.getAttribute("formatCode");
	if (nf) out.fmt = nf;
	const b = children(dxf, "border")[0];
	for (const c of b ? children(b) : []) {
		const side = SIDE_NAMES[c.localName], within = c.localName === "vertical" || c.localName === "horizontal" ? c.localName : null;
		const style = c.getAttribute("style");
		if ((!side && !within) || !style || style === "none") continue;
		const line: BorderLine = { style };
		const color = cssColor(children(c, "color")[0], colors, "text");
		if (color) line.color = color;
		if (side) (out.border ??= {})[side] = line;
		else if (within) (out.inner ??= {})[within] = line;
	}
	return out;
}

const SIDE_NAMES: Record<string, Side> = { left: "left", start: "left", right: "right", end: "right", top: "top", bottom: "bottom" };

function fontName(el: Element | undefined): string | undefined {
	return (el ? children(el, "name")[0]?.getAttribute("val") : null) || undefined;
}

function fontSize(el: Element | undefined): number | undefined {
	const v = Number(el ? children(el, "sz")[0]?.getAttribute("val") : NaN);
	return v > 0 && Number.isFinite(v) ? v : undefined;
}

/** Column widths in pixels set in a worksheet's <cols>, and its default width, read from the text before the cells. */
export function sheetColumns(xml: string): { widths: Map<number, number>; defaultWidth?: number; hidden: Set<number>; levels: Map<number, number>; collapsed: Set<number>; above?: boolean; left?: boolean } {
	const widths = new Map<number, number>(), hidden = new Set<number>();
	const levels = new Map<number, number>(), collapsed = new Set<number>();
	const end = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	const head = end < 0 ? xml : xml.slice(0, end);
	const attr = (src: string, n: string) => new RegExp(`\\b${n}\\s*=\\s*["']([^"']*)["']`).exec(src)?.[1];
	for (const m of head.matchAll(/<(?:\w+:)?col\b([^>]*)>/g)) {
		const src = m[1]!;
		const min = Number(attr(src, "min")), max = Number(attr(src, "max")), w = attr(src, "width");
		// Outline groups (Data › Group) of columns.
		const level = Math.min(7, Math.floor(Number(attr(src, "outlineLevel") ?? 0)));
		const shut = /\bcollapsed\s*=\s*["'](1|true)["']/.test(src);
		if (min && max && (level > 0 || shut)) {
			for (let c = min; c <= Math.min(max, 16384); c++) {
				if (level > 0) levels.set(c, level);
				if (shut) collapsed.add(c);
			}
		}
		if (min && max && /\bhidden\s*=\s*["'](1|true)["']/.test(src)) {
			for (let c = min; c <= Math.min(max, 16384); c++) hidden.add(c);
			continue;
		}
		if (!min || !max || w === undefined) continue;
		const px = widthToPx(Number(w));
		// Styling a whole sheet's columns gives one <col> up to 16384; only the columns Ingot can draw matter.
		for (let c = min; c <= Math.min(max, 1000); c++) widths.set(c, px);
	}
	const pr = /<(?:\w+:)?sheetFormatPr\b([^>]*)>/.exec(head)?.[1];
	const dw = pr ? attr(pr, "defaultColWidth") : undefined;
	// Where an outline group's summary sits: below and right unless the sheet says otherwise.
	const opr = /<(?:\w+:)?outlinePr\b([^>]*)>/.exec(head)?.[1] ?? "";
	const no = (n: string) => /^(0|false)$/.test(attr(opr, n) ?? "");
	const out = { widths, hidden, levels, collapsed, ...(no("summaryBelow") ? { above: true } : {}), ...(no("summaryRight") ? { left: true } : {}) };
	return dw ? { ...out, defaultWidth: widthToPx(Number(dw)) } : out;
}

/** Row heights are stored in points. */
export const ptToPx = (pt: number): number => Math.max(0, Math.round((pt * 4) / 3));
export const pxToPt = (px: number): number => Math.max(0, Math.round(px * 0.75 * 100) / 100);

/** Excel stores column widths in characters of the default font's digit width, 7 pixels for Calibri 11. */
export const widthToPx = (w: number): number => Math.max(0, Math.round(w * 7 + 5));
export const pxToWidth = (px: number): number => Math.max(0, Math.round(((px - 5) / 7) * 100) / 100);

// ---------- number formats ----------

/** One more or one fewer decimal place in a number format, as Excel's buttons do. */
export function adjustDecimals(fmt: string, delta: 1 | -1): string {
	if (!fmt || fmt === "General" || fmt === "@") return delta > 0 ? "0.0" : "0";
	return splitSections(fmt).map((section) => {
		// Leave dates and text sections alone.
		const bare = section.replace(/"[^"]*"/g, "").replace(/\\./g, "").replace(/\[[^\]]*\]/g, "");
		if (/[dmyhs@]/i.test(bare.replace(/E[+-]/gi, ""))) return section;
		const parts = section.split(/("[^"]*"|\\.|\[[^\]]*\])/);
		// Work on the last stretch of plain format text that holds digits.
		for (let i = parts.length - 1; i >= 0; i -= 1) {
			const p = parts[i]!;
			if (i % 2 === 1 || !/[0#?]/.test(p)) continue;
			const dot = /\.([0#?]*)/.exec(p);
			if (delta > 0) {
				if (dot) parts[i] = p.slice(0, dot.index + 1 + dot[1]!.length) + "0" + p.slice(dot.index + 1 + dot[1]!.length);
				else {
					const last = Math.max(p.lastIndexOf("0"), p.lastIndexOf("#"), p.lastIndexOf("?"));
					parts[i] = p.slice(0, last + 1) + ".0" + p.slice(last + 1);
				}
			} else if (dot) {
				const digits = dot[1]!;
				parts[i] = digits.length <= 1 ? p.slice(0, dot.index) + p.slice(dot.index + 1 + digits.length) : p.slice(0, dot.index + digits.length) + p.slice(dot.index + 1 + digits.length);
			}
			break;
		}
		return parts.join("");
	}).join(";");
}

function splitSections(code: string): string[] {
	const out: string[] = [];
	let cur = "", quoted = false;
	for (let i = 0; i < code.length; i++) {
		const ch = code[i]!;
		if (ch === "\"") quoted = !quoted;
		if (ch === "\\" && i + 1 < code.length) { cur += ch + code[++i]; continue; }
		if (ch === ";" && !quoted) { out.push(cur); cur = ""; continue; }
		cur += ch;
	}
	out.push(cur);
	return out;
}

// ---------- writing ----------

export interface Rect { r1: number; c1: number; r2: number; c2: number }

export interface Pkg {
	/** Saved as "Strict Open XML", whose parts go by other names. */
	strict: boolean;
	zip: JSZip;
	find: (path: string) => string | undefined;
	read: (path: string) => Promise<string | null>;
	wbPath: string;
	sheetPath: (name: string) => Promise<string>;
}

export async function openPackage(data: ArrayBuffer | Uint8Array, parseXml: ParseXml): Promise<Pkg> {
	const zip = await JSZip.loadAsync(data);
	const find = (path: string) => {
		const want = path.toLowerCase();
		let hit: string | undefined;
		zip.forEach((name) => {
			if (name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase() === want) hit = name;
		});
		return hit;
	};
	const read = async (path: string) => {
		const name = find(path);
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	let wbPath = "xl/workbook.xml";
	const rootRels = await read("_rels/.rels");
	for (const r of rootRels ? Array.from(parseXml(rootRels).getElementsByTagNameNS("*", "Relationship")) : []) {
		if ((r.getAttribute("Type") ?? "").endsWith("/officeDocument")) wbPath = resolveTarget("", (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
	}
	const sheetPath = async (name: string) => {
		const wbXml = await read(wbPath);
		if (!wbXml) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
		const sheet = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "sheet")).find((s) => (s.getAttribute("name") ?? "").toLowerCase() === name.toLowerCase());
		if (!sheet) throw new Error(`No sheet named "${name}".`);
		const rid = sheet.getAttributeNS(NS_REL, "id") ?? sheet.getAttribute("r:id") ?? "";
		const rels = await read(relsPath(wbPath));
		const rel = rels ? Array.from(parseXml(rels).getElementsByTagNameNS("*", "Relationship")).find((r) => r.getAttribute("Id") === rid) : undefined;
		const target = rel ? resolveTarget(wbPath, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : null;
		const zipName = target ? find(target) : undefined;
		if (!zipName) throw new Error(`Can't find the worksheet part for "${name}".`);
		return zipName;
	};
	const strict = /purl\.oclc\.org\/ooxml/.test((await read(wbPath)) ?? "");
	return { zip, find, read, wbPath, sheetPath, strict };
}

export const save = (zip: JSZip) => zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });

/** Changes the format of a range of cells on one sheet. Whole columns (every row) or rows (every column) get it themselves, for the cells to come too, as in Excel. */
export async function applyFormat(data: ArrayBuffer | Uint8Array, sheetName: string, rect: Rect, change: FormatChange, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const { zip } = pkg;
	const stylesPath = await ensureStyles(pkg, parseXml, serialize);
	const styles = parseXml((await pkg.read(stylesPath))!);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));

	const book = new StyleBook(styles);
	const memo = new Map<string, number>();
	const restyle = (s: number, r: number, c: number) => {
		const sides = change.borders ? bordersAt(change.borders, rect, r, c) : undefined;
		const k = sides ? `${s} ${JSON.stringify(sides)}` : String(s);
		let t = memo.get(k);
		if (t === undefined) memo.set(k, (t = book.derive(s, change, sides)));
		return t;
	};
	if (rect.r1 === 1 && rect.r2 >= MAX_ROW) styleColumns(doc, rect, restyle, !!change.borders);
	else if (rect.c1 === 1 && rect.c2 >= MAX_COL) styleRows(doc, rect, restyle);
	else styleCells(doc, rect, restyle);
	if (change.borders) {
		const start = bordersAt(change.borders, rect, rect.r1, rect.c1) ?? {}, end = bordersAt(change.borders, rect, rect.r2, rect.c2) ?? {};
		clearShared(doc, rect, { top: start.top, left: start.left, bottom: end.bottom, right: end.right }, styles, (s, sides) => book.derive(s, {}, sides));
	}
	if (changesFont(change)) await restyleRuns(pkg, all(doc, "c").flatMap((c): [Element, FormatChange][] => {
		const p = parseA1(c.getAttribute("r") ?? "");
		return p && p.row >= rect.r1 && p.row <= rect.r2 && p.col >= rect.c1 && p.col <= rect.c2 ? [[c, change]] : [];
	}), styles, parseXml);
	zip.file(sheetZip, serialize(doc));
	if (book.changed) zip.file(pkg.find(stylesPath) ?? stylesPath, serialize(styles));
	return save(zip);
}

/**
 * The range's new edges (or none) take the place of the lines the cells beside have there, as in Excel. A plain line
 * that's the same stays. `edges`: each edge that changed.
 */
function clearShared(doc: Document, rect: Rect, edges: Partial<Record<Side, BorderLine | null>>, styles: Document, derive: (s: number, sides: SideChange) => number): void {
	const list = (name: string) => children(children(styles.documentElement, name)[0] ?? styles.documentElement, name === "borders" ? "border" : "xf");
	const xfs = list("cellXfs"), borders = list("borders");
	const edgeOf = (s: number, side: Side) => {
		const line = children(borders[Number(xfs[s]?.getAttribute("borderId") ?? 0)] ?? styles.documentElement).find((c) => SIDE_NAMES[c.localName] === side), style = line?.getAttribute("style");
		const now = edges[({ left: "right", right: "left", top: "bottom", bottom: "top" } as const)[side]];
		if (!line || !style || style === "none" || now === undefined) return false;
		const color = children(line, "color")[0];
		return now?.style !== style || !!color && !color.getAttribute("auto") && color.getAttribute("indexed") !== "64";
	};
	/** Each format without its line on a side it has to lose it on, worked out once. */
	const memo = new Map<string, number>();
	const restyled = (s: number, side: Side): number => {
		const k = `${s} ${side}`;
		let t = memo.get(k);
		if (t === undefined) memo.set(k, (t = edgeOf(s, side) ? derive(s, { [side]: null }) : s));
		return t;
	};
	rowElements(doc);
	let row: Node | null = null, at = 0;
	for (const c of all(doc, "c")) {
		// A cell or row that doesn't say its place follows the one before.
		if (c.parentNode !== row) [row, at] = [c.parentNode, 0];
		const s = Number(c.getAttribute("s") ?? 0), said = parseA1(c.getAttribute("r") ?? "");
		const p = said ?? { row: Number((row as Element).getAttribute("r")), col: at + 1 };
		at = p.col;
		if (!s) continue;
		const inRows = p.row >= rect.r1 && p.row <= rect.r2, inCols = p.col >= rect.c1 && p.col <= rect.c2;
		const side = inRows && p.col === rect.c1 - 1 ? "right" : inRows && p.col === rect.c2 + 1 ? "left" : inCols && p.row === rect.r1 - 1 ? "bottom" : inCols && p.row === rect.r2 + 1 ? "top" : null;
		if (side && restyled(s, side) !== s) c.setAttribute("s", String(restyled(s, side)));
	}
	// Cells not in the file, which take their line from their row's or column's format.
	const cols = children(children(doc.documentElement, "cols")[0] ?? doc.documentElement, "col").map((el) => ({ min: Number(el.getAttribute("min")), max: Number(el.getAttribute("max")), s: Number(el.getAttribute("style") ?? 0) })).filter((c) => c.s);
	const rows = children(children(doc.documentElement, "sheetData")[0]!, "row").filter((r) => /^(?:1|true)$/.test(r.getAttribute("customFormat") ?? "")).map((r) => ({ r: Number(r.getAttribute("r")), s: Number(r.getAttribute("s") ?? 0) })).filter((r) => r.s);
	const wholeCols = rect.r1 === 1 && rect.r2 >= MAX_ROW, wholeRows = rect.c1 === 1 && rect.c2 >= MAX_COL;
	const strips: [Side, Rect][] = [["right", { ...rect, c1: rect.c1 - 1, c2: rect.c1 - 1 }], ["left", { ...rect, c1: rect.c2 + 1, c2: rect.c2 + 1 }], ["bottom", { ...rect, r1: rect.r1 - 1, r2: rect.r1 - 1 }], ["top", { ...rect, r1: rect.r2 + 1, r2: rect.r2 + 1 }]];
	for (const [side, at] of strips) {
		if (at.c1 < 1 || at.r1 < 1 || at.c2 > MAX_COL || at.r2 > MAX_ROW) continue;
		if (!cols.some((c) => c.min <= at.c2 && c.max >= at.c1 && edgeOf(c.s, side)) && !rows.some((r) => r.r >= at.r1 && r.r <= at.r2 && edgeOf(r.s, side))) continue;
		const restyle = (s: number) => restyled(s, side);
		if (wholeCols) styleColumns(doc, at, restyle, false);
		else if (wholeRows) styleRows(doc, at, restyle);
		else styleCells(doc, at, restyle);
	}
}

const changesFont = (c: FormatChange) => !!c.clear || [c.bold, c.italic, c.underline, c.strike, c.color, c.size, c.font].some((x) => x !== undefined);

/**
 * Makes a change to whole cells' fonts in the parts of their text that have fonts of their own too, as Excel does. A
 * part without one shows in the cell's already. Text in the shared list may be other cells' as well, so a changed cell
 * gets its own copy, inline. True when a text changed.
 */
async function restyleRuns(pkg: Pkg, cells: [Element, FormatChange][], styles: Document | null, parseXml: ParseXml): Promise<boolean> {
	const texts = cells.filter(([c]) => ["s", "inlineStr"].includes(c.getAttribute("t") ?? "") && !children(c, "f").length);
	if (!texts.length) return false;
	let shared: Element[] = [];
	if (texts.some(([c]) => c.getAttribute("t") === "s")) {
		const rels = await pkg.read(relsPath(pkg.wbPath));
		const rel = rels ? all(parseXml(rels), "Relationship").find((r) => (r.getAttribute("Type") ?? "").endsWith("/sharedStrings")) : undefined;
		const xml = rel ? await pkg.read(resolveTarget(pkg.wbPath, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/"))) : null;
		if (xml && /<(?:\w+:)?rPr[\s>/]/.test(xml)) shared = all(parseXml(xml), "si");
	}
	const usual = styles ? children(children(styles.documentElement, "fonts")[0] ?? styles.documentElement, "font")[0] : undefined;
	let any = false;
	for (const [c, change] of texts) {
		const inline = c.getAttribute("t") === "inlineStr", doc = c.ownerDocument;
		const from = inline ? children(c, "is")[0] : shared[Number(children(c, "v")[0]?.textContent ?? NaN)];
		if (!from || !children(from, "r").some((r) => children(r, "rPr").length)) continue;
		any = true;
		let is = from;
		if (!inline) {
			is = newElement(doc, "is");
			for (const k of children(from)) is.appendChild(doc.importNode(k, true));
			for (const v of children(c, "v")) c.removeChild(v);
			c.setAttribute("t", "inlineStr");
			c.insertBefore(is, children(c)[0] ?? null);
		}
		for (const r of children(is, "r")) {
			const pr = children(r, "rPr")[0];
			if (!pr) continue;
			if (change.clear) {
				r.removeChild(pr);
				continue;
			}
			const put = (name: string, val?: string | null, attr = "val") => {
				for (const old of children(pr, name)) pr.removeChild(old);
				if (val === null) return;
				const el = newElement(doc, name);
				if (val !== undefined) el.setAttribute(attr, val);
				pr.appendChild(el);
			};
			for (const [name, on] of [["b", change.bold], ["i", change.italic], ["strike", change.strike], ["u", change.underline]] as const) if (on !== undefined) put(name, on ? undefined : null);
			if (change.color !== undefined) put("color", change.color && argb(change.color), "rgb");
			if (change.size !== undefined) put("sz", String(change.size ?? fontSize(usual) ?? 11));
			if (change.font !== undefined) {
				// As for a cell's font, the family and theme font go with the name.
				const val = (name: string) => (change.font === null && usual ? children(usual, name)[0]?.getAttribute("val") ?? null : null);
				put("rFont", change.font ?? val("name"));
				put("family", val("family"));
				put("scheme", val("scheme"));
			}
		}
	}
	return any;
}

/** One cell's new format, and the edges of its border to draw (each a line, or null for none). */
export interface CellFormat {
	change: FormatChange;
	sides?: Partial<Record<Side, BorderLine | null>>;
	/** Replaces the cell's format rather than changing it, as pasting formatted cells does. */
	fresh?: boolean;
}

/** Formats many cells, each its own way (pasting formatted cells from another app), in one pass over the file. */
export async function applyCellFormats(data: ArrayBuffer | Uint8Array, sheetName: string, formats: Map<string, CellFormat>, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	if (!formats.size) return data instanceof Uint8Array ? data : new Uint8Array(data);
	const pkg = await openPackage(data, parseXml);
	const stylesPath = await ensureStyles(pkg, parseXml, serialize);
	const styles = parseXml((await pkg.read(stylesPath))!);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	const book = new StyleBook(styles);
	const memo = new Map<string, number>();
	for (const [ref, f] of formats) {
		const p = parseA1(ref);
		if (!p) continue;
		const key = JSON.stringify(f);
		// A fresh format doesn't depend on the old one.
		styleCells(doc, { r1: p.row, c1: p.col, r2: p.row, c2: p.col }, (st) => {
			const k = `${st} ${key}`;
			let t = memo.get(k);
			if (t === undefined) memo.set(k, (t = book.derive(f.fresh ? 0 : st, f.change, f.sides)));
			return t;
		});
	}
	// A fresh format brings its whole font, which the parts of the text there take too.
	const fonts = new Map([...formats].filter(([, f]) => f.fresh || changesFont(f.change)));
	if (fonts.size) await restyleRuns(pkg, all(doc, "c").flatMap((c): [Element, FormatChange][] => {
		const f = fonts.get(c.getAttribute("r") ?? "");
		return f ? [[c, f.fresh ? { clear: true } : f.change]] : [];
	}), styles, parseXml);
	pkg.zip.file(sheetZip, serialize(doc));
	if (book.changed) pkg.zip.file(pkg.find(stylesPath) ?? stylesPath, serialize(styles));
	return save(pkg.zip);
}

/** Takes the parts of some cells' texts back to the cell's own font, as Excel does when a whole format is pasted on them. */
export async function clearPartFonts(data: Uint8Array, sheetName: string, refs: Iterable<string>, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml), path = await pkg.sheetPath(sheetName), want = new Set(refs);
	const doc = parseXml((await pkg.zip.file(path)!.async("string")).replace(/^\uFEFF/, ""));
	const cells = all(doc, "c").filter((c) => want.has(c.getAttribute("r") ?? ""));
	if (!(await restyleRuns(pkg, cells.map((c): [Element, FormatChange] => [c, { clear: true }]), null, parseXml))) return data;
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

/** Gives cells number formats (by reference), as typing a date does: only cells that don't have one yet. */
export async function applyNumberFormats(data: ArrayBuffer | Uint8Array, sheetName: string, formats: Map<string, string>, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const stylesPath = await ensureStyles(pkg, parseXml, serialize);
	const styles = parseXml((await pkg.read(stylesPath))!);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	const xfs = children(children(styles.documentElement, "cellXfs")[0] ?? styles.documentElement, "xf");
	const book = new StyleBook(styles);
	const memo = new Map<string, number>();
	let changed = false;
	for (const c of all(doc, "c")) {
		const fmt = formats.get(c.getAttribute("r") ?? "");
		const s = Number(c.getAttribute("s") ?? 0);
		if (!fmt || Number(xfs[s]?.getAttribute("numFmtId") ?? 0) !== 0) continue;
		const k = `${s} ${fmt}`;
		let t = memo.get(k);
		if (t === undefined) memo.set(k, (t = book.derive(s, { numFmt: fmt })));
		c.setAttribute("s", String(t));
		changed = true;
	}
	if (!changed) return data instanceof Uint8Array ? data : new Uint8Array(data);
	pkg.zip.file(sheetZip, serialize(doc));
	if (book.changed) pkg.zip.file(pkg.find(stylesPath) ?? stylesPath, serialize(styles));
	return save(pkg.zip);
}

/** Which of some cells are formatted as Text, where Excel keeps whatever is typed as it is. */
export async function cellFormats(data: ArrayBuffer | Uint8Array, sheetName: string, refs: string[], styles: CellStyle[], parseXml: ParseXml): Promise<Map<string, string>> {
	const pkg = await openPackage(data, parseXml);
	const doc = parseXml((await pkg.zip.file(await pkg.sheetPath(sheetName))!.async("string")).replace(/^\uFEFF/, ""));
	const cols = columnStyles(doc.documentElement);
	const cells = new Map(all(doc, "c").map((c) => [c.getAttribute("r") ?? "", c]));
	const rows = new Map(all(doc, "row").map((r) => [Number(r.getAttribute("r")), r]));
	return new Map(refs.flatMap((ref): [string, string][] => {
		const p = parseA1(ref);
		if (!p) return [];
		const c = cells.get(ref);
		return [[ref, styles[Number((c ? c.getAttribute("s") : newCellStyle(rows.get(p.row) ?? null, p.col, cols)) ?? 0)]?.fmt ?? "General"]];
	}));
}

/** Border edges to change; `diagonalUp` and `diagonalDown` share one line style, as in Excel. */
type SideChange = Partial<Record<Side | "diagonalUp" | "diagonalDown", BorderLine | null>>;

/** The edges a border button changes on one cell of the range: a line, null to take it away, or left out to keep it. */
export function bordersAt(preset: BorderPreset, rect: Rect, r: number, c: number): SideChange | undefined {
	const thin = { style: "thin" }, out: SideChange = {};
	const top = r === rect.r1, bottom = r === rect.r2, left = c === rect.c1, right = c === rect.c2;
	switch (preset) {
		case "all": return { top: thin, right: thin, bottom: thin, left: thin };
		case "none": return { top: null, right: null, bottom: null, left: null, diagonalUp: null, diagonalDown: null };
		case "diagonal-down": return { diagonalDown: thin };
		case "diagonal-up": return { diagonalUp: thin };
		case "outside":
		case "thick-outside": {
			const line = preset === "outside" ? thin : { style: "medium" };
			if (top) out.top = line;
			if (bottom) out.bottom = line;
			if (left) out.left = line;
			if (right) out.right = line;
			break;
		}
		case "top": if (top) out.top = thin; break;
		case "bottom": if (bottom) out.bottom = thin; break;
		case "left": if (left) out.left = thin; break;
		case "right": if (right) out.right = thin; break;
		case "thick-bottom": if (bottom) out.bottom = { style: "medium" }; break;
		case "double-bottom": if (bottom) out.bottom = { style: "double" }; break;
		case "top-double-bottom":
			if (top) out.top = thin;
			if (bottom) out.bottom = { style: "double" };
			break;
	}
	return Object.keys(out).length ? out : undefined;
}

/** Sets the height of some rows of one sheet, in pixels, or null to have them fit their contents again. */
export async function setRowHeights(data: ArrayBuffer | Uint8Array, sheetName: string, rows: number[], px: number | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	const els = rowElements(doc);
	for (const r of new Set(rows)) {
		let el = els.get(r);
		if (!el) {
			if (px === null) continue;
			el = els.add(r);
		}
		if (px === null) {
			el.removeAttribute("ht");
			el.removeAttribute("customHeight");
		} else {
			el.setAttribute("ht", String(pxToPt(px)));
			el.setAttribute("customHeight", "1");
		}
	}
	els.sort();
	pkg.zip.file(sheetZip, serialize(doc));
	return save(pkg.zip);
}

/** A worksheet's <row> elements by number, adding <sheetData> if there's none; rows added go in order with sort(). */
function rowElements(doc: Document): { get: (r: number) => Element | undefined; add: (r: number) => Element; sort: () => void } {
	const ws = doc.documentElement;
	let sheetData = children(ws, "sheetData")[0];
	if (!sheetData) {
		sheetData = newElement(doc, "sheetData");
		const after = children(ws).find((c) => !["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols"].includes(c.localName));
		ws.insertBefore(sheetData, after ?? null);
	}
	const data = sheetData;
	const rows = new Map<number, Element>();
	let n = 0, added = false;
	for (const r of children(data, "row")) {
		n = Number(r.getAttribute("r") ?? n + 1);
		r.setAttribute("r", String(n));
		rows.set(n, r);
	}
	return {
		get: (r) => rows.get(r),
		add: (r) => {
			const el = newElement(doc, "row");
			el.setAttribute("r", String(r));
			data.appendChild(el);
			rows.set(r, el);
			added = true;
			return el;
		},
		sort: () => {
			if (added) for (const r of [...rows.keys()].sort((a, b) => a - b)) data.appendChild(rows.get(r)!);
		},
	};
}

/** Sets the width of some columns of one sheet, in pixels. */
/** Takes a sheet's protection away (Review › Unprotect Sheet); the password has been checked already. */
export async function unprotectSheet(data: ArrayBuffer | Uint8Array, sheetName: string, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	for (const el of children(doc.documentElement, "sheetProtection")) doc.documentElement.removeChild(el);
	pkg.zip.file(sheetZip, serialize(doc));
	return save(pkg.zip);
}

/** Hides rows or columns (Excel's Hide), or shows them again (Unhide). */
export async function setHidden(data: ArrayBuffer | Uint8Array, sheetName: string, axis: "row" | "col", lines: number[], hidden: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	const ws = doc.documentElement;
	if (axis === "row") {
		const rows = rowElements(doc);
		for (const r of new Set(lines)) {
			const el = rows.get(r) ?? (hidden ? rows.add(r) : undefined);
			if (!el) continue;
			if (hidden) el.setAttribute("hidden", "1");
			else el.removeAttribute("hidden");
		}
		rows.sort();
	} else {
		let colsEl = children(ws, "cols")[0];
		if (!colsEl && !hidden) return new Uint8Array(data instanceof Uint8Array ? data : new Uint8Array(data));
		if (!colsEl) {
			colsEl = newElement(doc, "cols");
			const after = children(ws).find((c) => !["sheetPr", "dimension", "sheetViews", "sheetFormatPr"].includes(c.localName));
			ws.insertBefore(colsEl, after ?? null);
		}
		for (const c of [...new Set(lines)].sort((a, b) => a - b)) {
			const el = columnElement(doc, colsEl, c, !hidden);
			if (!el) continue;
			if (hidden) el.setAttribute("hidden", "1");
			else el.removeAttribute("hidden");
			// Excel always gives a <col> a width; a column hidden by giving it none comes back at the sheet's default.
			if (!el.getAttribute("width") || (!hidden && Number(el.getAttribute("width")) === 0)) el.setAttribute("width", defaultColWidth(ws));
		}
		if (!children(colsEl, "col").length) ws.removeChild(colsEl);
	}
	pkg.zip.file(sheetZip, serialize(doc));
	return save(pkg.zip);
}

/**
 * Changes a sheet's outline groups (Data › Group): `by` raises (1) or lowers (-1) the level of `lines`; `hide` and
 * `show` collapse or expand a group, whose summary row or column gets `collapsed` set or cleared.
 */
export async function setOutline(data: ArrayBuffer | Uint8Array, sheetName: string, axis: "row" | "col", change: { lines?: number[]; by?: 1 | -1; hide?: number[]; show?: number[]; summary?: number; collapsed?: boolean }, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	const ws = doc.documentElement;
	const level = (el: Element) => Math.max(0, Math.floor(Number(el.getAttribute("outlineLevel") ?? 0)));
	const setLevel = (el: Element, n: number) => {
		if (n > 0) el.setAttribute("outlineLevel", String(Math.min(7, n)));
		else el.removeAttribute("outlineLevel");
	};
	const setFlag = (el: Element, name: string, on: boolean) => {
		if (on) el.setAttribute(name, "1");
		else el.removeAttribute(name);
	};
	let deepest = 0;
	if (axis === "row") {
		const rows = rowElements(doc);
		const at = (r: number, make: boolean) => rows.get(r) ?? (make ? rows.add(r) : undefined);
		for (const r of new Set(change.lines ?? [])) {
			const el = at(r, (change.by ?? 0) > 0);
			if (el) setLevel(el, level(el) + (change.by ?? 0));
		}
		for (const r of change.hide ?? []) setFlag(at(r, true)!, "hidden", true);
		for (const r of change.show ?? []) { const el = at(r, false); if (el) setFlag(el, "hidden", false); }
		if (change.summary !== undefined && change.collapsed !== undefined) {
			const el = at(change.summary, change.collapsed);
			if (el) setFlag(el, "collapsed", change.collapsed);
		}
		rows.sort();
		for (const el of children(children(ws, "sheetData")[0]!, "row")) deepest = Math.max(deepest, level(el));
	} else {
		let colsEl = children(ws, "cols")[0];
		if (!colsEl) {
			colsEl = newElement(doc, "cols");
			const after = children(ws).find((c) => !["sheetPr", "dimension", "sheetViews", "sheetFormatPr"].includes(c.localName));
			ws.insertBefore(colsEl, after ?? null);
		}
		const at = (c: number, make: boolean) => {
			const el = columnElement(doc, colsEl, c, !make);
			// Excel always gives a <col> a width.
			if (el && !el.getAttribute("width")) el.setAttribute("width", defaultColWidth(ws));
			return el;
		};
		for (const c of [...new Set(change.lines ?? [])].sort((a, b) => a - b)) {
			const el = at(c, (change.by ?? 0) > 0);
			if (el) setLevel(el, level(el) + (change.by ?? 0));
		}
		for (const c of change.hide ?? []) setFlag(at(c, true)!, "hidden", true);
		for (const c of change.show ?? []) { const el = at(c, false); if (el) setFlag(el, "hidden", false); }
		if (change.summary !== undefined && change.collapsed !== undefined) {
			const el = at(change.summary, change.collapsed);
			if (el) setFlag(el, "collapsed", change.collapsed);
		}
		// A <col> left with nothing to say goes.
		for (const el of children(colsEl, "col")) {
			if ([...Array.from(el.attributes)].every((a) => ["min", "max", "width"].includes(a.name)) && Number(el.getAttribute("width")) === Number(defaultColWidth(ws))) colsEl.removeChild(el);
		}
		for (const el of children(colsEl, "col")) deepest = Math.max(deepest, level(el));
		if (!children(colsEl, "col").length) ws.removeChild(colsEl);
	}
	// The outline's depth, which Excel needs to draw the outline bar.
	let pr = children(ws, "sheetFormatPr")[0];
	const name = axis === "row" ? "outlineLevelRow" : "outlineLevelCol";
	if (!pr && deepest) {
		pr = newElement(doc, "sheetFormatPr");
		pr.setAttribute("defaultRowHeight", "15");
		const after = children(ws).find((c) => !["sheetPr", "dimension", "sheetViews"].includes(c.localName));
		ws.insertBefore(pr, after ?? null);
	}
	if (pr) {
		if (deepest) pr.setAttribute(name, String(deepest));
		else pr.removeAttribute(name);
	}
	pkg.zip.file(sheetZip, serialize(doc));
	return save(pkg.zip);
}

/** The sheet's default column width in Excel's units: its own, else Excel's for Calibri 11. */
function defaultColWidth(ws: Element): string {
	const pr = children(ws, "sheetFormatPr")[0];
	const w = pr?.getAttribute("defaultColWidth") ?? (pr?.getAttribute("baseColWidth") ? String(Number(pr.getAttribute("baseColWidth")) + 0.7109375) : null);
	return w && Number(w) > 0 ? w : "8.7109375";
}

/** The <col> for one column, split out of any range covering it; a new one, unless `existing`. */
function columnElement(doc: Document, colsEl: Element, c: number, existing = false): Element | undefined {
	const covering = children(colsEl, "col").find((el) => Number(el.getAttribute("min")) <= c && Number(el.getAttribute("max")) >= c);
	if (covering) {
		const min = Number(covering.getAttribute("min")), max = Number(covering.getAttribute("max"));
		if (min < c) {
			const before = covering.cloneNode(true) as Element;
			before.setAttribute("max", String(c - 1));
			colsEl.insertBefore(before, covering);
		}
		if (max > c) {
			const after = covering.cloneNode(true) as Element;
			after.setAttribute("min", String(c + 1));
			colsEl.insertBefore(after, covering.nextSibling);
		}
		covering.setAttribute("min", String(c));
		covering.setAttribute("max", String(c));
		return covering;
	}
	if (existing) return undefined;
	const el = newElement(doc, "col");
	el.setAttribute("min", String(c));
	el.setAttribute("max", String(c));
	const next = children(colsEl, "col").find((x) => Number(x.getAttribute("min")) > c);
	colsEl.insertBefore(el, next ?? null);
	return el;
}

export async function setColumnWidths(data: ArrayBuffer | Uint8Array, sheetName: string, cols: number[], px: number, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(sheetZip)!.async("string")).replace(/^\uFEFF/, ""));
	const ws = doc.documentElement;
	let colsEl = children(ws, "cols")[0];
	if (!colsEl) {
		colsEl = newElement(doc, "cols");
		const after = children(ws).find((c) => !["sheetPr", "dimension", "sheetViews", "sheetFormatPr"].includes(c.localName));
		ws.insertBefore(colsEl, after ?? null);
	}
	const width = String(pxToWidth(px));
	for (const c of [...new Set(cols)].sort((a, b) => a - b)) {
		// Split any <col> range that covers this column, so only it changes.
		const covering = children(colsEl, "col").find((el) => Number(el.getAttribute("min")) <= c && Number(el.getAttribute("max")) >= c);
		let target: Element;
		if (covering) {
			const min = Number(covering.getAttribute("min")), max = Number(covering.getAttribute("max"));
			if (min < c) {
				const before = covering.cloneNode(true) as Element;
				before.setAttribute("max", String(c - 1));
				colsEl.insertBefore(before, covering);
			}
			if (max > c) {
				const after = covering.cloneNode(true) as Element;
				after.setAttribute("min", String(c + 1));
				colsEl.insertBefore(after, covering.nextSibling);
			}
			covering.setAttribute("min", String(c));
			covering.setAttribute("max", String(c));
			target = covering;
		} else {
			target = newElement(doc, "col");
			target.setAttribute("min", String(c));
			target.setAttribute("max", String(c));
			const next = children(colsEl, "col").find((el) => Number(el.getAttribute("min")) > c);
			colsEl.insertBefore(target, next ?? null);
		}
		target.setAttribute("width", width);
		target.setAttribute("customWidth", "1");
		target.removeAttribute("bestFit");
		if (target.getAttribute("hidden")) target.removeAttribute("hidden");
	}
	pkg.zip.file(sheetZip, serialize(doc));
	return save(pkg.zip);
}

/** Gives every cell in the range the style `restyle` maps its current one to, creating empty cells where needed. */
function styleCells(doc: Document, rect: Rect, restyle: (s: number, r: number, c: number) => number): void {
	const ws = doc.documentElement;
	const rows = rowElements(doc);
	// A new cell starts with its column's style, as Excel gives it.
	const colStyle = new Map<number, number>();
	for (const col of children(children(ws, "cols")[0] ?? ws, "col")) {
		const s = Number(col.getAttribute("style") ?? 0);
		if (!s) continue;
		for (let c = Number(col.getAttribute("min")); c <= Math.min(Number(col.getAttribute("max")), rect.c2); c++) colStyle.set(c, s);
	}
	for (let r = rect.r1; r <= rect.r2; r++) {
		const rowEl = rows.get(r) ?? rows.add(r);
		const rowStyle = /^(?:1|true)$/.test(rowEl.getAttribute("customFormat") ?? "") ? Number(rowEl.getAttribute("s") ?? 0) : 0;
		const cells = new Map<number, Element>();
		let col = 0, addedCell = false;
		for (const c of children(rowEl, "c")) {
			col = parseA1(c.getAttribute("r") ?? "")?.col ?? col + 1;
			c.setAttribute("r", `${indexToCol(col)}${r}`);
			cells.set(col, c);
		}
		for (let c = rect.c1; c <= rect.c2; c++) {
			let cell = cells.get(c);
			if (!cell) {
				cell = newElement(doc, "c");
				cell.setAttribute("r", `${indexToCol(c)}${r}`);
				const base = rowStyle || colStyle.get(c) || 0;
				if (base) cell.setAttribute("s", String(base));
				rowEl.appendChild(cell);
				cells.set(c, cell);
				addedCell = true;
			}
			const s = restyle(Number(cell.getAttribute("s") ?? 0), r, c);
			if (s) cell.setAttribute("s", String(s));
			else cell.removeAttribute("s");
		}
		if (addedCell) {
			for (const c of [...cells.keys()].sort((a, b) => a - b)) rowEl.appendChild(cells.get(c)!);
			const spans = rowEl.getAttribute("spans");
			const m = spans ? /^(\d+):(\d+)$/.exec(spans) : null;
			if (m) rowEl.setAttribute("spans", `${Math.min(Number(m[1]), rect.c1)}:${Math.max(Number(m[2]), rect.c2)}`);
		}
	}
	rows.sort();
}

type Restyle = (s: number, r: number, c: number) => number;

const setStyle = (el: Element, s: number, attr = "s") => (s ? el.setAttribute(attr, String(s)) : el.removeAttribute(attr));

/** A row's cells by column, each given its reference; `add` makes one that isn't there, and `sort` puts them in order. */
function rowCells(doc: Document, rowEl: Element, r: number): { get: Map<number, Element>; add: (c: number, s: number) => void; sort: () => void } {
	const get = new Map<number, Element>();
	let col = 0, added = false;
	for (const c of children(rowEl, "c")) {
		col = parseA1(c.getAttribute("r") ?? "")?.col ?? col + 1;
		c.setAttribute("r", `${indexToCol(col)}${r}`);
		get.set(col, c);
	}
	return {
		get,
		add: (c, s) => {
			const cell = newElement(doc, "c");
			cell.setAttribute("r", `${indexToCol(c)}${r}`);
			setStyle(cell, s);
			rowEl.appendChild(cell);
			get.set(c, cell);
			added = true;
		},
		sort: () => {
			if (!added) return;
			for (const c of [...get.keys()].sort((a, b) => a - b)) rowEl.appendChild(get.get(c)!);
			rowEl.removeAttribute("spans"); // only a hint, now out of date
		},
	};
}

/** Formats whole columns: the columns themselves, the cells they have, and cells where a row has a format of its own. */
function styleColumns(doc: Document, rect: Rect, restyle: Restyle, edges: boolean): void {
	const ws = doc.documentElement, rows = rowElements(doc);
	let colsEl = children(ws, "cols")[0];
	if (!colsEl) {
		colsEl = newElement(doc, "cols");
		const after = children(ws).find((c) => !["sheetPr", "dimension", "sheetViews", "sheetFormatPr"].includes(c.localName));
		ws.insertBefore(colsEl, after ?? null);
	}
	const list = colsEl, all = rect.c1 === 1 && rect.c2 >= MAX_COL;
	const span = (el: Element): [number, number] => [Number(el.getAttribute("min")), Number(el.getAttribute("max"))];
	/** Splits the <col> that runs across the start of a column, so that one begins there. */
	const split = (at: number) => {
		const el = children(list, "col").find((e) => span(e)[0] < at && span(e)[1] >= at);
		if (!el) return;
		const after = el.cloneNode(true) as Element;
		el.setAttribute("max", String(at - 1));
		after.setAttribute("min", String(at));
		list.insertBefore(after, el.nextSibling);
	};
	// The first and last columns can have edges of their own.
	const starts = edges && !all ? [...new Set([rect.c1, rect.c1 + 1, rect.c2, rect.c2 + 1])].filter((c) => c <= rect.c2 + 1) : [rect.c1, rect.c2 + 1];
	starts.sort((a, b) => a - b).forEach(split);
	const was = children(list, "col").map((el): [number, number, number] => [...span(el), Number(el.getAttribute("style") ?? 0)]);
	const before = (c: number) => was.find(([a, b]) => c >= a && c <= b)?.[2] ?? 0;
	for (let i = 0; i + 1 < starts.length; i++) {
		for (let c = starts[i]!; c < starts[i + 1]!;) {
			let el = children(list, "col").find((e) => span(e)[0] <= c && span(e)[1] >= c);
			const next = children(list, "col").find((e) => span(e)[0] > c);
			const s = restyle(Number(el?.getAttribute("style") ?? 0), 2, c);
			if (!el) {
				const end = Math.min(starts[i + 1]! - 1, next ? span(next)[0] - 1 : MAX_COL);
				if (s) {
					el = newElement(doc, "col");
					el.setAttribute("min", String(c));
					el.setAttribute("max", String(end));
					el.setAttribute("width", defaultColWidth(ws));
					list.insertBefore(el, next ?? null);
				}
				c = end + 1;
			} else c = span(el)[1] + 1;
			if (el) setStyle(el, s, "style");
		}
	}
	if (!children(list, "col").length) ws.removeChild(list);
	if (edges && !all && !rows.get(1)) for (let c = rect.c1; c <= rect.c2; c++) if (restyle(before(c), 1, c) !== restyle(before(c), 2, c)) { rows.add(1); break; }
	for (const rowEl of children(children(ws, "sheetData")[0]!, "row")) {
		const r = Number(rowEl.getAttribute("r")), own = /^(?:1|true)$/.test(rowEl.getAttribute("customFormat") ?? "") ? Number(rowEl.getAttribute("s") ?? 0) : null;
		const cells = rowCells(doc, rowEl, r);
		for (const [c, el] of cells.get) if (c >= rect.c1 && c <= rect.c2) setStyle(el, restyle(Number(el.getAttribute("s") ?? 0), r, c));
		if (all) {
			if (own !== null) rowEl.setAttribute("s", String(restyle(own, r, 2)));
			continue;
		}
		for (let c = rect.c1; c <= rect.c2; c++) {
			if (cells.get.has(c)) continue;
			const s = restyle(own ?? before(c), r, c);
			if (own !== null || s !== restyle(before(c), 2, c)) cells.add(c, s);
		}
		cells.sort();
	}
	rows.sort();
}

/** Formats whole rows: the rows themselves, the cells they have, and cells where a column has a format of its own. */
function styleRows(doc: Document, rect: Rect, restyle: Restyle): void {
	const ws = doc.documentElement, rows = rowElements(doc);
	const cols = children(children(ws, "cols")[0] ?? ws, "col").map((el) => ({ min: Number(el.getAttribute("min")), max: Number(el.getAttribute("max")), s: Number(el.getAttribute("style") ?? 0) })).filter((c) => c.s);
	// A row takes one format: what most of its columns have changes with it, and the others get cells of their own.
	const wide = new Map<number, number>([[0, MAX_COL - cols.reduce((n, c) => n + c.max - c.min + 1, 0)]]);
	for (const c of cols) wide.set(c.s, (wide.get(c.s) ?? 0) + c.max - c.min + 1);
	const most = [...wide].sort((a, b) => b[1] - a[1])[0]![0];
	for (let r = rect.r1; r <= rect.r2; r++) {
		const rowEl = rows.get(r) ?? rows.add(r);
		const own = /^(?:1|true)$/.test(rowEl.getAttribute("customFormat") ?? "") ? Number(rowEl.getAttribute("s") ?? 0) : null;
		const cells = rowCells(doc, rowEl, r), base = own ?? most;
		const at = (c: number) => own ?? cols.find((x) => c >= x.min && c <= x.max)?.s ?? 0;
		for (const [c, el] of cells.get) setStyle(el, restyle(Number(el.getAttribute("s") ?? 0), r, c));
		const s = restyle(base, r, 2);
		// Its left edge, for a border round it.
		if (!cells.get.has(1) && restyle(at(1), r, 1) !== s) cells.add(1, restyle(at(1), r, 1));
		if (own === null) {
			const other = [...cols.filter((x) => x.s !== most), ...(most ? gaps(cols) : [])];
			for (const x of other) for (let c = x.min; c <= Math.min(x.max, x.min + 1999); c++) if (!cells.get.has(c)) cells.add(c, restyle(x.s, r, c));
		}
		cells.sort();
		if (s || cols.length) {
			rowEl.setAttribute("s", String(s));
			rowEl.setAttribute("customFormat", "1");
		} else {
			rowEl.removeAttribute("s");
			rowEl.removeAttribute("customFormat");
		}
	}
	rows.sort();
}

/** The columns no format covers, between those that `cols` do. */
function gaps(cols: { min: number; max: number }[]): { min: number; max: number; s: number }[] {
	const out: { min: number; max: number; s: number }[] = [];
	let next = 1;
	for (const c of [...cols].sort((a, b) => a.min - b.min)) {
		if (c.min > next) out.push({ min: next, max: c.min - 1, s: 0 });
		next = Math.max(next, c.max + 1);
	}
	if (next <= MAX_COL) out.push({ min: next, max: MAX_COL, s: 0 });
	return out;
}

/** Makes sure the workbook has a style list, adding a minimal one if it has none. Returns its path. */
export async function ensureStyles(pkg: Pkg, parseXml: ParseXml, serialize: SerializeXml): Promise<string> {
	const relsName = relsPath(pkg.wbPath);
	const relsXml = await pkg.read(relsName);
	const rels = relsXml ? parseXml(relsXml) : null;
	const existing = rels ? Array.from(rels.getElementsByTagNameNS("*", "Relationship")).find((r) => (r.getAttribute("Type") ?? "").endsWith("/styles")) : undefined;
	if (existing) {
		const path = resolveTarget(pkg.wbPath, (existing.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		if (await pkg.read(path)) return path;
	}
	const dir = pkg.wbPath.includes("/") ? pkg.wbPath.slice(0, pkg.wbPath.lastIndexOf("/") + 1) : "";
	const path = `${dir}styles.xml`;
	pkg.zip.file(path, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS_MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
	if (!existing) {
		const relsDoc = rels ?? parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`);
		const ids = new Set(Array.from(relsDoc.getElementsByTagNameNS("*", "Relationship")).map((r) => r.getAttribute("Id")));
		let id = 1;
		while (ids.has(`rId${id}`)) id++;
		const rel = relsDoc.createElementNS("http://schemas.openxmlformats.org/package/2006/relationships", "Relationship");
		rel.setAttribute("Id", `rId${id}`);
		rel.setAttribute("Type", STYLES_TYPE);
		rel.setAttribute("Target", "styles.xml");
		relsDoc.documentElement.appendChild(rel);
		pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(relsDoc));
	} else existing.setAttribute("Target", "styles.xml");
	if (existing && rels) pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
	const ctName = pkg.find("[Content_Types].xml");
	const ct = await pkg.read("[Content_Types].xml");
	if (ct && ctName) {
		const ctDoc = parseXml(ct);
		const part = `/${path}`;
		if (!Array.from(ctDoc.getElementsByTagNameNS("*", "Override")).some((o) => (o.getAttribute("PartName") ?? "").toLowerCase() === part.toLowerCase())) {
			const o = ctDoc.createElementNS("http://schemas.openxmlformats.org/package/2006/content-types", "Override");
			o.setAttribute("PartName", part);
			o.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
			ctDoc.documentElement.appendChild(o);
			pkg.zip.file(ctName, serialize(ctDoc));
		}
	}
	return path;
}

const FONT_ORDER = ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"];
const BORDER_ORDER = ["start", "left", "end", "right", "top", "bottom", "diagonal", "vertical", "horizontal"];
const XF_ORDER = ["alignment", "protection", "extLst"];
const STYLESHEET_ORDER = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];

/** A workbook's style list, adding fonts, fills, number formats and cell formats as changes need them. */
class StyleBook {
	changed = false;
	private root: Element;
	private logical: boolean;
	private keys = new Map<Element, Map<string, number>>();

	constructor(private doc: Document) {
		this.root = doc.documentElement;
		settleAlternates(doc);
		// Strict Open XML calls a border's left and right its start and end.
		this.logical = /purl\.oclc\.org/.test(this.root.namespaceURI ?? "");
	}

	private edge(side: string): string {
		return this.logical && side === "left" ? "start" : this.logical && side === "right" ? "end" : side;
	}

	/** The index of a cell format like `s` with the change made, added to the list if it isn't there. */
	derive(s: number, change: FormatChange, sides?: SideChange): number {
		if (change.clear) return 0;
		const xfs = this.list("cellXfs");
		const base = children(xfs, "xf")[s] ?? children(xfs, "xf")[0];
		const xf = base ? (base.cloneNode(true) as Element) : newElement(this.doc, "xf");
		for (const a of ["numFmtId", "fontId", "fillId", "borderId"]) if (!xf.getAttribute(a)) xf.setAttribute(a, "0");
		if (change.bold !== undefined || change.italic !== undefined || change.underline !== undefined || change.strike !== undefined || change.color !== undefined || change.size !== undefined || change.font !== undefined) {
			const fonts = this.list("fonts");
			const old = children(fonts, "font")[Number(xf.getAttribute("fontId"))] ?? children(fonts, "font")[0];
			const font = old ? (old.cloneNode(true) as Element) : newElement(this.doc, "font");
			const toggle = (name: string, on: boolean | undefined) => {
				if (on === undefined) return;
				for (const c of children(font, name)) font.removeChild(c);
				if (on) insertInOrder(font, newElement(this.doc, name), FONT_ORDER);
			};
			toggle("b", change.bold);
			toggle("i", change.italic);
			toggle("u", change.underline);
			toggle("strike", change.strike);
			if (change.color !== undefined) {
				for (const c of children(font, "color")) font.removeChild(c);
				if (change.color) {
					const color = newElement(this.doc, "color");
					color.setAttribute("rgb", argb(change.color));
					insertInOrder(font, color, FONT_ORDER);
				}
			}
			if (change.size !== undefined) {
				const base = children(children(fonts, "font")[0] ?? font, "sz")[0]?.getAttribute("val") ?? "11";
				let sz = children(font, "sz")[0];
				if (!sz) {
					sz = newElement(this.doc, "sz");
					insertInOrder(font, sz, FONT_ORDER);
				}
				sz.setAttribute("val", change.size === null ? base : String(change.size));
			}
			if (change.font !== undefined) {
				// The name, family and theme font (<scheme>) go together: a theme font would override a new name.
				for (const name of ["name", "family", "scheme"]) for (const c of children(font, name)) font.removeChild(c);
				const usual = children(fonts, "font")[0];
				if (change.font === null && usual) {
					for (const name of ["name", "family", "scheme"]) for (const c of children(usual, name)) insertInOrder(font, c.cloneNode(true) as Element, FONT_ORDER);
				} else if (change.font !== null) {
					const name = newElement(this.doc, "name");
					name.setAttribute("val", change.font);
					insertInOrder(font, name, FONT_ORDER);
				}
			}
			sortChildren(font, FONT_ORDER);
			xf.setAttribute("fontId", String(this.add(fonts, font)));
			xf.setAttribute("applyFont", "1");
		}
		if (change.fill !== undefined) {
			if (change.fill === null) xf.setAttribute("fillId", "0");
			else {
				const fill = newElement(this.doc, "fill");
				const p = newElement(this.doc, "patternFill");
				p.setAttribute("patternType", "solid");
				const fg = newElement(this.doc, "fgColor");
				fg.setAttribute("rgb", argb(change.fill));
				const bg = newElement(this.doc, "bgColor");
				bg.setAttribute("indexed", "64");
				p.appendChild(fg);
				p.appendChild(bg);
				fill.appendChild(p);
				xf.setAttribute("fillId", String(this.add(this.list("fills"), fill)));
			}
			xf.setAttribute("applyFill", "1");
		}
		if (sides) {
			const list = this.list("borders");
			const old = children(list, "border")[Number(xf.getAttribute("borderId"))] ?? children(list, "border")[0];
			const border = old ? (old.cloneNode(true) as Element) : newElement(this.doc, "border");
			const { diagonalUp, diagonalDown, ...edges } = sides;
			if (diagonalUp !== undefined || diagonalDown !== undefined) {
				const on = (name: string) => border.getAttribute(name) === "1" || border.getAttribute(name) === "true";
				const up = diagonalUp === undefined ? on("diagonalUp") : !!diagonalUp;
				const down = diagonalDown === undefined ? on("diagonalDown") : !!diagonalDown;
				const line = diagonalUp ?? diagonalDown;
				for (const [name, set] of [["diagonalUp", up], ["diagonalDown", down]] as const) {
					if (set) border.setAttribute(name, "1");
					else border.removeAttribute(name);
				}
				// A new line, or none left: the diagonal line is rewritten. Turning one direction off keeps the other's line.
				if ((!up && !down) || line) {
					for (const c of children(border, "diagonal")) border.removeChild(c);
					const el = newElement(this.doc, "diagonal");
					if (line && (up || down)) {
						el.setAttribute("style", line.style);
						const color = newElement(this.doc, "color");
						if (line.color) color.setAttribute("rgb", argb(line.color));
						else color.setAttribute("indexed", "64");
						el.appendChild(color);
					}
					insertInOrder(border, el, BORDER_ORDER);
				}
			}
			for (const [side, line] of Object.entries(edges) as [Side, BorderLine | null][]) {
				for (const c of children(border)) if (SIDE_NAMES[c.localName] === side) border.removeChild(c);
				const el = newElement(this.doc, this.edge(side));
				if (line) {
					el.setAttribute("style", line.style);
					const color = newElement(this.doc, "color");
					if (line.color) color.setAttribute("rgb", argb(line.color));
					else color.setAttribute("indexed", "64");
					el.appendChild(color);
				}
				insertInOrder(border, el, BORDER_ORDER);
			}
			// Excel lists every edge, empty or not.
			for (const name of ["left", "right", "top", "bottom", "diagonal"]) {
				if (!children(border).some((c) => c.localName === name || (name === "left" && c.localName === "start") || (name === "right" && c.localName === "end"))) insertInOrder(border, newElement(this.doc, this.edge(name)), BORDER_ORDER);
			}
			sortChildren(border, BORDER_ORDER);
			xf.setAttribute("borderId", String(this.add(list, border)));
			xf.setAttribute("applyBorder", "1");
		}
		if (change.align !== undefined || change.wrap !== undefined || change.valign !== undefined || change.rotate !== undefined || change.indent !== undefined || change.indentBy !== undefined) {
			let al = children(xf, "alignment")[0];
			if (!al) {
				al = newElement(this.doc, "alignment");
				insertInOrder(xf, al, XF_ORDER);
			}
			if (change.align !== undefined) {
				if (change.align) al.setAttribute("horizontal", change.align);
				else al.removeAttribute("horizontal");
				// As in Excel, centring (or going back to the usual alignment) takes the indent away.
				if (change.indent === undefined && change.indentBy === undefined && change.align !== "left" && change.align !== "right") al.removeAttribute("indent");
			}
			if (change.wrap !== undefined) {
				if (change.wrap) al.setAttribute("wrapText", "1");
				else al.removeAttribute("wrapText");
			}
			if (change.valign !== undefined) {
				if (change.valign && change.valign !== "bottom") al.setAttribute("vertical", change.valign);
				else al.removeAttribute("vertical");
			}
			if (change.rotate !== undefined) {
				const r = change.rotate ?? 0;
				if (r === 255) al.setAttribute("textRotation", "255");
				else if (r && Math.abs(r) <= 90) al.setAttribute("textRotation", String(r > 0 ? Math.round(r) : 90 - Math.round(r)));
				else al.removeAttribute("textRotation");
			}
			if (change.indent !== undefined || change.indentBy !== undefined) {
				// A step in or out goes from each cell's own indent, as Excel's buttons do.
				const had = ["left", "right", "distributed"].includes(al.getAttribute("horizontal") ?? "") ? Number(al.getAttribute("indent") ?? 0) || 0 : 0;
				const n = Math.max(0, Math.min(250, Math.round(change.indentBy !== undefined ? had + change.indentBy : change.indent ?? 0)));
				if (n) {
					al.setAttribute("indent", String(n));
					// Excel indents only text aligned left or right (or distributed); left is its choice for an unaligned cell.
					if (!["left", "right", "distributed"].includes(al.getAttribute("horizontal") ?? "")) al.setAttribute("horizontal", "left");
				} else al.removeAttribute("indent");
			}
			if (!al.attributes.length) xf.removeChild(al);
			xf.setAttribute("applyAlignment", "1");
		}
		if (change.locked !== undefined) {
			let p = children(xf, "protection")[0];
			if (!p) {
				p = newElement(this.doc, "protection");
				insertInOrder(xf, p, XF_ORDER);
			}
			p.setAttribute("locked", change.locked ? "1" : "0");
			xf.setAttribute("applyProtection", "1");
		}
		if (change.numFmt !== undefined) {
			xf.setAttribute("numFmtId", String(this.numFmt(change.numFmt)));
			xf.setAttribute("applyNumberFormat", "1");
		}
		return this.add(xfs, xf);
	}

	/** The id of a number format, adding a custom one if it isn't built in or already listed. */
	private numFmt(code: string): number {
		let list = children(this.root, "numFmts")[0];
		// Some files give a built-in id a format of their own.
		const own = new Set((list ? children(list, "numFmt") : []).filter((nf) => nf.getAttribute("formatCode") !== code).map((nf) => nf.getAttribute("numFmtId")));
		for (const [id, c] of Object.entries(BUILTIN_FORMATS)) if (c === code && !own.has(id)) return Number(id);
		let max = 163;
		for (const nf of list ? children(list, "numFmt") : []) {
			if (nf.getAttribute("formatCode") === code) return Number(nf.getAttribute("numFmtId"));
			max = Math.max(max, Number(nf.getAttribute("numFmtId")));
		}
		if (!list) {
			list = newElement(this.doc, "numFmts");
			insertInOrder(this.root, list, STYLESHEET_ORDER);
		}
		const nf = newElement(this.doc, "numFmt");
		nf.setAttribute("numFmtId", String(max + 1));
		nf.setAttribute("formatCode", code);
		list.appendChild(nf);
		list.setAttribute("count", String(children(list, "numFmt").length));
		this.changed = true;
		return max + 1;
	}

	private list(name: string): Element {
		let el = children(this.root, name)[0];
		if (!el) {
			el = newElement(this.doc, name);
			insertInOrder(this.root, el, STYLESHEET_ORDER);
		}
		return el;
	}

	/** The index of an element like `el` in a list, appending it if there's none. */
	private add(list: Element, el: Element): number {
		let index = this.keys.get(list);
		if (!index) {
			index = new Map();
			children(list).forEach((c, i) => {
				const k = key(c);
				if (!index!.has(k)) index!.set(k, i);
			});
			this.keys.set(list, index);
		}
		const k = key(el);
		const found = index.get(k);
		if (found !== undefined) return found;
		list.appendChild(el);
		const n = children(list).length;
		list.setAttribute("count", String(n));
		index.set(k, n - 1);
		this.changed = true;
		return n - 1;
	}
}

/** An element's content as a string, ignoring namespace prefixes and attribute order, to find identical entries. */
function key(el: Element): string {
	const attrs = Array.from(el.attributes).filter((a) => !a.name.startsWith("xmlns")).map((a) => `${a.localName ?? a.name}=${a.value}`).sort();
	return `<${el.localName} ${attrs.join(" ")}>${children(el).map(key).join("")}</>`;
}

const argb = (css: string) => `FF${css.replace(/^#/, "").toUpperCase()}`;

/** Puts a new element in its place: after the last of the ones that come before it. Ones not in `order` stay where they are. */
export function insertInOrder(parent: Element, el: Element, order: string[]): void {
	const idx = order.indexOf(el.localName);
	const before = children(parent).filter((c) => { const i = order.indexOf(c.localName); return i !== -1 && i <= idx; }).pop();
	parent.insertBefore(el, before ? before.nextSibling : parent.firstChild);
}

/** Puts `parent`'s children in the order Excel's schema wants, since a copied font or border may have them out of order. Unknown ones go last. */
function sortChildren(parent: Element, order: string[]): void {
	const rank = (e: Element) => (order.includes(e.localName) ? order.indexOf(e.localName) : order.length);
	const sorted = children(parent).map((e, i) => ({ e, i })).sort((a, b) => rank(a.e) - rank(b.e) || a.i - b.i);
	if (sorted.every(({ i }, k) => i === k)) return;
	for (const { e } of sorted) parent.appendChild(e);
}

function children(el: Element, name?: string): Element[] {
	const out: Element[] = [];
	for (let n = el.firstChild; n; n = n.nextSibling) {
		if (n.nodeType === 1 && (!name || (n as Element).localName === name)) out.push(n as Element);
	}
	return out;
}

function all(doc: Document | Element, name: string): Element[] {
	return Array.from(doc.getElementsByTagNameNS("*", name));
}
