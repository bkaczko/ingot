// Formatted cells pasted from another app: the HTML table Excel, Google Sheets, LibreOffice, Numbers and web pages put on
// the clipboard, read into values and formats as Excel reads it (bold, italic, underline, strikethrough, font, size,
// colours, alignment, wrapping, borders, number formats and merged cells).
import type { BorderLine, CellFormat, FormatChange, Side } from "./styles";

export interface PastedCell {
	/** The text shown, typed into the cell as it is. */
	text: string;
	/** The exact number Excel put in the HTML (x:num), when it did. */
	num?: number;
	format?: CellFormat;
	/** A merged cell's size. */
	span?: { rows: number; cols: number };
}

/** Rows of cells; null where a merged cell above or to the left covers the place. */
export type PastedGrid = (PastedCell | null)[][];

type Decls = Map<string, string>;

function parseDecls(text: string): Decls {
	const out: Decls = new Map();
	for (const part of text.split(";")) {
		const i = part.indexOf(":");
		if (i < 0) continue;
		const k = part.slice(0, i).trim().toLowerCase(), v = part.slice(i + 1).trim();
		if (k && v) out.set(k, v.replace(/\s*!important$/i, ""));
	}
	return out;
}

/** Class rules in the page's style sheets (Excel's ".xl65 {...}"), and the rule every cell starts from ("td {...}"). */
function styleRules(doc: Document): { classes: Map<string, Decls>; base: Decls } {
	const classes = new Map<string, Decls>();
	const base: Decls = new Map();
	for (const el of Array.from(doc.getElementsByTagName("style"))) {
		const css = (el.textContent ?? "").replace(/\/\*[\s\S]*?\*\//g, "").replace(/<!--|-->/g, "");
		for (const m of css.matchAll(/([^{}]+)\{([^}]*)\}/g)) {
			const decls = parseDecls(m[2]!);
			for (const sel of m[1]!.split(",").map((x) => x.trim())) {
				const cls = /^(?:td|th)?\.([\w-]+)$/i.exec(sel);
				if (cls) classes.set(cls[1]!.toLowerCase(), new Map([...(classes.get(cls[1]!.toLowerCase()) ?? []), ...decls]));
				else if (/^(td|th)$/i.test(sel)) for (const [k, v] of decls) base.set(k, v);
			}
		}
	}
	return { classes, base };
}

const NAMED: Record<string, string> = {
	black: "#000000", white: "#ffffff", red: "#ff0000", green: "#008000", blue: "#0000ff", yellow: "#ffff00",
	gray: "#808080", grey: "#808080", silver: "#c0c0c0", maroon: "#800000", navy: "#000080", purple: "#800080",
	teal: "#008080", olive: "#808000", lime: "#00ff00", aqua: "#00ffff", fuchsia: "#ff00ff", orange: "#ffa500",
};

/** A CSS colour as "#rrggbb"; null for none or the automatic colour; undefined when it can't be read. */
export function cssColor(v: string | undefined): string | null | undefined {
	if (!v) return undefined;
	const s = v.trim().toLowerCase();
	if (s === "transparent" || s === "none" || s === "windowtext" || s === "auto" || s === "inherit" || s === "initial") return null;
	if (NAMED[s]) return NAMED[s];
	let m = /^#([0-9a-f]{6})$/.exec(s);
	if (m) return `#${m[1]}`;
	m = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(s);
	if (m) return `#${m[1]}${m[1]}${m[2]}${m[2]}${m[3]}${m[3]}`;
	const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/.exec(s);
	if (rgb) {
		if (rgb[4] !== undefined && Number(rgb[4]) === 0) return null;
		return `#${[rgb[1], rgb[2], rgb[3]].map((n) => Math.min(255, Number(n)).toString(16).padStart(2, "0")).join("")}`;
	}
	return undefined;
}

/** A CSS length in points: "11.0pt", "14px", "1em" of 11pt. */
function points(v: string | undefined): number | undefined {
	const m = v ? /^([\d.]+)\s*(pt|px|em|rem)?$/i.exec(v.trim()) : null;
	if (!m) return undefined;
	const n = Number(m[1]), unit = (m[2] ?? "px").toLowerCase();
	return unit === "pt" ? n : unit === "px" ? n * 0.75 : n * 11;
}

/** Undoes CSS escapes ("\0022", "\#") and the quotes around a CSS string. */
function cssString(v: string): string {
	let s = v.trim();
	if (/^(["']).*\1$/.test(s)) s = s.slice(1, -1);
	return s.replace(/\\([0-9a-f]{1,6})\s?|\\(.)/gi, (_m, hex: string | undefined, ch: string | undefined) => (hex ? String.fromCodePoint(parseInt(hex, 16)) : ch!));
}

/** Excel's names for its built-in number formats, as it writes them in mso-number-format. */
const MSO_FORMATS: Record<string, string> = {
	general: "General", standard: "#,##0.00", fixed: "0.00", percent: "0.00%", scientific: "0.00E+00",
	"short date": "m/d/yyyy", "medium date": "d-mmm-yy", "long date": "dddd, mmmm d, yyyy",
	"short time": "h:mm", "medium time": "h:mm AM/PM", "long time": "h:mm:ss AM/PM",
};

/** A border edge as CSS gives it ("1.0pt solid windowtext", "thin dashed #ccc") in Excel's terms; null for none. */
function borderLine(v: string | undefined): BorderLine | null | undefined {
	if (!v) return undefined;
	const s = v.trim().toLowerCase();
	if (/^(none|0|hidden)\b/.test(s) || /\bnone\b/.test(s)) return null;
	const width = /([\d.]+)(pt|px)/.exec(s);
	const pt = width ? (width[2] === "px" ? Number(width[1]) * 0.75 : Number(width[1])) : /\bthick\b/.test(s) ? 2 : /\bmedium\b/.test(s) ? 1 : 0.5;
	if (pt === 0) return null;
	const kind = /\bdouble\b/.test(s) ? "double" : /\bdotted\b/.test(s) ? "dotted" : /\bdashed\b/.test(s) ? (pt >= 1 ? "mediumDashed" : "dashed") : pt >= 2 ? "thick" : pt >= 1 ? "medium" : "thin";
	const colour = cssColor(s.split(/\s+/).find((w) => w.startsWith("#") || w.startsWith("rgb") || NAMED[w] || w === "windowtext"));
	return colour ? { style: kind, color: colour } : { style: kind };
}

/** The format a cell's declarations and markup give it; undefined when it has none. */
function formatOf(td: Element, d: Decls, base: Decls): CellFormat | undefined {
	const change: FormatChange = {};
	const own = (k: string) => (d.get(k) !== base.get(k) ? d.get(k) : undefined);
	// Markup inside the cell counts when it wraps all its text: <b>, <i>, <u>, <s>, <font>.
	const text = (td.textContent ?? "").trim();
	const wraps = (tags: string[]) => {
		for (const tag of tags) for (const el of Array.from(td.getElementsByTagName(tag))) if (text && (el.textContent ?? "").trim() === text) return el;
		return null;
	};
	const weight = own("font-weight");
	if ((weight && (/bold/i.test(weight) || Number(weight) >= 600)) || wraps(["b", "strong"])) change.bold = true;
	if (/italic/i.test(own("font-style") ?? "") || wraps(["i", "em"])) change.italic = true;
	const deco = `${own("text-decoration") ?? ""} ${own("text-decoration-line") ?? ""}`;
	if (/underline/i.test(deco) || /single|double/i.test(own("text-underline-style") ?? "") || wraps(["u"])) change.underline = true;
	if (/line-through/i.test(deco) || wraps(["s", "strike", "del"])) change.strike = true;
	const font = wraps(["font"]);
	const color = cssColor(own("color") ?? font?.getAttribute("color") ?? undefined);
	if (color) change.color = color;
	const fill = cssColor(own("background-color") ?? own("background") ?? td.getAttribute("bgcolor") ?? undefined);
	if (fill && fill !== "#ffffff") change.fill = fill;
	const align = (own("text-align") ?? td.getAttribute("align") ?? "").toLowerCase();
	if (align === "left" || align === "center" || align === "right") change.align = align;
	if (/normal|pre-wrap/i.test(own("white-space") ?? "") && d.get("white-space") !== base.get("white-space")) change.wrap = true;
	const size = points(own("font-size"));
	if (size && size >= 1 && size <= 409) change.size = Math.round(size * 2) / 2;
	const family = (own("font-family") ?? font?.getAttribute("face") ?? "").split(",")[0]?.trim().replace(/^["']|["']$/g, "");
	if (family && !/^(sans-serif|serif|monospace|inherit|system-ui|-apple-system)$/i.test(family)) change.font = family;
	const mso = d.get("mso-number-format");
	if (mso) {
		const f = cssString(mso);
		const named = MSO_FORMATS[f.toLowerCase()];
		const fmt = named ?? f;
		if (fmt && fmt !== "General") change.numFmt = fmt;
	}
	const sides: Partial<Record<Side, BorderLine | null>> = {};
	const all = borderLine(own("border"));
	for (const side of ["top", "right", "bottom", "left"] as Side[]) {
		const line = borderLine(own(`border-${side}`)) ?? all;
		if (line) sides[side] = line;
	}
	const hasSides = Object.keys(sides).length > 0;
	if (!Object.keys(change).length && !hasSides) return undefined;
	return { change, ...(hasSides ? { sides } : {}) };
}

const BLOCK = /^(?:address|article|aside|blockquote|center|dd|details|div|dl|dt|fieldset|figcaption|figure|footer|form|h[1-6]|header|hr|li|main|nav|ol|p|pre|section|summary|table|ul)$/i;
const NOT_SHOWN = /^(?:head|link|meta|script|style|template|title|noscript)$/i;
const elements = (el: Element) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

/** A table's own rows, not those of a table inside one of its cells. */
const ownRows = (table: Element): Element[] => elements(table).flatMap((el) => (/^tr$/i.test(el.nodeName) ? [el] : /^(?:thead|tbody|tfoot)$/i.test(el.nodeName) ? elements(el).filter((x) => /^tr$/i.test(x.nodeName)) : []));
const ownCells = (tr: Element): Element[] => elements(tr).filter((el) => /^(?:td|th)$/i.test(el.nodeName));

/** Text as a cell holds it: line breaks are kept, the spaces HTML adds around them aren't. */
const cellText = (s: string) => s.replace(/\u00a0/g, " ").replace(/[ \t\r]*\n[ \t\r]*/g, "\n").replace(/[ \t\r]+/g, " ").trim();

/** Pasted HTML with a table in it as a grid, the text around its tables in rows of its own; null when there's no table. */
export function readPastedHtml(doc: Document): PastedGrid | null {
	if (!doc.getElementsByTagName("table")[0]) return null;
	const { classes, base } = styleRules(doc);
	const grid: PastedGrid = [];
	let line = "";
	const flush = () => {
		const text = cellText(line);
		line = "";
		if (text) grid.push([{ text }]);
	};
	const walk = (el: Element) => {
		for (const n of Array.from(el.childNodes)) {
			if (n.nodeType === 3) line += (n.nodeValue ?? "").replace(/\s+/g, " ");
			if (n.nodeType !== 1 || NOT_SHOWN.test(n.nodeName)) continue;
			const child = n as Element, block = BLOCK.test(child.nodeName);
			if (block || /^br$/i.test(child.nodeName)) flush();
			if (/^table$/i.test(child.nodeName)) {
				const rows = ownRows(child);
				// A table that only lays a page out, one cell to a row, around another: what's in it, one after the other.
				if (child.getElementsByTagName("table")[0] && rows.every((tr) => ownCells(tr).length <= 1)) for (const tr of rows) for (const td of ownCells(tr)) { walk(td); flush(); }
				else {
					// Such a row with several cells: each holds a table or nothing.
					const nests = (td: Element) => !!td.getElementsByTagName("table")[0];
					let own: Element[] = [];
					const put = () => { for (const row of tableGrid(own, classes, base)) grid.push(row); own = []; };
					for (const tr of rows) {
						const cells = ownCells(tr);
						if (!cells.some(nests) || !cells.every((td) => nests(td) || !cellText(td.textContent ?? ""))) { own.push(tr); continue; }
						put();
						for (const td of cells) { walk(td); flush(); }
					}
					put();
				}
			} else walk(child);
			if (block) flush();
		}
	};
	walk(doc.getElementsByTagName("body")[0] ?? doc.documentElement);
	flush();
	// Fill holes (short rows) so every row is as wide as the widest.
	const w = grid.reduce((m, row) => Math.max(m, row.length), 0);
	for (const row of grid) for (let c = 0; c < w; c++) if (row[c] === undefined) row[c] = { text: "" };
	return grid.length && w ? grid : null;
}

function tableGrid(rows: Element[], classes: Map<string, Decls>, base: Decls): PastedGrid {
	const grid: PastedGrid = [];
	rows.forEach((tr, r) => {
		grid[r] ??= [];
		let c = 0;
		for (const td of ownCells(tr)) {
			while (grid[r][c] !== undefined) c++;
			const decls: Decls = new Map(base);
			for (const cls of (td.getAttribute("class") ?? "").split(/\s+/).filter(Boolean)) for (const [k, v] of classes.get(cls.toLowerCase()) ?? []) decls.set(k, v);
			for (const [k, v] of parseDecls(td.getAttribute("style") ?? "")) decls.set(k, v);
			// Line breaks inside a cell are kept; the spaces HTML adds around them aren't.
			const brs = Array.from(td.getElementsByTagName("br"));
			for (const br of brs) br.parentNode?.replaceChild(td.ownerDocument.createTextNode("\n"), br);
			const text = cellText(td.textContent ?? "");
			const num = td.getAttribute("x:num") ?? td.getAttribute("num");
			const rs = Math.max(1, Number(td.getAttribute("rowspan")) || 1), cs = Math.max(1, Number(td.getAttribute("colspan")) || 1);
			const cell: PastedCell = { text };
			if (num !== null && num !== "" && Number.isFinite(Number(num))) cell.num = Number(num);
			const format = formatOf(td, decls, base);
			if (format) cell.format = format;
			if (rs > 1 || cs > 1) cell.span = { rows: rs, cols: cs };
			for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) {
				grid[r + i] ??= [];
				grid[r + i]![c + j] = i === 0 && j === 0 ? cell : null;
			}
			c += cs;
		}
	});
	return grid;
}
