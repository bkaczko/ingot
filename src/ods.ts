// Reads an OpenDocument spreadsheet (.ods, as LibreOffice and Google Sheets save) into an .xlsx workbook, which is what
// everything else in Ingot works on. Edits are saved into the .ods file itself by ods-write.ts; "Convert to .xlsx" saves
// the workbook read here as an .xlsx file beside it.
//
// What's kept: every sheet's values, formulas (turned from OpenDocument's way of writing them into Excel's), the values
// they were saved with, number formats, bold, italic, underline, strikethrough, font colours and sizes, fills,
// alignment, wrapping, merged cells, column widths and row heights; page setup and rich text are read by ods-page.ts.
import JSZip from "jszip";
import type { ParseXml } from "./xlsx";
import { indexToCol, parseA1 } from "./xlsx";
import { toFileFormula } from "./file-formula";
import { notesVml } from "./comments";
import { autoFilterXml, odsFilterDxf, readOdsFilters } from "./ods-filter";
import type { AutoFilter } from "./filter";
import { mapRefs, moveFormula, parseRefBody, rebase } from "./refs";
import { HELD_METADATA } from "./xlsx-write";
import { isQuarter } from "./pictures";
import { frameTurn } from "./ods-drawings";
import type { FrameTurn } from "./ods-drawings";
import { OdsPages, readFont, richXml } from "./ods-page";
import type { OdsPage, TextRun } from "./ods-page";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
const LOEXT = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
/** A made-up name for the defaults every cell style starts from (style:default-style). */
const DEFAULTS = "\u0000defaults";
const CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
const CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
const DC = "http://purl.org/dc/elements/1.1/";
const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const XLINK = "http://www.w3.org/1999/xlink";
const TABLEOOO = "http://openoffice.org/2009/table";
const CHART = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";

/** The most cells a workbook is read with; past it, a sheet's further rows are left out. */
const MAX_CELLS = 3_000_000;

export class OdsError extends Error {}

/** An .ods file: a zip whose mimetype names an OpenDocument spreadsheet. */
export async function isOds(bytes: Uint8Array): Promise<boolean> {
	if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) return false;
	try {
		const zip = await JSZip.loadAsync(bytes);
		return (await zip.file("mimetype")?.async("string"))?.trim() === "application/vnd.oasis.opendocument.spreadsheet";
	} catch {
		return false;
	}
}

interface Look {
	fmt: string;
	/** A number shown as TRUE or FALSE: what LibreOffice saves for a formula's TRUE. */
	boolean?: boolean;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	color?: string;
	size?: number;
	font?: string;
	fill?: string;
	align?: string;
	valign?: string;
	wrap?: boolean;
	shrink?: boolean;
	/** Excel's textRotation: 1-90 up, 91-180 down, 255 stacked. */
	rotate?: number;
	/** Excel's indent steps (LibreOffice's left margin, 7.5pt a step). */
	indent?: number;
	/** A cell a protected sheet lets people change (LibreOffice's "Protected" unticked). */
	unlocked?: boolean;
	/** Each edge's line, as Excel's style ("thin", "double"…) and colour ("FF000000"); a diagonal as `up` and `down`. */
	border?: Partial<Record<Edge, { style: string; color?: string }>>;
}

type Edge = "left" | "right" | "top" | "bottom" | "up" | "down";

interface OdsCell {
	col: number;
	type: "n" | "s" | "b" | "e" | "str";
	value?: string;
	formula?: string;
	look?: number;
	/** The rows and columns an array formula's results fill, from its own cell. */
	fills?: [number, number];
	/** The parts of a text with fonts of their own. */
	rich?: TextRun[];
}

interface OdsSheet {
	name: string;
	/** A hidden row is marked hidden, as Excel does, apart from a row whose height is 0. */
	rows: { row: number; cells: OdsCell[]; height?: number; hidden?: boolean; level?: number }[];
	widths: Map<number, number>;
	/** The width of the columns that aren't listed: the sheet's longest run of columns alike, to its end. */
	defaultWidth?: number;
	merges: string[];
	/** LibreOffice's AutoFilter on the sheet. */
	filter?: AutoFilter;
	hidden: boolean;
	/** Protected (LibreOffice's Tools › Protect Sheet): only unlocked cells change. */
	protected: boolean;
	/** The protection's password, as LibreOffice keeps it: a hash of it, and which. */
	protectionKey?: { algorithm: string; hash: string };
	/** Notes, by cell reference. */
	comments: Map<string, { text: string; author?: string }>;
	/** Rows and columns frozen at the top and left. */
	frozen?: { rows: number; cols: number };
	/** Conditional formatting, already as Excel's <conditionalFormatting> elements. */
	conditions: string[];
	/** Cells with each data validation (LibreOffice's Data › Validity), by its name. */
	validity: Map<string, Span[]>;
	/** Pictures and charts over the cells. */
	drawings: OdsDrawing[];
	/** The sheet tab's colour, as "FFRRGGBB". */
	tabColor?: string;
	/** Links in cells (LibreOffice's Insert › Hyperlink): a web address, or a place in the workbook as Excel writes it. */
	links: Map<string, { url: string } | { location: string }>;
	/** How deep each grouped column is (Data › Group and Outline), and the columns after a collapsed group. */
	colLevels: Map<number, number>;
	collapsedCols: Set<number>;
	/** Hidden columns, which keep their width for when they're shown again. */
	hiddenCols: Set<number>;
	/** The look of each whole column, by column number: what its empty cells show down to the sheet's last row. */
	colLooks: (number | undefined)[];
	collapsedRows: Set<number>;
	/** How it prints, and what its view leaves out. */
	page?: OdsPage;
}

/** A block of cells, from 1. */
interface Span { r1: number; c1: number; r2: number; c2: number }

/** A picture or chart over a sheet: its top-left corner (a cell, from 1, and how far into it in pixels) and size. */
interface OdsDrawing {
	col: number;
	row: number;
	x: number;
	y: number;
	width: number;
	height: number;
	name?: string;
	image?: { data: Uint8Array; ext: string };
	chart?: OdsChart;
	/** The chart object's folder in the file ("Object 1"), for a chart kept as its own part. */
	object?: string;
	/** What it shows in words (LibreOffice's alternative text). */
	desc?: string;
	/** How it's turned and mirrored; its width and height are its own, before that. */
	turn?: FrameTurn;
	/** Which of the sheet's frames it is, counted in the file's order. */
	frame: number;
}

/** A LibreOffice chart, as much of it as Excel's chart parts hold. */
interface OdsChart {
	kind: "bar" | "line" | "area" | "pie" | "doughnut" | "scatter" | "radar" | "bubble";
	horizontal: boolean;
	grouping: "standard" | "stacked" | "percentStacked";
	title?: string;
	legend: boolean;
	/** Where the legend is, as Excel says it: "r", "l", "t" or "b". */
	legendPos?: string;
	series: { name?: string; nameRef?: string; cats?: string; vals: string; xs?: string; sizes?: string; color?: string }[];
}

export const attr = (el: Element, ns: string, name: string): string | null => el.getAttributeNS(ns, name) ?? (el.getAttribute(name) || null);
export const children = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);

/** A length ("2.258cm", "0.889in", "64pt", "12mm") in pixels, at Excel's 96 per inch. */
function px(len: string | null): number | undefined {
	const m = /^([\d.]+)(cm|mm|in|pt|pc|px)$/.exec(len?.trim() ?? "");
	if (!m) return undefined;
	const n = parseFloat(m[1]!);
	const perInch: Record<string, number> = { cm: 2.54, mm: 25.4, in: 1, pt: 72, pc: 6, px: 96 };
	return Math.round((n / perInch[m[2]!]!) * 96);
}

/** An OpenDocument border ("0.74pt solid #000000") as Excel's line, or null for none. */
function borderLine(value: string): { style: string; color?: string } | null {
	const parts = value.trim().toLowerCase().split(/\s+/);
	if (!parts[0] || parts.includes("none") || parts.includes("hidden")) return null;
	const perPt: Record<string, number> = { cm: 72 / 2.54, mm: 72 / 25.4, in: 72, pt: 1, pc: 12, px: 0.75 };
	const width = parts.map((p) => {
		const m = /^([\d.]+)(cm|mm|in|pt|pc|px)$/.exec(p);
		return m ? parseFloat(m[1]!) * perPt[m[2]!]! : p === "thin" ? 0.75 : p === "medium" ? 1.5 : p === "thick" ? 2.25 : undefined;
	}).find((w) => w !== undefined);
	const pt = width ?? 0.75;
	if (pt === 0) return null;
	const kind = parts.find((p) => /^(?:solid|double|dashed|dotted|fine-dashed|dash-dot|dash-dot-dot|groove|ridge|inset|outset)$/.test(p)) ?? "solid";
	const heavy = pt >= 1.2;
	const style = kind === "double" ? "double"
		: kind === "dotted" ? "dotted"
		: kind === "dashed" || kind === "fine-dashed" ? (heavy ? "mediumDashed" : "dashed")
		: kind === "dash-dot" ? (heavy ? "mediumDashDot" : "dashDot")
		: kind === "dash-dot-dot" ? (heavy ? "mediumDashDotDot" : "dashDotDot")
		: pt < 0.5 ? "hair" : pt < 1.2 ? "thin" : pt < 2.2 ? "medium" : "thick";
	const color = argb(parts.find((p) => p.startsWith("#")) ?? null);
	return color ? { style, color } : { style };
}

/** "#ff0000" as Excel's "FFFF0000"; none for "transparent" or anything else. */
export function argb(c: string | null): string | undefined {
	const m = /^#([0-9a-f]{6})$/i.exec(c?.trim() ?? "");
	return m ? `FF${m[1]!.toUpperCase()}` : undefined;
}

/** A cell's text: its paragraphs on lines, with OpenDocument's runs of spaces, tabs and line breaks. */
/** A cell's first link: a web address, or (from "#Sheet2.A1") a place in the workbook, as Excel writes it ("Sheet2!A1"). */
export function cellLink(cell: Element): { url: string } | { location: string } | null {
	for (const p of children(cell)) {
		if (p.namespaceURI !== TEXT || (p.localName !== "p" && p.localName !== "h")) continue;
		const a = p.getElementsByTagNameNS(TEXT, "a")[0];
		const href = a?.getAttributeNS(XLINK, "href");
		if (!href) continue;
		if (!href.startsWith("#")) return { url: href };
		const place = href.slice(1);
		const m = /^\$?('(?:[^']|'')+'|[^.']+)\.(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)$/.exec(place);
		if (!m) return { location: place };
		const sheet = m[1]!.startsWith("'") ? m[1]!.slice(1, -1).replace(/''/g, "'") : m[1]!;
		return { location: `${/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${m[2]!.replace(/\$/g, "").toUpperCase()}` };
	}
	return null;
}

function cellText(cell: Element): string {
	const out: string[] = [];
	const walk = (el: Element): string => {
		let s = "";
		for (const n of Array.from(el.childNodes)) {
			if (n.nodeType === 3) s += n.nodeValue ?? "";
			else if (n.nodeType === 1) {
				const e = n as Element;
				if (e.namespaceURI === TEXT && e.localName === "s") s += " ".repeat(Math.min(1000, Number(attr(e, TEXT, "c") ?? "1") || 1));
				else if (e.namespaceURI === TEXT && e.localName === "tab") s += "\t";
				else if (e.namespaceURI === TEXT && e.localName === "line-break") s += "\n";
				else if (e.namespaceURI === OFFICE && e.localName === "annotation") continue; // a comment, not the cell's text
				else s += walk(e);
			}
		}
		return s;
	};
	for (const p of children(cell)) if (p.namespaceURI === TEXT && (p.localName === "p" || p.localName === "h")) out.push(walk(p));
	return out.join("\n");
}

// ---------- number formats ----------

/** An OpenDocument number style as an Excel format code. */
const FORMAT_COLORS: Record<string, string> = { "#000000": "Black", "#0000ff": "Blue", "#00ffff": "Cyan", "#00ff00": "Green", "#ff00ff": "Magenta", "#ff0000": "Red", "#ffffff": "White", "#ffff00": "Yellow" };

function formatCode(style: Element): string {
	const kind = style.localName;
	let code = "";
	for (const part of children(style)) {
		if (part.namespaceURI === STYLE && part.localName === "map") continue;
		if (part.namespaceURI === STYLE && part.localName === "text-properties") continue;
		const name = part.localName;
		if (name === "text") code += quoteText(part.textContent ?? "", kind === "date-style" || kind === "time-style");
		else if (name === "number") {
			// No set number of decimals: LibreOffice's "General", as many as the value has.
			if (attr(part, NUMBER, "decimal-places") === null && attr(part, NUMBER, "grouping") !== "true" && Number(attr(part, NUMBER, "min-integer-digits") ?? "1") <= 1) {
				code += "General";
				continue;
			}
			const dec = Math.min(Number(attr(part, NUMBER, "decimal-places") ?? "0") || 0, 30);
			const minInt = Math.min(Number(attr(part, NUMBER, "min-integer-digits") ?? "1") || 0, 30);
			const grouping = attr(part, NUMBER, "grouping") === "true";
			// Leading digits shown as spaces when they're 0 (?), and decimals shown only when needed (# or ?).
			const blank = Math.min(Number(attr(part, LOEXT, "max-blank-integer-digits") ?? "0") || 0, minInt);
			const minDecAttr = attr(part, NUMBER, "min-decimal-places");
			const minDec = minDecAttr === null ? dec : Math.min(Number(minDecAttr) || 0, dec);
			const pad = attr(part, NUMBER, "decimal-replacement") !== null ? "?" : "#";
			let ints = minInt > 0 ? "?".repeat(blank) + "0".repeat(minInt - blank) : "#";
			if (grouping) {
				// "#,##0": a thousands separator, and as many digits always shown as the style asks.
				const digits = "#".repeat(Math.max(4, minInt + 1) - minInt) + ints;
				ints = `${digits[0]},${digits.slice(1)}`;
			}
			const scale = Math.round(Math.log10(Number(attr(part, NUMBER, "display-factor") ?? "1") || 1) / 3);
			code += ints + (dec > 0 ? "." + "0".repeat(minDec) + pad.repeat(dec - minDec) : "") + ",".repeat(Math.max(0, Math.min(scale, 4)));
		} else if (name === "scientific-number") {
			const dec = Number(attr(part, NUMBER, "decimal-places") ?? "2");
			code += `0${dec ? "." + "0".repeat(Math.min(dec, 30)) : ""}E+${"0".repeat(Math.min(Number(attr(part, NUMBER, "min-exponent-digits") ?? "2") || 0, 30))}`;
		} else if (name === "fraction") {
			const d = attr(part, NUMBER, "denominator-value");
			const whole = attr(part, NUMBER, "min-integer-digits");
			const int = whole === null ? "" : `${Number(whole) > 0 ? "0".repeat(Math.min(Number(whole), 30)) : "#"} `;
			code += `${int}${"?".repeat(Math.min(Number(attr(part, NUMBER, "min-numerator-digits") ?? "1") || 0, 30))}/${d ?? "?".repeat(Math.min(Number(attr(part, NUMBER, "min-denominator-digits") ?? "1") || 0, 30))}`;
		} else if (name === "currency-symbol") code += `"${(part.textContent ?? "").replace(/"/g, "")}"`;
		else if (name === "year") code += attr(part, NUMBER, "style") === "long" ? "yyyy" : "yy";
		else if (name === "month") code += attr(part, NUMBER, "textual") === "true" ? (attr(part, NUMBER, "style") === "long" ? "mmmm" : "mmm") : attr(part, NUMBER, "style") === "long" ? "mm" : "m";
		else if (name === "day") code += attr(part, NUMBER, "style") === "long" ? "dd" : "d";
		else if (name === "day-of-week") code += attr(part, NUMBER, "style") === "long" ? "dddd" : "ddd";
		else if (name === "hours") code += kind === "time-style" && attr(style, NUMBER, "truncate-on-overflow") === "false" ? "[h]" : attr(part, NUMBER, "style") === "long" ? "hh" : "h";
		else if (name === "minutes") code += attr(part, NUMBER, "style") === "long" ? "mm" : "m";
		else if (name === "seconds") {
			const dec = Number(attr(part, NUMBER, "decimal-places") ?? "0");
			code += (attr(part, NUMBER, "style") === "long" ? "ss" : "s") + (dec ? "." + "0".repeat(Math.min(dec, 30)) : "");
		} else if (name === "am-pm") code += "AM/PM";
		else if (name === "boolean") code += "TRUE;TRUE;FALSE";
		else if (name === "text-content") code += "@";
		else if (name === "quarter" || name === "week-of-year" || name === "era") code += "";
	}
	if (kind === "percentage-style" && !code.includes("%")) code += "%";
	// A colour Excel's formats can name ([Red]): LibreOffice writes one as the style's text colour.
	const tp = children(style).find((c) => c.namespaceURI === STYLE && c.localName === "text-properties");
	const named = FORMAT_COLORS[(tp ? attr(tp, FO, "color") : null)?.toLowerCase() ?? ""];
	if (named && code.trim() && kind !== "boolean-style" && kind !== "text-style") code = `[${named}]${code}`;
	if (kind === "boolean-style") return "General";
	if (kind === "text-style") return code.includes("@") ? code : "General";
	if (code.trim()) return code;
	// A style of only empty text shows nothing (a "hide zeros" or "hide all" style); one with no parts at all is General.
	return children(style).some((c) => c.namespaceURI === NUMBER) ? '""' : "General";
}

/** Literal text in a format code: characters Excel shows as they are stay bare (a percent sign scales, as it should in a
 *  percentage style); the rest are quoted. */
function quoteText(t: string, dated = false): string {
	let out = "", run = "";
	const flush = () => {
		if (run) out += `"${run}"`;
		run = "";
	};
	for (const ch of t) {
		if (ch === '"') continue;
		// A comma means thousands in a number's format, but is only a comma in a date's.
		if (/[$\-+/():! %]/.test(ch) || (dated && ch === ",")) {
			flush();
			out += ch;
		} else run += ch;
	}
	flush();
	return out;
}

/** A number style with its conditions (number:map: positive;negative), as one Excel code with sections. */
function fullFormat(name: string, styles: Map<string, Element>, depth = 0): string {
	const style = styles.get(name);
	if (!style || depth > 4) return "General";
	const own = formatCode(style);
	const maps = children(style).filter((c) => c.namespaceURI === STYLE && c.localName === "map");
	if (!maps.length) return own;
	const sections: (string | undefined)[] = [];
	const conditional: string[] = [];
	for (const m of maps) {
		const other = attr(m, STYLE, "apply-style-name");
		const cond = /^value\(\)\s*(>=|<=|!=|=|<|>)\s*(-?[\d.]+(?:E[+-]?\d+)?)$/i.exec((attr(m, STYLE, "condition") ?? "").trim());
		if (!other || !cond) continue;
		const code = fullFormat(other, styles, depth + 1);
		const op = cond[1]!, n = Number(cond[2]);
		// A condition every number meets (LibreOffice's way of giving a text format a number format): that format.
		if (((op === "<=" || op === "<") && n >= 1e300) || ((op === ">=" || op === ">") && n <= -1e300)) return code;
		if (n === 0 && (op === ">=" || op === ">")) sections[0] = code;
		else if (n === 0 && op === "<") sections[1] = code;
		else if (n === 0 && op === "=") sections[2] = code;
		else if (conditional.length < 2) conditional.push(`[${op === "!=" ? "<>" : op}${n}]${code}`);
	}
	if (conditional.length) return [...conditional, ...conditional.length === 1 && sections[1] !== undefined ? [sections[1]] : [], own].join(";");
	// The style's own code is the case its maps don't cover: negatives, usually. A text format's own code is for text only.
	const ownForNumbers = style.localName === "text-style" ? undefined : own;
	// Positive, negative and zero (LibreOffice's own part), and text after them.
	if (sections[0] !== undefined && sections[1] !== undefined) {
		if (style.localName === "text-style") return `${sections[0]};${sections[1]};${sections[2] ?? "General"};${own}`;
		if (sections[2] === undefined) return `${sections[0]};${sections[1]};${own}`;
	}
	if (sections[0] !== undefined && sections[1] === undefined) return ownForNumbers === undefined ? sections[0] : `${sections[0]};${ownForNumbers}`;
	if (sections[0] === undefined && sections[1] !== undefined) return `${ownForNumbers ?? "General"};${sections[1]}`;
	return sections.filter((x) => x !== undefined).join(";") || own;
}

// ---------- formulas ----------

/** An OpenDocument formula ("of:=SUM([.B2:.C4])") as Excel writes it in a file ("SUM(B2:C4)"), or null when it can't be. */
export function excelFormula(f: string): string | null {
	let s = f.trim();
	const prefix = /^([a-z]+):=/i.exec(s), old = prefix?.[1]!.toLowerCase() === "oooc";
	if (prefix) {
		const ns = prefix[1]!.toLowerCase();
		s = s.slice(prefix[0].length);
		// Excel's own syntax, as LibreOffice writes it for a file that came from Excel.
		if (ns === "msoxl") return s;
		if (ns !== "of" && ns !== "oooc") return null;
	} else if (s.startsWith("=")) s = s.slice(1);
	let out = "";
	for (let i = 0; i < s.length;) {
		const ch = s[i]!;
		if (ch === '"') {
			let j = i + 1;
			while (j < s.length && !(s[j] === '"' && s[j + 1] !== '"')) j += s[j] === '"' ? 2 : 1;
			out += s.slice(i, j + 1);
			i = j + 1;
			continue;
		}
		if (ch === "[") {
			let j = i + 1;
			let quoted = false;
			for (; j < s.length; j++) {
				if (s[j] === "'") quoted = !quoted;
				else if (s[j] === "]" && !quoted) break;
			}
			const ref = reference(s.slice(i + 1, j));
			if (ref === null) return null;
			out += ref;
			i = j + 1;
			continue;
		}
		if (ch === ";") {
			out += ",";
			i++;
			continue;
		}
		// A matrix's row separator ({1;2|3;4} in OpenDocument).
		if (ch === "|") {
			out += ";";
			i++;
			continue;
		}
		// An error value (#DIV/0!), whose "!" isn't the intersection below.
		const error = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!)/i.exec(s.slice(i));
		if (error) {
			out += error[0].toUpperCase();
			i += error[0].length;
			continue;
		}
		// The union of ranges: a comma in Excel, in parentheses (below).
		if (ch === "~") {
			out += UNION;
			i++;
			continue;
		}
		// The intersection of ranges: a space in Excel.
		if (ch === "!") {
			out = out.trimEnd() + " ";
			i++;
			while (s[i] === " ") i++;
			continue;
		}
		out += ch;
		i++;
	}
	// Functions OpenDocument names its own way. (OpenOffice's older formulas have Excel's older FDIST and FINV.)
	out = out.split(QUOTED).map((part, i) => (i % 2 ? part : part.replace(/(^|[^\w.])([A-Z][\w.]*)(?=\()/gi, (_m, before: string, name: string) => before + excelName(name, old)))).join("");
	// LibreOffice's own functions, which Excel doesn't have: the cell keeps its value only.
	if (/\b(?:ORG\.(?:OPENOFFICE|LIBREOFFICE)\.|MULTIPLE\.OPERATIONS\b)/i.test(out)) return null;
	const joined = unions(out);
	if (joined === null) return null;
	try {
		return toFileFormula(joined);
	} catch {
		return null;
	}
}

/** Text and sheet names in quotes, as a split keeps them. */
const QUOTED = /("(?:[^"]|"")*"|'(?:[^']|'')*')/;
/** Stands for a union's "~" until its place in the formula is known. */
const UNION = "\uE002";

/**
 * Unions as Excel writes them: a comma, in parentheses of their own ("RANK(1,(A1,B1))"). Null when one is part of a sum
 * or the like, which Ingot doesn't take apart. F.DIST gets the last argument OpenDocument can leave out.
 */
function unions(formula: string): string | null {
	if (!formula.includes(UNION) && !/\bF\.DIST\(/i.test(formula)) return formula;
	interface Part { call: string | null; args: number; start: number; union: boolean; sum: boolean }
	let braces = 0;
	const stack: Part[] = [{ call: "", args: 1, start: 0, union: false, sum: false }];
	let out = "";
	const end = (): boolean => {
		const p = stack.at(-1)!;
		if (p.union && p.sum) return false;
		if (p.union && p.call !== null) out = `${out.slice(0, p.start)}(${out.slice(p.start).trim()})`;
		return true;
	};
	for (const [k, part] of formula.split(QUOTED).entries()) {
		if (k % 2) { out += part; continue; }
		for (const ch of part) {
			const p = stack.at(-1)!;
			if (ch === "{") braces++;
			else if (ch === "}") braces--;
			if (braces) { out += ch; continue; }
			if (ch === "(") {
				const name = /[\p{L}\p{N}_.)]$/u.test(out.slice(-1)) ? /[\w.]*$/.exec(out.slice(-40))![0] : null;
				out += ch;
				stack.push({ call: name, args: 1, start: out.length, union: false, sum: false });
				continue;
			}
			if (ch === ")" && stack.length > 1) {
				if (!end()) return null;
				if (/^F\.DIST$/i.test(p.call ?? "") && p.args === 3) out += ",TRUE()";
				stack.pop();
			} else if (ch === ",") {
				if (!end()) return null;
				Object.assign(p, { args: p.args + 1, start: out.length + 1, union: false, sum: false });
			} else if (ch === UNION) {
				p.union = true;
				out += ",";
				continue;
			} else if (/[-+*/^&=<>%]/.test(ch)) p.sum = true;
			out += ch;
		}
	}
	return stack.length === 1 && end() ? out : null;
}

/** What OpenDocument calls some of Excel's functions. Its FDIST and FINV are F.DIST and F.INV: Excel's own older two are LEGACY.FDIST and LEGACY.FINV. */
const RENAMED: Record<string, string> = { ERRORTYPE: "ERROR.TYPE", FORMULA: "FORMULATEXT", "CEILING.XCL": "CEILING", "FLOOR.XCL": "FLOOR", FDIST: "F.DIST", FINV: "F.INV", SKEWP: "SKEW.P" };
const excelName = (name: string, old: boolean): string => {
	if (old && /^(?:FDIST|FINV)$/i.test(name)) return name;
	const theirs = /^(?:COM\.MICROSOFT|LEGACY)\.(?=[A-Z])/i.exec(name);
	return theirs ? name.slice(theirs[0].length) : RENAMED[name.toUpperCase()] ?? name;
};

/**
 * A name's formula written for the cell `base` as Excel stores it, for A1. What's relative goes round the sheet's edge:
 * the cell to the left of A1 is XFD1.
 */
function fromA1(formula: string, base: string | null, only: boolean): string {
	const m = /^(.*)\.\$?([A-Z]{1,3})\$?(\d+)$/i.exec(base ?? ""), at = m && parseA1(m[2]! + m[3]!);
	if (!at) return formula;
	// One without a sheet means the one it was written on; the only sheet there is, or for cells that don't move.
	const sheet = /^(.*!)\$A\$1$/.exec(reference(`${m[1]}.$A$1`) ?? "")?.[1] ?? "";
	return mapRefs(rebase(formula, 1 - at.row, 1 - at.col), (t) => {
		const p = t.prefix ? null : parseRefBody(t.body);
		const fixed = p && (p.r1 === undefined || (p.abs.r1 && p.abs.r2)) && (p.c1 === undefined || (p.abs.c1 && p.abs.c2));
		return (p && (only || fixed) ? sheet : t.prefix) + t.body;
	});
}

/** One OpenDocument reference ("$Sheet1.A1:.B2", ".A1", "'My Sheet'.$A$1") in Excel's form. */
function reference(r: string): string | null {
	const parts = r.split(":");
	if (parts.length > 2) return null;
	let sheet: string | null = null, last: string | null = null;
	const cells: string[] = [];
	for (const [k, p] of parts.entries()) {
		const m = /^(\$?)(?:('(?:[^']|'')+'|[^.'[\]]*))?\.(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)$/.exec(p.trim());
		if (!m) {
			if (/#REF!/.test(p)) return "#REF!";
			return null;
		}
		const name = m[2] ? m[2].replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : null;
		if (name) {
			if (k === 0) sheet = name;
			// Across sheets: Excel's 3-D reference, Sheet1:Sheet3!B1.
			else if (sheet !== name) {
				if (sheet === null) return null;
				last = name;
			}
		}
		cells.push(m[3]!.toUpperCase());
	}
	const body = cells.join(":");
	if (!sheet) return body;
	const plain = (n: string) => /^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) && !/^[A-Za-z]{1,3}\d+$/.test(n);
	if (last !== null) return plain(sheet) && plain(last) ? `${sheet}:${last}!${body}` : `'${`${sheet}:${last}`.replace(/'/g, "''")}'!${body}`;
	const quoted = plain(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
	return `${quoted}!${body}`;
}

// ---------- pictures and charts ----------

/** LibreOffice's column width and row height when the file doesn't give one, in pixels. */
const DEFAULT_COL_PX = 85, DEFAULT_ROW_PX = 17;

/** How wide each of a sheet's columns is and how tall each row, in pixels, as its drawings are placed by; 0 for a hidden one. */
export interface OdsGrid {
	col: (c: number) => number;
	row: (r: number) => number;
	/** The size a column or row has of its own, hidden or not; undefined without one. */
	own: (axis: "row" | "col", n: number) => number | undefined;
}

function odsGrid(sheet: OdsSheet): OdsGrid {
	const heights = new Map(sheet.rows.map((r) => [r.row, r.hidden ? 0 : r.height ?? DEFAULT_ROW_PX]));
	const tall = new Map(sheet.rows.filter((r) => r.hidden && r.height !== undefined).map((r) => [r.row, r.height!]));
	const wide = (c: number) => sheet.widths.get(c) ?? sheet.defaultWidth;
	return {
		col: (c) => (sheet.hiddenCols.has(c) ? 0 : wide(c) ?? DEFAULT_COL_PX), row: (r) => heights.get(r) ?? DEFAULT_ROW_PX,
		own: (axis, n) => (axis === "col" ? wide(n) : tall.get(n)),
	};
}

/** An ODF length ("2.5cm", "0.3in") in pixels. */
function length(v: string | null): number {
	const m = /^(-?[\d.]+)(cm|mm|in|pt|pc|px)?$/.exec(v?.trim() ?? "");
	if (!m) return 0;
	const n = Number(m[1]);
	return n * ({ cm: 96 / 2.54, mm: 96 / 25.4, in: 96, pt: 96 / 72, pc: 16, px: 1 } as Record<string, number>)[m[2] ?? "px"]!;
}

const IMAGE_TYPES: Record<string, string> = { png: "png", jpg: "jpeg", jpeg: "jpeg", gif: "gif", bmp: "bmp", svg: "svg", webp: "webp" };

/** A frame's picture, or its chart; undefined for anything else (shapes, text boxes, other embedded objects). */
async function odsDrawing(zip: JSZip, frame: Element, parseXml: ParseXml): Promise<Omit<OdsDrawing, "col" | "row" | "x" | "y" | "width" | "height" | "frame"> | undefined> {
	const name = attr(frame, DRAW, "name") ?? undefined;
	const object = children(frame).find((x) => x.namespaceURI === DRAW && x.localName === "object");
	if (object) {
		const href = (attr(object, XLINK, "href") ?? "").replace(/^\.\//, "").replace(/\/$/, "");
		const xml = href ? await zip.file(`${href}/content.xml`)?.async("string") : undefined;
		// A flat file keeps the chart's document inside the frame.
		const inline = children(object).find((x) => x.namespaceURI === OFFICE && x.localName === "document");
		const chart = xml ? odsChart(parseXml(xml.replace(/^\uFEFF/, ""))) : inline ? odsChart(inline) : undefined;
		return chart ? { chart, ...name ? { name } : {}, ...xml ? { object: href } : {} } : undefined;
	}
	const image = children(frame).find((x) => x.namespaceURI === DRAW && x.localName === "image");
	if (!image) return undefined;
	const href = (attr(image, XLINK, "href") ?? "").replace(/^\.\//, "");
	let data: Uint8Array | undefined, ext = "";
	if (href) {
		ext = IMAGE_TYPES[/\.(\w+)$/.exec(href)?.[1]?.toLowerCase() ?? ""] ?? IMAGE_TYPES[(attr(image, DRAW, "mime-type") ?? "").replace(/^image\//, "").replace("svg+xml", "svg")] ?? "";
		data = await zip.file(href)?.async("uint8array");
	} else {
		// A flat file keeps the picture in the XML.
		const bin = children(image).find((x) => x.namespaceURI === OFFICE && x.localName === "binary-data")?.textContent?.replace(/\s+/g, "");
		if (bin && bin.length < 54_000_000) {
			data = Uint8Array.from(atob(bin), (ch) => ch.charCodeAt(0));
			ext = IMAGE_TYPES[(attr(image, DRAW, "mime-type") ?? "").replace(/^image\//, "").replace("svg+xml", "svg")] ?? sniffImage(data);
		}
	}
	if (!data?.length || !ext) return undefined;
	return { image: { data, ext }, ...name ? { name } : {} };
}

/** An image's type from its first bytes. */
function sniffImage(b: Uint8Array): string {
	if (b[0] === 0x89 && b[1] === 0x50) return "png";
	if (b[0] === 0xff && b[1] === 0xd8) return "jpeg";
	if (b[0] === 0x47 && b[1] === 0x49) return "gif";
	if (b[0] === 0x42 && b[1] === 0x4d) return "bmp";
	return "";
}

/** A chart object's content.xml as a chart Ingot draws, or undefined for a kind it can't (stock charts, for one). */
function odsChart(doc: Document | Element): OdsChart | undefined {
	const chart = doc.getElementsByTagNameNS(CHART, "chart")[0];
	if (!chart) return undefined;
	const styles = new Map<string, Element>();
	for (const st of Array.from(doc.getElementsByTagNameNS(STYLE, "style"))) styles.set(attr(st, STYLE, "name") ?? "", st);
	const prop = (style: string | null, kind: string, ns: string, name: string) => {
		const st = style ? styles.get(style) : undefined;
		const p = st ? children(st).find((x) => x.localName === kind) : undefined;
		return p ? attr(p, ns, name) : null;
	};
	const cls = (attr(chart, CHART, "class") ?? "").replace(/^chart:/, "");
	const kind = ({ bar: "bar", line: "line", area: "area", circle: "pie", ring: "doughnut", scatter: "scatter", radar: "radar", "filled-radar": "radar", bubble: "bubble" } as Record<string, OdsChart["kind"]>)[cls];
	if (!kind) return undefined;
	const plot = doc.getElementsByTagNameNS(CHART, "plot-area")[0];
	if (!plot) return undefined;
	const plotStyle = attr(plot, CHART, "style-name");
	const flag = (name: string) => prop(plotStyle, "chart-properties", CHART, name) === "true";
	// The first range given ("Data.B2:Data.B5"), as Excel writes it ("Data!B2:B5"); a single cell given as a range, as one.
	const ref = (r: string | null) => {
		const x = r ? reference(rangeList(r)[0] ?? "") : null;
		return x && x !== "#REF!" ? x.replace(/!([A-Z]+\d+):\1$/, "!$1") : undefined;
	};
	const xAxis = children(plot).find((x) => x.localName === "axis" && attr(x, CHART, "dimension") === "x");
	const categories = xAxis ? children(xAxis).find((x) => x.localName === "categories") : undefined;
	const cats = categories ? ref(attr(categories, TABLE, "cell-range-address")) : undefined;
	const series: OdsChart["series"] = [];
	for (const s of children(plot).filter((x) => x.namespaceURI === CHART && x.localName === "series")) {
		const vals = ref(attr(s, CHART, "values-cell-range-address"));
		if (!vals) continue;
		const domains = children(s).filter((x) => x.localName === "domain").map((d) => ref(attr(d, TABLE, "cell-range-address")));
		const st = attr(s, CHART, "style-name");
		const color = (prop(st, "graphic-properties", DRAW, "fill-color") ?? (kind === "line" || kind === "scatter" || kind === "radar" ? prop(st, "graphic-properties", SVG, "stroke-color") : null))?.replace(/^#/, "").toUpperCase();
		const label = attr(s, CHART, "label-cell-address");
		series.push({
			vals,
			...label && ref(label) ? { nameRef: ref(label) } : {},
			...kind === "scatter" || kind === "bubble" ? (domains[kind === "bubble" ? 1 : 0] ? { xs: domains[kind === "bubble" ? 1 : 0] } : cats ? { xs: cats } : {}) : cats ? { cats } : {},
			...kind === "bubble" && domains[0] ? { sizes: vals, vals: domains[0] } : {},
			...color && /^[0-9A-F]{6}$/.test(color) && kind !== "pie" && kind !== "doughnut" ? { color } : {},
		});
	}
	const title = children(chart).find((x) => x.localName === "title");
	const legendEl = children(chart).find((x) => x.localName === "legend");
	const legend = !!legendEl;
	const legendPos = ({ start: "l", top: "t", bottom: "b" } as Record<string, string>)[(legendEl ? attr(legendEl, CHART, "legend-position") : null) ?? ""];
	return {
		...legendPos ? { legendPos } : {},
		kind,
		horizontal: kind === "bar" && flag("vertical"),
		grouping: flag("percentage") ? "percentStacked" : flag("stacked") ? "stacked" : "standard",
		...title?.textContent?.trim() ? { title: title.textContent.trim() } : {},
		legend,
		series,
	};
}

/** A chart as Excel's chart part (chartN.xml), its sheet names as formulas name them. */
function chartXml(chart: OdsChart, rename: (formula: string) => string): string {
	const f = (r: string) => `<c:f>${esc(rename(r))}</c:f>`;
	const text = (t: string) => `<c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${escText(t)}</a:t></a:r></a:p></c:rich></c:tx>`;
	const line = chart.kind === "line" || chart.kind === "scatter" || chart.kind === "radar";
	const ser = chart.series.map((s, i) => {
		const fill = s.color ? `<c:spPr>${line ? `<a:ln w="28575"><a:solidFill><a:srgbClr val="${s.color}"/></a:solidFill></a:ln>` : `<a:solidFill><a:srgbClr val="${s.color}"/></a:solidFill>`}</c:spPr>` : "";
		const name = s.nameRef ? `<c:tx><c:strRef>${f(s.nameRef)}</c:strRef></c:tx>` : "";
		const head = `<c:idx val="${i}"/><c:order val="${i}"/>${name}${fill}`;
		if (chart.kind === "scatter" || chart.kind === "bubble") {
			return `<c:ser>${head}${s.xs ? `<c:xVal><c:numRef>${f(s.xs)}</c:numRef></c:xVal>` : ""}<c:yVal><c:numRef>${f(s.vals)}</c:numRef></c:yVal>`
				+ (chart.kind === "bubble" ? `<c:bubbleSize><c:numRef>${f(s.sizes ?? s.vals)}</c:numRef></c:bubbleSize>` : "") + "</c:ser>";
		}
		return `<c:ser>${head}${s.cats ? `<c:cat><c:strRef>${f(s.cats)}</c:strRef></c:cat>` : ""}<c:val><c:numRef>${f(s.vals)}</c:numRef></c:val></c:ser>`;
	}).join("");
	const axes = '<c:axId val="500000001"/><c:axId val="500000002"/>';
	const grouping = `<c:grouping val="${chart.kind === "bar" && chart.grouping === "standard" ? "clustered" : chart.grouping}"/>`;
	let plot: string;
	switch (chart.kind) {
		case "bar": plot = `<c:barChart><c:barDir val="${chart.horizontal ? "bar" : "col"}"/>${grouping}<c:varyColors val="0"/>${ser}${chart.grouping !== "standard" ? '<c:overlap val="100"/>' : ""}${axes}</c:barChart>`; break;
		case "line": plot = `<c:lineChart>${grouping}<c:varyColors val="0"/>${ser}<c:marker val="1"/>${axes}</c:lineChart>`; break;
		case "area": plot = `<c:areaChart>${grouping}<c:varyColors val="0"/>${ser}${axes}</c:areaChart>`; break;
		case "pie": plot = `<c:pieChart><c:varyColors val="1"/>${ser}</c:pieChart>`; break;
		case "doughnut": plot = `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:holeSize val="50"/></c:doughnutChart>`; break;
		case "scatter": plot = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${axes}</c:scatterChart>`; break;
		case "radar": plot = `<c:radarChart><c:radarStyle val="marker"/><c:varyColors val="0"/>${ser}${axes}</c:radarChart>`; break;
		case "bubble": plot = `<c:bubbleChart><c:varyColors val="0"/>${ser}${axes}</c:bubbleChart>`; break;
	}
	const pie = chart.kind === "pie" || chart.kind === "doughnut";
	const xy = chart.kind === "scatter" || chart.kind === "bubble";
	const catPos = chart.horizontal ? "l" : "b", valPos = chart.horizontal ? "b" : "l";
	const axisXml = pie ? "" : (xy
		? `<c:valAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="500000002"/></c:valAx>`
		: `<c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${catPos}"/><c:crossAx val="500000002"/></c:catAx>`)
		+ `<c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${valPos}"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="500000001"/></c:valAx>`;
	return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart>'
		+ (chart.title ? `<c:title>${text(chart.title)}<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>')
		+ `<c:plotArea><c:layout/>${plot}${axisXml}</c:plotArea>`
		+ (chart.legend ? `<c:legend><c:legendPos val="${chart.legendPos ?? "r"}"/><c:overlay val="0"/></c:legend>` : "")
		+ '<c:plotVisOnly val="1"/></c:chart></c:chartSpace>';
}

// ---------- reading ----------

function dateSerial(v: string, nullDate: number): number | null {
	const m = /^(-?\d{4,})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?)?/.exec(v);
	if (!m) return null;
	const day = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])) / 86400000;
	const secs = m[4] ? Number(m[4]) * 3600 + Number(m[5]) * 60 + Number(m[6]) + (m[7] ? Number(`0.${m[7]}`) : 0) : 0;
	return day - nullDate + secs / 86400;
}

function duration(v: string): number | null {
	const m = /^(-)?P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?$/.exec(v.trim());
	if (!m) return null;
	const days = Number(m[2] ?? 0) + (Number(m[3] ?? 0) * 3600 + Number(m[4] ?? 0) * 60 + Number(m[5] ?? 0)) / 86400;
	return m[1] ? -days : days;
}

/** Reads the workbook's sheets, formats and looks. */
interface OdsName {
	name: string;
	/** The sheet a name belongs to, by index; none for the whole workbook's. */
	scope?: number;
	formula: string;
}

/** Named ranges and expressions, as Excel's defined names; those Excel can't hold are left out. */
function names(el: Element, scope: number | undefined, out: OdsName[], only: boolean): void {
	const list = children(el).find((c) => c.namespaceURI === TABLE && c.localName === "named-expressions");
	if (!list) return;
	for (const n of children(list)) {
		// Characters Excel doesn't allow in a name become "_", as LibreOffice does when it saves .xlsx.
		const name = (attr(n, TABLE, "name") ?? "").replace(/(?!^)[^\p{L}\p{N}_.]/gu, "_");
		// LibreOffice's copies of Excel's own names (print areas, filters) and names Excel wouldn't take.
		if (!/^[\p{L}_\\][\p{L}\p{N}_.]*$/u.test(name) || /^Excel_BuiltIn_/i.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name) || /^R\d*C\d*$/i.test(name)) continue;
		let formula: string | null = null;
		if (n.localName === "named-range") {
			const range = attr(n, TABLE, "cell-range-address") ?? "";
			// Several ranges are separated by spaces outside quoted sheet names; Excel's names hold one.
			formula = /\s/.test(range.trim().replace(/'(?:[^']|'')*'/g, "''")) ? null : reference(range);
		} else if (n.localName === "named-expression") formula = excelFormula(attr(n, TABLE, "expression") ?? "");
		if (formula) out.push({ name, scope, formula: fromA1(formula, attr(n, TABLE, "base-cell-address"), only) });
	}
}

const body0 = (doc: Document): Element | undefined => doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];

/** Splits "a;b" or "a,b" at the top level (not inside quotes, brackets or parentheses). */
function topArgs(s: string): string[] {
	const out: string[] = [];
	let depth = 0, start = 0, quote = false;
	for (let i = 0; i < s.length; i++) {
		const ch = s[i];
		if (ch === '"') quote = !quote;
		else if (quote) continue;
		else if (ch === "(" || ch === "[") depth++;
		else if (ch === ")" || ch === "]") depth--;
		else if ((ch === ";" || ch === ",") && !depth) {
			out.push(s.slice(start, i));
			start = i + 1;
		}
	}
	out.push(s.slice(start));
	return out.map((a) => a.trim());
}

/** A check's formula in Excel's form, without its "=". */
const xlFormula = (f: string): string | null => excelFormula(`of:=${f}`);

/** A data validation: its attributes as Excel's <dataValidation> has them, its formulas in Excel's form, and the cell they're written for. */
interface OdsCheck { attrs: string; f1: string | null; f2: string | null; base: { row: number; col: number } | null }

/** The cell an address names ("'My Sheet'.$B$2"), whatever its sheet. */
function baseCell(address: string | null): { row: number; col: number } | null {
	const m = /\.\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(address?.trim() ?? "");
	return m ? parseA1(`${m[1]!.toUpperCase()}${m[2]}`) : null;
}

/** The top left of all the blocks together, which Excel writes a rule's or check's formulas for. */
const topLeft = (spans: Span[]) => ({ row: spans.reduce((n, s) => Math.min(n, s.r1), Infinity), col: spans.reduce((n, s) => Math.min(n, s.c1), Infinity) });

/** LibreOffice's data validations (Data › Validity) as Excel's, by name. */
function validations(body: Element | undefined): Map<string, OdsCheck> {
	const out = new Map<string, OdsCheck>();
	const list = body && children(body).find((x) => x.namespaceURI === TABLE && x.localName === "content-validations");
	for (const v of list ? children(list) : []) {
		const name = attr(v, TABLE, "name"), cond = attr(v, TABLE, "condition")?.replace(/^(?:of|oooc):/, "") ?? "";
		if (!name) continue;
		let type = "", operator = "", f1: string | null = null, f2: string | null = null;
		const inList = /^cell-content-is-in-list\((.*)\)$/s.exec(cond);
		// Excel's Custom: a formula that's true for what's allowed.
		const custom = /^is-true-formula\((.*)\)$/s.exec(cond);
		if (inList) {
			type = "list";
			const items = topArgs(inList[1]!);
			if (items.every((i) => /^"(?:[^"]|"")*"$/.test(i))) f1 = `"${items.map((i) => i.slice(1, -1)).join(",")}"`;
			else if (items.length === 1) f1 = xlFormula(items[0]!);
		} else if (custom) {
			type = "custom";
			f1 = xlFormula(custom[1]!);
		} else {
			const kind = /^cell-content-is-(whole-number|decimal-number|date|time)\(\)\s+and\s+(.*)$/s.exec(cond) ?? /^(cell-content-text-length)(.*)$/s.exec(cond);
			if (kind) {
				type = ({ "whole-number": "whole", "decimal-number": "decimal", date: "date", time: "time", "cell-content-text-length": "textLength" } as Record<string, string>)[kind[1]!] ?? "";
				const rest = kind[2]!.replace(/^cell-content-text-length/, "").replace(/^-(?=is-)/, "").trim();
				const between = /^(?:cell-content-)?(?:is-)?(not-)?between\((.*)\)$/s.exec(rest);
				const cmp = /^(?:cell-content)?(?:\(\))?\s*(<=|>=|!=|<|>|=)\s*(.*)$/s.exec(rest);
				if (between) {
					operator = between[1] ? "notBetween" : "between";
					const [a, b] = topArgs(between[2]!);
					f1 = a !== undefined ? xlFormula(a) : null;
					f2 = b !== undefined ? xlFormula(b) : null;
				} else if (cmp) {
					operator = ({ "<": "lessThan", ">": "greaterThan", "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual", "=": "equal", "!=": "notEqual" } as Record<string, string>)[cmp[1]!]!;
					f1 = xlFormula(cmp[2]!);
				}
			}
		}
		const help = children(v).find((x) => x.localName === "help-message");
		const title = help && attr(help, TABLE, "title"), prompt = help ? cellText(help) : "";
		// Any value allowed, but with a message to show: Excel keeps that as a check too.
		const any = !cond && !!(title || prompt);
		if (!any && (!type || f1 === null)) continue;
		// Without a message, or with it turned off, LibreOffice lets anything in.
		const err = children(v).find((x) => x.localName === "error-message");
		const style = (err && attr(err, TABLE, "message-type")) ?? "stop";
		const shown = !!err && attr(err, TABLE, "display") !== "false";
		const errorTitle = err && attr(err, TABLE, "title"), text = err ? cellText(err) : "";
		const hideList = ["no", "none"].includes(attr(v, TABLE, "display-list") ?? "");
		out.set(name, {
			attrs: `${any ? "" : `type="${type}"`}${operator ? ` operator="${operator}"` : ""}${attr(v, TABLE, "allow-empty-cell") !== "false" ? ' allowBlank="1"' : ""}${hideList ? ' showDropDown="1"' : ""}`
				+ `${style !== "stop" ? ` errorStyle="${esc(style)}"` : ""}${help && attr(help, TABLE, "display") !== "false" ? ' showInputMessage="1"' : ""} showErrorMessage="${shown ? 1 : 0}"`
				+ `${errorTitle ? ` errorTitle="${escAttr(errorTitle)}"` : ""}${text ? ` error="${escAttr(text)}"` : ""}${title ? ` promptTitle="${escAttr(title)}"` : ""}${prompt ? ` prompt="${escAttr(prompt)}"` : ""}`,
			f1, f2, base: baseCell(attr(v, TABLE, "base-cell-address")),
		});
	}
	return out;
}

/** A check on the cells `spans` as Excel's element: its formulas written for their top left. */
function checkXml(c: OdsCheck, spans: Span[], rename: (f: string) => string): string {
	const to = topLeft(spans), from = c.base ?? to;
	const f = (n: number, text: string | null) => (text === null ? "" : `<formula${n}>${esc(rename(moveFormula(text, to.row - from.row, to.col - from.col, true)))}</formula${n}>`);
	const ref = (s: Span) => { const a = `${indexToCol(s.c1)}${s.r1}`, b = `${indexToCol(s.c2)}${s.r2}`; return a === b ? a : `${a}:${b}`; };
	return `<dataValidation ${c.attrs} sqref="${spans.map(ref).join(" ")}">${f(1, c.f1)}${f(2, c.f2)}</dataValidation>`;
}

/** A list of ranges split at its spaces, but not those in a quoted sheet name ('My Sheet'.A1). */
function rangeList(s: string): string[] {
	return s.trim().match(/(?:'(?:[^']|'')*'|[^\s'])+/g) ?? [];
}

/** "Sheet1.A1:Sheet1.B3 Sheet1.D1" as Excel's "A1:B3 D1". */
export function targetRanges(s: string): string {
	return rangeList(s).map((r) => reference(r.replace(/^\$?(?:'(?:[^']|'')*'|[^.':[]*)\./, ".").replace(/:\$?(?:'(?:[^']|'')*'|[^.':[]*)\./, ":."))).filter((r): r is string => !!r && !r.includes("!")).join(" ");
}

/** "A1:B3", "D1", "A:A" or "2:5" as a block of cells. */
function spanOf(ref: string): Span | null {
	const m = /^\$?([A-Z]{1,3})?\$?(\d+)?(?::\$?([A-Z]{1,3})?\$?(\d+)?)?$/i.exec(ref);
	if (!m || (!m[1] && !m[2])) return null;
	const col = (c: string) => parseA1(`${c.toUpperCase()}1`)!.col;
	const c1 = m[1] ? col(m[1]) : 1, r1 = Number(m[2] ?? 1);
	return { r1, c1, r2: Number(m[4] ?? m[2] ?? 1048576), c2: m[3] ? col(m[3]) : m[1] ? c1 : 16384 };
}

/** Each rule in a sheet's <calcext:conditional-formats>, numbered as the .xlsx copy orders them; those on no cells are left out. */
export function odsRules(el: Element): { el: Element; p: number }[] {
	let p = 1;
	return children(el).filter((f) => f.localName === "conditional-format" && targetRanges(attr(f, CALCEXT, "target-range-address") ?? ""))
		.flatMap((f) => children(f).map((r) => ({ el: r, p: p++ })));
}

/** LibreOffice's conditional formats (Format › Conditional) as Excel's <conditionalFormatting> elements. */
function conditionalFormats(el: Element, dxf: (style: string) => number, rename: (f: string) => string): string[] {
	const out: string[] = [];
	const xlFormula = (f: string): string | null => {
		const x = excelFormula(`of:=${f}`);
		return x === null ? null : rename(x);
	};
	const cfvo = (e: Element) => {
		const t = attr(e, CALCEXT, "type") ?? "number", v = attr(e, CALCEXT, "value") ?? "0";
		const type = ({ minimum: "min", maximum: "max", "auto-minimum": "min", "auto-maximum": "max", percent: "percent", percentile: "percentile", number: "num", formula: "formula" } as Record<string, string>)[t] ?? "num";
		const val = type === "formula" ? xlFormula(v.replace(/^=/, "")) ?? "0" : v;
		return `<cfvo type="${type}"${type === "min" || type === "max" ? "" : ` val="${esc(val)}"`}${attr(e, CALCEXT, "greater_equal") === "false" ? ' gte="0"' : ""}/>`;
	};
	const color = (c: string | null) => `<color rgb="${argb(c) ?? "FF638EC6"}"/>`;
	const byFormat = new Map<Element, { el: Element; p: number }[]>();
	for (const { el: r, p } of odsRules(el)) byFormat.set(r.parentNode as Element, [...byFormat.get(r.parentNode as Element) ?? [], { el: r, p }]);
	for (const [f, list] of byFormat) {
		const sqref = targetRanges(attr(f, CALCEXT, "target-range-address") ?? "");
		const cells = sqref.split(" ").map((r) => spanOf(r)).filter((x): x is Span => !!x);
		const first = topLeft(cells);
		const rules: string[] = [];
		for (const { el: r, p } of list) {
			if (r.localName === "color-scale") {
				const entries = children(r).filter((x) => x.localName === "color-scale-entry");
				rules.push(`<cfRule type="colorScale" priority="${p}"><colorScale>${entries.map(cfvo).join("")}${entries.map((e) => color(attr(e, CALCEXT, "color"))).join("")}</colorScale></cfRule>`);
				continue;
			}
			if (r.localName === "data-bar") {
				const entries = children(r).filter((x) => x.localName === "formatting-entry");
				rules.push(`<cfRule type="dataBar" priority="${p}"><dataBar${attr(r, CALCEXT, "show-value") === "false" ? ' showValue="0"' : ""}>${entries.map(cfvo).join("")}${color(attr(r, CALCEXT, "positive-color"))}</dataBar></cfRule>`);
				continue;
			}
			if (r.localName === "icon-set") {
				const entries = children(r).filter((x) => x.localName === "formatting-entry");
				rules.push(`<cfRule type="iconSet" priority="${p}"><iconSet iconSet="${esc(attr(r, CALCEXT, "icon-set-type") ?? "3TrafficLights1")}"${[r, ...entries].some((x) => attr(x, CALCEXT, "show-value") === "false") ? ' showValue="0"' : ""}>${entries.map(cfvo).join("")}</iconSet></cfRule>`);
				continue;
			}
			if (r.localName !== "condition" && r.localName !== "date-is") continue;
			// A date's rule names its style another way.
			const style = attr(r, CALCEXT, "apply-style-name") ?? attr(r, CALCEXT, "style");
			const d = style ? ` dxfId="${dxf(style)}"` : "";
			if (r.localName === "date-is") {
				const period = ({ today: "today", yesterday: "yesterday", tomorrow: "tomorrow", "last-7-days": "last7Days", "this-week": "thisWeek", "last-week": "lastWeek", "next-week": "nextWeek", "this-month": "thisMonth", "last-month": "lastMonth", "next-month": "nextMonth" } as Record<string, string>)[attr(r, CALCEXT, "date") ?? ""];
				if (period) rules.push(`<cfRule type="timePeriod"${d} priority="${p}" timePeriod="${period}"/>`);
				continue;
			}
			const v = (attr(r, CALCEXT, "value") ?? "").trim();
			const call = /^([a-z-]+)\((.*)\)$/s.exec(v);
			const fn = call?.[1] ?? v, args = call ? topArgs(call[2]!) : [];
			// Written for the rule's base cell; Excel's are for the top left of its cells.
			const base = baseCell(attr(r, CALCEXT, "base-cell-address")) ?? first;
			const home = (x: string) => moveFormula(x, first.row - base.row, first.col - base.col, true);
			const formulas = (fs: (string | null)[]) => (fs.every((x) => x !== null) ? fs.map((x) => `<formula>${esc(home(x))}</formula>`).join("") : null);
			const cmp = /^(<=|>=|!=|<|>|=)(.*)$/s.exec(v);
			let rule: string | null = null;
			if (cmp) {
				const op = ({ "<": "lessThan", ">": "greaterThan", "<=": "lessThanOrEqual", ">=": "greaterThanOrEqual", "=": "equal", "!=": "notEqual" } as Record<string, string>)[cmp[1]!]!;
				const fs = formulas([xlFormula(cmp[2]!)]);
				if (fs) rule = `<cfRule type="cellIs"${d} priority="${p}" operator="${op}">${fs}</cfRule>`;
			} else if (fn === "between" || fn === "not-between") {
				const fs = formulas(args.map(xlFormula));
				if (fs && args.length === 2) rule = `<cfRule type="cellIs"${d} priority="${p}" operator="${fn === "between" ? "between" : "notBetween"}">${fs}</cfRule>`;
			} else if (fn === "formula-is") {
				const own = xlFormula(call?.[2] ?? ""), fs = formulas([own]);
				// Excel's rules for blank cells, which LibreOffice keeps as this formula.
				const blank = own ? /^LEN\(TRIM\(([A-Z]+\d+)\)\)(=|>)0$/i.exec(home(own)) : null;
				if (blank && blank[1]!.toUpperCase() === `${indexToCol(first.col)}${first.row}`) rule = `<cfRule type="${blank[2] === "=" ? "containsBlanks" : "notContainsBlanks"}"${d} priority="${p}">${fs}</cfRule>`;
				else if (fs) rule = `<cfRule type="expression"${d} priority="${p}">${fs}</cfRule>`;
			} else if (fn === "duplicate" || fn === "unique") rule = `<cfRule type="${fn === "duplicate" ? "duplicateValues" : "uniqueValues"}"${d} priority="${p}"/>`;
			else if (/^(top|bottom)-(elements|percent)$/.test(fn)) {
				const [, side, kind] = /^(top|bottom)-(elements|percent)$/.exec(fn)!;
				rule = `<cfRule type="top10"${d} priority="${p}" rank="${Number(args[0]) || 10}"${kind === "percent" ? ' percent="1"' : ""}${side === "bottom" ? ' bottom="1"' : ""}/>`;
			} else if (/^(above|below)(-equal)?-average$/.test(fn)) {
				rule = `<cfRule type="aboveAverage"${d} priority="${p}"${fn.startsWith("below") ? ' aboveAverage="0"' : ""}${fn.includes("equal") ? ' equalAverage="1"' : ""}/>`;
			} else if (fn === "is-error" || fn === "is-no-error") rule = `<cfRule type="${fn === "is-error" ? "containsErrors" : "notContainsErrors"}"${d} priority="${p}"/>`;
			else if (["contains-text", "not-contains-text", "begins-with", "ends-with"].includes(fn) && /^".*"$/s.test(call?.[2] ?? "")) {
				const type = ({ "contains-text": "containsText", "not-contains-text": "notContainsText", "begins-with": "beginsWith", "ends-with": "endsWith" } as Record<string, string>)[fn]!;
				rule = `<cfRule type="${type}"${d} priority="${p}" text="${escAttr(call![2]!.slice(1, -1).replace(/""/g, '"'))}"/>`;
			}
			if (rule) rules.push(rule);
		}
		if (rules.length) out.push(`<conditionalFormatting sqref="${sqref}">${rules.join("")}</conditionalFormatting>`);
	}
	return out;
}

async function readOds(bytes: Uint8Array, parseXml: ParseXml): Promise<{ sheets: OdsSheet[]; looks: Look[]; base: Look; names: OdsName[]; date1904: boolean; dxfs: string[]; dxfIds: Map<string, number>; validity: Map<string, OdsCheck> }> {
	let zip: JSZip;
	try {
		zip = await JSZip.loadAsync(bytes);
	} catch {
		throw new OdsError("The file is damaged: it isn't a zip file.");
	}
	const manifest = await zip.file("META-INF/manifest.xml")?.async("string");
	if (manifest && /encryption-data/.test(manifest)) throw new OdsError("This .ods file is password-protected, which Ingot can't open. Open it in LibreOffice and save it without a password, or as .xlsx.");
	const contentXml = await zip.file("content.xml")?.async("string");
	if (!contentXml) throw new OdsError("The file is damaged: it has no content.xml.");
	const doc = parseXml(contentXml.replace(/^\uFEFF/, ""));
	const stylesXml = await zip.file("styles.xml")?.async("string");
	const stylesDoc = stylesXml ? parseXml(stylesXml.replace(/^\uFEFF/, "")) : null;

	// Number styles, and cell styles (with the style each inherits from), by name.
	const numberStyles = new Map<string, Element>();
	const cellStyles = new Map<string, Element>();
	const colStyles = new Map<string, number>();
	const rowStyles = new Map<string, number>();
	const hiddenTables = new Set<string>();
	/** Pictures' styles that mirror them. */
	const mirrors = new Map<string, { h: boolean; v: boolean }>();
	const tabColors = new Map<string, string>();
	const fontFaces = new Map<string, string>();
	for (const d of [stylesDoc, doc]) {
		if (!d) continue;
		for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "font-face"))) {
			const n = attr(el, STYLE, "name"), family = attr(el, SVG, "font-family");
			if (n && family) fontFaces.set(n, family.replace(/^['"]|['"]$/g, ""));
		}
		for (const el of Array.from(d.getElementsByTagNameNS(NUMBER, "*"))) {
			if (/-style$/.test(el.localName)) {
				const n = attr(el, STYLE, "name");
				if (n) numberStyles.set(n, el);
			}
		}
		// The defaults every cell style starts from.
		for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "default-style"))) if (attr(el, STYLE, "family") === "table-cell") cellStyles.set(DEFAULTS, el);
		for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "style"))) {
			const n = attr(el, STYLE, "name"), family = attr(el, STYLE, "family");
			if (!n) continue;
			if (family === "table-cell") {
				cellStyles.set(n, el);
				// Conditional formats name a style by what LibreOffice shows ("Good"), not its encoded name ("Good_5f_1").
				const shown = attr(el, STYLE, "display-name");
				if (shown && !cellStyles.has(shown)) cellStyles.set(shown, el);
			}
			else if (family === "table-column") {
				const w = px(attr(children(el).find((c) => c.localName === "table-column-properties") ?? el, STYLE, "column-width"));
				if (w !== undefined) colStyles.set(n, w);
			} else if (family === "table-row") {
				const props = children(el).find((c) => c.localName === "table-row-properties");
				const h = props && attr(props, STYLE, "use-optimal-row-height") !== "true" ? px(attr(props, STYLE, "row-height")) : undefined;
				if (h !== undefined) rowStyles.set(n, h);
			} else if (family === "graphic") {
				const m = children(el).map((c) => attr(c, STYLE, "mirror")).find((x) => x) ?? "";
				if (/horizontal|vertical/.test(m)) mirrors.set(n, { h: /horizontal/.test(m), v: /vertical/.test(m) });
			} else if (family === "table") {
				const props = children(el).find((c) => c.localName === "table-properties");
				if (props && attr(props, TABLE, "display") === "false") hiddenTables.add(n);
				// ODF 1.3's tab colour, or LibreOffice's own from before it.
				const tab = props && (attr(props, TABLE, "tab-color") ?? attr(props, TABLEOOO, "tab-color"));
				if (tab && /^#[0-9a-f]{6}$/i.test(tab)) tabColors.set(n, `FF${tab.slice(1).toUpperCase()}`);
			}
		}
	}
	const looks: Look[] = [{ fmt: "General" }];
	const lookIds = new Map<string, number>();
	const lookFor = new Map<string, number>();
	const resolve = (name: string): Look => {
		const chain: Element[] = [];
		for (let n: string | null = name, i = 0; n && i < 10; i++) {
			const el = cellStyles.get(n);
			if (!el) break;
			chain.unshift(el);
			n = attr(el, STYLE, "parent-style-name");
		}
		const defaults = cellStyles.get(DEFAULTS);
		if (defaults) chain.unshift(defaults);
		const look: Look = { fmt: "General" };
		for (const el of chain) {
			const ds = attr(el, STYLE, "data-style-name");
			if (ds) {
				look.fmt = fullFormat(ds, numberStyles);
				look.boolean = numberStyles.get(ds)?.localName === "boolean-style" || undefined;
				if (look.boolean) look.fmt = "General";
			}
			for (const p of children(el)) {
				if (p.localName === "text-properties") {
					readFont(p, look, fontFaces);
				} else if (el === defaults) {
					// Only the font comes from the file-wide defaults: LibreOffice's turn on wrapping, which it doesn't show.
					continue;
				} else if (p.localName === "table-cell-properties") {
					const bg = attr(p, FO, "background-color");
					if (bg) look.fill = argb(bg);
					const wrap = attr(p, FO, "wrap-option");
					if (wrap) look.wrap = wrap === "wrap";
					const shrink = attr(p, STYLE, "shrink-to-fit");
					if (shrink) look.shrink = shrink === "true";
					const protect = attr(p, STYLE, "cell-protect");
					if (protect) look.unlocked = !/protected/.test(protect) || undefined;
					const all = attr(p, FO, "border");
					const edges: [Edge, string | null][] = [
						["left", attr(p, FO, "border-left") ?? all], ["right", attr(p, FO, "border-right") ?? all],
						["top", attr(p, FO, "border-top") ?? all], ["bottom", attr(p, FO, "border-bottom") ?? all],
						["down", attr(p, STYLE, "diagonal-tl-br")], ["up", attr(p, STYLE, "diagonal-bl-tr")],
					];
					for (const [edge, value] of edges) {
						if (value === null) continue;
						const line = borderLine(value);
						look.border = { ...look.border };
						if (line) look.border[edge] = line;
						else delete look.border[edge];
						if (!Object.keys(look.border).length) delete look.border;
					}
					if (attr(p, STYLE, "direction") === "ttb") look.rotate = 255;
					const angle = ((Math.round(odfAngle(attr(p, STYLE, "rotation-angle") ?? "0")) % 360) + 360) % 360;
					if (angle > 0 && angle <= 90) look.rotate = angle;
					else if (angle >= 270) look.rotate = 90 + (360 - angle);
					const va = attr(p, STYLE, "vertical-align");
					if (va) look.valign = va === "middle" ? "center" : va === "top" ? "top" : va === "bottom" ? "bottom" : undefined;
				} else if (p.localName === "paragraph-properties") {
					const a = attr(p, FO, "text-align");
					if (a) look.align = a === "center" ? "center" : a === "end" || a === "right" ? "right" : a === "start" || a === "left" ? "left" : a === "justify" ? "justify" : undefined;
					const margin = px(attr(p, FO, look.align === "right" ? "margin-right" : "margin-left"));
					if (margin !== undefined) look.indent = Math.round((margin * 0.75) / 7.5) || undefined;
				}
			}
		}
		return look;
	};
	const lookOf = (name: string | null): number | undefined => {
		if (!name) return undefined;
		const known = lookFor.get(name);
		if (known !== undefined) return known;
		const look = resolve(name);
		const key = JSON.stringify(look);
		let id = lookIds.get(key);
		if (id === undefined) {
			id = key === JSON.stringify(looks[0]) ? 0 : looks.push(look) - 1;
			lookIds.set(key, id);
		}
		lookFor.set(name, id);
		return id;
	};

	// Excel has only two date systems: 1900 (day 0 is 1899-12-30) and 1904. Dates are written as Excel serials in the
	// matching one, so a file with any other null date (StarCalc's 1899-12-31) still shows each date as LibreOffice does.
	const excel1900 = Date.UTC(1899, 11, 30) / 86400000;
	const excel1904 = Date.UTC(1904, 0, 1) / 86400000;
	const nd = doc.getElementsByTagNameNS(TABLE, "null-date")[0];
	const ndm = /^(\d{4})-(\d{2})-(\d{2})/.exec((nd ? attr(nd, TABLE, "date-value") : null) ?? "");
	const nullDate = ndm && Date.UTC(Number(ndm[1]), Number(ndm[2]) - 1, Number(ndm[3])) / 86400000 === excel1904 ? excel1904 : excel1900;

	const settings = await zip.file("settings.xml")?.async("string");
	let frozen = new Map<string, { rows: number; cols: number }>();
	let settingsDoc: Document | null = null;
	try {
		if (settings) frozen = frozenPanes(settingsDoc = parseXml(settings.replace(/^\uFEFF/, "")));
	} catch {
		// Damaged view settings only lose the frozen panes, zoom and what's hidden.
	}
	const pages = new OdsPages(doc, stylesDoc, fontFaces, settingsDoc);

	const sheets: OdsSheet[] = [];
	const definedNames: OdsName[] = [];
	const dxfs: string[] = [];
	const dxfIds = new Map<string, number>();
	const validity = validations(body0(doc));
	let total = 0;
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	if (!body) throw new OdsError("The file isn't a spreadsheet: it has no sheets.");
	const filters = readOdsFilters(body);
	// A filter by colour points at a format in the copy's styles, as Excel's does.
	for (const af of filters.values()) {
		for (const f of af.columns.values()) if ("color" in f && f.color.dxf === undefined) f.color.dxf = dxfs.push(odsFilterDxf(f.color.css ?? null, f.color.cell)) - 1;
	}
	const tables = children(body).filter((t) => t.namespaceURI === TABLE && t.localName === "table");
	names(body, undefined, definedNames, tables.length === 1);
	// Sheets whose names Excel doesn't allow, as the copy names them.
	const ownNames = tables.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`), copyNames = sheetNames(ownNames);
	const excelNames = new Map(ownNames.map((n, i) => [n, copyNames[i]!] as const).filter(([a, b]) => a !== b));
	for (const table of tables) {
		names(table, sheets.length, definedNames, tables.length === 1);
		const sheet: OdsSheet = { name: attr(table, TABLE, "name") ?? `Sheet${sheets.length + 1}`, filter: filters.get(attr(table, TABLE, "name") ?? ""), rows: [], widths: new Map(), merges: [], hidden: hiddenTables.has(attr(table, TABLE, "style-name") ?? ""), protected: attr(table, TABLE, "protected") === "true", comments: new Map(), conditions: [], validity: new Map(), drawings: [], links: new Map(), colLevels: new Map(), collapsedCols: new Set(), collapsedRows: new Set(), hiddenCols: new Set(), colLooks: [] };
		const tab = tabColors.get(attr(table, TABLE, "style-name") ?? "");
		if (tab) sheet.tabColor = tab;
		const frames: { col: number; row: number; frame: Element; absolute: boolean }[] = [];
		const key = attr(table, TABLE, "protection-key");
		if (sheet.protected && key) {
			const digest = attr(table, TABLE, "protection-key-digest-algorithm") ?? "";
			sheet.protectionKey = { algorithm: /sha256/i.test(digest) ? "SHA-256" : /sha1/i.test(digest) || !digest ? "SHA-1" : digest, hash: key };
		}
		const fr = frozen.get(sheet.name);
		if (fr) sheet.frozen = fr;
		sheet.page = pages.page(table, sheet.name);
		definedNames.push(...sheet.page.names.map((n) => ({ ...n, scope: sheets.length })));
		sheets.push(sheet);
		// Columns: widths and the look of their empty cells.
		const colDefault: (number | undefined)[] = [];
		let col = 1;
		// A run of 1,000 or more is the rest of the sheet, not columns someone set one by one: its width is the sheet's usual one.
		let most = 999;
		for (const c of Array.from(table.getElementsByTagNameNS(TABLE, "table-column"))) {
			const n = count(attr(c, TABLE, "number-columns-repeated")), w = colStyles.get(attr(c, TABLE, "style-name") ?? "");
			if (n > most && w !== undefined) [most, sheet.defaultWidth] = [n, w];
		}
		// A group (Data › Group and Outline) is a level deeper; Excel goes 7 deep.
		const eachCol = (el: Element, level: number) => {
			for (const c of children(el)) {
				if (c.namespaceURI !== TABLE) continue;
				if (c.localName === "table-column") {
					const n = Math.min(count(attr(c, TABLE, "number-columns-repeated")), 16385 - col);
					const w = colStyles.get(attr(c, TABLE, "style-name") ?? "");
					const look = lookOf(attr(c, TABLE, "default-cell-style-name"));
					const hidden = attr(c, TABLE, "visibility") === "collapse";
					for (let k = 0; k < n && col <= 16384; k++, col++) {
						if (w !== undefined && (n < 1000 || w !== sheet.defaultWidth)) sheet.widths.set(col, w);
						if (hidden && n < 1000) sheet.hiddenCols.add(col);
						if (level && n < 1000) sheet.colLevels.set(col, Math.min(level, 7));
						colDefault[col] = look;
					}
				} else if (c.localName === "table-column-group") {
					eachCol(c, level + 1);
					if (attr(c, TABLE, "display") === "false" && col <= 16384) sheet.collapsedCols.add(col);
				} else if (/^table-(?:header-)?columns$/.test(c.localName)) eachCol(c, level);
			}
		};
		eachCol(table, 0);
		// A column is formatted all the way down when the file lists its rows to the end of the sheet; it then looks as its
		// longest run of empty rows does. Without them only the cells the file lists have a look, whatever the column's default.
		const lines = Array.from(table.getElementsByTagNameNS(TABLE, "table-row")).map((el) => ({ el, n: count(attr(el, TABLE, "number-rows-repeated")) }));
		const longest = lines.reduce((x, l) => (l.n > x.n ? l : x), { el: null as Element | null, n: 0 });
		if (longest.el && longest.n >= 100_000 && lines.reduce((x, l) => x + l.n, 0) >= 1_000_000) {
			// Each run of cells in a row: its first column, how many, and their look, unless they hold something.
			const runs = (r: Element) => {
				let c = 1;
				return children(r).filter((x) => x.namespaceURI === TABLE && (x.localName === "table-cell" || x.localName === "covered-table-cell")).map((x) => {
					const from = c, n = Math.min(count(attr(x, TABLE, "number-columns-repeated")), 16385 - c), name = attr(x, TABLE, "style-name"), own = lookOf(name);
					c += n;
					return { from, n, cell: x, look: (col: number) => (name ? own : colDefault[col]) ?? 0 };
				});
			};
			for (const x of runs(longest.el)) if (!readCell(x.cell, nullDate)) for (let c = x.from; c < x.from + x.n; c++) sheet.colLooks[c] = x.look(c);
			// Empty cells that aren't listed below (a run past 255 columns or 1000 rows) and look otherwise: the column can't have a look then.
			if (sheet.colLooks.some(Boolean)) for (const l of lines) if (l !== longest) for (const x of runs(l.el)) {
				if (l.n <= 1000 && x.n < 256 || readCell(x.cell, nullDate)) continue;
				for (let c = x.from; c < x.from + x.n; c++) if (x.look(c) !== (sheet.colLooks[c] ?? 0)) sheet.colLooks[c] = 0;
			}
		}
		let row = 1;
		const blocks = new Map<string, Span>();
		const eachRow = (el: Element, level: number) => {
			for (const r of children(el)) {
				if (r.namespaceURI !== TABLE) continue;
				if (r.localName === "table-row") {
					const repeat = Math.min(count(attr(r, TABLE, "number-rows-repeated")), 1048577 - row);
					const height = rowStyles.get(attr(r, TABLE, "style-name") ?? "");
					const hidden = attr(r, TABLE, "visibility") === "collapse" || attr(r, TABLE, "visibility") === "filter";
					const cells: OdsCell[] = [];
					// The row's cells with each check, in runs.
					const checked: { name: string; c1: number; c2: number }[] = [];
					let c = 1;
					for (const cell of children(r)) {
						if (cell.namespaceURI !== TABLE) continue;
						const n = Math.min(count(attr(cell, TABLE, "number-columns-repeated")), 16385 - c);
						if (cell.localName !== "table-cell" && cell.localName !== "covered-table-cell") continue;
						const parsed = readCell(cell, nullDate);
						const styleName = attr(cell, TABLE, "style-name");
						const own = styleName ? lookOf(styleName) : undefined;
						// Without a style of its own, each cell of a repeated run has its own column's.
						const lookAt = (k: number) => (styleName ? own : colDefault[c + k]);
						// A number shown as TRUE or FALSE is one only when it's 1 or 0: any other would lose what it is.
						const as = (look: number | undefined) => (parsed?.type === "n" && look !== undefined && looks[look]?.boolean && (Number(parsed.value) === 0 || Number(parsed.value) === 1) ? { ...parsed, type: "b" as const, value: String(Number(parsed.value)) } : parsed!);
						const spanC = Math.min(count(attr(cell, TABLE, "number-columns-spanned")), 16385 - c), spanR = Math.min(count(attr(cell, TABLE, "number-rows-spanned")), 1048577 - row);
						// A repeated run of the same cell (often the empty rest of a row) is written once per column only if it holds something.
						const fills: Pick<OdsCell, "fills"> = parsed?.formula && (attr(cell, TABLE, "number-matrix-rows-spanned") || attr(cell, TABLE, "number-matrix-columns-spanned"))
							? { fills: [Math.min(count(attr(cell, TABLE, "number-matrix-rows-spanned")), 1048577 - row), Math.min(count(attr(cell, TABLE, "number-matrix-columns-spanned")), 16385 - c)] } : {};
						const parts = parsed?.type === "s" ? pages.rich(cell, parsed.value) : undefined, rich = parts ? { rich: parts } : {};
						for (let k = 0; k < (parsed ? n : 0); k++) cells.push({ col: c + k, ...as(lookAt(k)), look: lookAt(k), ...fills, ...rich });
						if (!parsed && n < 256) for (let k = 0; k < n; k++) if ((lookAt(k) ?? 0) !== (sheet.colLooks[c + k] ?? 0)) cells.push({ col: c + k, type: "str", look: lookAt(k) });
						// A note can sit on a cell a merge covers, as LibreOffice shows it.
						const note = children(cell).find((x) => x.namespaceURI === OFFICE && x.localName === "annotation");
						if (note && n * repeat <= 1000) {
							const creator = children(note).find((x) => x.namespaceURI === DC && x.localName === "creator")?.textContent?.trim();
							const comment = { text: cellText(note), ...creator ? { author: creator } : {} };
							for (let k = 0; k < n; k++) for (let j = 0; j < repeat; j++) sheet.comments.set(`${indexToCol(c + k)}${row + j}`, comment);
						}
						for (const f of children(cell)) if (f.namespaceURI === DRAW && f.localName === "frame" && frames.length < 500) frames.push({ col: c, row, frame: f, absolute: false });
						// A link: the cell's first, as Excel has one a cell.
						const link = cellLink(cell);
						if (link && n * repeat <= 1000) for (let k = 0; k < n; k++) for (let j = 0; j < repeat; j++) sheet.links.set(`${indexToCol(c + k)}${row + j}`, link);
						const vname = attr(cell, TABLE, "content-validation-name"), run = checked[checked.length - 1];
						if (vname && run?.name === vname && run.c2 === c - 1) run.c2 = c + n - 1;
						else if (vname && n) checked.push({ name: vname, c1: c, c2: c + n - 1 });
						if ((spanC > 1 || spanR > 1) && cell.localName === "table-cell") for (let j = 0; j < (spanR === 1 ? Math.min(repeat, 10_000) : 1); j++) sheet.merges.push(`${indexToCol(c)}${row + j}:${indexToCol(c + spanC - 1)}${row + j + spanR - 1}`);
						c += n;
					}
					for (const x of checked) {
						// Under a run of the same width with the same check, it's one block.
						const key = `${x.c1},${x.c2},${x.name}`, above = blocks.get(key);
						if (above?.r2 === row - 1) above.r2 = row + repeat - 1;
						else {
							const span = { r1: row, c1: x.c1, r2: row + repeat - 1, c2: x.c2 };
							blocks.set(key, span);
							sheet.validity.set(x.name, [...sheet.validity.get(x.name) ?? [], span]);
						}
					}
					const filled = cells.some((x) => x.value !== undefined || x.formula);
					// A run of identical empty rows (the rest of the sheet, often a million) isn't kept; a run of filled ones is.
					// A run of empty rows with a height or formatting of their own is kept, up to a thousand.
					const times = filled ? repeat : height !== undefined || hidden || level || cells.length ? Math.min(repeat, 1000) : 0;
					for (let k = 0; k < times && row + k <= 1048576; k++) {
						if (total > MAX_CELLS) break;
						total += cells.length;
						sheet.rows.push({ row: row + k, cells: k ? cells.map((x) => ({ ...x })) : cells, height, hidden, ...level ? { level: Math.min(level, 7) } : {} });
					}
					row += repeat;
				} else if (r.localName === "table-row-group") {
					eachRow(r, level + 1);
					if (attr(r, TABLE, "display") === "false" && row <= 1048576) sheet.collapsedRows.add(row);
				} else if (/^table-(?:header-)?rows$/.test(r.localName)) eachRow(r, level);
			}
		};
		eachRow(table, 0);
		// Pictures and charts placed on the sheet rather than in a cell.
		for (const shapes of children(table).filter((x) => x.namespaceURI === TABLE && x.localName === "shapes")) {
			for (const f of children(shapes)) if (f.namespaceURI === DRAW && f.localName === "frame" && frames.length < 500) frames.push({ col: 1, row: 1, frame: f, absolute: true });
		}
		const place = frames.length ? new Map(Array.from(table.getElementsByTagNameNS(DRAW, "frame")).map((f, k) => [f, k])) : null;
		const grid = odsGrid(sheet);
		// Those further back first, as Excel lists them.
		const z = (f: Element) => Number(attr(f, DRAW, "z-index") ?? 0) || 0;
		for (const { col: c0, row: r0, frame, absolute } of frames.map((f, k) => ({ ...f, k })).sort((a, b) => z(a.frame) - z(b.frame) || a.k - b.k)) {
			const drawing = await odsDrawing(zip, frame, parseXml);
			if (!drawing) continue;
			const w = length(attr(frame, SVG, "width")), h = length(attr(frame, SVG, "height"));
			const turned = frameTurn(attr(frame, DRAW, "transform"), w, h, length);
			const mirror = drawing.image ? mirrors.get(attr(frame, DRAW, "style-name") ?? "") : undefined;
			const turn = turned?.rot || mirror ? { rot: turned?.rot ?? 0, flipH: !!mirror?.h, flipV: !!mirror?.v } : undefined;
			let x = turned?.x ?? length(attr(frame, SVG, "x")), y = turned?.y ?? length(attr(frame, SVG, "y")), col = c0, row = r0;
			// Placed on the sheet, or turned out of its cell: the cell it starts in, from the columns' widths and rows' heights.
			// Half a pixel out is rounding, not the cell before.
			while (x <= -0.5 && col > 1) x += grid.col(--col);
			while (y <= -0.5 && row > 1) y += grid.row(--row);
			if (absolute || turned) {
				while (col < 16384 && x + 0.01 >= grid.col(col)) x -= grid.col(col++);
				while (row < 1048576 && y + 0.01 >= grid.row(row)) y -= grid.row(row++);
			}
			const desc = children(frame).find((k) => k.namespaceURI === SVG && k.localName === "desc")?.textContent?.trim();
			sheet.drawings.push({ ...drawing, col, row, x: Math.max(0, Math.round(x)), y: Math.max(0, Math.round(y)), width: Math.round(w), height: Math.round(h), frame: place!.get(frame)!, ...desc ? { desc } : {}, ...turn ? { turn } : {} });
		}
		const cf = children(table).find((x) => x.namespaceURI === CALCEXT && x.localName === "conditional-formats");
		if (cf) sheet.conditions = conditionalFormats(cf, (name) => {
			let id = dxfIds.get(name);
			if (id === undefined) {
				// Only what the style changes from the usual look: the rest of a cell's look stays its own.
				const l = resolve(name), d = resolve(cellStyles.has("Default") ? "Default" : DEFAULTS);
				const on = (k: "bold" | "italic" | "strike" | "underline") => !!l[k] && !d[k];
				// A colour the rule's own style names counts even when it's the usual one: the cell's own can be another.
				const own = cellStyles.get(name), sets = (ns: string, n: string) => !!own && attr(own, STYLE, "name") !== "Default" && children(own).some((x) => attr(x, ns, n));
				const color = l.color && (l.color !== d.color || (sets(FO, "color") && !sets(STYLE, "use-window-font-color"))) ? l.color : undefined;
				const fill = l.fill && (l.fill !== d.fill || sets(FO, "background-color")) ? l.fill : undefined;
				const font = `${on("bold") ? "<b/>" : ""}${on("italic") ? "<i/>" : ""}${on("strike") ? "<strike/>" : ""}${on("underline") ? "<u/>" : ""}${color ? `<color rgb="${color}"/>` : ""}`;
				id = dxfs.push(`<dxf>${font ? `<font>${font}</font>` : ""}${fill ? `<fill><patternFill><bgColor rgb="${fill}"/></patternFill></fill>` : ""}</dxf>`) - 1;
				dxfIds.set(name, id);
			}
			return id;
		}, (f) => renameSheetRefs(f, excelNames));
	}
	if (!sheets.length) throw new OdsError("The file isn't a spreadsheet: it has no sheets.");
	// What a cell without a style of its own looks like.
	const base = resolve(cellStyles.has("Default") ? "Default" : DEFAULTS);
	return { sheets, looks, base, names: definedNames, date1904: nullDate === excel1904, dxfs, dxfIds, validity };
}

/** Each sheet's frozen rows and columns, from the first view LibreOffice saved in settings.xml. */
export function frozenPanes(settings: Document): Map<string, { rows: number; cols: number }> {
	const out = new Map<string, { rows: number; cols: number }>();
	const named = (el: Element, local: string, name: string) => children(el).find((c) => c.namespaceURI === CONFIG && c.localName === local && attr(c, CONFIG, "name") === name);
	const views = Array.from(settings.getElementsByTagNameNS(CONFIG, "config-item-map-indexed")).find((e) => attr(e, CONFIG, "name") === "Views");
	const view = views && children(views).find((c) => c.namespaceURI === CONFIG && c.localName === "config-item-map-entry");
	const tables = view && named(view, "config-item-map-named", "Tables");
	for (const entry of tables ? children(tables) : []) {
		const name = attr(entry, CONFIG, "name");
		const item = (n: string) => Math.max(0, Math.floor(Number(named(entry, "config-item", n)?.textContent ?? 0)) || 0);
		if (!name) continue;
		// Split mode 2 is frozen; its position is the first row or column below or right of the frozen part.
		const cols = item("HorizontalSplitMode") === 2 ? Math.min(item("HorizontalSplitPosition"), 16383) : 0;
		const rows = item("VerticalSplitMode") === 2 ? Math.min(item("VerticalSplitPosition"), 1048575) : 0;
		if (rows || cols) out.set(name, { rows, cols });
	}
	return out;
}

function readCell(cell: Element, nullDate: number): Omit<OdsCell, "col" | "look"> | null {
	const type = attr(cell, OFFICE, "value-type") ?? attr(cell, CALCEXT, "value-type");
	const formulaRaw = attr(cell, TABLE, "formula");
	const formula = formulaRaw ? excelFormula(formulaRaw) ?? undefined : undefined;
	const text = cellText(cell);
	// An error, marked as one or (in older files) a formula's empty text value shown as an error.
	const isError = /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!)$/.test(text);
	if (attr(cell, CALCEXT, "value-type") === "error" || (formula && type === "string" && !attr(cell, OFFICE, "string-value") && isError)) {
		// LibreOffice's own error numbers (Err:502) have no Excel name.
		return { type: "e", value: isError ? text : "#VALUE!", formula };
	}
	switch (type) {
		case "float":
		case "percentage":
		case "currency": {
			const v = attr(cell, OFFICE, "value");
			return v !== null && isFinite(Number(v)) ? { type: "n", value: String(Number(v)), formula } : { type: "s", value: text, formula };
		}
		case "date": {
			const v = dateSerial(attr(cell, OFFICE, "date-value") ?? "", nullDate);
			return v === null ? { type: "s", value: text, formula } : { type: "n", value: String(v), formula };
		}
		case "time": {
			const v = duration(attr(cell, OFFICE, "time-value") ?? "");
			return v === null ? { type: "s", value: text, formula } : { type: "n", value: String(v), formula };
		}
		case "boolean": {
			const v = attr(cell, OFFICE, "boolean-value");
			return { type: "b", value: v === "true" || v === "1" ? "1" : "0", formula };
		}
		case "string": {
			const v = attr(cell, OFFICE, "string-value") ?? text;
			return { type: formula ? "str" : "s", value: v, formula };
		}
		default:
			if (formula) return { type: "str", value: text, formula };
			return text ? { type: "s", value: text } : null;
	}
}

// ---------- writing the workbook ----------

/** Text as a cell's value: "_x0041_" would otherwise be read as an escaped character, so its underscore is escaped. */
export const escText = (s: string) => esc(s.replace(/_(x[0-9A-Fa-f]{4}_)/g, "_x005F_$1"));

/** Text as an attribute, its line breaks kept. */
const escAttr = (s: string) => esc(s).replace(/\n/g, "&#10;");

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
	// Characters XML can't hold at all.
	// eslint-disable-next-line no-control-regex -- control characters are what this removes
	.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "");

const BUILTIN_FORMATS: Record<string, number> = { General: 0, "0": 1, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "0%": 9, "0.00%": 10, "0.00E+00": 11, "@": 49 };

/** A repeat or span count: a whole number, at least 1 (a missing, damaged or negative one counts as 1). */
export const count = (value: string | null | undefined): number => Math.max(1, Math.floor(Number(value ?? "1")) || 1);

/** LibreOffice's stand-ins for Office's fonts (same widths), as the fonts Excel has. */
export const OFFICE_FONTS: Record<string, string> = {
	"Liberation Sans": "Arial", "Liberation Serif": "Times New Roman", "Liberation Mono": "Courier New",
	Carlito: "Calibri", Caladea: "Cambria",
};

function stylesXml(looks: Look[], base: Look, dxfs: string[] = []): { xml: string; xf: number[] } {
	const numFmts: string[] = [];
	const fmtId = new Map<string, number>();
	const baseFont = base.font ?? "Arial", baseSize = base.size ?? 10;
	const fonts: string[] = [`<font><sz val="${baseSize}"/><name val="${esc(baseFont)}"/><family val="2"/></font>`];
	const fills: string[] = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
	const borders: string[] = ['<border><left/><right/><top/><bottom/><diagonal/></border>'];
	const borderIds = new Map<string, number>();
	const xfs: string[] = [];
	const xf: number[] = [];
	// The first look is a cell's without a style of its own, which looks like the file's default style.
	for (const [i, own] of looks.entries()) {
		const look = i ? own : base;
		let id = BUILTIN_FORMATS[look.fmt];
		if (id === undefined) {
			id = fmtId.get(look.fmt);
			if (id === undefined) {
				id = 164 + numFmts.length;
				fmtId.set(look.fmt, id);
				numFmts.push(`<numFmt numFmtId="${id}" formatCode="${esc(look.fmt)}"/>`);
			}
		}
		let font = 0;
		if (look.bold || look.italic || look.underline || look.strike || look.color || (look.size && look.size !== baseSize) || (look.font && look.font !== baseFont)) {
			font = fonts.push(`<font>${look.bold ? "<b/>" : ""}${look.italic ? "<i/>" : ""}${look.strike ? "<strike/>" : ""}${look.underline ? "<u/>" : ""}<sz val="${look.size ?? baseSize}"/>${look.color ? `<color rgb="${look.color}"/>` : ""}<name val="${esc(look.font ?? baseFont)}"/><family val="2"/></font>`) - 1;
		}
		const fill = look.fill ? fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="${look.fill}"/><bgColor indexed="64"/></patternFill></fill>`) - 1 : 0;
		let border = 0;
		if (look.border) {
			const b = look.border;
			const line = (tag: string, l?: { style: string; color?: string }) => l ? `<${tag} style="${l.style}">${l.color ? `<color rgb="${l.color}"/>` : '<color indexed="64"/>'}</${tag}>` : `<${tag}/>`;
			const xml = `<border${b.up ? ' diagonalUp="1"' : ""}${b.down ? ' diagonalDown="1"' : ""}>${line("left", b.left)}${line("right", b.right)}${line("top", b.top)}${line("bottom", b.bottom)}${line("diagonal", b.down ?? b.up)}</border>`;
			border = borderIds.get(xml) ?? borders.push(xml) - 1;
			borderIds.set(xml, border);
		}
		const indent = look.indent && look.indent > 0 ? Math.min(250, look.indent) : 0;
		const horizontal = look.align ?? (indent ? "left" : undefined);
		const align = horizontal || look.valign || look.wrap || look.shrink || look.rotate ? `<alignment${horizontal ? ` horizontal="${horizontal}"` : ""}${look.valign ? ` vertical="${look.valign}"` : ""}${look.rotate ? ` textRotation="${look.rotate}"` : ""}${look.wrap ? ' wrapText="1"' : look.shrink ? ' shrinkToFit="1"' : ""}${indent ? ` indent="${indent}"` : ""}/>` : "";
		const lock = look.unlocked ? '<protection locked="0"/>' : "";
		xf.push(xfs.push(`<xf numFmtId="${id}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${id ? ' applyNumberFormat="1"' : ""}${font ? ' applyFont="1"' : ""}${fill ? ' applyFill="1"' : ""}${border ? ' applyBorder="1"' : ""}${align ? ' applyAlignment="1"' : ""}${lock ? ' applyProtection="1"' : ""}${align || lock ? `>${align}${lock}</xf>` : "/>"}`) - 1);
	}
	const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
		+ (numFmts.length ? `<numFmts count="${numFmts.length}">${numFmts.join("")}</numFmts>` : "")
		+ `<fonts count="${fonts.length}">${fonts.join("")}</fonts><fills count="${fills.length}">${fills.join("")}</fills>`
		+ `<borders count="${borders.length}">${borders.join("")}</borders>`
		+ '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
		+ `<cellXfs count="${xfs.length}">${xfs.join("")}</cellXfs>`
		+ '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
		+ (dxfs.length ? `<dxfs count="${dxfs.length}">${dxfs.join("")}</dxfs>` : "")
		+ "</styleSheet>";
	return { xml, xf };
}

/**
 * Points a formula's references to renamed sheets at their new names, in one pass so that renames don't chain (a new
 * name can be another sheet's old one). Text in quotes is left alone.
 */
export function renameSheetRefs(formula: string, renamed: ReadonlyMap<string, string>): string {
	if (!renamed.size) return formula;
	return formula.replace(/("(?:[^"]|"")*")|'((?:[^']|'')+)'!|(^|[^\p{L}\p{N}_.'])([\p{L}_][\p{L}\p{N}_.]*)!/gu, (whole, text?: string, quoted?: string, before?: string, bare?: string) => {
		if (text !== undefined) return whole;
		const to = renamed.get(quoted !== undefined ? quoted.replace(/''/g, "'") : bare!);
		return to === undefined ? whole : `${before ?? ""}'${to.replace(/'/g, "''")}'!`;
	});
}

/** Sheet names as Excel allows them: at most 31 characters, none of []:*?/\, and no two the same. */
export function sheetNames(names: string[]): string[] {
	const used = new Set<string>();
	return names.map((n, i) => {
		const base = n.replace(/[[\]:*?/\\]/g, "_").slice(0, 31).replace(/^'|'$/g, "_") || `Sheet${i + 1}`;
		let name = base;
		for (let k = 2; used.has(name.toLowerCase()); k++) name = `${base.slice(0, 31 - String(k).length - 1)} ${k}`;
		used.add(name.toLowerCase());
		return name;
	});
}

/** The .ods file as .xlsx bytes. */
/**
 * A flat OpenDocument spreadsheet (.fods: the whole file one XML document) as an .ods package, whose parts each hold
 * the document: the reader finds its content, styles and settings in it as in their own parts.
 */
export async function fodsToOds(bytes: Uint8Array): Promise<Uint8Array> {
	const text = new TextDecoder("utf-8").decode(bytes);
	if (!/<office:document[\s>]/.test(text) || !/<office:spreadsheet[\s>]/.test(text)) throw new OdsError("The file isn't a flat OpenDocument spreadsheet.");
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	for (const part of ["content.xml", "styles.xml", "settings.xml"]) zip.file(part, text);
	return zip.generateAsync({ type: "uint8array" });
}

/** Whether these bytes are a flat OpenDocument file (XML text), not a zip. */
export function isFods(bytes: Uint8Array): boolean {
	const head = new TextDecoder("utf-8").decode(bytes.subarray(0, 4096));
	return /^\uFEFF?\s*</.test(head) && /<office:document[\s>]/.test(head);
}

/**
 * An .ods package made from a flat file by fodsToOds, after saving into it, as a flat file again: its content.xml is
 * the whole document, with the changes; frozen panes saved into its settings.xml are put into it.
 */
export async function odsToFods(saved: Uint8Array, parseXml: ParseXml, serialize: (doc: Document) => string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(saved);
	const content = (await zip.file("content.xml")!.async("string")).replace(/^\uFEFF/, "");
	const settings = (await zip.file("settings.xml")?.async("string"))?.replace(/^\uFEFF/, "");
	if (!settings || settings === content) return new TextEncoder().encode(content);
	const doc = parseXml(content), from = parseXml(settings);
	const own = Array.from(doc.documentElement.childNodes).find((n) => n.nodeType === 1 && (n as Element).localName === "settings" && (n as Element).namespaceURI === OFFICE);
	const fresh = Array.from(from.documentElement.childNodes).find((n) => n.nodeType === 1 && (n as Element).localName === "settings" && (n as Element).namespaceURI === OFFICE);
	if (fresh) {
		const copy = doc.importNode(fresh, true);
		// Prefixes the settings use that the document doesn't declare (LibreOffice's "ooo").
		for (const a of Array.from(from.documentElement.attributes)) if (a.name.startsWith("xmlns:") && !doc.documentElement.hasAttribute(a.name)) doc.documentElement.setAttribute(a.name, a.value);
		if (own) doc.documentElement.replaceChild(copy, own);
		else doc.documentElement.insertBefore(copy, doc.documentElement.firstChild);
	}
	return new TextEncoder().encode(serialize(doc));
}

/** The chart object (its folder, or null for one inside a flat file) behind each chart part of odsToXlsx's copy, by the part's path. */
export async function odsChartObjects(bytes: Uint8Array, parseXml: ParseXml): Promise<Map<string, string | null>> {
	const { sheets } = await readOds(bytes, parseXml);
	// Numbered as odsToXlsx numbers them: sheet by sheet, each sheet's in order.
	return new Map(sheets.flatMap((s) => s.drawings).filter((d) => d.chart).map((d, k) => [`xl/charts/chart${k + 1}.xml`, d.object ?? null]));
}

export async function odsToXlsx(bytes: Uint8Array, parseXml: ParseXml): Promise<Uint8Array> {
	return (await odsCopy(bytes, parseXml)).xlsx;
}

/** What each part of the .xlsx copy came from in the .ods file, for saving changes to it back. */
export interface OdsLinks {
	/** For each sheet: its checks' names in the file, in the copy's order. */
	checks: string[][];
	/** For each sheet: which of its frames each of the copy's drawings is, in the copy's order, and the chart object's folder. */
	frames: { frame: number; object?: string }[][];
	grids: OdsGrid[];
	/** The cell styles rules apply, as LibreOffice shows their names, with the copy's format for each. */
	styles: Map<string, number>;
}

/** The .ods file as .xlsx bytes, and what each part of it came from. */
export async function odsCopy(bytes: Uint8Array, parseXml: ParseXml): Promise<{ xlsx: Uint8Array; links: OdsLinks }> {
	const { sheets, looks, base, names: definedNames, date1904, dxfs, dxfIds, validity } = await readOds(bytes, parseXml);
	const from: OdsLinks = {
		checks: sheets.map((s) => [...s.validity.keys()].filter((n) => validity.has(n))),
		frames: sheets.map((s) => s.drawings.map((d) => ({ frame: d.frame, ...d.object ? { object: d.object } : {} }))),
		grids: sheets.map(odsGrid),
		styles: dxfIds,
	};
	const { xml: styles, xf } = stylesXml(looks, base, dxfs);
	const spills = sheets.some((s) => s.rows.some((r) => r.cells.some((c) => c.fills && c.formula)));
	const names = sheetNames(sheets.map((s) => s.name));
	const zip = new JSZip();
	const decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("[Content_Types].xml", `${decl}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
		+ '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
		+ '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
		+ sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("")
		+ '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>'
		+ sheets.map((s, i) => s.comments.size ? `<Override PartName="/xl/comments${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>` : "").join("")
		+ sheets.map((s, i) => s.drawings.length ? `<Override PartName="/xl/drawings/drawing${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>` : "").join("")
		+ sheets.flatMap((s) => s.drawings).filter((d) => d.chart).map((_, k) => `<Override PartName="/xl/charts/chart${k + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join("")
		+ [...new Set(sheets.flatMap((s) => s.drawings).map((d) => d.image?.ext).filter((e): e is string => !!e))].map((e) => `<Default Extension="${e}" ContentType="image/${e === "svg" ? "svg+xml" : e}"/>`).join("")
		+ '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
		+ (spills ? '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>' : "") + "</Types>");
	if (spills) zip.file("xl/metadata.xml", HELD_METADATA);
	zip.file("_rels/.rels", `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	// Sheet names as formulas name them: renamed sheets (characters Excel doesn't allow) are renamed in formulas too.
	const renamed = new Map(sheets.map((s, i) => [s.name, names[i]!] as const).filter(([a, b]) => a !== b));
	const renameSheets = (formula: string) => renameSheetRefs(formula, renamed);
	// At least one sheet shows: Excel won't open a workbook whose sheets are all hidden.
	const visible = sheets.some((s) => !s.hidden);
	// Excel wants each name once per scope.
	const seen = new Set<string>();
	const nameXml = definedNames.filter((n) => {
		const key = `${n.scope ?? ""}|${n.name.toLowerCase()}`;
		if (seen.has(key)) return false;
		seen.add(key);
		return true;
	}).map((n) => `<definedName name="${escText(n.name)}"${n.scope !== undefined ? ` localSheetId="${n.scope}"` : ""}>${esc(renameSheets(n.formula))}</definedName>`).join("");
	zip.file("xl/workbook.xml", `${decl}<workbook xmlns="${main}" xmlns:r="${rel}">${date1904 ? '<workbookPr date1904="1"/>' : ""}<sheets>`
		+ sheets.map((s, i) => `<sheet name="${esc(names[i]!)}" sheetId="${i + 1}"${s.hidden && (visible || i) ? ' state="hidden"' : ""} r:id="rId${i + 1}"/>`).join("")
		+ `</sheets>${nameXml ? `<definedNames>${nameXml}</definedNames>` : ""}<calcPr calcId="191029"/></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
		+ sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${rel}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")
		+ `<Relationship Id="rId${sheets.length + 1}" Type="${rel}/styles" Target="styles.xml"/>${spills ? `<Relationship Id="rId${sheets.length + 2}" Type="${rel}/sheetMetadata" Target="metadata.xml"/>` : ""}</Relationships>`);
	zip.file("xl/styles.xml", styles);
	let charts = 0, images = 0;
	sheets.forEach((sheet, i) => {
		const parts: string[] = [];
		let maxCol = 1, maxRow = 1;
		for (const r of sheet.rows) {
			const cells = r.cells.map((c) => {
				maxCol = Math.max(maxCol, c.col);
				maxRow = Math.max(maxRow, r.row);
				const ref = `${indexToCol(c.col)}${r.row}`;
				const s = `${c.look ? ` s="${xf[c.look]}"` : ""}${c.fills && c.formula ? ' cm="1"' : ""}`;
				const formula = c.formula ? renameSheets(c.formula) : undefined;
				const to = c.fills && (c.fills[0] > 1 || c.fills[1] > 1) ? `:${indexToCol(c.col + c.fills[1] - 1)}${r.row + c.fills[0] - 1}` : "";
				const f = formula ? `<f${c.fills ? ` t="array" ref="${ref}${to}"` : ""}>${esc(formula)}</f>` : "";
				if (c.value === undefined && !f) return `<c r="${ref}"${s}/>`;
				switch (c.type) {
					case "n": return `<c r="${ref}"${s}>${f}<v>${c.value}</v></c>`;
					case "b": return `<c r="${ref}"${s} t="b">${f}<v>${c.value}</v></c>`;
					case "e": return `<c r="${ref}"${s} t="e">${f}<v>${esc(c.value ?? "#VALUE!")}</v></c>`;
					case "str": return `<c r="${ref}"${s} t="str">${f}<v>${escText(c.value ?? "")}</v></c>`;
					default: return f ? `<c r="${ref}"${s} t="str">${f}<v>${escText(c.value ?? "")}</v></c>` : `<c r="${ref}"${s} t="inlineStr"><is>${c.rich ? richXml(c.rich, c.look ? looks[c.look]! : base, base) : `<t xml:space="preserve">${escText(c.value ?? "")}</t>`}</is></c>`;
				}
			});
			const ht = (r.height !== undefined ? ` ht="${(r.height * 0.75).toFixed(2)}" customHeight="1"` : "") + (r.hidden ? ' hidden="1"' : "")
				+ (r.level ? ` outlineLevel="${r.level}"` : "") + (sheet.collapsedRows.has(r.row) ? ' collapsed="1"' : "");
			if (cells.length || ht) parts.push(`<row r="${r.row}"${ht}>${cells.join("")}</row>`);
		}
		// The row after a collapsed group, marked as Excel marks it, if nothing else put it in.
		const had = new Set(sheet.rows.map((r) => r.row));
		for (const r of sheet.collapsedRows) if (!had.has(r)) parts.push(`<row r="${r}" collapsed="1"/>`);
		parts.sort((a, b) => Number(/r="(\d+)"/.exec(a)![1]) - Number(/r="(\d+)"/.exec(b)![1]));
		const colKeys = [...new Set([...sheet.widths.keys(), ...sheet.colLevels.keys(), ...sheet.collapsedCols, ...sheet.hiddenCols])].sort((a, b) => a - b);
		const lookAt = (c: number) => { const l = sheet.colLooks[c]; return l ? ` style="${xf[l]}"` : ""; };
		// Runs of the columns between that have only a format.
		const runs = (from: number, to: number) => {
			let out = "";
			for (let c = from, k = c; c <= to; c = k) {
				while (k <= to && lookAt(k) === lookAt(c)) k++;
				if (lookAt(c)) out += `<col min="${c}" max="${k - 1}"${lookAt(c)}/>`;
			}
			return out;
		};
		let colAt = 1;
		const cols = colKeys.map((c) => {
			const w = sheet.widths.get(c), level = sheet.colLevels.get(c);
			const between = runs(colAt, c - 1);
			colAt = c + 1;
			return `${between}<col min="${c}" max="${c}"${lookAt(c)}${w === undefined ? "" : ` width="${w === 0 ? 0 : Math.max(0, (w - 5) / 7).toFixed(2)}" customWidth="1"`}${sheet.hiddenCols.has(c) ? ' hidden="1"' : ""}${level ? ` outlineLevel="${level}"` : ""}${sheet.collapsedCols.has(c) ? ' collapsed="1"' : ""}/>`;
		});
		const rest = runs(colAt, sheet.colLooks.length - 1);
		if (rest) cols.push(rest);
		const fr = sheet.frozen;
		const page = sheet.page, view = page?.view ?? "";
		const pane = fr ? `<sheetViews><sheetView${view} workbookViewId="0"><pane${fr.cols ? ` xSplit="${fr.cols}"` : ""}${fr.rows ? ` ySplit="${fr.rows}"` : ""} topLeftCell="${indexToCol(fr.cols + 1)}${fr.rows + 1}" activePane="${fr.rows ? (fr.cols ? "bottomRight" : "bottomLeft") : "topRight"}" state="frozen"/></sheetView></sheetViews>` : view ? `<sheetViews><sheetView${view} workbookViewId="0"/></sheetViews>` : "";
		// Notes: their text, and the boxes Excel draws for them.
		const notes = [...sheet.comments].sort(([a], [b]) => a.localeCompare(b));
		const sheetRels: string[] = [];
		if (notes.length) {
			const authors = [...new Set(notes.map(([, n]) => n.author ?? ""))];
			zip.file(`xl/comments${i + 1}.xml`, `${decl}<comments xmlns="${main}"><authors>${authors.map((a) => `<author>${escText(a)}</author>`).join("")}</authors><commentList>`
				+ notes.map(([ref, n]) => `<comment ref="${ref}" authorId="${authors.indexOf(n.author ?? "")}"><text><t xml:space="preserve">${escText(n.text)}</t></text></comment>`).join("")
				+ "</commentList></comments>");
			zip.file(`xl/drawings/vmlDrawing${i + 1}.vml`, notesVml(notes.map(([ref]) => parseA1(ref)!)));
			sheetRels.push(`<Relationship Id="rId1" Type="${rel}/comments" Target="../comments${i + 1}.xml"/><Relationship Id="rId2" Type="${rel}/vmlDrawing" Target="../drawings/vmlDrawing${i + 1}.vml"/>`);
		}
		// Pictures and charts: a drawing of them, as Excel keeps them.
		if (sheet.drawings.length) {
			const xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", a = "http://schemas.openxmlformats.org/drawingml/2006/main";
			const emu = (px: number) => Math.round(px * 9525);
			const drawingRels: string[] = [];
			const anchors = sheet.drawings.map((d, k) => {
				const id = `rId${k + 1}`, label = esc(d.name ?? (d.chart ? `Chart ${k + 1}` : `Picture ${k + 1}`));
				const quarter = isQuarter(d.turn?.rot ?? 0), [bw, bh] = quarter ? [d.height, d.width] : [d.width, d.height];
				const start = `<xdr:from><xdr:col>${d.col - 1}</xdr:col><xdr:colOff>${emu(d.x)}</xdr:colOff><xdr:row>${d.row - 1}</xdr:row><xdr:rowOff>${emu(d.y)}</xdr:rowOff></xdr:from><xdr:ext cx="${emu(bw)}" cy="${emu(bh)}"/>`;
				if (d.chart) {
					charts++;
					zip.file(`xl/charts/chart${charts}.xml`, chartXml(d.chart, renameSheets));
					drawingRels.push(`<Relationship Id="${id}" Type="${rel}/chart" Target="../charts/chart${charts}.xml"/>`);
					return `<xdr:oneCellAnchor>${start}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="${label}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${id}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor>`;
				}
				images++;
				zip.file(`xl/media/image${images}.${d.image!.ext}`, d.image!.data);
				drawingRels.push(`<Relationship Id="${id}" Type="${rel}/image" Target="../media/image${images}.${d.image!.ext}"/>`);
				return `<xdr:oneCellAnchor>${start}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${k + 2}" name="${label}"${d.desc ? ` descr="${escAttr(d.desc)}"` : ""}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm${d.turn?.rot ? ` rot="${Math.round(d.turn.rot * 60000)}"` : ""}${d.turn?.flipH ? ' flipH="1"' : ""}${d.turn?.flipV ? ' flipV="1"' : ""}><a:off x="0" y="0"/><a:ext cx="${emu(d.width)}" cy="${emu(d.height)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
			});
			zip.file(`xl/drawings/drawing${i + 1}.xml`, `${decl}<xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${rel}">${anchors.join("")}</xdr:wsDr>`);
			zip.file(`xl/drawings/_rels/drawing${i + 1}.xml.rels`, `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${drawingRels.join("")}</Relationships>`);
			sheetRels.push(`<Relationship Id="rId3" Type="${rel}/drawing" Target="../drawings/drawing${i + 1}.xml"/>`);
		}
		// Links: a web address by a relationship each, as Excel keeps them; a place in the workbook in the link itself.
		const links = [...sheet.links].map(([ref, l], k) => {
			if ("location" in l) return `<hyperlink ref="${ref}" location="${esc(renameSheets(l.location))}"/>`;
			sheetRels.push(`<Relationship Id="rId${10 + k}" Type="${rel}/hyperlink" Target="${esc(l.url)}" TargetMode="External"/>`);
			return `<hyperlink ref="${ref}" r:id="rId${10 + k}"/>`;
		});
		if (sheetRels.length) zip.file(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels.join("")}</Relationships>`);
		zip.file(`xl/worksheets/sheet${i + 1}.xml`, `${decl}<worksheet xmlns="${main}" xmlns:r="${rel}">${sheet.tabColor || page?.fit ? `<sheetPr>${sheet.tabColor ? `<tabColor rgb="${sheet.tabColor}"/>` : ""}${page?.fit ? '<pageSetUpPr fitToPage="1"/>' : ""}</sheetPr>` : ""}<dimension ref="A1:${indexToCol(maxCol)}${maxRow}"/>`
			+ pane
			+ (sheet.defaultWidth === undefined ? "" : `<sheetFormatPr defaultColWidth="${sheet.defaultWidth === 0 ? 0 : Math.max(0, (sheet.defaultWidth - 5) / 7).toFixed(2)}" defaultRowHeight="15"/>`)
			+ (cols.length ? `<cols>${cols.join("")}</cols>` : "")
			+ `<sheetData>${parts.join("")}</sheetData>`
			+ (sheet.protected ? `<sheetProtection${sheet.protectionKey ? ` algorithmName="ODF-${sheet.protectionKey.algorithm}" hashValue="${esc(sheet.protectionKey.hash)}" saltValue="" spinCount="0"` : ""} sheet="1" objects="1" scenarios="1"/>` : "")
			+ (sheet.filter ? autoFilterXml(sheet.filter) : "")
			+ (sheet.merges.length ? `<mergeCells count="${sheet.merges.length}">${sheet.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "")
			+ sheet.conditions.join("")
			+ (() => {
				const dv = from.checks[i]!.map((n) => checkXml(validity.get(n)!, sheet.validity.get(n)!, renameSheets));
				return dv.length ? `<dataValidations count="${dv.length}">${dv.join("")}</dataValidations>` : "";
			})()
			+ (links.length ? `<hyperlinks>${links.join("")}</hyperlinks>` : "")
			+ (page?.print ?? "")
			+ (sheet.drawings.length ? '<drawing r:id="rId3"/>' : "")
			+ (notes.length ? '<legacyDrawing r:id="rId2"/>' : "")
			+ "</worksheet>");
	});
	return { xlsx: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), links: from };
}

/** An ODF angle in degrees: a plain number, or with deg, rad or grad, as ODF 1.3 allows. */
function odfAngle(v: string): number {
	const m = /^\s*(-?[\d.]+)\s*(deg|rad|grad)?\s*$/i.exec(v);
	if (!m) return 0;
	const n = Number(m[1]);
	const unit = (m[2] ?? "deg").toLowerCase();
	return unit === "rad" ? (n * 180) / Math.PI : unit === "grad" ? n * 0.9 : n;
}
