// The conditional formats and data validation (dropdown lists and input rules) of an old Excel workbook (.xls), which
// SheetJS doesn't read, from its own CONDFMT/CF and DVAL/DV records, as .xlsx <conditionalFormatting>,
// <dataValidations> and <dxfs>, merged into the .xlsx SheetJS wrote. Their formulas are BIFF8 parsed tokens, turned
// back into text here; a rule with a token this doesn't know is left out. [MS-XLS] 2.4.42, 2.4.84, 2.4.117, 2.5.198.

import { DEFAULT_PALETTE } from "./xls-styles";

export interface XlsRules {
	/** Per worksheet, in order: its <conditionalFormatting> and <dataValidations> XML. */
	sheets: { cf: string; dv: string }[];
	/** The formats the conditional formats apply, as <dxf> XML. */
	dxfs: string[];
}

const ERRORS: Record<number, string> = { 0x00: "#NULL!", 0x07: "#DIV/0!", 0x0f: "#VALUE!", 0x17: "#REF!", 0x1d: "#NAME?", 0x24: "#NUM!", 0x2a: "#N/A" };
const BINARY: Record<number, string> = { 0x03: "+", 0x04: "-", 0x05: "*", 0x06: "/", 0x07: "^", 0x08: "&", 0x09: "<", 0x0a: "<=", 0x0b: "=", 0x0c: ">=", 0x0d: ">", 0x0e: "<>", 0x0f: " ", 0x10: ",", 0x11: ":" };
const BUILTIN_NAMES = ["Consolidate_Area", "Auto_Open", "Auto_Close", "Extract", "Database", "Criteria", "Print_Area", "Print_Titles", "Recorder", "Data_Form", "Auto_Activate", "Auto_Deactivate", "Sheet_Title", "_FilterDatabase"];

/** Excel's built-in functions by number: name, and the number of arguments when fixed (-1 when it varies). */
const FUNCTIONS: Record<number, [string, number]> = {
	0: ["COUNT", -1], 1: ["IF", -1], 2: ["ISNA", 1], 3: ["ISERROR", 1], 4: ["SUM", -1], 5: ["AVERAGE", -1], 6: ["MIN", -1], 7: ["MAX", -1],
	8: ["ROW", -1], 9: ["COLUMN", -1], 10: ["NA", 0], 11: ["NPV", -1], 12: ["STDEV", -1], 13: ["DOLLAR", -1], 14: ["FIXED", -1], 15: ["SIN", 1],
	16: ["COS", 1], 17: ["TAN", 1], 18: ["ATAN", 1], 19: ["PI", 0], 20: ["SQRT", 1], 21: ["EXP", 1], 22: ["LN", 1], 23: ["LOG10", 1], 24: ["ABS", 1],
	25: ["INT", 1], 26: ["SIGN", 1], 27: ["ROUND", 2], 28: ["LOOKUP", -1], 29: ["INDEX", -1], 30: ["REPT", 2], 31: ["MID", 3], 32: ["LEN", 1],
	33: ["VALUE", 1], 34: ["TRUE", 0], 35: ["FALSE", 0], 36: ["AND", -1], 37: ["OR", -1], 38: ["NOT", 1], 39: ["MOD", 2], 40: ["DCOUNT", 3],
	41: ["DSUM", 3], 42: ["DAVERAGE", 3], 43: ["DMIN", 3], 44: ["DMAX", 3], 45: ["DSTDEV", 3], 46: ["VAR", -1], 47: ["DVAR", 3], 48: ["TEXT", 2],
	56: ["PV", -1], 57: ["FV", -1], 58: ["NPER", -1], 59: ["PMT", -1], 60: ["RATE", -1], 61: ["MIRR", 3], 62: ["IRR", -1], 63: ["RAND", 0],
	64: ["MATCH", -1], 65: ["DATE", 3], 66: ["TIME", 3], 67: ["DAY", 1], 68: ["MONTH", 1], 69: ["YEAR", 1], 70: ["WEEKDAY", -1], 71: ["HOUR", 1],
	72: ["MINUTE", 1], 73: ["SECOND", 1], 74: ["NOW", 0], 75: ["AREAS", 1], 76: ["ROWS", 1], 77: ["COLUMNS", 1], 78: ["OFFSET", -1], 82: ["SEARCH", -1],
	83: ["TRANSPOSE", 1], 86: ["TYPE", 1], 97: ["ATAN2", 2], 98: ["ASIN", 1], 99: ["ACOS", 1], 100: ["CHOOSE", -1], 101: ["HLOOKUP", -1],
	102: ["VLOOKUP", -1], 105: ["ISREF", 1], 109: ["LOG", -1], 111: ["CHAR", 1], 112: ["LOWER", 1], 113: ["UPPER", 1], 114: ["PROPER", 1],
	115: ["LEFT", -1], 116: ["RIGHT", -1], 117: ["EXACT", 2], 118: ["TRIM", 1], 119: ["REPLACE", 4], 120: ["SUBSTITUTE", -1], 121: ["CODE", 1],
	124: ["FIND", -1], 125: ["CELL", -1], 126: ["ISERR", 1], 127: ["ISTEXT", 1], 128: ["ISNUMBER", 1], 129: ["ISBLANK", 1], 130: ["T", 1], 131: ["N", 1],
	140: ["DATEVALUE", 1], 141: ["TIMEVALUE", 1], 142: ["SLN", 3], 143: ["SYD", 4], 144: ["DDB", -1], 148: ["INDIRECT", -1], 162: ["CLEAN", 1],
	163: ["MDETERM", 1], 164: ["MINVERSE", 1], 165: ["MMULT", 2], 167: ["IPMT", -1], 168: ["PPMT", -1], 169: ["COUNTA", -1], 183: ["PRODUCT", -1],
	184: ["FACT", 1], 189: ["DPRODUCT", 3], 190: ["ISNONTEXT", 1], 193: ["STDEVP", -1], 194: ["VARP", -1], 195: ["DSTDEVP", 3], 196: ["DVARP", 3],
	197: ["TRUNC", -1], 198: ["ISLOGICAL", 1], 199: ["DCOUNTA", 3], 212: ["ROUNDUP", 2], 213: ["ROUNDDOWN", 2], 216: ["RANK", -1], 219: ["ADDRESS", -1],
	220: ["DAYS360", -1], 221: ["TODAY", 0], 222: ["VDB", -1], 227: ["MEDIAN", -1], 228: ["SUMPRODUCT", -1], 229: ["SINH", 1], 230: ["COSH", 1],
	231: ["TANH", 1], 235: ["DGET", 3], 261: ["ERROR.TYPE", 1], 269: ["AVEDEV", -1], 276: ["COMBIN", 2], 279: ["EVEN", 1], 285: ["FLOOR", 2],
	288: ["CEILING", 2], 298: ["ODD", 1], 299: ["PERMUT", 2], 318: ["DEVSQ", -1], 319: ["GEOMEAN", -1], 320: ["HARMEAN", -1], 321: ["SUMSQ", -1],
	325: ["LARGE", 2], 326: ["SMALL", 2], 327: ["QUARTILE", 2], 328: ["PERCENTILE", 2], 330: ["MODE", -1], 336: ["CONCATENATE", -1], 337: ["POWER", 2],
	342: ["RADIANS", 1], 343: ["DEGREES", 1], 344: ["SUBTOTAL", -1], 345: ["SUMIF", -1], 346: ["COUNTIF", 2], 347: ["COUNTBLANK", 1], 351: ["DATEDIF", 3],
	354: ["ROMAN", -1], 359: ["HYPERLINK", -1], 361: ["AVERAGEA", -1], 362: ["MAXA", -1], 363: ["MINA", -1],
};

/** A column's letters, from 0. */
function letters(col: number): string {
	let out = "";
	for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out;
	return out;
}

const quoteSheet = (name: string) => (/^[A-Za-z_][\w.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`);

class Unknown extends Error {}

export interface Globals {
	sheetNames: string[];
	/** EXTERNSHEET entries: the sheet each refers to in this workbook, or null for another workbook. */
	xti: (number | null)[];
	names: string[];
}

/**
 * A BIFF8 formula's tokens as text. `base` is the cell relative references (PtgRefN, PtgAreaN) are taken from: the
 * top-left of the range a rule covers, as .xlsx writes them too.
 */
export function formulaText(rgce: Uint8Array, g: Globals, base: { row: number; col: number }): string {
	const v = new DataView(rgce.buffer, rgce.byteOffset, rgce.byteLength);
	const stack: string[] = [];
	const pop = () => {
		const x = stack.pop();
		if (x === undefined) throw new Unknown();
		return x;
	};
	const cell = (rw: number, colField: number, relative: boolean) => {
		const rowRel = !!(colField & 0x8000), colRel = !!(colField & 0x4000);
		let row = rw, col = colField & 0x3fff;
		if (relative) {
			if (rowRel) row = (base.row + ((rw << 16) >> 16) + 65536) % 65536;
			if (colRel) col = (base.col + ((col << 24) >> 24) + 256) % 256;
		}
		return `${colRel ? "" : "$"}${letters(col)}${rowRel ? "" : "$"}${row + 1}`;
	};
	// A whole column or row, as .xlsx writes it (Excel's grid has grown since, and so would they).
	const area = (at: number, relative: boolean) => {
		const r1 = v.getUint16(at, true), r2 = v.getUint16(at + 2, true), c1 = v.getUint16(at + 4, true), c2 = v.getUint16(at + 6, true);
		const a = cell(r1, c1, relative), b = cell(r2, c2, relative);
		const absRows = !(c1 & 0x8000) && !(c2 & 0x8000), absCols = !(c1 & 0x4000) && !(c2 & 0x4000);
		if (absRows && r1 === 0 && r2 === 0xffff) return `${a.replace(/\$?\d+$/, "")}:${b.replace(/\$?\d+$/, "")}`;
		if (absCols && (c1 & 0xff) === 0 && (c2 & 0xff) === 0xff) return `${a.replace(/^\$?[A-Z]+/, "")}:${b.replace(/^\$?[A-Z]+/, "")}`;
		return `${a}:${b}`;
	};
	const sheetOf = (ixti: number) => {
		const s = g.xti[ixti];
		if (s === undefined || s === null || g.sheetNames[s] === undefined) throw new Unknown();
		return `${quoteSheet(g.sheetNames[s])}!`;
	};
	let i = 0;
	while (i < rgce.length) {
		const ptg = rgce[i++]!;
		const base5 = ptg & 0x1f, cls = ptg >= 0x20 ? (ptg & 0x1f) | 0x20 : ptg;
		if (ptg < 0x20) {
			if (BINARY[ptg] !== undefined) {
				const b = pop(), a = pop();
				stack.push(ptg === 0x10 ? `(${a},${b})` : `${a}${BINARY[ptg]}${b}`);
			} else if (ptg === 0x12) stack.push(`+${pop()}`);
			else if (ptg === 0x13) stack.push(`-${pop()}`);
			else if (ptg === 0x14) stack.push(`${pop()}%`);
			else if (ptg === 0x15) stack.push(`(${pop()})`);
			else if (ptg === 0x16) stack.push("");
			else if (ptg === 0x17) {
				const cch = rgce[i]!, wide = rgce[i + 1]! & 1;
				let s = "";
				for (let k = 0; k < cch; k++) s += String.fromCharCode(wide ? v.getUint16(i + 2 + 2 * k, true) : rgce[i + 2 + k]!);
				i += 2 + cch * (wide ? 2 : 1);
				stack.push(`"${s.replace(/"/g, '""')}"`);
			} else if (ptg === 0x19) {
				const grbit = rgce[i]!;
				if (grbit & 0x04) i += 3 + 2 * (v.getUint16(i + 1, true) + 1);
				else {
					i += 3;
					if (grbit & 0x10) stack.push(`SUM(${pop()})`);
				}
			} else if (ptg === 0x1c) stack.push(ERRORS[rgce[i++]!] ?? "#N/A");
			else if (ptg === 0x1d) stack.push(rgce[i++] ? "TRUE" : "FALSE");
			else if (ptg === 0x1e) { stack.push(String(v.getUint16(i, true))); i += 2; }
			else if (ptg === 0x1f) { stack.push(String(v.getFloat64(i, true))); i += 8; }
			else throw new Unknown();
			continue;
		}
		void base5;
		switch (cls) {
			case 0x21: case 0x22: {
				let argc: number, fn: number;
				if (cls === 0x21) {
					fn = v.getUint16(i, true);
					i += 2;
					argc = FUNCTIONS[fn]?.[1] ?? -1;
					if (argc < 0) throw new Unknown();
				} else {
					argc = rgce[i]! & 0x7f;
					fn = v.getUint16(i + 1, true) & 0x7fff;
					i += 3;
				}
				const args: string[] = [];
				for (let k = 0; k < argc; k++) args.unshift(pop());
				if (fn === 255) {
					// An add-in or user function: its name comes first.
					const name = args.shift();
					if (!name) throw new Unknown();
					stack.push(`${name}(${args.join(",")})`);
				} else {
					const f = FUNCTIONS[fn];
					if (!f) throw new Unknown();
					stack.push(`${f[0]}(${args.join(",")})`);
				}
				break;
			}
			case 0x23: {
				const name = g.names[v.getUint32(i, true) - 1];
				if (!name) throw new Unknown();
				stack.push(name);
				i += 4;
				break;
			}
			case 0x24: stack.push(cell(v.getUint16(i, true), v.getUint16(i + 2, true), false)); i += 4; break;
			case 0x2c: stack.push(cell(v.getUint16(i, true), v.getUint16(i + 2, true), true)); i += 4; break;
			case 0x25: case 0x2d: stack.push(area(i, cls === 0x2d)); i += 8; break;
			// In a rule, references to other sheets are relative to its first cell too.
			case 0x3a: stack.push(sheetOf(v.getUint16(i, true)) + cell(v.getUint16(i + 2, true), v.getUint16(i + 4, true), true)); i += 6; break;
			case 0x3b: stack.push(sheetOf(v.getUint16(i, true)) + area(i + 2, true)); i += 10; break;
			case 0x2a: stack.push("#REF!"); i += 4; break;
			case 0x2b: stack.push("#REF!"); i += 8; break;
			case 0x3c: stack.push("#REF!"); i += 6; break;
			case 0x3d: stack.push("#REF!"); i += 10; break;
			// The memory tokens only say how long the expression after them is.
			case 0x26: case 0x27: case 0x28: i += 6; break;
			case 0x29: i += 2; break;
			default: throw new Unknown();
		}
	}
	if (stack.length !== 1) throw new Unknown();
	return stack[0]!;
}

/** A Ref8U list (rows and columns from 0) as an .xlsx sqref, and its first cell. */
function sqref(v: DataView, at: number, end: number): { text: string; first: { row: number; col: number }; next: number } | null {
	if (at + 2 > end) return null;
	const n = v.getUint16(at, true);
	const parts: string[] = [];
	let first: { row: number; col: number } | null = null;
	for (let k = 0; k < n; k++) {
		const p = at + 2 + 8 * k;
		if (p + 8 > end) return null;
		const r1 = v.getUint16(p, true), r2 = v.getUint16(p + 2, true), c1 = v.getUint16(p + 4, true), c2 = v.getUint16(p + 6, true);
		if (c1 > 255 || c2 > 255) continue;
		first ??= { row: r1, col: c1 };
		const a = `${letters(c1)}${r1 + 1}`, b = `${letters(c2)}${r2 + 1}`;
		parts.push(a === b ? a : `${a}:${b}`);
	}
	return first ? { text: parts.join(" "), first, next: at + 2 + 8 * n } : null;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const LINES = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
const PATTERNS = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"];
const CF_OPERATORS = ["", "between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
const DV_TYPES = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
const DV_OPERATORS = ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
const DV_ERRORS = ["stop", "warning", "information"];

/** A conditional format's format (DXFN) as <dxf> XML, or null if it's cut short. */
function dxfXml(v: DataView, at: number, end: number, palette: string[]): string | null {
	if (at + 6 > end) return null;
	const flags = v.getUint32(at, true), more = v.getUint16(at + 4, true);
	const color = (icv: number) => (icv < 64 && palette[icv] ? `<color rgb="FF${palette[icv]}"/>` : "");
	const fillColor = (tag: string, icv: number) => (icv < 64 && palette[icv] ? `<${tag} rgb="FF${palette[icv]}"/>` : "");
	let p = at + 6;
	let font = "", numFmt = "", fill = "", border = "";
	if (flags & 0x02000000) {
		// The number format: Excel's number, or the format's own text.
		if (more & 1) {
			const cb = v.getUint16(p, true);
			const cch = v.getUint16(p + 2, true), wide = v.getUint8(p + 4) & 1;
			let s = "";
			for (let k = 0; k < cch; k++) s += String.fromCharCode(wide ? v.getUint16(p + 5 + 2 * k, true) : v.getUint8(p + 5 + k));
			numFmt = `<numFmt numFmtId="NEXT" formatCode="${esc(s)}"/>`;
			p += cb;
		} else {
			numFmt = `<numFmt numFmtId="${v.getUint8(p + 1)}" formatCode=""/>`;
			p += 2;
		}
	}
	if (flags & 0x04000000) {
		if (p + 118 > end) return null;
		const height = v.getInt32(p + 64, true), ts = v.getUint32(p + 68, true), bls = v.getUint16(p + 72, true), uls = v.getUint8(p + 76);
		const icv = v.getUint32(p + 80, true), tsNinch = v.getUint32(p + 88, true), ulsNinch = v.getUint32(p + 96, true), blsNinch = v.getUint32(p + 100, true);
		const parts: string[] = [];
		if (!blsNinch && bls) parts.push(bls >= 700 ? "<b/>" : '<b val="0"/>');
		if (!(tsNinch & 0x02)) parts.push(ts & 0x02 ? "<i/>" : '<i val="0"/>');
		if (!(tsNinch & 0x80)) parts.push(ts & 0x80 ? "<strike/>" : '<strike val="0"/>');
		if (!ulsNinch) parts.push(uls === 1 ? "<u/>" : uls === 2 ? '<u val="double"/>' : '<u val="none"/>');
		if (height > 0) parts.push(`<sz val="${height / 20}"/>`);
		if (icv !== 0xffffffff) parts.push(color(icv));
		font = parts.length ? `<font>${parts.join("")}</font>` : "";
		p += 118;
	}
	if (flags & 0x08000000) p += 8;
	if (flags & 0x10000000) {
		if (p + 8 > end) return null;
		const b1 = v.getUint32(p, true), b2 = v.getUint32(p + 4, true);
		const sides = [
			{ side: "left", style: b1 & 0xf, icv: (b1 >>> 16) & 0x7f, ninch: flags & 0x400 },
			{ side: "right", style: (b1 >>> 4) & 0xf, icv: (b1 >>> 23) & 0x7f, ninch: flags & 0x800 },
			{ side: "top", style: (b1 >>> 8) & 0xf, icv: b2 & 0x7f, ninch: flags & 0x1000 },
			{ side: "bottom", style: (b1 >>> 12) & 0xf, icv: (b2 >>> 7) & 0x7f, ninch: flags & 0x2000 },
		];
		border = `<border>${sides.map(({ side, style, icv, ninch }) => (ninch || !LINES[style] ? `<${side}/>` : `<${side} style="${LINES[style]}">${color(icv)}</${side}>`)).join("")}</border>`;
		p += 8;
	}
	if (flags & 0x20000000) {
		if (p + 4 > end) return null;
		const fls = (v.getUint16(p, true) >> 10) & 0x3f, icvs = v.getUint16(p + 2, true);
		const fg = icvs & 0x7f, bg = (icvs >> 7) & 0x7f;
		const styleSet = !(flags & 0x10000), fgSet = !(flags & 0x20000), bgSet = !(flags & 0x40000);
		// As in .xlsx, a solid fill in a conditional format shows its background colour.
		const kind = styleSet ? PATTERNS[fls] ?? "none" : "solid";
		fill = kind === "solid"
			? `<fill><patternFill>${bgSet ? fillColor("bgColor", bg) : ""}</patternFill></fill>`
			: `<fill><patternFill patternType="${kind}">${fgSet ? fillColor("fgColor", fg) : ""}${bgSet ? fillColor("bgColor", bg) : ""}</patternFill></fill>`;
		p += 4;
	}
	return `<dxf>${font}${numFmt}${fill}${border}</dxf>`;
}

/** An XLUnicodeString (16-bit count, flags, characters) and where it ends. */
function unicodeString(v: DataView, at: number, end: number): { text: string; next: number } {
	if (at + 3 > end) return { text: "", next: end };
	const cch = v.getUint16(at, true), wide = v.getUint8(at + 2) & 1;
	let text = "";
	for (let k = 0; k < cch && at + 3 + (k + 1) * (wide ? 2 : 1) <= end; k++) text += String.fromCharCode(wide ? v.getUint16(at + 3 + 2 * k, true) : v.getUint8(at + 3 + k));
	return { text: text === "\u0000" ? "" : text, next: at + 3 + cch * (wide ? 2 : 1) };
}

/**
 * The workbook-wide parts of a BIFF8 workbook stream a sheet's records need: the palette, where each sheet's records
 * start (-1 for a chart sheet) and what formulas name (sheets, names). Null when the stream can't be read.
 */
export function xlsGlobals(stream: Uint8Array, sheetNames: string[]): { palette: string[]; sheetStarts: number[]; g: Globals; kinds: number[]; starts: number[] } | null {
	const v = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const record = (at: number) => (at + 4 <= stream.length ? { type: v.getUint16(at, true), length: v.getUint16(at + 2, true) } : null);
	const kinds: number[] = [];
	const palette = [...DEFAULT_PALETTE];
	const sheetStarts: number[] = [];
	const starts: number[] = [];
	const supbooks: boolean[] = [];
	const xtiRaw: [number, number][] = [];
	const names: string[] = [];
	let at = 0;
	for (let r = record(at); r; r = record(at)) {
		const d = at + 4;
		if (d + r.length > stream.length) return null;
		if (r.type === 0x000a) break;
		if (r.type === 0x0092 && r.length >= 2) {
			const n = v.getUint16(d, true);
			for (let i = 0; i < n && d + 2 + i * 4 + 3 <= d + r.length; i++) {
				const o = d + 2 + i * 4;
				palette[8 + i] = [stream[o]!, stream[o + 1]!, stream[o + 2]!].map((b) => b.toString(16).padStart(2, "0")).join("").toUpperCase();
			}
		} else if (r.type === 0x0085 && r.length >= 6) {
			sheetStarts.push((stream[d + 5] ?? 0) === 2 ? -1 : v.getUint32(d, true));
			kinds.push(stream[d + 5] ?? 0);
			starts.push(v.getUint32(d, true));
		} else if (r.type === 0x01ae && r.length >= 4) {
			supbooks.push(v.getUint16(d + 2, true) === 0x0401);
		} else if (r.type === 0x0017 && r.length >= 2) {
			const n = v.getUint16(d, true);
			for (let i = 0; i < n && d + 2 + 6 * i + 6 <= d + r.length; i++) xtiRaw.push([v.getUint16(d + 2 + 6 * i, true), v.getUint16(d + 4 + 6 * i, true)]);
		} else if (r.type === 0x0018 && r.length >= 15) {
			const grbit = v.getUint16(d, true), cch = stream[d + 3]!, wide = stream[d + 14]! & 1;
			let name = "";
			for (let k = 0; k < cch; k++) name += String.fromCharCode(wide ? v.getUint16(d + 15 + 2 * k, true) : stream[d + 15 + k]!);
			if (grbit & 0x20) name = `_xlnm.${BUILTIN_NAMES[name.charCodeAt(0)] ?? "Unknown"}`;
			names.push(name);
		}
		at = d + r.length;
	}
	const g: Globals = { sheetNames, xti: xtiRaw.map(([book, sheet]) => (supbooks[book] ? sheet : null)), names };
	return { palette, sheetStarts, g, kinds, starts };
}

/**
 * Reads the conditional formats and data validation of an .xls workbook stream (BIFF8, decrypted), with its sheets
 * named as in the .xlsx (`sheetNames`, in the workbook's order). Null for an older file or none.
 */
export function readXlsRules(stream: Uint8Array, sheetNames: string[]): XlsRules | null {
	const v = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const record = (at: number) => (at + 4 <= stream.length ? { type: v.getUint16(at, true), length: v.getUint16(at + 2, true) } : null);
	const first = record(0);
	if (!first || first.type !== 0x0809 || first.length < 2 || v.getUint16(4, true) !== 0x0600) return null;

	const globals = xlsGlobals(stream, sheetNames);
	if (!globals) return null;
	const { palette, sheetStarts, g } = globals;

	const dxfs: string[] = [];
	let priority = 1, found = false;
	const sheets = sheetStarts.map((start) => {
		const out = { cf: "", dv: "" };
		if (start < 0) return out;
		let depth = 0;
		let cf: { sqref: string; first: { row: number; col: number }; rules: string[]; left: number } | null = null;
		const dvs: string[] = [];
		const closeCf = () => {
			if (cf?.rules.length) out.cf += `<conditionalFormatting sqref="${cf.sqref}">${cf.rules.join("")}</conditionalFormatting>`;
			cf = null;
		};
		for (let p = start, r = record(p); r; r = record(p)) {
			const d = p + 4, end = d + r.length;
			if (end > stream.length) break;
			p = end;
			if (r.type === 0x0809) { depth++; continue; }
			if (r.type === 0x000a) { if (--depth <= 0) break; continue; }
			if (depth !== 1) continue;
			if (r.type === 0x01b0 && r.length >= 14) {
				closeCf();
				const ref = sqref(v, d + 12, end);
				if (ref) cf = { sqref: ref.text, first: ref.first, rules: [], left: v.getUint16(d, true) };
			} else if (r.type === 0x01b1 && cf && cf.left > 0 && r.length >= 6) {
				cf.left--;
				const ct = stream[d]!, cp = stream[d + 1]!, cce1 = v.getUint16(d + 2, true), cce2 = v.getUint16(d + 4, true);
				const fmtFlags = v.getUint32(d + 6, true);
				// The format's blocks, to find where its formulas start.
				let size = 6;
				if (fmtFlags & 0x02000000) size += (v.getUint16(d + 10, true) & 1) ? v.getUint16(d + 12, true) : 2;
				if (fmtFlags & 0x04000000) size += 118;
				if (fmtFlags & 0x08000000) size += 8;
				if (fmtFlags & 0x10000000) size += 8;
				if (fmtFlags & 0x20000000) size += 4;
				if (fmtFlags & 0x40000000) size += 2;
				const f1At = d + 6 + size, f2At = f1At + cce1;
				if (f2At + cce2 > end) continue;
				const dxf = dxfXml(v, d + 6, f1At, palette);
				try {
					const f1 = cce1 ? formulaText(stream.subarray(f1At, f2At), g, cf.first) : "";
					const f2 = cce2 ? formulaText(stream.subarray(f2At, f2At + cce2), g, cf.first) : "";
					const dxfId = dxf ? dxfs.push(dxf) - 1 : -1;
					const dxfAttr = dxfId >= 0 ? ` dxfId="${dxfId}"` : "";
					const formulas = [f1, f2].filter((f, k) => f && (k === 0 || cp <= 2)).map((f) => `<formula>${esc(f)}</formula>`).join("");
					if (ct === 1 && CF_OPERATORS[cp]) cf.rules.push(`<cfRule type="cellIs"${dxfAttr} priority="${priority++}" operator="${CF_OPERATORS[cp]}">${formulas}</cfRule>`);
					else if (ct === 2 && f1) cf.rules.push(`<cfRule type="expression"${dxfAttr} priority="${priority++}">${formulas}</cfRule>`);
				} catch (e) {
					if (!(e instanceof Unknown)) throw e;
				}
			} else if (r.type === 0x01be && r.length >= 4) {
				const flags = v.getUint32(d, true);
				let q = d + 4;
				const strings: string[] = [];
				for (let k = 0; k < 4; k++) {
					const s = unicodeString(v, q, end);
					strings.push(s.text);
					q = s.next;
				}
				if (q + 4 > end) continue;
				const cce1 = v.getUint16(q, true);
				const f1At = q + 4, f2Head = f1At + cce1;
				if (f2Head + 4 > end) continue;
				const cce2 = v.getUint16(f2Head, true);
				const f2At = f2Head + 4;
				const ref = sqref(v, f2At + cce2, end);
				if (!ref) continue;
				const type = DV_TYPES[flags & 0xf] ?? "none";
				const explicit = !!(flags & 0x80);
				try {
					let f1 = cce1 ? formulaText(stream.subarray(f1At, f2Head), g, ref.first) : "";
					// An explicit list's items are one string, separated by NULs; .xlsx separates them with commas.
					if (type === "list" && explicit) f1 = f1.split("\u0000").join(",");
					const f2 = cce2 ? formulaText(stream.subarray(f2At, f2At + cce2), g, ref.first) : "";
					const operator = DV_OPERATORS[(flags >>> 20) & 0xf] ?? "between";
					const attrs = [
						type !== "none" && `type="${type}"`,
						DV_ERRORS[(flags >>> 4) & 7] !== "stop" && `errorStyle="${DV_ERRORS[(flags >>> 4) & 7] ?? "stop"}"`,
						!["none", "list", "custom"].includes(type) && operator !== "between" && `operator="${operator}"`,
						flags & 0x100 && 'allowBlank="1"',
						flags & 0x200 && 'showDropDown="1"',
						flags & 0x40000 && 'showInputMessage="1"',
						flags & 0x80000 && 'showErrorMessage="1"',
						strings[1] && `errorTitle="${esc(strings[1])}"`,
						strings[3] && `error="${esc(strings[3])}"`,
						strings[0] && `promptTitle="${esc(strings[0])}"`,
						strings[2] && `prompt="${esc(strings[2])}"`,
						`sqref="${ref.text}"`,
					].filter(Boolean).join(" ");
					dvs.push(`<dataValidation ${attrs}>${f1 ? `<formula1>${esc(f1)}</formula1>` : ""}${f2 && type !== "list" && type !== "custom" ? `<formula2>${esc(f2)}</formula2>` : ""}</dataValidation>`);
				} catch (e) {
					if (!(e instanceof Unknown)) throw e;
				}
			}
		}
		closeCf();
		if (dvs.length) out.dv = `<dataValidations count="${dvs.length}">${dvs.join("")}</dataValidations>`;
		if (out.cf || out.dv) found = true;
		return out;
	});
	return found ? { sheets, dxfs } : null;
}

/** Where a worksheet's conditional formats and data validation go: after its merged cells, before its links and page setup. */
const AFTER = /<(?:hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/;

/** The styles part and worksheets SheetJS wrote, with the rules added. */
export function addRules(rules: XlsRules, stylesXml: string, sheetXml: string[]): { styles: string; sheets: string[] } | null {
	if (rules.sheets.length !== sheetXml.length) return null;
	const sheets = sheetXml.map((xml, i) => {
		const r = rules.sheets[i]!;
		if (!r.cf && !r.dv) return xml;
		const m = AFTER.exec(xml);
		return m ? xml.slice(0, m.index) + r.cf + r.dv + xml.slice(m.index) : xml;
	});
	let styles = stylesXml;
	if (rules.dxfs.length) {
		// Number formats in conditional formats need ids of their own in the workbook's list.
		let id = 400;
		const list = `<dxfs count="${rules.dxfs.length}">${rules.dxfs.map((d) => d.replace(/<numFmt numFmtId="\d+" formatCode=""\/>/, "").replace('numFmtId="NEXT"', () => `numFmtId="${id++}"`)).join("")}</dxfs>`;
		styles = /<dxfs\b[^>]*\/>|<dxfs\b[^>]*>[\s\S]*?<\/dxfs>/.test(styles)
			? styles.replace(/<dxfs\b[^>]*\/>|<dxfs\b[^>]*>[\s\S]*?<\/dxfs>/, () => list)
			: styles.replace(/(<tableStyles\b|<colors\b|<extLst\b|<\/styleSheet>)/, (at) => list + at);
	}
	return { styles, sheets };
}
