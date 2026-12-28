// Moves the cell references an .ods file keeps (in formulas, named ranges, validations, conditional formats, charts,
// filters, print ranges and drawings' anchors) when rows or columns of one sheet are inserted or deleted, as refs.ts
// does for an .xlsx file's. OpenDocument writes a reference with a dot before its cell: "Sheet1.A1:.B2", "$'My
// Sheet'.$A$1", ".A:.C" (whole columns), ".2:.5" (whole rows); in a formula, inside brackets: "[.A1]".
import { MAX_COL, MAX_ROW, shiftSpan } from "./refs";
import type { Shift } from "./refs";
import { colToIndex, indexToCol } from "./xlsx";

interface Point {
	/** "$" when the sheet is absolute. */
	abs: string;
	/** The sheet as written (quoted or not), or null when the point names none. */
	sheet: string | null;
	colAbs: string;
	col?: number;
	rowAbs: string;
	row?: number;
}

const POINT = /^(\$?)('(?:[^']|'')+'|[^.'[\]:\s]*)?\.(\$?)([A-Za-z]{1,3})?(\$?)(\d+)?$/;

function parsePoint(text: string): Point | null {
	const m = POINT.exec(text);
	if (!m || (!m[4] && !m[6])) return null;
	const p: Point = { abs: m[1]!, sheet: m[2] ? m[2] : null, colAbs: m[3]!, rowAbs: m[5]! };
	if (m[4]) p.col = colToIndex(m[4].toUpperCase());
	// ".$2": with no column, the "$" is the row's.
	else if (m[3]) [p.colAbs, p.rowAbs] = ["", "$"];
	if (m[6]) p.row = Number(m[6]);
	return p;
}

const pointText = (p: Point): string => `${p.abs}${p.sheet ?? ""}.${p.col !== undefined ? p.colAbs + indexToCol(p.col) : ""}${p.row !== undefined ? p.rowAbs + p.row : ""}`;

/** A sheet name as written, unquoted. */
export const sheetOf = (written: string): string => (written.startsWith("'") ? written.slice(1, -1).replace(/''/g, "'") : written);

/** Splits at `sep` outside quotes. */
function split(text: string, sep: RegExp): string[] {
	const out: string[] = [];
	let cur = "", quoted = false;
	for (const ch of text) {
		if (ch === "'") quoted = !quoted;
		if (!quoted && sep.test(ch)) {
			out.push(cur);
			cur = "";
		} else cur += ch;
	}
	out.push(cur);
	return out;
}

/** What became of a reference: moved (or untouched), or deleted along with what it pointed at. */
type Moved = string | null;

/**
 * One reference ("Sheet1.A1:.B4", ".C3") after the shift, or null when all it pointed at was deleted. `own` is the
 * sheet a reference without one means. A reference across sheets, to another file, or one that can't be read stays as
 * it is, as refs.ts leaves them in .xlsx formulas.
 */
export function shiftRange(text: string, own: string | null, s: Shift): Moved {
	const parts = split(text, /:/);
	if (parts.length > 2) return text;
	const a = parsePoint(parts[0]!.trim());
	const b = parts.length === 2 ? parsePoint(parts[1]!.trim()) : null;
	if (!a || (parts.length === 2 && !b)) return text;
	const sheetA = a.sheet !== null ? sheetOf(a.sheet) : own;
	const sheetB = b?.sheet ? sheetOf(b.sheet) : sheetA;
	if (sheetA === null || sheetA.toLowerCase() !== sheetB?.toLowerCase() || sheetA.toLowerCase() !== s.sheet.toLowerCase()) return text;
	const row = s.axis === "row";
	const key = row ? "row" : "col";
	const lo = a[key], hi = b ? b[key] : a[key];
	// Whole columns don't move when rows do, and the other way round.
	if (lo === undefined || hi === undefined) return text;
	const max = row ? MAX_ROW : MAX_COL;
	// Whole columns or rows written out in full (A1:A1048576) stay whole.
	if (b && Math.min(lo, hi) === 1 && Math.max(lo, hi) === max) return text;
	const moved = shiftSpan(Math.min(lo, hi), Math.max(lo, hi), s.at, s.count);
	if (!moved || moved[1] < moved[0] || moved[0] > max) return null;
	const [first, last] = [moved[0], Math.min(moved[1], max)];
	if (lo <= hi) {
		a[key] = first;
		if (b) b[key] = last;
	} else {
		a[key] = last;
		if (b) b[key] = first;
	}
	return b ? `${pointText(a)}:${pointText(b)}` : pointText(a);
}

/**
 * A space-separated list of references (a print range, a chart's data) after the shift, without those deleted; null
 * when every one was.
 */
export function shiftList(list: string, own: string | null, s: Shift): string | null {
	const items = split(list.trim(), /\s/).filter(Boolean);
	if (!items.length) return list;
	const kept = items.map((r) => shiftRange(r, own, s)).filter((r): r is string => r !== null);
	return kept.length ? kept.join(" ") : null;
}

/** A single cell a thing is anchored at (a drawing's corner, a condition's base cell): if its row or column goes, the next one that stays. */
export function shiftAnchor(text: string, own: string | null, s: Shift): string {
	const moved = shiftRange(text, own, s);
	if (moved !== null) return moved;
	const p = parsePoint(text.trim());
	if (!p) return text;
	const key = s.axis === "row" ? "row" : "col";
	p[key] = Math.max(1, Math.min(s.at, s.axis === "row" ? MAX_ROW : MAX_COL));
	return pointText(p);
}

/** The sheet a single cell reference names ("Sheet1.A1" → "Sheet1"), or null. */
export function anchorSheet(text: string | null): string | null {
	const p = text ? parsePoint(text.trim()) : null;
	return p?.sheet ? sheetOf(p.sheet) : null;
}

/** A formula with each reference in brackets (this file's own) put through `fn`; null makes it #REF!. Text in quotes is left alone. */
export function mapBrackets(f: string, fn: (ref: string) => string | null): string {
	let out = "";
	for (let i = 0; i < f.length;) {
		const ch = f[i]!;
		if (ch === '"') {
			let j = i + 1;
			while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1;
			out += f.slice(i, j + 1);
			i = j + 1;
			continue;
		}
		if (ch === "[") {
			let j = i + 1, quoted = false;
			for (; j < f.length; j++) {
				if (f[j] === "'") quoted = !quoted;
				else if (f[j] === "]" && !quoted) break;
			}
			// A quote that isn't a sheet's (a table column named with one) doesn't hide the end.
			if (j >= f.length) j = f.indexOf("]", i + 1);
			if (j < 0) {
				out += f.slice(i);
				break;
			}
			const inner = f.slice(i + 1, j);
			// Another file's cells ('file:///…'#$Sheet1.A1) don't move.
			const moved = split(inner, /#/).length > 1 ? inner : fn(inner);
			out += moved === null ? "#REF!" : `[${moved}]`;
			i = j + 1;
			continue;
		}
		out += ch;
		i++;
	}
	return out;
}

/**
 * A formula ("of:=SUM([.A1:.B9])", a condition "of:cell-content-is-in-list([.A1:.A5])") with its references moved;
 * a reference to cells that were deleted becomes #REF!, as in Excel.
 */
export const shiftOdfFormula = (f: string, own: string | null, s: Shift): string => mapBrackets(f, (r) => shiftRange(r, own, s));

/** A formula written for one cell as it reads for the cell `dRow` and `dCol` away: references without $ move along. */
export function moveOdfFormula(f: string, dRow: number, dCol: number): string {
	return mapBrackets(f, (ref) => {
		const points = split(ref, /:/).map((p) => parsePoint(p.trim()));
		if (points.length > 2 || points.some((p) => !p)) return ref;
		for (const p of points as Point[]) {
			if (p.row !== undefined && !p.rowAbs) p.row += dRow;
			if (p.col !== undefined && !p.colAbs) p.col += dCol;
			if ((p.row !== undefined && (p.row < 1 || p.row > MAX_ROW)) || (p.col !== undefined && (p.col < 1 || p.col > MAX_COL))) return null;
		}
		return (points as Point[]).map(pointText).join(":");
	});
}

/** The row or column a single cell address names, or null. */
export function anchorLine(text: string, axis: "row" | "col"): number | null {
	return parsePoint(text.trim())?.[axis] ?? null;
}
