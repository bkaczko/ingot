// Rewrites the cell references inside formulas: moving a pasted formula along with its cells, and keeping formulas
// pointing at the same data when rows or columns are inserted or deleted.
import { colToIndex, indexToCol } from "./xlsx";

export const MAX_ROW = 1048576;
export const MAX_COL = 16384;

// Sheet names and defined names can use any alphabet's letters unquoted.
const LETTER = String.raw`\p{L}_`;
const WORD = String.raw`\p{L}\p{M}\p{N}_.`;
const SHEET = String.raw`(?:'((?:[^']|'')+)'|(\[[^\[\]]*\][^\s!'"(),;=<>+\-*\/^&]*|[${LETTER}\p{So}][${WORD}\p{So}]*(?::[${LETTER}\p{So}][${WORD}\p{So}]*)?))!`;
// People type references in either case; a file can hold them as typed.
const CELL = String.raw`\$?[A-Za-z]{1,3}\$?0*[1-9]\d*`;
/** One token at a time, left to right: a string, a reference (with or without its sheet), a name or function, a number, a bracket. */
const TOKEN = new RegExp(
	String.raw`("(?:[^"]|"")*")` +
		String.raw`|(?![Ll][Oo][Gg]10\s*\()(?:${SHEET})?(${CELL}(?::${CELL})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![${WORD}(!\[])` +
		String.raw`|([${LETTER}\\][${WORD}]*)(\s*[([])?` +
		String.raw`|(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\.\d+)` +
		String.raw`|(\[)` +
		String.raw`|'(?:[^']|'')+'!`, // the sheet of a name ('My Q1 data'!Total)
	"gu",
);

/** A reference's ends. Whole columns (A:C) have no rows; whole rows (2:4) have no columns. */
export interface RefParts {
	r1?: number;
	c1?: number;
	r2?: number;
	c2?: number;
	abs: { r1: boolean; c1: boolean; r2: boolean; c2: boolean };
	/** Written as one cell (A1), not a range. */
	single: boolean;
}

export function parseRefBody(body: string): RefParts | null {
	const p = refParts(body.toUpperCase());
	// Before the first or past the last row or column, it's a name that only looks like a cell ("x0", "Tax20261231").
	return !p || [p.r1, p.r2].some((n) => n! < 1 || n! > MAX_ROW) || [p.c1, p.c2].some((n) => n! > MAX_COL) ? null : p;
}

function refParts(body: string): RefParts | null {
	const [a, b] = body.split(":") as [string, string?];
	const cell = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/;
	const ma = cell.exec(a);
	if (ma && b === undefined) {
		const r = Number(ma[4]), c = colToIndex(ma[2]!);
		return { r1: r, c1: c, r2: r, c2: c, abs: { r1: !!ma[3], c1: !!ma[1], r2: !!ma[3], c2: !!ma[1] }, single: true };
	}
	if (b === undefined) return null;
	const mb = cell.exec(b);
	if (ma && mb) {
		return {
			r1: Number(ma[4]), c1: colToIndex(ma[2]!), r2: Number(mb[4]), c2: colToIndex(mb[2]!),
			abs: { r1: !!ma[3], c1: !!ma[1], r2: !!mb[3], c2: !!mb[1] }, single: false,
		};
	}
	const col = /^(\$?)([A-Z]{1,3})$/, row = /^(\$?)(\d+)$/;
	const ca = col.exec(a), cb = col.exec(b);
	if (ca && cb) return { c1: colToIndex(ca[2]!), c2: colToIndex(cb[2]!), abs: { r1: false, c1: !!ca[1], r2: false, c2: !!cb[1] }, single: false };
	const ra = row.exec(a), rb = row.exec(b);
	if (ra && rb) return { r1: Number(ra[2]), r2: Number(rb[2]), abs: { r1: !!ra[1], c1: false, r2: !!rb[1], c2: false }, single: false };
	return null;
}

export function refBodyText(p: RefParts): string {
	const col = (c: number, abs: boolean) => `${abs ? "$" : ""}${indexToCol(c)}`;
	const row = (r: number, abs: boolean) => `${abs ? "$" : ""}${r}`;
	if (p.r1 === undefined) return `${col(p.c1!, p.abs.c1)}:${col(p.c2!, p.abs.c2)}`;
	if (p.c1 === undefined) return `${row(p.r1, p.abs.r1)}:${row(p.r2!, p.abs.r2)}`;
	const a = `${col(p.c1, p.abs.c1)}${row(p.r1, p.abs.r1)}`;
	return p.single ? a : `${a}:${col(p.c2!, p.abs.c2)}${row(p.r2!, p.abs.r2)}`;
}

export interface RefToken {
	/** The sheet as written, without quotes; undefined for the formula's own sheet. Includes ":" for 3D references. */
	sheet?: string;
	/** "'Net Worth'!" or "Budget!" or "". */
	prefix: string;
	body: string;
}

/** Just past the bracket that closes the one at `open`. Inside, an apostrophe makes the next character literal. */
function pastBracket(s: string, open: number): number {
	let depth = 0;
	for (let i = open; i < s.length; i++) {
		const ch = s[i];
		if (ch === "'") i++;
		else if (ch === "[") depth++;
		else if (ch === "]" && --depth === 0) return i + 1;
	}
	return s.length;
}

/**
 * Calls `fn` for each reference in a formula and puts back what it returns. Text in quotes and in brackets isn't a
 * reference: in Sales[Q1], Q1 is the name of a table's column.
 */
export function mapRefs(formula: string, fn: (t: RefToken) => string): string {
	let out = "";
	let last = 0;
	const tokens = new RegExp(TOKEN.source, TOKEN.flags);
	for (let m; (m = tokens.exec(formula));) {
		const [whole, , quoted, bare, ref, , open, , bracket] = m;
		if (ref === undefined) {
			if (bracket || open?.endsWith("[")) tokens.lastIndex = pastBracket(formula, m.index + whole.length - 1);
			continue;
		}
		out += formula.slice(last, m.index);
		last = m.index + whole.length;
		const sheet = quoted !== undefined ? quoted.replace(/''/g, "'") : bare;
		out += fn({ sheet, prefix: whole.slice(0, whole.length - ref.length), body: ref });
	}
	return out + formula.slice(last);
}

const NAME_TOKEN = new RegExp(
	String.raw`("(?:[^"]|"")*")|(\[)|(?:'((?:[^']|'')+)'|([${LETTER}\p{So}][${WORD}\p{So}]*))!([${LETTER}\\][${WORD}]*)(?![${WORD}!\[:])`,
	"gu",
);

/**
 * Calls `fn` for each sheet-scoped name in a formula (Data!Rate, 'My Sheet'!Total, or a LAMBDA called as Data!Twice(3)),
 * which mapRefs leaves out, and puts
 * back what it returns, or leaves it when it returns null. References to other workbooks' names are left alone.
 */
export function mapSheetNames(formula: string, fn: (sheet: string, name: string) => string | null): string {
	let out = "";
	let last = 0;
	const tokens = new RegExp(NAME_TOKEN.source, NAME_TOKEN.flags);
	for (let m; (m = tokens.exec(formula));) {
		const [whole, str, bracket, quoted, bare, name] = m;
		if (str !== undefined) continue;
		if (bracket !== undefined) { tokens.lastIndex = pastBracket(formula, m.index); continue; }
		if (formula[m.index - 1] === "]" || parseRefBody(name!)) continue;
		const sheet = quoted !== undefined ? quoted.replace(/''/g, "'") : bare!;
		const next = fn(sheet, name!);
		if (next === null) continue;
		out += formula.slice(last, m.index) + next;
		last = m.index + whole.length;
	}
	return out + formula.slice(last);
}

const ERROR_TOKEN = new RegExp(String.raw`("(?:[^"]|"")*")|(?:'((?:[^']|'')+)'|([${LETTER}\p{So}][${WORD}\p{So}:]*))!#REF!`, "gu");

/** A formula with the sheet taken off each lost reference (Data!#REF!) whose sheet `gone` says no longer goes by that name. */
export function plainRefErrors(formula: string, gone: (sheet: string) => boolean): string {
	if (!formula.includes("!#REF!")) return formula;
	return formula.replace(ERROR_TOKEN, (all: string, text: string | undefined, quoted: string | undefined, bare: string | undefined, at: number) => {
		if (text !== undefined || formula[at - 1] === "]") return all;
		return (quoted !== undefined ? quoted.replace(/''/g, "'") : bare!).split(":").some(gone) ? "#REF!" : all;
	});
}

/** Attributes that hold a reference, by the element they're on: where a conditional format's scale starts and ends, a form
 *  control's linked cell and list, the cell a text box or a linked picture shows. */
const REF_ATTRS: [tag: string, attrs: string[]][] = [
	["cfvo", ["val"]],
	["formControlPr", ["fmlaLink", "fmlaRange", "fmlaGroup", "fmlaTxbx"]],
	["controlPr", ["linkedCell", "listFillRange"]],
	["sp", ["textlink"]],
	["cameraTool", ["cellRange"]],
];

/** Puts each reference kept in an attribute of a part (a sheet, a drawing or a form control) through `fn`. */
export function mapAttrRefs(doc: Document, fn: (formula: string) => string): void {
	for (const [tag, attrs] of REF_ATTRS) {
		for (const el of Array.from(doc.getElementsByTagNameNS("*", tag))) {
			for (const a of attrs) {
				const was = el.getAttribute(a);
				const now = was ? fn(was) : was;
				if (now && now !== was) el.setAttribute(a, now);
			}
		}
	}
}

/** The same for the old drawing (VML) that keeps a second copy of form controls: x:FmlaLink and the like. */
export function mapVmlRefs(xml: string, fn: (formula: string) => string): string {
	return xml.replace(/(<(\w+:Fmla(?:Link|Range|Group|Txbx|Pict))>)([^<]+)(?=<\/\2>)/g, (all: string, open: string, _tag: string, body: string) => {
		const was = body.replace(/&(lt|gt|quot|apos|amp);/g, (_m, e: string) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" })[e]!);
		const now = fn(was);
		return now === was ? all : open + now.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
	});
}

/** A formula with its references in capitals, as Excel saves them: "=sum(a1:a3)" is "=sum(A1:A3)". */
export function upperRefs(formula: string): string {
	return mapRefs(formula, (t) => t.prefix + (parseRefBody(t.body) ? t.body.toUpperCase() : t.body));
}

/** A formula copied `dRow` rows down and `dCol` columns right: its relative references move with it, as in Excel. */
export function moveFormula(formula: string, dRow: number, dCol: number, round = false): string {
	if (!dRow && !dCol) return formula;
	// `round`: past one edge of the sheet is the other, as Excel has it in a rule's formula ("the cell above" in row 1).
	const on = (n: number, max: number) => (round ? ((((n - 1) % max) + max) % max) + 1 : n);
	const over = (n: number | undefined, abs: boolean, d: number, max: number) => n !== undefined && !abs && (n + d < 1 || n + d > max);
	return mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		if (!p) return t.prefix + t.body;
		const r = (n: number | undefined, abs: boolean) => (n === undefined || abs ? n : on(n + dRow, MAX_ROW));
		const c = (n: number | undefined, abs: boolean) => (n === undefined || abs ? n : on(n + dCol, MAX_COL));
		const q: RefParts = { ...p, r1: r(p.r1, p.abs.r1), r2: r(p.r2, p.abs.r2), c1: c(p.c1, p.abs.c1), c2: c(p.c2, p.abs.c2) };
		const bad = [q.r1, q.r2].some((n) => n !== undefined && (n < 1 || n > MAX_ROW)) || [q.c1, q.c2].some((n) => n !== undefined && (n < 1 || n > MAX_COL))
			// A range that would go round the edge at one end only isn't one.
			|| (round && (over(p.r1, p.abs.r1, dRow, MAX_ROW) !== over(p.r2, p.abs.r2, dRow, MAX_ROW) || over(p.c1, p.abs.c1, dCol, MAX_COL) !== over(p.c2, p.abs.c2, dCol, MAX_COL)));
		return bad ? `${t.prefix}#REF!` : t.prefix + refBodyText(q);
	});
}

/**
 * A formula pasted with Transpose, as Excel does it: copied from (fromRow, fromCol) in the block `src`, pasted at
 * (toRow, toCol) with the block's top-left at (topRow, topCol).
 * - A reference to cells in the copied block follows them to where they're pasted, its $ signs turned with it ($A1
 *   becomes A$1).
 * - Any other cell reference that's relative in both its row and column turns with the paste (what was to the right of
 *   the cell is now below it); one with a $ stays as it is. A range with anything relative in it turns as a whole.
 * - Whole rows or columns just move, as in any paste.
 */
export function transposeFormula(formula: string, from: { row: number; col: number }, to: { row: number; col: number }, src: { r1: number; c1: number; r2: number; c2: number }, top: { row: number; col: number }): string {
	const dRow = to.row - from.row, dCol = to.col - from.col;
	const inside = (r: number, c: number) => r >= src.r1 && r <= src.r2 && c >= src.c1 && c <= src.c2;
	return mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		if (!p) return t.prefix + t.body;
		let q: RefParts;
		const whole = p.r1 === undefined || p.c1 === undefined || p.r2 === undefined || p.c2 === undefined;
		if (whole) {
			const r = (n: number | undefined, abs: boolean) => (n === undefined || abs ? n : n + dRow);
			const c = (n: number | undefined, abs: boolean) => (n === undefined || abs ? n : n + dCol);
			q = { ...p, r1: r(p.r1, p.abs.r1), r2: r(p.r2, p.abs.r2), c1: c(p.c1, p.abs.c1), c2: c(p.c2, p.abs.c2) };
		} else if (!t.sheet && inside(p.r1!, p.c1!) && inside(p.r2!, p.c2!)) {
			const at = (r: number, c: number): [number, number] => [top.row + (c - src.c1), top.col + (r - src.r1)];
			const [r1, c1] = at(p.r1!, p.c1!), [r2, c2] = at(p.r2!, p.c2!);
			q = { ...p, r1, c1, r2, c2, abs: { r1: p.abs.c1, c1: p.abs.r1, r2: p.abs.c2, c2: p.abs.r2 } };
		} else if (Object.values(p.abs).every(Boolean) || (p.single && (p.abs.r1 || p.abs.c1))) {
			return t.prefix + t.body;
		} else {
			const turn = (r: number, c: number): [number, number] => [to.row + (c - from.col), to.col + (r - from.row)];
			const [r1, c1] = turn(p.r1!, p.c1!), [r2, c2] = turn(p.r2!, p.c2!);
			q = { ...p, r1, c1, r2, c2 };
		}
		// A range whose corners swapped sides is written top-left first.
		const abs = { ...q.abs };
		if (q.r1 !== undefined && q.r2 !== undefined && q.r1 > q.r2) { [q.r1, q.r2] = [q.r2, q.r1]; [abs.r1, abs.r2] = [abs.r2, abs.r1]; }
		if (q.c1 !== undefined && q.c2 !== undefined && q.c1 > q.c2) { [q.c1, q.c2] = [q.c2, q.c1]; [abs.c1, abs.c2] = [abs.c2, abs.c1]; }
		q.abs = abs;
		const bad = [q.r1, q.r2].some((n) => n !== undefined && (n < 1 || n > MAX_ROW)) || [q.c1, q.c2].some((n) => n !== undefined && (n < 1 || n > MAX_COL));
		return bad ? `${t.prefix}#REF!` : t.prefix + refBodyText(q);
	});
}

/** Rows (or columns) inserted or deleted on one sheet: `count` of them, starting at `at` (1-based). */
export interface Shift {
	sheet: string;
	axis: "row" | "col";
	at: number;
	/** Positive inserts, negative deletes. */
	count: number;
	/** Cells inserted or deleted, not whole rows or columns: only these columns (when rows shift) or rows (when columns
	 *  shift) move, as Excel's Insert › Shift cells down or right, and Delete › Shift cells up or left. */
	band?: [number, number];
}

/** A delete of rows that leaves the ones `hidden` says where they are: one shift for each run of the rest, the last first so
 *  that the ones before stay put. */
export function withoutHidden(s: Shift, hidden: (row: number) => boolean): Shift[] {
	const out: Shift[] = [];
	for (let row = s.at - s.count - 1; row >= s.at; row--) {
		if (hidden(row)) continue;
		const last = out[out.length - 1];
		if (last && last.at === row + 1) {
			last.at = row;
			last.count--;
		} else out.push({ ...s, at: row, count: -1 });
	}
	return out;
}

/** Where a cell was before these shifts were made ("Sheet!A1"), or null for one they put in. */
export function shiftedFrom(shifts: Shift[]): (sheet: string, ref: string) => string | null {
	return (sheet, ref) => {
		let at: string | null = ref;
		for (let i = shifts.length - 1; i >= 0 && at; i--) {
			const s = shifts[i]!;
			if (s.sheet === sheet) at = shiftCell(at, { ...s, count: -s.count });
		}
		return at && `${sheet}!${at}`;
	};
}

/** Where a reference's cells sit against a shift's band: all inside it, all outside, or some of each. */
export function bandSide(p: RefParts, s: Pick<Shift, "axis" | "band">): "in" | "out" | "split" {
	if (!s.band) return "in";
	const [lo, hi] = s.axis === "row" ? [p.c1 ?? 1, p.c2 ?? MAX_COL] : [p.r1 ?? 1, p.r2 ?? MAX_ROW];
	const [a, b] = [Math.min(lo, hi), Math.max(lo, hi)];
	if (b < s.band[0] || a > s.band[1]) return "out";
	return a >= s.band[0] && b <= s.band[1] ? "in" : "split";
}

/**
 * Where a span of rows or columns (lo..hi) ends up after a shift, or null when every one of them was deleted. A span
 * that reaches across an insert grows to take it in; one that reaches into a delete shrinks, as in Excel.
 */
export function shiftSpan(lo: number, hi: number, at: number, count: number): [number, number] | null {
	if (count > 0) return [lo >= at ? lo + count : lo, hi >= at ? hi + count : hi];
	const end = at - count - 1; // last deleted
	const n = -count;
	if (lo >= at && hi <= end) return null;
	const nlo = lo < at ? lo : lo > end ? lo - n : at;
	const nhi = hi < at ? hi : hi > end ? hi - n : at - 1;
	return [nlo, nhi];
}

/** Whether a span is every row, or every column, of a sheet. */
const allOf = (a: number | undefined, b: number | undefined, axis: "row" | "col") => a !== undefined && b !== undefined && Math.min(a, b) === 1 && Math.max(a, b) === (axis === "row" ? MAX_ROW : MAX_COL);

/** A reference body ("A1:B4", "C:C") after a shift on its own sheet, or "#REF!" when what it pointed at is gone. With
 *  a band, as Excel, a reference reaching both inside and outside it stays as it is. */
export function shiftRefBody(body: string, axis: "row" | "col", at: number, count: number, band?: [number, number]): string {
	const p = parseRefBody(body);
	if (!p) return body;
	if (band && bandSide(p, { axis, band }) !== "in") return body;
	const [lo, hi] = axis === "row" ? [p.r1, p.r2] : [p.c1, p.c2];
	if (allOf(lo, hi, axis)) return body; // written out in full (A1:A1048576), as Excel saves a rule on whole columns
	if (lo === undefined || hi === undefined) return body; // whole columns don't move when rows do, and the other way round
	const moved = shiftSpan(Math.min(lo, hi), Math.max(lo, hi), at, count);
	if (!moved) return "#REF!";
	if (moved[1] < moved[0]) return "#REF!";
	const max = axis === "row" ? MAX_ROW : MAX_COL;
	if (moved[0] > max) return "#REF!";
	const [a, b] = [moved[0], Math.min(moved[1], max)];
	const q = axis === "row" ? { ...p, r1: a, r2: b } : { ...p, c1: a, c2: b };
	if (p.single && a !== b) return body; // can't happen for a single cell; keep it as written
	return refBodyText(q);
}

/** A formula on sheet `own` after a shift: references into the shifted sheet move with their cells. */
export function shiftFormula(formula: string, own: string, s: Shift): string {
	const target = s.sheet.toLowerCase();
	return mapRefs(formula, (t) => {
		if (t.prefix.startsWith("[") || t.sheet?.includes(":")) return t.prefix + t.body;
		const sheet = t.sheet ?? own;
		if (sheet.toLowerCase() !== target) return t.prefix + t.body;
		const body = shiftRefBody(t.body, s.axis, s.at, s.count, s.band);
		return t.prefix + body;
	});
}

/** Whether a name's formula has a reference that moves with the cell using it (A1 rather than $A$1). */
export function relative(formula: string): boolean {
	let moves = false;
	mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		if (p && ((p.r1 !== undefined && !(p.abs.r1 && p.abs.r2)) || (p.c1 !== undefined && !(p.abs.c1 && p.abs.c2)))) moves = true;
		return t.prefix + t.body;
	});
	return moves;
}

/** A formula with what's relative in it so many rows and columns on, going round the sheet's edges: a name's, from the
 *  cell it's written for to another. */
export function rebase(formula: string, dRow: number, dCol: number): string {
	const on = (n: number | undefined, abs: boolean, d: number, max: number) => (n === undefined || abs ? n : ((((n - 1 + d) % max) + max) % max) + 1);
	return mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		return t.prefix + (p ? refBodyText({ ...p, r1: on(p.r1, p.abs.r1, dRow, MAX_ROW), r2: on(p.r2, p.abs.r2, dRow, MAX_ROW), c1: on(p.c1, p.abs.c1, dCol, MAX_COL), c2: on(p.c2, p.abs.c2, dCol, MAX_COL) }) : t.body);
	});
}

/**
 * Where formulas written for `at` can be written without going round the sheet's edge, which LibreOffice doesn't do:
 * there, if they don't, or else for a cell in the middle.
 */
export function settle<T extends { row: number; col: number }>(formulas: string[], at: { row: number; col: number }, tries: T[]): T {
	const near = (n: number | undefined, abs: boolean, max: number) => n === undefined || abs || n <= max * 0.75;
	const fits = (t: T) => formulas.every((f) => {
		let ok = true;
		mapRefs(rebase(f, t.row - at.row, t.col - at.col), (r) => {
			const p = parseRefBody(r.body);
			if (p && !(near(p.r1, p.abs.r1, MAX_ROW) && near(p.r2, p.abs.r2, MAX_ROW) && near(p.c1, p.abs.c1, MAX_COL) && near(p.c2, p.abs.c2, MAX_COL))) ok = false;
			return r.prefix + r.body;
		});
		return ok;
	});
	// Not one it can't be written for (a range down to the sheet's last row, for a cell further down).
	const reversed = (f: string) => {
		let n = 0;
		mapRefs(f, (r) => {
			const p = parseRefBody(r.body);
			if (p && ((p.r1 ?? 0) > (p.r2 ?? 0) || (p.c1 ?? 0) > (p.c2 ?? 0))) n++;
			return r.prefix + r.body;
		});
		return n;
	};
	const whole = tries.filter((t) => formulas.every((f) => reversed(rebase(f, t.row - at.row, t.col - at.col)) <= reversed(f)));
	return whole.find(fits) ?? whole.at(-1) ?? tries[0]!;
}

/**
 * A name's formula after rows or columns are inserted or deleted. A reference that's relative along them means so many
 * rows or columns from the cell that uses it, wherever that is, so it stays as it is, as in Excel.
 */
export function shiftName(formula: string, own: string, s: Shift): string {
	return mapRefs(formula, (t) => {
		const p = t.prefix.startsWith("[") ? null : parseRefBody(t.body), row = s.axis === "row";
		const fixed = !p || (row ? p.r1 === undefined || (p.abs.r1 && p.abs.r2) : p.c1 === undefined || (p.abs.c1 && p.abs.c2));
		return fixed ? shiftFormula(t.prefix + t.body, own, s) : t.prefix + t.body;
	});
}

/**
 * The formula of a rule or check, written for the cell `at`, after a shift that puts that cell at `to`. A relative
 * reference that goes round the sheet's edge ("the cell above", in row 1) means so many rows or columns from each cell,
 * so it goes on meaning that. `step`: what's left of the rule starts so far on from `at`, when that cell was deleted.
 */
export function shiftRule(formula: string, own: string, s: Shift, at: { row: number; col: number }, to: { row: number; col: number }, step = { row: 0, col: 0 }): string {
	const row = s.axis === "row", max = row ? MAX_ROW : MAX_COL;
	const shift = (f: string) => shiftFormula(moveFormula(f, step.row, step.col, true), own, s);
	if ((row ? at.row : at.col) > max / 2) return shift(formula);
	return mapRefs(formula, (t) => {
		const p = t.prefix.startsWith("[") ? null : parseRefBody(t.body);
		const [a, b, fixA, fixB] = p ? (row ? [p.r1, p.r2, p.abs.r1, p.abs.r2] : [p.c1, p.c2, p.abs.c1, p.abs.c2]) : [];
		const round = a !== undefined && b !== undefined && !fixA && !fixB && a > max * 0.75 && b > max * 0.75;
		const plain = shift(t.prefix + t.body);
		// With the rule's first cell deleted, the next one's reference is a cell like any other, unless that went too.
		if (!round || ((step.row || step.col) && !plain.includes("#REF!"))) return plain;
		return moveFormula(t.prefix + t.body, to.row - at.row, to.col - at.col, true);
	});
}

/** A cell address ("B7") after a shift, or null when its row or column was deleted. */
export function shiftCell(ref: string, s: Pick<Shift, "axis" | "at" | "count" | "band">): string | null {
	const m = /^([A-Z]+)(\d+)$/.exec(ref);
	if (!m) return ref;
	let c = colToIndex(m[1]!), r = Number(m[2]);
	if (s.band) {
		const across = s.axis === "row" ? c : r;
		if (across < s.band[0] || across > s.band[1]) return ref;
	}
	const moved = shiftSpan(s.axis === "row" ? r : c, s.axis === "row" ? r : c, s.at, s.count);
	if (!moved) return null;
	if (s.axis === "row") r = moved[0];
	else c = moved[0];
	if (r > MAX_ROW || c > MAX_COL) return null;
	return `${indexToCol(c)}${r}`;
}

/** A range or list of ranges as in sqref="A1:B2 D4" after a shift; ranges entirely deleted drop out. */
export function shiftSqref(sqref: string, s: Pick<Shift, "axis" | "at" | "count" | "band">): string {
	return sqref.split(/\s+/).filter(Boolean).flatMap((r) => {
		const p = s.band ? parseRefBody(r) : null;
		if (p && s.band && bandSide(p, s) === "split") return splitRange(p, s as Pick<Shift, "axis" | "at" | "count"> & { band: [number, number] });
		const body = shiftRefBody(r, s.axis, s.at, s.count, s.band);
		return body === "#REF!" ? [] : [body];
	}).join(" ");
}

/** A range reaching both inside and outside a shift's band, in pieces as Excel splits it: what's before the shift, the
 *  parts beside the band, then the band's part, moved (and grown or shrunk) with its cells. */
function splitRange(p: RefParts, s: Pick<Shift, "axis" | "at" | "count"> & { band: [number, number] }): string[] {
	const row = s.axis === "row";
	const r1 = p.r1 ?? 1, r2 = p.r2 ?? MAX_ROW, c1 = p.c1 ?? 1, c2 = p.c2 ?? MAX_COL;
	// Along the shift (lo..hi) and across it (alo..ahi).
	const [lo, hi, alo, ahi] = row ? [Math.min(r1, r2), Math.max(r1, r2), Math.min(c1, c2), Math.max(c1, c2)] : [Math.min(c1, c2), Math.max(c1, c2), Math.min(r1, r2), Math.max(r1, r2)];
	if (hi < s.at || allOf(lo, hi, s.axis)) return [refBodyText(p)];
	const text = (a1: number, a2: number, b1: number, b2: number) => {
		const [rr1, rr2, cc1, cc2] = row ? [a1, a2, b1, b2] : [b1, b2, a1, a2];
		return refBodyText({ r1: rr1, r2: rr2, c1: cc1, c2: cc2, abs: p.abs, single: rr1 === rr2 && cc1 === cc2 });
	};
	const out: string[] = [];
	const from = Math.max(lo, s.at);
	if (lo < s.at) out.push(text(lo, s.at - 1, alo, ahi));
	if (alo < s.band[0]) out.push(text(from, hi, alo, s.band[0] - 1));
	if (ahi > s.band[1]) out.push(text(from, hi, s.band[1] + 1, ahi));
	const moved = shiftSpan(lo, hi, s.at, s.count);
	const max = row ? MAX_ROW : MAX_COL;
	if (moved) {
		// The part in the band starts where the shift does if the range began above it, else wherever its first cell went.
		const a = lo < s.at ? s.at : moved[0], b = Math.min(moved[1], max);
		if (a <= b) out.push(text(a, b, Math.max(alo, s.band[0]), Math.min(ahi, s.band[1])));
	}
	return out;
}
