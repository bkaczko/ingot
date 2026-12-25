// How Excel lays out a pivot table's rows, columns and headings, in each of its report layouts (compact, outline and
// tabular), with its subtotals, grand totals, blank rows and repeated labels: the lines it lists in the file and what
// each heading cell shows. New pivot tables, changed fields and Refresh all use it.
import type { CellValue } from "./xlsx";

export type PivotForm = "compact" | "outline" | "tabular";

const blank = (v: CellValue) => v === null || v === "";
/** A number to the 15 digits Excel tells numbers apart by. */
const digits = (v: number) => Number(v.toPrecision(15));
/** Whether two numbers are one to Excel: the same 15 digits, or only a calculation's rounding apart. */
export const sameNumber = (a: number, b: number) => a === b || digits(a) === digits(b) || Math.abs(a - b) <= 1e-15 * Math.max(Math.abs(a), Math.abs(b));
/** Excel matches items without regard to case, and an error isn't the text that reads the same. */
export const keyOf = (v: CellValue, error = false) => (blank(v) ? "\u0000" : typeof v === "string" ? `${error ? "e" : "s"}${v.toLowerCase()}` : typeof v === "number" ? `n${digits(v)}` : `b${String(v)}`);
/** A date's cell value in whole seconds from 1970, as the cache keeps dates. */
export const secondsOf = (serial: number, date1904: boolean) => Math.round(((date1904 ? serial + 1462 : serial < 61 ? serial + 1 : serial) - 25569) * 86400);
/** Items in the order a new pivot table lists them: numbers, then text A to Z, then TRUE/FALSE, then (blank). */
export const order = (a: CellValue, b: CellValue): number => {
	const rank = (v: CellValue) => (blank(v) ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
	const d = rank(a) - rank(b);
	if (d) return d;
	if (typeof a === "number" && typeof b === "number") return a - b;
	return String(a).localeCompare(String(b), undefined, { sensitivity: "base" });
};
/** The other way round, as Sort Z to A lists them: (blank) still last. */
export const orderDown = (a: CellValue, b: CellValue): number => (blank(a) || blank(b) ? order(a, b) : order(b, a));

/** A row or column field, by its items' places in the pivot table's list of them. */
export interface LayoutField {
	/** The field's heading, shown over its column in the outline and tabular layouts. */
	name: string;
	/** What an item's cell shows, and the same as words, for its total's label. */
	label: (k: number) => CellValue;
	text: (k: number) => string;
	/** Whether each item has a subtotal, on its own line at the top of its group rather than under it. */
	subtotal: boolean;
	top: boolean;
	/** Whether an item is collapsed: one line for it, without those inside it. */
	closed?: (k: number) => boolean;
	/** A blank row after each item. */
	blank?: boolean;
	/** Its items' labels repeated on each line. */
	fill?: boolean;
	/** The place of an item among those beside it (its path, the item last), when it's not by its place in the list: a
	 *  field sorted by a value. */
	rank?: (path: number[]) => number;
}

/** The words Excel writes in its own language. */
export interface PivotWords {
	grand: string;
	row: string;
	col: string;
	values: string;
	/** Over the only value's cells in the classic layout. */
	single: string;
	/** Around an item in its total's label, and before a value's name in its grand total's. */
	total: [string, string];
	grandOf: [string, string];
}
export const WORDS: PivotWords = { grand: "Grand Total", row: "Row Labels", col: "Column Labels", values: "Values", single: "Total", total: ["", " Total"], grandOf: ["Total ", ""] };

export interface LayoutOptions {
	form: PivotForm;
	/** Column fields' names under one heading (compact), or each named over the columns. */
	colCompact: boolean;
	rows: LayoutField[];
	cols: LayoutField[];
	/** The items that come together in the data, outermost first, as places in each field's list. */
	rowLeaves: number[][];
	colLeaves: number[][];
	/** The values' names. */
	values: string[];
	/** The grand total row at the bottom, and the grand total column at the right. */
	grandRow: boolean;
	grandCol: boolean;
	/** The fields' headings show (Field Headers). */
	headers: boolean;
	/** Several values without a column field have a row over them that says "Values". */
	valuesRow: boolean;
	/** Excel's classic layout: the tabular one, but one value without a column field has its name over the row labels and "Total" over its cells. */
	classic?: boolean;
	words: PivotWords;
}

/** One row or column: the items it's for, and which value (`d`). */
export interface PivotLine { path: number[]; t: "data" | "default" | "grand" | "blank"; d: number }

/** A heading cell, counted from the pivot table's top left (1, 1). */
export interface LayoutCell {
	r: number;
	c: number;
	value: CellValue;
	/** The item it shows: on rows or columns, the field's level and the item's place. */
	item?: { axis: "row" | "col"; level: number; k: number };
	/** Which of Excel's own words it has. */
	word?: keyof PivotWords;
	/** The item's or value's name in it, for a total. */
	of?: string;
	/** How far in it's set, in the compact layout. */
	indent?: number;
}

export interface Layout {
	rows: PivotLine[];
	cols: PivotLine[];
	/** Heading rows over the values, and label columns beside them. */
	heads: number;
	labelCols: number;
	height: number;
	width: number;
	/** The location's firstHeaderRow. */
	firstHeaderRow: number;
	cells: LayoutCell[];
	/** The <rowItems> and <colItems> of its definition, as XML without the elements around them. */
	rowXml: string;
	colXml: string;
}

/** Paths in the order of their items, each once. */
function sortLeaves(leaves: number[][], fields: LayoutField[]): number[][] {
	const by = new Map(leaves.map((p) => [p.join(","), p]));
	const rank = (p: number[], L: number) => fields[L]!.rank?.(p.slice(0, L + 1)) ?? p[L]!;
	return [...by.values()].sort((a, b) => {
		for (let L = 0; L < fields.length; L++) if (a[L] !== b[L]) return rank(a, L) - rank(b, L);
		return 0;
	});
}

/** The lines of one axis without its grand total. `own`: an outer item has a line of its own over its group. */
function nest(fields: LayoutField[], leaves: number[][], own: boolean, rows: boolean): Omit<PivotLine, "d">[] {
	const out: Omit<PivotLine, "d">[] = [];
	const go = (part: number[][], level: number, path: number[]) => {
		const f = fields[level]!, last = level === fields.length - 1;
		for (let i = 0; i < part.length;) {
			const k = part[i]![level]!;
			let j = i;
			while (j < part.length && part[j]![level] === k) j++;
			const here = [...path, k];
			if (last || f.closed?.(k)) out.push({ path: here, t: "data" });
			else {
				if (own) out.push({ path: here, t: "data" });
				go(part.slice(i, j), level + 1, here);
				if (f.subtotal && !(own && f.top)) out.push({ path: here, t: "default" });
				if (rows && f.blank) out.push({ path: here, t: "blank" });
			}
			i = j;
		}
	};
	if (fields.length) go(sortLeaves(leaves, fields), 0, []);
	return out;
}

const xs = (ks: number[]) => ks.map((k) => (k ? `<x v="${k}"/>` : "<x/>")).join("");
/** Lines as Excel saves them, each without the items it shares with the line before (r says how many). */
function linesXml(lines: PivotLine[], many: boolean): string {
	let prev: number[] = [];
	return lines.map((line) => {
		const i = line.d ? ` i="${line.d}"` : "";
		if (line.t === "grand") return `<i t="grand"${i}><x/></i>`;
		const vec = line.t === "data" && many ? [...line.path, line.d] : line.path;
		let r = 0;
		while (r < vec.length - 1 && prev[r] === vec[r]) r++;
		prev = vec;
		const open = `<i${line.t === "data" ? "" : ` t="${line.t}"`}${r ? ` r="${r}"` : ""}${i}`;
		return vec.length ? `${open}>${xs(vec.slice(r))}</i>` : `${open}/>`;
	}).join("");
}

/** The pivot table laid out, or why it can't be as Excel would. */
export function layoutPivot(o: LayoutOptions): Layout | string {
	const compact = o.form === "compact", many = o.values.length > 1;
	const rows: PivotLine[] = nest(o.rows, o.rowLeaves, o.form !== "tabular", true).map((l) => ({ ...l, d: 0 }));
	if (o.grandRow) rows.push({ path: [], t: "grand", d: 0 });
	const partial = (ls: Omit<PivotLine, "d">[], n: number) => ls.some((l) => l.t === "data" && l.path.length < n && l.path.length > 0);
	// How Excel lays these out isn't known from a file it saved.
	if (o.rows.slice(0, -1).some((f, L) => o.rowLeaves.some((p) => f.closed?.(p[L]!)))) {
		if (o.form === "tabular") return "it has collapsed items in tabular form";
		if (o.rows.some((f) => f.blank)) return "it has collapsed items and blank rows after items";
	}
	const each = (l: Omit<PivotLine, "d">) => o.values.map((_, d) => ({ ...l, d }));
	const cols: PivotLine[] = o.cols.length ? nest(o.cols, o.colLeaves, false, false).flatMap(each) : each({ path: [], t: "data" });
	if (o.cols.length && o.grandCol) cols.push(...each({ path: [], t: "grand" }));
	if (many && o.cols.length && partial(cols, o.cols.length)) return "it has collapsed columns with several values";
	const valuesRow = many && !o.cols.length && o.valuesRow;
	if (o.classic && o.form !== "tabular") return "it has Excel's classic layout with fields in compact or outline form";
	const single = !!o.classic && !many && !o.cols.length;
	const heads = 1 + o.cols.length + (many && o.cols.length ? 1 : 0) + (valuesRow || single ? 1 : 0);
	const labelCols = compact ? 1 : o.rows.length;
	const cells: LayoutCell[] = [];

	if (!o.headers && (o.cols.length || valuesRow)) return "it hides its headers over columns";
	if (o.headers) {
		if (compact) cells.push({ r: heads, c: 1, value: o.words.row, word: "row" });
		else o.rows.forEach((f, L) => cells.push({ r: heads, c: 1 + L, value: f.name }));
	}
	const c0 = labelCols + 1;
	if (!o.cols.length) {
		if (valuesRow) cells.push({ r: 1, c: c0, value: o.words.values, word: "values" });
		if (single) cells.push({ r: 1, c: 1, value: o.values[0]! }, { r: heads, c: c0, value: o.words.single, word: "single" });
		else o.values.forEach((name, d) => cells.push({ r: heads, c: c0 + d, value: name }));
	} else {
		if (!many) cells.push({ r: 1, c: 1, value: o.values[0]! });
		if (o.colCompact) cells.push({ r: 1, c: c0, value: o.words.col, word: "col" });
		else {
			const over = [...o.cols.map((f) => f.name), ...(many ? [o.words.values] : [])];
			if (over.length > cols.length) return "its column fields' headings need more columns than it has";
			over.forEach((name, i) => cells.push({ r: 1, c: c0 + i, value: name, ...(many && i === over.length - 1 ? { word: "values" as const } : {}) }));
		}
		let prev: number[] = [];
		cols.forEach((line, j) => {
			const c = c0 + j, name = o.values[line.d]!;
			if (line.t === "grand") {
				cells.push(many ? { r: 2, c, value: `${o.words.grandOf[0]}${name}${o.words.grandOf[1]}`, word: "grandOf", of: name } : { r: 2, c, value: o.words.grand, word: "grand" });
			} else if (line.t === "default") {
				const L = line.path.length - 1, text = o.cols[L]!.text(line.path[L]!);
				cells.push(many ? { r: 2 + L, c, value: `${text} ${name}` } : { r: 2 + L, c, value: `${o.words.total[0]}${text}${o.words.total[1]}`, word: "total", of: text });
			} else {
				// An item's label over the first of its columns.
				if (line.d === 0) {
					const from = line.path.findIndex((k, L) => k !== prev[L]);
					for (let L = from < 0 ? line.path.length : from; L < line.path.length; L++) cells.push({ r: 2 + L, c, value: o.cols[L]!.label(line.path[L]!), item: { axis: "col", level: L, k: line.path[L]! } });
					prev = line.path;
				}
				if (many) cells.push({ r: heads, c, value: name });
			}
		});
	}
	let prev: number[] = [];
	rows.forEach((line, i) => {
		const r = heads + 1 + i, last = line.path.length - 1;
		const at = (L: number): LayoutCell => ({ r, c: compact ? 1 : 1 + L, value: o.rows[L]!.label(line.path[L]!), item: { axis: "row", level: L, k: line.path[L]! }, ...(compact ? { indent: L } : {}) });
		if (line.t === "grand") cells.push({ r, c: 1, value: o.words.grand, word: "grand", ...(compact ? { indent: 0 } : {}) });
		if (line.t === "grand" || line.t === "blank") return;
		if (!compact) for (let L = 0; L < last; L++) if (o.rows[L]!.fill || (o.form === "tabular" && line.t === "data" && line.path.slice(0, L + 1).some((k, x) => k !== prev[x]))) cells.push(at(L));
		if (line.t === "default") {
			const text = o.rows[last]!.text(line.path[last]!);
			cells.push({ r, c: compact ? 1 : 1 + last, value: `${o.words.total[0]}${text}${o.words.total[1]}`, word: "total", of: text, ...(compact ? { indent: last } : {}) });
			return;
		}
		cells.push(at(last));
		prev = line.path;
	});
	return { rows, cols, heads, labelCols, height: heads + rows.length, width: labelCols + cols.length, firstHeaderRow: single ? 2 : many && !o.cols.length && !valuesRow ? 0 : 1, cells, rowXml: linesXml(rows, false), colXml: linesXml(cols, many) };
}

/** Whether a pivot table's repeated labels would share a line with an inner item's subtotal, which Ingot hasn't seen Excel do. */
export function repeatsOverTotals(o: Pick<LayoutOptions, "form" | "rows">): boolean {
	return o.form !== "compact" && o.rows.some((f, L) => L > 0 && L < o.rows.length - 1 && f.subtotal && !(o.form === "outline" && f.top) && o.rows.slice(0, L).some((x) => x.fill));
}
