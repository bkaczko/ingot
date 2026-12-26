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

/** The functions a field's own subtotals can have, by Excel's name for each, in the order it lists them, with its word for them. */
export const SUBTOTALS: Record<string, string> = { sum: "Sum", countA: "Count", avg: "Average", max: "Max", min: "Min", product: "Product", count: "Count", stdDev: "StdDev", stdDevP: "StdDevp", var: "Var", varP: "Varp" };
/** A field's own subtotals, as its attributes say, instead of the usual one. */
export const subtotalsOf = (attr: (name: string) => string | null): string[] => Object.keys(SUBTOTALS).filter((fn) => /^(1|true)$/.test(attr(`${fn}Subtotal`) ?? ""));

/** A row or column field, by its items' places in the pivot table's list of them. */
export interface LayoutField {
	/** The field's heading, shown over its column in the outline and tabular layouts. */
	name: string;
	/** What an item's cell shows, and the same as words, for its total's label. */
	label: (k: number) => CellValue;
	text: (k: number) => string;
	/** A row field's own layout, when they aren't all the pivot table's. */
	form?: PivotForm;
	/** Whether each item has a subtotal, on its own line at the top of its group rather than under it. */
	subtotal: boolean;
	top: boolean;
	/** Its own subtotals instead of the usual one: "avg", "max"… */
	fns?: string[];
	/** Its items that aren't filtered out; `all`: those with no data are shown too. */
	list?: number[];
	all?: boolean;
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
	/** The headings are Excel's own words (Row Labels, Column Labels) rather than the fields' names: so when any field of
	 *  the table is compact, on its rows or columns or not, whatever the others are. */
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
	/** Several values are listed along the rows rather than the columns. */
	valuesOnRows?: boolean;
	/** Their place among that axis's fields, when they aren't inside them all. */
	valuesAt?: number;
	/** Excel's classic layout: the tabular one, but one value without a column field has its name over the row labels and "Total" over its cells. */
	classic?: boolean;
	/** Its labels are merged over what they're for, and centred. */
	merge?: boolean;
	words: PivotWords;
}

/** What a collapsed item's line has for each field inside it, when its last entry says which value it is. */
export const NO_ITEM = 1048832;
/** The first `r` entries of a line, those it shares with the one before it (`prev`), as `r="…"` says. */
export const carried = (prev: number[], r: number): number[] => Array.from({ length: r }, (_, k) => prev[k] ?? NO_ITEM);

/** One row or column: the items it's for, and which value (`d`). `at` is all of it as Excel saves it: its items, and the
 *  value's place among them when the values are on its axis (`v`: it's for one of them, not a heading over them). `fn`: the
 *  function of a field's own subtotal. */
export interface PivotLine { path: number[]; t: "data" | "default" | "grand" | "blank"; d: number; at: number[]; v?: boolean; fn?: string }
/** What tells a line from the others. */
export const lineText = (l: PivotLine): string => `${l.fn ?? l.t}:${l.d}:${l.at.join(",")}`;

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
	/** The column each level of the rows has its labels in. */
	labelAt: number[];
	height: number;
	width: number;
	/** The location's firstHeaderRow. */
	firstHeaderRow: number;
	cells: LayoutCell[];
	/** The cells that are merged, when its labels are. */
	merges: { r1: number; c1: number; r2: number; c2: number }[];
	/** The <rowItems> and <colItems> of its definition, as XML without the elements around them. */
	rowXml: string;
	colXml: string;
}

/** The paths with those for items that have no data: a field that shows them lists all its items in each group, and an
 *  item with no data has every item inside it. */
export function withEmpty(leaves: number[][], fields: LayoutField[]): number[][] {
	if (!fields.some((f) => f.all)) return leaves;
	const out: number[][] = [];
	const go = (part: number[][], path: number[]) => {
		const L = path.length, f = fields[L];
		if (!f) { out.push(path); return; }
		const by = new Map<number, number[][]>();
		for (const p of part) (by.get(p[L]!) ?? by.set(p[L]!, []).get(p[L]!)!).push(p);
		if (f.all || !part.length) for (const k of f.list ?? []) if (!by.has(k)) by.set(k, []);
		for (const [k, inside] of by) { if (out.length > 1e5) return; go(inside, [...path, k]); }
	};
	go(leaves, []);
	return out;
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

/** The lines of one axis without its grand total. `own`: an item of a level has a line of its own over its group. `count`
 *  values are listed at level `spot`, when they're on this axis. */
function nest(fields: LayoutField[], leaves: number[][], owns: (L: number) => boolean, rows: boolean, spot: number, count: number): PivotLine[] {
	const out: PivotLine[] = [];
	const depth = fields.length + (spot < 0 ? 0 : 1);
	const each = (line: Omit<PivotLine, "d">) => { for (let d = 0; d < count; d++) out.push({ ...line, d, at: line.t === "data" ? [...line.at, ...Array<number>(depth - 1 - line.at.length).fill(NO_ITEM), d] : line.at, v: true }); };
	const go = (part: number[][], path: number[], at: number[], d: number) => {
		const level = at.length, last = level === depth - 1, v = spot >= 0 && level > spot;
		const own = owns(path.length);
		if (level === spot) {
			for (let k = 0; k < count; k++) {
				const line: PivotLine = { path, t: "data", d: k, at: [...at, k], v: true };
				if (last || own) out.push(line);
				if (!last) go(part, path, line.at, k);
			}
			return;
		}
		const L = path.length, f = fields[L]!, inside = L < fields.length - 1, under = spot > level;
		for (let i = 0; i < part.length;) {
			const k = part[i]![L]!;
			let j = i;
			while (j < part.length && part[j]![L] === k) j++;
			const here = { path: [...path, k], d, at: [...at, k], ...(v ? { v } : {}) };
			if (last || (inside && f.closed?.(k))) {
				if (!under || own) out.push({ ...here, t: "data" });
				if (under) each({ ...here, t: "data" });
			} else {
				if (own) out.push({ ...here, t: "data" });
				go(part.slice(i, j), here.path, here.at, d);
				// Each value's own subtotal goes under the group, wherever a single one would.
				if (inside && f.subtotal && !(own && f.top && !under)) for (const fn of f.fns ?? [undefined]) { const total = { ...here, t: "default" as const, ...(fn ? { fn } : {}) }; if (under) each(total); else out.push(total); }
			}
			// One blank row where an inner item's is right above it.
			if (rows && !last && f.blank && out.at(-1)?.t !== "blank") out.push({ ...here, t: "blank" });
			i = j;
		}
	};
	if (depth) go(sortLeaves(withEmpty(leaves, fields), fields), [], [], 0);
	else out.push({ path: [], t: "data", d: 0, at: [] });
	return out;
}

const xs = (ks: number[]) => ks.map((k) => (k ? `<x v="${k}"/>` : "<x/>")).join("");
/** Lines as Excel saves them, each without the items it shares with the line before (r says how many). */
function linesXml(lines: PivotLine[]): string {
	let prev: number[] = [];
	return lines.map((line) => {
		const i = line.d ? ` i="${line.d}"` : "";
		if (line.t === "grand") return `<i t="grand"${i}><x/></i>`;
		let r = 0;
		while (r < line.at.length - 1 && (prev[r] ?? (prev.length ? NO_ITEM : -1)) === line.at[r]) r++;
		prev = line.at;
		const open = `<i${line.t === "data" ? "" : ` t="${line.fn ?? line.t}"`}${r ? ` r="${r}"` : ""}${i}`;
		return line.at.length ? `${open}>${xs(line.at.slice(r))}</i>` : `${open}/>`;
	}).join("");
}

/** Labels merged over their lines: each item over its own (`level`, `from`, `to`), and the totals' (`level` on). */
function spans(lines: PivotLine[], depth: number): { level: number; from: number; to: number; total?: boolean }[] {
	const out: ReturnType<typeof spans> = [];
	for (let x = 0; x < depth - 1; x++) for (let i = 0; i < lines.length;) {
		const has = (l: PivotLine | undefined) => !!l && l.t !== "grand" && l.at.length > (l.t === "default" ? x + 1 : x);
		let j = i + 1;
		if (has(lines[i])) while (has(lines[j]) && lines[j]!.at.slice(0, x + 1).join() === lines[i]!.at.slice(0, x + 1).join()) j++;
		if (j - i > 1) out.push({ level: x, from: i, to: j - 1 });
		i = j;
	}
	lines.forEach((l, i) => { if (l.t === "grand" || l.t === "default") out.push({ level: l.t === "grand" ? 0 : l.at.length - 1, from: i, to: i, total: true }); });
	return out;
}

/** The pivot table laid out, or why it can't be as Excel would. */
export function layoutPivot(o: LayoutOptions): Layout | string {
	const compact = o.form === "compact", many = o.values.length > 1, onRows = many && !!o.valuesOnRows, onCols = many && !onRows;
	const along = onRows ? o.rows : o.cols, spot = Math.min(o.valuesAt ?? along.length, along.length);
	const forms = o.rows.map((f) => f.form ?? o.form), mixed = new Set(forms).size > 1;
	// What Ingot has seen Excel lay out, and nothing beyond it.
	if (mixed && (onRows || o.classic || o.rows.some((f) => f.blank || f.fill))) return "its fields have layouts of their own";
	if (many && spot < along.length) {
		if (along.some((f) => f.blank)) return "its values are before a field with blank rows";
		if (along.some((f, L) => L >= spot && L < along.length - 1 && f.subtotal)) return "its values are before a field with subtotals";
		if (along.some((f, L) => L < along.length - 1 && (onRows ? o.rowLeaves : o.colLeaves).some((p) => f.closed?.(p[L]!)))) return "its values are before a field and items are collapsed";
	}
	if (o.form === "outline" && onRows && o.rows.some((f) => f.fill)) return "it repeats labels over values in rows";
	if (o.rows.some((f, L) => f.fns && o.rowLeaves.some((p) => f.closed?.(p[L]!))) || o.cols.some((f, L) => f.fns && o.colLeaves.some((p) => f.closed?.(p[L]!)))) return "it has subtotals of its own and collapsed items";
	// An item's own subtotal by the value it's of: "East Average of Amt".
	const sources = o.values.map((v) => /^(?:Sum|Count|Average|Max|Min|Product|StdDevp?|Varp?) of (.+)$/.exec(v)?.[1]);
	if (many && (onRows ? o.rows : o.cols).some((f, L, all) => f.fns && L < all.length - 1) && sources.includes(undefined)) return "it has subtotals of its own and a value with its own name";
	const ofTotal = (line: PivotLine, text: string, by: boolean) => (line.fn ? `${text} ${SUBTOTALS[line.fn]!}${by ? ` of ${sources[line.d]!}` : ""}` : by ? `${text} ${o.values[line.d]!}` : null);
	if ([[o.rows, o.rowLeaves] as const, [o.cols, o.colLeaves] as const].some(([fields, leaves]) => fields.some((f) => f.all) && withEmpty(leaves, fields).length > 1e5)) return "it shows too many items with no data";
	const rows = nest(o.rows, o.rowLeaves, (L) => (forms[L] ?? o.form) !== "tabular", true, onRows ? spot : -1, o.values.length);
	const cols = nest(o.cols, o.colLeaves, () => false, false, onCols ? spot : -1, o.values.length);
	const grand = (v: boolean): PivotLine[] => (v ? o.values : [""]).map((_, d) => ({ path: [], t: "grand", d, at: [], ...(v ? { v } : {}) }));
	if (o.rows.length && o.grandRow) rows.push(...grand(onRows));
	if (o.cols.length && o.grandCol) cols.push(...grand(onCols));
	const valuesRow = onCols && !o.cols.length && o.valuesRow;
	if (o.classic && o.form !== "tabular") return "it has Excel's classic layout with fields in compact or outline form";
	if (!o.rows.length && !onRows && o.classic) return "it has Excel's classic layout without a row field";
	if (o.merge && (mixed || o.classic || [...o.rows, ...o.cols].some((f) => f.blank || f.fill) || o.rows.some((f, L) => o.rowLeaves.some((p) => f.closed?.(p[L]!))) || o.cols.some((f, L) => o.colLeaves.some((p) => f.closed?.(p[L]!))))) return "it merges its labels, with blank rows, repeated labels or collapsed items";
	const single = !!o.classic && !many && !o.cols.length;
	const heads = 1 + o.cols.length + (onCols && o.cols.length ? 1 : 0) + (valuesRow || single ? 1 : 0);
	// Each axis's levels: its fields' places among them, and null for the values'.
	const levels = (fields: LayoutField[], on: boolean): (number | null)[] => { const all: (number | null)[] = fields.map((_, L) => L); if (on) all.splice(spot, 0, null); return all; };
	const rowLevels = levels(o.rows, onRows), colLevels = levels(o.cols, onCols);
	// Without a row field, the only value's name is beside its cells, or the values' names are over them.
	// A field after a compact one shares its column, a step further in.
	const labelAt: number[] = [], steps: number[] = [];
	rowLevels.forEach((_, x) => { const joins = x > 0 && (mixed ? forms[x - 1] === "compact" : compact); labelAt.push(x ? labelAt[x - 1]! + (joins ? 0 : 1) : 1); steps.push(joins ? steps[x - 1]! + 1 : 0); });
	const place = (x: number) => ({ c: labelAt[x]!, ...((mixed ? forms[x] === "compact" || steps[x]! > 0 : compact) ? { indent: steps[x]! } : {}) });
	const labelCols = !rowLevels.length ? (o.cols.length && !many ? 1 : 0) : labelAt.at(-1)!;
	const cells: LayoutCell[] = [];

	if (!o.headers && (o.cols.length || valuesRow || onRows || !rowLevels.length)) return "it hides its headers over columns";
	const valuesWord = { value: o.words.values, word: "values" as const };
	if (o.headers && rowLevels.length) {
		if (compact && !mixed) cells.push({ r: heads, c: 1, ...(o.rows.length ? { value: o.words.row, word: "row" as const } : valuesWord) });
		else if (mixed) labelAt.forEach((c, x) => { if (c !== labelAt[x - 1]) cells.push({ r: heads, c, ...(x ? { value: o.rows[x]!.name } : { value: o.words.row, word: "row" as const }) }); });
		else rowLevels.forEach((L, i) => cells.push({ r: heads, c: 1 + i, ...(!i && o.colCompact ? { value: o.words.row, word: "row" as const } : L === null ? valuesWord : { value: o.rows[L]!.name }) }));
	}
	const c0 = labelCols + 1;
	if (!o.cols.length) {
		if (valuesRow) cells.push({ r: 1, c: c0, ...valuesWord });
		if (single) cells.push({ r: 1, c: 1, value: o.values[0]! });
		if (single || (o.classic && onRows)) cells.push({ r: heads, c: c0, value: o.words.single, word: "single" });
		else if (!onRows) o.values.forEach((name, d) => cells.push({ r: heads, c: c0 + d, value: name }));
	} else {
		if (!many) cells.push({ r: rowLevels.length ? 1 : heads + 1, c: 1, value: o.values[0]! });
		if (o.colCompact) cells.push({ r: 1, c: c0, value: o.words.col, word: "col" });
		else {
			if (colLevels.length > cols.length) return "its column fields' headings need more columns than it has";
			colLevels.forEach((L, i) => cells.push({ r: 1, c: c0 + i, ...(L === null ? valuesWord : { value: o.cols[L]!.name }) }));
		}
		let prev: number[] = [];
		cols.forEach((line, j) => {
			const c = c0 + j, name = o.values[line.d]!;
			if (line.t === "grand") {
				cells.push(onCols ? { r: 2, c, value: `${o.words.grandOf[0]}${name}${o.words.grandOf[1]}`, word: "grandOf", of: name } : { r: 2, c, value: o.words.grand, word: "grand" });
			} else if (line.t === "default") {
				const L = line.path.length - 1, r = 1 + line.at.length, text = o.cols[L]!.text(line.path[L]!);
				cells.push(onCols || line.fn ? { r, c, value: ofTotal(line, text, onCols)! } : { r, c, value: `${o.words.total[0]}${text}${o.words.total[1]}`, word: "total", of: text });
			} else {
				// An item's (or a value's) label over the first of its columns.
				const from = line.at.findIndex((k, x) => k !== prev[x]);
				for (let x = from < 0 ? line.at.length : from; x < line.at.length; x++) {
					const L = colLevels[x], k = line.at[x]!;
					if (L === null) cells.push({ r: 2 + x, c, value: name });
					else if (L !== undefined && k !== NO_ITEM) cells.push({ r: 2 + x, c, value: o.cols[L]!.label(k), item: { axis: "col", level: L, k } });
				}
				prev = line.at;
			}
		});
	}
	let prev: number[] = [];
	if (rowLevels.length) rows.forEach((line, i) => {
		const r = heads + 1 + i, last = line.at.length - 1;
		const put = (x: number) => {
			const L = rowLevels[x], k = line.at[x]!, where = { r, ...place(x) };
			if (L === null) cells.push({ ...where, value: o.values[k]! });
			else if (L !== undefined && k !== NO_ITEM) cells.push({ ...where, value: o.rows[L]!.label(k), item: { axis: "row", level: L, k } });
		};
		if (line.t === "grand") cells.push({ r, c: 1, ...(onRows ? { value: `${o.words.grandOf[0]}${o.values[line.d]!}${o.words.grandOf[1]}`, word: "grandOf" as const, of: o.values[line.d]! } : { value: o.words.grand, word: "grand" as const }), ...(compact ? { indent: 0 } : {}) });
		if (line.t === "grand" || line.t === "blank") return;
		const fills = (L: number | null | undefined) => typeof L === "number" && !!o.rows[L]!.fill;
		if (!compact || mixed) for (let x = 0; x < last; x++) if (fills(rowLevels[x]) || ((mixed ? forms[x] : o.form) === "tabular" && line.t === "data" && line.at.slice(0, x + 1).some((k, y) => k !== prev[y]))) put(x);
		if (line.t === "default") {
			const L = line.path.length - 1, text = o.rows[L]!.text(line.path[L]!), where = { r, ...place(last) };
			cells.push(onRows || line.fn ? { ...where, value: ofTotal(line, text, !!line.v)! } : { ...where, value: `${o.words.total[0]}${text}${o.words.total[1]}`, word: "total", of: text });
			return;
		}
		put(last);
		prev = line.at;
	});
	const merges: Layout["merges"] = [];
	if (o.merge) {
		if (o.cols.length) for (const s of spans(cols, colLevels.length)) merges.push({ r1: 2 + s.level, r2: s.total ? heads : 2 + s.level, c1: c0 + s.from, c2: c0 + s.to });
		// In the other layouts an item's label has a line of its own, and Excel merges none.
		if (o.form === "tabular" && rowLevels.length) for (const s of spans(rows, rowLevels.length)) merges.push({ r1: heads + 1 + s.from, r2: heads + 1 + s.to, c1: 1 + s.level, c2: s.total ? labelCols : 1 + s.level });
	}
	return { merges: merges.filter((m) => m.r1 !== m.r2 || m.c1 !== m.c2), rows, cols, heads, labelCols, labelAt, height: heads + rows.length, width: labelCols + cols.length, firstHeaderRow: single ? 2 : onCols && !o.cols.length && !valuesRow ? 0 : 1, cells, rowXml: linesXml(rows), colXml: linesXml(cols) };
}

/** Whether a pivot table's repeated labels would share a line with an inner item's subtotal, which Ingot hasn't seen Excel do. */
export function repeatsOverTotals(o: Pick<LayoutOptions, "form" | "rows">): boolean {
	return (o.form === "outline" || (o.form === "tabular" && o.rows.some((f) => f.blank))) && o.rows.some((f, L) => L > 0 && L < o.rows.length - 1 && f.subtotal && !(o.form === "outline" && f.top) && o.rows.slice(0, L).some((x) => x.fill));
}
