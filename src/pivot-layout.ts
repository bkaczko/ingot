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
	/** Their form there, when the row fields have forms of their own. */
	valuesForm?: PivotForm;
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
export function withEmpty(leaves: number[][], fields: Pick<LayoutField, "all" | "list">[]): number[][] {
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

/** The lines of one axis without its grand total. `owns`: an item of a level has a line of its own over its group. `count`
 *  values are listed at level `spot`, when they're on this axis. */
function nest(fields: LayoutField[], leaves: number[][], owns: (L: number) => boolean, rows: boolean, spot: number, count: number): PivotLine[] {
	const out: PivotLine[] = [];
	const depth = fields.length + (spot < 0 ? 0 : 1);
	const each = (line: Omit<PivotLine, "d">) => { for (let d = 0; d < count; d++) out.push({ ...line, d, at: line.t === "data" ? [...line.at, ...Array<number>(spot - line.at.length).fill(NO_ITEM), d] : line.at, v: true }); };
	const go = (part: number[][], path: number[], at: number[], d: number) => {
		const level = at.length, last = level === depth - 1, v = spot >= 0 && level > spot;
		const own = owns(level);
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
			if (rows && !last && f.blank && out.at(-1)?.t !== "blank") out.push({ ...here, t: "blank", d: 0 });
			i = j;
		}
	};
	if (!depth) return [{ path: [], t: "data", d: 0, at: [] }];
	go(sortLeaves(withEmpty(leaves, fields), fields), [], [], 0);
	// Excel leaves out a blank row when the next line has the same item again, in another group or for another value.
	const kept = out.filter((l, i) => l.t !== "blank" || out[i + 1]?.t !== "data" || out[i + 1]!.at[l.at.length - 1] !== l.at.at(-1));
	// The innermost field's own subtotals are at the end, each of its items over all the others, unless an item is
	// collapsed or the values are inside them all.
	const inmost = fields.at(-1);
	const closed = leaves.some((p) => fields.some((f, L) => L < fields.length - 1 && f.closed?.(p[L]!)));
	if (inmost?.fns && fields.length > 1 && !closed && spot !== fields.length) {
		const before = Array<number>(fields.length - 1 + (spot >= 0 && spot < fields.length ? 1 : 0)).fill(NO_ITEM);
		for (const k of [...new Set(leaves.map((p) => p.at(-1)!))].sort((a, b) => a - b)) for (const fn of inmost.fns) for (let d = 0; d < (spot < 0 ? 1 : count); d++) kept.push({ path: [], t: "default", d, at: [...before, k], fn, ...(spot < 0 ? {} : { v: true }) });
	}
	return kept;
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

/** Labels merged over their lines: each item over its own, and over the next group's when they're for the same item (`level`, `from`, `to`), and the totals' (`level` on). */
function spans(lines: PivotLine[], depth: number): { level: number; from: number; to: number; total?: boolean }[] {
	const out: ReturnType<typeof spans> = [];
	for (let x = 0; x < depth - 1; x++) for (let i = 0; i < lines.length;) {
		const has = (l: PivotLine | undefined) => !!l && l.t !== "grand" && l.at.length > (l.t === "data" ? x : x + 1);
		let j = i + 1;
		if (has(lines[i])) while (has(lines[j]) && lines[j]!.at[x] === lines[i]!.at[x]) j++;
		if (j - i > 1) out.push({ level: x, from: i, to: j - 1 });
		i = j;
	}
	// Totals, blank rows and collapsed items have nothing further in, so they take up its cells too.
	lines.forEach((l, i) => { if (l.t !== "data" || (l.at.length && l.at.length < depth)) out.push({ level: l.t === "grand" ? 0 : l.at.length - 1, from: i, to: i, total: true }); });
	return out;
}

/** The pivot table laid out, or why it can't be as Excel would. */
export function layoutPivot(o: LayoutOptions): Layout | string {
	const many = o.values.length > 1, onRows = many && !!o.valuesOnRows, onCols = many && !onRows;
	const along = onRows ? o.rows : o.cols, spot = Math.min(o.valuesAt ?? along.length, along.length);
	// Each level of the rows has its field's form, and the values' has its own.
	const forms = o.rows.map((f) => f.form ?? o.form);
	if (onRows) forms.splice(spot, 0, o.valuesForm ?? o.form);
	const flat = forms.every((f) => f === "tabular");
	// What follows is what Ingot has seen Excel lay out, and nothing beyond it.
	// An item's own subtotal by the value it's of: "East Average of Amt".
	const sources = o.values.map((v) => /^(?:Sum|Count|Average|Max|Min|Product|StdDevp?|Varp?) of (.+)$/.exec(v)?.[1]);
	if (many && along.some((f, L) => f.fns && L >= spot) && (onRows ? o.cols : o.rows).length) return "it has subtotals of its own inside its values";
	if (many && along.some((f) => f.fns) && sources.includes(undefined)) return "it has subtotals of its own and a value with its own name";
	const ofTotal = (line: PivotLine, text: string, by: boolean) => (line.fn ? `${text} ${SUBTOTALS[line.fn]!}${by ? ` of ${sources[line.d]!}` : ""}` : by ? `${text} ${o.values[line.d]!}` : null);
	// A subtotal listed under one of the values has only "Total" after its item.
	const under = (line: PivotLine) => many && line.at.length - 1 > spot && line.at[spot] !== NO_ITEM;
	if ([[o.rows, o.rowLeaves] as const, [o.cols, o.colLeaves] as const].some(([fields, leaves]) => fields.some((f) => f.all) && withEmpty(leaves, fields).length > 1e5)) return "it shows too many items with no data";
	const rows = nest(o.rows, o.rowLeaves, (x) => forms[x] !== "tabular", true, onRows ? spot : -1, o.values.length);
	const cols = nest(o.cols, o.colLeaves, () => false, false, onCols ? spot : -1, o.values.length);
	const grand = (v: boolean): PivotLine[] => (v ? o.values : [""]).map((_, d) => ({ path: [], t: "grand", d, at: [], ...(v ? { v } : {}) }));
	if (o.rows.length && o.grandRow) rows.push(...grand(onRows));
	if (o.cols.length && o.grandCol) cols.push(...grand(onCols));
	const valuesRow = onCols && !o.cols.length && o.valuesRow;
	// Without its headers, the row they'd be in goes, unless the only value's name is in it too.
	const gone = !o.headers && (o.cols.length ? many || !(o.rows.length || onRows) : valuesRow || onRows) ? 1 : 0;
	if (o.classic && o.form !== "tabular") return "it has Excel's classic layout with fields in compact or outline form";
	if (gone && o.classic) return "it has Excel's classic layout without its headers";
	if (gone && o.merge) return "it merges its labels and hides its headers";
	const single = !!o.classic && !many && !o.cols.length;
	const heads = 1 + o.cols.length + (onCols && o.cols.length ? 1 : 0) + (valuesRow || (single && (o.rows.length || onRows)) ? 1 : 0);
	// Each axis's levels: its fields' places among them, and null for the values'.
	const levels = (fields: LayoutField[], on: boolean): (number | null)[] => { const all: (number | null)[] = fields.map((_, L) => L); if (on) all.splice(spot, 0, null); return all; };
	const rowLevels = levels(o.rows, onRows), colLevels = levels(o.cols, onCols);
	// Without a row field, the only value's name is beside its cells, or the values' names are over them.
	// A field after a compact one shares its column, a step further in.
	const labelAt: number[] = [], steps: number[] = [];
	rowLevels.forEach((_, x) => { const joins = x > 0 && forms[x - 1] === "compact"; labelAt.push(x ? labelAt[x - 1]! + (joins ? 0 : 1) : 1); steps.push(joins ? steps[x - 1]! + 1 : 0); });
	const place = (x: number) => ({ c: labelAt[x]!, ...(forms[x] === "compact" || steps[x]! > 0 ? { indent: steps[x]! } : {}) });
	const labelCols = !rowLevels.length ? (o.classic || (o.cols.length && !many) ? 1 : 0) : labelAt.at(-1)!;
	const cells: LayoutCell[] = [];

	const valuesWord = { value: o.words.values, word: "values" as const };
	if (o.headers && rowLevels.length) {
		// One heading for each column of labels: its first field's name, but the first of them all is Excel's own words.
		labelAt.forEach((c, x) => { if (c !== labelAt[x - 1]) cells.push({ r: heads, c, ...(!x && o.colCompact && o.rows.length ? { value: o.words.row, word: "row" as const } : rowLevels[x] === null ? valuesWord : { value: o.rows[rowLevels[x]!]!.name }) }); });
	}
	const c0 = labelCols + 1;
	if (!o.cols.length) {
		if (valuesRow) cells.push({ r: 1, c: c0, ...valuesWord });
		if (single) cells.push({ r: 1, c: 1, value: o.values[0]! });
		if (single || (o.classic && onRows)) cells.push({ r: heads, c: c0, value: o.words.single, word: "single" });
		else if (!onRows) o.values.forEach((name, d) => cells.push({ r: heads, c: c0 + d, value: name }));
	} else {
		if (!many) cells.push({ r: rowLevels.length || o.classic ? 1 : heads + 1, c: 1, value: o.values[0]! });
		if (!o.headers) { /* Only the only value's name is left of them. */ }
		else if (o.colCompact) cells.push({ r: 1, c: c0, value: o.words.col, word: "col" });
		else {
			if (colLevels.length > cols.length && o.colLeaves.length) return "its column fields' headings need more columns than it has";
			colLevels.forEach((L, i) => cells.push({ r: 1, c: c0 + i, ...(L === null ? valuesWord : { value: o.cols[L]!.name }) }));
		}
		let prev: number[] = [];
		cols.forEach((line, j) => {
			const c = c0 + j, name = o.values[line.d]!;
			if (line.t === "grand") {
				cells.push(onCols ? { r: 2, c, value: `${o.words.grandOf[0]}${name}${o.words.grandOf[1]}`, word: "grandOf", of: name } : { r: 2, c, value: o.words.grand, word: "grand" });
			} else if (line.t === "default") {
				const L = line.path.length ? line.path.length - 1 : o.cols.length - 1, r = 1 + line.at.length, text = o.cols[L]!.text(line.path[L] ?? line.at.at(-1)!);
				// Labels that are repeated are over an inner item's subtotals too.
				if (line.path.length) for (let x = 0; x < line.at.length - 1; x++) { const M = colLevels[x]; if (typeof M === "number" && o.cols[M]!.fill) cells.push({ r: 2 + x, c, value: o.cols[M]!.label(line.at[x]!), item: { axis: "col", level: M, k: line.at[x]! } }); }
				cells.push((onCols && !under(line)) || line.fn ? { r, c, value: ofTotal(line, text, onCols && !under(line))! } : { r, c, value: `${o.words.total[0]}${text}${o.words.total[1]}`, word: "total", of: text });
			} else {
				// An item's (or a value's) label over the first of its columns.
				const from = line.at.findIndex((k, x) => k !== prev[x]);
				for (let x = 0; x < line.at.length; x++) {
					const L = colLevels[x], k = line.at[x]!;
					// …and over each of the rest when its field repeats its labels.
					if ((from < 0 || x < from) && !(typeof L === "number" && o.cols[L]!.fill)) continue;
					if (L === null) cells.push({ r: 2 + x, c, value: name });
					else if (L !== undefined && k !== NO_ITEM) cells.push({ r: 2 + x, c, value: o.cols[L]!.label(k), item: { axis: "col", level: L, k } });
				}
				prev = line.at;
			}
		});
	}
	// The classic layout has "Total" beside the values when there's no row field.
	if (o.classic && !rowLevels.length) cells.push({ r: heads + 1, c: 1, value: o.words.single, word: "single" });
	let prev: number[] = [];
	if (rowLevels.length) rows.forEach((line, i) => {
		const r = heads + 1 + i, last = line.at.length - 1;
		const put = (x: number) => {
			const L = rowLevels[x], k = line.at[x]!, where = { r, ...place(x) };
			if (L === null) cells.push({ ...where, value: o.values[k]! });
			else if (L !== undefined && k !== NO_ITEM) cells.push({ ...where, value: o.rows[L]!.label(k), item: { axis: "row", level: L, k } });
		};
		if (line.t === "grand") cells.push({ r, c: 1, ...(onRows ? { value: `${o.words.grandOf[0]}${o.values[line.d]!}${o.words.grandOf[1]}`, word: "grandOf" as const, of: o.values[line.d]! } : { value: o.words.grand, word: "grand" as const }), ...(forms[0] === "compact" ? { indent: 0 } : {}) });
		if (line.t === "grand" || line.t === "blank") return;
		// Of the labels that share a column, only the innermost is repeated.
		const fills = (x: number) => { const L = rowLevels[x]; return typeof L === "number" && !!o.rows[L]!.fill && !line.at.some((k, y) => y > x && k !== NO_ITEM && labelAt[y] === labelAt[x]); };
		for (let x = 0; x < last; x++) if (fills(x) || (forms[x] === "tabular" && line.t === "data" && line.at.slice(0, x + 1).some((k, y) => k !== prev[y]))) put(x);
		if (line.t === "default") {
			const L = line.path.length ? line.path.length - 1 : o.rows.length - 1, text = o.rows[L]!.text(line.path[L] ?? line.at.at(-1)!), where = { r, ...place(last) };
			cells.push((onRows && !under(line)) || line.fn ? { ...where, value: ofTotal(line, text, !!line.v && !under(line))! } : { ...where, value: `${o.words.total[0]}${text}${o.words.total[1]}`, word: "total", of: text });
			return;
		}
		put(last);
		prev = line.at;
	});
	const merges: Layout["merges"] = [];
	if (o.merge) {
		if (o.cols.length) for (const s of spans(cols, colLevels.length)) merges.push({ r1: 2 + s.level, r2: s.total ? heads : 2 + s.level, c1: c0 + s.from, c2: c0 + s.to });
		// In the other layouts an item's label has a line of its own, and Excel merges none.
		if (flat && rowLevels.length) for (const s of spans(rows, rowLevels.length)) merges.push({ r1: heads + 1 + s.from, r2: heads + 1 + s.to, c1: labelAt[s.level]!, c2: s.total ? labelCols : labelAt[s.level]! });
	}
	if (gone) {
		for (let i = cells.length; i--;) if (--cells[i]!.r < 1) cells.splice(i, 1);
		for (const m of merges) { m.r1--; m.r2--; }
	}
	return { merges: merges.filter((m) => m.r1 !== m.r2 || m.c1 !== m.c2), rows, cols, heads: heads - gone, labelCols, labelAt, height: heads - gone + rows.length, width: labelCols + (o.cols.length && !o.colLeaves.length ? Math.max(cols.length, o.colCompact ? 1 : colLevels.length) : cols.length), firstHeaderRow: gone ? 0 : single ? heads : onCols && !o.cols.length && !valuesRow ? 0 : 1, cells, rowXml: linesXml(rows), colXml: linesXml(cols) };
}
