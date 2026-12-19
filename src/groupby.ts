// GROUPBY and PIVOTBY, which IronCalc doesn't have: worked out here from their arguments' values, as Excel describes
// them. A result that differs from what Excel saved is never trusted (see Calculator), so a case worked out differently
// keeps Excel's values.
import type { CellValue } from "./xlsx";

type V = CellValue;
type Grid = V[][];

/** The functions GROUPBY and PIVOTBY take by name (Excel stores them as "_xleta.SUM"). */
export const GROUP_FUNCTIONS = ["SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "MEDIAN", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "ARRAYTOTEXT", "CONCAT", "PERCENTOF", "MODE.SNGL"];

const isError = (v: V) => typeof v === "string" && /^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)$/.test(v);

/** The name of a function given by name, without Excel's prefixes; null for anything else (a LAMBDA). */
export function groupFunction(arg: string): string | null {
	const name = arg.trim().replace(/^(?:_xleta\.)?(?:_xlfn\.)?/i, "").toUpperCase();
	return GROUP_FUNCTIONS.includes(name) ? name : null;
}

/** One function over a group's values; `all` is the whole column, for PERCENTOF. */
export function aggregate(fn: string, values: V[], all: V[] = values): V {
	for (const v of values) if (isError(v)) return v;
	const nums = values.filter((v): v is number => typeof v === "number");
	const sum = (xs: number[]) => xs.reduce((a, b) => a + b, 0);
	const mean = (xs: number[]) => sum(xs) / xs.length;
	const sq = (xs: number[]) => { const m = mean(xs); return sum(xs.map((x) => (x - m) ** 2)); };
	switch (fn) {
		case "SUM": return sum(nums);
		case "AVERAGE": return nums.length ? mean(nums) : "#DIV/0!";
		case "COUNT": return nums.length;
		case "COUNTA": return values.filter((v) => v !== null && v !== "").length;
		case "MAX": return nums.length ? nums.reduce((a, b) => Math.max(a, b)) : 0;
		case "MIN": return nums.length ? nums.reduce((a, b) => Math.min(a, b)) : 0;
		case "PRODUCT": return nums.length ? nums.reduce((a, b) => a * b, 1) : 0;
		case "MEDIAN": {
			if (!nums.length) return "#NUM!";
			const s = [...nums].sort((a, b) => a - b), m = s.length >> 1;
			return s.length % 2 ? s[m]! : (s[m - 1]! + s[m]!) / 2;
		}
		case "STDEV.S": return nums.length > 1 ? Math.sqrt(sq(nums) / (nums.length - 1)) : "#DIV/0!";
		case "STDEV.P": return nums.length ? Math.sqrt(sq(nums) / nums.length) : "#DIV/0!";
		case "VAR.S": return nums.length > 1 ? sq(nums) / (nums.length - 1) : "#DIV/0!";
		case "VAR.P": return nums.length ? sq(nums) / nums.length : "#DIV/0!";
		case "ARRAYTOTEXT": return values.filter((v) => v !== null).map((v) => (typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v))).join(", ");
		case "CONCAT": return values.filter((v) => v !== null).map((v) => (typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v))).join("");
		case "PERCENTOF": {
			const whole = sum(all.filter((v): v is number => typeof v === "number"));
			return whole ? sum(nums) / whole : "#DIV/0!";
		}
		case "MODE.SNGL": {
			// The most frequent; of equals, the one first in the data, as Excel.
			const counts = new Map<number, number>();
			for (const x of nums) counts.set(x, (counts.get(x) ?? 0) + 1);
			const most = [...counts.values()].reduce((a, b) => Math.max(a, b), 1);
			return most > 1 ? nums.find((x) => counts.get(x) === most)! : "#N/A";
		}
		default: return "#VALUE!";
	}
}

/** Excel's sort order: numbers, then text (ignoring case), then FALSE and TRUE; blanks last. */
export function compareValues(a: V, b: V): number {
	const rank = (v: V) => (v === null || v === "" ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
	const ra = rank(a), rb = rank(b);
	if (ra !== rb) return ra - rb;
	if (typeof a === "number" && typeof b === "number") return a - b;
	if (typeof a === "string" && typeof b === "string") return a.localeCompare(b, undefined, { sensitivity: "base" });
	if (typeof a === "boolean" && typeof b === "boolean") return Number(a) - Number(b);
	return 0;
}

/** A value as a grouping key: groups match as compareValues does (text ignoring case, a blank as empty text). */
function keyOf(v: V): string {
	if (v === null || v === "") return "b";
	if (typeof v === "number") return `n${v}`;
	if (typeof v === "boolean") return v ? "t" : "f";
	return `s${v.toLocaleLowerCase()}`;
}

/** Whether a field's first row holds headings: Excel's guess when not told, from the values' first two rows. */
function guessHeaders(values: Grid): boolean {
	return typeof values[0]?.[0] === "string" && typeof values[1]?.[0] === "number";
}

/** A node of the row (or column) hierarchy: its key at its level, the data rows under it, and its children. */
interface Node {
	key: V;
	rows: number[];
	children: Node[];
}

function tree(fields: Grid, rows: number[], level: number, depth: number): Node[] {
	const out: Node[] = [];
	const at = new Map<string, Node>();
	for (const r of rows) {
		const key = fields[r]![level] ?? null;
		const k = keyOf(key);
		let n = at.get(k);
		if (!n) {
			out.push((n = { key, rows: [], children: [] }));
			at.set(k, n);
		}
		n.rows.push(r);
	}
	if (level + 1 < depth) for (const n of out) n.children = tree(fields, n.rows, level + 1, depth);
	return out;
}

function sortTree(nodes: Node[], descending: boolean[], by?: (n: Node) => V, byDesc = false, level = 0): void {
	nodes.sort((a, b) => {
		// Sorted by a value column, each level goes by its groups' totals.
		if (by) return compareValues(by(a), by(b)) * (byDesc ? -1 : 1);
		return compareValues(a.key, b.key) * (descending[level] ? -1 : 1);
	});
	for (const n of nodes) sortTree(n.children, descending, by, byDesc, level + 1);
}

/** Each different combination of the fields' values, with its rows, in the order first met. */
function combos(fields: Grid, rows: number[]): Node[] {
	const out: Node[] = [];
	const at = new Map<string, Node>();
	for (const r of rows) {
		const k = fields[r]!.map(keyOf).join("\u0000");
		const n = at.get(k);
		if (n) n.rows.push(r);
		else {
			const made: Node = { key: null, rows: [r], children: [] };
			out.push(made);
			at.set(k, made);
		}
	}
	return out;
}

function compareRows(a: V[], b: V[], descending: boolean[]): number {
	for (let i = 0; i < Math.max(a.length, b.length); i++) {
		const d = compareValues(a[i] ?? null, b[i] ?? null);
		if (d) return descending[i] ? -d : d;
	}
	return 0;
}

/** The arguments GROUPBY takes after its first three, as numbers or arrays (undefined when left out). */
export interface GroupOptions {
	headers?: number;
	totalDepth?: number;
	sort?: number[];
	filter?: V[];
	relationship?: number;
}

/** Splits a field's grid into its headings row (if any) and its data rows. */
function headed(grid: Grid, has: boolean): { head: V[] | null; rows: Grid } {
	return has ? { head: grid[0] ?? [], rows: grid.slice(1) } : { head: null, rows: grid };
}

function totalsOf(depth: number | undefined, relationship: number): { depth: number; top: boolean } {
	// Left out, it's a grand total only, as Excel does (checked in Excel for the web).
	const d = depth ?? 1;
	return { depth: relationship === 1 ? Math.min(Math.abs(d), 1) : Math.abs(d), top: d < 0 };
}

/** GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order], [filter_array], [field_relationship]). */
export function groupBy(rowFields: Grid, values: Grid, fn: string, o: GroupOptions = {}): Grid | string {
	if (!rowFields.length || rowFields.length !== values.length) return "#VALUE!";
	const auto = o.headers === undefined;
	const hasHead = auto ? guessHeaders(values) : o.headers === 1 || o.headers === 3;
	const levels = rowFields[0]!.length, cols = values[0]!.length;
	// Headings Excel finds by itself are left out of the result (checked in Excel for the web).
	const showHead = !auto && (o.headers === 2 || o.headers === 3);
	const rf = headed(rowFields, hasHead), vf = headed(values, hasHead);
	const relationship = o.relationship ?? 0;
	let rows = rf.rows.map((_, i) => i);
	if (o.filter) {
		const f = hasHead && o.filter.length === rowFields.length ? o.filter.slice(1) : o.filter;
		rows = rows.filter((i) => f[i] === true || (typeof f[i] === "number" && f[i] !== 0));
	}
	if (!rows.length) return "#CALC!";
	const column = (c: number, rs: number[]) => rs.map((r) => vf.rows[r]![c] ?? null);
	// Each column's values over every row kept, read once (PERCENTOF compares each group with them).
	const whole = Array.from({ length: cols }, (_, c) => column(c, rows));
	const agg = (rs: number[]) => Array.from({ length: cols }, (_, c) => aggregate(fn, column(c, rs), whole[c]));
	// As a table (field_relationship 1), each different combination of the row fields is one row, without subtotals.
	const flat = relationship === 1 && levels > 1;
	const nodes = flat ? combos(rf.rows, rows) : tree(rf.rows, rows, 0, levels);
	// Sorting: each level by its own key, ascending, unless sort_order says otherwise.
	const desc = Array.from({ length: levels }, () => false);
	let by: ((n: Node) => V) | undefined, byDesc = false;
	for (const s of o.sort ?? []) {
		const k = Math.abs(s) - 1;
		if (k < levels) desc[k] = s < 0;
		else if (k < levels + cols) {
			// Each group's totals worked out once, not on every comparison.
			const seen = new Map<Node, V[]>();
			const col = k - levels;
			by = (n) => {
				let t = seen.get(n);
				if (!t) seen.set(n, (t = agg(n.rows)));
				return t[col]!;
			};
			byDesc = s < 0;
		}
	}
	if (flat) nodes.sort((a, b) => (by ? compareValues(by(a), by(b)) * (byDesc ? -1 : 1) : compareRows(rf.rows[a.rows[0]!]!, rf.rows[b.rows[0]!]!, desc)));
	else sortTree(nodes, desc, by, byDesc);
	const totals = totalsOf(o.totalDepth, relationship);
	const out: Grid = [];
	if (flat) for (const n of nodes) out.push([...rf.rows[n.rows[0]!]!, ...agg(n.rows)]);
	else {
		// A group's subtotal row has its keys so far, blanks for the levels below, and its totals.
		const walk = (ns: Node[], level: number, prefix: V[]) => {
			for (const n of ns) {
				const keys = [...prefix, n.key];
				const subtotal = level < levels - 1 && totals.depth > level + 1;
				const row = (): V[] => [...keys, ...Array<V>(levels - keys.length).fill(null), ...agg(n.rows)];
				if (subtotal && totals.top) out.push(row());
				if (level === levels - 1) out.push([...keys, ...agg(n.rows)]);
				else walk(n.children, level + 1, keys);
				if (subtotal && !totals.top) out.push(row());
			}
		};
		walk(nodes, 0, []);
	}
	if (totals.depth >= 1) {
		const total = ["Total", ...Array<V>(levels - 1).fill(null), ...agg(rows)];
		if (totals.top) out.unshift(total);
		else out.push(total);
	}
	if (showHead) {
		const head = hasHead ? [...rf.head!, ...vf.head!] : [...Array.from({ length: levels }, (_, i) => `Row Field ${i + 1}`), ...Array.from({ length: cols }, (_, i) => `Value ${i + 1}`)];
		out.unshift(head);
	}
	return out;
}

/** PIVOTBY's arguments after its first four. */
export interface PivotOptions {
	headers?: number;
	rowTotalDepth?: number;
	rowSort?: number[];
	colTotalDepth?: number;
	colSort?: number[];
	filter?: V[];
}

/**
 * PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth], [row_sort_order],
 * [col_total_depth], [col_sort_order], [filter_array]), with one level of row and column fields.
 */
export function pivotBy(rowFields: Grid, colFields: Grid, values: Grid, fn: string, o: PivotOptions = {}): Grid | string {
	if (!rowFields.length || rowFields.length !== values.length || colFields.length !== values.length) return "#VALUE!";
	if (rowFields[0]!.length !== 1 || colFields[0]!.length !== 1 || values[0]!.length !== 1) return "#VALUE!"; // not worked out here
	const auto = o.headers === undefined;
	const hasHead = auto ? guessHeaders(values) : o.headers === 1 || o.headers === 3;
	const showHead = !auto && (o.headers === 2 || o.headers === 3);
	const rf = headed(rowFields, hasHead), cf = headed(colFields, hasHead), vf = headed(values, hasHead);
	let rows = rf.rows.map((_, i) => i);
	if (o.filter) {
		const f = hasHead && o.filter.length === rowFields.length ? o.filter.slice(1) : o.filter;
		rows = rows.filter((i) => f[i] === true || (typeof f[i] === "number" && f[i] !== 0));
	}
	if (!rows.length) return "#CALC!";
	const vals = (rs: number[]) => rs.map((r) => vf.rows[r]![0] ?? null);
	const all = vals(rows);
	const agg = (rs: number[]) => (rs.length ? aggregate(fn, vals(rs), all) : null);
	const rnodes = tree(rf.rows, rows, 0, 1), cnodes = tree(cf.rows, rows, 0, 1);
	const order = (nodes: Node[], sort: number[] | undefined, other: (n: Node) => V) => {
		const s = sort?.[0];
		const byValue = !!s && Math.abs(s) > 1;
		const value = new Map<Node, V>(byValue ? nodes.map((n) => [n, other(n)]) : []);
		nodes.sort((a, b) => (byValue ? compareValues(value.get(a)!, value.get(b)!) : compareValues(a.key, b.key)) * (s !== undefined && s < 0 ? -1 : 1));
	};
	order(rnodes, o.rowSort, (n) => agg(n.rows));
	order(cnodes, o.colSort, (n) => agg(n.rows));
	const rTotal = totalsOf(o.rowTotalDepth, 0), cTotal = totalsOf(o.colTotalDepth, 0);
	const colKeys: (Node | "total")[] = [...cnodes];
	if (cTotal.depth >= 1) {
		if (cTotal.top) colKeys.unshift("total");
		else colKeys.push("total");
	}
	const members = new Map<Node, Set<number>>(cnodes.map((c) => [c, new Set(c.rows)]));
	const inCol = (c: Node | "total", rs: number[]) => (c === "total" ? rs : rs.filter((r) => members.get(c)!.has(r)));
	const out: Grid = [];
	out.push([showHead ? (hasHead ? rf.head![0]! : "Row Field 1") : null, ...colKeys.map((c) => (c === "total" ? "Total" : c.key))]);
	const lines: { label: V; rows: number[] }[] = rnodes.map((n) => ({ label: n.key, rows: n.rows }));
	if (rTotal.depth >= 1) {
		const t = { label: "Total" as V, rows };
		if (rTotal.top) lines.unshift(t);
		else lines.push(t);
	}
	for (const l of lines) out.push([l.label, ...colKeys.map((c) => agg(inCol(c, l.rows)))]);
	return out;
}

/** A GROUPBY or PIVOTBY call that is a cell's whole formula: which, and its arguments as written; null otherwise. */
export function groupCall(formula: string): { kind: "GROUPBY" | "PIVOTBY"; args: string[] } | null {
	const m = /^\s*(?:_xlfn\.)?(GROUPBY|PIVOTBY)\s*\(/i.exec(formula);
	if (!m) return null;
	const args: string[] = [];
	let depth = 0, quote = "", start = m[0].length;
	for (let i = start; i < formula.length; i++) {
		const ch = formula[i]!;
		if (quote) {
			if (ch === quote) quote = formula[i + 1] === quote ? (i++, quote) : "";
			continue;
		}
		if (ch === '"' || ch === "'") quote = ch;
		else if (ch === "(" || ch === "{" || ch === "[") depth++;
		else if (ch === ")" || ch === "}" || ch === "]") {
			if (depth === 0) {
				if (ch !== ")" || formula.slice(i + 1).trim()) return null; // more after the call
				args.push(formula.slice(start, i).trim());
				return { kind: m[1]!.toUpperCase() as "GROUPBY" | "PIVOTBY", args };
			}
			depth--;
		} else if (ch === "," && depth === 0) {
			args.push(formula.slice(start, i).trim());
			start = i + 1;
		}
	}
	return null;
}
