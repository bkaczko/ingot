// Calculated items in a pivot table ("Coasts" = East + West): each is worked out for every set of items of the other
// row and column fields, from what the pivot table's values come to there, and then counts in the totals like any item.
import { evalCalc, parseCalc } from "./pivot-refresh";
import type { PivotRecord } from "./pivot-refresh";

type El = Element;
type Value = number | string | boolean | null;
type Node = Exclude<ReturnType<typeof parseCalc>, string>;
const elements = (el: El | null | undefined): El[] => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
const all = (el: El, name: string): El[] => Array.from(el.getElementsByTagNameNS("*", name));

/** The most rows of calculated items Ingot works out. */
export const MAX_ROWS = 200000;

/** A calculated item: its field, its place in that field's list, and its formula, whose names are places there too; or
 *  none, as Excel saves one made without it, which stays empty. */
export interface CalcItem { field: number; at: number; node: Node | null }

/** The calculated items of a pivot cache in the order Excel solves them, or why they can't be followed. `names`: each
 *  field's items as text; `order`: the places of a field's items as the pivot table lists them. */
export function calcItems(cache: Document, fields: string[], names: (f: number) => string[], order: (f: number) => number[]): CalcItem[] | string {
	const out: CalcItem[] = [];
	for (const ci of all(cache.documentElement, "calculatedItem")) {
		const refs = all(ci, "reference"), field = Number(refs[0]?.getAttribute("field") ?? ci.getAttribute("field") ?? -1), xs = refs[0] ? all(refs[0], "x") : [];
		const at = Number(xs[0]?.getAttribute("v") ?? 0), list = names(field);
		if (refs.length !== 1 || xs.length !== 1 || list[at] === undefined) return "it has a calculated item Ingot can't read";
		const formula = ci.getAttribute("formula")?.trim().replace(/^=/, "").trim();
		if (!formula) { out.push({ field, at, node: null }); continue; }
		const node = readItem(ci.getAttribute("formula")!, fields[field] ?? "", list, order(field), at);
		if (typeof node === "string") return `its calculated item "${list[at]}" ${node}`;
		out.push({ field, at, node });
	}
	return out;
}
/** A calculated item's formula, its names as places in its field's `list` of items; `order`: those places as the pivot
 *  table lists them; `at`: its own. */
export function readItem(formula: string, field: string, list: string[], order: number[], at: number): Node | string {
	return parseCalc(formula, list, (name, inner) => {
		if (name.trim().toLowerCase() !== field.trim().toLowerCase()) return `goes by the field ${name}, not its own`;
		if (typeof inner === "string") { const i = placeOf(list, inner); return i < 0 ? `refers to "${inner}", which isn't one of its items` : i; }
		return order[inner.rel ? order.indexOf(at) + inner.n : inner.n - 1] ?? "refers to an item that isn't there";
	});
}
const placeOf = (list: string[], name: string) => list.findIndex((x) => x.trim().toLowerCase() === name.trim().toLowerCase());

/** One row or column field as its calculated items are worked out: which item each record has (its place in the list, or
 *  a new one's own key), and which of them show. */
export interface CalcAxis { field: number; from: number; key: (rec: PivotRecord) => string; shows: (rec: PivotRecord) => boolean; calcShown: (at: number) => boolean; name: (at: number) => string }

/**
 * A row for each calculated item and set of the other fields' items, its values worked out. `rows`: every record;
 * `counted`: those the page filters keep, which is what formulas read (an item that's hidden too). `value`: what value
 * number `d` comes to over some records.
 */
export function calcRows(items: CalcItem[], axes: CalcAxis[], rows: PivotRecord[], counted: PivotRecord[], values: number, value: (d: number, recs: PivotRecord[]) => Value): PivotRecord[] | string {
	// Each field's items that show: those with a record, then the calculated ones.
	const lists = axes.map((a) => {
		const seen = new Map<string, PivotRecord>();
		for (const r of rows) { const k = a.key(r); if (!seen.has(k) && a.shows(r)) seen.set(k, r); }
		return [...[...seen].map(([key, rec]) => ({ key, rec, calc: null as CalcItem | null })), ...items.filter((it) => it.field === a.field && a.calcShown(it.at)).map((calc) => ({ key: String(calc.at), rec: null as PivotRecord | null, calc }))];
	});
	if (lists.reduce((a, l) => a * l.length, 1) > MAX_ROWS) return "its calculated items would make too many rows";
	const groups = new Map<string, PivotRecord[]>();
	for (const r of counted) { const k = axes.map((a) => a.key(r)).join("\n"), g = groups.get(k); if (g) g.push(r); else groups.set(k, [r]); }
	const rank = new Map(items.map((it, i) => [`${it.field}|${it.at}`, i])), memo = new Map<string, Value | undefined>();
	/** Value `d` where these items meet, one for each field; the calculated item solved last decides. */
	const at = (keys: string[], d: number): Value => {
		const id = `${d}\n${keys.join("\n")}`;
		if (memo.has(id)) return memo.get(id) === undefined ? "#REF!" : memo.get(id)!;
		const last = Math.max(...keys.map((k, i) => rank.get(`${axes[i]!.field}|${k}`) ?? -1));
		if (last < 0) {
			const g = groups.get(keys.join("\n")), v = g ? value(d, g) : null;
			memo.set(id, v ?? 0);
			return v ?? 0;
		}
		// Under way: one that comes back to itself is an error, as in Excel.
		memo.set(id, undefined);
		const it = items[last]!;
		if (!it.node) { memo.set(id, null); return null; }
		const i = axes.findIndex((a) => a.field === it.field);
		const v = evalCalc(it.node, (x) => at(keys.map((k, j) => (j === i ? String(x) : k)), d) ?? 0);
		const out = typeof v === "boolean" ? (v ? 1 : 0) : typeof v === "string" && !v.startsWith("#") ? "#VALUE!" : v ?? 0;
		memo.set(id, out);
		return out;
	};
	const out: PivotRecord[] = [];
	const walk = (i: number, picked: (typeof lists)[number]) => {
		if (i < axes.length) { for (const it of lists[i]!) walk(i + 1, [...picked, it]); return; }
		if (!picked.some((p) => p.calc)) return;
		const rec: PivotRecord = [], keys = picked.map((p) => p.key);
		for (const [k, a] of axes.entries()) {
			const p = picked[k]!;
			rec[a.from] = p.calc ? a.name(p.calc.at) : p.rec![a.from] ?? null;
			if (p.rec?.errors?.has(a.from)) (rec.errors ??= new Set()).add(a.from);
		}
		rec.worked = Array.from({ length: values }, (_, d) => at(keys, d));
		out.push(rec);
	};
	walk(0, []);
	return out;
}

/** What some records' own total and their calculated items' values come to together. */
export function withWorked(fn: string, own: Value, worked: Value[]): Value {
	const vals = [own, ...worked].filter((v) => v !== null), bad = vals.find((v) => typeof v === "string");
	if (bad !== undefined) return bad;
	const nums = vals as number[];
	if (!nums.length) return null;
	return fn === "max" ? nums.reduce((a, b) => Math.max(a, b)) : fn === "min" ? nums.reduce((a, b) => Math.min(a, b)) : fn === "product" ? nums.reduce((a, b) => a * b, 1) : nums.reduce((a, b) => a + b, 0);
}

/** The summaries Excel allows beside calculated items. */
export const CALC_ITEM_FNS = new Set(["sum", "count", "countNums", "max", "min", "product"]);

export const isCalcItem = (el: El | undefined) => /^(1|true)$/.test(el?.getAttribute("f") ?? "");
export const cacheHasCalcItems = (cache: Document) => elements(cache.documentElement).some((e) => e.localName === "calculatedItems" && elements(e).length > 0);
