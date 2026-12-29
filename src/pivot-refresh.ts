// Refresh for pivot tables, as Excel's Refresh: each value a pivot table shows worked out again from the cells it
// summarises, laid out again (pivot-relay.ts) when they have other items than its rows and columns. A layout Ingot can't
// follow stays as Excel last saved it: a value whose items no longer appear is emptied, and items new to the cells are
// counted so Ingot can say Excel will add their rows.
import { applyCellFormats, BUILTIN_FORMATS } from "./styles";
import type { CellFormat } from "./styles";
import { placeRules } from "./pivot-rules";
import JSZip from "jszip";
import type { CellValue, ParseXml, Sheet, Workbook } from "./xlsx";
import { colToIndex, indexToCol, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { CellEdit, SerializeXml } from "./xlsx-write";
import { applyEdits } from "./xlsx-write";
import { formatNumber, isDateFormat } from "./format";
import { followPivots } from "./pivot-chart";
import { keyOf, NO_ITEM, carried, sameNumber, secondsOf, subtotalsOf, withEmpty } from "./pivot-layout";
import { narrowed, AHEAD, itemsOfField, SPARE, itemBreaks, itemValue, pivotAreas, rectOf, relayPivot } from "./pivot-relay";
import type { Relaid } from "./pivot-relay";
import { moveMerges } from "./merge";

import { admitBlanks, growYears } from "./pivot-dates";
import { awayFor, bringHome } from "./pivot-away";
import type { AwayCell } from "./pivot-away";
import { growPicked } from "./pivot-picked";
import type { MovedGroups } from "./pivot-numbers";
import { dropSpare, growEnds, growNumbers, markMoved, movedGroups, numberGroup } from "./pivot-numbers";
import { CALC_ITEM_FNS, cacheHasCalcItems, calcItems, calcRows, isCalcItem, withWorked } from "./pivot-items";
import type { CalcItem } from "./pivot-items";

type El = Element;
const kids = (el: El | null | undefined, name: string): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1 && (n as El).localName === name) : []);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const num = (v: string | null | undefined, d = 0) => (v === null || v === undefined || v === "" ? d : Number(v));

/** A record's values by cache field, and the fields whose cells are errors (text that reads "#N/A" isn't one). */
export interface PivotRecord extends Array<CellValue> {
	errors?: Set<number>;
	/** A calculated item's row, not one of the data's: what each of the pivot table's values comes to for it. */
	worked?: Value[];
	/** A line for items with no data together, not one of the data's rows. */
	empty?: true;
}

/** How a value is summarised: Excel's names, as a data field's `subtotal` and a subtotal line's `t` give them. */
type Fn = "sum" | "count" | "average" | "max" | "min" | "product" | "countNums" | "stdDev" | "stdDevp" | "var" | "varp";
const LINE_FN: Record<string, Fn> = { sum: "sum", countA: "count", avg: "average", max: "max", min: "min", product: "product", count: "countNums", stdDev: "stdDev", stdDevP: "stdDevp", var: "var", varP: "varp" };

/** One value a pivot table shows: its cell, the items it's for (cache field, item to match), and how it's worked out. */
interface ValueCell { ref: string; match: [number, El][]; fld: number; fn: Fn; row: [number, El][]; col: [number, El][]; show?: ShowAs; none?: boolean }

/** "Show values as": Excel's name for the calculation, the field it's based on, and the item (or the one before or
 *  after each), as a data field saves them. */
interface ShowAs {
	as: string; base: number; item: El | "previous" | "next" | null; items: El[]; axis: "row" | "col" | null; order: number[];
	/** Whether the pivot table has a row (column) for these items: a base item with none shows #N/A, one with an empty
	 *  value shows nothing. */
	shown?: (match: [number, El][]) => boolean;
	/** The base field's items with a row (column) on the same line as these items. */
	near?: (match: [number, El][]) => El[];
}
const SHOW_AS = new Set(["percentOfTotal", "percentOfRow", "percentOfCol", "index", "percent", "difference", "percentDiff", "runTotal", "percentOfRunningTotal", "percentOfParentRow", "percentOfParentCol", "percentOfParent", "rankAscending", "rankDescending"]);

/** A pivot table's plan for Refresh, or why it can't be refreshed in Ingot. */
export interface PivotPlan {
	sheet: string;
	name: string;
	/** The cells it summarises: a sheet and range, or a table's or name's name. */
	source: { sheet?: string; ref?: string; name?: string };
	fields: string[];
	date1904: boolean;
	/** Values each record must have, by cache field: the page filters' picks and the items not hidden. */
	keep: Map<number, El[]>;
	/** The one item picked in each filter over the table. */
	picked: Map<number, El>;
	/** The items hidden in fields whose filter takes in new items: a record with one of them is left out. */
	drop: Map<number, El[]>;
	cells: ValueCell[];
	/** The cache fields shown as rows or columns, with the items Excel knows: a record with another is new. */
	axes: Map<number, El[]>;
	/** Whether a record has an item of a field: by value, or by the group its value falls in. */
	is: (f: number, rec: PivotRecord, item: El) => boolean;
	/** The row fields and the column fields, outermost first, with each line laid out: its items' numbers in `axes`, a
	 *  path of them joined by commas, and each path outside it. A record with items on no line needs one of its own. */
	layout: { order: number[]; paths: Set<string>; closed: Set<number>[]; empties: boolean; every: (string[] | null)[] }[];
	/** The row and column fields that show their items with no data, when label or value filters go by those too. */
	full: Map<number, "grouped" | "plain">;
	/** The field each field's values are read from: a grouped field's are its base's. */
	from: number[];
	/** The label and date filters each record must pass, and the field each is on. */
	tests: { f: number; ok: (rec: CellValue[]) => boolean }[];
	/** Calculated fields: each worked out from the sums of the fields it names, over a group's records. */
	calc: Map<number, (recs: PivotRecord[]) => Value>;
	/** The fields calculated fields read. */
	calcReads: Set<number>;
	/** Value and top-10 filters on row or column fields, in the order Excel applies them: the file's. */
	valueFilters: ValueFilter[];
	/** Its calculated items, with the items its row and column fields show by their places in the plan's `axes`; and its
	 *  values. `axes`: the fields its rows of calculated items are made over, without groups picked from one of them. */
	items: { list: CalcItem[]; order: number[]; axes: number[]; shown: (f: number, at: number) => boolean } | null;
	values: { fld: number; fn: Fn }[];
	/** What it shows instead of an error, or for a value with nothing to summarise, when it has something of its own. */
	shows: { error?: string; empty?: string | number };
}

type Value = number | string | boolean | null;

/** A value or top-10 filter: which items of field `f` show, within each item of the fields outside it (`parents`), by
 *  their totals of a value. `shown` are the items the pivot table showed when last laid out, as "field:item" paths. */
interface ValueFilter {
	f: number;
	parents: number[];
	fld: number;
	fn: Fn;
	pass: (totals: Value[]) => boolean[];
	shown: Set<string>;
	/** The collapsed items ("field:item") among the parents': what's inside them isn't laid out. */
	closed: Set<string>;
}

/** A pivot cache's groups, and which of a field's a value is in (null when none is). */
export function groupReader(cacheFields: El[], date1904: boolean) {
	const elements = (el: El | undefined) => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
	const own = cacheFields.map((f) => elements(kid(f, "sharedItems")));
	// Grouped fields (dates by year, quarter or month, numbers by range, items into groups of one's own) name their groups.
	const groups = cacheFields.map((cf, f) => {
		const g = kid(cf, "fieldGroup");
		const items = elements(kid(g, "groupItems"));
		if (!g || !items.length) return null;
		const discrete = kid(g, "discretePr");
		return { base: num(g.getAttribute("base"), f), range: kid(g, "rangePr"), discrete: discrete ? kids(discrete, "x").map((x) => num(x.getAttribute("v"))) : null, items };
	});
	// Empty cells and those with empty text are one item, unless the cache tells them apart.
	const emptyText = own.map((items) => items.some((it) => it.localName === "s" && !it.getAttribute("v")));
	// Which item of a grouped field a value is, looked for once: there can be hundreds of items, and thousands of rows.
	const places = new Map<string, number>();
	const groupIndex = (f: number, v: CellValue, error: boolean): number | null => {
		const g = groups[f]!;
		if (g.discrete) {
			const key = `${g.base}|${typeof v}|${error ? 1 : 0}|${String(v)}`;
			let b = places.get(key);
			if (b === undefined) places.set(key, b = own[g.base]!.findIndex((it) => isItem(v, it, date1904, error, emptyText[g.base])));
			return b < 0 ? null : g.discrete[b] ?? null;
		}
		const r = g.range!;
		const size = g.items.filter((it) => !SPARE.has(it)).length, last = size - 1;
		const by = r.getAttribute("groupBy") ?? "range";
		if (by === "range") {
			return numberGroup(v, num(r.getAttribute("startNum")), num(r.getAttribute("endNum")), num(r.getAttribute("groupInterval"), 1), size);
		}
		// Empty cells go in the first group, before the first date, as Excel puts them.
		if (v === null || v === "") return 0;
		if (typeof v !== "number") return null;
		const serial = v + (date1904 ? 1462 : 0);
		const d = new Date(Math.round(((serial < 61 ? serial + 1 : serial) - 25569) * 86400000));
		const iso = (a: string | null) => (a ? Date.parse(`${a.replace(/Z$/, "")}Z`) : NaN);
		const start = iso(r.getAttribute("startDate")), end = iso(r.getAttribute("endDate"));
		const day = Math.floor(d.getTime() / 86400000);
		// Days in groups of several ("1/1/2024 - 1/7/2024") are counted from the first day.
		const every = num(r.getAttribute("groupInterval"), 1);
		if (by === "days" && every > 1) {
			if (Number.isNaN(start)) return null;
			// Outside the days it covers: the < and > groups when their ends were typed, else new to Excel.
			if (day < Math.floor(start / 86400000)) return r.getAttribute("autoStart") === "0" ? 0 : null;
			if (!Number.isNaN(end) && day > Math.floor(end / 86400000)) return r.getAttribute("autoEnd") === "0" ? last : null;
			const k = Math.floor((day - Math.floor(start / 86400000)) / every) + 1;
			// A last group that's full ends where the > group starts.
			return Math.min(k, last);
		}
		if (!Number.isNaN(start) && r.getAttribute("autoStart") === "0" && day < Math.floor(start / 86400000)) return 0;
		if (!Number.isNaN(end) && r.getAttribute("autoEnd") === "0" && day > Math.floor(end / 86400000)) return last;
		switch (by) {
			case "years": return Number.isNaN(start) ? null : d.getUTCFullYear() - new Date(start).getUTCFullYear() + 1;
			case "quarters": return Math.floor(d.getUTCMonth() / 3) + 1;
			case "months": return d.getUTCMonth() + 1;
			// Days of a leap year, as Excel lists them (29-Feb always there).
			case "days": return Math.round((Date.UTC(2000, d.getUTCMonth(), d.getUTCDate()) - Date.UTC(2000, 0, 1)) / 86400000) + 1;
			case "hours": return d.getUTCHours() + 1;
			case "minutes": return d.getUTCMinutes() + 1;
			case "seconds": return d.getUTCSeconds() + 1;
			default: return null;
		}
	};
	return { own, groups, emptyText, groupIndex };
}

/** The plan for one pivot table, or a reason it can't be refreshed here. `sliced`: the fields its slicers and timelines are for. */
export function pivotPlan(sheet: string, def: Document, cache: Document, date1904 = false, sliced?: Set<string>): PivotPlan | string {
	const root = def.documentElement, croot = cache.documentElement;
	const name = root.getAttribute("name") ?? "PivotTable";
	const loc = kid(root, "location");
	const m = /^\$?([A-Z]{1,3})\$?(\d+)/i.exec(loc?.getAttribute("ref") ?? "");
	if (!loc || !m) return "its place on the sheet can't be read";
	const dataRow = Number(m[2]) + num(loc.getAttribute("firstDataRow")), dataCol = colToIndex(m[1]!) + num(loc.getAttribute("firstDataCol"));

	const src = kid(kid(croot, "cacheSource"), "worksheetSource");
	if (kid(croot, "cacheSource")?.getAttribute("type") !== "worksheet" || !src) return "it summarises data from outside the workbook";
	if (src.getAttribute("r:id") || src.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id")) return "it summarises another workbook";
	const source = { sheet: src.getAttribute("sheet") ?? undefined, ref: src.getAttribute("ref") ?? undefined, name: src.getAttribute("name") ?? undefined };
	if (!source.name && !source.ref) return "its cells can't be found";

	const cacheFields = kids(kid(croot, "cacheFields"), "cacheField");
	const fields = cacheFields.map((f) => unescapeText(f.getAttribute("name") ?? ""));
	const { own, groups, emptyText, groupIndex } = groupReader(cacheFields, date1904);
	const shared = cacheFields.map((_, f) => groups[f]?.items ?? own[f]!);
	// Fields Ingot can't match records to: worked out (calculated fields), or grouped in a way it doesn't follow.
	const formulas = cacheFields.map((f) => f.getAttribute("formula"));
	const odd = cacheFields.map((f, i) => formulas[i] !== null || (f.getAttribute("databaseField") === "0" && !groups[i]) || (!!kid(f, "fieldGroup") && !!kid(kid(f, "fieldGroup"), "groupItems") && !groups[i]?.range && !groups[i]?.discrete));
	const worked = new Set(shared.flatMap((els) => els.filter(isCalcItem)));
	const groupPlaces = groups.map((g) => g && new Map(g.items.map((it, k) => [it, k])));
	const is = (f: number, rec: PivotRecord, item: El): boolean => {
		const g = groups[f];
		if (worked.size && !rec.worked && worked.has(item)) return false;
		if (!g) return isItem(rec[f] ?? null, item, date1904, !!rec.errors?.has(f), emptyText[f]);
		return groupIndex(f, rec[g.base] ?? null, !!rec.errors?.has(g.base)) === (groupPlaces[f]!.get(item) ?? -1);
	};

	const pivotFields = kids(kid(root, "pivotFields"), "pivotField");
	const pfItems = pivotFields.map((pf) => kids(kid(pf, "items"), "item"));

	const used = new Set<number>();
	const keep = new Map<number, El[]>(), without = new Map<number, El[]>(), picked = new Map<number, El>();
	// Items hidden by a filter on the field (rows, columns or page) leave their records out.
	pivotFields.forEach((pf, f) => {
		const items = pfItems[f]!;
		// A field off the table filters only by a slicer on it: Excel remembers a filter on one taken out, without using it.
		if (sliced && !pf.getAttribute("axis") && !sliced.has(fields[f] ?? "")) return;
		if (!items.some((it) => it.getAttribute("h") === "1" || it.getAttribute("h") === "true")) return;
		used.add(f);
		const hidden = (it: El) => /^(1|true)$/.test(it.getAttribute("h") ?? ""), takesNew = /^(1|true)$/.test(pf.getAttribute("includeNewItemsInFilter") ?? "");
		(takesNew ? without : keep).set(f, items.filter((it) => it.getAttribute("x") !== null && hidden(it) === takesNew).map((it) => shared[f]![num(it.getAttribute("x"))]!).filter(Boolean));
	});
	for (const p of kids(kid(root, "pageFields"), "pageField")) {
		const f = num(p.getAttribute("fld"));
		used.add(f);
		const item = p.getAttribute("item");
		if (item === null) continue;
		const x = pfItems[f]?.[Number(item)]?.getAttribute("x");
		if (x === null || x === undefined) return "a page filter's pick can't be read";
		if (isCalcItem(shared[f]![Number(x)])) return "a calculated item is picked in its filter";
		without.delete(f);
		keep.set(f, [shared[f]![Number(x)]!]);
		picked.set(f, shared[f]![Number(x)]!);
	}

	const rowOrder = kids(kid(root, "rowFields"), "field").map((f) => num(f.getAttribute("x"))).filter((f) => f >= 0);
	const colOrder = kids(kid(root, "colFields"), "field").map((f) => num(f.getAttribute("x"))).filter((f) => f >= 0);
	const dataFields = kids(kid(root, "dataFields"), "dataField").map((d) => {
		// Excel 2010's kinds (% of parent, rank…) are saved in an extension, with an older kind beside them for older apps.
		const ext = Array.from(d.getElementsByTagNameNS("*", "dataField")).find((e) => e !== d)?.getAttribute("pivotShowAs");
		const as = ext ?? d.getAttribute("showDataAs") ?? "normal";
		const base = num(d.getAttribute("baseField"));
		const bi = num(d.getAttribute("baseItem"));
		// The base field's items as the pivot table lists them, without those hidden.
		const items = (pfItems[base] ?? []).filter((it) => it.getAttribute("x") !== null && !(it.getAttribute("h") === "1" || it.getAttribute("h") === "true")).map((it) => shared[base]?.[num(it.getAttribute("x"))]).filter((e): e is El => !!e);
		const pick = pfItems[base]?.[bi]?.getAttribute("x");
		const item = bi === 1048828 ? "previous" as const : bi === 1048829 ? "next" as const : pick === null || pick === undefined ? null : shared[base]?.[num(pick)] ?? null;
		const show: ShowAs | undefined = as === "normal" ? undefined : { as, base, item, items, axis: rowOrder.includes(base) ? "row" : colOrder.includes(base) ? "col" : null, order: rowOrder.includes(base) ? rowOrder : colOrder };
		return { fld: num(d.getAttribute("fld")), fn: (d.getAttribute("subtotal") ?? "sum") as Fn, show };
	});
	if (!dataFields.length) return "it has no values";
	for (const d of dataFields) {
		if (!d.show) continue;
		if (!SHOW_AS.has(d.show.as)) return `it shows values as "${d.show.as}"`;
		if (["percent", "difference", "percentDiff"].includes(d.show.as) && !d.show.item) return "a value's base item can't be read";
	}
	// Calculated items count only in a pivot table with their field as a row or column.
	let items: PivotPlan["items"] = null;
	if (cacheHasCalcItems(cache)) {
		const order = [...rowOrder, ...colOrder];
		const list = calcItems(cache, fields, (f) => (shared[f] ?? []).map(itemText), (f) => (pfItems[f] ?? []).filter((it) => it.getAttribute("x") !== null && !/^(1|true)$/.test(it.getAttribute("m") ?? "")).map((it) => num(it.getAttribute("x"))));
		if (typeof list === "string") return list;
		const own = list.filter((it) => order.includes(it.field));
		if (own.length) {
			if (sliced?.size) return "it has calculated items and a slicer or timeline";
			if (dataFields.some((d) => !CALC_ITEM_FNS.has(d.fn))) return "it has calculated items, which only go with Sum, Count, Max, Min and Product";
			if (new Set(dataFields.map((d) => d.fld)).size < dataFields.length) return "it has calculated items and one field's values twice";
			// Groups picked by hand from the calculated items' own field, beside it: each calculated item is in one.
			if (order.some((f) => {
				const g = groups[f];
				return g && !(g.discrete && order.includes(g.base) && own.some((it) => it.field === g.base) && groups.filter((x) => x?.base === g.base).length === 1);
			})) return "it has calculated items and groups";
			const hidden = new Set(order.flatMap((f) => pfItems[f]!.filter((it) => /^(1|true)$/.test(it.getAttribute("h") ?? "")).map((it) => `${f}|${it.getAttribute("x") ?? ""}`)));
			items = { list: own, order, axes: order.filter((f) => !groups[f]), shown: (f, at) => !hidden.has(`${f}|${at}`) && pfItems[f]!.some((it) => it.getAttribute("x") === String(at)) };
		}
	}
	const calc = new Map<number, (recs: PivotRecord[]) => Value>();
	const calcReads = new Set<number>();
	const from0 = fields.map((_, f) => groups[f]?.base ?? f);
	for (const d of dataFields) {
		if (formulas[d.fld] === null || formulas[d.fld] === undefined) { used.add(d.fld); continue; }
		if (d.fn !== "sum") return `its calculated field "${fields[d.fld]}" is summarised other than by Sum`;
		const fn = calcField(d.fld, fields, formulas, from0);
		if (typeof fn === "string") return fn;
		for (const f of fn.reads) { used.add(f); calcReads.add(f); }
		calc.set(d.fld, fn.run);
	}
	if (items?.order.some((f) => [...calcReads].some((g) => from0[g] === from0[f]))) return "it has calculated items and a calculated field that reads one of its rows or columns";

	const axes = new Map<number, El[]>();
	const layout: PivotPlan["layout"] = [];
	const full: PivotPlan["full"] = new Map(), showsAll = (f: number) => !/^(0|false)$/.test(pivotFields[f]?.getAttribute("showAll") ?? "");
	const axis = (fieldsName: string, itemsName: string) => {
		const order = kids(kid(root, fieldsName), "field").map((f) => num(f.getAttribute("x")));
		for (const f of order) if (f >= 0) { used.add(f); axes.set(f, shared[f]!); }
		const lines: { match: [number, El][]; data: number; fn?: Fn; skip?: boolean }[] = [];
		// Fields on the axis but no lines saved: its filters leave nothing (and it has no room for any), or Excel lays them
		// out on Refresh, so their places aren't known.
		const none = order.length > 0 && !kids(kid(root, itemsName), "i").length;
		const at = none ? rectOf(kid(root, "location")?.getAttribute("ref") ?? "") : null, heads = (a: string) => num(kid(root, "location")?.getAttribute(a));
		const bodyless = !!at && narrowed(root) && (fieldsName === "rowFields" ? at.r2 - at.r1 + 1 - heads("firstDataRow") : at.c2 - at.c1 + 1 - heads("firstDataCol")) <= (fieldsName === "rowFields" ? 1 : order.length);
		if (none && !kid(root, "filters") && !bodyless) return null;
		const prev: number[] = [];
		const paths = new Set<string>();
		const own = order.filter((f) => f >= 0), values = order.indexOf(-2);
		// The items collapsed in each field but the innermost: those inside them have no lines.
		const closed = own.map((f, k) => new Set(k === own.length - 1 ? [] : (pfItems[f] ?? []).filter((it) => /^(0|false)$/.test(it.getAttribute("sd") ?? "") && it.getAttribute("x") !== null).map((it) => num(it.getAttribute("x")))));
		// The items shown whether they have data or not. One marked as gone counts once it has a line.
		const every = own.map((f) => (showsAll(f) && !kid(root, "filters") ? (pfItems[f] ?? []).filter((it) => it.getAttribute("x") !== null && !/^(1|true)$/.test(it.getAttribute("h") ?? "") && !/^(1|true)$/.test(it.getAttribute("m") ?? "")).map((it) => it.getAttribute("x")!) : null));
		layout.push({ order: own, paths, closed, empties: every.some(Boolean), every });
		if (kid(root, "filters")) for (const f of own) if (showsAll(f)) full.set(f, groups[f] || own.some((g) => g !== f && from0[g] === from0[f]) ? "grouped" : "plain");
		for (const i of kids(kid(root, itemsName), "i")) {
			const t = i.getAttribute("t") ?? "data";
			const r = num(i.getAttribute("r"));
			const now = [...carried(prev, r), ...kids(i, "x").map((x) => num(x.getAttribute("v")))];
			prev.splice(0, prev.length, ...now);
			if (t === "blank") { lines.push({ match: [], data: -1, skip: true }); continue; }
			const upto = t === "grand" ? 0 : now.length;
			const path: string[] = [];
			for (let k = 0; k < upto; k++) {
				if (order[k] === undefined || order[k] === -2 || now[k] === NO_ITEM) continue;
				path.push(pfItems[order[k]!]?.[now[k]!]?.getAttribute("x") ?? "");
				paths.add(path.join(","));
			}
			// A line over the values, or a value's own over the fields inside it, has none; one for a collapsed item has.
			const items = order.flatMap((f, k) => (f !== -2 && k < now.length && now[k] !== NO_ITEM ? [[f, now[k]!] as const] : [])), last = items.at(-1), shut = !!last && closed[own.indexOf(last[0])]?.has(num(pfItems[last[0]]?.[last[1]]?.getAttribute("x"), -1));
			if (t === "data" && values >= 0 && now.length && now.length < order.length && now.length <= values + (shut ? 0 : 1)) { lines.push({ match: [], data: -1, skip: true }); continue; }
			let top: Fn | undefined;
			// An outer item's own line in compact or outline form: its subtotal only when shown at the top.
			const inner = order.filter((f) => f !== -2).length;
			const named = now.slice(0, upto).filter((x, k) => order[k] !== -2 && x !== NO_ITEM).length;
			if (t === "data" && named < inner) {
				const pf = pivotFields[order.filter((f) => f !== -2)[named - 1] ?? -1], own1 = pf ? subtotalsOf((a) => pf.getAttribute(a)) : [];
				// A single subtotal of its own is there too; several are always under the items.
				const on = pf && own1.length < 2 && (own1.length === 1 || (pf.getAttribute("defaultSubtotal") !== "0" && pf.getAttribute("defaultSubtotal") !== "false")) && pf.getAttribute("subtotalTop") !== "0" && pf.getAttribute("subtotalTop") !== "false";
				// A collapsed item shows its total whatever its subtotals.
				if (!on && named > 0 && !shut) { lines.push({ match: [], data: -1, skip: true }); continue; }
				if (own1.length === 1 && !shut) top = LINE_FN[own1[0]!];
			}
			let data = num(i.getAttribute("i"));
			const match: [number, El][] = [];
			for (let k = 0; k < upto; k++) {
				const f = order[k];
				if (f === undefined) break;
				if (f === -2) { if (now[k] !== NO_ITEM) data = now[k]!; continue; }
				if (now[k] === NO_ITEM) continue;
				const x = pfItems[f]?.[now[k]!]?.getAttribute("x");
				const el = x === null || x === undefined ? undefined : shared[f]?.[Number(x)];
				if (!el) return null;
				match.push([f, el]);
			}
			// A grand total line when the values are a row or column still names which value.
			if (t === "grand" && order.includes(-2) && !i.getAttribute("i")) data = now[order.indexOf(-2)] ?? data;
			// The values as a column, with lines that don't say which (as LibreOffice saves them): one each, in order.
			if (order.length === 1 && order[0] === -2 && !now.length) data = lines.length;
			lines.push({ match, data, fn: t !== "data" && t !== "grand" && t !== "default" ? LINE_FN[t] : top });
		}
		return lines.length || none ? lines : [{ match: [] as [number, El][], data: 0 }];
	};
	const rows = axis("rowFields", "rowItems"), cols = axis("colFields", "colItems");
	if (!rows || !cols) return "its rows or columns can't be read";
	const lineIds = new Map<El, number>();
	const lineKey = (m: [number, El][]) => m.map(([f, it]) => { let n = lineIds.get(it); if (n === undefined) lineIds.set(it, n = lineIds.size); return `${f}:${n}`; }).sort().join(",");
	const rowKeys = new Set(rows.map((l) => lineKey(l.match))), colKeys = new Set(cols.map((l) => lineKey(l.match)));
	// The item before (or after) one is the nearest with a row or column anywhere: those gone from the data have none.
	for (const { show } of dataFields) if (show?.axis && (show.item === "previous" || show.item === "next")) {
		const there = new Set((show.axis === "row" ? rows : cols).flatMap((l) => l.match.flatMap(([f, it]) => (f === show.base ? [it] : []))));
		show.items = show.items.filter((it) => there.has(it));
	}
	for (const { show } of dataFields) if (show?.axis) {
		const keys = show.axis === "row" ? rowKeys : colKeys, near = new Map<string, El[]>();
		show.shown = (m) => keys.has(lineKey(m));
		show.near = (m) => {
			const key = lineKey(m.filter(([f]) => f !== show.base));
			let there = near.get(key);
			if (!there) near.set(key, there = show.items.filter((it) => keys.has(lineKey(m.map(([f, x]) => [f, f === show.base ? it : x])))));
			return there;
		};
	}
	for (const f of used) if (odd[f]) return `its field "${fields[f]}" is calculated`;
	// A grouped field's records come from the field it groups.
	for (const f of used) if (groups[f] && odd[groups[f].base]) return `its field "${fields[f]}" is calculated`;

	const cells: ValueCell[] = [];
	rows.forEach((r, ri) => cols.forEach((c, ci) => {
		if (r.skip || c.skip) return;
		const d = dataFields[Math.max(r.data, c.data)] ?? dataFields[0]!;
		// Two subtotals of different kinds have nothing where they cross.
		cells.push({ ref: `${indexToCol(dataCol + ci)}${dataRow + ri}`, match: [...r.match, ...c.match], fld: d.fld, fn: r.fn ?? c.fn ?? d.fn, ...(r.fn && c.fn && r.fn !== c.fn ? { none: true } : {}), row: r.match, col: c.match, show: d.show });
	}));
	if (cells.some((c) => calc.has(c.fld) && c.fn !== "sum")) return `its calculated field "${fields[cells.find((c) => calc.has(c.fld) && c.fn !== "sum")!.fld]}" has a subtotal other than Sum`;
	if (items && cells.some((c) => !dataFields.some((d) => d.fld === c.fld && d.fn === c.fn))) return "it has calculated items and subtotals of another kind";
	const from = from0;
	// Label and date filters (a timeline's too), by the conditions Excel saves with each; value and top-10 filters by
	// each item's total, worked out after them.
	const tests: PivotPlan["tests"] = [];
	const valueFilters: ValueFilter[] = [];
	for (const fl of kids(kid(root, "filters"), "filter")) {
		const type = fl.getAttribute("type") ?? "";
		const f = num(fl.getAttribute("fld"));
		if (odd[f]) return `its field "${fields[f]}" is calculated`;
		if (items && !items.order.includes(f)) return "it has calculated items and a filter on a field that isn't a row or column";
		if (/^(value|count|percent|sum)/.test(type)) {
			const vf = valueFilter(fl, type, f, rowOrder, colOrder, dataFields, rows.filter((l) => !l.skip).map((l) => l.match), cols.filter((l) => !l.skip).map((l) => l.match), shared, pfItems);
			if (typeof vf === "string") return vf;
			if (formulas[vf.fld] !== null && !calc.has(vf.fld)) {
				const fn = calcField(vf.fld, fields, formulas, from0);
				if (typeof fn === "string") return fn;
				for (const f of fn.reads) { used.add(f); calcReads.add(f); }
				calc.set(vf.fld, fn.run);
			}
			valueFilters.push(vf);
			continue;
		}
		const ext = Array.from(fl.getElementsByTagNameNS("*", "pivotFilter"))[0];
		const whole = /^(1|true)$/.test(ext?.getAttribute("useWholeDay") ?? "") || type.startsWith("date");
		const cf = Array.from(fl.getElementsByTagNameNS("*", "customFilters"))[0];
		const conds = cf ? Array.from(cf.getElementsByTagNameNS("*", "customFilter")).map((c) => ({ op: c.getAttribute("operator") ?? "equal", val: c.getAttribute("val") ?? "" })) : [];
		if (!conds.length) return "it has a filter Ingot can't read";
		const and = /^(1|true)$/.test(cf!.getAttribute("and") ?? "");
		// Labels go by what the items are called here, and by a group's own.
		const own = type.startsWith("caption") ? (pfItems[f] ?? []).flatMap((it): [El, string][] => { const el = shared[f]?.[num(it.getAttribute("x"), -1)], n = it.getAttribute("n") ?? (groups[f] ? el?.getAttribute("v") : null); return typeof n !== "string" || !el ? [] : [[el, unescapeText(n)]]; }) : [];
		const isNumber = (t: string) => t.trim() !== "" && Number.isFinite(Number(t));
		tests.push({ f, ok: (rec) => {
			const name = own.find(([el]) => is(f, rec, el))?.[1], v = name ?? rec[from[f]!] ?? null;
			const ok = conds.map((c) => meets(name !== undefined && isNumber(name) && isNumber(c.val) ? Number(name) : v, c.op, c.val, whole, date1904));
			return and ? ok.every(Boolean) : ok.some(Boolean);
		} });
	}
	const shows: PivotPlan["shows"] = {};
	if (/^(1|true)$/.test(root.getAttribute("showError") ?? "")) shows.error = unescapeText(root.getAttribute("errorCaption") ?? "");
	// Excel shows a 0 for an empty value when "For empty cells show" is off, or else what's typed there.
	const empty = unescapeText(root.getAttribute("missingCaption") ?? "");
	if (/^(0|false)$/.test(root.getAttribute("showMissing") ?? "")) shows.empty = 0;
	else if (empty) shows.empty = Number.isFinite(Number(empty)) && empty.trim() ? Number(empty) : empty;
	return { sheet, name, source, fields, date1904, keep, picked, drop: without, cells, axes, is, layout, full, from, tests, calc, calcReads, valueFilters, items, values: dataFields.map((d) => ({ fld: d.fld, fn: d.fn })), shows };
}

/** A value or top-10 filter as Ingot follows it, or why it can't. */
function valueFilter(fl: El, type: string, f: number, rowOrder: number[], colOrder: number[], dataFields: { fld: number; fn: Fn }[], rowLines: [number, El][][], colLines: [number, El][][], shared: El[][], pfItems: El[][]): ValueFilter | string {
	const order = rowOrder.includes(f) ? rowOrder : colOrder.includes(f) ? colOrder : null;
	if (!order) return "it has a value filter on a field that isn't a row or column";
	const measure = fl.getAttribute("iMeasureFld");
	const d = measure === null ? undefined : dataFields[Number(measure)];
	if (!d) return "it has a value filter Ingot can't read";
	const parents = order.slice(0, order.indexOf(f));
	const at = (field: number, el: El) => `${field}:${shared[field]!.indexOf(el)}`;
	const closed = new Set(parents.flatMap((p) => (pfItems[p] ?? []).filter((it) => /^(0|false)$/.test(it.getAttribute("sd") ?? "")).map((it) => `${p}:${it.getAttribute("x") ?? ""}`)));
	const shown = new Set<string>();
	for (const m of rowOrder.includes(f) ? rowLines : colLines) {
		const path = [...parents, f].map((x) => m.find(([g]) => g === x));
		if (path.every(Boolean)) shown.add(path.map((p) => at(p![0], p![1])).join(","));
	}
	const col = Array.from(fl.getElementsByTagNameNS("*", "filterColumn"))[0];
	if (type.startsWith("value")) {
		const cf = Array.from(col?.getElementsByTagNameNS("*", "customFilters") ?? [])[0];
		const conds = cf ? Array.from(cf.getElementsByTagNameNS("*", "customFilter")).map((c) => ({ op: c.getAttribute("operator") ?? "equal", val: c.getAttribute("val") ?? "" })) : [];
		if (!conds.length) return "it has a value filter Ingot can't read";
		const and = /^(1|true)$/.test(cf!.getAttribute("and") ?? "");
		const pass = (totals: Value[]) => totals.map((t) => {
			const ok = conds.map((c) => meets(typeof t === "number" ? t : null, c.op, c.val, false, false));
			return and ? ok.every(Boolean) : ok.some(Boolean);
		});
		return { f, parents, fld: d.fld, fn: d.fn, pass, shown, closed };
	}
	const t10 = Array.from(col?.getElementsByTagNameNS("*", "top10") ?? [])[0];
	const n = Number(t10?.getAttribute("val"));
	if (!t10 || !Number.isFinite(n)) return "it has a top-10 filter Ingot can't read";
	const top = !/^(0|false)$/.test(t10.getAttribute("top") ?? "1");
	const pass = (totals: Value[]) => {
		const ranked = totals.map((t, i) => ({ t: typeof t === "number" ? t : null, i })).filter((x): x is { t: number; i: number } => x.t !== null).sort((a, b) => (top ? b.t - a.t : a.t - b.t));
		const out = totals.map(() => false);
		if (type === "count") {
			// The top n, and any tied with the last of them.
			const k = Math.max(0, Math.floor(n));
			const edge = ranked[Math.min(k, ranked.length) - 1]?.t;
			for (const x of ranked) if (k > 0 && edge !== undefined && (top ? x.t >= edge : x.t <= edge)) out[x.i] = true;
			return out;
		}
		// The top items until they make up n percent of the total (or a sum of n), the one that gets there included.
		const all = ranked.reduce((a, x) => a + x.t, 0);
		const goal = type === "percent" ? (all * n) / 100 : n;
		let sum = 0;
		for (const x of ranked) {
			if (sum >= goal) break;
			out[x.i] = true;
			sum += x.t;
		}
		return out;
	};
	return { f, parents, fld: d.fld, fn: d.fn, pass, shown, closed };
}

/** A cache item as Ingot names it in a notice. */
export function itemText(item: El): string {
	return item.localName === "m" ? "(blank)" : item.localName === "b" ? (/^(1|true)$/.test(item.getAttribute("v") ?? "") ? "TRUE" : "FALSE") : unescapeText(item.getAttribute("v") ?? "");
}

/** Whether a cell's value is the cache's item: text ignoring case, as Excel groups it. `error`: the value is an error, not
 *  text that reads like one. `emptyText`: the cache has an item for empty text, apart from empty cells. */
function isItem(v: CellValue, item: El, date1904: boolean, error = false, emptyText = false): boolean {
	const raw = item.getAttribute("v");
	// Excel writes a line break in an item as _x000a_.
	const x = raw === null ? null : unescapeText(raw);
	switch (item.localName) {
		case "m": return v === null || (v === "" && !emptyText);
		case "s": return !error && typeof v === "string" && v.toLowerCase() === (x ?? "").toLowerCase();
		case "e": return error && typeof v === "string" && v.toUpperCase() === (x ?? "").toUpperCase();
		case "b": return typeof v === "boolean" && v === (x === "1" || x === "true");
		case "n": return typeof v === "number" && sameNumber(v, Number(x));
		case "d": {
			if (typeof v !== "number" || !x) return false;
			// The cache keeps dates to the second.
			return secondsOf(v, date1904) === Math.round(Date.parse(`${x.replace(/Z$/, "")}Z`) / 1000);
		}
		default: return false;
	}
}

/** A value against one of a filter's conditions: numbers (dates by whole days when `whole`), or text with * and ?. */
function meets(v: CellValue, op: string, val: string, whole: boolean, date1904: boolean): boolean {
	let target: number | null = val !== "" && Number.isFinite(Number(val)) ? Number(val) : null;
	if (target === null && /^\d{4}-\d{2}-\d{2}/.test(val)) {
		const serial = Date.parse(`${val.replace(/Z$/, "")}Z`) / 86400000 + 25569 - (date1904 ? 1462 : 0);
		target = serial < 61 && !date1904 ? serial - 1 : serial;
	}
	if (target !== null) {
		if (typeof v !== "number") return op === "notEqual";
		const a = whole ? Math.floor(v + 1e-9) : v, b = whole ? Math.floor(target + 1e-9) : target;
		switch (op) {
			case "lessThan": return a < b;
			case "lessThanOrEqual": return a <= b;
			case "greaterThan": return a > b;
			case "greaterThanOrEqual": return a >= b;
			case "notEqual": return a !== b;
			default: return a === b;
		}
	}
	const text = v === null ? "" : typeof v === "boolean" ? (v ? "TRUE" : "FALSE") : String(v);
	const pattern = new RegExp(`^${val.replace(/~[*?~]|[.*?+^${}()|[\]\\]/g, (m) => (m === "*" ? ".*" : m === "?" ? "." : m === "~~" ? "~" : `\\${m.at(-1)!}`))}$`, "is");
	const cmp = text.localeCompare(val, undefined, { sensitivity: "accent" });
	switch (op) {
		case "notEqual": return !pattern.test(text);
		case "lessThan": return cmp < 0;
		case "lessThanOrEqual": return cmp <= 0;
		case "greaterThan": return cmp > 0;
		case "greaterThanOrEqual": return cmp >= 0;
		default: return pattern.test(text);
	}
}

/** `error`: the first error among the values, which is what any of them but a count comes to, as in Excel. */
function summarise(fn: Fn, values: CellValue[], error: string | null): number | string | null {
	// Nothing to summarise, or only empty cells: Excel leaves the value empty. Empty text (="") is a value to it.
	if (!values.some((v) => v !== null)) return null;
	if (error && fn !== "count" && fn !== "countNums") return error;
	const nums = values.filter((v): v is number => typeof v === "number");
	const n = nums.length;
	const mean = n ? nums.reduce((a, b) => a + b, 0) / n : 0;
	const sq = nums.reduce((a, b) => a + (b - mean) ** 2, 0);
	switch (fn) {
		case "count": return values.filter((v) => v !== null).length;
		case "countNums": return n;
		case "sum": return nums.reduce((a, b) => a + b, 0);
		case "average": return n ? mean : "#DIV/0!";
		case "max": return n ? nums.reduce((a, b) => Math.max(a, b)) : 0;
		case "min": return n ? nums.reduce((a, b) => Math.min(a, b)) : 0;
		case "product": return n ? nums.reduce((a, b) => a * b, 1) : 0;
		case "stdDev": return n > 1 ? Math.sqrt(sq / (n - 1)) : "#DIV/0!";
		case "stdDevp": return n ? Math.sqrt(sq / n) : "#DIV/0!";
		case "var": return n > 1 ? sq / (n - 1) : "#DIV/0!";
		case "varp": return n ? sq / n : "#DIV/0!";
	}
}

/** A value shown as Excel's "Show values as" works it out from the values of other items (`value` of a set of items to
 *  match). Empty where Excel leaves it empty, and an error where Excel shows one. */
function shownAs(c: ValueCell, s: ShowAs, value: (match: [number, El][]) => number | string | null): number | string | null {
	const v = value(c.match);
	const err = (x: unknown): x is string => typeof x === "string" && x.startsWith("#");
	// An item with nothing to summarise counts as 0 against its total, as in Excel (0.00%, not empty).
	const ratio = (a: number | string | null, b: number | string | null): number | string | null => {
		if (a === null) return err(b) ? b : typeof b === "number" && b !== 0 ? 0 : null;
		if (err(a)) return a;
		if (err(b)) return b;
		if (typeof a !== "number") return null;
		if (typeof b !== "number" || b === 0) return "#DIV/0!";
		return a / b;
	};
	const at = c.match.findIndex(([f]) => f === s.base);
	const without = (fields: number[]) => c.match.filter(([f]) => !fields.includes(f));
	const swap = (it: El): [number, El][] => c.match.map(([f, x]) => [f, f === s.base ? it : x]);
	/** The base field's item on this line, and its place among the field's items. */
	const mine = at >= 0 ? c.match[at]![1] : null;
	const line = s.axis === "row" ? c.row : c.col;
	// Excel goes by the items with a row (column) on the same line.
	const items = mine && s.near ? s.near(line) : s.items, pos = mine ? items.indexOf(mine) : -1;
	switch (s.as) {
		case "percentOfTotal": return ratio(v, value([]));
		case "percentOfRow": return ratio(v, value(c.row));
		case "percentOfCol": return ratio(v, value(c.col));
		case "index": {
			const g = value([]), r = value(c.row), k = value(c.col);
			for (const x of [v, g, r, k]) if (err(x)) return x;
			if (v === null) return typeof g === "number" && typeof r === "number" && typeof k === "number" && r * k !== 0 ? 0 : null;
			if (typeof v !== "number" || typeof g !== "number" || typeof r !== "number" || typeof k !== "number") return null;
			return r * k === 0 ? "#DIV/0!" : (v * g) / (r * k);
		}
		case "percentOfParentRow": return ratio(v, value([...c.row.slice(0, -1), ...c.col]));
		case "percentOfParentCol": return ratio(v, value([...c.row, ...c.col.slice(0, -1)]));
		case "percentOfParent": {
			// The base field's own item is the parent: lines above it (its total, the grand total) show nothing.
			if (at < 0) return null;
			const deeper = s.order.slice(s.order.indexOf(s.base) + 1);
			return ratio(v, value(without(deeper)));
		}
		case "percent": case "difference": case "percentDiff": {
			if (!mine) return null;
			const baseItem = s.item === "previous" ? items[pos - 1] : s.item === "next" ? items[pos + 1] : s.item;
			// The first item has none before it (the last none after): it's its own base.
			const own = !baseItem || baseItem === mine;
			if (own && s.as !== "percent") return null;
			if (!own && s.shown && !s.shown(line.map(([f, x]): [number, El] => [f, f === s.base ? baseItem : x]))) return "#N/A";
			const b = own ? v : value(swap(baseItem));
			if (err(v)) return v;
			if (err(b)) return b;
			if (!own && v === null && b === null) return s.as === "difference" ? 0 : "#NULL!";
			if (s.as === "difference") return (typeof v === "number" ? v : 0) - (typeof b === "number" ? b : 0);
			if (b === null || typeof b !== "number") return null;
			if (v === null) return "#NULL!";
			if (typeof v !== "number") return null;
			if (b === 0) return "#DIV/0!";
			return s.as === "percent" ? v / b : (v - b) / b;
		}
		case "runTotal": case "percentOfRunningTotal": {
			if (!mine) return null;
			let sum = 0;
			for (const it of items.slice(0, pos + 1)) { const x = value(swap(it)); if (err(x)) return x; if (typeof x === "number") sum += x; }
			if (s.as === "runTotal") return sum;
			// Of the total over them, which for a largest or smallest value isn't their sum: the nearest the table shows, or
			// the grand total.
			// Beside items of fields inside it there's no such total, and it's their sum.
			let total: number | string | null = null;
			if (line[line.length - 1]?.[0] === s.base) {
				let over = line.slice(0, -1);
				while (over.length && s.shown && !s.shown(over)) over = over.slice(0, -1);
				total = value(s.axis === "row" ? [...over, ...c.col] : [...c.row, ...over]);
			}
			else for (const it of items) { const x = value(swap(it)); if (err(x)) return x; if (typeof x === "number") total = Number(total) + x; }
			return total === null ? null : ratio(sum, total);
		}
		case "rankAscending": case "rankDescending": {
			if (!mine) return null;
			if (err(v)) return v;
			if (typeof v !== "number") return null;
			const others = items.map((it) => value(swap(it))).filter((x): x is number => typeof x === "number");
			// After a tie, the next number: 1, 2, 2, 3.
			return 1 + new Set(others.filter((x) => (s.as === "rankAscending" ? x < v : x > v))).size;
		}
	}
	return v;
}

/** The block of cells a pivot table's source is, its headings first. */
function sourceBlock(source: PivotPlan["source"], wb: Workbook): { s: Sheet; r0: number; c0: number; r1: number; c1: number } | string {
	let sheet = source.sheet, ref = source.ref;
	if (source.name) {
		const t = (wb.tables ?? []).find((x) => x.name.toLowerCase() === source.name!.toLowerCase());
		const n = wb.names.find((x) => x.name.toLowerCase() === source.name!.toLowerCase() && x.scope === undefined);
		if (t) {
			sheet = t.sheet;
			// A table's data and its headers, without its totals.
			const [a, b] = t.ref.split(":");
			const end = /^([A-Z]+)(\d+)$/i.exec(b ?? a!)!;
			ref = `${a}:${end[1]}${Number(end[2]) - t.totalsRows}`;
		} else if (n) {
			const mm = /^'?(.+?)'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i.exec(n.formula.replace(/^=/, ""));
			if (!mm) return "its named range isn't one block of cells";
			sheet = mm[1]!.replace(/''/g, "'");
			ref = `${mm[2]}${mm[3]}:${mm[4]}${mm[5]}`;
		} else return `its source "${source.name}" isn't in the workbook. Change its source in Excel`;
	}
	const s = wb.sheets.find((x) => x.name.toLowerCase() === (sheet ?? "").toLowerCase());
	const mm = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(ref ?? "");
	// Its sheet was deleted: Excel keeps the pivot table's values but can't refresh it either.
	if (!s && sheet) return `the sheet it reads, ${sheet}, isn't in the workbook. Change its source in Excel`;
	if (!s || !mm) return "its cells can't be found";
	const c0 = colToIndex(mm[1]!), r0 = Number(mm[2]);
	return { s, r0, c0, c1: mm[3] ? colToIndex(mm[3]) : c0, r1: mm[4] ? Number(mm[4]) : r0 };
}

/** The rows of a cache whose data is in another workbook, by cache field, from that workbook's cells as they are now. */
export function awayRows(cache: Document, book: Workbook, date1904: boolean): AwayCell[][] | string {
	const src = kid(kid(cache.documentElement, "cacheSource"), "worksheetSource")!, at = (a: string) => { const v = src.getAttribute(a); return v ? unescapeText(v) : undefined; };
	const block = sourceBlock({ sheet: at("sheet"), ref: at("ref"), name: at("name") }, book);
	if (typeof block === "string") return block;
	const { s, r0, c0, r1, c1 } = block, cell = (r: number, c: number) => s.cells.get(`${indexToCol(c)}${r}`);
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField").filter((f) => f.getAttribute("formula") === null && f.getAttribute("databaseField") !== "0" && f.getAttribute("databaseField") !== "false").map((f) => unescapeText(f.getAttribute("name") ?? ""));
	const cols = headingIndexes(Array.from({ length: c1 - c0 + 1 }, (_, i) => headingOf(cell(r0, c0 + i))), fields), lost = cols.indexOf(-1);
	if (lost >= 0) return `its column ${fields[lost]} was renamed or removed`;
	if (r1 <= r0) return "its data has no rows";
	const shift = (book.date1904 ? 1462 : 0) - (date1904 ? 1462 : 0);
	return Array.from({ length: r1 - r0 }, (_, i) => cols.map((c): AwayCell => {
		const x = cell(r0 + 1 + i, c0 + c), v = x?.value ?? null, date = typeof v === "number" && v >= 0 && isDateFormat(book.styles?.[x?.style ?? 0]?.fmt ?? "");
		return { v: date ? v + shift : v, ...(x?.error ? { error: true } : {}), ...(date ? { date } : {}) };
	}));
}

/** The records a pivot table summarises, by cache field, from the workbook's cells as they are now. */
function records(plan: PivotPlan, wb: Workbook): PivotRecord[] | string {
	const block = sourceBlock(plan.source, wb);
	if (typeof block === "string") return block;
	const { s, r0, c0, r1, c1 } = block, cell = (r: number, c: number) => s.cells.get(`${indexToCol(c)}${r}`);
	// Its columns by heading, as the cache names them: as the cell shows it (a date, say), as Excel does.
	const heads = Array.from({ length: c1 - c0 + 1 }, (_, i) => headingOf(cell(r0, c0 + i)));
	const cols = headingIndexes(heads, plan.fields.map((f, i) => (plan.calc.has(i) || plan.from[i] !== i ? null : f)));
	if (cols.some((c, i) => c < 0 && !plan.calc.has(i) && plan.from[i] === i && (plan.keep.has(i) || plan.drop.has(i) || plan.axes.has(i) || plan.calcReads.has(i) || plan.cells.some((x) => x.fld === i)))) return "a column it summarises was renamed or removed";
	const out: PivotRecord[] = [];
	for (let r = r0 + 1; r <= r1; r++) {
		const rec: PivotRecord = [];
		cols.forEach((c, f) => {
			const at = c < 0 ? undefined : cell(r, c0 + c);
			rec.push(at?.value ?? null);
			if (at?.error) (rec.errors ??= new Set()).add(f);
		});
		out.push(rec);
	}
	return out;
}

/** How the source's cells show each field of dates, by its first number. */
function dateFormats(plan: PivotPlan, wb: Workbook): Map<number, string> {
	const block = sourceBlock(plan.source, wb), out = new Map<number, string>();
	if (typeof block === "string") return out;
	const { s, r0, c0, r1, c1 } = block, cell = (r: number, c: number) => s.cells.get(`${indexToCol(c)}${r}`);
	const cols = headingIndexes(Array.from({ length: c1 - c0 + 1 }, (_, i) => headingOf(cell(r0, c0 + i))), plan.fields.map((f, i) => (plan.calc.has(i) || plan.from[i] !== i ? null : f)));
	for (const f of plan.axes.keys()) {
		if (cols[f] === undefined || cols[f] < 0) continue;
		for (let r = r0 + 1; r <= r1; r++) {
			const at = cell(r, c0 + cols[f]);
			if (typeof at?.value !== "number") continue;
			const fmt = wb.styles?.[at.style ?? 0]?.fmt ?? "";
			if (isDateFormat(fmt)) out.set(f, fmt);
			break;
		}
	}
	return out;
}

/** A source column's heading as Excel names the field: the text its cell shows, and the bare value (a date's number),
 *  which Ingot named fields by before. */
export function headingOf(cell: { value: CellValue; text: string } | undefined): { text: string; raw: string } {
	const raw = cell?.value === null || cell?.value === undefined ? "" : String(cell.value);
	return { text: cell?.text || raw, raw };
}

/** Which heading a field of the cache is, or -1: the very same one before one that only differs by spaces around it. */
export function headingIndex(heads: { text: string; raw: string }[], field: string, not = new Set<number>()): number {
	const exact = field.toLowerCase(), want = exact.trim();
	const find = (is: (h: { text: string; raw: string }) => boolean) => heads.findIndex((h, i) => !not.has(i) && is(h));
	for (const is of [(h: { text: string }) => h.text.toLowerCase() === exact, (h: { text: string }) => h.text.trim().toLowerCase() === want, (h: { raw: string }) => h.raw.trim().toLowerCase() === want]) {
		const at = find(is);
		if (at >= 0) return at;
	}
	return -1;
}

/** Which heading each field is, or -1, no two of them the same one ("Amt" and "Amt " are two). Null fields have none. */
export function headingIndexes(heads: { text: string; raw: string }[], fields: (string | null)[]): number[] {
	const out = fields.map((f) => (f === null ? -1 : heads.findIndex((h) => h.text.toLowerCase() === f.toLowerCase())));
	const taken = new Set(out);
	fields.forEach((f, i) => { if (f !== null && out[i]! < 0) taken.add(out[i] = headingIndex(heads, f, taken)); });
	return out;
}

/** The records Excel last read, from the cache's own copy (to check Refresh against what Excel showed). */
async function cacheRecords(part: string, cache: Document, text: (p: string) => Promise<string | null>, relsOf: (p: string) => Promise<{ type: string; target: string }[]>, parseXml: ParseXml): Promise<PivotRecord[] | string> {
	const rel = (await relsOf(part)).find((r) => r.type.endsWith("/pivotCacheRecords"));
	const xml = rel ? await text(rel.target) : null;
	if (!xml) return "its cache has no records";
	const shared = kids(kid(cache.documentElement, "cacheFields"), "cacheField").map((f) => Array.from(kid(f, "sharedItems")?.childNodes ?? []).filter((n): n is El => n.nodeType === 1));
	const value = (el: El, f: number): CellValue => {
		if (el.localName === "x") { const it = shared[f]?.[num(el.getAttribute("v"))]; return it ? value(it, f) : null; }
		const v = el.getAttribute("v");
		switch (el.localName) {
			case "n": return Number(v);
			case "s": case "e": return v === null ? null : unescapeText(v);
			case "b": return v === "1" || v === "true";
			case "d": { const t = Date.parse(`${(v ?? "").replace(/Z$/, "")}Z`) / 86400000 + 25569; return t < 61 ? t - 1 : t; }
			default: return null;
		}
	};
	// Each record has a value for each field read from the cells; fields made by grouping have none.
	const db = kids(kid(cache.documentElement, "cacheFields"), "cacheField").map((f, i) => (f.getAttribute("databaseField") === "0" ? -1 : i)).filter((i) => i >= 0);
	return kids(parseXml(xml).documentElement, "r").map((r) => {
		const out: PivotRecord = [];
		Array.from(r.childNodes).filter((n): n is El => n.nodeType === 1).forEach((el, k) => {
			const f = db[k];
			if (f === undefined) return;
			out[f] = value(el, f);
			if ((el.localName === "x" ? shared[f]?.[num(el.getAttribute("v"))] : el)?.localName === "e") (out.errors ??= new Set()).add(f);
		});
		return out;
	});
}

export interface RefreshReport {
	tables: number;
	changed: number;
	/** Items new since Excel last refreshed, which need rows or columns of their own. */
	newItems: string[];
	/** Pivot tables left as they were, with why. */
	skipped: string[];
	/** Items a value or top-10 filter now shows or hides, which Excel lays out again when it refreshes. */
	refiltered: string[];
	/** Pivot tables laid out again, with rows or columns added or gone. */
	relaid: string[];
	/** Pivot tables that changed and whose chart couldn't be drawn from them again. */
	charts: string[];
}

/** A record's value of a field, to look up what was found for the same one before. */
const valueKey = (plan: PivotPlan, f: number, rec: PivotRecord) => { const from = plan.from[f]!, v = rec[from] ?? null; return `${rec.worked ? "calculated " : ""}${rec.errors?.has(from) ? "error" : typeof v}${String(v)}`; };

/** The records a pivot table keeps, those its filters pass, and how a value of them is summarised. */
function evaluate(plan: PivotPlan, rows: PivotRecord[]): { kept: PivotRecord[]; lines: AxisRecords; bare: [boolean, boolean]; refiltered: string[]; summary: (fld: number, fn: Fn, recs: PivotRecord[]) => Value; why?: string } {
	const refiltered: string[] = [];
	const memo = new Map<string, boolean>();
	const isOne = (f: number, rec: PivotRecord, items: El[]) => {
		const key = `${f}|${valueKey(plan, f, rec)}`;
		let is = memo.get(key);
		if (is === undefined) memo.set(key, is = items.some((it) => plan.is(f, rec, it)));
		return is;
	};
	const own = plan.items;
	const passes = (rec: PivotRecord, on: (f: number) => boolean) => [...plan.keep].every(([f, items]) => !on(f) || isOne(f, rec, items)) && ![...plan.drop].some(([f, items]) => on(f) && isOne(f, rec, items));
	let why: string | null = null;
	if (own) {
		const axes = own.axes.map((f) => {
			const memoKey = new Map<string, string>();
			const key = (rec: PivotRecord) => {
				const v = valueKey(plan, f, rec);
				let k = memoKey.get(v);
				if (k === undefined) { const i = plan.axes.get(f)!.findIndex((it) => plan.is(f, rec, it)); memoKey.set(v, k = i < 0 ? `new ${v.toLowerCase()}` : String(i)); }
				return k;
			};
			return { field: f, from: plan.from[f]!, key, shows: (rec: PivotRecord) => passes(rec, (g) => g === f), calcShown: (at: number) => own.shown(f, at), name: (at: number) => itemText(plan.axes.get(f)![at]!) };
		});
		// A calculated field goes by a calculated item's own value of each field it reads: as the table summarises it when
		// it's one of its values, its sum when it isn't.
		const reads = [...plan.calcReads], readFn = reads.map((f) => plan.values.find((v) => v.fld === f)?.fn ?? "sum");
		// Data with an item of the same name now: Excel can't have both.
		const taken = own.list.find((it) => { const n = itemText(plan.axes.get(it.field)![it.at]!).trim().toLowerCase(), at = plan.from[it.field]!; return rows.some((rec) => typeof rec[at] === "string" && rec[at].trim().toLowerCase() === n); });
		const made = taken ? `its data has an item with the name of its calculated item "${itemText(plan.axes.get(taken.field)![taken.at]!)}"` : calcRows(own.list, axes, rows, rows.filter((rec) => passes(rec, (f) => !own.order.includes(f))), plan.values.length + reads.length, (d, recs) => (d < plan.values.length ? summaryOf(plan.values[d]!.fld, plan.values[d]!.fn, recs) : summaryOf(reads[d - plan.values.length]!, readFn[d - plan.values.length]!, recs)));
		if (typeof made === "string") why = made;
		else {
			for (const rec of made) for (const [i, f] of reads.entries()) {
				const v = rec.worked![plan.values.length + i] ?? null, at = plan.from[f]!;
				rec[at] = v;
				if (typeof v === "string") (rec.errors ??= new Set()).add(at);
			}
			rows = [...rows, ...made];
		}
	}
	let kept = rows.filter((rec) => [...plan.keep].every(([f, items]) => (rec.worked && !own!.order.includes(f)) || isOne(f, rec, items)) && ![...plan.drop].some(([f, items]) => !(rec.worked && !own!.order.includes(f)) && isOne(f, rec, items)) && plan.tests.every((t) => t.ok(rec)));
	function summary(fld: number, fn: Fn, recs: PivotRecord[]): Value {
		if (!own || plan.calc.has(fld)) return summaryOf(fld, fn, recs);
		const d = plan.values.findIndex((v) => v.fld === fld && v.fn === fn), worked = recs.filter((r) => r.worked);
		return worked.length ? withWorked(fn, summaryOf(fld, fn, recs.filter((r) => !r.worked)), worked.map((r) => r.worked![d] ?? null)) : summaryOf(fld, fn, recs);
	}
	function summaryOf(fld: number, fn: Fn, recs: PivotRecord[]): Value {
		const c = plan.calc.get(fld);
		// It has a value where a row and a column have no data together, too.
		if (c) return c(recs);
		const f = plan.from[fld]!;
		const bad = recs.find((rec) => rec.errors?.has(f))?.[f];
		return summarise(fn, recs.map((rec) => rec[f] ?? null), typeof bad === "string" ? bad : null);
	}
	// Value and top-10 filters: each item's total within the items outside it, then only the items that pass. One on a row
	// field leaves the columns their lines, even those it leaves nothing in, and one on a column field the rows theirs.
	const lines: AxisRecords = [kept, kept];
	for (const axis of [0, 1] as const) if (plan.layout[axis]!.order.some((f) => plan.full.has(f))) {
		const more = emptyLines(plan, plan.layout[axis]!.order, rows, kept);
		if (typeof more === "string") why ??= more;
		else lines[axis] = [...kept, ...more];
	}
	// Rows (or columns) that one on a field inside another leaves none of have no grand total either.
	const bare: [boolean, boolean] = [false, false];
	for (const vf of plan.valueFilters) {
		const itemKey = (f: number, rec: PivotRecord) => {
			const k = (plan.axes.get(f) ?? []).findIndex((it) => plan.is(f, rec, it));
			// One the pivot table doesn't have yet goes by its value, the same in a calculated item's row.
			return k < 0 ? `${f}:+${valueKey(plan, f, rec).replace(/^calculated /, "")}` : `${f}:${k}`;
		};
		const pathOf = (rec: PivotRecord) => {
			return [...vf.parents, vf.f].map((f) => itemKey(f, rec));
		};
		const groups = new Map<string, Map<string, PivotRecord[]>>(), axis = plan.layout[1]!.order.includes(vf.f) ? 1 : 0, counted = new Set(kept);
		// Every item its lines have so far: one the filters before it left nothing in counts as 0.
		for (const rec of lines[axis]) {
			const path = pathOf(rec), parent = path.slice(0, -1).join(","), own = path.join(",");
			if (!groups.has(parent)) groups.set(parent, new Map());
			const g = groups.get(parent)!;
			if (!g.has(own)) g.set(own, []);
			if (counted.has(rec)) g.get(own)!.push(rec);
		}
		const passing = new Set<string>(), failing = new Set<string>();
		for (const g of groups.values()) {
			const keys = [...g.keys()];
			const ok = vf.pass(keys.map((k) => (g.get(k)!.length ? summary(vf.fld, vf.fn, g.get(k)!) : 0)));
			keys.forEach((k, i) => (ok[i] ? passing : failing).add(k));
		}
		const stays = (rec: PivotRecord) => !failing.has(pathOf(rec).join(","));
		kept = kept.filter(stays);
		const had = lines[axis].length;
		lines[axis] = lines[axis].filter(stays);
		if (had && !lines[axis].length) bare[axis] = vf.parents.length > 0;
		// Items that pass now and aren't shown, or are shown and don't pass: Excel lays them out again.
		const label = (key: string) => {
			const [f, k] = key.split(",").at(-1)!.split(":").map(Number) as [number, number];
			const el = plan.axes.get(f)?.[k];
			return `${plan.fields[f]}: ${el ? itemText(el) : "(blank)"}`;
		};
		for (const k of passing) if (!vf.shown.has(k) && !k.includes(":+") && !k.split(",").slice(0, -1).some((p) => vf.closed.has(p))) refiltered.push(`${label(k)} (now passes its filter)`);
		for (const k of vf.shown) if (!passing.has(k)) refiltered.push(`${label(k)} (no longer passes its filter)`);
	}
	return { kept, lines, bare, refiltered, summary, ...(why ? { why } : {}) };
}

/** The total of a pivot table's value number `d` over some records. */
function valueTotal(def: Document, summary: ReturnType<typeof evaluate>["summary"]): (d: number, recs: PivotRecord[]) => CellValue {
	const data = kids(kid(def.documentElement, "dataFields"), "dataField");
	return (d, recs) => summary(num(data[d]?.getAttribute("fld")), (data[d]?.getAttribute("subtotal") ?? "sum") as Fn, recs);
}

/** The records that give a pivot table's rows their lines, and its columns theirs. */
export type AxisRecords = [PivotRecord[], PivotRecord[]];

/** Which records a pivot table's label, value and top-10 filters keep the row lines of, and the column lines, for one being made. */
export function filteredRecords(def: Document, cache: Document, rows: PivotRecord[], date1904: boolean): AxisRecords | string {
	const plan = pivotPlan("", def, cache, date1904);
	if (typeof plan === "string") return plan;
	const got = evaluate(plan, rows);
	return got.kept.length ? got.lines : [[], []];
}

const ERRORS = new Set(["#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"]);
const sameValue = (a: CellValue, b: CellValue) => a === b || (typeof a === "number" && typeof b === "number" && sameNumber(a, b));

/** A line for each of an axis's items that have no data together, in the fields that show those, before value filters:
 *  they go by them as by 0. A label filter on the axis has them too. */
function emptyLines(plan: PivotPlan, order: number[], rows: PivotRecord[], kept: PivotRecord[]): PivotRecord[] | string {
	const first = order.findIndex((f) => plan.full.has(f));
	if (plan.items) return "it shows items with no data, and has calculated items and a label, value or date filter";
	if (order.slice(first).some((f) => plan.full.get(f) === "grouped" || plan.from[f] !== f)) return "it shows items with no data in grouped rows or columns, with a label, value or date filter";
	const lists = order.map((f) => {
		const values: { v: CellValue; error: boolean }[] = [], at = new Map<string, number>();
		const recOf = (v: CellValue, error: boolean) => { const rec: PivotRecord = plan.fields.map((_, g) => (g === f ? v : null)); if (error) rec.errors = new Set([f]); rec.empty = true; return rec; };
		const els = plan.axes.get(f) ?? [];
		for (const el of els) values.push({ v: itemValue(el, plan.date1904), error: el.localName === "e" });
		for (const rec of rows) {
			const key = valueKey(plan, f, rec);
			if (at.has(key)) continue;
			let k = els.findIndex((el) => plan.is(f, rec, el));
			// The data's own value stands for its item, to the last digit.
			if (k < 0) k = values.push({ v: rec[f] ?? null, error: !!rec.errors?.has(f) }) - 1;
			else values[k] = { v: rec[f] ?? null, error: !!rec.errors?.has(f) };
			at.set(key, k);
		}
		const shows = (rec: PivotRecord) => {
			const keep = plan.keep.get(f), drop = plan.drop.get(f);
			return (!keep || keep.some((el) => plan.is(f, rec, el))) && !drop?.some((el) => plan.is(f, rec, el)) && plan.tests.every((t) => t.f !== f || t.ok(rec));
		};
		return { values, at, list: values.flatMap(({ v, error }, k) => (shows(recOf(v, error)) ? [k] : [])) };
	});
	const leaves = new Map(kept.map((rec) => { const p = order.map((f, L) => lists[L]!.at.get(valueKey(plan, f, rec))!); return [p.join(","), p]; }));
	const all = withEmpty([...leaves.values()], order.map((f, L) => ({ all: plan.full.has(f), list: lists[L]!.list })));
	if (all.length > 1e5) return "it shows too many items with no data";
	return all.filter((p) => !leaves.has(p.join(","))).map((p) => {
		const rec: PivotRecord = plan.fields.map(() => null);
		p.forEach((k, L) => { const { v, error } = lists[L]!.values[k]!; rec[order[L]!] = v; if (error) (rec.errors ??= new Set()).add(order[L]!); });
		rec.empty = true;
		return rec;
	});
}

/** Whether a pivot table's lines are just those its records need: none new, and none whose items no longer occur.
 *  `laid`: once it's laid out, when a field that shows its items with no data has lines for those too. */
function sameLines(plan: PivotPlan, lines: AxisRecords, laid = false): boolean {
	return plan.layout.every(({ order, paths, closed, empties }, axis) => {
		if (!order.length) return true;
		const memo = order.map(() => new Map<string, number>());
		const need = new Set<string>();
		for (const rec of lines[axis]!) {
			const at = order.map((f, k) => {
				const key = valueKey(plan, f, rec);
				let x = memo[k]!.get(key);
				if (x === undefined) memo[k]!.set(key, x = (plan.axes.get(f) ?? []).findIndex((it) => plan.is(f, rec, it)));
				return x;
			});
			for (let k = 1; k <= at.length; k++) {
				need.add(at.slice(0, k).join(","));
				if (closed[k - 1]!.has(at[k - 1]!)) break;
			}
		}
		return (need.size === paths.size || (laid && empties)) && [...need].every((p) => paths.has(p));
	});
}

/** Whether a field that shows its items with no data has no line for one of them: a filter that left it out shows it again. */
const lacksEmpty = (plan: PivotPlan): boolean => plan.layout.some(({ order, paths, closed, every }) => every.some((xs, k) => !!xs?.length &&
	(k ? [...paths].filter((p) => { const at = p.split(","); return at.length === k && !at.some((x, i) => closed[i]!.has(Number(x))); }) : [""]).some((p) => xs.some((x) => !paths.has(k ? `${p},${x}` : x))) && order.length > 0));

/** Whether rows or columns its filters leave none of have a grand total they shouldn't, or the reverse: which filter took
 *  the last of them says, and that can change while they're empty. */
function grandMoves(def: Document, lines: AxisRecords, bare: [boolean, boolean]): boolean {
	const root = def.documentElement;
	return !!kid(root, "filters") && ([["rowFields", "rowItems", "rowGrandTotals"], ["colFields", "colItems", "colGrandTotals"]] as const).some(([fields, items, grand], axis) =>
		!lines[axis]!.length && kids(kid(root, fields), "field").some((f) => Number(f.getAttribute("x")) >= 0) && !/^(0|false)$/.test(root.getAttribute(grand) ?? "") &&
		kids(kid(root, items), "i").some((i) => i.getAttribute("t") === "grand") === bare[axis]);
}

/** A sheet with a pivot table whose protection keeps pivot tables as they are, if there is one. */
export function lockedPivots(wb: Workbook): Sheet | undefined {
	return wb.sheets.find((s) => s.protection && !s.protection.allowed.has("pivotTables") && wb.pivots?.some((p) => p.sheet === s.name));
}

/** A filter on a row or column field that hides only the blank goes once its data has no blanks, as Excel clears it: items
 *  that are new are shown then. (One that hides any other item stays, even when that item has gone.) */
function clearBlankFilters(def: Document, cache: Document, rows: PivotRecord[], sliced: Set<string>): boolean {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	const on = (it: El) => /^(1|true)$/.test(it.getAttribute("h") ?? "");
	let any = false;
	for (const [f, pf] of kids(kid(def.documentElement, "pivotFields"), "pivotField").entries()) {
		const axis = pf.getAttribute("axis"), cf = fields[f];
		if ((axis !== "axisRow" && axis !== "axisCol") || !cf || kid(cf, "fieldGroup") || sliced.has(cf.getAttribute("name") ?? "")) continue;
		const out = kids(kid(pf, "items"), "item").filter(on);
		if (out.length !== 1 || Array.from(kid(cf, "sharedItems")?.childNodes ?? []).filter((n) => n.nodeType === 1)[num(out[0]!.getAttribute("x"))]?.nodeName.replace(/^.*:/, "") !== "m") continue;
		if (rows.some((r) => keyOf(r[f] ?? null) === keyOf(null))) continue;
		out[0]!.removeAttribute("h");
		any = true;
	}
	return any;
}

/** The workbook with every pivot table's values worked out again from its cells (Excel's Refresh All), or only those of
 *  the pivot table whose part is `only` (`sorted`: it has to end up in the order of its values). Those whose parts are in `must` are laid out again if they need it, or it throws.
 *  `cache`: only those on that cache. `away`: caches in other workbooks that are done, or why they can't be read. */
export async function refreshPivots(bytes: Uint8Array, parseXml: ParseXml, serialize: SerializeXml, opts: { apart?: ReadonlySet<string>; fromCache?: boolean; only?: string; must?: Set<string>; sorted?: boolean; cache?: string; away?: Map<string, string | null> } = {}): Promise<{ bytes: Uint8Array; report: RefreshReport }> {
	const zip = await JSZip.loadAsync(bytes);
	const wb = await readWorkbook(bytes, parseXml);
	const report: RefreshReport = { tables: 0, changed: 0, newItems: [], skipped: [], refiltered: [], relaid: [], charts: [] };
	const text = async (path: string) => {
		const f = Object.keys(zip.files).find((n) => n.toLowerCase() === path.toLowerCase());
		return f ? (await zip.file(f)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	const relsOf = async (part: string) => {
		const x = await text(relsPath(part));
		return x ? Array.from(parseXml(x).getElementsByTagNameNS("*", "Relationship")).map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	const wbXml = await text("xl/workbook.xml");
	if (!wbXml) return { bytes, report };
	const wbRels = await relsOf("xl/workbook.xml");
	const edits: CellEdit[] = [];
	const caches = new Set<string>();
	const write = (path: string, x: string) => zip.file(Object.keys(zip.files).find((n) => n.toLowerCase() === path.toLowerCase()) ?? path, x);
	/** The items given to pivot tables still to be laid out with them: their fields, and places in those. */
	const ahead = new Map<string, [number, number][]>();
	const markAhead = (path: string, def: Document) => { for (const [f, k] of ahead.get(path.toLowerCase()) ?? []) AHEAD.add(itemsOfField(def, f)[k]!); return def; };
	/** The other pivot tables that use a cache, each with its definition. */
	const sharersOf = async (cachePath: string, not: string) => {
		const out: { path: string; def: Document }[] = [];
		for (const n of Object.keys(zip.files)) {
			const own = /^(.*\/)_rels\/([^/]+)\.rels$/i.exec(n);
			if (!own || !/pivotTables\/_rels\//i.test(n)) continue;
			const path = own[1]! + own[2]!;
			if (path.toLowerCase() === not.toLowerCase() || !(await relsOf(path)).some((r) => r.type.endsWith("/pivotCacheDefinition") && r.target.toLowerCase() === cachePath.toLowerCase())) continue;
			const x = await text(path);
			if (x) out.push({ path, def: markAhead(path, parseXml(x)) });
		}
		return out;
	};
	/** The cache without its copy of the records, which Excel reads again from the cells when it opens the file. */
	const dropRecords = async (path: string, cache: Document, count: number) => {
		const root = cache.documentElement;
		for (const a of Array.from(root.attributes)) if (a.localName === "id" && a.name.includes(":") && a.name !== "xr:uid") root.removeAttributeNode(a);
		root.setAttribute("saveData", "0");
		root.setAttribute("refreshOnLoad", "1");
		root.setAttribute("recordCount", String(count));
		const relsX = await text(relsPath(path));
		if (!relsX) return;
		const rels = parseXml(relsX);
		for (const r of Array.from(rels.getElementsByTagNameNS("*", "Relationship"))) {
			if (!(r.getAttribute("Type") ?? "").endsWith("/pivotCacheRecords")) continue;
			const target = resolveTarget(path, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase();
			const name = Object.keys(zip.files).find((n) => n.toLowerCase() === target);
			if (name) zip.remove(name);
			const types = parseXml((await text("[Content_Types].xml")) ?? "<Types/>");
			for (const o of Array.from(types.getElementsByTagNameNS("*", "Override"))) if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === target) o.parentNode?.removeChild(o);
			write("[Content_Types].xml", serialize(types));
			r.parentNode?.removeChild(r);
		}
		if (rels.getElementsByTagNameNS("*", "Relationship").length) write(relsPath(path), serialize(rels));
		else { const name = Object.keys(zip.files).find((n) => n.toLowerCase() === relsPath(path).toLowerCase()); if (name) zip.remove(name); }
	};
	/** Items new to a pivot table's cache, listed in the slicers on their fields too, picked as the rest are. */
	const addSlicerItems = async (plan: PivotPlan, tables: { def: El; tab: string }[], added: Map<number, number[]>) => {
		for (const n of added.size ? Object.keys(zip.files).filter((x) => /^xl\/slicerCaches\/[^/]+\.xml$/i.test(x)) : []) {
			const doc = parseXml((await text(n))!), root = doc.documentElement;
			const f = plan.fields.indexOf(unescapeText(root.getAttribute("sourceName") ?? "")), xs = added.get(f);
			const items = Array.from(root.getElementsByTagNameNS("*", "items"))[0];
			const links = Array.from(root.getElementsByTagNameNS("*", "pivotTable"));
			const of = tables.find(({ def, tab }) => links.some((p) => p.getAttribute("tabId") === tab && p.getAttribute("name") === def.getAttribute("name")));
			if (!xs || !items || !of) continue;
			const listed = kids(kid(kids(kid(of.def, "pivotFields"), "pivotField")[f], "items"), "item");
			const page = kids(kid(of.def, "pageFields"), "pageField").find((p) => num(p.getAttribute("fld")) === f)?.getAttribute("item") ?? null;
			for (const x of xs) {
				// Picked when its pivot table shows it: a filter leaves new items out.
				const at = listed.findIndex((it) => it.getAttribute("x") === String(x)), picked = page !== null ? Number(page) === at : !/^(1|true)$/.test(listed[at]?.getAttribute("h") ?? "");
				const i = doc.createElementNS(items.namespaceURI, "i");
				i.setAttribute("x", String(x));
				if (picked) i.setAttribute("s", "1");
				items.appendChild(i);
			}
			items.setAttribute("count", String(kids(items, "i").length));
			write(n, serialize(doc));
		}
	};
	/** The formats kept with pivot tables laid out again, by sheet, and the list they're in. */
	const formats: [string, Map<string, CellFormat>][] = [];
	const ruled: [string, Map<string, string>][] = [], merged: [string, NonNullable<Relaid["merges"]>][] = [];
	const dxfsOf = async () => {
		const rel = wbRels.find((x) => x.type.endsWith("/styles")), xml = rel ? await text(rel.target) : null;
		return xml ? kids(kid(parseXml(xml).documentElement, "dxfs"), "dxf") : [];
	};
	const codesOf = async () => {
		const rel = wbRels.find((x) => x.type.endsWith("/styles")), xml = rel ? await text(rel.target) : null;
		return new Map((xml ? kids(kid(parseXml(xml).documentElement, "numFmts"), "numFmt") : []).map((f) => [Number(f.getAttribute("numFmtId")), f.getAttribute("formatCode") ?? "General"]));
	};
	const sheets = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "sheet"));
	const partOf = (s: El) => { const rid = s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? s.getAttribute("r:id"); return wbRels.find((r) => r.id === rid)?.target; };
	/** The sheet a pivot table's part is on, by the number slicers know it by. */
	const tabOf = async (path: string) => {
		for (const s of sheets) {
			const part = partOf(s);
			if (part && (await relsOf(part)).some((r) => r.type.endsWith("/pivotTable") && r.target.toLowerCase() === path.toLowerCase())) return s.getAttribute("sheetId") ?? "";
		}
		return "";
	};
	/** The fields a pivot table's slicers and timelines are for. */
	const slicersOf = async (name: string, tab: string) => {
		const out = new Set<string>();
		for (const n of Object.keys(zip.files)) {
			if (!/^xl\/(slicerCaches|timelineCaches)\/[^/]+\.xml$/i.test(n)) continue;
			const root = parseXml((await text(n))!).documentElement;
			if (Array.from(root.getElementsByTagNameNS("*", "pivotTable")).some((p) => p.getAttribute("tabId") === tab && unescapeText(p.getAttribute("name") ?? "") === name)) out.add(unescapeText(root.getAttribute("sourceName") ?? ""));
		}
		return out;
	};
	/** Groups moved in a cache that other pivot tables show too, and those still to be laid out again. */
	const moving = new Map<string, { groups: MovedGroups; left: Set<string> }>();
	let ended = false;
	for (const s of sheets) {
		const part = partOf(s);
		const sheetName = s.getAttribute("name") ?? "";
		const here = wb.sheets.find((x) => x.name === sheetName);
		if (!part || !here) continue;
		for (const r of (await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable") && (!opts.only || x.target.toLowerCase() === opts.only.toLowerCase()))) {
			let defXml = await text(r.target);
			const cacheRel = (await relsOf(r.target)).find((x) => x.type.endsWith("/pivotCacheDefinition"));
			let cacheXml = cacheRel ? await text(cacheRel.target) : null;
			if (!defXml || !cacheXml || (opts.cache && cacheRel!.target.toLowerCase() !== opts.cache.toLowerCase())) continue;
			const elsewhere = opts.away?.get(cacheRel!.target.toLowerCase());
			if (elsewhere === null) continue;
			report.tables++;
			let def = markAhead(r.target, parseXml(defXml)), cache = parseXml(cacheXml);
			if (elsewhere !== undefined) { report.skipped.push(`${unescapeText(def.documentElement.getAttribute("name") ?? "PivotTable")}: ${elsewhere}`); continue; }
			const own = await slicersOf(unescapeText(def.documentElement.getAttribute("name") ?? ""), s.getAttribute("sheetId") ?? "");
			const first = pivotPlan(sheetName, def, cache, wb.date1904, own);
			const cant = (why: string) => { if (opts.must?.has(r.target)) throw new Error(`This slicer's field is a row or column of its pivot table, which Ingot can't lay out again: ${why}. Use the slicer in Excel.`); };
			if (typeof first === "string") { cant(first); report.skipped.push(`${sheetName}: ${first}`); continue; }
			let plan = first;
			const replan = () => { const p = pivotPlan(sheetName, def, cache, wb.date1904, own); if (typeof p === "string") throw new Error(`${sheetName}: ${p}`); return p; };
			const rows = opts.fromCache ? await cacheRecords(cacheRel!.target, cache, text, relsOf, parseXml) : records(plan, wb);
			if (typeof rows === "string") { cant(rows); report.skipped.push(`${plan.name}: ${rows}`); continue; }
			if (growEnds(cache, rows)) {
				cacheXml = serialize(cache);
				write(cacheRel!.target, cacheXml);
				ended = true;
				plan = replan();
			}
			// Groups by year get the years that are new, as Excel's Refresh gives them; undone with the rest if it can't be laid out.
			const sharing = await sharersOf(cacheRel!.target, r.target);
			const sliced = new Set<string>();
			for (const n of Object.keys(zip.files)) if (/^xl\/slicerCaches\/[^/]+\.xml$/i.test(n)) sliced.add(parseXml((await text(n))!).documentElement.getAttribute("sourceName") ?? "");
			const defs = [def, ...sharing.map((x) => x.def)], key = cacheRel!.target.toLowerCase(), skip = (name: string) => sliced.has(name);
			// Groups moved for another pivot table: this one's cells still show them as they were.
			let move = moving.get(key);
			const was = move ? markMoved(cache, move.groups) : null;
			const joined = new Set<string>();
			const joint = opts.apart?.has(key) ? undefined : (shown: number[]) => { for (const i of shown) joined.add(sharing[i - 1]!.path); };
			const regrouped = growNumbers(cache, defs, rows, wb.date1904 ?? false, skip, joint), blanks = admitBlanks(cache, defs, rows, wb.date1904 ?? false, skip, joint);
			const renamed = was || regrouped || blanks.size ? new Map([...(was ?? []), ...(regrouped ?? []), ...blanks]) : undefined;
			if (renamed) plan = replan();
			const grown = growPicked(cache, [def, ...sharing.map((x) => x.def)], rows, wb.date1904 ?? false);
			if (grown.size) plan = replan();
			if (growYears(cache, [def, ...sharing.map((x) => x.def)], rows, wb.date1904, (name) => sliced.has(name))) plan = replan();
			if (joined.size) moving.set(key, move = { groups: movedGroups(cache, renamed!), left: new Set([...(move?.left ?? []), ...joined, r.target]) });
			if (clearBlankFilters(def, cache, rows, sliced)) { defXml = serialize(def); plan = replan(); }
			let got = evaluate(plan, rows);
			if (got.why) { cant(got.why); report.skipped.push(`${plan.name}: ${got.why}`); continue; }
			// Excel goes on to another item there, one of its own choosing.
			const gone = got.kept.length || !rows.length ? undefined : [...plan.picked].find(([f, it]) => !rows.some((rec) => plan.is(f, rec, it)));
			if (gone) { report.skipped.push(`${plan.name}: the item picked in its filter, ${itemText(gone[1])}, isn't in its data any more. Pick another in Excel`); continue; }
			// Rows or columns to add or drop: laid out again, as Excel's Refresh does, where Ingot can.
			let moved: Map<string, { value: CellValue; style: number }> | null = null;
			const same = sameLines(plan, got.lines) && !grandMoves(def, got.lines, got.bare);
			const lacks = same && lacksEmpty(plan);
			if (rows.length && (!same || lacks || renamed?.size || grown.size || def.getElementsByTagNameNS("*", "autoSortScope").length)) {
				const others = (await Promise.all((await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable") && x.target !== r.target).map((x) => text(x.target)))).flatMap((x) => (x ? pivotAreas(parseXml(x)) : []));
				const codes = kids(kid(def.documentElement, "dataFields"), "dataField").some((d) => Number(d.getAttribute("numFmtId")) > 163) ? await codesOf() : new Map<number, string>();
				const re = relayPivot({ def, cache, plan, recs: got.kept, lines: got.lines, bare: got.bare, dates: () => dateFormats(plan, wb), grew: grown.size > 0, numFmt: (id) => codes.get(id) ?? (id ? BUILTIN_FORMATS[id] : undefined), renamed, sheet: here, wb, others, sharing: sharing.map((x) => x.def), total: valueTotal(def, got.summary), parseXml, ...(def.getElementsByTagNameNS("*", "format").length ? { dxfs: await dxfsOf() } : {}), ...(def.getElementsByTagNameNS("*", "conditionalFormat").length || itemBreaks(def.documentElement) ? { sheetDoc: parseXml((await text(part)) ?? "<worksheet/>") } : {}) });
				if ("why" in re && opts.sorted) { report.skipped.push(re.why); continue; }
				if (("same" in re && re.same) || ("why" in re && same && !(lacks && re.over))) {
					// Sorted by a value, and in that order still (or in one Ingot can't tell).
					def = markAhead(r.target, parseXml(defXml));
					cache = parseXml(cacheXml);
					plan = replan();
					got = evaluate(plan, rows);
				} else if ("why" in re) {
					if (re.over && opts.must?.has(r.target)) throw new Error(re.why);
					cant(re.why);
					// As when its fields change, it isn't put over cells that have something in them.
					if (re.over) { report.skipped.push(`${plan.name}: ${re.why}`); continue; }
					// Laying it out may have begun to change these.
					def = markAhead(r.target, parseXml(defXml));
					cache = parseXml(cacheXml);
					plan = replan();
					got = evaluate(plan, rows);
				} else {
					// Until the last pivot table that shows them is laid out again, those gone stay listed.
					move?.left.delete(r.target);
					if (!move?.left.size) dropSpare(cache, defs);
					const next = pivotPlan(sheetName, def, cache, wb.date1904, own), fits = typeof next === "string" ? null : evaluate(next, rows);
					if (typeof next === "string" || !fits || !sameLines(next, fits.lines, true)) {
						// Never half done: it stays as it is, and the others are refreshed.
						const why = "its rows and columns couldn't be laid out again";
						move?.left.add(r.target);
						cant(why);
						report.skipped.push(`${plan.name}: ${why}`);
						continue;
					}
					plan = next;
					got = fits;
					await dropRecords(cacheRel!.target, cache, rows.length);
					write(r.target, serialize(def));
					write(cacheRel!.target, serialize(cache));
					ahead.delete(r.target.toLowerCase());
					for (const x of sharing) {
						write(x.path, serialize(x.def));
						ahead.set(x.path.toLowerCase(), plan.fields.flatMap((_, f) => itemsOfField(x.def, f).flatMap((it, k): [number, number][] => (AHEAD.has(it) ? [[f, k]] : []))));
					}
					for (const [f, xs] of grown) re.added.set(f, [...xs, ...(re.added.get(f) ?? [])]);
					if (re.added.size) {
						const tables = [{ def: def.documentElement, tab: s.getAttribute("sheetId") ?? "" }];
						for (const x of sharing) tables.push({ def: x.def.documentElement, tab: await tabOf(x.path) });
						await addSlicerItems(plan, tables, re.added);
					}
					moved = re.cells;
					if (re.formats) formats.push([sheetName, re.formats]);
					if (re.rules) ruled.push([part, re.rules]);
					if (re.merges) merged.push([sheetName, re.merges]);
					report.relaid.push(plan.name);
				}
			}
			const { kept, summary } = got;
			// Laid out again, it shows what they pick, or nothing where one inside leaves an item no lines.
			if (!moved) for (const t of got.refiltered) report.refiltered.push(t);
			// Items Excel doesn't know yet: Refresh in Excel gives them rows or columns.
			for (const [f, items] of plan.axes) {
				for (const rec of kept) {
					if (!items.some((it) => plan.is(f, rec, it))) {
						const v = rec[f] ?? null;
						const t = `${plan.fields[f]}: ${String(v ?? "(blank)")}`;
						if (!report.newItems.includes(t)) report.newItems.push(t);
					}
				}
			}
			for (const t of newLines(plan, got.lines)) if (!report.newItems.includes(t)) report.newItems.push(t);
			const memo = new Map<string, number | string | null>();
			const ids = new Map<El, number>();
			const id = (el: El) => { let n = ids.get(el); if (n === undefined) ids.set(el, n = ids.size); return n; };
			// The rows each item has, found once and not again for every cell.
			const having = new Map<string, PivotRecord[]>();
			const rowsOf = (match: [number, El][]): PivotRecord[] => {
				let least: PivotRecord[] = kept;
				for (const [f, it] of match) {
					const key = `${f}:${id(it)}`;
					let own = having.get(key);
					if (!own) having.set(key, own = kept.filter((rec) => plan.is(f, rec, it)));
					if (own.length < least.length) least = own;
				}
				return match.length ? least.filter((rec) => match.every(([f, it]) => plan.is(f, rec, it))) : kept;
			};
			const valueOf = (c: ValueCell, match: [number, El][]) => {
				const key = `${c.fld}|${c.fn}|${match.map(([f, it]) => `${f}:${id(it)}`).sort().join(",")}`;
				if (!memo.has(key)) memo.set(key, summary(c.fld, c.fn, rowsOf(match)) as number | string | null);
				return memo.get(key)!;
			};
			const failed = failedTotals(plan, (c) => (rowsOf(c.match).length ? valueOf(c, c.match) : null));
			for (const c of plan.cells) {
				let v = c.none ? null : c.show ? shownAs(c, c.show, (m) => valueOf(c, m)) : valueOf(c, c.match);
				if (typeof v !== "string" && !c.show && !c.none) v = failed(c) ?? v;
				if (plan.shows.error !== undefined && typeof v === "string" && v.startsWith("#")) v = plan.shows.error || null;
				else if (v === null && !c.show && plan.shows.empty !== undefined) v = plan.shows.empty;
				if (moved) { moved.get(c.ref)!.value = v; continue; }
				const was = here.cells.get(c.ref)?.value ?? null;
				if (sameValue(was, v)) continue;
				report.changed++;
				edits.push({ sheet: sheetName, ref: c.ref, value: v, ...(typeof v === "string" && v.startsWith("#") ? { error: true } : {}) });
			}
			for (const [ref, { value, style }] of moved ?? []) {
				const has = here.cells.get(ref), was = has?.value ?? null;
				const changed = !sameValue(was, value);
				if (changed) report.changed++;
				if (!changed && !has?.formula && (has?.style ?? here.blank?.get(ref) ?? 0) === style) continue;
				const error = typeof value === "string" && ERRORS.has(value) && plan.cells.some((c) => c.ref === ref);
				edits.push({ sheet: sheetName, ref, value, style, ...(error ? { error: true } : {}) });
			}
			if (cacheRel) caches.add(cacheRel.target);
		}
	}
	// Groups that several pivot tables show move for all of them, or for none.
	const stuck = [...moving].filter(([, m]) => m.left.size).map(([k]) => k);
	if (stuck.length) return refreshPivots(bytes, parseXml, serialize, { ...opts, apart: new Set([...(opts.apart ?? []), ...stuck]) });
	if (!edits.length && !report.relaid.length && !ended) return { bytes, report };
	const base = report.relaid.length || ended ? await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }) : bytes;
	let out = edits.length ? await applyEdits(base, edits, parseXml, serialize) : base;
	for (const [name, f] of formats) out = await applyCellFormats(out, name, f, parseXml, serialize);
	// The cache's own copy of the records is Excel's last; it reads the cells again on open.
	const z2 = await JSZip.loadAsync(out);
	for (const [path, places] of ruled) {
		const name = Object.keys(z2.files).find((n) => n.toLowerCase() === path.toLowerCase());
		if (!name) continue;
		const doc = parseXml((await z2.file(name)!.async("string")).replace(/^\uFEFF/, ""));
		placeRules(doc, places);
		z2.file(name, serialize(doc));
	}
	for (const c of caches) {
		const name = Object.keys(z2.files).find((n) => n.toLowerCase() === c.toLowerCase());
		if (!name) continue;
		const doc = parseXml((await z2.file(name)!.async("string")).replace(/^\uFEFF/, ""));
		doc.documentElement.setAttribute("refreshOnLoad", "1");
		z2.file(name, serialize(doc));
	}
	out = await z2.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
	for (const [name, m] of merged) out = await moveMerges(out, name, m.from, m.to, parseXml, serialize);
	const drawn = await followPivots(bytes, out, parseXml, serialize);
	report.charts.push(...drawn.left);
	return { bytes: drawn.bytes, report };
}

/** A calculated field's error in a column of totals, for the totals of the rows over it: Excel adds those from their rows,
 *  where other columns work the formula out from the sums. Rows with no data there don't count. */
function failedTotals(plan: PivotPlan, valueOf: (c: ValueCell) => Value): (c: ValueCell) => string | undefined {
	const found = new Map<string, string>(), place = (c: ValueCell, rows: number) => `${c.fld}|${c.col.map(([f, it]) => `${f}:${plan.axes.get(f)!.indexOf(it)}`).join(",")}|${c.row.slice(0, rows).map(([f, it]) => `${f}:${plan.axes.get(f)!.indexOf(it)}`).join(",")}`;
	const deep = Math.max(0, ...plan.cells.map((c) => c.col.length)), totals = plan.calc.size && deep ? plan.cells.filter((c) => plan.calc.has(c.fld) && !c.none && !c.show && c.col.length < deep) : [];
	for (const c of totals) {
		if (!c.row.length) continue;
		const v = valueOf(c);
		if (typeof v === "string" && v.startsWith("#")) for (let n = 0; n < c.row.length; n++) found.set(place(c, n), v);
	}
	return (c) => (found.size && plan.calc.has(c.fld) && c.col.length < deep ? found.get(place(c, c.row.length)) : undefined);
}

/** Items Excel knows that come together for the first time ("Region > Kind: East > B"), which need a line of their own.
 *  A collapsed item's inner items have none, and an item that's new itself is reported as one. */
function newLines(plan: PivotPlan, lines: AxisRecords): string[] {
	const out = new Set<string>();
	// Items a value filter picks are reported as that.
	const filtered = new Set(plan.valueFilters.map((v) => v.f));
	for (const [axis, { order, paths }] of plan.layout.entries()) {
		if (!order.length) continue;
		const open = new Set([...paths].map((p) => p.slice(0, Math.max(0, p.lastIndexOf(",")))));
		const memo = order.map(() => new Map<string, number>());
		const seen = new Set<string>();
		for (const rec of lines[axis]!) {
			const at = order.map((f, k) => {
				const key = valueKey(plan, f, rec);
				let x = memo[k]!.get(key);
				if (x === undefined) memo[k]!.set(key, x = (plan.axes.get(f) ?? []).findIndex((it) => plan.is(f, rec, it)));
				return x;
			});
			const whole = at.join(",");
			if (seen.has(whole)) continue;
			seen.add(whole);
			if (at.includes(-1)) continue;
			for (let k = 1; k <= order.length; k++) {
				if (k > 1 && !open.has(at.slice(0, k - 1).join(","))) break;
				if (paths.has(at.slice(0, k).join(","))) continue;
				if (filtered.has(order[k - 1]!)) break;
				out.add(`${order.slice(0, k).map((f) => plan.fields[f]).join(" > ")}: ${order.slice(0, k).map((f, i) => itemText(plan.axes.get(f)![at[i]!]!)).join(" > ")}`);
				break;
			}
		}
	}
	return [...out];
}

/**
 * The workbook with a pivot slicer's pick changed, as a click in Excel: the slicer cache shows `picked` (items of its
 * pivot cache field) and each pivot table it's connected to keeps only their records, then they're refreshed. Throws
 * when a connected pivot table shows the field as rows or columns and can't be laid out again without them.
 */
export async function pickPivotSlicer(bytes: Uint8Array, cacheName: string, picked: number[], parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; report: RefreshReport }> {
	const away = await awayFor(bytes, cacheName, parseXml), home = away ? await bringHome(bytes, away, parseXml, serialize) : null;
	if (home) {
		const r = await pickPivotSlicer(home.bytes, cacheName, picked, parseXml, serialize);
		return { ...r, bytes: await home.back(r.bytes) };
	}
	const zip = await JSZip.loadAsync(bytes);
	const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const read = async (path: string) => {
		const f = Object.keys(zip.files).find((n) => n.toLowerCase() === path.toLowerCase());
		return f ? { name: f, doc: parseXml((await zip.file(f)!.async("string")).replace(/^\uFEFF/, "")) } : null;
	};
	const relsOf = async (part: string) => {
		const r = await read(relsPath(part));
		return r ? Array.from(r.doc.getElementsByTagNameNS("*", "Relationship")).map((x) => ({ id: x.getAttribute("Id") ?? "", type: x.getAttribute("Type") ?? "", target: resolveTarget(part, (x.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	let cache: { name: string; doc: Document } | null = null;
	for (const n of Object.keys(zip.files).filter((x) => /^xl\/slicerCaches\/[^/]+\.xml$/i.test(x))) {
		const c = await read(n);
		if (c?.doc.documentElement.getAttribute("name") === cacheName) { cache = c; break; }
	}
	if (!cache) throw new Error("The slicer's settings aren't in the file.");
	const root = cache.doc.documentElement;
	const source = unescapeText(root.getAttribute("sourceName") ?? "");
	const want = new Set(picked);
	const tabular = root.getElementsByTagNameNS("*", "tabular")[0];
	if (!tabular) throw new Error("This slicer doesn't filter a pivot table.");
	for (const i of Array.from(tabular.getElementsByTagNameNS("*", "i"))) {
		if (want.has(num(i.getAttribute("x")))) i.setAttribute("s", "1");
		else i.removeAttribute("s");
	}
	zip.file(cache.name, serialize(cache.doc));

	// The pivot tables it's connected to, by sheet (tabId is the sheet's sheetId) and name.
	const links = Array.from(root.getElementsByTagNameNS("*", "pivotTable")).map((p) => ({ tab: p.getAttribute("tabId") ?? "", name: p.getAttribute("name") ?? "" }));
	const wb = await read("xl/workbook.xml");
	if (!wb) throw new Error("The workbook's part is missing.");
	const wbRels = await relsOf("xl/workbook.xml");
	let changed = 0;
	const must = new Set<string>();
	const labels: { sheet: string; names: string[]; value: CellValue; row: number; col: number }[] = [];
	for (const s of Array.from(wb.doc.getElementsByTagNameNS("*", "sheet"))) {
		const mine = links.filter((l) => l.tab === s.getAttribute("sheetId"));
		if (!mine.length) continue;
		const part = wbRels.find((r) => r.id === (s.getAttributeNS(NS_R, "id") ?? s.getAttribute("r:id")))?.target;
		if (!part) continue;
		for (const r of (await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable"))) {
			const def = await read(r.target);
			if (!def || !mine.some((l) => l.name === def.doc.documentElement.getAttribute("name"))) continue;
			const cacheRel = (await relsOf(r.target)).find((x) => x.type.endsWith("/pivotCacheDefinition"));
			const cdef = cacheRel ? await read(cacheRel.target) : null;
			const fields = cdef ? kids(kid(cdef.doc.documentElement, "cacheFields"), "cacheField") : [];
			const f = fields.findIndex((x) => unescapeText(x.getAttribute("name") ?? "") === source);
			const pf = kids(kid(def.doc.documentElement, "pivotFields"), "pivotField")[f];
			if (f < 0 || !pf) throw new Error("The slicer's field isn't in its pivot table.");
			const axis = pf.getAttribute("axis");
			if (axis === "axisRow" || axis === "axisCol") must.add(r.target);
			let items = kid(pf, "items");
			if (!items) {
				// A field never filtered lists its items when it first is.
				const n = Array.from(kid(fields[f], "sharedItems")?.childNodes ?? []).filter((x) => x.nodeType === 1).length;
				items = def.doc.createElementNS(def.doc.documentElement.namespaceURI, "items");
				for (let x = 0; x < n; x++) {
					const it = def.doc.createElementNS(def.doc.documentElement.namespaceURI, "item");
					it.setAttribute("x", String(x));
					items.appendChild(it);
				}
				const d = def.doc.createElementNS(def.doc.documentElement.namespaceURI, "item");
				d.setAttribute("t", "default");
				items.appendChild(d);
				items.setAttribute("count", String(n + 1));
				pf.insertBefore(items, pf.firstChild);
			}
			const list = kids(items, "item"), real = list.filter((it) => it.getAttribute("x") !== null);
			const on = real.filter((it) => want.has(Number(it.getAttribute("x"))));
			const droot = def.doc.documentElement;
			const pages = kids(kid(droot, "pageFields"), "pageField");
			const page = pages.find((p) => p.getAttribute("fld") === String(f));
			// A filter field with one pick names it, as Excel saves it; several picks hide the other items instead.
			const single = !!page && on.length === 1 && real.length > 1;
			for (const it of real) {
				if (single || want.has(Number(it.getAttribute("x")))) it.removeAttribute("h");
				else it.setAttribute("h", "1");
			}
			if (single) page.setAttribute("item", String(list.indexOf(on[0]!)));
			else page?.removeAttribute("item");
			if (on.length > 1 && on.length < real.length) pf.setAttribute("multipleItemSelectionAllowed", "1");
			else if (page || on.length === real.length) pf.removeAttribute("multipleItemSelectionAllowed");
			if (page) {
				const names = [pf.getAttribute("name"), fields[f]!.getAttribute("name")].flatMap((n) => (n === null ? [] : [unescapeText(n)]));
				const item = single ? pageItem(on[0]!, fields[f]!) : on.length === real.length ? "(All)" : "(Multiple Items)";
				labels.push({ sheet: s.getAttribute("name") ?? "", names, value: item, ...pagePlace(droot, pages.indexOf(page), pages.length) });
			}
			zip.file(def.name, serialize(def.doc));
			changed++;
		}
	}
	if (!changed) throw new Error("The slicer's pivot tables aren't in the file.");
	let out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
	// What the filter's cell says it shows, where the cell beside it does name the field.
	if (labels.length) {
		const book = await readWorkbook(out, parseXml);
		const edits = labels.flatMap((l): CellEdit[] => {
			const cells = book.sheets.find((x) => x.name === l.sheet)?.cells;
			const beside = cells?.get(`${indexToCol(l.col)}${l.row}`)?.text.trim().toLowerCase();
			return l.row > 0 && beside && l.names.some((n) => n.trim().toLowerCase() === beside) ? [{ sheet: l.sheet, ref: `${indexToCol(l.col + 1)}${l.row}`, value: l.value }] : [];
		});
		if (edits.length) out = await applyEdits(out, edits, parseXml, serialize);
	}
	return refreshPivots(out, parseXml, serialize, { must });
}

/** Where a pivot table's filter field number `k` of `n` is named: above the table, a blank row between, one to a row.
 *  Row 0 when they're in several columns. */
function pagePlace(root: El, k: number, n: number): { row: number; col: number } {
	const loc = kid(root, "location");
	const m = /^\$?([A-Z]{1,3})\$?(\d+)/i.exec(loc?.getAttribute("ref") ?? "");
	if (!m || num(loc?.getAttribute("colPageCount"), 1) > 1 || num(root.getAttribute("pageWrap")) > 0) return { row: 0, col: 0 };
	return { row: Number(m[2]) - n - 1 + k, col: colToIndex(m[1]!) };
}

/** What a filter field's cell shows for the item picked: its own name in the pivot table, or its value. */
function pageItem(item: El, field: El): CellValue {
	const own = item.getAttribute("n");
	if (own !== null) return unescapeText(own);
	const el = Array.from((kid(kid(field, "fieldGroup"), "groupItems") ?? kid(field, "sharedItems"))?.childNodes ?? []).filter((x): x is El => x.nodeType === 1)[num(item.getAttribute("x"))];
	const v = el?.getAttribute("v") ?? "";
	if (el?.localName === "n") return Number(v);
	if (el?.localName === "d") return formatNumber(Date.parse(`${v.replace(/Z$/, "")}Z`) / 86400000 + 25569, "m/d/yyyy", false);
	return el ? itemText(el) : "(blank)";
}

const NS_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
/** Days from 1900 (or 1904) as Excel counts them, for a "2024-03-01" date. */
const serialOf = (day: string, date1904: boolean) => {
	const s = Date.parse(`${day}T00:00:00Z`) / 86400000 + 25569 - (date1904 ? 1462 : 0);
	return Math.round(s < 61 && !date1904 ? s - 1 : s);
};

/**
 * The workbook with a timeline's pick changed to the days `start` to `end` ("2024-03-01", both included), or every
 * period when `start` is null, as a click on it in Excel: each pivot table it's connected to keeps only those dates'
 * records, and is refreshed.
 */
export async function pickTimeline(bytes: Uint8Array, cacheName: string, start: string | null, end: string | null, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; report: RefreshReport }> {
	const away = await awayFor(bytes, cacheName, parseXml), home = away ? await bringHome(bytes, away, parseXml, serialize) : null;
	if (home) {
		const r = await pickTimeline(home.bytes, cacheName, start, end, parseXml, serialize);
		return { ...r, bytes: await home.back(r.bytes) };
	}
	const zip = await JSZip.loadAsync(bytes);
	const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const read = async (path: string) => {
		const f = Object.keys(zip.files).find((n) => n.toLowerCase() === path.toLowerCase());
		return f ? { name: f, doc: parseXml((await zip.file(f)!.async("string")).replace(/^\uFEFF/, "")) } : null;
	};
	const relsOf = async (part: string) => {
		const r = await read(relsPath(part));
		return r ? Array.from(r.doc.getElementsByTagNameNS("*", "Relationship")).map((x) => ({ id: x.getAttribute("Id") ?? "", type: x.getAttribute("Type") ?? "", target: resolveTarget(part, (x.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	let cache: { name: string; doc: Document } | null = null;
	for (const n of Object.keys(zip.files).filter((x) => /^xl\/timelineCaches\/[^/]+\.xml$/i.test(x))) {
		const c = await read(n);
		if (c?.doc.documentElement.getAttribute("name") === cacheName) { cache = c; break; }
	}
	if (!cache) throw new Error("The timeline's settings aren't in the file.");
	const root = cache.doc.documentElement;
	const source = unescapeText(root.getAttribute("sourceName") ?? "");
	const state = root.getElementsByTagNameNS("*", "state")[0];
	if (!state) throw new Error("The timeline's settings can't be read.");
	const wbPart = await read("xl/workbook.xml");
	if (!wbPart) throw new Error("The workbook's part is missing.");
	const date1904 = Array.from(wbPart.doc.getElementsByTagNameNS("*", "workbookPr")).some((p) => /^(1|true)$/.test(p.getAttribute("date1904") ?? ""));
	let selection = Array.from(state.getElementsByTagNameNS("*", "selection"))[0];
	if (start && end) {
		if (!selection) {
			selection = cache.doc.createElementNS(state.namespaceURI, "selection");
			state.insertBefore(selection, state.firstChild);
		}
		selection.setAttribute("startDate", `${start}T00:00:00`);
		selection.setAttribute("endDate", `${end}T00:00:00`);
		state.setAttribute("filterType", "dateBetween");
	} else state.setAttribute("filterType", "unknown");
	// With these, Excel drops the filter when it refreshes on opening; it saves none itself.
	for (const a of ["filterId", "filterPivotName", "filterTabId"]) state.removeAttribute(a);

	const links = Array.from(root.getElementsByTagNameNS("*", "pivotTable")).map((p) => ({ tab: p.getAttribute("tabId") ?? "", name: p.getAttribute("name") ?? "" }));
	const wbRels = await relsOf("xl/workbook.xml");
	let changed = 0;
	for (const s of Array.from(wbPart.doc.getElementsByTagNameNS("*", "sheet"))) {
		const mine = links.filter((l) => l.tab === s.getAttribute("sheetId"));
		if (!mine.length) continue;
		const part = wbRels.find((r) => r.id === (s.getAttributeNS(NS_R, "id") ?? s.getAttribute("r:id")))?.target;
		if (!part) continue;
		for (const r of (await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable"))) {
			const def = await read(r.target);
			const pivotName = def?.doc.documentElement.getAttribute("name");
			if (!def || !mine.some((l) => l.name === pivotName)) continue;
			const droot = def.doc.documentElement, ns = droot.namespaceURI;
			const cacheRel = (await relsOf(r.target)).find((x) => x.type.endsWith("/pivotCacheDefinition"));
			const cdef = cacheRel ? await read(cacheRel.target) : null;
			const f = (cdef ? kids(kid(cdef.doc.documentElement, "cacheFields"), "cacheField") : []).findIndex((x) => unescapeText(x.getAttribute("name") ?? "") === source);
			if (f < 0) throw new Error("The timeline's field isn't in its pivot table.");
			let filters = kid(droot, "filters");
			// Its filter: the one on its field by date, or a new one.
			let filter = kids(filters, "filter").find((x) => x.getAttribute("fld") === String(f) && (x.getAttribute("type") ?? "").startsWith("date"));
			if (!start || !end) {
				if (filter) filters!.removeChild(filter);
				if (filters && !kids(filters, "filter").length) droot.removeChild(filters);
				else if (filters) filters.setAttribute("count", String(kids(filters, "filter").length));
			} else {
				if (!filters) {
					filters = def.doc.createElementNS(ns, "filters");
					const next = Array.from(droot.childNodes).find((n) => n.nodeType === 1 && ["rowHierarchiesUsage", "colHierarchiesUsage", "extLst"].includes((n as El).localName));
					droot.insertBefore(filters, next ?? null);
				}
				if (!filter) {
					const id = Math.max(0, ...kids(filters, "filter").map((x) => num(x.getAttribute("id")))) + 1;
					filter = parseXml(`<filter xmlns="${ns}" fld="${f}" type="dateBetween" evalOrder="-1" id="${id}" name="${source.replace(/&/g, "&amp;").replace(/"/g, "&quot;")}"><autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1"><customFilter operator="greaterThanOrEqual" val="0"/><customFilter operator="lessThanOrEqual" val="0"/></customFilters></filterColumn></autoFilter><extLst><ext xmlns:x15="${NS_X15}" uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}"><x15:pivotFilter useWholeDay="1"/></ext></extLst></filter>`).documentElement;
					filter = def.doc.importNode<El>(filter, true);
					filters.appendChild(filter);
				}
				filter.setAttribute("type", "dateBetween");
				filters.setAttribute("count", String(kids(filters, "filter").length));
				const conds = Array.from(filter.getElementsByTagNameNS("*", "customFilter"));
				const cf = Array.from(filter.getElementsByTagNameNS("*", "customFilters"))[0];
				if (!cf || conds.length !== 2) throw new Error("The timeline's filter can't be changed in Ingot.");
				cf.setAttribute("and", "1");
				conds[0]!.setAttribute("operator", "greaterThanOrEqual");
				conds[0]!.setAttribute("val", String(serialOf(start, date1904)));
				conds[1]!.setAttribute("operator", "lessThanOrEqual");
				conds[1]!.setAttribute("val", String(serialOf(end, date1904)));
			}
			zip.file(def.name, serialize(def.doc));
			changed++;
		}
	}
	if (!changed) throw new Error("The timeline's pivot tables aren't in the file.");
	zip.file(cache.name, serialize(cache.doc));
	const out = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
	return refreshPivots(out, parseXml, serialize);
}

/**
 * A calculated field's formula as a function of a group's records: as in Excel, each field it names stands for the sum
 * of that field over the group (text and empty cells count as 0), and another calculated field for its own result.
 * Returns why when Ingot can't follow the formula.
 */
export function calcField(f: number, fields: string[], formulas: (string | null)[], from: number[]): { run: (recs: PivotRecord[]) => Value; reads: number[] } | string {
	const reads = new Set<number>();
	const parsed = new Map<number, Node>();
	const parse = (g: number, seen: number[]): string | null => {
		if (seen.includes(g)) return `its calculated field "${fields[f]}" refers to itself`;
		if (parsed.has(g)) return null;
		const node = parseCalc(formulas[g] ?? "", fields);
		if (typeof node === "string") return `its calculated field "${fields[g]}" ${node}`;
		parsed.set(g, node);
		for (const x of names(node)) {
			if (formulas[x] === null || formulas[x] === undefined) { reads.add(x); continue; }
			const bad = parse(x, [...seen, g]);
			if (bad) return bad;
		}
		return null;
	};
	const bad = parse(f, []);
	if (bad) return bad;
	const run = (recs: PivotRecord[]): Value => {
		const sums = new Map<number, Value>();
		const field = (g: number): Value => {
			if (!sums.has(g)) {
				if (parsed.has(g) && g !== f) sums.set(g, evalCalc(parsed.get(g)!, field));
				else sums.set(g, recs.find((rec) => rec.errors?.has(from[g]!))?.[from[g]!] ?? recs.reduce((a: number, rec) => { const v = rec[from[g]!]; return a + (typeof v === "number" ? v : 0); }, 0));
			}
			return sums.get(g)!;
		};
		return evalCalc(parsed.get(f)!, field);
	};
	return { run, reads: [...reads] };
}

type Node =
	| { k: "num"; v: number }
	| { k: "str"; v: string }
	| { k: "field"; f: number }
	| { k: "neg" | "pct"; a: Node }
	| { k: "op"; op: string; a: Node; b: Node }
	| { k: "call"; name: string; args: Node[] };

function names(n: Node): number[] {
	switch (n.k) {
		case "field": return [n.f];
		case "neg": case "pct": return names(n.a);
		case "op": return [...names(n.a), ...names(n.b)];
		case "call": return n.args.flatMap(names);
		default: return [];
	}
}

const CALC_FNS = new Set(["SUM", "AVERAGE", "MIN", "MAX", "COUNT", "PRODUCT", "ABS", "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "SQRT", "POWER", "MOD", "IF", "AND", "OR", "NOT", "IFERROR"]);

/** A calculated field's formula as a tree: numbers, text, field names (bare or in apostrophes), + - * / ^ & %,
 *  comparisons and a few functions. A string says why it can't be read. `pick`: for a calculated item's formula, whose
 *  names are items, which one Region[East], Region[2] or Region[-1] is. */
export function parseCalc(formula: string, fields: string[], pick?: (field: string, item: string | { n: number; rel: boolean }) => number | string): Node | string {
	const src = formula.replace(/^\s*=/, "");
	let i = 0;
	const space = () => { while (i < src.length && /\s/.test(src[i]!)) i++; };
	const fieldOf = (name: string) => fields.findIndex((x) => x.trim().toLowerCase() === name.trim().toLowerCase());
	const fail = (why: string): never => { throw new Error(why); };
	const quoted = () => {
		let j = i + 1, name = "";
		for (; j < src.length; j++) { if (src[j] === "'") { if (src[j + 1] === "'") { name += "'"; j++; continue; } break; } name += src[j]; }
		i = j + 1;
		return name;
	};
	/** The name just read, or the item of it in brackets after it. */
	const named = (name: string): Node => {
		if (pick && src[i] === "[") {
			const end = src.indexOf("]", i), inner = src.slice(i + 1, end).trim();
			if (end < 0) fail("has a bracket that isn't closed");
			const n = /^([+-]?)\d+$/.exec(inner), text = /^'(.*)'$/.exec(inner)?.[1]?.replace(/''/g, "'") ?? inner;
			i = end + 1;
			const at = pick(name, n ? { n: Number(inner), rel: n[1] !== "" } : text);
			return typeof at === "string" ? fail(at) : { k: "field", f: at };
		}
		const f = fieldOf(name);
		return f < 0 ? fail(`refers to "${name}", which isn't one of its ${pick ? "items" : "fields"}`) : { k: "field", f };
	};
	const primary = (): Node => {
		space();
		const ch = src[i];
		if (ch === "(") { i++; const n = compare(); space(); if (src[i] !== ")") fail("has a bracket that isn't closed"); i++; return n; }
		if (ch === "-") { i++; return { k: "neg", a: unary() }; }
		if (ch === "+") { i++; return unary(); }
		if (ch === '"') {
			let j = i + 1, text = "";
			for (; j < src.length; j++) { if (src[j] === '"') { if (src[j + 1] === '"') { text += '"'; j++; continue; } break; } text += src[j]; }
			i = j + 1;
			return { k: "str", v: text };
		}
		if (ch === "'") {
			return named(quoted());
		}
		const numM = /^(\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(i));
		if (numM) { i += numM[0].length; return { k: "num", v: Number(numM[0]) }; }
		const word = /^[\p{L}_\\][\p{L}\p{N}_.]*/u.exec(src.slice(i));
		if (word) {
			i += word[0].length;
			space();
			if (src[i] === "(") {
				const name = word[0].toUpperCase();
				if (!CALC_FNS.has(name)) fail(`uses ${name}, which Ingot can't work out`);
				i++;
				const args: Node[] = [];
				space();
				if (src[i] === ")") i++;
				else for (;;) {
					args.push(compare());
					space();
					if (src[i] === ",") { i++; continue; }
					if (src[i] === ")") { i++; break; }
					fail("can't be read");
				}
				return { k: "call", name, args };
			}
			if (/^(TRUE|FALSE)$/i.test(word[0])) return { k: "num", v: /^TRUE$/i.test(word[0]) ? 1 : 0 };
			return named(word[0]);
		}
		return fail("can't be read");
	};
	const postfix = (): Node => { let n = primary(); space(); while (src[i] === "%") { i++; n = { k: "pct", a: n }; space(); } return n; };
	const unary = (): Node => { space(); if (src[i] === "-") { i++; return { k: "neg", a: unary() }; } if (src[i] === "+") { i++; return unary(); } return postfix(); };
	const binary = (next: () => Node, ops: string[]) => (): Node => {
		let n = next();
		for (;;) {
			space();
			const op = ops.find((o) => src.startsWith(o, i));
			if (!op) return n;
			i += op.length;
			n = { k: "op", op, a: n, b: next() };
		}
	};
	const power = binary(unary, ["^"]);
	const product = binary(power, ["*", "/"]);
	const sum = binary(product, ["+", "-"]);
	const concat = binary(sum, ["&"]);
	const compare = binary(concat, ["<>", "<=", ">=", "=", "<", ">"]);
	try {
		const n = compare();
		space();
		if (i < src.length) fail("can't be read");
		return n;
	} catch (e) {
		return (e as Error).message;
	}
}

/** A calculated field's tree worked out, `field` giving each field's sum. Errors are Excel's (#DIV/0!, #VALUE!). */
export function evalCalc(n: Node, field: (f: number) => Value): Value {
	const isErr = (v: Value): v is string => typeof v === "string" && v.startsWith("#");
	const numOf = (v: Value): number | string => (isErr(v) ? v : typeof v === "number" ? v : typeof v === "boolean" ? (v ? 1 : 0) : v === null || v === "" ? 0 : Number.isFinite(Number(v)) ? Number(v) : "#VALUE!");
	const go = (x: Node): Value => {
		switch (x.k) {
			case "num": return x.v;
			case "str": return x.v;
			case "field": return field(x.f);
			case "neg": { const a = numOf(go(x.a)); return typeof a === "string" ? a : -a; }
			case "pct": { const a = numOf(go(x.a)); return typeof a === "string" ? a : a / 100; }
			case "op": {
				const av = go(x.a), bv = go(x.b);
				if (isErr(av)) return av;
				if (isErr(bv)) return bv;
				if (x.op === "&") return `${String(av ?? "")}${String(bv ?? "")}`;
				if (["=", "<>", "<", ">", "<=", ">="].includes(x.op)) {
					const lower = (v: Value) => (typeof v === "string" ? v.toLowerCase() : numOf(v));
					const a = lower(av), b = lower(bv);
					const c = typeof a === typeof b ? (a < b ? -1 : a > b ? 1 : 0) : typeof a === "string" ? 1 : -1;
					return x.op === "=" ? c === 0 : x.op === "<>" ? c !== 0 : x.op === "<" ? c < 0 : x.op === ">" ? c > 0 : x.op === "<=" ? c <= 0 : c >= 0;
				}
				const a = numOf(av), b = numOf(bv);
				if (typeof a === "string") return a;
				if (typeof b === "string") return b;
				switch (x.op) {
					case "+": return a + b;
					case "-": return a - b;
					case "*": return a * b;
					case "/": return b === 0 ? "#DIV/0!" : a / b;
					default: { const r = a ** b; return Number.isFinite(r) ? r : "#NUM!"; }
				}
			}
			case "call": {
				const vals = x.args.map(go);
				const nums: number[] = [];
				for (const v of vals) { const k = numOf(v); if (typeof k === "string") { if (x.name !== "IFERROR" && x.name !== "IF") return k; } else nums.push(k); }
				const arg = (k: number): number | string => numOf(vals[k] ?? 0);
				const two = (fn: (a: number, b: number) => Value): Value => { const a = arg(0), b = arg(1); return typeof a === "string" ? a : typeof b === "string" ? b : fn(a, b); };
				switch (x.name) {
					case "SUM": return nums.reduce((a, b) => a + b, 0);
					case "PRODUCT": return nums.reduce((a, b) => a * b, 1);
					case "AVERAGE": return nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : "#DIV/0!";
					case "MIN": return nums.length ? Math.min(...nums) : 0;
					case "MAX": return nums.length ? Math.max(...nums) : 0;
					case "COUNT": return nums.length;
					case "ABS": return Math.abs(nums[0] ?? 0);
					case "INT": return Math.floor(nums[0] ?? 0);
					case "SQRT": return (nums[0] ?? 0) < 0 ? "#NUM!" : Math.sqrt(nums[0] ?? 0);
					case "ROUND": case "ROUNDUP": case "ROUNDDOWN": return two((a, d) => {
						const m = 10 ** Math.trunc(d), v = Math.abs(a) * m;
						const r = x.name === "ROUND" ? Math.round(v + 1e-9) : x.name === "ROUNDUP" ? Math.ceil(v - 1e-9) : Math.floor(v + 1e-9);
						return (Math.sign(a) * r) / m;
					});
					case "POWER": return two((a, b) => { const r = a ** b; return Number.isFinite(r) ? r : "#NUM!"; });
					case "MOD": return two((a, b) => (b === 0 ? "#DIV/0!" : a - b * Math.floor(a / b)));
					case "AND": return nums.every((v) => v !== 0);
					case "OR": return nums.some((v) => v !== 0);
					case "NOT": return (nums[0] ?? 0) === 0;
					case "IF": {
						const c = numOf(vals[0] ?? 0);
						if (typeof c === "string") return c;
						return c !== 0 ? (vals[1] ?? true) : (vals[2] ?? false);
					}
					case "IFERROR": return isErr(vals[0] ?? null) ? (vals[1] ?? 0) : (vals[0] ?? 0);
				}
				return "#NAME?";
			}
		}
	};
	return go(n);
}
