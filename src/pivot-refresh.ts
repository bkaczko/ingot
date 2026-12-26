// Refresh for pivot tables, as Excel's Refresh: each value a pivot table shows worked out again from the cells it
// summarises, laid out again (pivot-relay.ts) when they have other items than its rows and columns. A layout Ingot can't
// follow stays as Excel last saved it: a value whose items no longer appear is emptied, and items new to the cells are
// counted so Ingot can say Excel will add their rows.
import { applyCellFormats } from "./styles";
import type { CellFormat } from "./styles";
import { placeRules } from "./pivot-rules";
import JSZip from "jszip";
import type { CellValue, ParseXml, Sheet, Workbook } from "./xlsx";
import { colToIndex, indexToCol, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { CellEdit, SerializeXml } from "./xlsx-write";
import { applyEdits } from "./xlsx-write";
import { formatNumber } from "./format";
import { followPivots } from "./pivot-chart";
import { keyOf, NO_ITEM, carried, sameNumber, secondsOf, subtotalsOf } from "./pivot-layout";
import { itemBreaks, pivotAreas, relayPivot } from "./pivot-relay";
import type { Relaid } from "./pivot-relay";
import { moveMerges } from "./merge";

import { growYears } from "./pivot-dates";
import { awayFor, bringHome } from "./pivot-away";
import { growPicked } from "./pivot-picked";
import { growNumbers, numberGroup } from "./pivot-numbers";

type El = Element;
const kids = (el: El | null | undefined, name: string): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1 && (n as El).localName === name) : []);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const num = (v: string | null | undefined, d = 0) => (v === null || v === undefined || v === "" ? d : Number(v));

/** A record's values by cache field, and the fields whose cells are errors (text that reads "#N/A" isn't one). */
export interface PivotRecord extends Array<CellValue> { errors?: Set<number> }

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
}
const SHOW_AS = new Set(["percentOfTotal", "percentOfRow", "percentOfCol", "index", "percent", "difference", "percentDiff", "runTotal", "percentOfRunningTotal", "percentOfParentRow", "percentOfParentCol", "percentOfParent", "rankAscending", "rankDescending"]);

/** A pivot table's plan for Refresh, or why it can't be refreshed in Ingot. */
export interface PivotPlan {
	sheet: string;
	name: string;
	/** The cells it summarises: a sheet and range, or a table's or name's name. */
	source: { sheet?: string; ref?: string; name?: string };
	fields: string[];
	/** Values each record must have, by cache field: the page filters' picks and the items not hidden. */
	keep: Map<number, El[]>;
	/** The items hidden in fields whose filter takes in new items: a record with one of them is left out. */
	drop: Map<number, El[]>;
	cells: ValueCell[];
	/** The cache fields shown as rows or columns, with the items Excel knows: a record with another is new. */
	axes: Map<number, El[]>;
	/** Whether a record has an item of a field: by value, or by the group its value falls in. */
	is: (f: number, rec: PivotRecord, item: El) => boolean;
	/** The row fields and the column fields, outermost first, with each line laid out: its items' numbers in `axes`, a
	 *  path of them joined by commas, and each path outside it. A record with items on no line needs one of its own. */
	layout: { order: number[]; paths: Set<string>; closed: Set<number>[]; empties: boolean }[];
	/** The field each field's values are read from: a grouped field's are its base's. */
	from: number[];
	/** The label and date filters each record must pass. */
	tests: ((rec: CellValue[]) => boolean)[];
	/** Calculated fields: each worked out from the sums of the fields it names, over a group's records. */
	calc: Map<number, (recs: PivotRecord[]) => Value>;
	/** The fields calculated fields read. */
	calcReads: Set<number>;
	/** Value and top-10 filters on row or column fields, outer fields first. */
	valueFilters: ValueFilter[];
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
	const groupIndex = (f: number, v: CellValue, error: boolean): number | null => {
		const g = groups[f]!;
		if (g.discrete) {
			const b = own[g.base]!.findIndex((it) => isItem(v, it, date1904, error, emptyText[g.base]));
			return b < 0 ? null : g.discrete[b] ?? null;
		}
		const r = g.range!;
		const last = g.items.length - 1;
		const by = r.getAttribute("groupBy") ?? "range";
		if (by === "range") {
			return numberGroup(v, num(r.getAttribute("startNum")), num(r.getAttribute("endNum")), num(r.getAttribute("groupInterval"), 1), g.items.length);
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
			return k < last ? k : null;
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
	const is = (f: number, rec: PivotRecord, item: El): boolean => {
		const g = groups[f];
		if (!g) return isItem(rec[f] ?? null, item, date1904, !!rec.errors?.has(f), emptyText[f]);
		return groupIndex(f, rec[g.base] ?? null, !!rec.errors?.has(g.base)) === g.items.indexOf(item);
	};

	const pivotFields = kids(kid(root, "pivotFields"), "pivotField");
	const pfItems = pivotFields.map((pf) => kids(kid(pf, "items"), "item"));

	const used = new Set<number>();
	const keep = new Map<number, El[]>(), without = new Map<number, El[]>();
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
		without.delete(f);
		keep.set(f, [shared[f]![Number(x)]!]);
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
	// Calculated fields are worked out from other fields' sums; calculated items aren't followed.
	if (kid(root, "calculatedItems") || kid(croot, "calculatedItems") || pfItems.some((items) => items.some((it) => /^(1|true)$/.test(it.getAttribute("f") ?? "")))) return "it has calculated items";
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

	const axes = new Map<number, El[]>();
	const layout: PivotPlan["layout"] = [];
	const axis = (fieldsName: string, itemsName: string) => {
		const order = kids(kid(root, fieldsName), "field").map((f) => num(f.getAttribute("x")));
		for (const f of order) if (f >= 0) { used.add(f); axes.set(f, shared[f]!); }
		const lines: { match: [number, El][]; data: number; fn?: Fn; skip?: boolean }[] = [];
		// Fields on the axis but no lines saved: Excel lays them out on Refresh, so their places aren't known.
		if (order.length && !kids(kid(root, itemsName), "i").length) return null;
		const prev: number[] = [];
		const paths = new Set<string>();
		const own = order.filter((f) => f >= 0), values = order.indexOf(-2);
		// The items collapsed in each field but the innermost: those inside them have no lines.
		const closed = own.map((f, k) => new Set(k === own.length - 1 ? [] : (pfItems[f] ?? []).filter((it) => /^(0|false)$/.test(it.getAttribute("sd") ?? "") && it.getAttribute("x") !== null).map((it) => num(it.getAttribute("x")))));
		layout.push({ order: own, paths, closed, empties: own.some((f) => !/^(0|false)$/.test(pivotFields[f]?.getAttribute("showAll") ?? "")) });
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
			// A line over the values, or a value's own over the fields inside it, has none.
			if (t === "data" && values >= 0 && now.length && now.length < order.length && now.length <= values + 1) { lines.push({ match: [], data: -1, skip: true }); continue; }
			let top: Fn | undefined;
			// An outer item's own line in compact or outline form: its subtotal only when shown at the top.
			const inner = order.filter((f) => f !== -2).length;
			const named = now.slice(0, upto).filter((x, k) => order[k] !== -2 && x !== NO_ITEM).length;
			if (t === "data" && named < inner) {
				const pf = pivotFields[order.filter((f) => f !== -2)[named - 1] ?? -1], own1 = pf ? subtotalsOf((a) => pf.getAttribute(a)) : [];
				// A single subtotal of its own is there too; several are always under the items.
				const on = pf && own1.length < 2 && (own1.length === 1 || (pf.getAttribute("defaultSubtotal") !== "0" && pf.getAttribute("defaultSubtotal") !== "false")) && pf.getAttribute("subtotalTop") !== "0" && pf.getAttribute("subtotalTop") !== "false";
				const items = order.flatMap((f, k) => (f !== -2 && k < now.length && now[k] !== NO_ITEM ? [[f, now[k]!] as const] : [])), last = items.at(-1), shut = !!last && closed[own.indexOf(last[0])]?.has(num(pfItems[last[0]]?.[last[1]]?.getAttribute("x"), -1));
				// A collapsed item shows its total whatever its subtotals.
				if (!on && named > 0 && !shut) { lines.push({ match: [], data: -1, skip: true }); continue; }
				if (own1.length === 1) top = LINE_FN[own1[0]!];
			}
			let data = num(i.getAttribute("i"));
			const match: [number, El][] = [];
			for (let k = 0; k < upto; k++) {
				const f = order[k];
				if (f === undefined) break;
				if (f === -2) { data = now[k]!; continue; }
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
		return lines.length ? lines : [{ match: [] as [number, El][], data: 0 }];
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
	for (const d of dataFields) if (d.show?.axis) { const keys = d.show.axis === "row" ? rowKeys : colKeys; d.show.shown = (m) => keys.has(lineKey(m)); }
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
	const from = from0;
	// Label and date filters (a timeline's too), by the conditions Excel saves with each; value and top-10 filters by
	// each item's total, worked out after them.
	const tests: ((rec: CellValue[]) => boolean)[] = [];
	const valueFilters: ValueFilter[] = [];
	for (const fl of kids(kid(root, "filters"), "filter")) {
		const type = fl.getAttribute("type") ?? "";
		const f = num(fl.getAttribute("fld"));
		if (odd[f]) return `its field "${fields[f]}" is calculated`;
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
		tests.push((rec) => {
			const name = own.find(([el]) => is(f, rec, el))?.[1], v = name ?? rec[from[f]!] ?? null;
			const ok = conds.map((c) => meets(name !== undefined && isNumber(name) && isNumber(c.val) ? Number(name) : v, c.op, c.val, whole, date1904));
			return and ? ok.every(Boolean) : ok.some(Boolean);
		});
	}
	// Outer fields first, as their filters decide which items the inner ones are counted within.
	valueFilters.sort((a, b) => a.parents.length - b.parents.length);
	const shows: PivotPlan["shows"] = {};
	if (/^(1|true)$/.test(root.getAttribute("showError") ?? "")) shows.error = unescapeText(root.getAttribute("errorCaption") ?? "");
	// Excel shows a 0 for an empty value when "For empty cells show" is off, or else what's typed there.
	const empty = unescapeText(root.getAttribute("missingCaption") ?? "");
	if (/^(0|false)$/.test(root.getAttribute("showMissing") ?? "")) shows.empty = 0;
	else if (empty) shows.empty = Number.isFinite(Number(empty)) && empty.trim() ? Number(empty) : empty;
	return { sheet, name, source, fields, keep, drop: without, cells, axes, is, layout, from, tests, calc, calcReads, valueFilters, shows };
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
function itemText(item: El): string {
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
	const pos = mine ? s.items.indexOf(mine) : -1;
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
			const baseItem = s.item === "previous" ? s.items[pos - 1] : s.item === "next" ? s.items[pos + 1] : s.item;
			// The first item has none before it (the last none after): it's its own base.
			const own = !baseItem || baseItem === mine;
			if (own && s.as !== "percent") return null;
			const line = s.axis === "row" ? c.row : c.col;
			if (!own && s.shown && !s.shown(line.map(([f, x]): [number, El] => [f, f === s.base ? baseItem : x]))) return "#N/A";
			const b = own ? v : value(swap(baseItem));
			if (err(v)) return v;
			if (err(b)) return b;
			if (s.as === "difference") return v === null && b === null ? null : (typeof v === "number" ? v : 0) - (typeof b === "number" ? b : 0);
			if (b === null || typeof b !== "number") return null;
			if (v === null) return "#NULL!";
			if (typeof v !== "number") return null;
			if (b === 0) return "#DIV/0!";
			return s.as === "percent" ? v / b : (v - b) / b;
		}
		case "runTotal": case "percentOfRunningTotal": {
			if (!mine) return null;
			let sum = 0;
			for (const it of s.items.slice(0, pos + 1)) { const x = value(swap(it)); if (err(x)) return x; if (typeof x === "number") sum += x; }
			if (s.as === "runTotal") return sum;
			let all = 0;
			for (const it of s.items) { const x = value(swap(it)); if (err(x)) return x; if (typeof x === "number") all += x; }
			return all === 0 ? "#DIV/0!" : sum / all;
		}
		case "rankAscending": case "rankDescending": {
			if (!mine) return null;
			if (err(v)) return v;
			if (typeof v !== "number") return null;
			const others = s.items.map((it) => value(swap(it))).filter((x): x is number => typeof x === "number");
			return 1 + others.filter((x) => (s.as === "rankAscending" ? x < v : x > v)).length;
		}
	}
	return v;
}

/** The records a pivot table summarises, by cache field, from the workbook's cells as they are now. */
function records(plan: PivotPlan, wb: Workbook): PivotRecord[] | string {
	let sheet = plan.source.sheet, ref = plan.source.ref;
	if (plan.source.name) {
		const t = (wb.tables ?? []).find((x) => x.name.toLowerCase() === plan.source.name!.toLowerCase());
		const n = wb.names.find((x) => x.name.toLowerCase() === plan.source.name!.toLowerCase() && x.scope === undefined);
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
		} else return `its source "${plan.source.name}" isn't in the workbook. Change its source in Excel`;
	}
	const s = wb.sheets.find((x) => x.name.toLowerCase() === (sheet ?? "").toLowerCase());
	const mm = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(ref ?? "");
	// Its sheet was deleted: Excel keeps the pivot table's values but can't refresh it either.
	if (!s && sheet) return `the sheet it reads, ${sheet}, isn't in the workbook. Change its source in Excel`;
	if (!s || !mm) return "its cells can't be found";
	const c0 = colToIndex(mm[1]!), r0 = Number(mm[2]), c1 = mm[3] ? colToIndex(mm[3]) : c0, r1 = mm[4] ? Number(mm[4]) : r0;
	const cell = (r: number, c: number) => s.cells.get(`${indexToCol(c)}${r}`);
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
const valueKey = (plan: PivotPlan, f: number, rec: PivotRecord) => { const from = plan.from[f]!, v = rec[from] ?? null; return `${rec.errors?.has(from) ? "error" : typeof v}${String(v)}`; };

/** The records a pivot table keeps, those its filters pass, and how a value of them is summarised. */
function evaluate(plan: PivotPlan, rows: PivotRecord[]): { kept: PivotRecord[]; refiltered: string[]; summary: (fld: number, fn: Fn, recs: PivotRecord[]) => Value } {
	const refiltered: string[] = [];
	const memo = new Map<string, boolean>();
	const isOne = (f: number, rec: PivotRecord, items: El[]) => {
		const key = `${f}|${valueKey(plan, f, rec)}`;
		let is = memo.get(key);
		if (is === undefined) memo.set(key, is = items.some((it) => plan.is(f, rec, it)));
		return is;
	};
	let kept = rows.filter((rec) => [...plan.keep].every(([f, items]) => isOne(f, rec, items)) && ![...plan.drop].some(([f, items]) => isOne(f, rec, items)) && plan.tests.every((t) => t(rec)));
	const summary = (fld: number, fn: Fn, recs: PivotRecord[]): Value => {
		const c = plan.calc.get(fld);
		if (c) return recs.length ? c(recs) : null;
		const f = plan.from[fld]!;
		const bad = recs.find((rec) => rec.errors?.has(f))?.[f];
		return summarise(fn, recs.map((rec) => rec[f] ?? null), typeof bad === "string" ? bad : null);
	};
	// Value and top-10 filters: each item's total within the items outside it, then only the items that pass.
	for (const vf of plan.valueFilters) {
		const itemKey = (f: number, rec: PivotRecord) => {
			const k = (plan.axes.get(f) ?? []).findIndex((it) => plan.is(f, rec, it));
			return k < 0 ? null : `${f}:${k}`;
		};
		const pathOf = (rec: PivotRecord) => {
			const path = [...vf.parents, vf.f].map((f) => itemKey(f, rec));
			return path.some((p) => p === null) ? null : path as string[];
		};
		const groups = new Map<string, Map<string, PivotRecord[]>>();
		for (const rec of kept) {
			const path = pathOf(rec);
			if (!path) continue;
			const parent = path.slice(0, -1).join(","), own = path.join(",");
			if (!groups.has(parent)) groups.set(parent, new Map());
			const g = groups.get(parent)!;
			if (!g.has(own)) g.set(own, []);
			g.get(own)!.push(rec);
		}
		const passing = new Set<string>(), failing = new Set<string>();
		for (const g of groups.values()) {
			const keys = [...g.keys()];
			const ok = vf.pass(keys.map((k) => summary(vf.fld, vf.fn, g.get(k)!)));
			keys.forEach((k, i) => (ok[i] ? passing : failing).add(k));
		}
		kept = kept.filter((rec) => !failing.has(pathOf(rec)?.join(",") ?? ""));
		// Items that pass now and aren't shown, or are shown and don't pass: Excel lays them out again.
		const label = (key: string) => {
			const [f, k] = key.split(",").at(-1)!.split(":").map(Number) as [number, number];
			const el = plan.axes.get(f)?.[k];
			return `${plan.fields[f]}: ${el ? itemText(el) : "(blank)"}`;
		};
		for (const k of passing) if (!vf.shown.has(k) && !k.split(",").slice(0, -1).some((p) => vf.closed.has(p))) refiltered.push(`${label(k)} (now passes its filter)`);
		for (const k of vf.shown) if (!passing.has(k)) refiltered.push(`${label(k)} (no longer passes its filter)`);
	}
	return { kept, refiltered, summary };
}

/** The total of a pivot table's value number `d` over some records. */
function valueTotal(def: Document, summary: ReturnType<typeof evaluate>["summary"]): (d: number, recs: PivotRecord[]) => CellValue {
	const data = kids(kid(def.documentElement, "dataFields"), "dataField");
	return (d, recs) => summary(num(data[d]?.getAttribute("fld")), (data[d]?.getAttribute("subtotal") ?? "sum") as Fn, recs);
}

/** Which records a pivot table's label, value and top-10 filters keep, for one being made. */
export function filteredRecords(def: Document, cache: Document, rows: PivotRecord[], date1904: boolean): Set<PivotRecord> | string {
	const plan = pivotPlan("", def, cache, date1904);
	return typeof plan === "string" ? plan : new Set(evaluate(plan, rows).kept);
}

const ERRORS = new Set(["#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"]);
const sameValue = (a: CellValue, b: CellValue) => a === b || (typeof a === "number" && typeof b === "number" && sameNumber(a, b));

/** Whether a pivot table's lines are just those its records need: none new, and none whose items no longer occur.
 *  `laid`: once it's laid out, when a field that shows its items with no data has lines for those too. */
function sameLines(plan: PivotPlan, recs: PivotRecord[], laid = false): boolean {
	return plan.layout.every(({ order, paths, closed, empties }) => {
		if (!order.length) return true;
		const memo = order.map(() => new Map<string, number>());
		const need = new Set<string>();
		for (const rec of recs) {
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
 *  the pivot table whose part is `only` (`sorted`: it has to end up in the order of its values). Those whose parts are in `must` are laid out again if they need it, or it throws. */
export async function refreshPivots(bytes: Uint8Array, parseXml: ParseXml, serialize: SerializeXml, opts: { fromCache?: boolean; only?: string; must?: Set<string>; sorted?: boolean } = {}): Promise<{ bytes: Uint8Array; report: RefreshReport }> {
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
	/** The other pivot tables that use a cache, each with its definition. */
	const sharersOf = async (cachePath: string, not: string) => {
		const out: { path: string; def: Document }[] = [];
		for (const n of Object.keys(zip.files)) {
			const own = /^(.*\/)_rels\/([^/]+)\.rels$/i.exec(n);
			if (!own || !/pivotTables\/_rels\//i.test(n)) continue;
			const path = own[1]! + own[2]!;
			if (path.toLowerCase() === not.toLowerCase() || !(await relsOf(path)).some((r) => r.type.endsWith("/pivotCacheDefinition") && r.target.toLowerCase() === cachePath.toLowerCase())) continue;
			const x = await text(path);
			if (x) out.push({ path, def: parseXml(x) });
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
	for (const s of sheets) {
		const part = partOf(s);
		const sheetName = s.getAttribute("name") ?? "";
		const here = wb.sheets.find((x) => x.name === sheetName);
		if (!part || !here) continue;
		for (const r of (await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable") && (!opts.only || x.target.toLowerCase() === opts.only.toLowerCase()))) {
			let defXml = await text(r.target);
			const cacheRel = (await relsOf(r.target)).find((x) => x.type.endsWith("/pivotCacheDefinition"));
			const cacheXml = cacheRel ? await text(cacheRel.target) : null;
			if (!defXml || !cacheXml) continue;
			report.tables++;
			let def = parseXml(defXml), cache = parseXml(cacheXml);
			const own = await slicersOf(unescapeText(def.documentElement.getAttribute("name") ?? ""), s.getAttribute("sheetId") ?? "");
			const first = pivotPlan(sheetName, def, cache, wb.date1904, own);
			const cant = (why: string) => { if (opts.must?.has(r.target)) throw new Error(`This slicer's field is a row or column of its pivot table, which Ingot can't lay out again: ${why}. Use the slicer in Excel.`); };
			if (typeof first === "string") { cant(first); report.skipped.push(`${sheetName}: ${first}`); continue; }
			let plan = first;
			const replan = () => { const p = pivotPlan(sheetName, def, cache, wb.date1904, own); if (typeof p === "string") throw new Error(`${sheetName}: ${p}`); return p; };
			const rows = opts.fromCache ? await cacheRecords(cacheRel!.target, cache, text, relsOf, parseXml) : records(plan, wb);
			if (typeof rows === "string") { cant(rows); report.skipped.push(`${plan.name}: ${rows}`); continue; }
			// Groups by year get the years that are new, as Excel's Refresh gives them; undone with the rest if it can't be laid out.
			const sharing = await sharersOf(cacheRel!.target, r.target);
			const sliced = new Set<string>();
			for (const n of Object.keys(zip.files)) if (/^xl\/slicerCaches\/[^/]+\.xml$/i.test(n)) sliced.add(parseXml((await text(n))!).documentElement.getAttribute("sourceName") ?? "");
			const renamed = growNumbers(cache, [def, ...sharing.map((x) => x.def)], rows, (name) => sliced.has(name)) ?? undefined;
			if (renamed) plan = replan();
			const grown = growPicked(cache, [def, ...sharing.map((x) => x.def)], rows, wb.date1904 ?? false);
			if (grown.size) plan = replan();
			if (growYears(cache, [def, ...sharing.map((x) => x.def)], rows, wb.date1904, (name) => sliced.has(name))) plan = replan();
			if (clearBlankFilters(def, cache, rows, sliced)) { defXml = serialize(def); plan = replan(); }
			let got = evaluate(plan, rows);
			if (!got.kept.length) cant("nothing in its data is left to show");
			// Rows or columns to add or drop: laid out again, as Excel's Refresh does, where Ingot can.
			let moved: Map<string, { value: CellValue; style: number }> | null = null;
			const same = sameLines(plan, got.kept);
			if (got.kept.length && (!same || renamed?.size || def.getElementsByTagNameNS("*", "autoSortScope").length)) {
				const others = (await Promise.all((await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable") && x.target !== r.target).map((x) => text(x.target)))).flatMap((x) => (x ? pivotAreas(parseXml(x)) : []));
				const re = relayPivot({ def, cache, plan, recs: got.kept, renamed, sheet: here, wb, others, sharing: sharing.map((x) => x.def), total: valueTotal(def, got.summary), parseXml, ...(def.getElementsByTagNameNS("*", "format").length ? { dxfs: await dxfsOf() } : {}), ...(def.getElementsByTagNameNS("*", "conditionalFormat").length || itemBreaks(def.documentElement) ? { sheetDoc: parseXml((await text(part)) ?? "<worksheet/>") } : {}) });
				if ("why" in re && opts.sorted) { report.skipped.push(re.why); continue; }
				if (("same" in re && re.same) || ("why" in re && same)) {
					// Sorted by a value, and in that order still (or in one Ingot can't tell).
					def = parseXml(defXml);
					cache = parseXml(cacheXml);
					plan = replan();
					got = evaluate(plan, rows);
				} else if ("why" in re) {
					if (re.over && opts.must?.has(r.target)) throw new Error(re.why);
					cant(re.why);
					// As when its fields change, it isn't put over cells that have something in them.
					if (re.over) { report.skipped.push(`${plan.name}: ${re.why}`); continue; }
					// Laying it out may have begun to change these.
					def = parseXml(defXml);
					cache = parseXml(cacheXml);
					plan = replan();
					got = evaluate(plan, rows);
				} else {
					const next = pivotPlan(sheetName, def, cache, wb.date1904, own), fits = typeof next === "string" ? null : evaluate(next, rows);
					if (typeof next === "string" || !fits || !sameLines(next, fits.kept, true)) {
						// Never half done: it stays as it is, and the others are refreshed.
						const why = "its rows and columns couldn't be laid out again";
						cant(why);
						report.skipped.push(`${plan.name}: ${why}`);
						continue;
					}
					plan = next;
					got = fits;
					await dropRecords(cacheRel!.target, cache, rows.length);
					write(r.target, serialize(def));
					write(cacheRel!.target, serialize(cache));
					for (const x of sharing) write(x.path, serialize(x.def));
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
			for (const t of got.refiltered) report.refiltered.push(t);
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
			for (const t of newLines(plan, kept)) if (!report.newItems.includes(t)) report.newItems.push(t);
			const memo = new Map<string, number | string | null>();
			const ids = new Map<El, number>();
			const id = (el: El) => { let n = ids.get(el); if (n === undefined) ids.set(el, n = ids.size); return n; };
			const valueOf = (c: ValueCell, match: [number, El][]) => {
				const key = `${c.fld}|${c.fn}|${match.map(([f, it]) => `${f}:${id(it)}`).sort().join(",")}`;
				if (!memo.has(key)) memo.set(key, summary(c.fld, c.fn, kept.filter((rec) => match.every(([f, it]) => plan.is(f, rec, it)))) as number | string | null);
				return memo.get(key)!;
			};
			for (const c of plan.cells) {
				let v = c.none ? null : c.show ? shownAs(c, c.show, (m) => valueOf(c, m)) : valueOf(c, c.match);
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
	if (!edits.length && !report.relaid.length) return { bytes, report };
	const base = report.relaid.length ? await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }) : bytes;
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

/** Items Excel knows that come together for the first time ("Region > Kind: East > B"), which need a line of their own.
 *  A collapsed item's inner items have none, and an item that's new itself is reported as one. */
function newLines(plan: PivotPlan, recs: PivotRecord[]): string[] {
	const out = new Set<string>();
	// Items a value filter picks are reported as that.
	const filtered = new Set(plan.valueFilters.map((v) => v.f));
	for (const { order, paths } of plan.layout) {
		if (!order.length) continue;
		const open = new Set([...paths].map((p) => p.slice(0, Math.max(0, p.lastIndexOf(",")))));
		const memo = order.map(() => new Map<string, number>());
		const seen = new Set<string>();
		for (const rec of recs) {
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
 *  comparisons and a few functions. A string says why it can't be read. */
export function parseCalc(formula: string, fields: string[]): Node | string {
	const src = formula.replace(/^\s*=/, "");
	let i = 0;
	const space = () => { while (i < src.length && /\s/.test(src[i]!)) i++; };
	const fieldOf = (name: string) => fields.findIndex((x) => x.trim().toLowerCase() === name.trim().toLowerCase());
	const fail = (why: string): never => { throw new Error(why); };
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
			let j = i + 1, name = "";
			for (; j < src.length; j++) { if (src[j] === "'") { if (src[j + 1] === "'") { name += "'"; j++; continue; } break; } name += src[j]; }
			i = j + 1;
			const f = fieldOf(name);
			if (f < 0) fail(`refers to "${name}", which isn't one of its fields`);
			return { k: "field", f };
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
			const f = fieldOf(word[0]);
			if (f < 0) fail(`refers to "${word[0]}", which isn't one of its fields`);
			return { k: "field", f };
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
