// Dates grouped in a pivot table (Excel's Group: by years, quarters, months or days). A date column's groups are fields
// of their own: the finest one used takes the column's place in the cache, and the others are added after its columns.
import { keyOf, secondsOf } from "./pivot-layout";
import { addItems } from "./pivot-relay";
import type { PivotRecord } from "./pivot-refresh";
import { isDateFormat } from "./format";
import type { Rect } from "./styles";
import { indexToCol } from "./xlsx";
import type { CellValue, Sheet, Workbook } from "./xlsx";

type El = Element;
const elements = (el: El | null | undefined): El[] => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];

/** What dates can be grouped by, finest first. */
export const DATE_UNITS = ["days", "months", "quarters", "years"] as const;
export type DateUnit = (typeof DATE_UNITS)[number];
/** Groups made in Excel that Ingot keeps as they are (items picked by hand…), by level: fields of their own too. */
export const OWN_UNITS = ["group", "group 2", "group 3", "group 4"] as const;
const FIELD_UNITS = [...DATE_UNITS, ...OWN_UNITS] as const;
export type FieldUnit = (typeof FIELD_UNITS)[number];
export const isDateUnit = (u: FieldUnit | undefined): u is DateUnit => (DATE_UNITS as readonly string[]).includes(u ?? "");

/** A date column's groups as field numbers, for a source of `width` columns: past the columns' own numbers. */
export const groupField = (width: number, field: number, unit: FieldUnit) => width * (FIELD_UNITS.indexOf(unit) + 1) + field;
/** The column a field number reads, and what its dates are grouped by if they are. */
export const fieldUnit = (width: number, n: number): { field: number; unit?: FieldUnit } => (n < width ? { field: n } : { field: n % width, unit: FIELD_UNITS[Math.floor(n / width) - 1] });
/** A calculated field's number, after every group's. */
export const calcNumber = (width: number, i: number) => width * (FIELD_UNITS.length + 1) + i;
/** Which calculated field a number is, or -1. */
export const calcAt = (width: number, n: number) => n - calcNumber(width, 0);
/** A field by its number, in words: "Date (years)". */
export const fieldLabel = (headings: string[], n: number): string => {
	const { field, unit } = fieldUnit(headings.length, n);
	return `${headings[field] ?? "A field"}${unit ? ` (${unit})` : ""}`;
};
/** What a field's own choices (its filter, names, order) are kept by. */
export const fieldKey = (heading: string, unit?: FieldUnit) => `${heading.trim().toLowerCase()}${unit ? `\u0000${unit}` : ""}`;

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const DAY = 86400;
const dayOf = (serial: number, date1904: boolean) => Math.floor(secondsOf(serial, date1904) / DAY);
const dateOf = (day: number) => new Date(day * DAY * 1000);
const iso = (day: number) => dateOf(day).toISOString().slice(0, 19);
const said = (day: number) => { const d = dateOf(day); return `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${d.getUTCFullYear()}`; };
/** A leap year's days, as Excel lists them (29-Feb always there). */
const leapDay = (d: Date) => Math.round((Date.UTC(2000, d.getUTCMonth(), d.getUTCDate()) - Date.UTC(2000, 0, 1)) / (DAY * 1000));

/** The groups of a column's dates: each unit's items ("<1/5/2024", Jan … Dec, ">3/2/2025") and the one a date is in. */
export interface DateGroups { start: string; end: string; items: (unit: DateUnit, own?: string[], blank?: string) => string[]; index: (unit: DateUnit, serial: CellValue) => number }

/** What tells a group from the others when its field is laid out again. The first and last go by their place, as their
 *  text ("<1/5/2024") follows the dates. */
export const groupItemKey = (text: string, i: number, count: number) => (i === 0 ? "gfirst" : i === count - 1 ? "glast" : keyOf(text));

export function dateGroups(values: number[], date1904: boolean): DateGroups {
	const days = values.map((v) => dayOf(v, date1904));
	// Excel ends them at the day after the last.
	const first = days.reduce((a, b) => Math.min(a, b)), last = days.reduce((a, b) => Math.max(a, b)) + 1;
	const year0 = dateOf(first).getUTCFullYear(), years = dateOf(last - 1).getUTCFullYear() - year0 + 1;
	const inner = (unit: DateUnit): string[] => {
		switch (unit) {
			case "years": return Array.from({ length: years }, (_, i) => String(year0 + i));
			case "quarters": return ["Qtr1", "Qtr2", "Qtr3", "Qtr4"];
			case "months": return MONTHS;
			case "days": return Array.from({ length: 366 }, (_, i) => { const d = new Date(Date.UTC(2000, 0, 1 + i)); return `${d.getUTCDate()}-${MONTHS[d.getUTCMonth()]!}`; });
		}
	};
	return {
		start: iso(first), end: iso(last),
		items: (unit, own, blank) => { const list = inner(unit); return [blank ?? `<${said(first)}`, ...(unit !== "years" && own?.length === list.length ? own : list), `>${said(last)}`]; },
		index: (unit, serial) => {
			// Empty cells go in the first group, as Excel puts them.
			if (typeof serial !== "number") return 0;
			const d = dateOf(dayOf(serial, date1904));
			switch (unit) {
				case "years": return d.getUTCFullYear() - year0 + 1;
				case "quarters": return Math.floor(d.getUTCMonth() / 3) + 1;
				case "months": return d.getUTCMonth() + 1;
				case "days": return leapDay(d) + 1;
			}
		},
	};
}

/** The columns of `rect` that hold only dates (and empty cells), from 0: those that can be grouped. */
export function dateColumns(sheet: Sheet, rect: Rect, styles: Workbook["styles"]): number[] {
	const out: number[] = [];
	for (let c = rect.c1; c <= rect.c2; c++) {
		let ok = rect.r2 > rect.r1, any = false;
		for (let r = rect.r1 + 1; ok && r <= rect.r2; r++) {
			const cell = sheet.cells.get(`${indexToCol(c)}${r}`), v = cell?.value ?? null;
			if (v === null || v === "") continue;
			ok = typeof v === "number" && v >= 0 && (any || isDateFormat(styles?.[cell?.style ?? 0]?.fmt ?? ""));
			any = true;
		}
		if (ok && any) out.push(c - rect.c1);
	}
	return out;
}

/** The cache's groups, by field: what each is grouped by and the field it groups. Those Ingot can't make itself (of
 *  numbers, of items picked by hand, of several days, or with their own start or end) are `own`, kept as they are: one
 *  that takes its column's place has no unit. Or why they can't be read. */
export function readGroups(cacheFields: El[]): Map<number, { base: number; unit?: FieldUnit; own?: "range" | "picked" }> | string {
	const all = cacheFields.flatMap((cf, f) => {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), unit = DATE_UNITS.find((u) => u === range?.getAttribute("groupBy"));
		// One that only names the groups made of it.
		if (!g || !kid(g, "groupItems")) return [];
		const own = [range?.getAttribute("autoStart"), range?.getAttribute("autoEnd")].some((v) => v === "0" || v === "false");
		return [{ f, base: Number(g.getAttribute("base") ?? f), unit, range: !!range, picked: !!kid(g, "discretePr"), usual: !!unit && (range?.getAttribute("groupInterval") ?? "1") === "1" && !own }];
	});
	const out = new Map<number, { base: number; unit?: FieldUnit; own?: "range" | "picked" }>(), levels = new Map<number, number>();
	for (const g of all) {
		if (all.every((x) => x.base !== g.base || x.usual)) { out.set(g.f, { base: g.base, unit: g.unit }); continue; }
		if (!g.range && !g.picked) return "its groups can't be read";
		const level = levels.get(g.base) ?? 0;
		if (g.f !== g.base) levels.set(g.base, level + 1);
		if (level >= OWN_UNITS.length) return "it has more groups of one field than Ingot follows";
		out.set(g.f, { base: g.base, own: g.range ? "range" : "picked", ...(g.f === g.base ? {} : { unit: OWN_UNITS[level]! }) });
	}
	return out;
}

/** Adds the years the records have now to the cache's groups by year, and to the pivot tables on it (`defs`), as Excel's
 *  Refresh does. Returns whether any were added; other groups (Jan to Dec) have every item already. */
export function growYears(cache: Document, defs: Document[], records: PivotRecord[], date1904: boolean, skip: (field: string) => boolean): boolean {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	let grew = false;
	for (const [f, cf] of fields.entries()) {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), list = kid(g, "groupItems");
		if (!g || !list || range?.getAttribute("groupBy") !== "years" || skip(cf.getAttribute("name") ?? "")) continue;
		if ([range.getAttribute("autoStart"), range.getAttribute("autoEnd")].some((v) => v === "0" || v === "false")) continue;
		const base = Number(g.getAttribute("base") ?? f), items = elements(list);
		const from = Number((range.getAttribute("startDate") ?? "").slice(0, 4)), to = from + items.length - 3;
		// As Excel lists them, a year each: anything else is left.
		if (!from || items.length < 3 || items.slice(1, -1).some((it, i) => it.getAttribute("v") !== String(from + i))) continue;
		const values = records.map((r) => r[base] ?? null).filter((v): v is number => typeof v === "number" && v >= 0);
		if (!values.length) continue;
		const now = dateGroups(values, date1904), first = Number(now.start.slice(0, 4)), last = first + now.items("years").length - 3;
		const before = Math.max(0, from - first), after = Math.max(0, last - to);
		if (!before && !after) continue;
		const add = (year: number, at: El) => { const s = cache.createElementNS(cache.documentElement.namespaceURI, "s"); s.setAttribute("v", String(year)); list.insertBefore(s, at); };
		for (let y = from - before; y < from; y++) add(y, items[1]!);
		for (let y = to + 1; y <= to + after; y++) add(y, items.at(-1)!);
		const count = items.length + before + after;
		list.setAttribute("count", String(count));
		// Every group of these dates starts and ends together.
		for (const other of fields) {
			const og = kid(other, "fieldGroup"), r = kid(og, "rangePr");
			if (!r?.getAttribute("startDate") || Number(og!.getAttribute("base") ?? -1) !== base) continue;
			if (now.start < r.getAttribute("startDate")!) r.setAttribute("startDate", now.start);
			if (now.end > (r.getAttribute("endDate") ?? "")) r.setAttribute("endDate", now.end);
		}
		// An item's place in the cache's list: those after the new ones move along.
		const moved = (x: number) => (x === 0 ? 0 : x === items.length - 1 ? count - 1 : x + before);
		const added = [...Array.from({ length: before }, (_, i) => 1 + i), ...Array.from({ length: after }, (_, i) => items.length - 1 + before + i)];
		for (const def of defs) {
			const pf = kids(kid(def.documentElement, "pivotFields"), "pivotField")[f];
			for (const it of kids(kid(pf, "items"), "item")) if (it.getAttribute("x") !== null) it.setAttribute("x", String(moved(Number(it.getAttribute("x")))));
			addItems(def, f, added, [], true);
		}
		grew = true;
	}
	return grew;
}

/** A date of the cache's list of a grouped column. */
export const isoSecond = (v: CellValue, date1904: boolean) => new Date(secondsOf(v as number, date1904) * 1000).toISOString().slice(0, 19);
