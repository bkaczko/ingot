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
const isoAt = (seconds: number) => new Date(seconds * 1000).toISOString().slice(0, 19);
const said = (day: number) => { const d = dateOf(day); return `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${d.getUTCFullYear()}`; };
/** A leap year's days, as Excel lists them (29-Feb always there). */
const leapDay = (d: Date) => Math.round((Date.UTC(2000, d.getUTCMonth(), d.getUTCDate()) - Date.UTC(2000, 0, 1)) / (DAY * 1000));

/** How a column's dates are grouped when it isn't by Excel's own ends: from and up to days typed (as the sheet's
 *  numbers), and by several days at a time ("1/1/2024 - 1/7/2024"), which goes with no other group. */
export interface DateRule { field: number; days?: number; start?: number; end?: number }

const off = (v: string | null | undefined) => v === "0" || v === "false";
/** A date of the file ("2024-01-04T00:00:00") as the sheet's number. */
export const serialOf = (iso: string, date1904: boolean) => { const s = Date.parse(`${iso.replace(/Z$/, "")}Z`) / 1000 / DAY + 25569; return date1904 ? s - 1462 : s < 61 ? s - 1 : s; };
/** The rule a grouped column has in the file, or null when it's Excel's usual one. */
export function dateRule(field: number, range: El, date1904: boolean): DateRule | null {
	const at = (own: string, a: string) => (off(range.getAttribute(own)) ? serialOf(range.getAttribute(a) ?? "", date1904) : undefined);
	const days = Number(range.getAttribute("groupInterval") ?? 1), start = at("autoStart", "startDate"), end = at("autoEnd", "endDate");
	return days === 1 && start === undefined && end === undefined ? null : { field, ...(days === 1 ? {} : { days }), ...(start === undefined ? {} : { start }), ...(end === undefined ? {} : { end }) };
}
/** The groups `range` has now, from the first and last days it names, as Ingot would list them. */
export function groupsNow(range: El, date1904: boolean): DateGroups | string {
	const [start, end] = ["startDate", "endDate"].map((a) => serialOf(range.getAttribute(a) ?? "", date1904)), days = Number(range.getAttribute("groupInterval") ?? 1);
	return [start, end, days].every(Number.isFinite) && start! >= 0 && days >= 1 ? dateGroups([start!], date1904, { days, start, end }) : "they can't be read";
}

/** The most groups of several days Ingot makes of one column. */
const MAX_SPANS = 5000;

/** Why this won't do, or null. */
export function badDates(g: DateRule, name: string, units: DateUnit[]): string | null {
	if (g.days !== undefined && !(Number.isInteger(g.days) && g.days > 0 && g.days <= 32767)) return `Group ${name} by a whole number of days, 1 or more.`;
	if ((g.days ?? 1) > 1 && units.some((u) => u !== "days")) return `${name} is grouped by ${g.days} days at a time, which can't go with its other groups. Use one or the other.`;
	if ([g.start, g.end].some((v) => v !== undefined && !(Number.isFinite(v) && v >= 0))) return `${name}'s groups start and end at dates.`;
	if (g.start !== undefined && g.end !== undefined && g.start >= g.end) return `${name}'s groups end before they start.`;
	return null;
}

/** The groups of a column's dates: each unit's items ("<1/5/2024", Jan … Dec, ">3/2/2025") and the one a date is in. */
export interface DateGroups { start: string; end: string; past: string; rule: string; every: number; items: (unit: DateUnit, own?: string[], blank?: string) => string[]; index: (unit: DateUnit, serial: CellValue) => number }

/** What tells a group from the others when its field is laid out again. The first and last go by their place, as their
 *  text ("<1/5/2024") follows the dates. */
export const groupItemKey = (text: string, i: number, count: number) => (i === 0 ? "gfirst" : i === count - 1 ? "glast" : keyOf(text));

export function dateGroups(values: number[], date1904: boolean, g?: Omit<DateRule, "field">): DateGroups | string {
	const at = values.map((v) => secondsOf(v, date1904)), least = at.reduce((a, b) => Math.min(a, b)), most = at.reduce((a, b) => Math.max(a, b));
	// Excel ends whole days at the day after the last.
	const past = most % DAY ? most : most + DAY;
	const from = g?.start === undefined ? least : secondsOf(g.start, date1904), to = g?.end === undefined ? past : secondsOf(g.end, date1904);
	if (from >= to) return "its groups would end before they start";
	const first = Math.floor(from / DAY), last = Math.floor(to / DAY), lastDay = g?.end === undefined ? Math.floor(most / DAY) : last;
	const year0 = dateOf(first).getUTCFullYear(), years = dateOf(lastDay).getUTCFullYear() - year0 + 1;
	const every = g?.days ?? 1, spans = Math.ceil((to - from) / (every * DAY));
	if (every > 1 && spans > MAX_SPANS) return `it would have ${spans.toLocaleString("en-US")} groups. Group it by more days`;
	const inner = (unit: DateUnit): string[] => {
		switch (unit) {
			case "years": return Array.from({ length: years }, (_, i) => String(year0 + i));
			case "quarters": return ["Qtr1", "Qtr2", "Qtr3", "Qtr4"];
			case "months": return MONTHS;
			case "days": if (every > 1) return Array.from({ length: spans }, (_, i) => `${said(first + i * every)} - ${said(Math.min(last, first + (i + 1) * every - 1))}`);
				return Array.from({ length: 366 }, (_, i) => { const d = new Date(Date.UTC(2000, 0, 1 + i)); return `${d.getUTCDate()}-${MONTHS[d.getUTCMonth()]!}`; });
		}
	};
	return {
		start: isoAt(from), end: isoAt(to), past: isoAt(past), every,
		rule: `${g?.start === undefined ? "" : ` autoStart="0"`}${g?.end === undefined ? "" : ` autoEnd="0"`}`,
		items: (unit, own, blank) => { const list = inner(unit); return [blank === undefined ? `<${said(first)}` : g?.start === undefined ? blank : `<${said(first)} or ${blank}`, ...(unit !== "years" && every === 1 && own?.length === list.length ? own : list), `>${said(last)}`]; },
		index: (unit, serial) => {
			// Empty cells go in the first group, as Excel puts them.
			if (typeof serial !== "number") return 0;
			const day = dayOf(serial, date1904), d = dateOf(day);
			if (day < first) return 0;
			if (day > last) return inner(unit).length + 1;
			if (every > 1) return Math.min(spans, Math.floor((day - first) / every)) + 1;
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
 *  numbers, of items picked by hand) are `own`, kept as they are: one
 *  that takes its column's place has no unit. Or why they can't be read. */
export function readGroups(cacheFields: El[], date1904: boolean): Map<number, { base: number; unit?: FieldUnit; own?: "range" | "picked"; rule?: DateRule | null }> | string {
	const all = cacheFields.flatMap((cf, f) => {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), unit = DATE_UNITS.find((u) => u === range?.getAttribute("groupBy"));
		// One that only names the groups made of it.
		if (!g || !kid(g, "groupItems")) return [];
		const rule = unit ? dateRule(f, range!, date1904) : null, ends = [rule?.start, rule?.end], several = (rule?.days ?? 1) > 1;
		// Several days' groups are named by their dates: only as Ingot names them can it tell them apart.
		const now = several ? groupsNow(range!, date1904) : null, list = elements(kid(g, "groupItems")).map((it) => it.getAttribute("v") ?? "");
		const known = !several || (unit === "days" && !!now && typeof now !== "string" && now.items("days").every((v, i) => i === 0 || v === list[i]) && now.items("days").length === list.length);
		return [{ f, base: Number(g.getAttribute("base") ?? f), unit, range: !!range, picked: !!kid(g, "discretePr"), rule, several, ends: ends.join("|"), usual: !!unit && known && ends.every((v) => v === undefined || Number.isFinite(v)) }];
	});
	// All of a column's groups start and end together, and several days go with no other.
	for (const g of all) { const of = all.filter((x) => x.base === g.base); if (of.some((x) => x.ends !== g.ends || (x.several && of.length > 1))) g.usual = false; }
	const out = new Map<number, { base: number; unit?: FieldUnit; own?: "range" | "picked"; rule?: DateRule | null }>(), levels = new Map<number, number>();
	for (const g of all) {
		if (all.every((x) => x.base !== g.base || x.usual)) { out.set(g.f, { base: g.base, unit: g.unit, rule: g.rule }); continue; }
		if (!g.range && !g.picked) return "its groups can't be read";
		const level = levels.get(g.base) ?? 0;
		if (g.f !== g.base) levels.set(g.base, level + 1);
		if (level >= OWN_UNITS.length) return "it has more groups of one field than Ingot follows";
		out.set(g.f, { base: g.base, own: g.range ? "range" : "picked", ...(g.f === g.base ? {} : { unit: OWN_UNITS[level]! }) });
	}
	return out;
}

/** Says in the cache that a grouped column has empty cells once the records have some, without which Excel ungroups it
 *  at its next refresh, and names its dates' first group for them as Excel does. Returns the groups now named otherwise,
 *  with the names they had. `joint` as for growNumbers. */
export function admitBlanks(cache: Document, defs: Document[], records: PivotRecord[], date1904: boolean, skip: (field: string) => boolean, joint?: (shown: number[]) => void): Map<El, string> {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField"), renamed = new Map<El, string>(), fresh = new Set<number>();
	for (const [f, cf] of fields.entries()) {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), first = elements(kid(g, "groupItems"))[0], base = Number(g?.getAttribute("base") ?? f);
		if (!range || !first || !records.some((r) => (r[base] ?? null) === null || r[base] === "")) continue;
		const shared = kid(fields[base], "sharedItems");
		if (shared && !/^(1|true)$/.test(shared.getAttribute("containsBlank") ?? "")) {
			fresh.add(base);
			shared.removeAttribute("containsSemiMixedTypes");
			shared.setAttribute("containsBlank", "1");
			if (elements(shared).length) {
				shared.appendChild(cache.createElementNS(cache.documentElement.namespaceURI, "m"));
				shared.setAttribute("count", String(elements(shared).length));
			}
		}
		const was = first.getAttribute("v") ?? "", typed = off(range.getAttribute("autoStart"));
		// Groups of several days are laid out again with their name (growNumbers), but where another pivot table shows them.
		const several = Number(range.getAttribute("groupInterval") ?? 1) > 1 && (typed || f !== base || !fresh.has(base));
		if (!DATE_UNITS.some((u) => u === range.getAttribute("groupBy")) || several || !/^<\d+\/\d+\/\d+$/.test(was) || skip(cf.getAttribute("name") ?? "")) continue;
		// Another pivot table on this cache may show the group by the name it had.
		const shown = typed || !fresh.has(base) ? defs.flatMap((d, i) => (i && /^axis(Row|Col)$/.test(kids(kid(d.documentElement, "pivotFields"), "pivotField")[f]?.getAttribute("axis") ?? "") ? [i] : [])) : [];
		if (shown.length && !joint) continue;
		// The groups around it (years of months) go by the first date alone.
		const least = records.reduce((a, r) => { const v = r[base]; return typeof v === "number" && v < a ? v : a; }, Infinity);
		const now = f === base ? (typed ? `${was} or (blank)` : "(blank)") : typed || !(least >= 0 && least < Infinity) ? was : `<${said(Math.floor(secondsOf(least, date1904) / DAY))}`;
		if (now === was) continue;
		if (shown.length) joint!(shown);
		first.setAttribute("v", now);
		renamed.set(first, was);
	}
	return renamed;
}

/** Adds the years the records have now to the cache's groups by year, and to the pivot tables on it (`defs`), as Excel's
 *  Refresh does. Returns whether any were added; other groups (Jan to Dec) have every item already. */
export function growYears(cache: Document, defs: Document[], records: PivotRecord[], date1904: boolean, skip: (field: string) => boolean): boolean {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	let grew = false;
	for (const [f, cf] of fields.entries()) {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), list = kid(g, "groupItems");
		if (!g || !list || range?.getAttribute("groupBy") !== "years" || skip(cf.getAttribute("name") ?? "")) continue;
		const base = Number(g.getAttribute("base") ?? f), items = elements(list);
		const from = Number((range.getAttribute("startDate") ?? "").slice(0, 4)), to = from + items.length - 3;
		// As Excel lists them, a year each: anything else is left.
		if (!from || items.length < 3 || items.slice(1, -1).some((it, i) => it.getAttribute("v") !== String(from + i))) continue;
		const values = records.map((r) => r[base] ?? null).filter((v): v is number => typeof v === "number" && v >= 0);
		if (!values.length) continue;
		const now = dateGroups(values, date1904, dateRule(f, range, date1904) ?? undefined);
		if (typeof now === "string") continue;
		const first = Number(now.start.slice(0, 4)), last = first + now.items("years").length - 3;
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
			if (!off(r.getAttribute("autoStart")) && now.start < r.getAttribute("startDate")!) r.setAttribute("startDate", now.start);
			if (!off(r.getAttribute("autoEnd")) && now.end > (r.getAttribute("endDate") ?? "")) r.setAttribute("endDate", now.end);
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
