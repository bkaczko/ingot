// Numbers grouped in a pivot table (Excel's Group: starting at, ending at, by): "10-19", "20-29"…, with a group before
// the first and one after the last. The groups take the column's own place in the cache.
import { dateGroups, dateRule, groupsNow } from "./pivot-dates";
import { SPARE, addItems, dropItems, pickedItem, usesItem } from "./pivot-relay";
import type { PivotRecord } from "./pivot-refresh";
import type { Rect } from "./styles";
import { indexToCol } from "./xlsx";
import type { Sheet } from "./xlsx";

/** A column of numbers' groups, `step` apart. No `start` or `end`: Excel's own, the least and the most there are. */
export interface NumberGroups { field: number; step: number; start?: number; end?: number }

/** The most groups Ingot makes of one column. */
export const MAX_NUMBER_GROUPS = 5000;

const tidy = (n: number) => Number(n.toPrecision(15));

/** Why these groups won't do, or null. */
export function badGroups(g: NumberGroups, name: string): string | null {
	if (!Number.isFinite(g.step) || g.step <= 0) return `Group ${name} by a number above 0.`;
	if ([g.start, g.end].some((v) => v !== undefined && !Number.isFinite(v))) return `${name}'s groups start and end at numbers.`;
	if (g.start !== undefined && g.end !== undefined && g.start >= g.end) return `${name}'s groups end before they start.`;
	return null;
}

/** The groups' ends and names as Excel gives them, or why they can't be made of `values`. */
export function numberGroups(g: NumberGroups, values: number[], blank?: string): { start: number; end: number; items: string[] } | string {
	const start = g.start ?? values.reduce((a, b) => Math.min(a, b), Infinity), end = g.end ?? values.reduce((a, b) => Math.max(a, b), -Infinity);
	if (!Number.isFinite(start) || !Number.isFinite(end)) return "it has no numbers";
	if (start > end) return "its groups would end before they start";
	const count = Math.max(1, Math.ceil((end - start) / g.step - 1e-9));
	if (count > MAX_NUMBER_GROUPS) return `it would have ${count.toLocaleString("en-US")} groups. Group it by a larger number`;
	const at = (i: number) => tidy(start + i * g.step), top = at(count);
	// Whole numbers stop short of the next group ("10-19"); others name where it starts ("0.5-1").
	const whole = [start, g.step, ...values].every(Number.isInteger);
	const items = Array.from({ length: count }, (_, i) => `${at(i)}-${whole && !(i === count - 1 && top === end) ? at(i + 1) - 1 : at(i + 1)}`);
	// Nothing is below a start that's the least there is, so that group is the empty cells' alone.
	return { start, end, items: [blank === undefined ? `<${start}` : g.start === undefined ? blank : `<${start} or ${blank}`, ...items, `>${top}`] };
}

/** The group a number is in, by its place among `count`: empty cells go in the first, before them all. */
export function numberGroup(v: unknown, start: number, end: number, step: number, count: number): number | null {
	if (v === null || v === "") return 0;
	if (typeof v !== "number") return null;
	if (v < start) return 0;
	return v > end ? count - 1 : Math.min(count - 2, Math.floor((v - start) / step + 1e-9) + 1);
}

type El = Element;
const elements = (el: El | null | undefined): El[] => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const off = (v: string | null) => v === "0" || v === "false";

/** The groups a range's rule in the file makes: its ends only when they were typed. */
export function groupsOf(field: number, range: El): NumberGroups {
	const at = (a: string) => Number(range.getAttribute(a) ?? 0);
	return { field, step: Number(range.getAttribute("groupInterval") ?? 1), ...(off(range.getAttribute("autoStart")) ? { start: at("startNum") } : {}), ...(off(range.getAttribute("autoEnd")) ? { end: at("endNum") } : {}) };
}

/** The columns with numbers and nothing else (empty cells aside), from 0, that aren't `dates`. */
export function numberColumns(sheet: Sheet, rect: Rect, dates: number[]): number[] {
	return Array.from({ length: rect.c2 - rect.c1 + 1 }, (_, i) => i).filter((i) => {
		if (dates.includes(i)) return false;
		let some = false;
		for (let r = rect.r1 + 1; r <= rect.r2; r++) {
			const v = sheet.cells.get(`${indexToCol(rect.c1 + i)}${r}`)?.value ?? null;
			if (typeof v === "number") some = true;
			else if (v !== null && v !== "") return false;
		}
		return some;
	});
}

/** The names a cache's groups had before they moved, by field and place, and how many groups each field has now. */
export type MovedGroups = Map<number, { was: Map<number, string>; now: number }>;
const groupLists = (cache: Document) => kids(kid(cache.documentElement, "cacheFields"), "cacheField").map((cf) => elements(kid(kid(cf, "fieldGroup"), "groupItems")));

/** What moved in a cache whose groups in `renamed` had those names. */
export const movedGroups = (cache: Document, renamed: ReadonlyMap<El, string>): MovedGroups => new Map(groupLists(cache).map((items, f) =>
	[f, { was: new Map(items.flatMap((it, i) => (renamed.has(it) ? [[i, renamed.get(it)!] as const] : []))), now: items.filter((it) => !SPARE.has(it)).length }]));

/** Marks what moved in the cache, read again for another pivot table on it. Returns the groups' names from before. */
export function markMoved(cache: Document, moved: MovedGroups): Map<El, string> {
	const names = new Map<El, string>();
	for (const [f, items] of groupLists(cache).entries()) for (const [i, it] of items.entries()) {
		const { was, now } = moved.get(f)!;
		if (i >= now) SPARE.add(it);
		else if (was.has(i)) names.set(it, was.get(i)!);
	}
	return names;
}

/** Takes the groups that are gone out of the cache and the pivot tables on it (`defs`), laid out without them. */
export function dropSpare(cache: Document, defs: Document[]): void {
	for (const [f, cf] of kids(kid(cache.documentElement, "cacheFields"), "cacheField").entries()) {
		const list = kid(kid(cf, "fieldGroup"), "groupItems"), items = elements(list), n = items.filter((it) => !SPARE.has(it)).length;
		if (!list || n === items.length) continue;
		for (const it of items.slice(n)) list.removeChild(it);
		list.setAttribute("count", String(n));
		for (const def of defs) dropItems(def, f, n);
	}
}

/** Whether groups of numbers from `from` to `to` are named as Excel names them, for whole numbers or for others: the
 *  cache's own word on which they are can be from before. */
const namedSo = (g: NumberGroups, from: number, to: number, had: string[]): boolean => [[], [0.5]].some((like) => {
	const was = numberGroups({ ...g, start: from, end: to }, like);
	return typeof was !== "string" && was.items.length === had.length && was.items.every((v, i) => i === 0 || v === had[i]);
});

/** A column's numbers and whether it has empty cells; null when it has anything else, or no numbers. */
function numbersOf(records: PivotRecord[], f: number): { nums: number[]; empty: boolean } | null {
	const vals = records.map((r) => r[f] ?? null), nums = vals.filter((v): v is number => typeof v === "number"), none = vals.filter((v) => v === null || v === "").length;
	return nums.length && nums.length + none === vals.length ? { nums, empty: none > 0 } : null;
}

/** Moves the end Excel sets itself to the most there is now, where that leaves every group its name (25 to 26 in
 *  "23-32"). Returns whether any moved. */
export function growEnds(cache: Document, records: PivotRecord[]): boolean {
	let grew = false;
	for (const [f, cf] of kids(kid(cache.documentElement, "cacheFields"), "cacheField").entries()) {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), of = range && numbersOf(records, f);
		if (!g || !range || !of || (range.getAttribute("groupBy") ?? "range") !== "range" || Number(g.getAttribute("base") ?? f) !== f || off(range.getAttribute("autoEnd"))) continue;
		const had = elements(kid(g, "groupItems")).map((it) => it.getAttribute("v") ?? ""), from = Number(range.getAttribute("startNum") ?? 0), to = Number(range.getAttribute("endNum") ?? 0);
		const now = numberGroups(groupsOf(f, range), of.nums);
		if (typeof now === "string" || now.start !== from || now.end === to || now.items.length !== had.length || now.items.some((v, i) => i > 0 && v !== had[i])) continue;
		range.setAttribute("endNum", String(now.end));
		grew = true;
	}
	return grew;
}

/** Groups the numbers, and dates grouped by several days, again from the records' first to their last, where Excel sets
 *  those ends itself, as its Refresh does: in the cache, and the pivot tables on it (`defs`). Returns the groups now
 *  named otherwise, with the names they had, which the cells still show; null when nothing changed. Groups that other
 *  pivot tables show are left, unless those can be laid out again too: `joint` is told which of `defs` they are. */
export function growNumbers(cache: Document, defs: Document[], records: PivotRecord[], date1904: boolean, skip: (field: string) => boolean, joint?: (shown: number[]) => void): Map<El, string> | null {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	const renamed = new Map<El, string>();
	let grew = false;
	for (const [f, cf] of fields.entries()) {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), list = kid(g, "groupItems");
		if (!g || !range || !list || Number(g.getAttribute("base") ?? f) !== f || skip(cf.getAttribute("name") ?? "")) continue;
		const by = range.getAttribute("groupBy") ?? "range", dated = by === "days" && Number(range.getAttribute("groupInterval") ?? 1) > 1;
		if (by !== "range" && !dated) continue;
		const had = elements(list).filter((it) => !SPARE.has(it)).map((it) => it.getAttribute("v") ?? ""), rule: { start?: number; end?: number } = dated ? dateRule(f, range, date1904)! : groupsOf(f, range);
		const before = dated ? groupsNow(range, date1904) : null;
		if (typeof before === "string") continue;
		const from = Number(range.getAttribute("startNum") ?? 0), to = Number(range.getAttribute("endNum") ?? 0);
		const of = numbersOf(records, f);
		if (!of) continue;
		const { nums, empty } = of;
		// Named as Excel names them: anything else is left.
		if (before) {
			const was = before.items("days");
			if (was.length !== had.length || was.some((v, i) => i > 0 && v !== had[i])) continue;
		} else if (!namedSo(groupsOf(f, range), from, to, had)) continue;
		const days = dated ? nums.some((v) => v < 0) ? "some aren't dates" : dateGroups(nums, date1904, rule) : null;
		if (typeof days === "string") continue;
		const now = days ? { start: days.start, end: days.end, items: days.items("days", undefined, empty ? "(blank)" : undefined) } : numberGroups(groupsOf(f, range), nums, empty ? "(blank)" : undefined);
		if (typeof now === "string") continue;
		// The first group, for empty cells, keeps its name once there are none.
		if (now.items.length === had.length && now.items.every((v, i) => v === had[i] || (i === 0 && !empty))) continue;
		const gone = (x: number) => x >= now.items.length;
		const pfs = defs.map((d) => kids(kid(d.documentElement, "pivotFields"), "pivotField")[f]);
		// Items hidden or named by hand would be other groups once they all start elsewhere.
		const moves = before ? now.start !== before.start : now.start !== from;
		if (pfs.some((pf) => kids(kid(pf, "items"), "item").some((it) => (moves || gone(Number(it.getAttribute("x") ?? -1))) && (it.getAttribute("h") === "1" || it.getAttribute("n") !== null)))) continue;
		// Nor where the one picked in a filter would be another, or something goes by a group that's gone.
		if (defs.some((d) => pickedItem(d, f, (x) => x > 0 && (x < had.length - 1 || now.items.length > had.length) && had[x] !== now.items[x]))) continue;
		if (gone(had.length - 1) && defs.some((d) => usesItem(d, f, gone))) continue;
		// Nor can another pivot table on this cache follow, laid out by the names it shows.
		const shown = gone(had.length - 1) || had.some((v, i) => v !== now.items[i] && i < had.length - 1) ? pfs.flatMap((pf, i) => (i && /^axis(Row|Col)$/.test(pf?.getAttribute("axis") ?? "") ? [i] : [])) : [];
		if (shown.length) {
			if (!joint) continue;
			joint(shown);
		}
		for (const el of elements(list)) list.removeChild(el);
		for (const [i, v] of now.items.entries()) { const s = cache.createElementNS(cache.documentElement.namespaceURI, "s"); s.setAttribute("v", v); list.appendChild(s); if (had[i] !== undefined && had[i] !== v) renamed.set(s, had[i]); }
		for (const v of had.slice(now.items.length)) { const s = cache.createElementNS(cache.documentElement.namespaceURI, "s"); s.setAttribute("v", v); SPARE.add(s); list.appendChild(s); }
		list.setAttribute("count", String(elements(list).length));
		range.setAttribute(dated ? "startDate" : "startNum", String(now.start));
		range.setAttribute(dated ? "endDate" : "endNum", String(now.end));
		const added = Array.from({ length: Math.max(0, now.items.length - had.length) }, (_, i) => had.length + i);
		// The empty cells' group stays last.
		if (added.length) for (const def of defs) addItems(def, f, added, [], (x) => (x === 0 && empty && !dated && rule.start === undefined ? Infinity : x));
		grew = true;
	}
	return grew ? renamed : null;
}
