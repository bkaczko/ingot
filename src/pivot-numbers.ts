// Numbers grouped in a pivot table (Excel's Group: starting at, ending at, by): "10-19", "20-29"…, with a group before
// the first and one after the last. The groups take the column's own place in the cache.
import { addItems } from "./pivot-relay";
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

/** Groups the numbers again when the records have some past the ends Excel sets itself, or empty cells for the first
 *  time, as its Refresh does: in the cache, and the pivot tables on it (`defs`). Returns the groups now named
 *  otherwise, with the names they had, which the cells still show; null when nothing changed. */
export function growNumbers(cache: Document, defs: Document[], records: PivotRecord[], skip: (field: string) => boolean): Map<El, string> | null {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	const renamed = new Map<El, string>();
	let grew = false;
	for (const [f, cf] of fields.entries()) {
		const g = kid(cf, "fieldGroup"), range = kid(g, "rangePr"), list = kid(g, "groupItems");
		if (!g || !range || !list || (range.getAttribute("groupBy") ?? "range") !== "range" || Number(g.getAttribute("base") ?? f) !== f || skip(cf.getAttribute("name") ?? "")) continue;
		const had = elements(list).map((it) => it.getAttribute("v") ?? ""), rule = groupsOf(f, range), from = Number(range.getAttribute("startNum") ?? 0), to = Number(range.getAttribute("endNum") ?? 0);
		const vals = records.map((r) => r[f] ?? null), empty = vals.some((v) => v === null || v === ""), nums = vals.filter((v): v is number => typeof v === "number");
		if (!nums.length || nums.length + vals.filter((v) => v === null || v === "").length !== vals.length) continue;
		const past = nums.some((v) => (rule.start === undefined && v < from) || (rule.end === undefined && v > to));
		if (!past && !(empty && had[0] === `<${from}`)) continue;
		// Named as Excel names them: anything else is left.
		const integers = kid(cf, "sharedItems")?.getAttribute("containsInteger");
		const was = numberGroups({ ...rule, start: from, end: to }, integers === "1" || integers === "true" ? [] : [0.5]);
		if (typeof was === "string" || was.items.length !== had.length || was.items.some((v, i) => i > 0 && v !== had[i])) continue;
		const now = numberGroups(rule, nums, empty ? "(blank)" : undefined);
		if (typeof now === "string" || now.items.length < had.length) continue;
		const pfs = defs.map((d) => kids(kid(d.documentElement, "pivotFields"), "pivotField")[f]);
		// Items hidden or named by hand would be other groups once they all start elsewhere.
		if (now.start !== from && pfs.some((pf) => kids(kid(pf, "items"), "item").some((it) => it.getAttribute("h") === "1" || it.getAttribute("n") !== null))) continue;
		// Nor can another pivot table on this cache follow, laid out by the names it shows.
		if (had.some((v, i) => v !== now.items[i] && i < had.length - 1) && pfs.slice(1).some((pf) => /^axis(Row|Col)$/.test(pf?.getAttribute("axis") ?? ""))) continue;
		for (const el of elements(list)) list.removeChild(el);
		for (const [i, v] of now.items.entries()) { const s = cache.createElementNS(cache.documentElement.namespaceURI, "s"); s.setAttribute("v", v); list.appendChild(s); if (had[i] !== undefined && had[i] !== v) renamed.set(s, had[i]); }
		list.setAttribute("count", String(now.items.length));
		range.setAttribute("startNum", String(now.start));
		range.setAttribute("endNum", String(now.end));
		const added = Array.from({ length: now.items.length - had.length }, (_, i) => had.length + i);
		// The empty cells' group stays last.
		if (added.length) for (const def of defs) addItems(def, f, added, [], (x) => (x === 0 && empty && rule.start === undefined ? Infinity : x));
		grew = true;
	}
	return grew ? renamed : null;
}
