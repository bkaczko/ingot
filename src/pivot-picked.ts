// Items of a pivot table's field grouped by hand (Excel's Group on a selection): the groups are a field of their own,
// named after the first ("Region2"), in which an item left out is a group by itself.
import { addItems, itemValue, sharedAttrs } from "./pivot-relay";
import { fieldKey } from "./pivot-dates";
import { keyOf } from "./pivot-layout";
import { ownKey } from "./pivot-create";
import type { OwnGroup } from "./pivot-create";
import type { PivotRecord } from "./pivot-refresh";
import { escapeText } from "./xlsx";
import type { CellValue } from "./xlsx";

type El = Element;
const elements = (el: El | null | undefined): El[] => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];

export interface PickedItem { key: string; value: CellValue; label: string }
export interface PickedGroup { name: string; keys: string[] }
/** The items of a pivot table's field and their groups, for the window that changes them. */
export interface PickedField {
	/** The column they're in, from 0, and its heading. */
	field: number;
	heading: string;
	/** The name of the field its groups are. */
	name: string;
	/** Its items in the order they're shown. */
	items: PickedItem[];
	groups: PickedGroup[];
	/** The group at the cell, by its place in `groups`; or the item there. */
	group?: number;
	item?: string;
	/** Its items are sorted by label, so its groups are too. */
	sort?: string;
}

/** The name Excel gives the next group: Group1, Group2… */
export function nextGroupName(p: PickedField): string {
	const taken = new Set([...p.groups.map((g) => g.name), ...p.items.map((i) => i.label)].map((n) => n.toLowerCase()));
	for (let n = 1; ; n++) if (!taken.has(`group${n}`)) return `Group${n}`;
}

/** The field's groups with `keys` as one, named `name`, in place of the group at `at` if one is being changed; or why
 *  not. Items it takes leave the groups they were in, and with no `keys` the group goes. */
export function withGroup(p: PickedField, name: string, keys: string[], at?: number): PickedGroup[] | string {
	const rest = p.groups.filter((_, i) => i !== at).map((g) => ({ ...g, keys: g.keys.filter((k) => !keys.includes(k)) })).filter((g) => g.keys.length);
	if (!keys.length) return at === undefined ? "Tick the items to group." : rest;
	if (!name.trim()) return "Give the group a name.";
	const inGroups = new Set([...keys, ...rest.flatMap((g) => g.keys)]);
	if ([...rest.map((g) => g.name), ...p.items.filter((i) => !inGroups.has(i.key)).map((i) => i.label)].some((n) => n.trim().toLowerCase() === name.trim().toLowerCase())) return `There's already an item or group named ${name.trim()}.`;
	return [...rest, { name: name.trim(), keys }];
}

/** The groups as a field to lay a pivot table out with, and its items' keys in the order Excel shows them: each where
 *  its first member was. */
export function pickedField(p: PickedField, groups: PickedGroup[], after: number): { own: OwnGroup; order: string[] } {
	const inGroup = new Map(groups.flatMap((g) => g.keys.map((k): [string, PickedGroup] => [k, g])));
	const singles = p.items.filter((i) => !inGroup.has(i.key)), at = new Map<string, number>();
	singles.forEach((i, k) => at.set(i.key, k));
	groups.forEach((g, k) => { for (const key of g.keys) at.set(key, singles.length + k); });
	return {
		own: { key: fieldKey(p.heading, "group"), base: p.field, unit: "group", name: p.name, after, items: [...singles.map((i) => i.value), ...groups.map((g) => g.name)], made: true, index: (v, error) => at.get(keyOf(v === "" ? null : v, error)) ?? null },
		order: [...new Set(p.items.map((i) => at.get(i.key)!))].map(ownKey),
	};
}

/** What the pivot table keeps by group (its filter, collapsed groups, order) goes to the same groups as they are now:
 *  each new one's key by the old one it is (the same name or the same items), and the old ones its items were in. */
export function sameGroups(p: PickedField, groups: PickedGroup[], was: OwnGroup, now: OwnGroup): { is: Map<string, string>; from: Map<string, string[]> } {
	const find = (own: OwnGroup, i: PickedItem) => { const k = own.index(i.value, i.key !== keyOf(i.value)); return k === null ? null : ownKey(k); };
	const byKey = new Map(p.items.map((i) => [i.key, i])), is = new Map<string, string>(), from = new Map<string, string[]>();
	const old = (keys: string[]) => [...new Set(keys.flatMap((k) => find(was, byKey.get(k)!) ?? []))];
	const members = new Map<string, string[]>();
	for (const i of p.items) { const k = find(now, i); if (k !== null) members.set(k, [...(members.get(k) ?? []), i.key]); }
	const named = (n: string) => n.trim().toLowerCase(), set = (keys: string[]) => [...keys].sort().join("\n");
	for (const [k, keys] of members) {
		from.set(k, old(keys));
		const g = groups.find((x) => x.keys.includes(keys[0]!));
		const same = g ? p.groups.find((x) => named(x.name) === named(g.name)) ?? p.groups.find((x) => set(x.keys) === set(g.keys) && !groups.some((y) => named(y.name) === named(x.name))) : undefined;
		// One by itself was that only if no other item was with it, and it had no name of its own.
		const one = !g && !p.groups.some((x) => x.keys.includes(keys[0]!)) ? from.get(k)![0] : undefined, to = same ? old(same.keys)[0] : one;
		if (to !== undefined) is.set(k, to);
	}
	return { is, from };
}

/** Gives items that are new to a field with hand-picked groups a group each, as Excel's Refresh does: in the cache, and
 *  the pivot tables on it (`defs`). Returns the new items' numbers by field, for the slicers that list them. */
export function growPicked(cache: Document, defs: Document[], records: PivotRecord[], date1904: boolean): Map<number, number[]> {
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField"), ns = cache.documentElement.namespaceURI;
	const baseOf = (cf: El) => { const b = kid(cf, "fieldGroup")?.getAttribute("base"); return b === null || b === undefined ? -1 : Number(b); };
	const grew = new Map<number, number[]>();
	for (const [f, cf] of fields.entries()) {
		const g = kid(cf, "fieldGroup"), rule = kid(g, "discretePr"), list = kid(g, "groupItems"), base = baseOf(cf), of = fields[base], own = kid(of, "sharedItems");
		if (!g || !rule || !list || !of || !own || base === f || kid(own, "d") || kids(rule, "x").length !== elements(own).length) continue;
		// Groups of groups are Excel's to follow.
		if (fields.filter((x) => baseOf(x) === base).length > 1) continue;
		const known = new Set(elements(own).map((el) => { const v = itemValue(el, date1904); return keyOf(v === "" ? null : v, el.localName === "e"); }));
		const fresh: CellValue[] = [];
		for (const r of records) {
			const raw = r[base] ?? null, v = raw === "" ? null : raw, error = !!r.errors?.has(base), key = keyOf(v, error);
			if (known.has(key)) continue;
			// One Ingot can't write as Excel would: it's refused as before.
			if (error) { fresh.length = 0; break; }
			known.add(key);
			fresh.push(v);
		}
		if (!fresh.length) continue;
		const wasOwn = elements(own).length, wasGroups = elements(list).length;
		const item = (v: CellValue) => { const el = cache.createElementNS(ns, v === null ? "m" : typeof v === "number" ? "n" : typeof v === "boolean" ? "b" : "s"); if (v !== null) el.setAttribute("v", typeof v === "boolean" ? (v ? "1" : "0") : typeof v === "string" ? escapeText(v) : String(v)); return el; };
		fresh.forEach((v, i) => {
			own.appendChild(item(v));
			list.appendChild(item(v));
			const x = cache.createElementNS(ns, "x");
			x.setAttribute("v", String(wasGroups + i));
			rule.appendChild(x);
		});
		for (const el of [own, list, rule]) el.setAttribute("count", String(elements(el).length));
		const values = (el: El) => elements(el).map((x) => itemValue(x, date1904));
		for (const a of Array.from(own.attributes)) if (/^(contains|m(in|ax)Value|count|longText)/.test(a.name)) own.removeAttribute(a.name);
		for (const [k, v] of sharedAttrs(values(own), true, elements(own).length)) own.setAttribute(k, v);
		grew.set(base, fresh.map((_, i) => wasOwn + i));
		grew.set(f, fresh.map((_, i) => wasGroups + i));
		for (const def of defs) for (const [n, el] of [[base, own], [f, list]] as const) addItems(def, n, grew.get(n)!, values(el));
	}
	return grew;
}
