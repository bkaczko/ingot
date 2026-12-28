// A pivot table laid out again with a cache of its own, put back on the cache it had: slicers and timelines name their
// pivot tables' cache and its items by number, and other pivot tables can share it, so all of them go on as they were.
// Its groups and calculated fields can be others now: the cache takes those, unless something else on it uses the old.
import type { CellValue, ParseXml } from "./xlsx";
import { relsPath, resolveTarget } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { openPackage, save } from "./styles";
import { relativeTarget } from "./comments";
import { addItems, itemValue, sharedAttrs } from "./pivot-relay";
import { isoSecond } from "./pivot-dates";
import { keyOf, secondsOf } from "./pivot-layout";

type El = Element;
const elements = (el: El | null | undefined): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1) : []);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const on = (v: string | null) => v === "1" || v === "true";
const all = (doc: Document, name: string) => Array.from(doc.getElementsByTagNameNS("*", name));

/** A pivot table's slicers and timelines: the numbers of the fields they filter by. */
export interface Tied { slicers: Set<number>; timelines: Set<number> }

/**
 * Puts the pivot table at `defPath` on the cache at `oldPath` in place of its own, which goes. `was`: its definition
 * before, for items no longer in the data. `kept`: the names, in lower case, of fields whose groups are Excel's own and
 * so must be as they were. Returns the file, or why it can't be.
 */
export async function rejoinCache(bytes: Uint8Array, defPath: string, oldPath: string, was: El, tied: Tied, kept: Set<string>, records: number, date1904: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array | string> {
	const pkg = await openPackage(bytes, parseXml);
	const put = (path: string, doc: Document) => pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	const read = async (path: string) => { const xml = await pkg.read(path); return xml ? parseXml(xml) : null; };
	const relsIn = (doc: Document | null) => (doc ? all(doc, "Relationship") : []);
	const goesTo = (owner: string, r: El, path: string) => resolveTarget(owner, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase() === path.toLowerCase();
	const def = await read(defPath), defRels = await read(relsPath(defPath)), old = await read(oldPath);
	const link = relsIn(defRels).find((r) => (r.getAttribute("Type") ?? "").endsWith("/pivotCacheDefinition"));
	if (!def || !defRels || !old || !link) return "its cache can't be found";
	const newPath = resolveTarget(defPath, link.getAttribute("Target") ?? ""), made = await read(newPath);
	if (!made) return "its cache can't be found";
	const fieldsOf = (d: Document) => kids(kid(d.documentElement, "cacheFields"), "cacheField");
	const grouped = (f: El | undefined) => !!kid(kid(f, "fieldGroup"), "groupItems");
	const theirList = kid(old.documentElement, "cacheFields"), pivotList = kid(def.documentElement, "pivotFields");
	if (!theirList || !pivotList) return "its cache can't be read";
	const same = (a: El, b: El | undefined, name: string) => (a.getAttribute(name) ?? "").trim().toLowerCase() === (b?.getAttribute(name) ?? "").trim().toLowerCase();
	const nameIn = (f: El) => (f.getAttribute("name") ?? "").trim().toLowerCase();
	const others = await sharersOf(pkg, defPath, oldPath, parseXml);
	const wasFields = kids(kid(was, "pivotFields"), "pivotField"), wasTheirs = fieldsOf(old), news = fieldsOf(made);
	const columns = (list: El[]) => { const n = list.findIndex(isExtra); return n < 0 ? list.length : n; };
	const width = columns(news);
	if (columns(wasTheirs) !== width || news.slice(0, width).some((f, i) => !same(f, wasTheirs[i], "name")) || [news, wasTheirs].some((l) => l.slice(width).some((f) => !isExtra(f)))) return "its data has other columns than its slicers, timelines or groups go with";

	// The fields after the columns, its groups and calculated fields, by name: those it has no longer go, and new ones
	// come last.
	const slicedBy = await slicedFields(pkg, old, parseXml);
	for (const f of tied.slicers) if (wasTheirs[f]) slicedBy.add(nameIn(wasTheirs[f]));
	const used = (f: El): string | null => {
		const label = f.getAttribute("name") ?? "a field", at = wasTheirs.indexOf(f);
		if (slicedBy.has(nameIn(f))) return `a slicer filters it by ${label}, whose groups or formula would change`;
		return others.some((o) => usesField(o.doc, at)) ? `another pivot table on the same data uses ${label}, whose groups or formula would change` : null;
	};
	// Another table's groups of a column this one doesn't show stay as they are.
	const theirsAlone = (now: El, f: El) => !grouped(now) && grouped(f) && !usesField(def, news.indexOf(now)) && used(f) !== null;
	const extras = new Map(news.slice(width).map((f) => [nameIn(f), f]));
	const replaced = new Set<El>(), theirs = wasTheirs.slice(0, width), mine = news.slice(0, width);
	let changed = false;
	for (const f of wasTheirs.slice(width)) {
		const now = extras.get(nameIn(f));
		if (now && (now.getAttribute("formula") === null) === (f.getAttribute("formula") === null)) {
			extras.delete(nameIn(f));
			theirs.push(f);
			mine.push(now);
			continue;
		}
		if (now) return `${f.getAttribute("name") ?? "a field"} is a group and a calculated field`;
		const why = used(f);
		if (why) return why;
		theirList.removeChild(f);
		changed = true;
	}
	for (const f of news.slice(width)) {
		if (!extras.has(nameIn(f))) continue;
		const el = old.importNode<El>(f, true);
		theirList.appendChild(el);
		theirs.push(el);
		mine.push(f);
		replaced.add(el);
		changed = true;
	}
	const numberOf = (list: El[], to: El[], pair: (f: El) => El | undefined) => (n: number) => { const f = list[n], p = f && pair(f); return p ? to.indexOf(p) : -1; };
	const fromNew = numberOf(news, theirs, (f) => theirs[mine.indexOf(f)]), fromOld = numberOf(wasTheirs, theirs, (f) => f);
	for (const [t, f] of theirs.entries()) {
		if (replaced.has(f)) continue;
		const now = mine[t]!;
		if (!same(now, f, "formula")) {
			const why = used(f);
			if (why) return why;
			f.setAttribute("formula", now.getAttribute("formula") ?? "");
			changed = true;
		} else if (!theirsAlone(now, f) && !sameGroups(now, f, kept.has(nameIn(f)))) {
			if (kept.has(nameIn(f))) return "its groups have changed; refresh the pivot tables first";
			const why = used(f);
			if (why) return why;
			const el = old.importNode<El>(now, true);
			theirList.replaceChild(el, f);
			theirs[t] = el;
			replaced.add(el);
			changed = true;
		} else {
			const g = kid(f, "fieldGroup");
			for (const a of ["base", "par"]) { const v = g?.getAttribute(a); if (g && v) { const n = fromOld(Number(v)); if (n < 0) g.removeAttribute(a); else g.setAttribute(a, String(n)); } }
		}
	}
	// A field replaced isn't the one it was, but has its place.
	const places = new Map<number, number>();
	wasTheirs.forEach((f, i) => { const t = theirs.indexOf(f); if (t >= 0) places.set(i, t); else { const k = theirs.findIndex((x) => replaced.has(x) && nameIn(x) === nameIn(f)); if (k >= 0) places.set(i, k); } });
	const newPlaces = new Map(news.map((f, i) => [i, mine.indexOf(f)]));
	theirList.setAttribute("count", String(theirs.length));
	const moved = theirs.length !== wasTheirs.length || [...places].some(([a, b]) => a !== b);
	renumberFields(def, newPlaces, theirs);
	if (moved) for (const o of others) renumberFields(o.doc, places, theirs);
	const pivotFields = kids(pivotList, "pivotField"), before: (El | undefined)[] = [];
	for (const [i, t] of places) if (!replaced.has(theirs[t]!)) before[t] = wasFields[i];

	const fromNewBase = (f: El) => { const b = kid(f, "fieldGroup")?.getAttribute("base"); return b ? fromNew(Number(b)) : -1; };
	// Each field's items by the old cache's numbers, with those it hasn't listed yet.
	const keyIn = (el: El, dates: boolean) => {
		const v = itemValue(el, date1904);
		return typeof v === "number" && dates ? `d${secondsOf(v, date1904)}` : keyOf(v, el.localName === "e");
	};
	const added = new Map<number, { xs: number[]; values: CellValue[] }>(), merged = new Map<number, Map<number, number>>();
	/** The old cache's number for each of a field's items, which joins its list if it's new; or why it can't. */
	const merge = (f: number): Map<number, number> | string => {
		const done = merged.get(f), to = new Map<number, number>();
		if (done) return done;
		const group = grouped(theirs[f]) ? kid(theirs[f], "fieldGroup") : undefined;
		if (group) elements(kid(group, "groupItems")).forEach((_, i) => to.set(i, i));
		else {
			const list = kid(theirs[f], "sharedItems"), own = elements(kid(mine[f], "sharedItems"));
			if (!list) return "its cache can't be read";
			const had = elements(list), dates = had.some((e) => e.localName === "d") || (!had.length && on(list.getAttribute("containsDate")));
			const at = new Map(had.map((el, i) => [keyIn(el, dates), i]));
			const fresh: El[] = [];
			for (const [i, el] of own.entries()) {
				const key = keyIn(el, dates), has = at.get(key);
				if (has !== undefined) { to.set(i, has); continue; }
				const v = itemValue(el, date1904);
				if (dates && v !== null && typeof v !== "number") return "a field of dates has other values now";
				const copy = dates && v !== null ? old.createElementNS(old.documentElement.namespaceURI, "d") : old.importNode<El>(el, true);
				if (dates && v !== null) copy.setAttribute("v", isoSecond(v, date1904));
				to.set(i, had.length + fresh.length);
				at.set(key, had.length + fresh.length);
				fresh.push(copy);
			}
			if (new Set(to.values()).size !== to.size) return "dates less than a second apart are one item to its slicers and timelines";
			if (fresh.length) {
				for (const el of fresh) list.appendChild(el);
				const every = elements(list), values = every.map((e) => itemValue(e, date1904));
				if (dates) {
					list.setAttribute("count", String(every.length));
					// Excel ends whole days at the day after the last.
					for (const el of fresh) {
						const v = el.localName === "d" ? el.getAttribute("v")! : null, end = v?.endsWith("T00:00:00") ? `${new Date(Date.parse(`${v}Z`) + 86400000).toISOString().slice(0, 19)}` : v;
						if (v === null) list.setAttribute("containsBlank", "1");
						if (v !== null && v < (list.getAttribute("minDate") ?? "")) list.setAttribute("minDate", v);
						if (end !== null && list.getAttribute("maxDate") && end > list.getAttribute("maxDate")!) list.setAttribute("maxDate", end);
					}
				}
				else {
					for (const a of Array.from(list.attributes)) if (/^(contains|m(in|ax)Value|count|longText)/.test(a.name)) list.removeAttribute(a.name);
					for (const [k, v] of sharedAttrs(values, true, every.length)) list.setAttribute(k, v);
				}
				if (had.length) added.set(f, { xs: fresh.map((_, i) => had.length + i), values });
				changed = true;
			}
		}
		merged.set(f, to);
		return to;
	};
	// Items picked by hand go to their groups by the old cache's numbers, and one no longer in the data to its own.
	for (const [t, f] of theirs.entries()) {
		const g = kid(f, "fieldGroup"), rule = kid(g, "discretePr"), list = kid(g, "groupItems"), base = fromNewBase(mine[t]!);
		if (base < 0 || !g || (!replaced.has(f) && !rule)) continue;
		if (replaced.has(f)) {
			g.setAttribute("base", String(base));
			const par = kid(mine[t], "fieldGroup")?.getAttribute("par");
			if (par) g.setAttribute("par", String(newPlaces.get(Number(par)) ?? par));
		}
		if (!replaced.has(f) || !rule || !list) continue;
		const to = merge(base);
		if (typeof to === "string") return to;
		const of = new Map(elements(rule).map((x, i) => [to.get(i), x.getAttribute("v") ?? "0"])), items = elements(kid(theirs[base], "sharedItems"));
		while (rule.firstChild) rule.removeChild(rule.firstChild);
		items.forEach((el, i) => {
			let v = of.get(i);
			if (v === undefined) { v = String(elements(list).length); list.appendChild(el.cloneNode(true)); }
			const x = old.createElementNS(old.documentElement.namespaceURI, "x");
			x.setAttribute("v", v);
			rule.appendChild(x);
		});
		rule.setAttribute("count", String(items.length));
		list.setAttribute("count", String(elements(list).length));
	}
	// Groups that stay take in the items that are new, each a group by itself, as when they're refreshed.
	for (const [t, f] of theirs.entries()) {
		const g = kid(f, "fieldGroup"), rule = kid(g, "discretePr"), list = kid(g, "groupItems"), base = fromNewBase(mine[t]!);
		if (replaced.has(f) || !rule || !list || base < 0 || !kids(kid(pivotFields[base], "items"), "item").length) continue;
		const to = merge(base), known = elements(rule).length;
		if (typeof to === "string") return to;
		const fresh = added.get(base)?.xs ?? [], own = elements(kid(theirs[base], "sharedItems"));
		if (!fresh.length || own.length === known) continue;
		// Dates, and groups of groups, are Excel's to follow.
		if (fresh.length !== own.length - known || theirs.some((x, i) => x !== f && kid(kid(x, "fieldGroup"), "discretePr") && fromNewBase(mine[i]!) === base) || fresh.some((x) => own[x]!.localName === "d" || own[x]!.localName === "e")) return "its data has items its groups don't take in. Refresh it in Excel first";
		const n = elements(list).length;
		fresh.forEach((x, i) => {
			list.appendChild(own[x]!.cloneNode(true));
			const el = old.createElementNS(old.documentElement.namespaceURI, "x");
			el.setAttribute("v", String(n + i));
			rule.appendChild(el);
		});
		rule.setAttribute("count", String(own.length));
		list.setAttribute("count", String(n + fresh.length));
		added.set(t, { xs: fresh.map((_, i) => n + i), values: elements(list).map((e) => itemValue(e, date1904)) });
		changed = true;
	}
	// The items' own field names the first field of its groups.
	for (const [t, f] of theirs.entries()) {
		if (replaced.has(f)) continue;
		const par = newPlaces.get(Number(kid(mine[t], "fieldGroup")?.getAttribute("par") ?? -1)), had = kid(f, "fieldGroup");
		if (par !== undefined && had) had.setAttribute("par", String(par));
		else if (par !== undefined) {
			const g = old.createElementNS(old.documentElement.namespaceURI, "fieldGroup");
			g.setAttribute("par", String(par));
			f.insertBefore(g, kid(f, "sharedItems")?.nextSibling ?? null);
		} else if (had && !grouped(f) && !had.getAttribute("par")) f.removeChild(had);
	}
	for (const [f, pf] of pivotFields.entries()) {
		const items = kids(kid(pf, "items"), "item").filter((it) => it.getAttribute("x") !== null);
		if (!items.length) continue;
		const group = grouped(theirs[f]) ? kid(theirs[f], "fieldGroup") : undefined, to = merge(f);
		if (typeof to === "string") return to;
		for (const it of items) it.setAttribute("x", String(to.get(Number(it.getAttribute("x")))!));
		// Items its data no longer has stay listed, marked as gone, as Excel keeps them.
		const listed = new Set(items.map((it) => Number(it.getAttribute("x")))), box = kid(pf, "items")!, end = kids(box, "item").find((it) => it.getAttribute("x") === null) ?? null;
		const count = elements(group ? kid(group, "groupItems") : kid(theirs[f], "sharedItems")).length;
		const olds = new Map(kids(kid(before[f], "items"), "item").map((it) => [it.getAttribute("x"), it]));
		for (let x = 0; x < count; x++) {
			if (listed.has(x)) continue;
			const it = def.createElementNS(def.documentElement.namespaceURI, "item");
			for (const a of ["n", "h", "sd"]) { const v = olds.get(String(x))?.getAttribute(a) ?? null; if (v !== null) it.setAttribute(a, v); }
			it.setAttribute("m", "1");
			it.setAttribute("x", String(x));
			box.insertBefore(it, end);
		}
		box.setAttribute("count", String(kids(box, "item").length));
	}

	// The workbook's list of caches: its own goes, and its old one's number is its again.
	const wb = await read(pkg.wbPath), wbRels = await read(relsPath(pkg.wbPath));
	if (!wb || !wbRels) return "its cache can't be found";
	const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const listing = (path: string) => { const id = relsIn(wbRels).find((r) => goesTo(pkg.wbPath, r, path))?.getAttribute("Id"); return all(wb, "pivotCache").find((p) => id && (p.getAttributeNS(NS_R, "id") || p.getAttribute("r:id")) === id); };
	const number = listing(oldPath)?.getAttribute("cacheId"), own = listing(newPath);
	if (!number || !own) return "its cache can't be found";
	def.documentElement.setAttribute("cacheId", number);
	own.parentNode?.removeChild(own);
	for (const r of relsIn(wbRels)) if (goesTo(pkg.wbPath, r, newPath)) r.parentNode?.removeChild(r);
	link.setAttribute("Target", relativeTarget(defPath, oldPath));
	const types = await read("[Content_Types].xml");
	const forget = (path: string) => {
		for (const name of [pkg.find(path), pkg.find(relsPath(path))]) if (name) pkg.zip.remove(name);
		for (const o of types ? all(types, "Override") : []) if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === path.toLowerCase()) o.parentNode?.removeChild(o);
	};
	forget(newPath);

	const root = old.documentElement;
	root.setAttribute("refreshOnLoad", "1");
	if (changed) {
		// Its copy of the records goes by the lists as they were. Excel reads the cells again on opening.
		const rels = await read(relsPath(oldPath));
		for (const r of relsIn(rels)) if ((r.getAttribute("Type") ?? "").endsWith("/pivotCacheRecords")) {
			forget(resolveTarget(oldPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
			r.parentNode?.removeChild(r);
		}
		for (const a of Array.from(root.attributes)) if (a.localName === "id" && a.name.includes(":") && a.name !== "xr:uid") root.removeAttributeNode(a);
		root.setAttribute("saveData", "0");
		root.setAttribute("recordCount", String(records));
		if (rels && relsIn(rels).length) put(relsPath(oldPath), rels);
		else { const name = pkg.find(relsPath(oldPath)); if (name) pkg.zip.remove(name); }
	}
	// The other pivot tables on it list the new items too, and so do the slicers of any of them.
	const tabOf = async (path: string) => {
		for (const s of all(wb, "sheet")) {
			const r = relsIn(wbRels).find((r) => r.getAttribute("Id") === (s.getAttributeNS(NS_R, "id") || s.getAttribute("r:id")));
			const part = r ? resolveTarget(pkg.wbPath, r.getAttribute("Target") ?? "") : null;
			if (part && relsIn(await read(relsPath(part))).some((x) => goesTo(part, x, path))) return s.getAttribute("sheetId");
		}
		return null;
	};
	for (const o of moved ? others : []) put(o.path, o.doc);
	const onIt = added.size ? [{ doc: def, tab: await tabOf(defPath) }] : [];
	if (added.size) for (const { path, doc: other } of others) {
		for (const [f, { xs, values }] of added) if (kid(kids(kid(other.documentElement, "pivotFields"), "pivotField")[f], "items")) addItems(other, f, xs, values);
		put(path, other);
		onIt.push({ doc: other, tab: await tabOf(path) });
	}
	if (added.size) for (const name of Object.keys(pkg.zip.files)) {
		if (!/slicerCaches\/[^/]+\.xml$/i.test(name)) continue;
		const doc = parseXml(await pkg.zip.file(name)!.async("string")), by = (doc.documentElement.getAttribute("sourceName") ?? "").trim().toLowerCase();
		const of = onIt.find(({ doc: d, tab }) => all(doc, "pivotTable").some((p) => p.getAttribute("tabId") === tab && p.getAttribute("name") === d.documentElement.getAttribute("name")));
		const f = theirs.findIndex((x) => (x.getAttribute("name") ?? "").trim().toLowerCase() === by), xs = added.get(f)?.xs, list = all(doc, "items")[0];
		if (!of || !xs || !list) continue;
		const items = kids(kid(kids(kid(of.doc.documentElement, "pivotFields"), "pivotField")[f], "items"), "item");
		const page = kids(kid(of.doc.documentElement, "pageFields"), "pageField").find((p) => p.getAttribute("fld") === String(f))?.getAttribute("item") ?? null;
		for (const x of xs) {
			// Picked when its pivot table shows it: a filter leaves new items out.
			const at = items.findIndex((it) => it.getAttribute("x") === String(x)), el = doc.createElementNS(list.namespaceURI, "i");
			el.setAttribute("x", String(x));
			if (page !== null ? Number(page) === at : !on(items[at]?.getAttribute("h") ?? null)) el.setAttribute("s", "1");
			list.appendChild(el);
		}
		list.setAttribute("count", String(kids(list, "i").length));
		put(name, doc);
	}
	put(defPath, def);
	put(relsPath(defPath), defRels);
	put(oldPath, old);
	put(pkg.wbPath, wb);
	put(relsPath(pkg.wbPath), wbRels);
	if (types) put("[Content_Types].xml", types);
	return save(pkg.zip);
}

type Pkg = Awaited<ReturnType<typeof openPackage>>;

/** The other pivot tables on a cache. */
async function sharersOf(pkg: Pkg, defPath: string, cachePath: string, parseXml: ParseXml): Promise<{ path: string; doc: Document }[]> {
	const out: { path: string; doc: Document }[] = [];
	for (const name of Object.keys(pkg.zip.files)) {
		if (!/pivotTables\/_rels\/[^/]+\.rels$/i.test(name)) continue;
		const path = name.replace(/_rels\/([^/]+)\.rels$/i, "$1"), rels = all(parseXml(await pkg.zip.file(name)!.async("string")), "Relationship");
		if (path.toLowerCase() === defPath.toLowerCase() || !rels.some((r) => resolveTarget(path, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase() === cachePath.toLowerCase())) continue;
		const xml = await pkg.read(path);
		if (xml) out.push({ path, doc: parseXml(xml) });
	}
	return out;
}

/** The fields, by name in lower case, that slicers on a cache go by. */
async function slicedFields(pkg: Pkg, cache: Document, parseXml: ParseXml): Promise<Set<string>> {
	const out = new Set<string>(), id = all(cache, "pivotCacheDefinition").map((e) => e.getAttribute("pivotCacheId")).find((x) => x);
	for (const name of Object.keys(pkg.zip.files)) {
		if (!/slicerCaches\/[^/]+\.xml$/i.test(name)) continue;
		const doc = parseXml(await pkg.zip.file(name)!.async("string"));
		if (id && all(doc, "tabular").some((t) => t.getAttribute("pivotCacheId") === id)) out.add((doc.documentElement.getAttribute("sourceName") ?? "").trim().toLowerCase());
	}
	return out;
}

/** Whether a field is a group or a calculated one, not a column. */
const isExtra = (f: El) => f.getAttribute("formula") !== null || /^(0|false)$/.test(f.getAttribute("databaseField") ?? "");

/** Whether a pivot table shows or filters by a field: its values alone are the same however it's grouped. */
function usesField(def: Document, f: number): boolean {
	const pf = kids(kid(def.documentElement, "pivotFields"), "pivotField")[f];
	return !!pf && (!!pf.getAttribute("axis") || !!kid(pf, "items") || (on(pf.getAttribute("dataField")) && /^(0|false)$/.test(pf.getAttribute("dragToRow") ?? "")) || all(def, "filter").some((x) => x.getAttribute("fld") === String(f)));
}

/** Whether a field's groups are the ones it had. `kept`: they're Excel's, which only their names tell. */
function sameGroups(now: El, was: El, kept: boolean): boolean {
	const [a, b] = [now, was].map((f) => kid(f, "fieldGroup")), [x, y] = [a, b].map((g) => (kid(g, "groupItems") ? elements(kid(g, "groupItems")) : null));
	if (!x || !y) return x === y || (!x && !y);
	if (!kept && kid(a, "discretePr")) return false;
	const [p, q] = [a, b].map((g) => kid(g, "rangePr")), byNumber = [p, q].map((r) => !!r && (r.getAttribute("groupBy") ?? "range") === "range");
	const num = (r: El | undefined, n: string, d: string) => { const v = r?.getAttribute(n) ?? d; return v === "true" ? "1" : v === "false" ? "0" : v; };
	if (!kept && (byNumber[0] !== byNumber[1] || (byNumber[0] && [["startNum", ""], ["endNum", ""], ["groupInterval", "1"], ["autoStart", "1"], ["autoEnd", "1"]].some(([n, d]) => num(p, n!, d!) !== num(q, n!, d!))))) return false;
	if (!byNumber[0] && p && q && p.getAttribute("groupBy") !== q.getAttribute("groupBy")) return false;
	// Dates grouped by another rule, or from or up to another day typed.
	if (!kept && !byNumber[0] && p && q && ([["groupInterval", "1"], ["autoStart", "1"], ["autoEnd", "1"]].some(([n, d]) => num(p, n!, d!) !== num(q, n!, d!)) || (num(p, "autoStart", "1") === "0" && num(p, "startDate", "") !== num(q, "startDate", "")) || (num(p, "autoEnd", "1") === "0" && num(p, "endDate", "") !== num(q, "endDate", "")))) return false;
	const text = (e: El) => (e.localName === "b" ? (on(e.getAttribute("v")) ? "true" : "false") : (e.getAttribute("v") ?? "").trim().toLowerCase());
	// The first and last are the days before and after, whichever they are.
	return x.length === y.length && !x.some((e, i) => i > 0 && i < x.length - 1 && text(e) !== text(y[i]!));
}

/** Gives a pivot table's fields the numbers `to` says (a field not in it goes), for a cache with `fields`. */
function renumberFields(def: Document, to: Map<number, number>, fields: El[]): void {
	const list = kid(def.documentElement, "pivotFields");
	if (!list) return;
	const was = kids(list, "pivotField"), at = new Map<number, El>();
	was.forEach((pf, i) => { const n = to.get(i); if (n !== undefined && n >= 0) at.set(n, pf); });
	if (at.size === was.length && was.length === fields.length && was.every((pf, i) => at.get(i) === pf)) return;
	const look = was[0];
	for (const pf of was) list.removeChild(pf);
	fields.forEach((f, i) => {
		let pf = at.get(i);
		if (!pf) {
			pf = def.createElementNS(def.documentElement.namespaceURI, "pivotField");
			for (const a of ["compact", "outline", "subtotalTop"]) { const v = look?.getAttribute(a); if (v) pf.setAttribute(a, v); }
			if (f.getAttribute("formula") !== null) for (const a of ["dragToRow", "dragToCol", "dragToPage"]) pf.setAttribute(a, "0");
			pf.setAttribute("showAll", "0");
			pf.setAttribute("defaultSubtotal", "0");
		}
		list.appendChild(pf);
	});
	list.setAttribute("count", String(fields.length));
	const move = (el: El, a: string) => { const v = el.getAttribute(a), n = v === null || v === "" ? undefined : to.get(Number(v)); if (n !== undefined && n >= 0) el.setAttribute(a, String(n)); };
	for (const axis of ["rowFields", "colFields"]) for (const f of kids(kid(def.documentElement, axis), "field")) move(f, "x");
	for (const [name, attrs] of [["pageField", ["fld"]], ["dataField", ["fld", "baseField"]], ["filter", ["fld", "mpFld"]], ["pivotArea", ["field"]], ["reference", ["field"]]] as const) for (const el of all(def, name)) for (const a of attrs) move(el, a);
}
