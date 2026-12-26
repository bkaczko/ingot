// A pivot table laid out again with a cache of its own, put back on the cache it had: slicers and timelines name their
// pivot tables' cache and its items by number, and other pivot tables can share it, so all of them go on as they were.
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
 * before, for items no longer in the data. Returns the file, or why it can't be.
 */
export async function rejoinCache(bytes: Uint8Array, defPath: string, oldPath: string, was: El, tied: Tied, records: number, date1904: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array | string> {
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
	const mine = fieldsOf(made), theirs = fieldsOf(old), pivotFields = kids(kid(def.documentElement, "pivotFields"), "pivotField"), before = kids(kid(was, "pivotFields"), "pivotField");
	const same = (a: El, b: El | undefined, name: string) => (a.getAttribute(name) ?? "").trim().toLowerCase() === (b?.getAttribute(name) ?? "").trim().toLowerCase();
	if (mine.length !== theirs.length || mine.some((f, i) => !same(f, theirs[i], "name") || !same(f, theirs[i], "formula") || grouped(f) !== grouped(theirs[i]))) return "it would need other groups, calculated fields or columns than its groups, slicers or timelines go with";

	// Each field's items by the old cache's numbers, with those it hasn't listed yet.
	const keyIn = (el: El, dates: boolean) => {
		const v = itemValue(el, date1904);
		return typeof v === "number" && dates ? `d${secondsOf(v, date1904)}` : keyOf(v, el.localName === "e");
	};
	const added = new Map<number, { xs: number[]; values: CellValue[] }>();
	let changed = false;
	for (const [f, pf] of pivotFields.entries()) {
		const items = kids(kid(pf, "items"), "item").filter((it) => it.getAttribute("x") !== null);
		if (!items.length) continue;
		const group = grouped(theirs[f]) ? kid(theirs[f], "fieldGroup") : undefined, to = new Map<number, number>();
		if (group) {
			const a = elements(kid(kid(mine[f], "fieldGroup"), "groupItems")), b = elements(kid(group, "groupItems"));
			// The first and last are the days before and after, whichever they are.
			if (a.length !== b.length || a.some((el, i) => i > 0 && i < a.length - 1 && !same(el, b[i], "v"))) return "its groups have changed; refresh the pivot tables first";
			a.forEach((_, i) => to.set(i, i));
		} else {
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
	const onIt = added.size ? [{ doc: def, tab: await tabOf(defPath) }] : [];
	if (added.size) for (const name of Object.keys(pkg.zip.files)) {
		if (!/pivotTables\/_rels\/[^/]+\.rels$/i.test(name)) continue;
		const path = name.replace(/_rels\/([^/]+)\.rels$/i, "$1"), rels = parseXml(await pkg.zip.file(name)!.async("string"));
		if (path.toLowerCase() === defPath.toLowerCase() || !relsIn(rels).some((r) => goesTo(path, r, oldPath))) continue;
		const other = await read(path);
		if (!other) continue;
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
