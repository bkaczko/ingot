// Pivot tables on another workbook's data, which Excel keeps a copy of in the file: the copy is put on a sheet while the
// pivot table is changed, as if the data were here, and then the pivot table is on the other workbook again with its copy.
import type { CellValue, ParseXml } from "./xlsx";
import { indexToCol, relsPath, resolveTarget } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { applyNumberFormats, openPackage, save } from "./styles";
import { itemValue } from "./pivot-relay";
import { isoSecond } from "./pivot-dates";
import { keyOf, secondsOf } from "./pivot-layout";

type El = Element;
const elements = (el: El | null | undefined): El[] => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const all = (doc: Document, name: string) => Array.from(doc.getElementsByTagNameNS("*", name));
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RECORDS_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
/** The root's attributes that say how its copy of the data is kept. */
const KEPT = ["saveData", "refreshOnLoad", "recordCount", "invalid"];

/** Whether a cache's data is in another workbook. */
export const isAway = (cache: Document): boolean => {
	const src = kid(kid(cache.documentElement, "cacheSource"), "worksheetSource");
	return !!src && !!(src.getAttributeNS(NS_REL, "id") || src.getAttribute("r:id"));
};

export interface Home {
	bytes: Uint8Array;
	/** The sheet the data is on for now, with its block of cells, and what the data is called where it really is. */
	sheet: string;
	rect: { r1: number; c1: number; r2: number; c2: number };
	from: string;
	/** The changed workbook with the data gone from its sheet, and the pivot table on the other workbook as it was. */
	back: (bytes: Uint8Array) => Promise<Uint8Array>;
}

/** The workbook with the data of the cache at `cachePath` on a sheet of its own, or null when its data is here already
 *  or the file has no copy of it. */
export async function bringHome(data: Uint8Array, cachePath: string, parseXml: ParseXml, serialize: SerializeXml): Promise<Home | null> {
	const pkg = await openPackage(data, parseXml), cacheXml = await pkg.read(cachePath);
	if (pkg.strict || !cacheXml) return null;
	const cache = parseXml(cacheXml), relsXml = await pkg.read(relsPath(cachePath));
	if (!isAway(cache) || !relsXml) return null;
	const rels = all(parseXml(relsXml), "Relationship"), source = kid(kid(cache.documentElement, "cacheSource"), "worksheetSource")!;
	const link = rels.find((r) => (r.getAttribute("Type") ?? "").endsWith("/pivotCacheRecords")), recordsPath = link && resolveTarget(cachePath, (link.getAttribute("Target") ?? "").replace(/\\/g, "/")), recordsXml = recordsPath ? await pkg.read(recordsPath) : null;
	if (!recordsPath || !recordsXml) return null;
	const wb = parseXml((await pkg.read(pkg.wbPath))!), wbRelsPath = pkg.find(relsPath(pkg.wbPath)), wbRels = parseXml((await pkg.read(relsPath(pkg.wbPath))) ?? "<Relationships/>");
	const list = all(wb, "sheets")[0];
	if (!list || !wbRelsPath) return null;
	const date1904 = all(wb, "workbookPr").some((p) => /^(1|true)$/.test(p.getAttribute("date1904") ?? ""));

	// Each record has a value for each column; groups and calculated fields have none.
	const fields = kids(kid(cache.documentElement, "cacheFields"), "cacheField").filter((f) => f.getAttribute("formula") === null && !/^(0|false)$/.test(f.getAttribute("databaseField") ?? ""));
	const lists = fields.map((f) => elements(kid(f, "sharedItems")));
	const rows = kids(parseXml(recordsXml).documentElement, "r").map((r) => elements(r).map((el, f) => (el.localName === "x" ? lists[f]?.[Number(el.getAttribute("v"))] : el)));
	if (!rows.length || !fields.length || rows.some((r) => r.length !== fields.length || r.includes(undefined))) return null;
	// Numbers among dates would come back as dates.
	const dated = fields.map((_, f) => rows.some((r) => r[f]!.localName === "d"));
	if (dated.some((d, f) => d && rows.some((r) => r[f]!.localName === "n"))) return null;
	const cell = (ref: string, v: CellValue, error: boolean, style: string) => (v === null || v === "" ? "" : typeof v === "number" ? `<c r="${ref}"${style}><v>${v}</v></c>` : typeof v === "boolean" ? `<c r="${ref}" t="b"><v>${v ? 1 : 0}</v></c>` : `<c r="${ref}" t="${error ? "e" : "str"}"><v>${esc(v)}</v></c>`);
	const names = kids(list, "sheet").map((s) => (s.getAttribute("name") ?? "").toLowerCase());
	let n = 1;
	while (names.includes(`pivot data ${n}`) || pkg.find(`xl/worksheets/pivotdata${n}.xml`)) n++;
	const sheet = `Pivot data ${n}`, path = `xl/worksheets/pivotdata${n}.xml`;
	const lines = (style: string) => `<sheetData><row r="1">${fields.map((f, c) => cell(`${indexToCol(c + 1)}1`, f.getAttribute("name") ?? "", false, "")).join("")}</row>${rows.map((r, i) => `<row r="${i + 2}">${r.map((el, c) => cell(`${indexToCol(c + 1)}${i + 2}`, itemValue(el, date1904), el!.localName === "e", dated[c] ? style : "")).join("")}</row>`).join("")}</sheetData>`;
	const sheetXml = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS_MAIN}">${body}</worksheet>`;
	const ids = new Set(all(wbRels, "Relationship").map((r) => r.getAttribute("Id"))), numbers = kids(list, "sheet").map((s) => Number(s.getAttribute("sheetId")));
	let rid = 1;
	while (ids.has(`rId${rid}`)) rid++;
	const rel = wbRels.createElementNS(wbRels.documentElement.namespaceURI, "Relationship");
	for (const [k, v] of [["Id", `rId${rid}`], ["Type", `${NS_REL}/worksheet`], ["Target", `/${path}`]] as const) rel.setAttribute(k, v);
	wbRels.documentElement.appendChild(rel);
	const entry = wb.createElementNS(list.namespaceURI, "sheet");
	entry.setAttribute("name", sheet);
	entry.setAttribute("sheetId", String(Math.max(0, ...numbers) + 1));
	entry.setAttributeNS(NS_REL, "r:id", `rId${rid}`);
	list.appendChild(entry);
	const types = parseXml((await pkg.read("[Content_Types].xml")) ?? "<Types/>"), typesPath = pkg.find("[Content_Types].xml") ?? "[Content_Types].xml";
	const typed = (doc: Document, part: string, type: string) => {
		if (all(doc, "Override").some((o) => (o.getAttribute("PartName") ?? "").toLowerCase() === `/${part}`.toLowerCase())) return;
		const o = doc.createElementNS(doc.documentElement.namespaceURI, "Override");
		o.setAttribute("PartName", `/${part}`);
		o.setAttribute("ContentType", type);
		doc.documentElement.appendChild(o);
	};
	typed(types, path, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
	const here = source.cloneNode(false) as El;
	for (const a of Array.from(here.attributes)) here.removeAttributeNode(a);
	const rect = { r1: 1, c1: 1, r2: rows.length + 1, c2: fields.length };
	here.setAttribute("ref", `A1:${indexToCol(rect.c2)}${rect.r2}`);
	here.setAttribute("sheet", sheet);
	source.parentNode!.replaceChild(here, source);
	pkg.zip.file(pkg.find(cachePath)!, serialize(cache));
	pkg.zip.file(pkg.find(pkg.wbPath)!, serialize(wb));
	pkg.zip.file(wbRelsPath, serialize(wbRels));
	pkg.zip.file(typesPath, serialize(types));
	pkg.zip.file(path, sheetXml(`<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>`));
	let bytes = await save(pkg.zip);
	// The cells of dates say so by their format.
	if (dated.includes(true)) bytes = await applyNumberFormats(bytes, sheet, new Map([["A1", "m/d/yyyy"]]), parseXml, serialize);
	const styled = await openPackage(bytes, parseXml), s = /<c [^>]*\bs="(\d+)"/.exec((await styled.read(path)) ?? "")?.[1];
	styled.zip.file(styled.find(path)!, sheetXml(lines(s ? ` s="${s}"` : "")));
	bytes = await save(styled.zip);

	const file = rels.find((r) => r.getAttribute("Id") === (source.getAttributeNS(NS_REL, "id") || source.getAttribute("r:id")))?.getAttribute("Target") ?? "";
	const what = source.getAttribute("name") ?? [source.getAttribute("sheet"), source.getAttribute("ref")].filter(Boolean).join("!");
	let book = file.split(/[\\/]/).pop() ?? "";
	try { book = decodeURIComponent(book); } catch { /* as it's written */ }
	const back = async (changed: Uint8Array): Promise<Uint8Array> => {
		const p = await openPackage(changed, parseXml), now = parseXml((await p.read(cachePath)) ?? "<x/>"), root = now.documentElement, src = kid(kid(root, "cacheSource"), "worksheetSource");
		if (src?.getAttribute("sheet") !== sheet) throw new Error("the pivot table's data couldn't be kept");
		src.parentNode!.replaceChild(now.importNode(source, true), src);
		const was = parseXml(cacheXml).documentElement;
		for (const a of KEPT) { const v = was.getAttribute(a); if (v === null) root.removeAttribute(a); else root.setAttribute(a, v); }
		const id = was.getAttributeNS(NS_REL, "id") || was.getAttribute("r:id");
		if (id) root.setAttributeNS(NS_REL, "r:id", id);
		// Its copy of the data goes by the lists of items as they are now.
		const lists = kids(kid(root, "cacheFields"), "cacheField").slice(0, fields.length).map((f) => kid(f, "sharedItems")), records = parseXml(recordsXml);
		const keyIn = (el: El) => { const v = itemValue(el, date1904); return el.localName === "d" && typeof v === "number" ? `d${secondsOf(v, date1904)}` : keyOf(v === "" ? null : v, el.localName === "e"); };
		const moved = lists.flatMap((l, f) => {
			const old = kid(fields[f], "sharedItems"), items = elements(l), before = elements(old);
			if (items.length === before.length && items.every((el, i) => keyIn(el) === keyIn(before[i]!))) return [];
			return [{ f, at: new Map(items.map((el, i) => [keyIn(el), i])) }];
		});
		if (moved.length) kids(records.documentElement, "r").forEach((r, i) => {
			const own = elements(r);
			for (const { f, at } of moved) {
				const el = rows[i]![f]!, k = at.get(keyIn(el));
				if (at.size && k === undefined) throw new Error("the pivot table's data couldn't be kept");
				const next = at.size ? records.createElementNS(records.documentElement.namespaceURI, "x") : records.importNode<El>(el, true);
				if (at.size) next.setAttribute("v", String(k));
				else if (el.localName === "d") next.setAttribute("v", isoSecond(itemValue(el, date1904), date1904));
				r.replaceChild(next, own[f]!);
			}
		});
		const book = parseXml((await p.read(p.wbPath))!), bookRels = parseXml((await p.read(relsPath(p.wbPath)))!), kinds = parseXml((await p.read("[Content_Types].xml"))!);
		for (const el of all(book, "sheet")) if (el.getAttribute("name") === sheet) el.parentNode!.removeChild(el);
		for (const el of all(bookRels, "Relationship")) if (resolveTarget(p.wbPath, el.getAttribute("Target") ?? "").toLowerCase() === path) el.parentNode!.removeChild(el);
		for (const el of all(kinds, "Override")) if ((el.getAttribute("PartName") ?? "").toLowerCase() === `/${path}`) el.parentNode!.removeChild(el);
		typed(kinds, recordsPath, RECORDS_TYPE);
		for (const x of [path, relsPath(path)]) { const name = p.find(x); if (name) p.zip.remove(name); }
		p.zip.file(p.find(cachePath)!, serialize(now));
		p.zip.file(p.find(relsPath(cachePath)) ?? relsPath(cachePath), relsXml);
		p.zip.file(p.find(recordsPath) ?? recordsPath, moved.length ? serialize(records) : recordsXml);
		p.zip.file(p.find(p.wbPath)!, serialize(book));
		p.zip.file(p.find(relsPath(p.wbPath))!, serialize(bookRels));
		p.zip.file(p.find("[Content_Types].xml")!, serialize(kinds));
		return save(p.zip);
	};
	return { bytes, sheet, rect, from: [book, what].filter(Boolean).join(", "), back };
}

/** The cache of the pivot table covering a cell of a sheet, when its data is in another workbook. */
export async function awayAt(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml): Promise<string | null> {
	const pkg = await openPackage(data, parseXml), target = async (part: string, type: string) => {
		const x = await pkg.read(relsPath(part));
		return x ? all(parseXml(x), "Relationship").filter((r) => (r.getAttribute("Type") ?? "").endsWith(type)).map((r) => resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"))) : [];
	};
	for (const path of await target(await pkg.sheetPath(sheet), "/pivotTable")) {
		const xml = await pkg.read(path);
		if (!xml) continue;
		const root = parseXml(xml).documentElement, m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec((kid(root, "location")?.getAttribute("ref") ?? "").replace(/\$/g, "")), pages = kids(kid(root, "pageFields"), "pageField").length;
		if (!m) continue;
		const colAt = (s: string) => Array.from(s).reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
		if (row < Number(m[2]) - (pages ? pages + 1 : 0) || row > Number(m[4] ?? m[2]) || col < colAt(m[1]!) || col > Math.max(colAt(m[3] ?? m[1]!), pages ? colAt(m[1]!) + 1 : 0)) continue;
		const cache = (await target(path, "/pivotCacheDefinition"))[0], cacheXml = cache ? await pkg.read(cache) : null;
		if (cache && cacheXml && isAway(parseXml(cacheXml))) return cache;
	}
	return null;
}

/** The cache a slicer or timeline filters, by the name of its own settings, when its data is in another workbook. */
export async function awayFor(data: Uint8Array, name: string, parseXml: ParseXml): Promise<string | null> {
	const pkg = await openPackage(data, parseXml), files = Object.keys(pkg.zip.files);
	const away: [string, string][] = [];
	for (const path of files.filter((x) => /pivotCacheDefinition\d*\.xml$/i.test(x))) {
		const doc = parseXml((await pkg.read(path)) ?? "<x/>"), id = all(doc, "pivotCacheDefinition").map((e) => e.getAttribute("pivotCacheId")).find((x) => x);
		if (id && isAway(doc)) away.push([id, path]);
	}
	if (away.length) for (const path of files.filter((x) => /(slicerCaches|timelineCaches)\/[^/]+\.xml$/i.test(x))) {
		const doc = parseXml((await pkg.read(path)) ?? "<x/>");
		if (doc.documentElement.getAttribute("name") !== name) continue;
		const id = [...all(doc, "tabular"), ...all(doc, "state")].map((e) => e.getAttribute("pivotCacheId")).find((x) => x);
		return away.find(([k]) => k === id)?.[1] ?? null;
	}
	return null;
}
