// Insert › Slicer: a box of buttons for a table's column, or for a pivot table's field, beside it on its sheet. Excel
// keeps one in several places: its look (xl/slicers), what it filters (xl/slicerCaches), its frame in the sheet's drawing,
// and lists of both in the sheet and the workbook. slicers.ts reads and draws them; a click filters.
import { cacheHasCalcItems } from "./pivot-items";
import { addContentType, addRel, freePath, relativeTarget } from "./comments";
import { EMPTY_RELS, freeShapeId, openDrawing, saveDrawing } from "./drawing-add";
import { EMU_PER_PX, cornerToPx, pxToCorner } from "./drawings";
import { isDateFormat } from "./format";
import { sheetGrid } from "./pictures";
import { headingIndex, headingOf } from "./pivot-refresh";
import { readLayout } from "./pivot-relay";
import { SHEET_ORDER } from "./comments";
import { transitionally } from "./strict";
import { insertInOrder, openPackage, save } from "./styles";
import type { Pkg } from "./styles";
import { escapeText, indexToCol, newElement, parseTarget, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { ParseXml } from "./xlsx";
import { WORKBOOK_ORDER } from "./xlsx-write";
import type { SerializeXml } from "./xlsx-write";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const NS_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const NS_XMLNS = "http://www.w3.org/2000/xmlns/";
const MS_REL = "http://schemas.microsoft.com/office/2007/relationships";
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;

/** Where Excel lists slicers and their caches: a pivot table's apart from a table's, which came with Excel 2013. */
const LISTS = {
	table: { sheet: "{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}", workbook: "{46BE6895-7355-4a93-B00E-2C351335B9C9}" },
	pivot: { sheet: "{A8765BA9-456A-4dab-B4F3-ACF838C121DE}", workbook: "{BBE1A952-AA13-448e-AADC-164F8A28A991}" },
} as const;
const PIVOT_CACHE_URI = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";

/** A new slicer's size in pixels, as Excel makes one: taller here to show up to 15 values, since what doesn't fit isn't drawn. */
const WIDTH = 192, HEIGHT = 265, GAP = 12;
const heightFor = (values: number) => Math.max(HEIGHT, Math.round(44 + Math.min(values, 15) * (241300 / EMU_PER_PX + 4)));

export class SlicerError extends Error {}

const kids = (el: Element | null | undefined, name?: string): Element[] => (el ? Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name)) : []);
const kid = (el: Element | null | undefined, name: string): Element | undefined => kids(el, name)[0];
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const attr = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const on = (v: string | null) => v === "1" || v === "true";
const off = (v: string | null) => v === "0" || v === "false";

/** One slicer to add: its heading, and its cache's XML by the name the cache gets (or the name of one there is). */
interface NewSlicer { caption: string; source: string; values: number; cache: string | ((name: string) => string) }

/** `base`, or it with the first number that makes it a name not taken. */
export function freeName(base: string, taken: Set<string>, gap: string): string {
	let name = base;
	for (let n = 1; taken.has(name.toLowerCase()); n++) name = `${base}${gap}${n}`;
	taken.add(name.toLowerCase());
	return name;
}

/** A name Excel takes for a slicer's cache, one of the workbook's names: "Slicer_Unit_price". */
const cacheName = (source: string) => `Slicer_${source.replace(/[^\p{L}\p{N}_.]/gu, "_")}`.slice(0, 240);

/** The slicers' frames in the drawing, as Excel writes them: with a box that says what it is for an Excel too old. */
function frameXml(id: number, name: string, kind: "table" | "pivot", from: string, to: string, at: { x: number; y: number; w: number; h: number }): string {
	const E = (px: number) => Math.round(px * EMU_PER_PX);
	const [choice, stand] = kind === "table"
		? [`<mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15">`, "This shape represents a table slicer. Table slicers are supported in Excel 2013 or later.\n\nIf the shape was modified in an earlier version of Excel, or if the workbook was saved in Excel 2007 or earlier, the slicer can't be used."]
		: [`<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">`, "This shape represents a slicer. Slicers are supported in Excel 2010 or later.\n\nIf the shape was modified in an earlier version of Excel, or if the workbook was saved in Excel 2003 or earlier, the slicer cannot be used."];
	return `<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" editAs="oneCell">${from}${to}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">${choice}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${attr(name)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="${attr(name)}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${E(at.x)}" y="${E(at.y)}"/><a:ext cx="${E(at.w)}" cy="${E(at.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>${stand}</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>`;
}

/** The list in `doc`'s extension `uri`, made when there's none: x14:slicerList in a sheet, or the workbook's caches. */
function listIn(doc: Document, uri: string, kind: "table" | "pivot", local: "slicerList" | "slicerCaches"): Element {
	const root = doc.documentElement;
	const had = all(root, "ext").find((e) => (e.getAttribute("uri") ?? "").toLowerCase() === uri.toLowerCase() && kid(e, local));
	if (had) return kid(had, local)!;
	let exts = kid(root, "extLst");
	if (!exts) {
		exts = newElement(doc, "extLst");
		if (local === "slicerList") insertInOrder(root, exts, SHEET_ORDER);
		else root.appendChild(exts);
	}
	const ext = newElement(doc, "ext");
	ext.setAttribute("uri", uri);
	ext.setAttributeNS(NS_XMLNS, "xmlns:x14", NS_X14);
	if (kind === "table") ext.setAttributeNS(NS_XMLNS, "xmlns:x15", NS_X15);
	// The workbook's list of table slicers' caches is Excel 2013's own, of Excel 2010's entries.
	const list = kind === "table" && local === "slicerCaches" ? doc.createElementNS(NS_X15, "x15:slicerCaches") : doc.createElementNS(NS_X14, `x14:${local}`);
	ext.appendChild(list);
	exts.appendChild(ext);
	return list;
}

function listEntry(list: Element, local: string, rid: string): void {
	const el = list.ownerDocument.createElementNS(NS_X14, `x14:${local}`);
	el.setAttributeNS(NS_REL, "r:id", rid);
	list.appendChild(el);
}

export const partsIn = (pkg: Pkg, folder: RegExp) => Object.keys(pkg.zip.files).filter((n) => folder.test(n.replace(/\\/g, "/").replace(/^\//, "")));

/** The names no new slicer or timeline can take, and those no new cache can (one of the workbook's names), in lower case. */
export async function takenNames(pkg: Pkg, wb: Document, parseXml: ParseXml): Promise<{ names: Set<string>; caches: Set<string> }> {
	const names = new Set<string>(), caches = new Set(all(wb, "definedName").map((d) => (d.getAttribute("name") ?? "").toLowerCase()));
	for (const n of partsIn(pkg, /^xl\/(slicers|timelines)\/[^/]+\.xml$/i)) for (const el of kids(parseXml(await pkg.zip.file(n)!.async("string")).documentElement)) names.add((el.getAttribute("name") ?? "").toLowerCase());
	for (const n of partsIn(pkg, /^xl\/(slicerCaches|timelineCaches)\/[^/]+\.xml$/i)) caches.add((parseXml(await pkg.zip.file(n)!.async("string")).documentElement.getAttribute("name") ?? "").toLowerCase());
	// A table's name is one of the workbook's names too.
	for (const n of partsIn(pkg, /^xl\/tables\/[^/]+\.xml$/i)) { const t = parseXml(await pkg.zip.file(n)!.async("string")).documentElement; caches.add((t.getAttribute("displayName") ?? t.getAttribute("name") ?? "").toLowerCase()); }
	return { names, caches };
}

/** Adds slicers to `sheet`, side by side right of the cells `beside`, level with their top. */
async function addSlicers(pkg: Pkg, sheet: string, kind: "table" | "pivot", beside: { row: number; col: number }, slicers: NewSlicer[], parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const put = (path: string, doc: Document) => pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	const wb = parseXml((await pkg.read(pkg.wbPath))!), wbRels = parseXml((await pkg.read(relsPath(pkg.wbPath))) ?? EMPTY_RELS);
	const drawing = await openDrawing(pkg, sheet, parseXml);
	const grid = sheetGrid((await pkg.read(drawing.sheetZip))!);
	const { names, caches } = await takenNames(pkg, wb, parseXml);
	// The sheet's part for this kind of slicer: one there is, or a new one.
	const list = listIn(drawing.sheetDoc, LISTS[kind].sheet, kind, "slicerList");
	const listed = kids(list, "slicer").map((s) => s.getAttributeNS(NS_REL, "id") || s.getAttribute("r:id"));
	const rel = all(drawing.sheetRels, "Relationship").find((r) => listed.includes(r.getAttribute("Id")));
	const had = rel ? resolveTarget(drawing.sheetPart, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : null;
	const hadXml = had ? await pkg.read(had) : null;
	const part = had && hadXml ? had : freePath(pkg, "xl/slicers/slicer", ".xml");
	const doc = parseXml(hadXml ?? `${HEAD}<slicers xmlns="${NS_X14}" xmlns:x="${NS_MAIN}"/>`);
	if (!hadXml) {
		listEntry(list, "slicer", addRel(drawing.sheetRels, `${MS_REL}/slicer`, relativeTarget(drawing.sheetPart, part)));
		await addContentType(pkg, parseXml, serialize, part, "application/vnd.ms-excel.slicer+xml");
	}
	const start = cornerToPx(grid, { col: beside.col, colOff: 0, row: beside.row - 1, rowOff: 0 });
	const corner = (tag: string, x: number, y: number) => { const c = pxToCorner(grid, x, y); return `<xdr:${tag}><xdr:col>${c.col}</xdr:col><xdr:colOff>${c.colOff}</xdr:colOff><xdr:row>${c.row}</xdr:row><xdr:rowOff>${c.rowOff}</xdr:rowOff></xdr:${tag}>`; };
	for (const [i, s] of slicers.entries()) {
		let cache = typeof s.cache === "string" ? s.cache : "";
		if (typeof s.cache !== "string") {
			cache = freeName(cacheName(unescapeText(s.source)), caches, "");
			const path = freePath(pkg, "xl/slicerCaches/slicerCache", ".xml");
			pkg.zip.file(path, s.cache(cache));
			await addContentType(pkg, parseXml, serialize, path, "application/vnd.ms-excel.slicerCache+xml");
			listEntry(listIn(wb, LISTS[kind].workbook, kind, "slicerCaches"), "slicerCache", addRel(wbRels, `${MS_REL}/slicerCache`, relativeTarget(pkg.wbPath, path)));
			// Excel names each slicer's cache in the workbook's names, so nothing else takes its name.
			let defined = kid(wb.documentElement, "definedNames");
			if (!defined) insertInOrder(wb.documentElement, defined = newElement(wb, "definedNames"), WORKBOOK_ORDER);
			const d = newElement(wb, "definedName");
			d.setAttribute("name", cache);
			d.textContent = "#N/A";
			defined.appendChild(d);
		}
		const name = freeName(unescapeText(s.caption).replace(/\s+/g, " ").trim() || "Slicer", names, " ");
		const el = doc.createElementNS(NS_X14, doc.documentElement.prefix ? `${doc.documentElement.prefix}:slicer` : "slicer");
		for (const [k, v] of [["name", name], ["cache", cache], ["caption", s.caption], ["rowHeight", "241300"]] as const) el.setAttribute(k, v);
		doc.documentElement.appendChild(el);
		const at = { x: start.x + GAP + i * (WIDTH + GAP), y: start.y, w: WIDTH, h: heightFor(s.values) };
		const frame = parseXml(frameXml(freeShapeId(drawing), name, kind, corner("from", at.x, at.y), corner("to", at.x + at.w, at.y + at.h), at)).documentElement;
		drawing.doc.documentElement.appendChild(drawing.doc.importNode(frame, true));
	}
	put(part, doc);
	put(pkg.wbPath, wb);
	put(relsPath(pkg.wbPath), wbRels);
	await saveDrawing(pkg, drawing, parseXml, serialize);
}

/** Insert › Slicer in a table: one for each of the columns `columns` (counted from 0), right of it, that filter it as its
 *  own filter buttons do. A column that has one shares its cache, so both show the same pick. */
export async function insertTableSlicers(data: Uint8Array, table: string, columns: number[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, (plain) => insertTableSlicers(plain, table, columns, parseXml, serialize));
	const wb = await readWorkbook(data, parseXml);
	const def = wb.tables?.find((t) => t.name.toLowerCase() === table.toLowerCase());
	const sheet = wb.sheets.find((s) => s.name === def?.sheet), rect = def && parseTarget(def.ref);
	if (!def || !sheet || !rect) throw new SlicerError(`There's no table named ${table}.`);
	if (!def.headerRows) throw new SlicerError(`${def.name} has no header row. Turn it on in Design ${def.name} first.`);
	if (!def.filterButtons) throw new SlicerError(`${def.name} has no filter buttons, which a slicer filters with. Turn them on in Design ${def.name} first.`);
	let root: Element | undefined;
	for (const n of partsIn(pkg, /^xl\/tables\/[^/]+\.xml$/i)) {
		const el = parseXml(await pkg.zip.file(n)!.async("string")).documentElement;
		if ((el.getAttribute("displayName") ?? el.getAttribute("name") ?? "").toLowerCase() === def.name.toLowerCase() || el.getAttribute("name")?.toLowerCase() === def.name.toLowerCase()) root = el;
	}
	const cols = kids(kid(root, "tableColumns"), "tableColumn"), tableId = root?.getAttribute("id");
	if (!root || !tableId) throw new SlicerError(`Ingot couldn't find ${def.name} in the file.`);
	const picked = [...new Set(columns)].map((c) => ({ c, el: cols[c] })).filter((x): x is { c: number; el: Element } => !!x.el);
	if (!picked.length) throw new SlicerError("Pick a column for the slicer.");
	const caches = new Map<string, string>();
	for (const n of partsIn(pkg, /^xl\/slicerCaches\/[^/]+\.xml$/i)) {
		const el = parseXml(await pkg.zip.file(n)!.async("string")).documentElement;
		for (const t of all(el, "tableSlicerCache")) if (t.getAttribute("tableId") === tableId) caches.set(t.getAttribute("column") ?? "", el.getAttribute("name") ?? "");
	}
	const slicers = picked.map(({ c, el }): NewSlicer => {
		const id = el.getAttribute("id") ?? String(c + 1), source = el.getAttribute("name") ?? "";
		const seen = new Set<string>();
		for (let r = rect.start.row + def.headerRows; r <= rect.end.row - def.totalsRows; r++) seen.add((sheet.cells.get(`${indexToCol(rect.start.col + c)}${r}`)?.text ?? "").toLowerCase());
		return {
			caption: source, source, values: seen.size,
			cache: caches.get(id) || ((name) => `${HEAD}\n<slicerCacheDefinition xmlns="${NS_X14}" xmlns:x="${NS_MAIN}" name="${attr(name)}" sourceName="${attr(source)}"><extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="${NS_X15}"><x15:tableSlicerCache tableId="${attr(tableId)}" column="${attr(id)}"/></x:ext></extLst></slicerCacheDefinition>`),
		};
	});
	await addSlicers(pkg, sheet.name, "table", { row: rect.start.row, col: rect.end.col }, slicers, parseXml, serialize);
	return save(pkg.zip);
}

// ---------- a pivot table's ----------

/** A pivot table found for a slicer, with the parts it takes. */
export interface PivotParts {
	sheet: string;
	sheetId: string;
	name: string;
	/** Its top row (its filters' included) and last column. */
	place: { row: number; col: number };
	defPath: string;
	def: Document;
	cachePath: string;
	cache: Document;
	/** Why Ingot can't lay it out again for the items a slicer on one of its rows or columns picks, or null. */
	stuck: string | null;
}

/** The pivot table covering a cell, or why it can't take a slicer (or timeline: `what`) here. */
export async function pivotParts(data: Uint8Array, pkg: Pkg, sheet: string, row: number, col: number, parseXml: ParseXml, what = "slicer"): Promise<PivotParts | string> {
	const sheetPart = (await pkg.sheetPath(sheet)).replace(/\\/g, "/").replace(/^\//, "");
	const relsOf = async (part: string) => { const xml = await pkg.read(relsPath(part)); return xml ? all(parseXml(xml), "Relationship").map((r) => ({ type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : []; };
	const sheetId = all(parseXml((await pkg.read(pkg.wbPath))!), "sheet").find((s) => (s.getAttribute("name") ?? "").toLowerCase() === sheet.toLowerCase())?.getAttribute("sheetId") ?? "";
	for (const r of (await relsOf(sheetPart)).filter((x) => x.type.endsWith("/pivotTable"))) {
		const xml = await pkg.read(r.target);
		const def = xml ? parseXml(xml) : null, root = def?.documentElement;
		const loc = kid(root, "location"), at = parseTarget(loc?.getAttribute("ref") ?? "");
		if (!def || !root || !loc || !at) continue;
		const pages = kids(kid(root, "pageFields"), "pageField").length;
		const down = pages ? Math.ceil(pages / Math.max(1, Number(loc.getAttribute("colPageCount") ?? 1) || 1)) + 1 : 0;
		const top = Math.max(1, at.start.row - down);
		if (row < top || row > at.end.row || col < at.start.col || col > at.end.col) continue;
		const cacheRel = (await relsOf(r.target)).find((x) => x.type.endsWith("/pivotCacheDefinition"));
		const cacheXml = cacheRel ? await pkg.read(cacheRel.target) : null;
		if (!cacheRel || !cacheXml) return "This pivot table's data can't be found in the file.";
		const cache = parseXml(cacheXml), croot = cache.documentElement;
		if (kid(croot, "cacheSource")?.getAttribute("type") !== "worksheet") return `This pivot table summarises data from outside the workbook. Add its ${what} in Excel.`;
		// Excel offers slicers only for pivot tables it has saved in Excel 2010's form or later.
		if (Number(croot.getAttribute("refreshedVersion") ?? 0) < 4 || Number(root.getAttribute("updatedVersion") ?? 0) < 4) return `This pivot table was last refreshed in Excel 2007, which has no ${what}s. Refresh it in Excel first.`;
		if (cacheHasCalcItems(cache)) return `This pivot table has calculated items, which Ingot can't filter with a ${what}. Add it in Excel.`;
		const wb = await readWorkbook(data, parseXml), own = wb.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase());
		const lay = own ? readLayout(def, cache, own, wb.styles, wb.date1904) : "its sheet can't be read";
		return { stuck: typeof lay === "string" ? lay : null, sheet, sheetId, name: unescapeText(root.getAttribute("name") ?? ""), place: { row: top, col: at.end.col }, defPath: r.target, def, cachePath: cacheRel.target, cache };
	}
	return "Select a cell of a pivot table first.";
}

/** Why a field can't have a slicer that Ingot can filter by, or null when it can. */
function noSlicer(p: PivotParts, f: number): string | null {
	const field = kids(kid(p.cache.documentElement, "cacheFields"), "cacheField")[f], pf = kids(kid(p.def.documentElement, "pivotFields"), "pivotField")[f];
	if (!field || !pf) return "it isn't in the pivot table";
	const axis = pf.getAttribute("axis");
	if ((axis === "axisRow" || axis === "axisCol") && p.stuck) return `it's a row or column field of a pivot table Ingot can't lay out again: ${p.stuck}`;
	if (field.getAttribute("formula") !== null) return "it's a calculated field";
	if (kid(field, "fieldGroup") || off(field.getAttribute("databaseField"))) return "it's grouped";
	return null;
}

/** The fields of the pivot table at a cell that can have a new slicer, by their place in its data, or why none can. */
export async function pivotSlicerFields(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml): Promise<{ name: string; fields: { field: number; name: string }[] } | string> {
	const p = await pivotParts(data, await openPackage(data, parseXml), sheet, row, col, parseXml);
	if (typeof p === "string") return p;
	const fields = kids(kid(p.cache.documentElement, "cacheFields"), "cacheField").flatMap((f, i) => (noSlicer(p, i) ? [] : [{ field: i, name: unescapeText(f.getAttribute("name") ?? "") }]));
	return fields.length ? { name: p.name, fields } : `Every field of ${p.name} is grouped, calculated or one of its rows or columns, which only Excel can filter with a slicer here.`;
}

/** Items in Excel's order: numbers and dates, text, TRUE and FALSE, errors, and the blank last. */
function byValue(a: Element, b: Element): number {
	const rank = (el: Element) => ["n", "d", "s", "b", "e", "m"].indexOf(el.localName);
	const v = (el: Element) => el.getAttribute("v") ?? "";
	return rank(a) - rank(b) || (a.localName === "n" ? Number(v(a)) - Number(v(b)) : v(a).localeCompare(v(b), undefined, { sensitivity: "base" }));
}

/** Lists a field's values in the cache when Excel hadn't (it doesn't for one of numbers that's nowhere in the pivot
 *  table): from the cache's records, which then name them by number, or the cells when it keeps none. */
async function listItems(data: Uint8Array, pkg: Pkg, p: PivotParts, f: number, parseXml: ParseXml, serialize: SerializeXml): Promise<Element[]> {
	const croot = p.cache.documentElement, fields = kids(kid(croot, "cacheFields"), "cacheField"), field = fields[f]!;
	let shared = kid(field, "sharedItems");
	if (kids(shared).length) return kids(shared);
	if (!shared) field.insertBefore(shared = newElement(p.cache, "sharedItems"), field.firstChild);
	const seen = new Map<string, number>();
	const index = (el: Element): number => {
		const key = `${el.localName} ${(el.getAttribute("v") ?? "").toLowerCase()}`;
		if (!seen.has(key)) {
			seen.set(key, seen.size);
			shared.appendChild(p.cache.importNode(el, true));
		}
		return seen.get(key)!;
	};
	const rels = await pkg.read(relsPath(p.cachePath));
	const rel = rels ? all(parseXml(rels), "Relationship").find((r) => (r.getAttribute("Type") ?? "").endsWith("/pivotCacheRecords")) : undefined;
	const path = rel ? resolveTarget(p.cachePath, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : null;
	const xml = path ? await pkg.read(path) : null;
	if (path && xml) {
		const doc = parseXml(xml);
		// A record holds the fields read from the cells; those made by grouping aren't in it.
		const at = fields.slice(0, f).filter((x) => !off(x.getAttribute("databaseField"))).length;
		for (const r of kids(doc.documentElement, "r")) {
			const el = kids(r)[at];
			if (!el || el.localName === "x") throw new SlicerError("This pivot table's data can't be read. Refresh it in Excel first.");
			const x = newElement(doc, "x");
			x.setAttribute("v", String(index(el)));
			r.replaceChild(x, el);
		}
		pkg.zip.file(pkg.find(path)!, serialize(doc));
	} else {
		const src = kid(kid(croot, "cacheSource"), "worksheetSource"), rect = parseTarget(src?.getAttribute("ref") ?? "");
		const wb = await readWorkbook(data, parseXml);
		const sheet = wb.sheets.find((s) => s.name.toLowerCase() === (src?.getAttribute("sheet") ?? p.sheet).toLowerCase());
		if (!rect || !sheet || src?.getAttribute("name") || src?.getAttributeNS(NS_REL, "id")) throw new SlicerError("This pivot table keeps no copy of its data. Refresh it in Excel first.");
		const heads = Array.from({ length: rect.end.col - rect.start.col + 1 }, (_, i) => headingOf(sheet.cells.get(`${indexToCol(rect.start.col + i)}${rect.start.row}`)));
		const c = headingIndex(heads, unescapeText(field.getAttribute("name") ?? ""));
		if (c < 0) throw new SlicerError("This field has lost its heading. Refresh the pivot table in Excel first.");
		for (let r = rect.start.row + 1; r <= rect.end.row; r++) {
			const cell = sheet.cells.get(`${indexToCol(rect.start.col + c)}${r}`), v = cell?.value ?? null;
			if (typeof v === "number" && isDateFormat(wb.styles?.[cell?.style ?? 0]?.fmt ?? "")) throw new SlicerError(`${unescapeText(field.getAttribute("name") ?? "")} holds dates. Insert a timeline for it instead.`);
			const el = newElement(p.cache, v === null || v === "" ? "m" : typeof v === "number" ? "n" : typeof v === "boolean" ? "b" : cell?.error ? "e" : "s");
			if (v !== null && v !== "") el.setAttribute("v", typeof v === "boolean" ? (v ? "1" : "0") : typeof v === "string" ? escapeText(v) : String(v));
			index(el);
		}
	}
	const items = kids(shared);
	if (!items.length) throw new SlicerError("This field has no values to pick from.");
	shared.setAttribute("count", String(items.length));
	return items;
}

/** The id slicers and timelines know a pivot cache by, given it when it has none. */
export async function cacheId(pkg: Pkg, p: PivotParts, parseXml: ParseXml): Promise<string> {
	const own = (doc: Document) => all(doc, "pivotCacheDefinition").find((e) => e !== doc.documentElement)?.getAttribute("pivotCacheId");
	const had = own(p.cache);
	if (had) return had;
	const ids = [1000000000];
	for (const n of partsIn(pkg, /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i)) ids.push(Number(own(parseXml(await pkg.zip.file(n)!.async("string")))) || 0);
	// Excel's own ids are any 32-bit number.
	let id = 1000000001;
	while (ids.includes(id)) id++;
	const root = p.cache.documentElement;
	let exts = kid(root, "extLst");
	if (!exts) root.appendChild(exts = newElement(p.cache, "extLst"));
	const ext = newElement(p.cache, "ext");
	ext.setAttribute("uri", PIVOT_CACHE_URI);
	ext.setAttributeNS(NS_XMLNS, "xmlns:x14", NS_X14);
	const el = p.cache.createElementNS(NS_X14, "x14:pivotCacheDefinition");
	el.setAttribute("pivotCacheId", String(id));
	ext.appendChild(el);
	exts.appendChild(ext);
	return String(id);
}

/** Insert › Slicer in a pivot table: one for each of the fields `fields` (by their place in its data), right of it. Only
 *  for fields a click here can filter by. */
export async function insertPivotSlicers(data: Uint8Array, sheet: string, row: number, col: number, fields: number[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, (plain) => insertPivotSlicers(plain, sheet, row, col, fields, parseXml, serialize));
	const p = await pivotParts(data, pkg, sheet, row, col, parseXml);
	if (typeof p === "string") throw new SlicerError(p);
	const slicers: NewSlicer[] = [];
	const id = await cacheId(pkg, p, parseXml), pivot = p.def.documentElement.getAttribute("name") ?? "";
	// A field that has a slicer shares its cache, so both show the same pick.
	const caches = new Map<string, string>();
	for (const n of partsIn(pkg, /^xl\/slicerCaches\/[^/]+\.xml$/i)) {
		const el = parseXml(await pkg.zip.file(n)!.async("string")).documentElement;
		if (kids(kid(el, "pivotTables"), "pivotTable").some((t) => t.getAttribute("tabId") === p.sheetId && unescapeText(t.getAttribute("name") ?? "") === p.name)) caches.set(unescapeText(el.getAttribute("sourceName") ?? ""), el.getAttribute("name") ?? "");
	}
	for (const f of new Set(fields)) {
		const field = kids(kid(p.cache.documentElement, "cacheFields"), "cacheField")[f];
		const why = noSlicer(p, f), source = field?.getAttribute("name") ?? "";
		if (why) throw new SlicerError(`${unescapeText(source) || "That field"} can't have a slicer in Ingot: ${why}. Add it in Excel.`);
		const items = await listItems(data, pkg, p, f, parseXml, serialize);
		const pf = kids(kid(p.def.documentElement, "pivotFields"), "pivotField")[f]!;
		const order = items.map((el, x) => ({ el, x })).sort((a, b) => byValue(a.el, b.el)).map((i) => i.x);
		let list = kid(pf, "items");
		if (!list) {
			// A field off the pivot table lists its items once a slicer filters it, as Excel saves it.
			list = newElement(p.def, "items");
			for (const x of order) list.appendChild(newElement(p.def, "item")).setAttribute("x", String(x));
			if (!off(pf.getAttribute("defaultSubtotal"))) list.appendChild(newElement(p.def, "item")).setAttribute("t", "default");
			list.setAttribute("count", String(kids(list, "item").length));
			pf.insertBefore(list, pf.firstChild);
		}
		// What a filter on the field already picks shows as picked.
		const own = kids(list, "item"), page = kids(kid(p.def.documentElement, "pageFields"), "pageField").find((x) => x.getAttribute("fld") === String(f))?.getAttribute("item");
		const only = page !== null && page !== undefined ? own[Number(page)]?.getAttribute("x") : null;
		const hidden = new Set(own.filter((it) => on(it.getAttribute("h"))).map((it) => it.getAttribute("x")));
		const shown = (x: number) => (only !== null && only !== undefined ? only === String(x) : !hidden.has(String(x)));
		slicers.push({
			caption: pf.getAttribute("name") ?? source, source, values: items.length,
			cache: caches.get(unescapeText(source)) || ((name) => `${HEAD}\n<slicerCacheDefinition xmlns="${NS_X14}" xmlns:x="${NS_MAIN}" name="${attr(name)}" sourceName="${attr(source)}"><pivotTables><pivotTable tabId="${attr(p.sheetId)}" name="${attr(pivot)}"/></pivotTables><data><tabular pivotCacheId="${attr(id)}"><items count="${items.length}">${order.map((x) => `<i x="${x}"${shown(x) ? ` s="1"` : ""}/>`).join("")}</items></tabular></data></slicerCacheDefinition>`),
		});
	}
	if (!slicers.length) throw new SlicerError("Pick a field for the slicer.");
	pkg.zip.file(pkg.find(p.cachePath)!, serialize(p.cache));
	pkg.zip.file(pkg.find(p.defPath)!, serialize(p.def));
	await addSlicers(pkg, sheet, "pivot", p.place, slicers, parseXml, serialize);
	return save(pkg.zip);
}
