// Insert › Timeline: a strip of years, quarters or months for a pivot table's column of dates, beside it on its sheet.
// Excel keeps one as it does a slicer: its look (xl/timelines), what it filters (xl/timelineCaches), its frame in the
// sheet's drawing, and lists of both in the sheet and the workbook. slicers.ts reads and draws them; pivot-refresh.ts filters.
import { SHEET_ORDER, addContentType, addRel, freePath, relativeTarget } from "./comments";
import { EMPTY_RELS, freeShapeId, openDrawing, saveDrawing } from "./drawing-add";
import { EMU_PER_PX, cornerToPx, pxToCorner } from "./drawings";
import { sheetGrid } from "./pictures";
import { dateColumns, isoSecond } from "./pivot-dates";
import { headingIndex, headingOf } from "./pivot-refresh";
import { SlicerError, cacheId, freeName, partsIn, pivotParts, takenNames } from "./slicer-insert";
import type { PivotParts } from "./slicer-insert";
import { transitionally } from "./strict";
import { insertInOrder, openPackage, save } from "./styles";
import type { Pkg } from "./styles";
import { indexToCol, newElement, parseTarget, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { ParseXml, Workbook } from "./xlsx";
import { WORKBOOK_ORDER } from "./xlsx-write";
import type { SerializeXml } from "./xlsx-write";

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
const NS_XMLNS = "http://www.w3.org/2000/xmlns/";
const MS_REL = "http://schemas.microsoft.com/office/2011/relationships";
const NS_TIME = "http://schemas.microsoft.com/office/drawing/2012/timeslicer";
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;
const SHEET_URI = "{7E03D99C-DC04-49d9-9315-930204A7B6E9}", WORKBOOK_URI = "{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}";

/** A new timeline's height as Excel makes one, and its width: Excel's, or wider so every period has room, since what
 *  doesn't fit isn't drawn. */
const HEIGHT = 144, WIDTH = 352, PERIOD = 28, GAP = 12;
const LONGEST = 36;

/** What a timeline shows a bar for: Excel's level 0, 1 or 2. (Its level 3, days, wouldn't fit without scrolling.) */
export const TIMELINE_LEVELS = ["Years", "Quarters", "Months"];

/** A column of dates that can have a timeline: the years it covers. */
export interface TimelineField { field: number; name: string; from: number; to: number }

const count = (f: { from: number; to: number }, level: number) => (f.to - f.from + 1) * [1, 4, 12][level]!;
/** The levels short enough to draw whole, and the one a new timeline starts with: the finest that fits Excel's size. */
export const timelineLevels = (f: { from: number; to: number }): number[] => [0, 1, 2].filter((l) => !l || count(f, l) <= LONGEST);
export const usualLevel = (f: { from: number; to: number }): number => timelineLevels(f).filter((l) => !l || count(f, l) * PERIOD <= WIDTH - 16).at(-1)!;

const kids = (el: Element | null | undefined, name?: string): Element[] => (el ? Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name)) : []);
const kid = (el: Element | null | undefined, name: string): Element | undefined => kids(el, name)[0];
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const attr = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const flag = (el: Element | undefined, name: string, usual: boolean) => { const v = el?.getAttribute(name) ?? null; return v === null ? usual : v === "1" || v === "true"; };

const fieldsOf = (p: PivotParts) => kids(kid(p.cache.documentElement, "cacheFields"), "cacheField");

/** Where the pivot table's data is: cells, a table without its totals, or a name for a block of cells. */
function sourceCells(p: PivotParts, wb: Workbook): { sheet: Workbook["sheets"][number]; r1: number; c1: number; r2: number; c2: number } | null {
	const src = kid(kid(p.cache.documentElement, "cacheSource"), "worksheetSource");
	if (!src || src.getAttributeNS(NS_REL, "id") || src.getAttribute("r:id")) return null;
	let sheet = src.getAttribute("sheet") ?? p.sheet, ref = src.getAttribute("ref") ?? "", totals = 0;
	const name = src.getAttribute("name")?.toLowerCase();
	if (name) {
		const t = wb.tables?.find((x) => x.name.toLowerCase() === name), n = wb.names.find((x) => x.name.toLowerCase() === name && x.scope === undefined);
		const at = /^=?'?(.+?)'?!(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)$/i.exec(n?.formula ?? "");
		if (t) [sheet, ref, totals] = [t.sheet, t.ref, t.totalsRows];
		else if (at) [sheet, ref] = [at[1]!.replace(/''/g, "'"), at[2]!];
		else return null;
	}
	const s = wb.sheets.find((x) => x.name.toLowerCase() === sheet.toLowerCase()), rect = parseTarget(ref.replace(/\$/g, ""));
	return s && rect ? { sheet: s, r1: rect.start.row, c1: rect.start.col, r2: rect.end.row - totals, c2: rect.end.col } : null;
}

/** The first and last dates of the pivot table's fields of dates, by field. As the cache says them, or for a pivot table
 *  made in Ingot, whose cache has its dates as numbers until Excel reads the cells, from the cells (`plain`). */
async function dateFields(pkg: Pkg, p: PivotParts, wb: Workbook, parseXml: ParseXml): Promise<Map<number, { min: string; max: string; blank: boolean; plain: boolean }>> {
	const out = new Map<number, { min: string; max: string; blank: boolean; plain: boolean }>();
	const fields = fieldsOf(p), axes = kids(kid(p.def.documentElement, "pivotFields"), "pivotField");
	const src = sourceCells(p, wb);
	const heads = src ? Array.from({ length: src.c2 - src.c1 + 1 }, (_, i) => headingOf(src.sheet.cells.get(`${indexToCol(src.c1 + i)}${src.r1}`))) : [];
	const dated = src ? new Set(dateColumns(src.sheet, src, wb.styles)) : new Set<number>();
	const rels = await pkg.read(relsPath(p.cachePath));
	const records = !!rels && all(parseXml(rels), "Relationship").some((r) => (r.getAttribute("Type") ?? "").endsWith("/pivotCacheRecords"));
	for (const [f, field] of fields.entries()) {
		if (!axes[f] || field.getAttribute("formula") !== null || !flag(field, "databaseField", true)) continue;
		// Its rows or columns (or those of its groups) change with the dates picked.
		const lines = axes.some((a, i) => /^axis(Row|Col)$/.test(a.getAttribute("axis") ?? "") && (i === f || kid(fields[i], "fieldGroup")?.getAttribute("base") === String(f)));
		if (lines && p.stuck) continue;
		const shared = kid(field, "sharedItems"), min = shared?.getAttribute("minDate"), max = shared?.getAttribute("maxDate");
		if (flag(shared, "containsDate", false)) {
			if (min && max && !flag(shared, "containsNonDate", true) && !flag(shared, "containsString", true)) out.set(f, { min, max, blank: false, plain: false });
			continue;
		}
		if (records || !src || kid(field, "fieldGroup")) continue;
		const c = headingIndex(heads, unescapeText(field.getAttribute("name") ?? ""));
		if (c < 0 || !dated.has(c)) continue;
		let lo = Infinity, hi = -Infinity, blank = false;
		for (let r = src.r1 + 1; r <= src.r2; r++) {
			const v = src.sheet.cells.get(`${indexToCol(src.c1 + c)}${r}`)?.value ?? null;
			if (typeof v !== "number") blank = true;
			else { lo = Math.min(lo, v); hi = Math.max(hi, v); }
		}
		const last = isoSecond(hi, wb.date1904);
		// Excel ends whole days at the day after the last.
		if (hi >= lo) out.set(f, { min: isoSecond(lo, wb.date1904), max: last.endsWith("T00:00:00") ? isoSecond(hi + 1, wb.date1904) : last, blank, plain: true });
	}
	return out;
}

/** The years a field's dates cover; its last date is the day after when it's a whole day. */
const yearsOf = (d: { min: string; max: string }) => {
	const last = new Date(Date.parse(`${d.max.replace(/Z$/, "")}Z`) - 1000).getUTCFullYear(), from = Number(d.min.slice(0, 4));
	return { from, to: Math.max(from, last) };
};

/** The fields of the pivot table at a cell that can have a timeline, or why none can. */
export async function timelineFields(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml): Promise<{ name: string; fields: TimelineField[] } | string> {
	const pkg = await openPackage(data, parseXml), p = await pivotParts(data, pkg, sheet, row, col, parseXml, "timeline");
	if (typeof p === "string") return p;
	const names = fieldsOf(p).map((f) => unescapeText(f.getAttribute("name") ?? ""));
	const fields = [...(await dateFields(pkg, p, await readWorkbook(data, parseXml), parseXml))].map(([field, d]) => ({ field, name: names[field]!, ...yearsOf(d) }));
	return fields.length ? { name: p.name, fields } : `${p.name} has no column of dates that a timeline can filter here. Every cell of the column has to be a date or empty.`;
}

/** The list `local` in `doc`'s extension `uri`, made when there's none. */
function listIn(doc: Document, uri: string, local: string): Element {
	const root = doc.documentElement;
	const had = all(root, "ext").find((e) => (e.getAttribute("uri") ?? "").toLowerCase() === uri.toLowerCase() && kid(e, local));
	if (had) return kid(had, local)!;
	let exts = kid(root, "extLst");
	if (!exts) {
		exts = newElement(doc, "extLst");
		if (local === "timelineRefs") insertInOrder(root, exts, SHEET_ORDER);
		else root.appendChild(exts);
	}
	const ext = newElement(doc, "ext");
	ext.setAttribute("uri", uri);
	ext.setAttributeNS(NS_XMLNS, "xmlns:x15", NS_X15);
	const list = doc.createElementNS(NS_X15, `x15:${local}`);
	ext.appendChild(list);
	exts.appendChild(ext);
	return list;
}

function listEntry(list: Element, local: string, rid: string): void {
	const el = list.ownerDocument.createElementNS(NS_X15, `x15:${local}`);
	el.setAttributeNS(NS_REL, "r:id", rid);
	list.appendChild(el);
}

/** The timeline's frame in the drawing, with a box that says what it is for an Excel too old. */
function frameXml(id: number, name: string, corners: string, at: { x: number; y: number; w: number; h: number }): string {
	const E = (px: number) => Math.round(px * EMU_PER_PX);
	return `<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" editAs="oneCell">${corners}<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:tsle="${NS_TIME}" Requires="tsle"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${attr(name)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_TIME}"><tsle:timeslicer name="${attr(name)}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="${E(at.x)}" y="${E(at.y)}"/><a:ext cx="${E(at.w)}" cy="${E(at.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>Timeline: Works in Excel 2013 or higher. Do not move or resize.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>`;
}

/** A field whose dates the cache has as numbers gets them as dates, which a timeline takes. */
function asDates(p: PivotParts, field: Element, d: { min: string; max: string; blank: boolean }, date1904: boolean): void {
	let shared = kid(field, "sharedItems");
	if (!shared) field.insertBefore(shared = newElement(p.cache, "sharedItems"), field.firstChild);
	for (const el of kids(shared, "n")) {
		const date = newElement(p.cache, "d");
		date.setAttribute("v", isoSecond(Number(el.getAttribute("v")), date1904));
		shared.replaceChild(date, el);
	}
	for (const a of Array.from(shared.attributes)) if (/^(contains|m(in|ax)Value|longText)/.test(a.name)) shared.removeAttribute(a.name);
	for (const [k, v] of [...(d.blank ? [] : [["containsSemiMixedTypes", "0"]]), ["containsNonDate", "0"], ["containsDate", "1"], ["containsString", "0"], ...(d.blank ? [["containsBlank", "1"]] : []), ["minDate", d.min], ["maxDate", d.max]]) shared.setAttribute(k!, v!);
	if ((field.getAttribute("numFmtId") ?? "0") === "0") field.setAttribute("numFmtId", "14");
}

/** Insert › Timeline: one for the field of dates `field` (by its place in the pivot table's data), with a bar for each
 *  year, quarter or month (`level`), right of the pivot table. A field that has one shares its cache, so both show the
 *  same pick. */
export async function insertTimeline(data: Uint8Array, sheet: string, row: number, col: number, field: number, level: number, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, (plain) => insertTimeline(plain, sheet, row, col, field, level, parseXml, serialize));
	const p = await pivotParts(data, pkg, sheet, row, col, parseXml, "timeline");
	if (typeof p === "string") throw new SlicerError(p);
	const book = await readWorkbook(data, parseXml);
	const dates = (await dateFields(pkg, p, book, parseXml)).get(field), of = fieldsOf(p)[field];
	if (!dates || !of) throw new SlicerError("Pick a column of dates for the timeline.");
	const put = (path: string, doc: Document) => pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	const wb = parseXml((await pkg.read(pkg.wbPath))!), wbRels = parseXml((await pkg.read(relsPath(pkg.wbPath))) ?? EMPTY_RELS);
	const { names, caches } = await takenNames(pkg, wb, parseXml);
	const source = of.getAttribute("name") ?? "", pivot = p.def.documentElement.getAttribute("name") ?? "";
	const caption = kids(kid(p.def.documentElement, "pivotFields"), "pivotField")[field]?.getAttribute("name") ?? source;

	let span = yearsOf(dates), cache = "";
	for (const n of partsIn(pkg, /^xl\/timelineCaches\/[^/]+\.xml$/i)) {
		const el = parseXml(await pkg.zip.file(n)!.async("string")).documentElement;
		if (unescapeText(el.getAttribute("sourceName") ?? "") !== unescapeText(source) || !kids(kid(el, "pivotTables"), "pivotTable").some((t) => t.getAttribute("tabId") === p.sheetId && unescapeText(t.getAttribute("name") ?? "") === p.name)) continue;
		cache = el.getAttribute("name") ?? "";
		const bounds = kid(kid(el, "state"), "bounds"), min = bounds?.getAttribute("startDate"), max = bounds?.getAttribute("endDate");
		if (min && max) span = yearsOf({ min, max });
	}
	if (!timelineLevels(span).includes(level)) throw new SlicerError(`${unescapeText(source)} covers too many years to show ${TIMELINE_LEVELS[level]?.toLowerCase() ?? "that"}. Pick a longer period.`);
	if (!cache) {
		cache = freeName(`NativeTimeline_${unescapeText(source).replace(/[^\p{L}\p{N}_.]/gu, "_")}`.slice(0, 240), caches, "");
		if (dates.plain) asDates(p, of, dates, book.date1904);
		const id = await cacheId(pkg, p, parseXml);
		put(p.cachePath, p.cache);
		// Whole years, as Excel's strip runs, up to the day after the last.
		const day = (y: number) => `${String(y).padStart(4, "0")}-01-01T00:00:00`;
		const path = freePath(pkg, "xl/timelineCaches/timelineCache", ".xml");
		pkg.zip.file(path, `${HEAD}\n<timelineCacheDefinition xmlns="${NS_X15}" name="${attr(cache)}" sourceName="${attr(source)}"><pivotTables><pivotTable tabId="${attr(p.sheetId)}" name="${attr(pivot)}"/></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="${attr(id)}" filterType="unknown"><bounds startDate="${day(span.from)}" endDate="${day(span.to + 1)}"/></state></timelineCacheDefinition>`);
		await addContentType(pkg, parseXml, serialize, path, "application/vnd.ms-excel.timelineCache+xml");
		listEntry(listIn(wb, WORKBOOK_URI, "timelineCacheRefs"), "timelineCacheRef", addRel(wbRels, `${MS_REL}/timelineCache`, relativeTarget(pkg.wbPath, path)));
		// Excel names each cache in the workbook's names, so nothing else takes its name.
		let defined = kid(wb.documentElement, "definedNames");
		if (!defined) insertInOrder(wb.documentElement, defined = newElement(wb, "definedNames"), WORKBOOK_ORDER);
		const d = newElement(wb, "definedName");
		d.setAttribute("name", cache);
		d.textContent = "#N/A";
		defined.appendChild(d);
		put(pkg.wbPath, wb);
		put(relsPath(pkg.wbPath), wbRels);
	}

	const drawing = await openDrawing(pkg, sheet, parseXml);
	const grid = sheetGrid((await pkg.read(drawing.sheetZip))!);
	// The sheet's part for its timelines: the one there is, or a new one.
	const list = listIn(drawing.sheetDoc, SHEET_URI, "timelineRefs");
	const listed = kids(list, "timelineRef").map((s) => s.getAttributeNS(NS_REL, "id") || s.getAttribute("r:id"));
	const rel = all(drawing.sheetRels, "Relationship").find((r) => listed.includes(r.getAttribute("Id")));
	const had = rel ? resolveTarget(drawing.sheetPart, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : null, hadXml = had ? await pkg.read(had) : null;
	const part = had && hadXml ? had : freePath(pkg, "xl/timelines/timeline", ".xml");
	const doc = parseXml(hadXml ?? `${HEAD}<timelines xmlns="${NS_X15}"/>`);
	if (!hadXml) {
		listEntry(list, "timelineRef", addRel(drawing.sheetRels, `${MS_REL}/timeline`, relativeTarget(drawing.sheetPart, part)));
		await addContentType(pkg, parseXml, serialize, part, "application/vnd.ms-excel.timeline+xml");
	}
	const name = freeName(unescapeText(caption).replace(/\s+/g, " ").trim() || "Timeline", names, " ");
	const el = doc.createElementNS(NS_X15, doc.documentElement.prefix ? `${doc.documentElement.prefix}:timeline` : "timeline");
	for (const [k, v] of [["name", name], ["cache", cache], ["caption", caption], ["level", String(level)], ["selectionLevel", String(level)]] as const) el.setAttribute(k, v);
	doc.documentElement.appendChild(el);
	put(part, doc);

	const start = cornerToPx(grid, { col: p.place.col, colOff: 0, row: p.place.row - 1, rowOff: 0 });
	const at = { x: start.x + GAP, y: start.y, w: Math.max(WIDTH, count(span, level) * PERIOD + 16), h: HEIGHT };
	const corner = (tag: string, x: number, y: number) => { const c = pxToCorner(grid, x, y); return `<xdr:${tag}><xdr:col>${c.col}</xdr:col><xdr:colOff>${c.colOff}</xdr:colOff><xdr:row>${c.row}</xdr:row><xdr:rowOff>${c.rowOff}</xdr:rowOff></xdr:${tag}>`; };
	const frame = parseXml(frameXml(freeShapeId(drawing), name, corner("from", at.x, at.y) + corner("to", at.x + at.w, at.y + at.h), at)).documentElement;
	drawing.doc.documentElement.appendChild(drawing.doc.importNode(frame, true));
	await saveDrawing(pkg, drawing, parseXml, serialize);
	return save(pkg.zip);
}
