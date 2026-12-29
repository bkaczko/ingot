// Inserts and deletes whole rows and columns in an .xlsx file, as Excel does: cells below or to the right move, and every
// reference to them follows (formulas on every sheet, defined names, merged cells, links, conditional formats, data
// validations, filters, tables, comments, pictures and chart ranges). Changes Excel itself refuses, or that Ingot can't
// make safely (cutting through an old array formula, a data table or a pivot table, changing the columns a pivot table, slicer or formula
// span reads), are refused with a reason. Formulas that read a deleted table column by name show #REF!, as in Excel.
import JSZip from "jszip";
import { WORKBOOK_ORDER, applyEdits, columnStyles, findOrCreateCell, insertInOrder, nameCells } from "./xlsx-write";
import type { CellEdit } from "./xlsx-write";
import { originOf, sqrefRects } from "./cond";
import { DrawingError, deleteTableSlicers } from "./drawings";
import { RuleError, convertTable, filtersSomething, listTables, rowsFreed, showRows, workbookDoc } from "./rules";
import { openPackage, save } from "./styles";
import { escapeText, indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import { standardVmlPrefixes } from "./xml";
import { MAX_COL, MAX_ROW, Shift, mapAttrRefs, mapRefs, mapVmlRefs, moveFormula, parseRefBody, shiftCell, shiftFormula, shiftRule, shiftName, shiftRefBody, shiftSpan, shiftSqref } from "./refs";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;

export class StructureError extends Error {}
import { columnName } from "./tables";

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL = {
	calcChain: "/calcChain",
	comments: "/comments",
	threaded: "/threadedComment",
	vml: "/vmlDrawing",
	drawing: "/drawing",
	chart: "/chart",
	table: "/table",
	pivotTable: "/pivotTable",
	pivotCache: "/pivotCacheDefinition",
};

/**
 * Inserts or deletes rows, columns or cells; several shifts are made one after the other, each counted after the last.
 * `formats`: new ones look like the row above or the column to the left, as in Excel (a .csv file has no formats).
 */
export async function shiftStructure(data: ArrayBuffer | Uint8Array, shifts: Shift | Shift[], parseXml: ParseXml, serialize: SerializeXml, options: { formats?: boolean; tables?: boolean } = {}): Promise<Uint8Array> {
	try {
		return await shiftAll(data, shifts, parseXml, serialize, options);
	} catch (e) {
		if (!(e instanceof SlicedColumn)) throw e;
		// A deleted column takes its slicers along, as in Excel.
		const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
		const without = await deleteTableSlicers(bytes, e.table, [e.column], parseXml, serialize).catch((x: unknown) => {
			throw x instanceof DrawingError ? new StructureError(x.message) : x;
		});
		if (without === bytes) throw e;
		return shiftStructure(without, shifts, parseXml, serialize, options);
	}
}

/** Thrown for a deleted table column that a slicer filters. */
class SlicedColumn extends StructureError {
	constructor(message: string, readonly table: string, readonly column: string) { super(message); }
}

async function shiftAll(data: ArrayBuffer | Uint8Array, shifts: Shift | Shift[], parseXml: ParseXml, serialize: SerializeXml, { formats = true, tables = false }: { formats?: boolean; tables?: boolean }): Promise<Uint8Array> {
	if (tables && !Array.isArray(shifts)) data = await withoutTables(data, shifts, parseXml, serialize);
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name, entry) => entry.dir || names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
	const find = (path: string) => names.get(path.toLowerCase());
	const read = async (path: string) => {
		const name = find(path);
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	const docs = new Map<string, Document>();
	const load = async (path: string): Promise<Document | null> => {
		const key = path.toLowerCase();
		if (docs.has(key)) return docs.get(key)!;
		const xml = await read(path);
		if (xml === null) return null;
		const doc = parseXml(xml);
		docs.set(key, doc);
		return doc;
	};
	const rels = async (part: string) => {
		const doc = await load(relsPath(part));
		return doc ? Array.from(doc.getElementsByTagNameNS("*", "Relationship")).map((r) => ({
			el: r,
			id: r.getAttribute("Id") ?? "",
			type: r.getAttribute("Type") ?? "",
			external: r.getAttribute("TargetMode") === "External",
			target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")),
		})) : [];
	};
	for (const s of Array.isArray(shifts) ? shifts : [shifts]) await shiftOnce({ zip, names, find, read, load, rels, docs, parseXml, serialize, formats }, s);
	for (const [key, doc] of docs) setText(zip, find(key) ?? key, serialize(doc));
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** The file with the tables a delete takes all of turned into plain cells, as they go with it: what read them by name
 *  reads their cells, and is #REF! once those are gone, as in Excel. */
async function withoutTables(data: ArrayBuffer | Uint8Array, s: Shift, parseXml: ParseXml, serialize: SerializeXml): Promise<ArrayBuffer | Uint8Array> {
	if (s.count >= 0) return data;
	const pkg = await openPackage(data, parseXml), end = s.at - s.count - 1;
	const gone = (await listTables(pkg, await workbookDoc(pkg, parseXml), parseXml)).filter(({ sheet, rect: r }) => {
		const [lo, hi, a, b] = s.axis === "row" ? [r.r1, r.r2, r.c1, r.c2] : [r.c1, r.c2, r.r1, r.r2];
		return sheet.toLowerCase() === s.sheet.toLowerCase() && lo >= s.at && hi <= end && (!s.band || (a >= s.band[0] && b <= s.band[1]));
	});
	try {
		for (const t of gone) data = await convertTable(data, t.name, parseXml, serialize);
	} catch (e) {
		throw e instanceof RuleError ? new StructureError(e.message) : e;
	}
	return data;
}

/**
 * Saves formulas' new results, going through each sheet once: a row put in above a long running total changes thousands,
 * and applyEdits looks for each cell from the top. It gets the few in cells with no formula of their own (a data table's).
 */
export async function saveResults(data: Uint8Array, edits: CellEdit[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const bySheet = new Map<string, Map<string, CellEdit>>();
	for (const e of edits) {
		if (!bySheet.has(e.sheet)) bySheet.set(e.sheet, new Map());
		bySheet.get(e.sheet)!.set(e.ref, e);
	}
	const rest: CellEdit[] = [];
	for (const [sheet, todo] of bySheet) {
		const path = await pkg.sheetPath(sheet);
		const doc = parseXml((await pkg.zip.file(path)!.async("string")).replace(/^\uFEFF/, ""));
		for (const c of Array.from(doc.getElementsByTagNameNS("*", "c"))) {
			const ref = c.getAttribute("r") ?? "", e = todo.get(ref), f = e && first(c, "f");
			if (!f) continue;
			todo.delete(ref);
			for (const n of Array.from(c.childNodes)) if (n !== f) c.removeChild(n);
			for (const a of ["t", "vm"]) c.removeAttribute(a);
			if (e.value === null) continue;
			const v = newElement(doc, "v");
			v.textContent = typeof e.value === "boolean" ? (e.value ? "1" : "0") : escapeText(String(e.value));
			if (typeof e.value !== "number") c.setAttribute("t", typeof e.value === "boolean" ? "b" : isErrorValue(e.value) ? "e" : "str");
			c.appendChild(v);
		}
		pkg.zip.file(path, serialize(doc));
		for (const e of todo.values()) rest.push(e);
	}
	const out = await save(pkg.zip);
	return rest.length ? applyEdits(out, rest, parseXml, serialize) : out;
}

/** The file being changed: its parts as read so far, which are written back once every shift is made. */
interface Pack {
	zip: JSZip;
	names: Map<string, string>;
	find: (path: string) => string | undefined;
	read: (path: string) => Promise<string | null>;
	load: (path: string) => Promise<Document | null>;
	rels: (part: string) => Promise<{ el: Element; id: string; type: string; external: boolean; target: string }[]>;
	docs: Map<string, Document>;
	parseXml: ParseXml;
	serialize: SerializeXml;
	formats: boolean;
}

async function shiftOnce({ zip, names, find, read, load, rels, docs, parseXml, serialize, formats }: Pack, s: Shift): Promise<void> {
	if (!s.count) throw new StructureError("Nothing to insert or delete.");
	// The workbook and its sheets.
	const root = await rels("");
	const wbPath = root.find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wb = await load(wbPath);
	if (!wb) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const wbRels = await rels(wbPath);
	const sheets: { name: string; path: string }[] = [];
	for (const el of Array.from(wb.getElementsByTagNameNS("*", "sheet"))) {
		const rid = el.getAttributeNS(NS_REL, "id") ?? el.getAttribute("r:id") ?? "";
		const rel = wbRels.find((r) => r.id === rid);
		if (rel && rel.type.endsWith("/worksheet")) sheets.push({ name: el.getAttribute("name") ?? "", path: rel.target });
	}
	const target = sheets.find((x) => x.name.toLowerCase() === s.sheet.toLowerCase());
	if (!target) throw new StructureError(`No worksheet named "${s.sheet}".`);
	const sheetName = target.name;
	const shift: Shift = { ...s, sheet: sheetName };
	const row = s.axis === "row";
	const max = row ? MAX_ROW : MAX_COL;
	const what = row ? "rows" : "columns";

	// Parts belonging to the shifted sheet.
	const sheetRels = await rels(target.path);
	// Pivot tables on the sheet move with the cells; Excel refuses a change that would cut through one.
	const cells = row ? "cells down or up" : "cells right or left";
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.pivotTable))) {
		const doc = await load(r.target);
		if (doc) shiftPivot(doc, shift, s.band ? cells : what);
	}

	// Rows hidden by a filter on a column that goes show again, as in Excel. Worked out from the file as it is before the shift.
	let again: number[] = [];
	if (!row && shift.count < 0) {
		const end = shift.at - shift.count - 1;
		const goes = (range: { r1: number; r2: number }, col: number) => col >= shift.at && col <= end && (!shift.band || (range.r1 >= shift.band[0] && range.r2 <= shift.band[1]));
		const filtered = (el: Element | undefined) => {
			const p = el && parseRefBody(el.getAttribute("ref") ?? "");
			return !!p && filtersSomething(el, (id) => goes({ r1: p.r1 ?? 1, r2: p.r2 ?? MAX_ROW }, (p.c1 ?? 1) + id));
		};
		const doc = await load(target.path);
		let some = filtered(doc ? first(doc.documentElement, "autoFilter") : undefined);
		for (const r of sheetRels.filter((x) => x.type.endsWith(REL.table))) {
			const t = await load(r.target);
			some ||= filtered(t ? first(t.documentElement, "autoFilter") : undefined);
		}
		if (some) {
			for (const [key, d] of docs) setText(zip, find(key) ?? key, serialize(d));
			again = await rowsFreed(await zip.generateAsync({ type: "uint8array" }), sheetName, (f, col) => goes(f.range, col), parseXml);
		}
	}

	// A filter whose heading row goes, goes with it, and the rows it hid show again, as in Excel.
	const heading = row && !s.band && shift.count < 0 ? first((await load(target.path))?.documentElement ?? wb.documentElement, "autoFilter") : undefined, over = parseRefBody(heading?.getAttribute("ref") ?? "");
	if (heading && over?.r1 !== undefined && over.r1 >= shift.at && over.r1 < shift.at - shift.count) {
		if (children(heading, "filterColumn").length) showRows((await load(target.path))!, Array.from({ length: over.r2! - over.r1 }, (_, i) => over.r1! + 1 + i));
		heading.parentNode?.removeChild(heading);
		const k = String(sheets.indexOf(target));
		for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) if (el.getAttribute("name") === "_xlnm._FilterDatabase" && el.getAttribute("localSheetId") === k) el.parentNode?.removeChild(el);
		for (const el of children(wb.documentElement, "definedNames")) if (!children(el).length) wb.documentElement.removeChild(el);
	}

	// New rows and columns look like the one before them, but not like a table's headings: under those, like its first row.
	let like = shift.at - 1;
	if (row && shift.count > 0) for (const r of sheetRels.filter((x) => x.type.endsWith(REL.table))) {
		const t = (await load(r.target))?.documentElement;
		if (t && t.getAttribute("headerRowCount") !== "0" && parseRefBody(t.getAttribute("ref") ?? "")?.r1 === like) like = shift.at + shift.count;
	}

	// Every worksheet: formulas pointing into the shifted sheet move along.
	for (const sh of sheets) {
		const doc = await load(sh.path);
		if (!doc) continue;
		const own = sh.name;
		const isTarget = sh === target;
		const sheetData = first(doc.documentElement, "sheetData");
		if (sheetData) {
			if (isTarget) nameCells(sheetData);
			expandShared(sheetData, isTarget ? null : sheetName, own);
			// A column's formula is written for one of its rows. When that row goes it's written for one that stays.
			if (isTarget && row && shift.count < 0) for (const r of (await rels(sh.path)).filter((x) => x.type.endsWith(REL.table))) {
				const t = await load(r.target);
				if (t) keepColumns(t.documentElement, shift, sheetData, own);
			}
			for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
				if (!f.textContent) continue;
				const moved = shiftFormula(f.textContent, own, shift);
				if (moved === f.textContent) continue;
				f.textContent = moved;
				// A formula that lost what it pointed at shows #REF!, as in Excel, until something recalculates it.
				if (hasRefError(moved) && f.parentNode) setError(f.parentNode as Element, "#REF!");
			}
		}
		// Conditional formats and validations elsewhere may refer to this sheet too. On this sheet a rule's formula is
		// written for the top-left cell of its cells, which moves on when that cell is deleted.
		const rule = (el: Element, text: string) => (isTarget ? reanchor(text, ruleSqref(el), shift, own) : shiftFormula(text, own, shift));
		for (const name of ["formula", "formula1", "formula2"]) {
			for (const el of Array.from(doc.getElementsByTagNameNS("*", name))) {
				// A newer (x14) validation keeps its formula in an <f> inside, which the next loop moves.
				if (el.textContent && !children(el).length) el.textContent = rule(el, el.textContent);
			}
		}
		for (const el of Array.from(doc.getElementsByTagNameNS("*", "f"))) {
			// Formulas in extension lists (x14 conditional formats and validations) name their sheet.
			if (el.parentNode && (el.parentNode as Element).localName !== "c" && el.textContent) el.textContent = rule(el, el.textContent);
		}
		// A scale's ends, form controls' linked cells and text boxes that show a cell name theirs in attributes.
		const follow = (text: string) => shiftFormula(text, own, shift);
		mapAttrRefs(doc, follow);
		for (const r of await rels(sh.path)) {
			if (r.external) continue;
			if (r.type.endsWith(REL.drawing) || r.type.endsWith("/ctrlProp")) {
				const part = await load(r.target);
				if (part) mapAttrRefs(part, follow);
			} else if (r.type.endsWith(REL.vml)) {
				const xml = await read(r.target), moved = xml && mapVmlRefs(xml, follow);
				if (moved && moved !== xml) setText(zip, find(r.target) ?? r.target, moved);
			}
		}
		if (isTarget) {
			shiftSheet(doc, shift, what, max);
			if (formats && shift.count > 0 && like > 0) formatNew(doc, shift, like, max);
		}
		// Its tables' column and total formulas, which Excel fills new rows from.
		for (const r of (await rels(sh.path)).filter((x) => x.type.endsWith(REL.table))) {
			const t = await load(r.target);
			for (const n of ["calculatedColumnFormula", "totalsRowFormula"]) {
				for (const el of t ? Array.from(t.getElementsByTagNameNS("*", n)) : []) if (el.textContent) el.textContent = shiftFormula(el.textContent, own, shift);
			}
		}
	}

	// Defined names (print areas, named ranges). Excel always names the sheet; LibreOffice may not, and in a workbook
	// with one sheet a reference without a sheet can only mean that one.
	const onlySheet = wb.getElementsByTagNameNS("*", "sheet").length === 1 ? sheetName : "\u0000";
	for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) {
		// A sheet's print settings and filter are its own cells, however they're written.
		if (el.textContent) el.textContent = ((el.getAttribute("name") ?? "").startsWith("_xlnm.") ? shiftFormula : shiftName)(el.textContent, onlySheet, shift);
	}

	// Tables on the sheet. A column inserted or deleted inside one adds or removes one of its columns, so first gather
	// what could read a column by name: formulas anywhere, and pivot tables and slicers that read a table.
	const tableRels = sheetRels.filter((x) => x.type.endsWith(REL.table));
	let uses: TableUses | null = null;
	if (!row && tableRels.length) {
		const pivotSources = new Set<string>();
		const slicerTables = new Map<string, string[]>();
		for (const [path, name] of names) {
			if (!/^xl\/(pivotcache|slicercaches)\/[^/]*\.xml$/.test(path)) continue;
			const xml = await read(name);
			if (!xml) continue;
			for (const m of xml.matchAll(/<(?:\w+:)?worksheetSource\b[^>]*\bname="([^"]*)"/g)) pivotSources.add(decodeXml(m[1]!).toLowerCase());
			for (const m of xml.matchAll(/<(?:\w+:)?tableSlicerCache\b[^>]*>/g)) {
				const table = /\btableId="(\d+)"/.exec(m[0])?.[1], column = /\bcolumn="(\d+)"/.exec(m[0])?.[1];
				if (table && column) slicerTables.set(table, [...(slicerTables.get(table) ?? []), column]);
			}
		}
		uses = { pivotSources, slicerTables, removed: [] };
	}
	const sheetDoc = await load(target.path);
	for (const r of tableRels) {
		const doc = await load(r.target);
		// A table filled by a query lists which of its columns the query fills.
		const query = (await rels(r.target)).find((x) => x.type.endsWith("/queryTable"));
		if (!doc) continue;
		if (s.band) {
			// Cells shifting in a band move a table whole, or, when the band is the table's width (or height), add
			// or delete table rows (or columns) as Excel does; any other cut through a table Excel refuses.
			const ref = doc.documentElement.getAttribute("ref") ?? "";
			const fate = bandFateOf(shift, ref);
			if (fate === "untouched") continue;
			const name = doc.documentElement.getAttribute("displayName") ?? doc.documentElement.getAttribute("name") ?? "a table";
			const p = parseRefBody(ref);
			const [alo, ahi] = shift.axis === "row" ? [p?.c1 ?? 1, p?.c2 ?? MAX_COL] : [p?.r1 ?? 1, p?.r2 ?? MAX_ROW];
			// Just the table's width: Excel greys out shifting cells (and table rows) for cells that also reach past it.
			const across = alo === s.band[0] && ahi === s.band[1];
			if (fate !== "moves" && !(fate === "cut" && across)) throw new StructureError(`That would shift part of table ${name}. Insert or delete ${what} instead, or change it in Excel.`);
		}
		shiftTable(doc, shift, uses, sheetDoc, query ? await load(query.target) : null);
	}
	// Formulas that read a deleted table column by name now show #REF!, as in Excel: in cells, names, conditional formats,
	// validations and other tables' column formulas. Anything else still naming one is left to Excel.
	if (uses?.removed.length) {
		const removed = uses.removed;
		const drop = (el: Element) => {
			if (!el.textContent) return false;
			const out = dropColumnRefs(el.textContent, removed);
			if (out === el.textContent) return false;
			el.textContent = out;
			return true;
		};
		for (const sh of sheets) {
			const doc = await load(sh.path);
			if (!doc) continue;
			for (const f of Array.from(doc.getElementsByTagNameNS("*", "f"))) {
				if (drop(f) && (f.parentNode as Element | null)?.localName === "c" && hasRefError(f.textContent ?? "")) setError(f.parentNode as Element, "#REF!");
			}
			for (const n of ["formula", "formula1", "formula2"]) for (const el of Array.from(doc.getElementsByTagNameNS("*", n))) if (!children(el).length) drop(el);
		}
		for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) drop(el);
		for (const [path, name] of names) {
			if (!/^xl\/tables\/[^/]*\.xml$/.test(path)) continue;
			const doc = await load(name);
			for (const n of ["calculatedColumnFormula", "totalsRowFormula"]) for (const el of doc ? Array.from(doc.getElementsByTagNameNS("*", n)) : []) drop(el);
		}
		for (const [path, name] of names) {
			// Text and formats aren't formulas: "[Red]" in a number format isn't a column called Red.
			if (!/\.(xml|vml|rels)$/.test(path) || /(?:^docprops\/.*|\/(?:sharedstrings|styles|theme|comments|threadedcomment)[^/]*)\.xml$/.test(path)) continue;
			const doc = docs.get(path);
			const left = stillNamed(decodeXml(doc ? serialize(doc) : (await read(name)) ?? ""), removed);
			if (left) throw new StructureError(`Something Ingot can't change reads a deleted column of table ${left.name} by name. Change the columns of table ${left.name} in Excel.`);
		}
	}

	if (again.length && sheetDoc) showRows(sheetDoc, again);

	// Comments: notes (legacy) and threaded comments, and the boxes that show the notes.
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.comments) || x.type.endsWith(REL.threaded))) {
		const doc = await load(r.target);
		if (!doc) continue;
		const list = Array.from(doc.getElementsByTagNameNS("*", r.type.endsWith(REL.comments) ? "comment" : "threadedComment"));
		for (const c of list) {
			const ref = c.getAttribute("ref") ?? "";
			const moved = shiftCell(ref, shift);
			if (moved) c.setAttribute("ref", moved);
			else c.parentNode?.removeChild(c);
		}
	}
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.vml))) {
		const xml = await read(r.target);
		if (xml) setText(zip, find(r.target) ?? r.target, shiftVml(standardVmlPrefixes(xml), shift));
	}

	// Pictures and charts placed on the sheet, and the ranges charts plot.
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.drawing))) {
		const doc = await load(r.target);
		if (doc) shiftAnchors(doc, shift);
	}
	for (const [path, name] of names) {
		if (!/^xl\/charts\/chart[^/]*\.xml$/.test(path) && !/^xl\/chartsheets\/[^/]*\.xml$/.test(path)) continue;
		const doc = await load(name);
		if (!doc) continue;
		// A chart with series or categories filtered out keeps all its cells in a c15:sqref.
		for (const n of ["f", "sqref"]) for (const f of Array.from(doc.getElementsByTagNameNS("*", n))) {
			if (f.textContent) f.textContent = shiftFormula(f.textContent, "\u0000", shift);
		}
	}

	// Pivot tables elsewhere that read from this sheet.
	for (const [path, name] of names) {
		if (!/^xl\/pivotcache\/pivotcachedefinition[^/]*\.xml$/.test(path)) continue;
		const doc = await load(name);
		for (const src of doc ? Array.from(doc.getElementsByTagNameNS("*", "worksheetSource")) : []) {
			// One with a relationship reads another workbook, whose sheet may have this one's name.
			if ((src.getAttribute("sheet") ?? "").toLowerCase() !== sheetName.toLowerCase() || !src.getAttribute("ref") || hasRid(src)) continue;
			const moved = shiftRefBody(src.getAttribute("ref")!, shift.axis, shift.at, shift.count, shift.band);
			if (moved === "#REF!") throw new StructureError(`A pivot table reads the ${what} being deleted. Change it in Excel.`);
			// As in Excel, the pivot table keeps the fields it last read until it's refreshed, which reads the columns afresh.
			src.setAttribute("ref", moved);
		}
	}

	// Excel's calculation chain lists formula cells by address; drop it (Excel rebuilds it) and recalculate on open.
	for (const r of wbRels.filter((x) => x.type.endsWith(REL.calcChain))) {
		const name = find(r.target);
		if (name) zip.remove(name);
		r.el.parentNode?.removeChild(r.el);
		const ct = await load("[Content_Types].xml");
		for (const o of ct ? Array.from(ct.getElementsByTagNameNS("*", "Override")) : []) {
			if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === r.target.toLowerCase()) o.parentNode?.removeChild(o);
		}
	}
	let calcPr = wb.getElementsByTagNameNS("*", "calcPr")[0];
	if (!calcPr) {
		calcPr = newElement(wb, "calcPr");
		insertInOrder(wb.documentElement, calcPr, WORKBOOK_ORDER);
	}
	calcPr.setAttribute("fullCalcOnLoad", "1");
}

/** How a block of cells (a merge, table, pivot table, filter or array formula, lo..hi along the shift and alo..ahi
 *  across it) fares when cells shift in a band: untouched, moved whole, deleted whole, or cut (which Excel refuses). */
function bandFate(s: Shift, lo: number, hi: number, alo: number, ahi: number): "untouched" | "moves" | "deleted" | "cut" {
	const band = s.band!;
	if (hi < s.at || ahi < band[0] || alo > band[1]) return "untouched";
	if (alo < band[0] || ahi > band[1]) return "cut";
	if (s.count > 0) return lo >= s.at ? "moves" : "cut";
	const end = s.at - s.count - 1;
	if (lo > end) return "moves";
	return lo >= s.at && hi <= end ? "deleted" : "cut";
}

/** bandFate for a reference body ("B4:C9"), along and across the shift. */
function bandFateOf(s: Shift, ref: string): ReturnType<typeof bandFate> | null {
	const p = parseRefBody(ref);
	if (!p) return null;
	const r1 = p.r1 ?? 1, r2 = p.r2 ?? MAX_ROW, c1 = p.c1 ?? 1, c2 = p.c2 ?? MAX_COL;
	return s.axis === "row" ? bandFate(s, r1, r2, c1, c2) : bandFate(s, c1, c2, r1, r2);
}

const isErrorValue = (v: CellEdit["value"]) => /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!)$/.test(String(v));

const hasRid = (el: Element) => !!(el.getAttributeNS(NS_REL, "id") || el.getAttribute("r:id"));

const hasRefError = (formula: string) => formula.split('"').some((part, i) => i % 2 === 0 && part.includes("#REF!"));

/** Saves an error as a formula cell's result. */
export function setError(c: Element, error: string): void {
	for (const v of children(c, "v")) c.removeChild(v);
	c.setAttribute("t", "e");
	const v = newElement(c.ownerDocument, "v");
	v.textContent = error;
	c.appendChild(v);
}

function setText(zip: JSZip, name: string, text: string): void {
	zip.file(name, text);
}

/** Gives rows, columns or cells just put in the formats, and the height or width, of the row or column `like` (numbered as they are now). */
function formatNew(doc: Document, s: Shift, like: number, max: number): void {
	const ws = doc.documentElement, sheetData = first(ws, "sheetData");
	if (!sheetData) return;
	const end = Math.min(s.at + s.count - 1, max);
	const rows = new Map(children(sheetData, "row").map((r) => [Number(r.getAttribute("r")), r]));
	const colOf = (c: Element) => parseA1(c.getAttribute("r") ?? "")?.col ?? 0;
	const cell = (style: string, row: number, col: number) => {
		const c = newElement(doc, "c");
		c.setAttribute("r", `${indexToCol(col)}${row}`);
		c.setAttribute("s", style);
		return c;
	};
	if (s.axis === "row") {
		const from = rows.get(like);
		if (!from) return;
		const looks = children(from, "c").map((c) => ({ col: colOf(c), style: c.getAttribute("s") ?? "0" })).filter((c) => !s.band || (c.col >= s.band[0] && c.col <= s.band[1]));
		// A plain cell counts only where its row or column isn't.
		const lined = !!from.getAttribute("s") || !!first(ws, "cols");
		const own = looks.filter((c) => c.style !== "0" || lined);
		const whole = !s.band && /^(?:1|true)$/.test(from.getAttribute("customFormat") ?? "") ? from.getAttribute("s") : null;
		const height = !s.band && /^(?:1|true)$/.test(from.getAttribute("customHeight") ?? "") ? from.getAttribute("ht") : null;
		if ((!own.length && !whole && !height) || own.length * (end - s.at + 1) > 200_000) return;
		const later = [...rows.keys()].filter((n) => n > s.at).sort((a, b) => a - b);
		for (let n = s.at; n <= end; n++) {
			let r = rows.get(n);
			if (!r) {
				r = newElement(doc, "row");
				r.setAttribute("r", String(n));
				const next = later.find((x) => x > n);
				sheetData.insertBefore(r, next === undefined ? null : rows.get(next)!);
			}
			if (height) {
				r.setAttribute("ht", height);
				r.setAttribute("customHeight", "1");
			}
			if (whole) {
				r.setAttribute("s", whole);
				r.setAttribute("customFormat", "1");
			}
			const there = children(r, "c");
			for (const c of own) if (!there.some((x) => colOf(x) === c.col)) r.insertBefore(cell(c.style, n, c.col), there.find((x) => colOf(x) > c.col) ?? null);
		}
		return;
	}
	if (!s.band) {
		// The column's width and format too.
		const cols = first(ws, "cols"), from = cols ? children(cols, "col").find((c) => Number(c.getAttribute("max")) === like) : undefined;
		if (cols && from) {
			const next = from.cloneNode(true) as Element;
			next.setAttribute("min", String(s.at));
			next.setAttribute("max", String(end));
			for (const a of ["hidden", "collapsed"]) next.removeAttribute(a);
			cols.insertBefore(next, from.nextSibling);
		}
	}
	for (const [n, r] of rows) {
		if (s.band && (n < s.band[0] || n > s.band[1])) continue;
		const there = children(r, "c"), style = there.find((c) => colOf(c) === like)?.getAttribute("s");
		if (style === undefined || (style === null && !r.getAttribute("s") && !first(ws, "cols"))) continue;
		const before = there.find((c) => colOf(c) > like) ?? null;
		for (let c = s.at; c <= end; c++) r.insertBefore(cell(style ?? "0", n, c), before);
	}
}

/** The shifted sheet itself: its cells, rows, column widths, and everything placed by address. */
function shiftSheet(doc: Document, s: Shift, what: string, max: number): void {
	const ws = doc.documentElement;
	const sheetData = first(ws, "sheetData");
	const rowAxis = s.axis === "row";
	const deleting = s.count < 0;
	const end = s.at - s.count - 1;

	// Old (Ctrl+Shift+Enter) array formulas and data tables fill a block that can't be split, as in Excel. A dynamic
	// array's spill can: its block grows or shrinks with the rows or columns, and Excel fills it afresh on opening.
	// One whose formula's own cell goes leaves its results behind, which go too.
	const orphaned: { r1: number; c1: number; r2: number; c2: number }[] = [];
	const kept = new Set<Element>();
	if (sheetData) {
		for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
			const t = f.getAttribute("t");
			if ((t !== "array" && t !== "dataTable") || !f.getAttribute("ref")) continue;
			const p = parseRefBody(f.getAttribute("ref")!);
			if (!p || p.r1 === undefined || p.c1 === undefined) continue;
			if (t === "array" && (f.parentNode as Element | null)?.getAttribute("cm")) {
				const anchor = rowAxis ? p.r1 : p.c1;
				if (deleting && anchor >= s.at && anchor <= end && !shiftCell(`${indexToCol(p.c1)}${p.r1}`, s)) orphaned.push({ r1: p.r1, c1: p.c1, r2: p.r2!, c2: p.c2! });
				else if (s.band && bandFateOf(s, f.getAttribute("ref")!) === "cut") {
					// Only the formula's own cell moves: its results are emptied, and filled again from where it lands.
					orphaned.push({ r1: p.r1, c1: p.c1, r2: p.r2!, c2: p.c2! });
					f.setAttribute("ref", `${indexToCol(p.c1)}${p.r1}`);
					kept.add(f.parentNode as Element);
				}
				continue;
			}
			// A data table's block also takes in the row above and the column to its left: its inputs and formulas.
			const table = t === "dataTable" ? 1 : 0;
			if (s.band) {
				const fate = rowAxis ? bandFate(s, p.r1 - table, p.r2!, p.c1 - table, p.c2!) : bandFate(s, p.c1 - table, p.c2!, p.r1 - table, p.r2!);
				if (fate === "cut") throw new StructureError(`That would split ${table ? "a data table" : "an array formula"} at ${f.getAttribute("ref")}. Change it in Excel.`);
				continue;
			}
			const [lo, hi] = rowAxis ? [p.r1 - table, p.r2!] : [p.c1 - table, p.c2!];
			const split = deleting ? (lo < s.at && hi >= s.at) || (lo <= end && hi > end) : lo < s.at && hi >= s.at;
			if (split) throw new StructureError(`That would split ${table ? "a data table" : "an array formula"} at ${f.getAttribute("ref")}. Change it in Excel.`);
		}
	}

	// Pushing data off the end of the sheet isn't allowed; empty cells that are only formatted drop off, as in Excel.
	if (!deleting && sheetData) {
		for (const c of Array.from(sheetData.getElementsByTagNameNS("*", "c"))) {
			const p = parseA1(c.getAttribute("r") ?? "");
			const empty = !first(c, "v") && !first(c, "f") && !first(c, "is");
			const across = p ? (rowAxis ? p.col : p.row) : 0;
			if (s.band && (across < s.band[0] || across > s.band[1])) continue;
			if (p && !empty && (rowAxis ? p.row : p.col) > max - s.count) throw new StructureError(s.band ? "There's no room to shift these cells: the cells they'd push off the end of the sheet have data." : `There's no room to insert ${what}: the sheet's last ${what} have data.`);
		}
	}

	const clearOrphan = (c: Element, row: number, col: number) => {
		if (kept.has(c) || !orphaned.some((o) => row >= o.r1 && row <= o.r2 && col >= o.c1 && col <= o.c2)) return;
		// Keeps its formatting, as Excel does.
		for (const k of Array.from(c.childNodes)) c.removeChild(k);
		c.removeAttribute("t");
		c.removeAttribute("vm");
		c.removeAttribute("cm");
	};
	/** Data tables that lost an input cell: their results are #REF! now. */
	const lost: ReturnType<typeof sqrefRects> = [];
	const shiftCellFormula = (c: Element) => {
		const f = first(c, "f");
		for (const attr of ["ref", "r1", "r2"]) {
			const v = f?.getAttribute(attr);
			if (!f || !v) continue;
			// A data table's r1/r2 name input cells; an array formula's ref is its block.
			const body = attr === "ref" ? shiftRefBody(v, s.axis, s.at, s.count, s.band) : shiftCell(v, s);
			if (body && body !== "#REF!") f.setAttribute(attr, body);
			else if (attr !== "ref") {
				f.setAttribute(attr === "r1" ? "del1" : "del2", "1");
				lost.push(...sqrefRects(f.getAttribute("ref") ?? ""));
			}
		}
	};
	if (sheetData && s.band && rowAxis) {
		// Cells shifting down or up within some columns move between rows; the rows themselves (heights) stay.
		const rows = new Map<number, Element>();
		let lastRow = 0;
		for (const r of children(sheetData, "row")) {
			const n = Number(r.getAttribute("r") ?? lastRow + 1);
			lastRow = n;
			r.setAttribute("r", String(n));
			rows.set(n, r);
		}
		const moving: { cell: Element; row: number; col: number }[] = [];
		for (const [n, r] of rows) {
			let lastCol = 0;
			for (const c of children(r, "c")) {
				const p = parseA1(c.getAttribute("r") ?? "") ?? { row: n, col: lastCol + 1 };
				lastCol = p.col;
				c.setAttribute("r", `${indexToCol(p.col)}${n}`);
				shiftCellFormula(c);
				if (p.col < s.band[0] || p.col > s.band[1] || n < s.at) {
					// A spilled result whose formula went with the shifted cells empties, as in Excel.
					clearOrphan(c, n, p.col);
					continue;
				}
				r.removeChild(c);
				r.removeAttribute("spans");
				const moved = shiftSpan(n, n, s.at, s.count);
				if (!moved || moved[0] > max) continue;
				clearOrphan(c, n, p.col);
				moving.push({ cell: c, row: moved[0], col: p.col });
			}
		}
		for (const m of moving) {
			let r = rows.get(m.row);
			if (!r) {
				r = newElement(doc, "row");
				r.setAttribute("r", String(m.row));
				const next = [...rows.keys()].filter((k) => k > m.row).sort((a, b) => a - b)[0];
				sheetData.insertBefore(r, next === undefined ? null : rows.get(next)!);
				rows.set(m.row, r);
			}
			m.cell.setAttribute("r", `${indexToCol(m.col)}${m.row}`);
			const after = children(r, "c").find((c) => (parseA1(c.getAttribute("r") ?? "")?.col ?? 0) > m.col);
			r.insertBefore(m.cell, after ?? null);
			r.removeAttribute("spans");
		}
	} else if (sheetData) {
		let lastRow = 0;
		for (const r of children(sheetData, "row")) {
			const n = Number(r.getAttribute("r") ?? lastRow + 1);
			lastRow = n;
			if (rowAxis) {
				const moved = shiftSpan(n, n, s.at, s.count);
				if (!moved || moved[0] > max) {
					sheetData.removeChild(r);
					continue;
				}
				r.setAttribute("r", String(moved[0]));
			} else {
				r.removeAttribute("spans"); // optional; recomputed by Excel
			}
			let lastCol = 0;
			for (const c of children(r, "c")) {
				const p = parseA1(c.getAttribute("r") ?? "") ?? { row: n, col: lastCol + 1 };
				lastCol = p.col;
				const moved = shiftCell(`${indexToCol(p.col)}${rowAxis ? p.row : n}`, s);
				const past = moved ? parseA1(moved) : null;
				if (!moved || (past && (rowAxis ? past.row : past.col) > max)) {
					r.removeChild(c);
					continue;
				}
				c.setAttribute("r", moved);
				clearOrphan(c, rowAxis ? p.row : n, p.col);
				shiftCellFormula(c);
			}
		}
	}
	if (lost.length && sheetData) for (const c of Array.from(sheetData.getElementsByTagNameNS("*", "c"))) {
		const at = parseA1(c.getAttribute("r") ?? "");
		if (at && lost.some((t) => at.row >= t.r1 && at.row <= t.r2 && at.col >= t.c1 && at.col <= t.c2)) setError(c, "#REF!");
	}

	// Column widths and formats; cells shifting in a band leave them be.
	if (!rowAxis && !s.band) {
		const cols = first(ws, "cols");
		for (const col of cols ? children(cols, "col") : []) {
			const lo = Number(col.getAttribute("min")), hi = Number(col.getAttribute("max"));
			const moved = shiftSpan(lo, hi, s.at, s.count);
			if (!moved || moved[1] < moved[0] || moved[0] > MAX_COL) {
				cols!.removeChild(col);
				continue;
			}
			col.setAttribute("min", String(moved[0]));
			col.setAttribute("max", String(Math.min(moved[1], MAX_COL)));
		}
		if (cols && !children(cols, "col").length) ws.removeChild(cols);
	}

	const shiftAttr = (el: Element, attr: string, list = false) => {
		const v = el.getAttribute(attr);
		if (!v) return true;
		const moved = list ? shiftSqref(v, s) : shiftRefBody(v, s.axis, s.at, s.count, s.band);
		if (!moved || moved === "#REF!") return false;
		el.setAttribute(attr, moved);
		return true;
	};
	const dropIfGone = (parentName: string, childName: string, attr: string, list = false) => {
		for (const parent of Array.from(ws.getElementsByTagNameNS("*", parentName))) {
			for (const el of children(parent, childName)) if (!shiftAttr(el, attr, list)) parent.removeChild(el);
			if (parent.hasAttribute("count")) parent.setAttribute("count", String(children(parent, childName).length));
			if (!children(parent, childName).length) parent.parentNode?.removeChild(parent);
		}
	};

	if (s.band) {
		// Merges, filters and the like move only whole with the cells, as in Excel.
		for (const [parent, child, attr] of [["mergeCells", "mergeCell", "ref"], ["worksheet", "autoFilter", "ref"]] as const) {
			for (const el of Array.from(ws.getElementsByTagNameNS("*", child))) {
				if (parent === "worksheet" && el.parentNode !== ws) continue;
				if (bandFateOf(s, el.getAttribute(attr) ?? "") === "cut") throw new StructureError(`That would split ${child === "mergeCell" ? "merged cells" : "the filter"} at ${el.getAttribute(attr)}. Change ${child === "mergeCell" ? "them" : "it"} in Excel, or insert or delete whole ${what}.`);
			}
		}
	}
	const dim = first(ws, "dimension");
	if (dim && s.band && sheetData) {
		// Worked out again from the cells, which may now reach further.
		let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
		for (const c of Array.from(sheetData.getElementsByTagNameNS("*", "c"))) {
			const p = parseA1(c.getAttribute("r") ?? "");
			if (!p) continue;
			r1 = Math.min(r1, p.row); r2 = Math.max(r2, p.row); c1 = Math.min(c1, p.col); c2 = Math.max(c2, p.col);
		}
		dim.setAttribute("ref", r2 ? `${indexToCol(c1)}${r1}:${indexToCol(c2)}${r2}` : "A1");
	} else if (dim) {
		const moved = shiftRefBody(dim.getAttribute("ref") ?? "A1", s.axis, s.at, s.count, s.band);
		dim.setAttribute("ref", moved === "#REF!" ? "A1" : moved);
	}
	dropIfGone("mergeCells", "mergeCell", "ref");
	// A merge shrunk to a single cell isn't a merge any more.
	for (const mc of Array.from(ws.getElementsByTagNameNS("*", "mergeCell"))) {
		const p = parseRefBody(mc.getAttribute("ref") ?? "");
		if (p && p.r1 === p.r2 && p.c1 === p.c2) {
			const parent = mc.parentNode as Element;
			parent.removeChild(mc);
			if (parent.hasAttribute("count")) parent.setAttribute("count", String(children(parent, "mergeCell").length));
			if (!children(parent, "mergeCell").length) parent.parentNode?.removeChild(parent);
		}
	}
	dropIfGone("hyperlinks", "hyperlink", "ref");
	dropIfGone("dataValidations", "dataValidation", "sqref", true);
	dropIfGone("ignoredErrors", "ignoredError", "sqref", true);
	dropIfGone("protectedRanges", "protectedRange", "sqref", true);
	shiftScenarios(ws, s);
	for (const cf of children(ws, "conditionalFormatting")) if (!shiftAttr(cf, "sqref", true)) ws.removeChild(cf);
	for (const af of Array.from(ws.getElementsByTagNameNS("*", "autoFilter"))) {
		const p = parseRefBody(af.getAttribute("ref") ?? "");
		// Cells shifted in rows it isn't on leave it as it is.
		if (!rowAxis && p && p.c1 !== undefined && (!s.band || bandFateOf(s, af.getAttribute("ref")!) === "moves")) shiftFilters(children(af, "filterColumn"), s, p.c1);
		if (!shiftAttr(af, "ref")) af.parentNode?.removeChild(af);
	}
	shiftSorts(doc, s);
	// Extension lists (newer conditional formats, validations, sparklines) keep their ranges in sqref elements.
	for (const el of Array.from(ws.getElementsByTagNameNS("*", "sqref"))) {
		const text = el.textContent ?? "";
		const moved = shiftSqref(text, s);
		if (moved || !text) {
			el.textContent = moved;
			continue;
		}
		// Every cell it was for is gone, so it goes too, with whatever that leaves empty.
		let gone = el.parentNode as Element;
		let holder = gone.parentNode as Element | null;
		while (holder && holder !== ws && holder.localName !== "worksheet") {
			holder.removeChild(gone);
			const empty = holder.localName === "extLst" ? !children(holder).length : !holder.getElementsByTagNameNS("*", "sqref").length;
			if (holder.hasAttribute("count")) holder.setAttribute("count", String(children(holder).length));
			if (!empty) break;
			gone = holder;
			holder = gone.parentNode as Element | null;
		}
		if (holder === ws) ws.removeChild(gone);
	}
	// Page breaks, and frozen rows or columns, belong to whole rows and columns.
	if (s.band) return;
	for (const name of [rowAxis ? "rowBreaks" : "colBreaks"]) {
		const breaks = first(ws, name);
		for (const brk of breaks ? children(breaks, "brk") : []) {
			const id = Number(brk.getAttribute("id"));
			const moved = shiftSpan(id + 1, id + 1, s.at, s.count);
			if (!moved) breaks!.removeChild(brk);
			else brk.setAttribute("id", String(moved[0] - 1));
		}
		const left = breaks ? children(breaks, "brk") : [];
		if (breaks && !left.length) ws.removeChild(breaks);
		else if (breaks) for (const [k, n] of [["count", left.length], ["manualBreakCount", left.filter((b) => /^(1|true)$/.test(b.getAttribute("man") ?? "")).length]] as const) if (breaks.hasAttribute(k)) breaks.setAttribute(k, String(n));
	}
	// Frozen rows or columns grow or shrink with what's inserted or deleted among them.
	for (const pane of Array.from(ws.getElementsByTagNameNS("*", "pane"))) {
		const attr = rowAxis ? "ySplit" : "xSplit";
		const split = Number(pane.getAttribute(attr) ?? 0);
		if (!split || !/frozen/.test(pane.getAttribute("state") ?? "")) continue;
		const moved = shiftSpan(1, split, s.at, s.count);
		const n = moved ? moved[1] : 0;
		if (n > 0) pane.setAttribute(attr, String(n));
		else pane.removeAttribute(attr);
	}
	// Where the selection and scroll position were when the file was saved.
	for (const sel of Array.from(ws.getElementsByTagNameNS("*", "selection"))) {
		const active = sel.getAttribute("activeCell");
		if (active) sel.setAttribute("activeCell", shiftCell(active, s) ?? "A1");
		if (sel.getAttribute("sqref") && !shiftAttr(sel, "sqref", true)) sel.setAttribute("sqref", sel.getAttribute("activeCell") ?? "A1");
	}
	for (const el of [...Array.from(ws.getElementsByTagNameNS("*", "pane")), ...Array.from(ws.getElementsByTagNameNS("*", "sheetView"))]) {
		const top = el.getAttribute("topLeftCell");
		if (top) el.setAttribute("topLeftCell", shiftCell(top, s) ?? "A1");
	}
	// Below (and right of) the frozen ones, the first cell is one that isn't; with none left, nothing's frozen.
	for (const pane of Array.from(ws.getElementsByTagNameNS("*", "pane"))) {
		if (!/^frozen/.test(pane.getAttribute("state") ?? "")) continue;
		const y = Number(pane.getAttribute("ySplit") ?? 0), x = Number(pane.getAttribute("xSplit") ?? 0), view = pane.parentNode as Element;
		if (y || x) {
			const from = parseA1(first(ws, "sheetViews") && view.getAttribute("topLeftCell") ? view.getAttribute("topLeftCell")! : "A1") ?? { row: 1, col: 1 }, at = parseA1(pane.getAttribute("topLeftCell") ?? "");
			if (at) pane.setAttribute("topLeftCell", `${indexToCol(Math.max(at.col, from.col + x))}${Math.max(at.row, from.row + y)}`);
			if (y && x) continue;
			// Its other panes are gone, when it had four.
			const want = y ? "bottomLeft" : "topRight", was = pane.getAttribute("activePane") ?? "topLeft", none = (p: string) => p !== want && p !== "topLeft";
			if (none(was)) {
				for (const sel of children(view, "selection")) if (sel.getAttribute("pane") === want) view.removeChild(sel);
				for (const sel of children(view, "selection")) if (sel.getAttribute("pane") === was) sel.setAttribute("pane", want);
				pane.setAttribute("activePane", want);
			}
			for (const sel of children(view, "selection")) if (none(sel.getAttribute("pane") ?? "topLeft")) view.removeChild(sel);
			continue;
		}
		const keep = children(view, "selection").find((sel) => sel.getAttribute("pane") === pane.getAttribute("activePane")) ?? children(view, "selection")[0];
		for (const sel of children(view, "selection")) if (sel !== keep) view.removeChild(sel);
		keep?.removeAttribute("pane");
		view.removeChild(pane);
	}
}

/** What-if scenarios: the cells each one puts its values in, and the result cells they report. */
function shiftScenarios(ws: Element, s: Shift): void {
	const list = first(ws, "scenarios");
	if (!list) return;
	const had = children(list, "scenario");
	for (const sc of had) {
		for (const cell of children(sc, "inputCells")) {
			const moved = shiftCell(cell.getAttribute("r") ?? "", s);
			if (moved) cell.setAttribute("r", moved);
			else sc.removeChild(cell);
		}
		const left = children(sc, "inputCells").length;
		if (!left) list.removeChild(sc);
		else if (sc.hasAttribute("count")) sc.setAttribute("count", String(left));
	}
	const kept = children(list, "scenario");
	if (!kept.length) {
		ws.removeChild(list);
		return;
	}
	// The one picked and the one last shown are named by their place in the list.
	if (kept.length < had.length) for (const a of ["current", "show"]) {
		const at = list.getAttribute(a);
		if (at === null) continue;
		const now = kept.indexOf(had[Number(at)]!);
		if (now < 0) list.removeAttribute(a);
		else list.setAttribute(a, String(now));
	}
	const results = list.getAttribute("sqref");
	if (!results) return;
	const moved = shiftSqref(results, s);
	if (moved) list.setAttribute("sqref", moved);
	else list.removeAttribute("sqref");
}

/** Turns shared formulas into one formula per cell, so each can move on its own. On other sheets, only the groups that refer to the shifted sheet. */
function expandShared(sheetData: Element, onlyReferring: string | null, own: string): void {
	const masters = new Map<string, { formula: string; row: number; col: number }>();
	const refersTo = (formula: string) => {
		if (onlyReferring === null) return true;
		let hit = false;
		mapRefs(formula, (t) => {
			if ((t.sheet ?? own).toLowerCase() === onlyReferring.toLowerCase()) hit = true;
			return t.prefix + t.body;
		});
		return hit;
	};
	for (const r of children(sheetData, "row")) {
		for (const c of children(r, "c")) {
			const f = first(c, "f");
			if (f?.getAttribute("t") !== "shared") continue;
			const si = f.getAttribute("si") ?? "";
			// A file may leave out where its cells are.
			if (!c.getAttribute("r")) nameCells(sheetData);
			const p = parseA1(c.getAttribute("r") ?? "");
			if (!p) continue;
			if (f.textContent && f.getAttribute("ref")) {
				if (!refersTo(f.textContent)) continue;
				masters.set(si, { formula: f.textContent, row: p.row, col: p.col });
			}
			const m = masters.get(si);
			if (!m) continue;
			f.textContent = moveFormula(m.formula, p.row - m.row, p.col - m.col);
			f.removeAttribute("t");
			f.removeAttribute("si");
			f.removeAttribute("ref");
		}
	}
}

/** Moves a pivot table's place on its sheet, or refuses when the inserted or deleted rows or columns cross it. Its
 *  filter fields sit above it: rowPageCount rows of them and a blank row, each filter taking a label and a value cell. */
function shiftPivot(doc: Document, s: Shift, what: string): void {
	const loc = first(doc.documentElement, "location");
	const ref = loc?.getAttribute("ref");
	const p = ref ? parseRefBody(ref) : null;
	if (!loc || !ref || !p || p.r1 === undefined || p.c1 === undefined) throw new StructureError(`This sheet has a pivot table. Insert or delete ${what} in Excel.`);
	const pageRows = Number(loc.getAttribute("rowPageCount") ?? 0);
	const pageCols = Number(loc.getAttribute("colPageCount") ?? 0);
	const top = pageRows > 0 ? Math.max(1, p.r1 - pageRows - 1) : p.r1;
	const right = pageCols > 0 ? Math.max(p.c2!, p.c1 + pageCols * 3 - 2) : p.c2!;
	const [lo, hi] = s.axis === "row" ? [top, p.r2!] : [p.c1, right];
	const [alo, ahi] = s.axis === "row" ? [p.c1, right] : [top, p.r2!];
	const fate = s.band ? bandFate(s, lo, hi, alo, ahi) : null;
	if (fate === "untouched") return;
	const crosses = fate ? fate !== "moves" : s.count > 0 ? s.at > lo && s.at <= hi : !(s.at - s.count - 1 < lo || s.at > hi);
	const name = doc.documentElement.getAttribute("name") ?? "a pivot table";
	if (crosses) throw new StructureError(`That would change part of pivot table ${name}. Insert or delete these ${what} in Excel.`);
	const moved = shiftRefBody(ref, s.axis, s.at, s.count, s.band);
	if (moved !== "#REF!") loc.setAttribute("ref", moved);
}

/** What in the workbook could read a table's columns by name: every part's text (formulas, with XML entities decoded),
 *  the tables pivot tables read by name, and the ids of tables with slicers. */
interface TableUses {
	pivotSources: Set<string>;
	/** Table ids, each with the ids of the columns its slicers filter. */
	slicerTables: Map<string, string[]>;
	/** Table columns deleted, for the formulas that read them. */
	removed: Removed[];
}

/** Columns deleted from a table known by any of `tables` (its name and display name), all in lower case. */
interface Removed {
	/** The table's name as the file has it, for messages. */
	name: string;
	tables: string[];
	cols: string[];
}

/** A table on the shifted sheet. Rows within it grow or shrink it. Columns inserted inside it become new table columns
 *  ("Column1", ...) with their header written, as in Excel; columns deleted from it take their table columns with them,
 *  unless a formula, pivot table or slicer still reads one by name, which is left to Excel. */
function shiftTable(doc: Document, s: Shift, uses: TableUses | null, sheetDoc: Document | null, query: Document | null): void {
	const table = doc.documentElement;
	const ref = table.getAttribute("ref");
	const p = ref ? parseRefBody(ref) : null;
	if (!ref || !p || p.r1 === undefined || p.c1 === undefined) return;
	const name = table.getAttribute("displayName") ?? table.getAttribute("name") ?? "a table";
	const [lo, hi] = s.axis === "row" ? [p.r1, p.r2!] : [p.c1, p.c2!];
	const end = s.at - s.count - 1;
	if (s.axis === "col") {
		const touches = s.count > 0 ? lo < s.at && hi >= s.at : !(end < lo || s.at > hi);
		if (touches) changeTableColumns(doc, s, name, p, uses, sheetDoc, query);
	} else if (s.count < 0) {
		const headers = Number(table.getAttribute("headerRowCount") ?? 1);
		if (headers > 0 && p.r1 >= s.at && p.r1 <= end) throw new StructureError(`That would delete the header row of table ${name}.`);
		const left = shiftSpan(lo, hi, s.at, s.count);
		const totals = Number(table.getAttribute("totalsRowCount") ?? 0);
		const noTotals = totals > 0 && p.r2! >= s.at && p.r2! <= end;
		if (noTotals) table.removeAttribute("totalsRowCount");
		if (!left || left[1] - left[0] + 1 <= headers + (noTotals ? 0 : totals)) throw new StructureError(`That would delete every row of table ${name}.`);
	}
	table.setAttribute("ref", shiftRefBody(ref, s.axis, s.at, s.count, s.band));
	if (s.axis === "row" && s.count > 0 && lo < s.at && hi >= s.at && sheetDoc) fillColumns(table, s, p.c1, sheetDoc);
	for (const af of Array.from(doc.getElementsByTagNameNS("*", "autoFilter"))) {
		const r = af.getAttribute("ref");
		if (r) af.setAttribute("ref", shiftRefBody(r, s.axis, s.at, s.count, s.band));
	}
	shiftSorts(doc, s);
}

/** Before rows go: a table column's formula that would lose a cell it reads with them is written for a row that stays. */
function keepColumns(table: Element, s: Shift, sheetData: Element, own: string): void {
	const p = parseRefBody(table.getAttribute("ref") ?? "");
	const list = table.getElementsByTagNameNS("*", "tableColumns")[0];
	if (!list || p?.r1 === undefined || p.r2 === undefined || p.c1 === undefined) return;
	const top = p.r1 + Number(table.getAttribute("headerRowCount") ?? 1), bottom = p.r2 - Number(table.getAttribute("totalsRowCount") ?? 0), end = s.at - s.count - 1;
	children(list, "tableColumn").forEach((c, i) => {
		const el = first(c, "calculatedColumnFormula"), formula = el?.textContent ?? "";
		if (!el || !formula || moveFormula(formula, 1, 0) === formula || hasRefError(formula) || !hasRefError(shiftFormula(formula, own, s))) return;
		const stays = (row: number) => row >= top && row <= bottom && (row < s.at || row > end);
		// A cell that has it says which row that is. Else it's the table's first.
		for (const r of children(sheetData, "row")) {
			const n = Number(r.getAttribute("r"));
			const cell = stays(n) ? children(r, "c").find((x) => parseA1(x.getAttribute("r") ?? "")?.col === p.c1! + i) : undefined, f = cell && first(cell, "f")?.textContent;
			if (f && moveFormula(formula, firstRow(f) - firstRow(formula), 0) === f) { el.textContent = f; return; }
		}
		for (let n = top; n <= bottom; n++) if (stays(n)) { el.textContent = moveFormula(formula, n - top, 0); return; }
	});
}

/** Gives rows inserted in a table its calculated columns' formulas, as Excel does; their results are worked out after. */
function fillColumns(table: Element, s: Shift, c1: number, sheetDoc: Document): void {
	const sheetData = first(sheetDoc.documentElement, "sheetData");
	const list = table.getElementsByTagNameNS("*", "tableColumns")[0];
	const cols = (list ? children(list, "tableColumn") : []).map((el, i) => ({ col: c1 + i, el: first(el, "calculatedColumnFormula") })).filter((x) => x.el?.textContent);
	const p = parseRefBody(table.getAttribute("ref") ?? "");
	if (!sheetData || !cols.length || !p) return;
	const top = p.r1! + Number(table.getAttribute("headerRowCount") ?? 1), bottom = p.r2! - Number(table.getAttribute("totalsRowCount") ?? 0);
	// The columns' cells already there, the ones above the new rows first, nearest first.
	const old = new Map<number, { row: number; cell: Element }[]>(cols.map((x) => [x.col, []]));
	for (const r of children(sheetData, "row")) {
		const n = Number(r.getAttribute("r"));
		if (n < top || n > bottom) continue;
		for (const cell of children(r, "c")) old.get(parseA1(cell.getAttribute("r") ?? "")?.col ?? 0)?.push({ row: n, cell });
	}
	const styles = columnStyles(sheetDoc.documentElement);
	for (const { col, el } of cols) {
		const near = old.get(col)!.sort((a, b) => Number(a.row > s.at) - Number(b.row > s.at) || Math.abs(a.row - s.at) - Math.abs(b.row - s.at));
		// The column's formula doesn't say which row its relative references are written for: a cell that has it does.
		const formula = el!.textContent, fixed = moveFormula(formula, 1, 0) === formula;
		const like = near.find(({ cell }) => {
			const f = first(cell, "f")?.textContent;
			return f && (fixed ? f === formula : moveFormula(formula, firstRow(f) - firstRow(formula), 0) === f);
		});
		if (!fixed && !like) continue;
		for (let row = s.at; row < s.at + s.count; row++) {
			const ref = `${indexToCol(col)}${row}`;
			const c = findOrCreateCell(sheetDoc, sheetData, row, col, ref, false, styles)!;
			const style = (like ?? near[0])?.cell.getAttribute("s");
			if (style) c.setAttribute("s", style);
			const f = newElement(sheetDoc, "f");
			f.textContent = fixed ? formula : moveFormula(first(like!.cell, "f")!.textContent, row - like!.row, 0);
			if (el!.getAttribute("array") === "1") {
				f.setAttribute("t", "array");
				f.setAttribute("ref", ref);
			}
			c.appendChild(f);
		}
	}
}

/** The first relative row a formula's references name, or 0. */
export function firstRow(formula: string): number {
	let row = 0;
	mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		row ||= p?.r1 !== undefined && !p.abs.r1 ? p.r1 : p?.r2 !== undefined && !p.abs.r2 ? p.r2 : 0;
		return t.prefix + t.body;
	});
	return row;
}

/** Sorts remembered with a table or filter: their ranges move, and a sort on deleted cells is dropped. */
function shiftSorts(doc: Document, s: Shift): void {
	for (const ss of Array.from(doc.getElementsByTagNameNS("*", "sortState"))) {
		for (const sc of Array.from(ss.getElementsByTagNameNS("*", "sortCondition"))) {
			const m = shiftRefBody(sc.getAttribute("ref") ?? "", s.axis, s.at, s.count, s.band);
			if (m === "#REF!") ss.removeChild(sc);
			else if (sc.getAttribute("ref")) sc.setAttribute("ref", m);
		}
		const m = ss.getAttribute("ref") ? shiftRefBody(ss.getAttribute("ref")!, s.axis, s.at, s.count, s.band) : "#REF!";
		if (m === "#REF!" || !ss.getElementsByTagNameNS("*", "sortCondition").length) ss.parentNode?.removeChild(ss);
		else ss.setAttribute("ref", m);
	}
}

/** Renumbers filters, which are counted from 0 at the first filtered column (`first`), after columns are inserted or deleted. */
function shiftFilters(filters: Element[], s: Shift, first: number): void {
	for (const f of filters) {
		const col = first + Number(f.getAttribute("colId"));
		const moved = shiftSpan(col, col, s.at, s.count);
		const start = shiftSpan(first, MAX_COL, s.at, s.count)?.[0] ?? first;
		if (!moved) f.parentNode?.removeChild(f);
		else f.setAttribute("colId", String(moved[0] - start));
	}
}

/** Adds or removes table columns for sheet columns inserted or deleted inside the table whose range is `p`. */
function changeTableColumns(doc: Document, s: Shift, name: string, p: { r1?: number; c1?: number; c2?: number }, uses: TableUses | null, sheetDoc: Document | null, query: Document | null): void {
	const table = doc.documentElement;
	const refuse = (why: string) => new StructureError(`${why} Change the columns of table ${name} in Excel.`);
	const list = table.getElementsByTagNameNS("*", "tableColumns")[0];
	const cols = list ? children(list, "tableColumn") : [];
	if (!list || cols.length !== p.c2! - p.c1! + 1) throw refuse("This table's column list doesn't match its range.");
	// A query fills its table's columns by their ids, listed in the query table's fields.
	const refresh = query ? first(query.documentElement, "queryTableRefresh") : null;
	const fieldList = refresh ? first(refresh, "queryTableFields") : null;
	if (table.getAttribute("tableType") === "queryTable" && !fieldList) throw refuse("This table's query doesn't list its columns.");
	// Pivot tables reading the table keep what they last read until refreshed, as in Excel. A slicer filters one column,
	// by its id, which stays as columns come and go; only deleting that column would leave the slicer without one.
	const slicing = uses?.slicerTables.get(table.getAttribute("id") ?? "") ?? [];
	// Filters on the table's columns, numbered from 0 at its first column.
	const filters = Array.from(doc.getElementsByTagNameNS("*", "filterColumn")).filter((f) => (f.parentNode as Element | null)?.localName === "autoFilter");
	if (s.count < 0) {
		const from = Math.max(s.at, p.c1!) - p.c1!, to = Math.min(s.at - s.count - 1, p.c2!) - p.c1!;
		if (from === 0 && to === cols.length - 1) throw new StructureError(`That would delete every column of table ${name}.`);
		const gone = cols.slice(from, to + 1);
		const sliced = gone.find((c) => slicing.includes(c.getAttribute("id") ?? ""));
		if (sliced) throw new SlicedColumn(refuse(`A slicer filters its column "${columnName(sliced)}".`).message, table.getAttribute("id") ?? "", sliced.getAttribute("id") ?? "");
		for (const col of gone) list.removeChild(col);
		if (refresh && fieldList) dropQueryFields(refresh, fieldList, gone.map((c) => c.getAttribute("id") ?? ""));
		const tables = [table.getAttribute("name"), table.getAttribute("displayName")].filter((n): n is string => !!n).map((n) => n.toLowerCase());
		uses?.removed.push({ name, tables, cols: gone.map((c) => columnName(c).toLowerCase()) });
	} else {
		const at = s.at - p.c1!;
		const taken = new Set(cols.map((c) => columnName(c).toLowerCase()));
		let id = Math.max(0, ...cols.map((c) => Number(c.getAttribute("id")) || 0));
		let n = 1;
		const headerRow = Number(table.getAttribute("headerRowCount") ?? 1) > 0 ? p.r1! : null;
		for (let k = 0; k < s.count; k++) {
			while (taken.has(`column${n}`)) n++;
			const colName = `Column${n}`;
			taken.add(colName.toLowerCase());
			const col = doc.createElementNS(table.namespaceURI, "tableColumn");
			col.setAttribute("id", String(++id));
			col.setAttribute("name", colName);
			list.insertBefore(col, cols[at] ?? null);
			if (refresh && fieldList) addQueryField(refresh, fieldList, String(id), colName);
			if (headerRow !== null && sheetDoc) setHeaderCell(sheetDoc, headerRow, s.at + k, colName, s.at - 1);
		}
	}
	shiftFilters(filters, s, p.c1!);
	list.setAttribute("count", String(children(list, "tableColumn").length));
}

/** A column added to a query's table: one the query doesn't fill, as Excel adds it. */
function addQueryField(refresh: Element, list: Element, columnId: string, name: string): void {
	const fields = children(list, "queryTableField");
	const id = Number(refresh.getAttribute("nextId")) || Math.max(0, ...fields.map((f) => Number(f.getAttribute("id")) || 0)) + 1;
	const field = list.ownerDocument.createElementNS(list.namespaceURI, "queryTableField");
	field.setAttribute("id", String(id));
	field.setAttribute("name", name);
	field.setAttribute("dataBound", "0");
	field.setAttribute("tableColumnId", columnId);
	list.appendChild(field);
	list.setAttribute("count", String(fields.length + 1));
	refresh.setAttribute("nextId", String(id + 1));
}

/** Columns deleted from a query's table. One the query filled is listed as deleted, so refreshing doesn't bring it back. */
function dropQueryFields(refresh: Element, list: Element, columnIds: string[]): void {
	const doc = list.ownerDocument;
	const deleted: string[] = [];
	for (const f of children(list, "queryTableField")) {
		if (!columnIds.includes(f.getAttribute("tableColumnId") ?? "")) continue;
		list.removeChild(f);
		if (f.getAttribute("dataBound") !== "0" && f.getAttribute("name")) deleted.push(f.getAttribute("name")!);
	}
	list.setAttribute("count", String(children(list, "queryTableField").length));
	if (!deleted.length) return;
	let del = first(refresh, "queryTableDeletedFields");
	if (!del) {
		del = doc.createElementNS(list.namespaceURI, "queryTableDeletedFields");
		refresh.insertBefore(del, list.nextSibling);
	}
	for (const name of deleted) {
		const d = doc.createElementNS(list.namespaceURI, "deletedField");
		d.setAttribute("name", name);
		del.appendChild(d);
	}
	del.setAttribute("count", String(children(del, "deletedField").length));
}

/** A formula with each structured reference to a deleted table column ("Sales[Qty]", "Sales[[#This Row],[Qty]]",
 *  "Sales[@Qty]") replaced by #REF!, as Excel does. A reference to a span of columns ("Sales[[Qty]:[Total]]") whose end is
 *  deleted is refused: Excel shrinks some, and Ingot can't be sure how. A span that only loses columns inside it is unchanged. */
export function dropColumnRefs(formula: string, removed: Removed[]): string {
	let out = "";
	let i = 0;
	while (i < formula.length) {
		const ch = formula[i]!;
		// Text in quotes, and quoted sheet names, are copied as they are.
		if (ch === '"' || ch === "'") {
			let j = i + 1;
			while (j < formula.length) {
				if (formula[j] === ch) {
					if (formula[j + 1] === ch) j += 2;
					else break;
				} else j++;
			}
			out += formula.slice(i, j + 1);
			i = j + 1;
			continue;
		}
		const name = nameAt(formula, i);
		if (!name) {
			out += ch;
			i++;
			continue;
		}
		const end = i + name.length;
		// Any table's brackets are skipped whole, so a ' in them isn't taken for a quote.
		const close = formula[end] === "[" ? closingBracket(formula, end) : -1;
		if (close < 0) {
			out += name;
			i = end;
			continue;
		}
		const whole = formula.slice(i, close + 1);
		const table = formula[i - 1] !== "!" ? removed.find((r) => r.tables.includes(name.toLowerCase())) : undefined;
		if (!table) {
			out += whole;
			i = close + 1;
			continue;
		}
		const items = refItems(formula.slice(end + 1, close));
		const cols = items.filter((it) => !it.special);
		const hit = cols.find((it) => table.cols.includes(it.name.toLowerCase()));
		if (!hit) out += whole;
		else if (cols.length > 1 && items.some((it) => it.span)) {
			const ends = [cols[0]!, cols[cols.length - 1]!];
			if (ends.some((it) => table.cols.includes(it.name.toLowerCase()))) throw new StructureError(`A formula reads a span of table ${name}'s columns ending at "${hit.name}" (${whole}). Change the columns of table ${name} in Excel.`);
			out += whole;
		} else out += "#REF!";
		i = close + 1;
	}
	return out;
}

/** A name as a formula writes it: a table, function, defined name or cell, in any script. */
const NAME = /[\p{L}_\\][\p{L}\p{N}_.\\]*/uy;
const nameAt = (s: string, i: number) => {
	NAME.lastIndex = i;
	return NAME.exec(s)?.[0];
};

/** Whether `text` (a part of the file) still names a deleted table column: by its table, or bare as "[Qty]" or "[@Qty]",
 *  which a formula inside the table may write. Another table's column of the same name doesn't count. */
function stillNamed(text: string, removed: Removed[]): Removed | undefined {
	// Quick out: most parts never mention any of the columns.
	if (!removed.some((r) => r.cols.some((col) => namedInFormula(text, col)))) return undefined;
	const rest: string[] = [];
	let from = 0;
	for (let i = 0; i < text.length;) {
		const name = nameAt(text, i);
		if (!name) {
			i++;
			continue;
		}
		const end = i + name.length;
		const close = text[end] === "[" ? closingBracket(text, end) : -1;
		if (close >= 0 && !removed.some((r) => r.tables.includes(name.toLowerCase()))) {
			rest.push(text.slice(from, i), " ");
			from = i = close + 1;
		} else i = end;
	}
	rest.push(text.slice(from));
	const left = rest.join("");
	return removed.find((r) => r.cols.some((col) => namedInFormula(left, col)));
}

/** The index of the "]" closing the "[" at `open`, where ' escapes the next character; -1 if there's none. */
function closingBracket(s: string, open: number): number {
	let depth = 0;
	for (let i = open; i < s.length; i++) {
		const c = s[i];
		if (c === "'") i++;
		else if (c === "[") depth++;
		else if (c === "]" && --depth === 0) return i;
	}
	return -1;
}

/** The parts of a structured reference's brackets: "Qty", "@Qty", "@[Qty]", "[#This Row],[Qty]" or "[Qty]:[Total]",
 *  each part unescaped, whether it's a special item ("#This Row", "#Headers"; a column's "#" is escaped as "'#") and
 *  whether a ":" came before it. */
function refItems(inner: string): { name: string; special: boolean; span: boolean }[] {
	let body = inner.trim();
	const unescape = (x: string) => x.replace(/'(.)/g, "$1");
	if (body.startsWith("@")) body = body.slice(1).trim();
	if (!body.startsWith("[")) return [{ name: unescape(body), special: body.startsWith("#"), span: false }];
	const items: { name: string; special: boolean; span: boolean }[] = [];
	let span = false;
	for (let i = 0; i < body.length; i++) {
		const c = body[i];
		if (c === ":") span = true;
		else if (c === ",") span = false;
		else if (c === "[") {
			const close = closingBracket(body, i);
			if (close < 0) break;
			const raw = body.slice(i + 1, close);
			items.push({ name: unescape(raw), special: raw.startsWith("#"), span });
			span = false;
			i = close;
		}
	}
	return items;
}

/** Whether a formula might read a table column called `name`: "[name]" or "[@name]" as Excel writes a structured
 *  reference, with ' escaping [ ] # and '. Any table's and any text's mention counts, so this errs towards refusing. */
function namedInFormula(text: string, name: string): boolean {
	const escaped = name.replace(/['[\]#]/g, "'$&").toLowerCase();
	const lower = text.toLowerCase();
	return lower.includes(`[${escaped}]`) || lower.includes(`[@${escaped}]`);
}

/** Writes a new table column's name into its header cell, styled like the header to its left. */
function setHeaderCell(sheetDoc: Document, rowNum: number, col: number, text: string, leftCol: number): void {
	const sheetData = first(sheetDoc.documentElement, "sheetData");
	if (!sheetData) return;
	const ns = sheetDoc.documentElement.namespaceURI;
	const rows = children(sheetData, "row");
	let rowEl = rows.find((r) => Number(r.getAttribute("r")) === rowNum);
	if (!rowEl) {
		rowEl = sheetDoc.createElementNS(ns, "row");
		rowEl.setAttribute("r", String(rowNum));
		sheetData.insertBefore(rowEl, rows.find((r) => Number(r.getAttribute("r")) > rowNum) ?? null);
	}
	const cells = children(rowEl, "c");
	const colOf = (c: Element) => parseA1(c.getAttribute("r") ?? "")?.col ?? 0;
	const old = cells.find((c) => colOf(c) === col);
	if (old) rowEl.removeChild(old);
	const c = sheetDoc.createElementNS(ns, "c");
	c.setAttribute("r", `${indexToCol(col)}${rowNum}`);
	const style = (old ?? cells.find((x) => colOf(x) === leftCol))?.getAttribute("s");
	if (style) c.setAttribute("s", style);
	c.setAttribute("t", "inlineStr");
	const is = sheetDoc.createElementNS(ns, "is");
	const t = sheetDoc.createElementNS(ns, "t");
	t.textContent = text;
	is.appendChild(t);
	c.appendChild(is);
	rowEl.insertBefore(c, cells.find((x) => x !== old && colOf(x) > col) ?? null);
	// The row's spans (a hint of its first and last columns) may no longer cover the new cell; they're optional.
	rowEl.removeAttribute("spans");
}

const decodeXml = (s: string) => s.replace(/&(lt|gt|quot|apos|amp);/g, (_m, e: string) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" })[e]!);

/** Notes' boxes in the legacy drawing: each records its cell (x:Row, x:Column, 0-based) and its corners (x:Anchor). */
function shiftVml(xml: string, s: Shift): string {
	const rowAxis = s.axis === "row";
	const move0 = (n: number) => {
		const moved = shiftSpan(n + 1, n + 1, s.at, s.count);
		return moved ? moved[0] - 1 : null;
	};
	return xml.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (shape) => {
		const r = /<x:Row>(\d+)<\/x:Row>/.exec(shape), c = /<x:Column>(\d+)<\/x:Column>/.exec(shape);
		if (!r || !c) return shape;
		const across = Number(rowAxis ? c[1] : r[1]) + 1;
		if (s.band && (across < s.band[0] || across > s.band[1])) return shape;
		const moved = move0(Number(rowAxis ? r[1] : c[1]));
		if (moved === null) return "";
		let out = rowAxis ? shape.replace(/<x:Row>\d+<\/x:Row>/, `<x:Row>${moved}</x:Row>`) : shape.replace(/<x:Column>\d+<\/x:Column>/, `<x:Column>${moved}</x:Column>`);
		out = out.replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (m, body: string) => {
			const n = body.split(",").map((x) => Number(x.trim()));
			if (n.length !== 8 || n.some(Number.isNaN)) return m;
			// LeftColumn, LeftOffset, TopRow, TopOffset, RightColumn, RightOffset, BottomRow, BottomOffset
			for (const i of rowAxis ? [2, 6] : [0, 4]) n[i] = Math.max(0, n[i]! >= s.at - 1 ? n[i]! + s.count : n[i]!);
			return `<x:Anchor>${n.join(", ")}</x:Anchor>`;
		});
		return out;
	});
}

/** Pictures and charts anchored to cells (0-based col and row in xdr:from and xdr:to). */
function shiftAnchors(doc: Document, s: Shift): void {
	const name = s.axis === "row" ? "row" : "col";
	const across = s.axis === "row" ? "col" : "row";
	// With a band, only what lies wholly within its columns (or rows) moves with the cells, as in Excel.
	const outside = (corner: Element): boolean => {
		if (!s.band) return false;
		const anchor = corner.parentNode as Element | null;
		const from = anchor ? children(anchor, "from")[0] : undefined, to = anchor ? children(anchor, "to")[0] : undefined;
		const a = Number(from ? children(from, across)[0]?.textContent : NaN);
		if (Number.isNaN(a)) return true;
		let b = to ? Number(children(to, across)[0]?.textContent) : a;
		// Ending at the very start of a column or row is ending at the one before it.
		if (to && Number(children(to, `${across}Off`)[0]?.textContent ?? 0) === 0 && b > a) b--;
		return a + 1 < s.band[0] || b + 1 > s.band[1];
	};
	// Anchors inside deleted rows close up onto the first row after them.
	const moved = (n: number) => (shiftSpan(n + 1, n + 1, s.at, s.count)?.[0] ?? s.at) - 1;
	for (const kind of ["twoCellAnchor", "oneCellAnchor"]) {
		for (const anchor of Array.from(doc.getElementsByTagNameNS("*", kind))) {
			// "Don't move or size with cells".
			const editAs = anchor.getAttribute("editAs");
			if (editAs === "absolute") continue;
			const [from, to] = ["from", "to"].map((corner) => {
				const el = children(anchor, corner)[0], pos = el && !outside(el) ? children(el, name)[0] : undefined;
				const n = pos?.textContent ? Number(pos.textContent) : NaN;
				return pos && !Number.isNaN(n) ? { pos, n } : null;
			});
			// "Move but don't size with cells", as pictures are placed: both corners go as far as the first.
			const by = from ? moved(from.n) - from.n : 0;
			if (to) to.pos.textContent = String(editAs === "oneCell" && from ? to.n + by : moved(to.n));
			if (from) from.pos.textContent = String(from.n + by);
		}
	}
}

function children(el: Element, name?: string): Element[] {
	const out: Element[] = [];
	for (let n = el.firstChild; n; n = n.nextSibling) {
		if (n.nodeType === 1 && (!name || (n as Element).localName === name)) out.push(n as Element);
	}
	return out;
}

function first(el: Element, name: string): Element | undefined {
	return children(el, name)[0];
}

/** Freezes the rows above and the columns left of a cell (0 and 0 unfreezes), as View › Freeze Panes does. */
export async function setFrozen(data: ArrayBuffer | Uint8Array, sheetName: string, rows: number, cols: number, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name, entry) => entry.dir || names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
	const read = async (path: string) => {
		const name = names.get(path.toLowerCase());
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	const relsOf = async (part: string) => {
		const xml = await read(relsPath(part));
		return xml ? Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship")).map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	const wbPath = (await relsOf("")).find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wbXml = await read(wbPath);
	if (!wbXml) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const wbRels = await relsOf(wbPath);
	const sheetEl = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "sheet")).find((el) => (el.getAttribute("name") ?? "").toLowerCase() === sheetName.toLowerCase());
	const rid = sheetEl?.getAttributeNS(NS_REL, "id") ?? sheetEl?.getAttribute("r:id");
	const path = wbRels.find((r) => r.id === rid)?.target;
	const xml = path ? await read(path) : null;
	if (!path || xml === null) throw new StructureError(`No worksheet named "${sheetName}".`);
	const doc = parseXml(xml);
	const ws = doc.documentElement;
	let views = first(ws, "sheetViews");
	if (!views) {
		views = newElement(doc, "sheetViews");
		const before = ["sheetFormatPr", "cols", "sheetData"].map((n) => first(ws, n)).find(Boolean) ?? null;
		ws.insertBefore(views, before);
	}
	let view = first(views, "sheetView");
	if (!view) {
		view = newElement(doc, "sheetView");
		view.setAttribute("workbookViewId", "0");
		views.appendChild(view);
	}
	// The pane and the selections that belong to it are rebuilt.
	for (const el of children(view)) if (el.localName === "pane" || el.localName === "selection" || el.localName === "pivotSelection") view.removeChild(el);
	if (rows > 0 || cols > 0) {
		const pane = newElement(doc, "pane");
		if (cols > 0) pane.setAttribute("xSplit", String(cols));
		if (rows > 0) pane.setAttribute("ySplit", String(rows));
		pane.setAttribute("topLeftCell", `${indexToCol(cols + 1)}${rows + 1}`);
		const active = rows > 0 && cols > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
		pane.setAttribute("activePane", active);
		pane.setAttribute("state", "frozen");
		view.insertBefore(pane, view.firstChild);
		const sel = newElement(doc, "selection");
		sel.setAttribute("pane", active);
		sel.setAttribute("activeCell", `${indexToCol(cols + 1)}${rows + 1}`);
		sel.setAttribute("sqref", `${indexToCol(cols + 1)}${rows + 1}`);
		pane.parentNode!.insertBefore(sel, pane.nextSibling);
	}
	zip.file(names.get(path.toLowerCase()) ?? path, serialize(doc));
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** The cells a conditional format's or validation's formula belongs to: the sqref of the element around it. */
function ruleSqref(el: Element): string {
	for (let n: Node | null = el.parentNode; n && n.nodeType === 1; n = n.parentNode) {
		const e = n as Element;
		const attr = e.getAttribute("sqref");
		if (attr) return attr;
		const child = children(e).find((c) => c.localName === "sqref");
		if (child?.textContent) return child.textContent;
	}
	return "";
}

/** A rule's formula, written for the top left of all of `sqref`, rewritten for the cell that is its top left after
 *  `s` (the same cell unless the shift deletes it), still in the sheet's cells before the shift. */
export function reanchor(formula: string, sqref: string, s: Shift, own: string): string {
	const was = sqrefRects(sqref), now = sqrefRects(shiftSqref(sqref, s));
	if (!was.length || !now.length) return shiftFormula(formula, own, s);
	const { row: wasR, col: wasC } = originOf(was), { row: nowR, col: nowC } = originOf(now);
	if (s.count > 0) {
		// Inserting keeps the old top-left: shift, then move from where it went to the new top-left.
		const went = shiftCell(`${indexToCol(wasC)}${wasR}`, s);
		const wp = went ? parseA1(went) : null;
		const moved = (v: number, axis: Shift["axis"]) => (wp ? (axis === "row" ? wp.row : wp.col) : axis === s.axis && v >= s.at ? v + s.count : v);
		const shifted = shiftRule(formula, own, s, { row: wasR, col: wasC }, { row: moved(wasR, "row"), col: moved(wasC, "col") });
		const dRow = nowR - moved(wasR, "row"), dCol = nowC - moved(wasC, "col");
		return dRow || dCol ? moveFormula(shifted, dRow, dCol, true) : shifted;
	}
	// Deleting may remove it: move to the cell that becomes the new top-left, then shift.
	const inBand = !s.band || ((s.axis === "row" ? nowC : nowR) >= s.band[0] && (s.axis === "row" ? nowC : nowR) <= s.band[1]);
	const back = (v: number) => (inBand && v >= s.at ? v - s.count : v);
	const dRow = (s.axis === "row" ? back(nowR) : nowR) - wasR, dCol = (s.axis === "col" ? back(nowC) : nowC) - wasC;
	return shiftRule(formula, own, s, { row: wasR, col: wasC }, { row: nowR, col: nowC }, { row: dRow, col: dCol });
}
