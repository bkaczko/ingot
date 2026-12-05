// Inserts and deletes whole rows and columns in an .xlsx file, as Excel does: cells below or to the right move, and every
// reference to them follows (formulas on every sheet, defined names, merged cells, links, conditional formats, data
// validations, filters, tables, comments, pictures and chart ranges). Changes Excel itself refuses, or that Ingot can't
// make safely (cutting through an array formula, a table's columns or a pivot table), are refused with a reason.
import JSZip from "jszip";
import { indexToCol, parseA1, relsPath, resolveTarget, shiftFormula as moveRelative } from "./xlsx";
import { MAX_COL, MAX_ROW, Shift, mapRefs, parseRefBody, shiftCell, shiftFormula, shiftRefBody, shiftSpan, shiftSqref } from "./refs";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;

export class StructureError extends Error {}

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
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

export async function shiftStructure(data: ArrayBuffer | Uint8Array, s: Shift, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	if (!s.count) throw new StructureError("Nothing to insert or delete.");
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name) => names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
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
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.pivotTable))) {
		const doc = await load(r.target);
		if (doc) shiftPivot(doc, shift, what);
	}

	// Every worksheet: formulas pointing into the shifted sheet move along.
	for (const sh of sheets) {
		const doc = await load(sh.path);
		if (!doc) continue;
		const own = sh.name;
		const isTarget = sh === target;
		const sheetData = first(doc.documentElement, "sheetData");
		if (sheetData) {
			expandShared(sheetData, isTarget ? null : sheetName, own);
			for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
				if (!f.textContent) continue;
				const moved = shiftFormula(f.textContent, own, shift);
				if (moved === f.textContent) continue;
				f.textContent = moved;
				// A formula that lost what it pointed at shows #REF!, as in Excel, until something recalculates it.
				if (hasRefError(moved) && f.parentNode) setError(f.parentNode as Element, "#REF!");
			}
		}
		// Conditional formats and validations elsewhere may refer to this sheet too.
		for (const name of ["formula", "formula1", "formula2"]) {
			for (const el of Array.from(doc.getElementsByTagNameNS("*", name))) {
				if (el.textContent) el.textContent = shiftFormula(el.textContent, own, shift);
			}
		}
		for (const el of Array.from(doc.getElementsByTagNameNS("*", "f"))) {
			// Formulas in extension lists (x14 conditional formats and validations) name their sheet.
			if (el.parentNode && (el.parentNode as Element).localName !== "c" && el.textContent) el.textContent = shiftFormula(el.textContent, own, shift);
		}
		if (isTarget) shiftSheet(doc, shift, what, max);
	}

	// Defined names (print areas, named ranges) always name their sheet.
	for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) {
		if (el.textContent) el.textContent = shiftFormula(el.textContent, "\u0000", shift);
	}

	// Tables on the sheet.
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.table))) {
		const doc = await load(r.target);
		if (doc) shiftTable(doc, shift, what);
	}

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
		if (xml) setText(zip, find(r.target) ?? r.target, shiftVml(xml, shift));
	}

	// Pictures and charts placed on the sheet, and the ranges charts plot.
	for (const r of sheetRels.filter((x) => x.type.endsWith(REL.drawing))) {
		const doc = await load(r.target);
		if (doc) shiftAnchors(doc, shift);
	}
	for (const [path, name] of names) {
		if (!/^xl\/charts\/chart[^/]*\.xml$/.test(path) && !/^xl\/chartsheets\//.test(path)) continue;
		const doc = await load(name);
		if (!doc) continue;
		for (const f of Array.from(doc.getElementsByTagNameNS("*", "f"))) {
			if (f.textContent) f.textContent = shiftFormula(f.textContent, "\u0000", shift);
		}
	}

	// Pivot tables elsewhere that read from this sheet.
	for (const [path, name] of names) {
		if (!/^xl\/pivotcache\/pivotcachedefinition[^/]*\.xml$/.test(path)) continue;
		const doc = await load(name);
		for (const src of doc ? Array.from(doc.getElementsByTagNameNS("*", "worksheetSource")) : []) {
			if ((src.getAttribute("sheet") ?? "").toLowerCase() !== sheetName.toLowerCase() || !src.getAttribute("ref")) continue;
			const moved = shiftRefBody(src.getAttribute("ref")!, shift.axis, shift.at, shift.count);
			if (moved === "#REF!") throw new StructureError(`A pivot table reads the ${what} being deleted. Change it in Excel.`);
			// Each column of the source is one of the pivot table's fields; adding or taking one away is Excel's job.
			const width = (ref: string) => { const p = parseRefBody(ref); return p && p.c1 !== undefined ? p.c2! - p.c1 : null; };
			if (shift.axis === "col" && width(moved) !== width(src.getAttribute("ref")!)) throw new StructureError("A pivot table reads these columns. Insert or delete them in Excel.");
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
		calcPr = wb.createElementNS(NS_MAIN, "calcPr");
		const after = wb.getElementsByTagNameNS("*", "definedNames")[0] ?? wb.getElementsByTagNameNS("*", "sheets")[0];
		if (after?.nextSibling) after.parentNode!.insertBefore(calcPr, after.nextSibling);
		else wb.documentElement.appendChild(calcPr);
	}
	calcPr.setAttribute("fullCalcOnLoad", "1");

	for (const [key, doc] of docs) setText(zip, find(key) ?? key, serialize(doc));
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

const hasRefError = (formula: string) => formula.split('"').some((part, i) => i % 2 === 0 && part.includes("#REF!"));

/** Saves an error as a formula cell's result. */
function setError(c: Element, error: string): void {
	for (const v of children(c, "v")) c.removeChild(v);
	c.setAttribute("t", "e");
	const v = c.ownerDocument.createElementNS(NS_MAIN, "v");
	v.textContent = error;
	c.appendChild(v);
}

function setText(zip: JSZip, name: string, text: string): void {
	zip.file(name, text);
}

/** The shifted sheet itself: its cells, rows, column widths, and everything placed by address. */
function shiftSheet(doc: Document, s: Shift, what: string, max: number): void {
	const ws = doc.documentElement;
	const sheetData = first(ws, "sheetData");
	const rowAxis = s.axis === "row";
	const deleting = s.count < 0;
	const end = s.at - s.count - 1;

	// Array formulas and data tables fill a block that can't be split, as in Excel.
	if (sheetData) {
		for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
			const t = f.getAttribute("t");
			if ((t !== "array" && t !== "dataTable") || !f.getAttribute("ref")) continue;
			const p = parseRefBody(f.getAttribute("ref")!);
			if (!p || p.r1 === undefined || p.c1 === undefined) continue;
			// A data table's block also takes in the row above and the column to its left: its inputs and formulas.
			const table = t === "dataTable" ? 1 : 0;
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
			if (p && !empty && (rowAxis ? p.row : p.col) > max - s.count) throw new StructureError(`There's no room to insert ${what}: the sheet's last ${what} have data.`);
		}
	}

	if (sheetData) {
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
				const f = first(c, "f");
				for (const attr of ["ref", "r1", "r2"]) {
					const v = f?.getAttribute(attr);
					if (!f || !v) continue;
					// A data table's r1/r2 name input cells; an array formula's ref is its block.
					const body = attr === "ref" ? shiftRefBody(v, s.axis, s.at, s.count) : shiftCell(v, s);
					if (body && body !== "#REF!") f.setAttribute(attr, body);
				}
			}
		}
	}

	// Column widths and formats.
	if (!rowAxis) {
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
		const moved = list ? shiftSqref(v, s) : shiftRefBody(v, s.axis, s.at, s.count);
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

	const dim = first(ws, "dimension");
	if (dim) {
		const moved = shiftRefBody(dim.getAttribute("ref") ?? "A1", s.axis, s.at, s.count);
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
	for (const cf of children(ws, "conditionalFormatting")) if (!shiftAttr(cf, "sqref", true)) ws.removeChild(cf);
	for (const af of Array.from(ws.getElementsByTagNameNS("*", "autoFilter"))) {
		if (!shiftAttr(af, "ref")) af.parentNode?.removeChild(af);
	}
	// Extension lists (newer conditional formats, validations, sparklines) keep their ranges in sqref elements.
	for (const el of Array.from(ws.getElementsByTagNameNS("*", "sqref"))) {
		const text = el.textContent ?? "";
		const moved = shiftSqref(text, s);
		el.textContent = moved || text;
	}
	// Page breaks.
	for (const name of [rowAxis ? "rowBreaks" : "colBreaks"]) {
		const breaks = first(ws, name);
		for (const brk of breaks ? children(breaks, "brk") : []) {
			const id = Number(brk.getAttribute("id"));
			const moved = shiftSpan(id + 1, id + 1, s.at, s.count);
			if (!moved) breaks!.removeChild(brk);
			else brk.setAttribute("id", String(moved[0] - 1));
		}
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
			const p = parseA1(c.getAttribute("r") ?? "");
			if (!p) continue;
			if (f.textContent && f.getAttribute("ref")) {
				if (!refersTo(f.textContent)) continue;
				masters.set(si, { formula: f.textContent, row: p.row, col: p.col });
			}
			const m = masters.get(si);
			if (!m) continue;
			f.textContent = moveRelative(m.formula, p.row - m.row, p.col - m.col);
			f.removeAttribute("t");
			f.removeAttribute("si");
			f.removeAttribute("ref");
		}
	}
}

/** A table on the shifted sheet: rows within it grow or shrink it; columns may only move it, not cut through it. */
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
	const crosses = s.count > 0 ? s.at > lo && s.at <= hi : !(s.at - s.count - 1 < lo || s.at > hi);
	const name = doc.documentElement.getAttribute("name") ?? "a pivot table";
	if (crosses) throw new StructureError(`That would change part of pivot table ${name}. Insert or delete these ${what} in Excel.`);
	const moved = shiftRefBody(ref, s.axis, s.at, s.count);
	if (moved !== "#REF!") loc.setAttribute("ref", moved);
}

function shiftTable(doc: Document, s: Shift, what: string): void {
	const table = doc.documentElement;
	const ref = table.getAttribute("ref");
	const p = ref ? parseRefBody(ref) : null;
	if (!ref || !p || p.r1 === undefined || p.c1 === undefined) return;
	const name = table.getAttribute("displayName") ?? table.getAttribute("name") ?? "a table";
	const [lo, hi] = s.axis === "row" ? [p.r1, p.r2!] : [p.c1, p.c2!];
	const end = s.at - s.count - 1;
	if (s.axis === "col") {
		const touches = s.count > 0 ? lo < s.at && hi >= s.at : !(end < lo || s.at > hi);
		if (touches) throw new StructureError(`That would change the columns of table ${name}. Change its columns in Excel.`);
	} else if (s.count < 0) {
		const headers = Number(table.getAttribute("headerRowCount") ?? 1);
		if (headers > 0 && p.r1 >= s.at && p.r1 <= end) throw new StructureError(`That would delete the header row of table ${name}.`);
		const left = shiftSpan(lo, hi, s.at, s.count);
		if (!left || left[1] - left[0] + 1 <= headers) throw new StructureError(`That would delete every row of table ${name}.`);
	}
	const moved = shiftRefBody(ref, s.axis, s.at, s.count);
	table.setAttribute("ref", moved);
	for (const af of Array.from(doc.getElementsByTagNameNS("*", "autoFilter"))) {
		const r = af.getAttribute("ref");
		if (r) af.setAttribute("ref", shiftRefBody(r, s.axis, s.at, s.count));
	}
	void what;
}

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
	for (const corner of ["from", "to"]) {
		for (const el of Array.from(doc.getElementsByTagNameNS("*", corner))) {
			const pos = children(el, name)[0];
			if (!pos?.textContent) continue;
			const n = Number(pos.textContent);
			if (Number.isNaN(n)) continue;
			// Anchors inside deleted rows close up onto the first row after them.
			const moved = shiftSpan(n + 1, n + 1, s.at, s.count);
			pos.textContent = String(moved ? moved[0] - 1 : s.at - 1);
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
	zip.forEach((name) => names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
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
		views = doc.createElementNS(NS_MAIN, "sheetViews");
		const before = ["sheetFormatPr", "cols", "sheetData"].map((n) => first(ws, n)).find(Boolean) ?? null;
		ws.insertBefore(views, before);
	}
	let view = first(views, "sheetView");
	if (!view) {
		view = doc.createElementNS(NS_MAIN, "sheetView");
		view.setAttribute("workbookViewId", "0");
		views.appendChild(view);
	}
	// The pane and the selections that belong to it are rebuilt.
	for (const el of children(view)) if (el.localName === "pane" || el.localName === "selection" || el.localName === "pivotSelection") view.removeChild(el);
	if (rows > 0 || cols > 0) {
		const pane = doc.createElementNS(NS_MAIN, "pane");
		if (cols > 0) pane.setAttribute("xSplit", String(cols));
		if (rows > 0) pane.setAttribute("ySplit", String(rows));
		pane.setAttribute("topLeftCell", `${indexToCol(cols + 1)}${rows + 1}`);
		const active = rows > 0 && cols > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
		pane.setAttribute("activePane", active);
		pane.setAttribute("state", "frozen");
		view.insertBefore(pane, view.firstChild);
		const sel = doc.createElementNS(NS_MAIN, "selection");
		sel.setAttribute("pane", active);
		sel.setAttribute("activeCell", `${indexToCol(cols + 1)}${rows + 1}`);
		sel.setAttribute("sqref", `${indexToCol(cols + 1)}${rows + 1}`);
		pane.parentNode!.insertBefore(sel, pane.nextSibling);
	}
	zip.file(names.get(path.toLowerCase()) ?? path, serialize(doc));
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
