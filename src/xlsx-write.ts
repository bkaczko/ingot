// Edits cells in an .xlsx file in place. Only the worksheets with edited cells (and, when formulas change, the workbook's
// calculation settings) are rewritten; every other part of the file is copied as it was, so charts, comments, styles,
// pivot tables and anything Ingot doesn't understand survive the save.
import JSZip from "jszip";
import { escapeText, indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import { moveFormula } from "./refs";
import { ColumnRename, nameColumns, renameColumns } from "./tables";

export type SerializeXml = (doc: Document) => string;

export interface CellEdit {
	sheet: string;
	ref: string;
	/** null clears the cell's content (its formatting stays). */
	value: string | number | boolean | null;
	/** Formula text without the leading "=". `value` is then its calculated result, saved so other apps can show it. */
	formula?: string;
	/** Only update the saved result of the formula already in the cell (after a recalculation); the formula is kept as is. */
	resultOnly?: boolean;
	/** Give the cell this format from the file's style list (0 for none); left as it is when not given. */
	style?: number;
}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export interface WriteOptions {
	/** Ask spreadsheet apps to recalculate on open even if no formula changed (Ingot couldn't recalculate this time). */
	recalcOnOpen?: boolean;
}

export async function applyEdits(data: ArrayBuffer | Uint8Array, edits: CellEdit[], parseXml: ParseXml, serialize: SerializeXml, options: WriteOptions = {}): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data);
	const find = (path: string) => {
		const want = path.toLowerCase();
		let hit: string | undefined;
		zip.forEach((name) => {
			// The last match wins, as in the reader, when a zip has two names differing only in case.
			if (name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase() === want) hit = name;
		});
		return hit;
	};
	const read = async (path: string) => {
		const name = find(path);
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};

	const wbPath = await workbookPath(read, parseXml);
	const wbXml = await read(wbPath);
	if (!wbXml) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const wbDoc = parseXml(wbXml);
	const wbRelsPath = relsPath(wbPath);
	const wbRelsXml = await read(wbRelsPath);
	const wbRels = wbRelsXml ? parseXml(wbRelsXml) : null;
	const relTargets = new Map<string, { el: Element; target: string; type: string }>();
	for (const r of wbRels ? Array.from(wbRels.getElementsByTagNameNS("*", "Relationship")) : []) {
		relTargets.set(r.getAttribute("Id") ?? "", { el: r, target: resolveTarget(wbPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")), type: r.getAttribute("Type") ?? "" });
	}

	const bySheet = new Map<string, CellEdit[]>();
	for (const e of edits) bySheet.set(e.sheet.toLowerCase(), [...(bySheet.get(e.sheet.toLowerCase()) ?? []), e]);

	// A table's column takes its name from its heading, so typing in the heading renames the column (as in Excel, which
	// otherwise finds fault with the file).
	const renamed: ColumnRename[] = [];
	const tableHeaders = async (sheetPath: string, sheetEdits: CellEdit[]): Promise<{ edits: CellEdit[]; renamed: ColumnRename[] }> => {
		const relsXml = await read(relsPath(sheetPath));
		let out = { edits: sheetEdits, renamed: [] as ColumnRename[] };
		for (const r of relsXml ? Array.from(parseXml(relsXml).getElementsByTagNameNS("*", "Relationship")) : []) {
			if (!(r.getAttribute("Type") ?? "").endsWith("/table")) continue;
			const path = find(resolveTarget(sheetPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
			if (!path) continue;
			const table = parseXml((await zip.file(path)!.async("string")).replace(/^\uFEFF/, ""));
			const named = nameColumns(table, out.edits);
			out = { edits: named.edits, renamed: [...out.renamed, ...named.renamed] };
			if (named.renamed.length) zip.file(path, serialize(table));
		}
		return out;
	};

	let formulasChanged = false;
	for (const sheetEl of Array.from(wbDoc.getElementsByTagNameNS("*", "sheet"))) {
		const name = sheetEl.getAttribute("name") ?? "";
		const sheetEdits = bySheet.get(name.toLowerCase());
		if (!sheetEdits) continue;
		bySheet.delete(name.toLowerCase());
		const rid = sheetEl.getAttributeNS(NS_REL, "id") ?? sheetEl.getAttribute("r:id") ?? "";
		const target = relTargets.get(rid)?.target;
		const zipName = target ? find(target) : undefined;
		if (!target || !zipName) throw new Error(`Can't find the worksheet part for "${name}".`);
		const doc = parseXml((await zip.file(zipName)!.async("string")).replace(/^\uFEFF/, ""));
		const headers = await tableHeaders(target, sheetEdits);
		if (editSheet(doc, headers.edits)) formulasChanged = true;
		renamed.push(...headers.renamed);
		zip.file(zipName, serialize(doc));
	}
	if (bySheet.size) throw new Error(`No sheet named "${[...bySheet.values()][0]![0]!.sheet}".`);

	if (renamed.length) {
		// Formulas that read a renamed column by name follow it.
		const follow = (doc: Document, names: string[]): boolean => {
			let any = false;
			for (const n of names) for (const el of Array.from(doc.getElementsByTagNameNS("*", n))) {
				if (children(el).length) continue; // its formula is in an <f> inside, done on its own
				const was = el.textContent ?? "";
				const now = renameColumns(was, renamed);
				if (now !== was) { el.textContent = now; any = true; }
			}
			return any;
		};
		for (const name of Object.keys(zip.files)) {
			if (zip.files[name]!.dir || !/(^|[\\/])(worksheets|tables)[\\/][^\\/]*\.xml$/i.test(name)) continue;
			const doc = parseXml((await zip.file(name)!.async("string")).replace(/^\uFEFF/, ""));
			if (follow(doc, ["f", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula"])) zip.file(name, serialize(doc));
		}
		if (follow(wbDoc, ["definedName"])) zip.file(find(wbPath) ?? wbPath, serialize(wbDoc));
		formulasChanged = true;
	}

	if (formulasChanged || options.recalcOnOpen) {
		// Excel's calcChain lists formula cells; a stale one makes Excel "repair" the file, and Excel rebuilds it anyway.
		for (const [id, r] of relTargets) {
			if (!r.type.endsWith("/calcChain")) continue;
			const name = find(r.target);
			if (name) zip.remove(name);
			r.el.parentNode?.removeChild(r.el);
			relTargets.delete(id);
			const ct = await read("[Content_Types].xml");
			const ctName = find("[Content_Types].xml");
			if (ct && ctName) {
				const ctDoc = parseXml(ct);
				for (const o of Array.from(ctDoc.getElementsByTagNameNS("*", "Override"))) {
					if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === r.target.toLowerCase()) o.parentNode?.removeChild(o);
				}
				zip.file(ctName, serialize(ctDoc));
			}
		}
		if (wbRels) zip.file(find(wbRelsPath) ?? wbRelsPath, serialize(wbRels));
		// Ask spreadsheet apps to recalculate everything on open, in case a function Ingot can't calculate is involved.
		let calcPr = wbDoc.getElementsByTagNameNS("*", "calcPr")[0];
		if (!calcPr) {
			calcPr = newElement(wbDoc, "calcPr");
			insertInOrder(wbDoc.documentElement, calcPr, WORKBOOK_ORDER);
		}
		calcPr.setAttribute("fullCalcOnLoad", "1");
		zip.file(find(wbPath) ?? wbPath, serialize(wbDoc));
	}

	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** Applies edits to one worksheet document. Returns true if any formula was added, changed or removed. */
function editSheet(doc: Document, edits: CellEdit[]): boolean {
	const ws = doc.documentElement;
	let sheetData = ws.getElementsByTagNameNS("*", "sheetData")[0];
	if (!sheetData) {
		sheetData = newElement(doc, "sheetData");
		insertInOrder(ws, sheetData, WORKSHEET_ORDER);
	}
	let formulas = false;
	const locked = lockedRanges(sheetData);
	const colStyles = columnStyles(ws);
	for (const e of edits) {
		const pos = parseA1(e.ref);
		if (!pos) throw new Error(`"${e.ref}" isn't a cell reference.`);
		const ref = `${indexToCol(pos.col)}${pos.row}`;
		const hit = e.resultOnly ? undefined : locked.find((r) => pos.row >= r.r0 && pos.row <= r.r1 && pos.col >= r.c0 && pos.col <= r.c1);
		// Like Excel, a cell in an old (Ctrl+Shift+Enter) array formula's or a data table's range can't be changed on its own.
		if (hit && !hit.spill) throw new Error(`${ref} is part of an array formula or data table; edit it in Excel.`);
		let spilling: string | null = null;
		if (hit?.spill) {
			const top = pos.row === hit.r0 && pos.col === hit.c0;
			// Delete on a cell a formula spills into does nothing, as in Excel: its value is the formula's.
			if (!top && e.value === null && !e.formula) continue;
			locked.splice(locked.indexOf(hit), 1);
			// The values it spilled go. Excel works them out again when it opens the file (Ingot's engine doesn't spill).
			clearSpill(doc, sheetData, hit, ref, colStyles);
			if (top) spilling = hit.spill;
			else {
				// Typing over a spilled cell blocks the spill: the formula shows #SPILL! until the cell is cleared, as in Excel.
				const anchor = hit.f.parentNode as Element;
				hit.f.setAttribute("ref", `${indexToCol(hit.c0)}${hit.r0}`);
				for (const n of Array.from(anchor.childNodes)) if (n !== hit.f) anchor.removeChild(n);
				anchor.setAttribute("t", "e");
				appendV(doc, anchor, "#SPILL!");
				formulas = true;
			}
		}
		const c = findOrCreateCell(doc, sheetData, pos.row, pos.col, ref, e.value === null && !e.formula, colStyles);
		if (!c) continue; // clearing a cell that doesn't exist
		const oldF = child(c, "f");
		if (e.resultOnly) {
			// A data table's results are in its cells, with the TABLE formula only on the first.
			const inTable = !oldF && locked.some((r) => r.f.getAttribute("t") === "dataTable" && pos.row >= r.r0 && pos.row <= r.r1 && pos.col >= r.c0 && pos.col <= r.c1);
			if (!oldF && !inTable) continue; // the formula is gone; nothing to update
			for (const n of Array.from(c.childNodes)) if (n !== oldF) c.removeChild(n);
			c.removeAttribute("t");
			c.removeAttribute("vm");
			writeValue(doc, c, e.value, !!oldF);
			continue;
		}
		if (!spilling && (oldF?.getAttribute("t") === "array" || oldF?.getAttribute("t") === "dataTable")) {
			throw new Error(`${ref} is part of an array formula or data table; edit it in Excel.`);
		}
		if (oldF?.getAttribute("t") === "shared" && oldF.getAttribute("ref")) expandSharedFormula(doc, sheetData, oldF.getAttribute("si") ?? "");
		if (oldF || e.formula) formulas = true;

		// Keep the style (s) and other attributes, unless the edit brings its own; replace type and content.
		for (const n of Array.from(c.childNodes)) c.removeChild(n);
		c.removeAttribute("t");
		// What else it held (a picture or a linked data type, or how its array formula fills).
		c.removeAttribute("vm");
		c.removeAttribute("cm");
		if (e.style !== undefined) {
			if (e.style > 0) c.setAttribute("s", String(e.style));
			else c.removeAttribute("s");
		}
		if (e.formula) {
			const f = newElement(doc, "f");
			// eslint-disable-next-line no-control-regex -- characters XML can't hold, which a formula has no use for
			f.textContent = e.formula.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, "");
			c.appendChild(f);
			// A spilling formula's cell changed to another formula still spills, if its result is more than one value.
			if (spilling) {
				f.setAttribute("t", "array");
				f.setAttribute("ref", ref);
				c.setAttribute("cm", spilling);
			}
		}
		writeValue(doc, c, e.value, !!e.formula);
		growDimension(ws, pos.row, pos.col);
	}
	return formulas;
}

type Locked = { r0: number; c0: number; r1: number; c1: number; f: Element; spill?: string };

/** Empties the cells a formula spilled into, apart from its own and `keep`. */
function clearSpill(doc: Document, sheetData: Element, r: Locked, keep: string, colStyles: ColumnStyle[]): void {
	for (let row = r.r0; row <= Math.min(r.r1, r.r0 + 100_000); row++) {
		for (let col = r.c0; col <= r.c1; col++) {
			if (row === r.r0 && col === r.c0) continue;
			const ref = `${indexToCol(col)}${row}`;
			if (ref === keep) continue;
			const c = findOrCreateCell(doc, sheetData, row, col, ref, true, colStyles);
			if (!c || child(c, "f")) continue;
			for (const n of Array.from(c.childNodes)) c.removeChild(n);
			c.removeAttribute("t");
			c.removeAttribute("vm");
		}
	}
}

/** The ranges filled by array formulas and data tables on a sheet; `spill` (its cell metadata) marks a dynamic array. */
function lockedRanges(sheetData: Element): Locked[] {
	const out: Locked[] = [];
	for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
		const t = f.getAttribute("t");
		if (t !== "array" && t !== "dataTable") continue;
		const [a, b] = (f.getAttribute("ref") ?? "").split(":");
		const p = a ? parseA1(a) : null;
		const q = b ? parseA1(b) : p;
		// Excel marks a dynamic array (one that spills) with cell metadata; an old array formula has none.
		const cm = t === "array" ? (f.parentNode as Element | null)?.getAttribute("cm") : null;
		if (p && q) out.push({ r0: Math.min(p.row, q.row), c0: Math.min(p.col, q.col), r1: Math.max(p.row, q.row), c1: Math.max(p.col, q.col), f, ...(cm ? { spill: cm } : {}) });
	}
	return out;
}

/** Writes a value (or a formula's result) into a cell whose old value and type were removed. */
function writeValue(doc: Document, c: Element, v: CellEdit["value"], isResult: boolean): void {
	if (v === null) {
		// nothing more: a formula without a cached value, or an empty (styled) cell
	} else if (typeof v === "number") {
		if (!Number.isFinite(v)) throw new Error(`${c.getAttribute("r")}: ${v} can't be saved in a spreadsheet.`);
		appendV(doc, c, String(v));
	} else if (typeof v === "boolean") {
		c.setAttribute("t", "b");
		appendV(doc, c, v ? "1" : "0");
	} else if (isResult) {
		c.setAttribute("t", isErrorValue(v) ? "e" : "str");
		appendV(doc, c, escapeText(v));
	} else {
		// Inline strings avoid rewriting the shared string table; Excel converts them on its next save.
		c.setAttribute("t", "inlineStr");
		const is = newElement(doc, "is");
		const t = newElement(doc, "t");
		if (/^\s|\s$|\n/.test(v)) t.setAttribute("xml:space", "preserve");
		t.textContent = escapeText(v);
		is.appendChild(t);
		c.appendChild(is);
	}
}

function findOrCreateCell(doc: Document, sheetData: Element, row: number, col: number, ref: string, onlyFind: boolean, colStyles: ColumnStyle[]): Element | null {
	let rowEl: Element | null = null;
	let rowAfter: Element | null = null;
	let lastRow = 0;
	for (const r of children(sheetData, "row")) {
		const n = Number(r.getAttribute("r") ?? lastRow + 1);
		lastRow = n;
		if (n === row) { rowEl = r; break; }
		if (n > row) { rowAfter = r; break; }
	}
	if (!rowEl) {
		if (onlyFind) return null;
		rowEl = newElement(doc, "row");
		rowEl.setAttribute("r", String(row));
		sheetData.insertBefore(rowEl, rowAfter);
	}
	let after: Element | null = null;
	let lastCol = 0;
	for (const c of children(rowEl, "c")) {
		const p = parseA1(c.getAttribute("r") ?? "");
		const n = p ? p.col : lastCol + 1;
		lastCol = n;
		if (n === col) {
			if (!c.getAttribute("r")) c.setAttribute("r", ref);
			return c;
		}
		if (n > col) { after = c; break; }
	}
	if (onlyFind) return null;
	const c = newElement(doc, "c");
	c.setAttribute("r", ref);
	// New cells take the row's or column's default style, as Excel does.
	const style = newCellStyle(rowEl, col, colStyles);
	if (style) c.setAttribute("s", style);
	rowEl.insertBefore(c, after);
	// Rows may list the columns they span; widen it so the new cell is inside.
	const spans = rowEl.getAttribute("spans");
	const m = spans ? /^(\d+):(\d+)$/.exec(spans) : null;
	if (m) rowEl.setAttribute("spans", `${Math.min(Number(m[1]), col)}:${Math.max(Number(m[2]), col)}`);
	return c;
}

export interface ColumnStyle { min: number; max: number; style: string }

/** The formats a sheet gives whole columns. */
export function columnStyles(ws: Element): ColumnStyle[] {
	const cols = child(ws, "cols");
	return (cols ? children(cols, "col") : []).map((c) => ({ min: Number(c.getAttribute("min")), max: Number(c.getAttribute("max")), style: c.getAttribute("style") ?? "0" })).filter((c) => c.style !== "0");
}

/** The format an empty place on a sheet gives a cell put there: its row's, or its column's. */
export function newCellStyle(rowEl: Element | null, col: number, cols: ColumnStyle[]): string | null {
	if (rowEl?.getAttribute("customFormat") === "1" && rowEl.getAttribute("s")) return rowEl.getAttribute("s");
	return cols.find((c) => col >= c.min && col <= c.max)?.style ?? null;
}

/** Turns every cell of a shared formula group into its own formula, so editing the cell that holds the text is safe. */
function expandSharedFormula(doc: Document, sheetData: Element, si: string): void {
	let master: { formula: string; row: number; col: number } | null = null;
	for (const r of children(sheetData, "row")) {
		for (const c of children(r, "c")) {
			const f = child(c, "f");
			if (f?.getAttribute("t") !== "shared" || f.getAttribute("si") !== si) continue;
			const p = parseA1(c.getAttribute("r") ?? "");
			if (!p) continue;
			if (f.textContent && f.getAttribute("ref")) master = { formula: f.textContent, row: p.row, col: p.col };
			if (!master) continue;
			f.textContent = moveFormula(master.formula, p.row - master.row, p.col - master.col);
			f.removeAttribute("t");
			f.removeAttribute("si");
			f.removeAttribute("ref");
		}
	}
}

function growDimension(ws: Element, row: number, col: number): void {
	const dim = ws.getElementsByTagNameNS("*", "dimension")[0];
	const ref = dim?.getAttribute("ref");
	if (!dim || !ref) return;
	const [a, b] = ref.split(":");
	const start = a ? parseA1(a) : null;
	const end = b ? parseA1(b) : start;
	if (!start || !end) return;
	const r1 = Math.min(start.row, row), c1 = Math.min(start.col, col), r2 = Math.max(end.row, row), c2 = Math.max(end.col, col);
	dim.setAttribute("ref", r1 === r2 && c1 === c2 ? `${indexToCol(c1)}${r1}` : `${indexToCol(c1)}${r1}:${indexToCol(c2)}${r2}`);
}

const isErrorValue = (v: string) => /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!)$/.test(v);

function appendV(doc: Document, c: Element, text: string): void {
	const v = newElement(doc, "v");
	v.textContent = text;
	c.appendChild(v);
}

// The schema fixes the order of a worksheet's and workbook's child elements; new ones must go in the right place.
const WORKSHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData"];
export const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr"];

/** Puts a new element in its place: after the last of the ones that come before it. Ones not in `order` stay where they are. */
export function insertInOrder(parent: Element, el: Element, order: string[]): void {
	const idx = order.indexOf(el.localName);
	const before = children(parent).filter((c) => { const i = order.indexOf(c.localName); return i !== -1 && i <= idx; }).pop();
	parent.insertBefore(el, before ? before.nextSibling : parent.firstChild);
}

function children(el: Element, name?: string): Element[] {
	const out: Element[] = [];
	for (let n = el.firstChild; n; n = n.nextSibling) {
		if (n.nodeType === 1 && (!name || (n as Element).localName === name)) out.push(n as Element);
	}
	return out;
}

function child(el: Element, name: string): Element | undefined {
	return children(el, name)[0];
}

async function workbookPath(read: (p: string) => Promise<string | null>, parseXml: ParseXml): Promise<string> {
	const rels = await read("_rels/.rels");
	if (rels) {
		for (const r of Array.from(parseXml(rels).getElementsByTagNameNS("*", "Relationship"))) {
			if ((r.getAttribute("Type") ?? "").endsWith("/officeDocument")) return resolveTarget("", (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		}
	}
	return "xl/workbook.xml";
}
