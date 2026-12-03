// Edits cells in an .xlsx file in place. Only the worksheets with edited cells (and, when formulas change, the workbook's
// calculation settings) are rewritten; every other part of the file is copied as it was, so charts, comments, styles,
// pivot tables and anything Ingot doesn't understand survive the save.
import JSZip from "jszip";
import { indexToCol, parseA1, relsPath, resolveTarget, shiftFormula } from "./xlsx";
import type { ParseXml } from "./xlsx";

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

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CALC_CHAIN = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain";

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
		if (editSheet(doc, sheetEdits)) formulasChanged = true;
		zip.file(zipName, serialize(doc));
	}
	if (bySheet.size) throw new Error(`No sheet named "${[...bySheet.values()][0]![0]!.sheet}".`);

	if (formulasChanged || options.recalcOnOpen) {
		// Excel's calcChain lists formula cells; a stale one makes Excel "repair" the file, and Excel rebuilds it anyway.
		for (const [id, r] of relTargets) {
			if (r.type !== CALC_CHAIN) continue;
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
			calcPr = wbDoc.createElementNS(NS_MAIN, "calcPr");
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
		sheetData = doc.createElementNS(NS_MAIN, "sheetData");
		insertInOrder(ws, sheetData, WORKSHEET_ORDER);
	}
	let formulas = false;
	const locked = lockedRanges(sheetData);
	for (const e of edits) {
		const pos = parseA1(e.ref);
		if (!pos) throw new Error(`"${e.ref}" isn't a cell reference.`);
		const ref = `${indexToCol(pos.col)}${pos.row}`;
		// Like Excel, a cell in an array formula's or data table's range can't be changed on its own.
		if (!e.resultOnly && locked.some((r) => pos.row >= r.r0 && pos.row <= r.r1 && pos.col >= r.c0 && pos.col <= r.c1)) {
			throw new Error(`${ref} is part of an array formula or data table; edit it in Excel.`);
		}
		const c = findOrCreateCell(doc, sheetData, pos.row, pos.col, ref, e.value === null && !e.formula);
		if (!c) continue; // clearing a cell that doesn't exist
		const oldF = child(c, "f");
		if (e.resultOnly) {
			if (!oldF) continue; // the formula is gone; nothing to update
			for (const n of Array.from(c.childNodes)) if (n !== oldF) c.removeChild(n);
			c.removeAttribute("t");
			writeValue(doc, c, e.value, true);
			continue;
		}
		if (oldF?.getAttribute("t") === "array" || oldF?.getAttribute("t") === "dataTable") {
			throw new Error(`${ref} is part of an array formula or data table; edit it in Excel.`);
		}
		if (oldF?.getAttribute("t") === "shared" && oldF.getAttribute("ref")) expandSharedFormula(doc, sheetData, oldF.getAttribute("si") ?? "");
		if (oldF || e.formula) formulas = true;

		// Keep the style (s) and other attributes, unless the edit brings its own; replace type and content.
		for (const n of Array.from(c.childNodes)) c.removeChild(n);
		c.removeAttribute("t");
		if (e.style !== undefined) {
			if (e.style > 0) c.setAttribute("s", String(e.style));
			else c.removeAttribute("s");
		}
		if (e.formula) {
			const f = doc.createElementNS(NS_MAIN, "f");
			f.textContent = e.formula;
			c.appendChild(f);
		}
		writeValue(doc, c, e.value, !!e.formula);
		growDimension(ws, pos.row, pos.col);
	}
	return formulas;
}

/** The ranges filled by array formulas and data tables on a sheet. */
function lockedRanges(sheetData: Element): { r0: number; c0: number; r1: number; c1: number }[] {
	const out: { r0: number; c0: number; r1: number; c1: number }[] = [];
	for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
		const t = f.getAttribute("t");
		if (t !== "array" && t !== "dataTable") continue;
		const [a, b] = (f.getAttribute("ref") ?? "").split(":");
		const p = a ? parseA1(a) : null;
		const q = b ? parseA1(b) : p;
		if (p && q) out.push({ r0: Math.min(p.row, q.row), c0: Math.min(p.col, q.col), r1: Math.max(p.row, q.row), c1: Math.max(p.col, q.col) });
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
		appendV(doc, c, v);
	} else {
		// Inline strings avoid rewriting the shared string table; Excel converts them on its next save.
		c.setAttribute("t", "inlineStr");
		const is = doc.createElementNS(NS_MAIN, "is");
		const t = doc.createElementNS(NS_MAIN, "t");
		if (/^\s|\s$|\n/.test(v)) t.setAttribute("xml:space", "preserve");
		t.textContent = v;
		is.appendChild(t);
		c.appendChild(is);
	}
}

function findOrCreateCell(doc: Document, sheetData: Element, row: number, col: number, ref: string, onlyFind: boolean): Element | null {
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
		rowEl = doc.createElementNS(NS_MAIN, "row");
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
	const c = doc.createElementNS(NS_MAIN, "c");
	c.setAttribute("r", ref);
	// New cells take the row's default style, as Excel does.
	const rowStyle = rowEl.getAttribute("customFormat") === "1" ? rowEl.getAttribute("s") : null;
	if (rowStyle) c.setAttribute("s", rowStyle);
	rowEl.insertBefore(c, after);
	// Rows may list the columns they span; widen it so the new cell is inside.
	const spans = rowEl.getAttribute("spans");
	const m = spans ? /^(\d+):(\d+)$/.exec(spans) : null;
	if (m) rowEl.setAttribute("spans", `${Math.min(Number(m[1]), col)}:${Math.max(Number(m[2]), col)}`);
	return c;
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
			f.textContent = shiftFormula(master.formula, p.row - master.row, p.col - master.col);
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
	const v = doc.createElementNS(NS_MAIN, "v");
	v.textContent = text;
	c.appendChild(v);
}

// The schema fixes the order of a worksheet's and workbook's child elements; new ones must go in the right place.
const WORKSHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData"];
const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr"];

function insertInOrder(parent: Element, el: Element, order: string[]): void {
	const idx = order.indexOf(el.localName);
	for (const c of children(parent)) {
		const i = order.indexOf(c.localName);
		if (i === -1 || i > idx) {
			parent.insertBefore(el, c);
			return;
		}
	}
	parent.appendChild(el);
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
