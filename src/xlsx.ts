// Read-only xlsx reader. Shows the values Excel last saved (it doesn't calculate formulas) and never rewrites the file.
import JSZip from "jszip";
import { formatNumber } from "./format";

export type CellValue = string | number | boolean | null;

export interface Cell {
	value: CellValue;
	/** The value as Excel would display it (number formats applied). */
	text: string;
	formula?: string;
	error?: boolean;
	/** For an array formula (a dynamic array that spills, or an old Ctrl+Shift+Enter one): the range its results fill. */
	spill?: string;
}

export interface Sheet {
	name: string;
	/** Keyed by "A1"-style reference. */
	cells: Map<string, Cell>;
	rows: number;
	cols: number;
}

export interface DefinedName {
	name: string;
	/** Index of the sheet the name belongs to; undefined for workbook-wide names. */
	scope?: number;
	formula: string;
}

/** An Excel table (Insert › Table), which formulas can refer to by name: Sales[Amount]. */
export interface TableDef {
	name: string;
	sheet: string;
	/** The whole table, headers and totals included: "A1:D20". */
	ref: string;
	columns: string[];
	headerRows: number;
	totalsRows: number;
}

export interface Workbook {
	sheets: Sheet[];
	names: DefinedName[];
	date1904: boolean;
	tables?: TableDef[];
}

export type ParseXml = (xml: string) => Document;

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

// ---------- cell references ----------

export function colToIndex(col: string): number {
	let n = 0;
	for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
	return n;
}

export function indexToCol(n: number): string {
	let s = "";
	while (n > 0) {
		const r = (n - 1) % 26;
		s = String.fromCharCode(65 + r) + s;
		n = Math.floor((n - 1) / 26);
	}
	return s;
}

export function parseA1(ref: string): { row: number; col: number } | null {
	const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(ref.trim());
	if (!m || !m[1] || !m[2]) return null;
	return { col: colToIndex(m[1]), row: parseInt(m[2], 10) };
}

export interface CellTarget {
	sheet?: string;
	start: { row: number; col: number };
	end: { row: number; col: number };
}

/** Parses "Budget!B4", "'My Sheet'!A1:D10", "B4" or "A1:C3". */
export function parseTarget(s: string): CellTarget | null {
	let sheet: string | undefined;
	let range = s.trim();
	const bang = range.lastIndexOf("!");
	if (bang >= 0) {
		sheet = range.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
		range = range.slice(bang + 1);
	}
	const [a, b] = range.split(":");
	const start = a ? parseA1(a) : null;
	const end = b ? parseA1(b) : start;
	if (!start || !end) return null;
	return {
		sheet,
		start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
		end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
	};
}

// ---------- package helpers ----------

function children(el: Element, name: string): Element[] {
	const out: Element[] = [];
	for (let n = el.firstChild; n; n = n.nextSibling) {
		if (n.nodeType === 1 && (n as Element).localName === name) out.push(n as Element);
	}
	return out;
}

function child(el: Element, name: string): Element | undefined {
	return children(el, name)[0];
}

function all(doc: Document | Element, name: string): Element[] {
	return Array.from(doc.getElementsByTagNameNS("*", name));
}

/** Resolves a relationship target against the folder of the part that owns it. Absolute targets ("/xl/...") are valid too. */
export function resolveTarget(fromPart: string, target: string): string {
	if (target.startsWith("/")) return target.slice(1);
	const parts = fromPart.split("/").slice(0, -1);
	for (const seg of target.split("/")) {
		if (seg === "..") parts.pop();
		else if (seg !== ".") parts.push(seg);
	}
	return parts.join("/");
}

export function relsPath(part: string): string {
	const i = part.lastIndexOf("/");
	return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
}

/**
 * Zip entries by normalised name. Some writers use backslashes ("xl\\workbook.xml") or different letter case, which
 * Excel accepts, so lookups ignore both.
 */
type Parts = Map<string, JSZip.JSZipObject>;

function indexParts(zip: JSZip): Parts {
	const parts: Parts = new Map();
	zip.forEach((name, f) => {
		if (!f.dir) parts.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), f);
	});
	return parts;
}

async function readText(parts: Parts, path: string): Promise<string | null> {
	let f = parts.get(path.toLowerCase());
	if (!f) {
		try {
			f = parts.get(decodeURIComponent(path).toLowerCase());
		} catch {
			// not percent-encoded
		}
	}
	// Strip a UTF-8 byte-order mark: XML parsers reject anything before the <?xml declaration.
	return f ? (await f.async("string")).replace(/^\uFEFF/, "") : null;
}

async function readRels(zip: Parts, parseXml: ParseXml, part: string): Promise<Map<string, { type: string; target: string }>> {
	const out = new Map<string, { type: string; target: string }>();
	const xml = await readText(zip, relsPath(part));
	if (!xml) return out;
	for (const r of all(parseXml(xml), "Relationship")) {
		const id = r.getAttribute("Id");
		const target = r.getAttribute("Target");
		if (!id || !target || r.getAttribute("TargetMode") === "External") continue;
		out.set(id, { type: r.getAttribute("Type") ?? "", target: resolveTarget(part, target.replace(/\\/g, "/")) });
	}
	return out;
}

function text(el: Element | undefined): string {
	return el?.textContent ?? "";
}

/** Shared or inline rich text: concatenates every <t> under <si>/<is>, skipping phonetic (furigana) runs. */
function richText(si: Element): string {
	let s = "";
	for (const t of all(si, "t")) {
		let inPhonetic = false;
		for (let p = t.parentNode as Element | null; p && p !== si; p = p.parentNode as Element | null) {
			if (p.localName === "rPh") inPhonetic = true;
		}
		if (!inPhonetic) s += t.textContent ?? "";
	}
	return unescapeText(s);
}

/** Excel writes characters XML can't hold as _xHHHH_ (and a literal "_x" as _x005F_x). */
export function unescapeText(s: string): string {
	return s.includes("_x") ? s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(parseInt(hex, 16))) : s;
}

// ---------- styles ----------

const BUILTIN_FORMATS: Record<number, string> = {
	0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00",
	14: "yyyy-mm-dd", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy", 18: "h:mm AM/PM", 19: "h:mm:ss AM/PM",
	20: "h:mm", 21: "h:mm:ss", 22: "yyyy-mm-dd h:mm", 37: "#,##0 ;(#,##0)", 38: "#,##0 ;[Red](#,##0)",
	39: "#,##0.00;(#,##0.00)", 40: "#,##0.00;[Red](#,##0.00)", 45: "mm:ss", 46: "[h]:mm:ss", 47: "mmss.0", 48: "##0.0E+0", 49: "@",
};

function readStyles(doc: Document | null): string[] {
	if (!doc) return [];
	const custom = new Map<number, string>();
	// Only <numFmts> under the stylesheet root; <dxf> (conditional formats) has its own numFmt elements.
	const numFmts = all(doc, "numFmts")[0];
	for (const nf of numFmts ? children(numFmts, "numFmt") : []) custom.set(Number(nf.getAttribute("numFmtId")), nf.getAttribute("formatCode") ?? "General");
	const xfsEl = all(doc, "cellXfs")[0];
	if (!xfsEl) return [];
	return children(xfsEl, "xf").map((xf) => {
		const id = Number(xf.getAttribute("numFmtId") ?? 0);
		return custom.get(id) ?? BUILTIN_FORMATS[id] ?? "General";
	});
}

// ---------- workbook ----------

export async function readWorkbook(data: ArrayBuffer | Uint8Array, parseXml: ParseXml): Promise<Workbook> {
	const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
	// Encrypted (password-protected) workbooks and old .xls files are OLE compound files, not zips.
	if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
		throw new Error("This workbook is password-protected or in the old .xls format, which Ingot can't open.");
	}
	const zip = indexParts(await JSZip.loadAsync(bytes));

	const rootRels = await readRels(zip, parseXml, "");
	const wbPart = [...rootRels.values()].find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wbXml = await readText(zip, wbPart);
	if (!wbXml) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const wb = parseXml(wbXml);
	const date1904 = all(wb, "workbookPr")[0]?.getAttribute("date1904") === "1" || all(wb, "workbookPr")[0]?.getAttribute("date1904") === "true";
	const rels = await readRels(zip, parseXml, wbPart);

	let shared: string[] = [];
	let formats: string[] = [];
	for (const r of rels.values()) {
		if (r.type.endsWith("/sharedStrings")) {
			const xml = await readText(zip, r.target);
			if (xml) shared = all(parseXml(xml), "si").map(richText);
		} else if (r.type.endsWith("/styles")) {
			const xml = await readText(zip, r.target);
			formats = readStyles(xml ? parseXml(xml) : null);
		}
	}

	const sheets: Sheet[] = [];
	const tables: TableDef[] = [];
	for (const s of all(wb, "sheet")) {
		const name = s.getAttribute("name") ?? `Sheet${sheets.length + 1}`;
		const rid = s.getAttributeNS(NS_REL, "id") ?? s.getAttribute("r:id");
		const target = rid ? rels.get(rid) : undefined;
		if (!target || !target.type.endsWith("/worksheet")) continue; // chart sheets, dialog sheets
		const xml = await readText(zip, target.target);
		sheets.push(readSheet(name, xml ? parseXml(xml) : null, shared, formats, date1904));
		for (const r of (await readRels(zip, parseXml, target.target)).values()) {
			if (!r.type.endsWith("/table")) continue;
			const t = await readText(zip, r.target);
			const table = t ? all(parseXml(t), "table")[0] : undefined;
			const tableName = table?.getAttribute("displayName") ?? table?.getAttribute("name");
			const ref = table?.getAttribute("ref");
			if (!table || !tableName || !ref) continue;
			tables.push({
				name: tableName, sheet: name, ref,
				columns: all(table, "tableColumn").map((c) => unescapeText(c.getAttribute("name") ?? "")),
				headerRows: Number(table.getAttribute("headerRowCount") ?? 1),
				totalsRows: Number(table.getAttribute("totalsRowCount") ?? 0),
			});
		}
	}
	const names: DefinedName[] = [];
	for (const d of all(wb, "definedName")) {
		const name = d.getAttribute("name") ?? "";
		// Built-in names (print areas, filters) and hidden helper names aren't used in formulas.
		if (!name || name.startsWith("_xlnm.") || !d.textContent) continue;
		const local = d.getAttribute("localSheetId");
		names.push({ name, scope: local === null ? undefined : Number(local), formula: d.textContent });
	}
	return { sheets, names, date1904, tables };
}

function readSheet(name: string, doc: Document | null, shared: string[], formats: string[], date1904: boolean): Sheet {
	const sheet: Sheet = { name, cells: new Map(), rows: 0, cols: 0 };
	if (!doc) return sheet;
	const data = all(doc, "sheetData")[0];
	if (!data) return sheet;
	let rowNum = 0;
	/** Shared formulas: the first cell holds the text, later cells only an index into this map. */
	const sharedFormulas = new Map<string, { formula: string; row: number; col: number }>();
	for (const row of children(data, "row")) {
		rowNum = Number(row.getAttribute("r") ?? rowNum + 1);
		let colNum = 0;
		for (const c of children(row, "c")) {
			const pos = parseA1(c.getAttribute("r") ?? "");
			colNum = pos ? pos.col : colNum + 1;
			const cell = readCell(c, shared, formats, date1904, (f) => {
				if (f.getAttribute("t") !== "shared") return undefined;
				const si = f.getAttribute("si") ?? "";
				if (f.textContent) {
					sharedFormulas.set(si, { formula: f.textContent, row: rowNum, col: colNum });
					return f.textContent;
				}
				const master = sharedFormulas.get(si);
				return master ? shiftFormula(master.formula, rowNum - master.row, colNum - master.col) : undefined;
			});
			if (!cell) continue;
			sheet.cells.set(`${indexToCol(colNum)}${rowNum}`, cell);
			sheet.rows = Math.max(sheet.rows, rowNum);
			sheet.cols = Math.max(sheet.cols, colNum);
		}
	}
	return sheet;
}

function readCell(c: Element, shared: string[], formats: string[], date1904: boolean, sharedFormula: (f: Element) => string | undefined): Cell | null {
	const t = c.getAttribute("t") ?? "n";
	const v = child(c, "v");
	const f = child(c, "f");
	const formula = f ? sharedFormula(f) ?? (f.textContent || undefined) : undefined;
	let value: CellValue = null;
	let error = false;
	let fmt = formats[Number(c.getAttribute("s") ?? 0)] ?? "General";
	switch (t) {
		case "s": value = v ? shared[Number(text(v))] ?? "" : null; break;
		case "inlineStr": { const is = child(c, "is"); value = is ? richText(is) : null; break; }
		case "str": value = unescapeText(text(v)); break;
		case "b": value = v ? text(v) === "1" : null; break;
		case "e": value = text(v); error = true; break;
		case "d": {
			// ISO 8601 date (strict OOXML and some exporters); store it as a serial like other dates.
			const iso = text(v);
			const time = /^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?$/.exec(iso);
			if (time) {
				// A time of day on its own is a fraction of a day.
				value = (Number(time[1]) * 3600 + Number(time[2]) * 60 + Number(time[3] ?? 0)) / 86400;
				if (fmt === "General") fmt = "hh:mm:ss";
				break;
			}
			const ms = Date.parse(/Z|[+-]\d\d:?\d\d$/.test(iso) || !iso.includes("T") ? iso : `${iso}Z`);
			if (iso === "") value = null;
			else if (Number.isNaN(ms)) value = iso;
			else {
				value = (ms - (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30))) / 86400000;
				if (fmt === "General") fmt = "yyyy-mm-dd";
			}
			break;
		}
		default: {
			const raw = text(v);
			const n = Number(raw);
			value = raw === "" ? null : Number.isNaN(n) ? raw : n;
		}
	}
	if (value === null && !formula) return null;
	let display: string;
	if (typeof value === "number") display = formatNumber(value, fmt, date1904);
	else if (typeof value === "boolean") display = value ? "TRUE" : "FALSE";
	else display = value ?? "";
	const arrayRef = f?.getAttribute("t") === "array" ? f.getAttribute("ref") : null;
	const spill = arrayRef && arrayRef.includes(":") ? arrayRef : undefined;
	return { value, text: display, formula, error: error || undefined, ...(spill ? { spill } : {}) };
}

/** Moves the relative references in a formula, as Excel does when it fills a shared formula down or across. */
export function shiftFormula(formula: string, dRow: number, dCol: number): string {
	if (!dRow && !dCol) return formula;
	// Even-indexed parts are outside "string literals".
	return formula.split('"').map((part, i) => i % 2 ? part : part.replace(
		// The first group stands in for a lookbehind, which iOS before 16.4 can't parse.
		/(^|[^A-Za-z0-9_.'])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(!'])/g,
		(m, before: string, cAbs: string, col: string, rAbs: string, row: string) => {
			const c = cAbs ? colToIndex(col) : colToIndex(col) + dCol;
			const r = rAbs ? Number(row) : Number(row) + dRow;
			return c < 1 || r < 1 ? m : `${before}${cAbs}${indexToCol(c)}${rAbs}${r}`;
		})).join('"');
}

/** "Budget!B4", quoting sheet names that need it: "'Net Worth'!B7". */
export function cellSubpath(sheet: string, ref: string): string {
	const name = /[^A-Za-z0-9_]/.test(sheet) ? `'${sheet.replace(/'/g, "''")}'` : sheet;
	return `${name}!${ref}`;
}

export function findSheet(wb: Workbook, name?: string): Sheet | undefined {
	if (!name) return wb.sheets[0];
	const lower = name.toLowerCase();
	return wb.sheets.find((s) => s.name.toLowerCase() === lower);
}

// ---------- links inside cells ----------

export interface CellLink {
	sheet: string;
	ref: string;
	/** Link path as written, without the #subpath or |alias. */
	path: string;
	subpath?: string;
	alias?: string;
}

const WIKILINK = /\[\[([^\]|#]+)(#[^\]|]*)?(?:\|([^\]]*))?\]\]/g;

export function linksInText(text: string): { path: string; subpath?: string; alias?: string; index: number; length: number }[] {
	const out: { path: string; subpath?: string; alias?: string; index: number; length: number }[] = [];
	for (const m of text.matchAll(WIKILINK)) {
		const path = (m[1] ?? "").trim();
		if (!path) continue;
		out.push({ path, subpath: m[2] || undefined, alias: m[3]?.trim() || undefined, index: m.index ?? 0, length: m[0].length });
	}
	return out;
}

/** Every [[wikilink]] typed into a text cell, across all sheets. */
export function cellLinks(wb: Workbook): CellLink[] {
	const out: CellLink[] = [];
	for (const sheet of wb.sheets) {
		for (const [ref, cell] of sheet.cells) {
			if (typeof cell.value !== "string" || !cell.value.includes("[[")) continue;
			for (const l of linksInText(cell.value)) out.push({ sheet: sheet.name, ref, path: l.path, subpath: l.subpath, alias: l.alias });
		}
	}
	return out;
}

// ---------- labels ----------

export interface CellLabels {
	/** Nearest text to the left, e.g. "Groceries". */
	row?: string;
	/** Nearest header above: text in a row that holds no numbers, e.g. "Feb". */
	col?: string;
}

const numberRowCache = new WeakMap<Sheet, Set<number>>();

/** Rows holding at least one number, computed once per sheet. */
function numberRowsOf(sheet: Sheet): Set<number> {
	let rows = numberRowCache.get(sheet);
	if (!rows) {
		rows = new Set();
		for (const [ref, cell] of sheet.cells) {
			if (typeof cell.value === "number") rows.add(Number(ref.replace(/^[A-Z]+/, "")));
		}
		numberRowCache.set(sheet, rows);
	}
	return rows;
}

const isLabel = (c: Cell | undefined): c is Cell => typeof c?.value === "string" && c.value.trim() !== "" && !c.value.includes("[[");

/**
 * Guesses what a cell means from the text around it, the way a reader does: "C3" in a budget is "Food · Feb". Sheets
 * with labels in unusual places get a wrong or missing guess, so callers show it next to the reference, never instead.
 */
export function cellLabels(sheet: Sheet, ref: string): CellLabels {
	const p = parseA1(ref);
	if (!p) return {};
	const out: CellLabels = {};
	for (let c = p.col - 1; c >= 1; c--) {
		const cell = sheet.cells.get(`${indexToCol(c)}${p.row}`);
		if (isLabel(cell)) {
			out.row = cell.text;
			break;
		}
	}
	const numberRows = numberRowsOf(sheet);
	const rowHasNumber = (r: number) => numberRows.has(r);
	for (let r = p.row - 1; r >= 1; r--) {
		const cell = sheet.cells.get(`${indexToCol(p.col)}${r}`);
		if (isLabel(cell) && !rowHasNumber(r)) {
			out.col = cell.text;
			break;
		}
	}
	return out;
}

/** "Food · Feb", or "" when nothing fits. */
export function labelText(l: CellLabels): string {
	return [l.row, l.col].filter(Boolean).join(" · ");
}
