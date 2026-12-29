// Read-only xlsx reader. Shows the values Excel last saved (it doesn't calculate formulas) and never rewrites the file.
import JSZip from "jszip";
import { pivotData } from "./pivot-data";
import type { PivotData } from "./pivot-data";
import { boolText, formatNumber } from "./format";
import { LineFormats, Protection, emptyCellStyle, lineFormats, readProtection } from "./protection";
import { moveFormula } from "./refs";
import { CellStyle, RichRun, ptToPx, readDxf, readDxfs, readStyleSheet, readTabColor, richRuns, sheetColumns, themeColors } from "./styles";
import { CondBlock, Validation, sheetConditions, sheetValidations } from "./cond";
import { AutoFilter, readAutoFilter } from "./filter";
import { savedView } from "./sheet-view";
import { SparklineGroup, readSparklines } from "./sparklines";

export type CellValue = string | number | boolean | null;

export interface Cell {
	value: CellValue;
	/** The value as Excel would display it (number formats applied). */
	text: string;
	formula?: string;
	error?: boolean;
	/** For an array formula (a dynamic array that spills, or an old Ctrl+Shift+Enter one): the range its results fill. */
	spill?: string;
	/** That formula is a dynamic array, whose range follows its result; an old one keeps the range it was entered in. */
	dynamic?: true;
	/** The cell's format in the file's style list, when it has one. */
	style?: number;
	/** Text whose words have fonts of their own (bold here, red there), run by run; `value` is the whole of it. */
	rich?: RichRun[];
	/** The file's number for what it holds besides its value: a picture in the cell, or a linked data type. */
	vm?: string;
}

export interface Sheet {
	name: string;
	/** Keyed by "A1"-style reference. */
	cells: Map<string, Cell>;
	rows: number;
	cols: number;
	/** Rows and columns frozen at the top and left (View › Freeze Panes), when there are any. */
	frozen?: { rows: number; cols: number };
	/** What its view leaves out (View › Gridlines, and "Show a zero in cells that have zero value"), when something is. */
	hides?: { grid: boolean; zeros: boolean };
	/** The zoom it was saved at, in percent, when that isn't 100. */
	zoom?: number;
	/** Its row and column headings are off (View › Headings). */
	headingsOff?: true;
	/** Column widths in pixels set in the file, by column number (1 for A); columns without one aren't listed. */
	widths?: Map<number, number>;
	/** The sheet's default column width in pixels, when the file sets one. */
	defaultWidth?: number;
	/** Empty cells that have a format: which, by reference. */
	blank?: Map<string, number>;
	/** The formats of whole columns and rows, when there are any: `blank` then lists every empty cell the file does. */
	lines?: LineFormats;
	/** Row heights in pixels the file sets by hand (customHeight), by row number; other rows fit their contents. */
	heights?: Map<number, number>;
	/** Comments, by cell reference. */
	comments?: Map<string, CellComment>;
	/** Set when the sheet is protected (Review › Protect Sheet). */
	protection?: Protection;
	/** Merged cells (Home › Merge & Center), each drawn as one cell showing its top-left cell. */
	merges?: { r1: number; c1: number; r2: number; c2: number }[];
	/**
	 * Outline groups (Data › Group): each grouped row's and column's level, 1 to 7, and the summary rows and columns whose
	 * group is collapsed. Summaries sit below and right of their groups unless `above` or `left`.
	 */
	outline?: Outline;
	/** Rows and columns hidden in the file (Hide), which aren't drawn. */
	hiddenRows?: Set<number>;
	hiddenCols?: Set<number>;
	/** The print area the file sets (Page Layout › Print Area), as its formula: Sheet1!$A$1:$E$20, maybe several ranges. */
	printArea?: string;
	/** Rows and columns printed on every page (Page Layout › Print Titles), as the name's formula: Sheet1!$1:$2. */
	printTitles?: string;
	/** How the sheet is laid out on paper (Page Layout), as far as the file says. */
	page?: PageSetup;
	/** The rows a filter covers (Data › Filter, or a table's), first and last: rows hidden in them were filtered out. */
	filters?: [number, number][];
	/** Sparklines drawn in cells (Insert › Sparklines). */
	sparklines?: SparklineGroup[];
	/** Filter buttons: the sheet's own (Data › Filter) and its tables', with what each column shows. */
	autoFilters?: AutoFilter[];
	/** A sheet hidden in the file (Hide, or "very hidden" by a macro): no tab. */
	hidden?: boolean;
	/** Its tab's colour (Tab Color), as CSS. */
	tabColor?: string;
	/** Conditional formatting rules. */
	conditions?: CondBlock[];
	/** Dropdown lists and other checks on what's typed (Data › Data Validation). */
	validations?: Validation[];
	/** Hyperlinks (Insert › Link), by cell: a web address, or a place in the workbook ("Sheet2!A1"). */
	hyperlinks?: Map<string, Hyperlink>;
	/** What-if data tables (Excel's TABLE): their results are worked out again when what they depend on changes. */
	dataTables?: DataTable[];
}

/**
 * A what-if data table filling rows r1-r2 and columns c1-c2. One with a row input (`row`) takes its inputs from the row
 * above and its formulas from the column to the left; one with a column input, the other way round. A two-way table
 * puts the row above's values into `input1` and the left column's into `input2`, and its formula is at the corner.
 */
export interface DataTable { r1: number; c1: number; r2: number; c2: number; input1: string; input2?: string; twoD: boolean; row: boolean; /** An input cell was deleted: its results are #REF!. */ lost?: boolean }

export interface Hyperlink { url?: string; location?: string; tooltip?: string }

/** A cell's comment: an Excel note, or a threaded comment with its replies. */
export interface CellComment {
	text: string;
	author?: string;
	/** A threaded comment (Excel 365) with its replies, each with its id in the file. */
	thread?: { id?: string; author?: string; text: string }[];
	/** Whether a threaded comment is resolved. */
	resolved?: boolean;
}

export interface DefinedName {
	name: string;
	/** Index of the sheet the name belongs to; undefined for workbook-wide names. */
	scope?: number;
	formula: string;
	/** The note Excel's Name Manager keeps with it. */
	comment?: string;
	/** A name an add-in keeps for itself (Solver's, say), which Excel's Name Manager doesn't list. */
	hidden?: boolean;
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
	/** Its look (Table Design): the style's name (none when it has no style) and what the style shows. */
	style?: { name?: string; rowStripes: boolean; columnStripes: boolean; firstColumn: boolean; lastColumn: boolean };
	/** It shows filter buttons on its header row. */
	filterButtons?: boolean;
}

export interface Workbook {
	sheets: Sheet[];
	/** When the file was last saved (its core properties' modified date), in milliseconds since 1970. */
	savedAt?: number;
	names: DefinedName[];
	date1904: boolean;
	tables?: TableDef[];
	/** The file's cell formats, by the index cells refer to. */
	styles?: CellStyle[];
	/** The formats conditional formatting rules apply, by their dxfId. */
	dxfs?: Partial<CellStyle>[];
	/** Read from a .csv or .tsv file: one sheet, named after the file. */
	csv?: boolean;
	/** Sheets that hold just a chart, each with how many worksheets come before it in the file's tab order. */
	chartSheets?: { name: string; at: number; page?: PageSetup }[];
	/** The workbooks formulas link to, [1] first; null for one the file keeps nothing of. */
	links?: (LinkedBook | null)[];
	/** The pivot tables GETPIVOTDATA can read. */
	pivots?: PivotData[];
}

/** A workbook formulas link to ([1]Sheet1!A1): the values of its cells Excel last saved, which Excel itself calculates
 *  with until it can open that workbook. */
export interface LinkedBook {
	/** Its sheets, in its own order, and the cells Excel kept of each. */
	sheets: { name: string; cells: [string, CellValue][] }[];
	/** Its names formulas use ([1]!Rate): what each refers to, and the sheet it belongs to (an index into `sheets`). */
	names: { name: string; refersTo: string; sheet?: number }[];
	/** Where the file is, as Excel saved it: "Book2.xlsx", "../Data/Book2.xlsx", "file:///C:\Reports\Book2.xlsx". */
	target?: string;
}

export type ParseXml = (xml: string) => Document;

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

/** How many empty cells of a sheet have their formats kept, when those don't show. */
const MAX_BLANK = 50_000;

/** A new element in a part's own namespace: a workbook saved as "Strict Open XML" has a different one. */
export const newElement = (doc: Document, name: string): Element => doc.createElementNS(doc.documentElement?.namespaceURI ?? NS_MAIN, name);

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

/** A cell's format (its place in the workbook's styles): its own, or an empty one's row's or column's. */
export function styleIndex(sheet: Sheet, ref: string, cell = sheet.cells.get(ref)): number {
	if (cell) return cell.style ?? 0;
	const own = sheet.blank?.get(ref);
	if (own !== undefined || !sheet.lines) return own ?? 0;
	const at = parseA1(ref);
	return at ? emptyCellStyle(sheet.lines, at.row, at.col) : 0;
}

/** A sheet's hyperlinks: each cell's, from <hyperlinks>, with web addresses from the sheet's relationships. */
async function sheetHyperlinks(zip: Parts, parseXml: ParseXml, part: string, xml: string): Promise<Map<string, Hyperlink>> {
	const out = new Map<string, Hyperlink>();
	const external = new Map<string, string>();
	const relsXml = await readText(zip, relsPath(part));
	for (const r of relsXml ? all(parseXml(relsXml), "Relationship") : []) {
		if (r.getAttribute("TargetMode") === "External" && r.getAttribute("Id")) external.set(r.getAttribute("Id")!, r.getAttribute("Target") ?? "");
	}
	const attr = (tag: string, name: string) => {
		const m = new RegExp(`\\s${name}\\s*=\\s*("([^"]*)"|'([^']*)')`).exec(tag);
		return m ? unescapeText(decode(m[2] ?? m[3] ?? "")) : undefined;
	};
	for (const m of xml.matchAll(/<(?:\w+:)?hyperlink\b[^>]*>/g)) {
		const tag = m[0];
		const ref = attr(tag, "ref");
		if (!ref) continue;
		const id = attr(tag, "r:id") ?? attr(tag, "\\w+:id");
		const link: Hyperlink = {};
		const url = id ? external.get(id) : undefined;
		if (url) link.url = url + (attr(tag, "location") ? `#${attr(tag, "location")}` : "");
		else if (attr(tag, "location")) link.location = attr(tag, "location");
		const tip = attr(tag, "tooltip");
		if (tip) link.tooltip = tip;
		if (!link.url && !link.location) continue;
		const [a, b] = ref.replace(/\$/g, "").split(":");
		const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
		if (!p || !q) continue;
		for (let r = p.row; r <= Math.min(q.row, p.row + 1000); r++) for (let c = p.col; c <= Math.min(q.col, p.col + 100); c++) out.set(`${indexToCol(c)}${r}`, link);
	}
	return out;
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

/** Text as Excel writes it: characters XML can't hold (control characters other than tab and newline) as _xHHHH_, and "_x" as "_x005F_x". */
export function escapeText(s: string): string {
	return s.replace(/_x(?=[0-9A-Fa-f]{4}_)/g, "_x005F_x")
		// eslint-disable-next-line no-control-regex -- these are the characters being escaped
		.replace(/[\x00-\x08\x0B-\x1F\uFFFE\uFFFF]/g, (ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`);
}

// ---------- workbook ----------

/** The cell metadata (cm) that says an array formula isn't dynamic, as Ingot's copy of an .ods file has for all of its. */
function heldArrays(xml: string | null, parseXml: ParseXml): Set<string> {
	const out = new Set<string>();
	if (!xml || !/fDynamic\s*=\s*["'](?:0|false)["']/.test(xml)) return out;
	const doc = parseXml(xml);
	const types = all(doc, "metadataType").map((t) => t.getAttribute("name"));
	const future = all(doc, "futureMetadata").find((f) => f.getAttribute("name") === "XLDAPR");
	const blocks = future ? children(future, "bk") : [];
	const cells = all(doc, "cellMetadata")[0];
	(cells ? children(cells, "bk") : []).forEach((bk, i) => {
		const rc = children(bk, "rc").find((r) => types[Number(r.getAttribute("t")) - 1] === "XLDAPR");
		const block = rc ? blocks[Number(rc.getAttribute("v"))] : undefined;
		if (block && all(block, "dynamicArrayProperties").some((p) => ["0", "false"].includes(p.getAttribute("fDynamic") ?? ""))) out.add(String(i + 1));
	});
	return out;
}

/** fast: false reads every sheet through parseXml, as the scanner's reference. */
export async function readWorkbook(data: ArrayBuffer | Uint8Array, parseXml: ParseXml, options: { fast?: boolean } = {}): Promise<Workbook> {
	const fast = options.fast ?? true;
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
	let stylesXml: string | null = null, themeXml: string | null = null, sstXml: string | null = null;
	let held = new Set<string>();
	/** People who wrote threaded comments, by id. */
	const people = new Map<string, string>();
	for (const r of rels.values()) {
		if (r.type.endsWith("/person")) {
			const xml = await readText(zip, r.target);
			for (const p of xml ? all(parseXml(xml), "person") : []) people.set(p.getAttribute("id") ?? "", p.getAttribute("displayName") ?? "");
		}
		if (r.type.endsWith("/sheetMetadata")) held = heldArrays(await readText(zip, r.target), parseXml);
		if (r.type.endsWith("/sharedStrings")) sstXml = await readText(zip, r.target);
		else if (r.type.endsWith("/styles")) stylesXml = await readText(zip, r.target);
		else if (r.type.endsWith("/theme")) themeXml = await readText(zip, r.target);
	}
	if (sstXml) {
		const items = all(parseXml(sstXml), "si");
		shared = items.map(richText);
		const colors = themeColors(themeXml ? parseXml(themeXml) : null);
		const runs = items.map((si) => richRuns(si, colors, unescapeText));
		if (runs.some(Boolean)) RICH.set(shared, runs);
	}
	const stylesDoc = stylesXml ? parseXml(stylesXml) : null, themeDoc = themeXml ? parseXml(themeXml) : null;
	const styles = readStyleSheet(stylesDoc, themeDoc);
	const dxfs = readDxfs(stylesDoc, themeDoc);
	const theme = themeColors(themeDoc);
	const inline: InlineRich = { parse: parseXml, theme };
	const formats = styles.map((s) => s.fmt);
	// Empty cells that show something or can be typed in.
	const visible = new Set<number>();
	styles.forEach((s, i) => { if (s.fill || s.border || s.diagonal || s.unlocked) visible.add(i); });

	const sheets: Sheet[] = [];
	const tables: TableDef[] = [];
	const chartSheets: { name: string; at: number; page?: PageSetup }[] = [];
	const pivots: PivotData[] = [];
	// A name's localSheetId counts every sheet in the tab order, chart sheets too; this is each one's worksheet index.
	const worksheetAt: (number | undefined)[] = [];
	for (const s of all(wb, "sheet")) {
		worksheetAt.push(undefined);
		const name = s.getAttribute("name") ?? `Sheet${sheets.length + 1}`;
		const rid = s.getAttributeNS(NS_REL, "id") ?? s.getAttribute("r:id");
		const target = rid ? rels.get(rid) : undefined;
		if (target?.type.endsWith("/chartsheet")) {
			const own = await readText(zip, target.target) ?? "", page = pageSetup(own);
			if (page?.headerFooter) {
				const pictures = await headerPictures(zip, parseXml, target.target, own);
				if (pictures) page.headerFooter.pictures = pictures;
			}
			// A chart sheet prints on its side unless it says otherwise.
			chartSheets.push({ name, at: sheets.length, page: { ...page, landscape: !/<(?:\w+:)?pageSetup\b[^>]*\borientation\s*=\s*["']portrait["']/.test(own) } });
		}
		if (!target || !target.type.endsWith("/worksheet")) continue; // chart sheets, dialog sheets
		const xml = await readText(zip, target.target);
		const lines = xml !== null ? lineFormats(xml) : undefined;
		const protection = xml !== null ? readProtection(xml, lines) : undefined;
		// Where rows or columns have formats, an empty cell the file lists goes by its own, even the default.
		const each = !!lines && (lines.cols.some((c) => c[2]) || lines.rows.size > 0 || !!protection && lines.cols.length > 0);
		const sheet = (xml !== null && fast ? scanSheet(name, xml, shared, formats, date1904, visible, each, inline, held) : null) ?? readSheet(name, xml ? parseXml(xml) : null, shared, formats, date1904, visible, each, inline, held);
		if (protection) sheet.protection = protection;
		if (each) sheet.lines = lines;
		const frozen = xml !== null ? frozenPanes(xml) : null;
		if (frozen) sheet.frozen = frozen;
		const hides = xml !== null ? hiddenByView(xml) : null;
		if (hides) sheet.hides = hides;
		if (xml !== null) Object.assign(sheet, savedView(xml));
		if (xml !== null) {
			const cols = sheetColumns(xml);
			if (cols.widths.size) sheet.widths = cols.widths;
			if (cols.defaultWidth) sheet.defaultWidth = cols.defaultWidth;
			if (cols.hidden.size) sheet.hiddenCols = cols.hidden;
			if (cols.levels.size || cols.collapsed.size) {
				const o = outlineOf(sheet);
				o.cols = cols.levels;
				o.collapsedCols = cols.collapsed;
			}
			if (sheet.outline) {
				if (cols.above) sheet.outline.above = true;
				if (cols.left) sheet.outline.left = true;
			}
			const merges = sheetMerges(xml);
			if (merges.length) sheet.merges = merges;
			// Only a filter that's filtering: rows hidden under one that isn't were hidden by hand.
			const tail = xml.slice(Math.max(0, xml.search(/<\/(?:\w+:)?sheetData>/))).replace(/<((?:\w+:)?customSheetViews)\b[\s\S]*?<\/\1>/, "");
			const open = /<(?:\w+:)?autoFilter\b[^>]*\bref\s*=\s*["']([^"']+)["'][^>]*>/.exec(tail);
			const body = open && !open[0].endsWith("/>") ? tail.slice(open.index, tail.search(/<\/(?:\w+:)?autoFilter>/)) : "";
			const filter = open && /<(?:\w+:)?filterColumn\b/.test(body) ? open : null;
			const rows = filter ? filterRows(filter[1]!) : null;
			if (rows) (sheet.filters ??= []).push(rows);
			const own = open ? readAutoFilter(tail.slice(open.index)) : null;
			if (own) (sheet.autoFilters ??= []).push(own);
			const sparklines = readSparklines(xml, parseXml, theme);
			if (sparklines.length) sheet.sparklines = sparklines;
			const conditions = sheetConditions(xml, parseXml, theme, (dxf) => readDxf(dxf, themeColors(themeDoc)));
			if (conditions.length) sheet.conditions = conditions;
			const validations = sheetValidations(xml, parseXml);
			if (validations.length) sheet.validations = validations;
			const tab = /<(?:\w+:)?tabColor\b/.test(xml) ? readTabColor(xml, theme, parseXml) : undefined;
			if (tab) sheet.tabColor = tab;
			const page = pageSetup(xml);
			if (page) sheet.page = page;
			if (page?.headerFooter) {
				const pictures = await headerPictures(zip, parseXml, target.target, xml);
				if (pictures) page.headerFooter.pictures = pictures;
			}
		}
		if (xml !== null && /<(?:\w+:)?hyperlink\b/.test(xml)) {
			const links = await sheetHyperlinks(zip, parseXml, target.target, xml);
			if (links.size) sheet.hyperlinks = links;
		}
		if (/^(hidden|veryHidden)$/.test(s.getAttribute("state") ?? "")) sheet.hidden = true;
		worksheetAt[worksheetAt.length - 1] = sheets.length;
		sheets.push(sheet);
		const sheetRels = [...(await readRels(zip, parseXml, target.target)).values()];
		const comments = await readComments(zip, parseXml, sheetRels, people);
		if (comments.size) sheet.comments = comments;
		for (const r of sheetRels) {
			if (r.type.endsWith("/pivotTable")) {
				const def = await readText(zip, r.target);
				const cacheRel = [...(await readRels(zip, parseXml, r.target)).values()].find((x) => x.type.endsWith("/pivotCacheDefinition"));
				const cache = cacheRel ? await readText(zip, cacheRel.target) : null;
				const data = def && cache ? pivotData(name, parseXml(def), parseXml(cache)) : null;
				if (data) pivots.push(data);
				continue;
			}
			if (!r.type.endsWith("/table")) continue;
			const t = await readText(zip, r.target);
			const table = t ? all(parseXml(t), "table")[0] : undefined;
			const tableName = table?.getAttribute("displayName") ?? table?.getAttribute("name");
			const ref = table?.getAttribute("ref");
			if (!table || !tableName || !ref) continue;
			const tableFilter = all(table, "autoFilter").find((f) => all(f, "filterColumn").length);
			const tableAf = /<(?:\w+:)?autoFilter\b/.test(t!) ? readAutoFilter(t!.slice(t!.search(/<(?:\w+:)?autoFilter\b/)), tableName, ref) : null;
			if (tableAf) {
				const own = sheets.find((x) => x.name === name);
				if (own) (own.autoFilters ??= []).push(tableAf);
			}
			const tableRows = tableFilter ? filterRows(tableFilter.getAttribute("ref") ?? ref) : null;
			if (tableRows) {
				const own = sheets.find((x) => x.name === name);
				if (own) (own.filters ??= []).push(tableRows);
			}
			tables.push({
				name: tableName, sheet: name, ref,
				columns: all(table, "tableColumn").map((c) => unescapeText(c.getAttribute("name") ?? "")),
				headerRows: Number(table.getAttribute("headerRowCount") ?? 1),
				totalsRows: Number(table.getAttribute("totalsRowCount") ?? 0),
				...tableLook(table),
			});
		}
	}
	const names: DefinedName[] = [];
	for (const d of all(wb, "definedName")) {
		const name = d.getAttribute("name") ?? "";
		const local = d.getAttribute("localSheetId");
		const scope = local === null ? undefined : worksheetAt[Number(local)];
		if (name === "_xlnm.Print_Area" && scope !== undefined && d.textContent) sheets[scope]!.printArea = d.textContent;
		if (name === "_xlnm.Print_Titles" && scope !== undefined && d.textContent) sheets[scope]!.printTitles = d.textContent;
		// Built-in names (print areas, filters) and hidden helper names aren't used in formulas.
		if (!name || name.startsWith("_xlnm.") || !d.textContent) continue;
		// A name for a chart sheet (or a sheet that isn't there) can't be used in a worksheet's formulas.
		if (local !== null && scope === undefined) continue;
		const comment = d.getAttribute("comment"), hidden = d.getAttribute("hidden");
		names.push({ name, scope, formula: d.textContent, ...(comment ? { comment } : {}), ...(hidden === "1" || hidden === "true" ? { hidden: true } : {}) });
	}
	const links: (LinkedBook | null)[] = [];
	for (const e of all(wb, "externalReference")) {
		const rid = e.getAttributeNS(NS_REL, "id") ?? e.getAttribute("r:id");
		const part = rid ? rels.get(rid)?.target : undefined;
		const xml = part ? await readText(zip, part) : null;
		const link = xml ? readLink(parseXml(xml)) : null;
		const target = link && part ? await linkTarget(zip, parseXml, part, xml!) : null;
		links.push(link && target ? { ...link, target } : link);
	}
	const coreXml = await readText(zip, [...rootRels.values()].find((r) => r.type.endsWith("/core-properties"))?.target ?? "docProps/core.xml");
	const modified = coreXml ? Date.parse(all(parseXml(coreXml), "modified")[0]?.textContent?.trim() ?? "") : NaN;
	return { sheets, names, date1904, tables, styles, ...(Number.isFinite(modified) ? { savedAt: modified } : {}), ...(dxfs.length ? { dxfs } : {}), ...(chartSheets.length ? { chartSheets } : {}), ...(links.some((l) => l) ? { links } : {}), ...(pivots.length ? { pivots } : {}) };
}

/** The file an external link part points at, from its own relationships; null when Excel didn't know the path (xlPathMissing). */
async function linkTarget(zip: Parts, parseXml: ParseXml, part: string, xml: string): Promise<string | null> {
	const id = /<(?:\w+:)?externalBook\b[^>]*?\s(?:\w+:)?id\s*=\s*["']([^"']*)["']/.exec(xml)?.[1];
	const relsXml = id ? await readText(zip, relsPath(part)) : null;
	const rel = relsXml ? all(parseXml(relsXml), "Relationship").find((r) => r.getAttribute("Id") === id) : undefined;
	if (!rel || /xlPathMissing$/i.test(rel.getAttribute("Type") ?? "")) return null;
	return rel.getAttribute("Target") || null;
}

/** What a workbook keeps of one it links to: its sheet names, names and the cell values Excel last saw. */
function readLink(doc: Document): LinkedBook | null {
	const book = all(doc, "externalBook")[0];
	if (!book) return null; // DDE and OLE links
	const sheets = all(book, "sheetName").map((n) => ({ name: n.getAttribute("val") ?? "", cells: [] as [string, CellValue][] }));
	for (const data of all(book, "sheetData")) {
		const sheet = sheets[Number(data.getAttribute("sheetId"))];
		// Excel couldn't read that sheet when it last tried; its formulas show #REF!, as Excel's would.
		if (!sheet || data.getAttribute("refreshError") === "1") continue;
		for (const c of all(data, "cell")) {
			const ref = c.getAttribute("r")?.toUpperCase(), v = children(c, "v")[0]?.textContent;
			if (!ref || v === undefined || v === null) continue;
			const t = c.getAttribute("t") ?? "n";
			sheet.cells.push([ref, t === "n" ? Number(v) : t === "b" ? v === "1" || v === "true" : v]);
		}
	}
	const names = all(book, "definedName").flatMap((d) => {
		const name = d.getAttribute("name"), refersTo = d.getAttribute("refersTo");
		if (!name || !refersTo) return [];
		const at = d.getAttribute("sheetId");
		return [{ name, refersTo: refersTo.replace(/^=/, ""), ...(at !== null ? { sheet: Number(at) } : {}) }];
	});
	return { sheets, names };
}

/** A sheet's notes and threaded comments. Excel also writes a note for each threaded comment, for older versions; the thread wins. */
async function readComments(zip: Parts, parseXml: ParseXml, rels: { type: string; target: string }[], people: Map<string, string>): Promise<Map<string, CellComment>> {
	const out = new Map<string, CellComment>();
	for (const r of rels.filter((x) => x.type.endsWith("/comments"))) {
		const xml = await readText(zip, r.target);
		if (!xml) continue;
		const doc = parseXml(xml);
		const authors = all(doc, "author").map((a) => a.textContent ?? "");
		for (const c of all(doc, "comment")) {
			const ref = c.getAttribute("ref")?.toUpperCase();
			const body = children(c, "text")[0];
			if (!ref || !body) continue;
			const comment: CellComment = { text: richText(body) };
			const author = authors[Number(c.getAttribute("authorId") ?? -1)];
			if (author) comment.author = author;
			out.set(ref, comment);
		}
	}
	for (const r of rels.filter((x) => x.type.endsWith("/threadedComment"))) {
		const xml = await readText(zip, r.target);
		if (!xml) continue;
		const roots = new Map<string, string>();
		for (const c of all(parseXml(xml), "threadedComment")) {
			const ref = c.getAttribute("ref")?.toUpperCase();
			const parent = c.getAttribute("parentId");
			const at = ref ?? (parent ? roots.get(parent) : undefined);
			if (!at) continue;
			if (!parent) roots.set(c.getAttribute("id") ?? "", at);
			const entry: { id?: string; author?: string; text: string } = { text: text(children(c, "text")[0]) };
			const id = c.getAttribute("id");
			if (id) entry.id = id;
			const author = people.get(c.getAttribute("personId") ?? "");
			if (author) entry.author = author;
			const cur = out.get(at);
			if (cur?.thread && parent) cur.thread.push(entry);
			else {
				const comment: CellComment = { text: entry.text, thread: [entry] };
				if (entry.author) comment.author = entry.author;
				if (["1", "true"].includes(c.getAttribute("done") ?? "")) comment.resolved = true;
				out.set(at, comment);
			}
		}
	}
	return out;
}

/** parseA1 for the plain "AB12" Excel writes in r attributes, without a regex; anything else goes to parseA1. */
function quickA1(ref: string): { row: number; col: number } | null {
	let col = 0, i = 0;
	const n = ref.length;
	for (; i < n && i < 3; i++) {
		const ch = ref.charCodeAt(i);
		if (ch >= 65 && ch <= 90) col = col * 26 + ch - 64;
		else break;
	}
	if (i === 0 || i === n) return parseA1(ref);
	let row = 0;
	for (let j = i; j < n; j++) {
		const ch = ref.charCodeAt(j);
		if (ch < 48 || ch > 57) return parseA1(ref);
		row = row * 10 + ch - 48;
	}
	return { row, col };
}

/** What a <c> element holds, taken apart: the same whether it came from a parsed document or the fast scanner. */
/** A data table's <f> attributes. */
interface DataTableAttrs { dt2D: string | null; dtr: string | null; r1: string | null; r2: string | null; del1: string | null; del2: string | null }

interface RawCell {
	/** The cell's r, t and s attributes, null when missing. */
	r: string | null;
	t: string | null;
	s: string | null;
	/** Its cm attribute, which marks a dynamic array. */
	cm?: string | null;
	/** Its vm attribute: a picture in the cell, or a linked data type. */
	vm?: string | null;
	/** Text of the first <v>, null when there's no <v>. */
	v: string | null;
	/** The first <f>: its text and attributes. */
	f: { text: string; t: string | null; si: string | null; ref: string | null; table?: DataTableAttrs } | null;
	/** Rich text of the first <is>, null when there's no <is>. */
	is: string | null;
	/** The first <is>'s runs, when it has formatted ones. */
	rich?: RichRun[];
}

export interface Outline {
	rows: Map<number, number>;
	cols: Map<number, number>;
	collapsedRows: Set<number>;
	collapsedCols: Set<number>;
	above?: boolean;
	left?: boolean;
}

/** A sheet's outline, made when it first needs one. */
export function outlineOf(sheet: Sheet): Outline {
	return (sheet.outline ??= { rows: new Map(), cols: new Map(), collapsedRows: new Set(), collapsedCols: new Set() });
}

const yes = (v: string | null | undefined) => v === "1" || v === "true";

/** Turns raw <c> elements into the sheet's cells, in document order; rows come with their r attribute. */
class SheetBuilder {
	sheet: Sheet;
	private rowNum = 0;
	private colNum = 0;
	/** Shared formulas: the first cell holds the text, later cells only an index into this map. */
	private sharedFormulas = new Map<string, { formula: string; row: number; col: number }>();

	constructor(name: string, private shared: string[], private formats: string[], private date1904: boolean, private visible: Set<number>, private each: boolean, private held: Set<string>) {
		this.sheet = { name, cells: new Map(), rows: 0, cols: 0 };
	}

	row(r: string | null, ht: string | null = null, custom: string | null = null, hidden: string | null = null, level: string | null = null, collapsed: string | null = null): void {
		this.rowNum = Number(r ?? this.rowNum + 1);
		this.colNum = 0;
		const n = Math.min(7, Math.floor(Number(level ?? 0)));
		if (n > 0) outlineOf(this.sheet).rows.set(this.rowNum, n);
		if (yes(collapsed)) outlineOf(this.sheet).collapsedRows.add(this.rowNum);
		if (hidden === "1" || hidden === "true") (this.sheet.hiddenRows ??= new Set()).add(this.rowNum);
		else if (ht !== null && (custom === "1" || custom === "true")) {
			const pt = Number(ht);
			if (pt >= 0 && Number.isFinite(pt)) (this.sheet.heights ??= new Map()).set(this.rowNum, ptToPx(pt));
		}
	}

	/** A cell that can't hold anything (no value, no formula): only moves the column along. */
	skip(r: string | null, s: string | null = null): void {
		const pos = r === null ? null : quickA1(r);
		this.colNum = pos ? pos.col : this.colNum + 1;
		this.blank(s);
	}

	/** Remembers an empty cell's format: any, up to a point, and past that only one that shows or that unlocks the cell (`each`: all of them). */
	private blank(s: string | null): void {
		const style = Number(s ?? 0);
		if (!this.each && (!style || (this.sheet.blank?.size ?? 0) >= MAX_BLANK && !this.visible.has(style))) return;
		(this.sheet.blank ??= new Map()).set(`${indexToCol(this.colNum)}${this.rowNum}`, style);
	}

	cell(raw: RawCell): void {
		const pos = raw.r === null ? null : quickA1(raw.r);
		this.colNum = pos ? pos.col : this.colNum + 1;
		const rowNum = this.rowNum, colNum = this.colNum;
		let formula: string | undefined;
		const f = raw.f;
		if (f?.table && f.ref) {
			const [a, b = a] = f.ref.split(":");
			const p = quickA1(a!), q = quickA1(b!);
			const input1 = f.table.r1 ? quickA1(f.table.r1) : null, input2 = f.table.r2 ? quickA1(f.table.r2) : null;
			const twoD = f.table.dt2D === "1" || f.table.dt2D === "true";
			if (p && q && input1 && (!twoD || input2)) {
				(this.sheet.dataTables ??= []).push({
					r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col),
					input1: `${indexToCol(input1.col)}${input1.row}`, ...input2 && twoD ? { input2: `${indexToCol(input2.col)}${input2.row}` } : {},
					twoD, row: f.table.dtr === "1" || f.table.dtr === "true",
					...[f.table.del1, twoD ? f.table.del2 : null].some((x) => x === "1" || x === "true") ? { lost: true } : {},
				});
			}
		}
		if (f) {
			if (f.t === "shared") {
				const si = f.si ?? "";
				if (f.text) {
					this.sharedFormulas.set(si, { formula: f.text, row: rowNum, col: colNum });
					formula = f.text;
				} else {
					const master = this.sharedFormulas.get(si);
					if (master) formula = moveFormula(master.formula, rowNum - master.row, colNum - master.col);
				}
			}
			formula ??= f.text || undefined;
		}
		const cell = makeCell(raw, formula, this.shared, this.formats, this.date1904, this.held);
		if (!cell) {
			this.blank(raw.s);
			return;
		}
		this.sheet.cells.set(`${indexToCol(colNum)}${rowNum}`, cell);
		this.sheet.rows = Math.max(this.sheet.rows, rowNum);
		this.sheet.cols = Math.max(this.sheet.cols, colNum);
	}
}

/** Frozen rows and columns, from the first sheet view's pane (which comes before the cells). */
/** A sheet's merged cells, from its <mergeCells>; single cells and ranges past Excel's grid are left out. */
/** The rows of a filter's range, first and last. */
function filterRows(ref: string): [number, number] | null {
	const [a, b] = ref.replace(/\$/g, "").split(":");
	const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
	return p && q ? [Math.min(p.row, q.row), Math.max(p.row, q.row)] : null;
}

export function sheetMerges(xml: string): { r1: number; c1: number; r2: number; c2: number }[] {
	const out: { r1: number; c1: number; r2: number; c2: number }[] = [];
	const at = xml.search(/<(?:\w+:)?mergeCells[\s>]/);
	if (at < 0) return out;
	for (const m of xml.slice(at).matchAll(/<(?:\w+:)?mergeCell\b[^>]*\bref\s*=\s*["']([^"']+)["']/g)) {
		const [a, b] = m[1]!.replace(/\$/g, "").split(":");
		const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
		if (!p || !q) continue;
		const rect = { r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col) };
		if (rect.r1 !== rect.r2 || rect.c1 !== rect.c2) out.push(rect);
	}
	return out;
}

/** Whether a sheet's view leaves out its gridlines or its zeros; null when it shows both. */
export function hiddenByView(xml: string): { grid: boolean; zeros: boolean } | null {
	const end = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	const view = /<(?:\w+:)?sheetView\b([^>]*)>/.exec(end < 0 ? xml : xml.slice(0, end))?.[1];
	if (!view) return null;
	const off = (name: string) => new RegExp(`\\b${name}\\s*=\\s*["'](?:0|false)["']`).test(view);
	const grid = off("showGridLines"), zeros = off("showZeros");
	return grid || zeros ? { grid, zeros } : null;
}

export function frozenPanes(xml: string): { rows: number; cols: number } | null {
	const end = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	const head = end < 0 ? xml : xml.slice(0, end);
	const pane = /<(?:\w+:)?pane\b([^>]*)>/.exec(head);
	if (!pane) return null;
	const attr = (n: string) => new RegExp(`\\b${n}\\s*=\\s*["']([^"']*)["']`).exec(pane[1]!)?.[1];
	if (!/^frozen/.test(attr("state") ?? "")) return null;
	const rows = Math.max(0, Math.floor(Number(attr("ySplit") ?? 0))), cols = Math.max(0, Math.floor(Number(attr("xSplit") ?? 0)));
	return rows || cols ? { rows, cols } : null;
}

/** A table's style options and whether it has filter buttons. */
function tableLook(table: Element): Pick<TableDef, "style" | "filterButtons"> {
	const info = all(table, "tableStyleInfo")[0];
	const on = (k: string) => ["1", "true"].includes(info?.getAttribute(k) ?? "");
	return {
		filterButtons: all(table, "autoFilter").length > 0,
		...(info ? { style: { ...(info.getAttribute("name") ? { name: info.getAttribute("name")! } : {}), rowStripes: on("showRowStripes"), columnStripes: on("showColumnStripes"), firstColumn: on("showFirstColumn"), lastColumn: on("showLastColumn") } } : {}),
	};
}

/** What a sheet reader needs to read an inline string's runs: the XML parser and the theme's colours. */
export interface InlineRich {
	parse: ParseXml;
	theme: string[];
}

function readSheet(name: string, doc: Document | null, shared: string[], formats: string[], date1904: boolean, visible = new Set<number>(), each = false, inline?: InlineRich, held = new Set<string>()): Sheet {
	const b = new SheetBuilder(name, shared, formats, date1904, visible, each, held);
	if (!doc) return b.sheet;
	const data = all(doc, "sheetData")[0];
	if (!data) return b.sheet;
	for (const row of children(data, "row")) {
		b.row(row.getAttribute("r"), row.getAttribute("ht"), row.getAttribute("customHeight"), row.getAttribute("hidden"), row.getAttribute("outlineLevel"), row.getAttribute("collapsed"));
		for (const c of children(row, "c")) {
			const v = child(c, "v"), f = child(c, "f"), is = child(c, "is");
			b.cell({
				r: c.getAttribute("r"), t: c.getAttribute("t"), s: c.getAttribute("s"), cm: c.getAttribute("cm"), vm: c.getAttribute("vm"),
				v: v ? text(v) : null,
				f: f ? { text: text(f), t: f.getAttribute("t"), si: f.getAttribute("si"), ref: f.getAttribute("ref"), ...f.getAttribute("t") === "dataTable" ? { table: { dt2D: f.getAttribute("dt2D"), dtr: f.getAttribute("dtr"), r1: f.getAttribute("r1"), r2: f.getAttribute("r2"), del1: f.getAttribute("del1"), del2: f.getAttribute("del2") } } : {} } : null,
				is: is ? richText(is) : null,
				...(is && inline ? { rich: richRuns(is, inline.theme, unescapeText) } : {}),
			});
		}
	}
	return b.sheet;
}

const ENTITY = /&(?:#x([0-9A-Fa-f]+)|#(\d+)|(lt|gt|amp|quot|apos));/g;
const NAMED: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };
const decode = (s: string) => s.includes("&") ? s.replace(ENTITY, (_, hex?: string, dec?: string, name?: string) =>
	name ? NAMED[name]! : String.fromCodePoint(hex ? parseInt(hex, 16) : Number(dec))) : s;
const TAG = /<(\/?)([^\s<>/!?]+)((?:\s+[^\s=<>/]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/y;
const ATTR = /([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
const local = (name: string) => name.slice(name.indexOf(":") + 1);

/**
 * Reads a worksheet's cells straight from its XML text, without building a document: several times faster on big
 * sheets. Gives exactly what readSheet gives; returns null for anything it isn't sure of (a DOCTYPE, malformed tags),
 * and the document reader takes over.
 */
export function scanSheet(name: string, xml: string, shared: string[], formats: string[], date1904: boolean, visible = new Set<number>(), each = false, inline?: InlineRich, held = new Set<string>()): Sheet | null {
	if (xml.includes("<!DOCTYPE")) return null; // custom entities
	if (xml.includes("\r")) xml = xml.replace(/\r\n?/g, "\n");
	const b = new SheetBuilder(name, shared, formats, date1904, visible, each, held);
	/** One attribute's value. The usual form, name="value" after a space, is found directly; anything else is parsed in full. */
	const attr = (src: string, name: string): string | null => {
		if (!src) return null;
		if (src.includes("'") || src.includes("\t") || src.includes("\n") || src.includes(" =") || src.includes("= ")) return attrs(src).get(name) ?? null;
		const k = src.indexOf(` ${name}="`);
		if (k < 0) return null;
		const from = k + name.length + 3;
		return decode(src.slice(from, src.indexOf('"', from)));
	};
	const attrs = (src: string) => {
		const out = new Map<string, string>();
		if (!src) return out;
		ATTR.lastIndex = 0;
		for (let m; (m = ATTR.exec(src));) out.set(m[1]!, decode((m[2] ?? m[3]!).replace(/[\t\n]/g, " ")));
		return out;
	};

	// Element names from the root down; null above sheetData, then counted from it.
	const stack: string[] = [];
	let dataDepth = -1; // stack depth of <sheetData>, once found
	let done = false;
	let cell: RawCell | null = null;
	/** Where text goes: the first <v>, the first <f>, or a <t> inside the first <is> (not under <rPh>). */
	let into: "v" | "f" | "t" | null = null;
	let intoDepth = 0;
	let isDepth = -1, phonetic = 0;
	/** Where the first <is> starts in the text, its tag, and whether it holds runs (<r>). */
	let isStart = -1, isTag = "", isRuns = false, isXml = "";
	let vText = "", fText = "", isText = "";
	let fAttrs: Map<string, string> | null = null;
	let hasV = false, hasF = false, hasIs = false;
	const append = (t: string) => {
		if (into === "v") vText += t;
		else if (into === "f") fText += t;
		else if (into === "t" && !phonetic) isText += t;
	};

	let i = 0;
	const n = xml.length;
	while (i < n && !done) {
		const lt = xml.indexOf("<", i);
		if (lt < 0) break;
		if (into && lt > i) append(decode(xml.slice(i, lt)));
		if (xml.startsWith("<!--", lt)) {
			const e = xml.indexOf("-->", lt + 4);
			if (e < 0) return null;
			i = e + 3;
			continue;
		}
		if (xml.startsWith("<![CDATA[", lt)) {
			const e = xml.indexOf("]]>", lt + 9);
			if (e < 0) return null;
			if (into) append(xml.slice(lt + 9, e));
			i = e + 3;
			continue;
		}
		if (xml.startsWith("<?", lt)) {
			const e = xml.indexOf("?>", lt + 2);
			if (e < 0) return null;
			i = e + 2;
			continue;
		}
		TAG.lastIndex = lt;
		const m = TAG.exec(xml);
		if (!m) return null;
		i = TAG.lastIndex;
		const closing = m[1] === "/", selfClosing = m[4] === "/";
		const tag = local(m[2]!);
		if (closing) {
			const open = stack.pop();
			if (open === undefined || local(open) !== tag || open !== m[2]) return null;
			const depth = stack.length; // depth of the element just closed
			if (into && depth === intoDepth) into = null;
			if (tag === "rPh" && phonetic) phonetic--;
			if (depth === isDepth) {
				isDepth = -1;
				if (isRuns) isXml = xml.slice(isStart, i);
			}
			if (dataDepth >= 0) {
				if (depth === dataDepth + 2 && tag === "c" && cell) {
					cell.v = hasV ? vText : null;
					cell.f = hasF ? { text: fText, t: fAttrs!.get("t") ?? null, si: fAttrs!.get("si") ?? null, ref: fAttrs!.get("ref") ?? null, ...fAttrs!.get("t") === "dataTable" ? { table: { dt2D: fAttrs!.get("dt2D") ?? null, dtr: fAttrs!.get("dtr") ?? null, r1: fAttrs!.get("r1") ?? null, r2: fAttrs!.get("r2") ?? null, del1: fAttrs!.get("del1") ?? null, del2: fAttrs!.get("del2") ?? null } } : {} } : null;
					cell.is = hasIs ? unescapeText(isText) : null;
					if (isXml && inline) {
						const rich = inlineRuns(isXml, isTag, inline);
						if (rich) cell.rich = rich;
					}
					b.cell(cell);
					cell = null;
				}
				if (depth === dataDepth) done = true;
			}
			continue;
		}
		const depth = stack.length; // depth of this new element
		const parent = depth ? local(stack[depth - 1]!) : "";
		if (dataDepth < 0 && tag === "sheetData") dataDepth = depth;
		else if (dataDepth >= 0) {
			if (depth === dataDepth + 1 && tag === "row") b.row(attr(m[3]!, "r"), attr(m[3]!, "ht"), attr(m[3]!, "customHeight"), attr(m[3]!, "hidden"), attr(m[3]!, "outlineLevel"), attr(m[3]!, "collapsed"));
			else if (depth === dataDepth + 2 && tag === "c" && parent === "row") {
				const src = m[3]!;
				const t = attr(src, "t");
				// An empty cell that's only formatted, the commonest kind in big sheets, holds nothing to read.
				if (selfClosing && (t === null || t === "n" || t === "s" || t === "b" || t === "d")) {
					b.skip(attr(src, "r"), attr(src, "s"));
					continue;
				}
				cell = { r: attr(src, "r"), t, s: attr(src, "s"), cm: attr(src, "cm"), vm: attr(src, "vm"), v: null, f: null, is: null };
				vText = fText = isText = isXml = "";
				hasV = hasF = hasIs = isRuns = false;
				fAttrs = null;
			} else if (cell && depth === dataDepth + 3) {
				if (tag === "v" && !hasV) { hasV = true; into = "v"; intoDepth = depth; }
				else if (tag === "f" && !hasF) { hasF = true; fAttrs = attrs(m[3]!); into = "f"; intoDepth = depth; }
				else if (tag === "is" && !hasIs) { hasIs = true; isDepth = depth; isStart = lt; isTag = m[2]!; }
			} else if (cell && isDepth >= 0 && depth > isDepth) {
				if (tag === "rPh") phonetic++;
				else if (tag === "t" && !into) { into = "t"; intoDepth = depth; }
				if (tag === "r" && depth === isDepth + 1) isRuns = true;
			}
		}
		if (selfClosing) {
			// Opened and closed at once: undo what opening did that a close would undo.
			if (dataDepth === depth) done = true;
			if (into && intoDepth === depth) into = null;
			if (tag === "rPh" && phonetic) phonetic--;
			if (isDepth === depth) isDepth = -1;
			if (cell && dataDepth >= 0 && depth === dataDepth + 2 && tag === "c") {
				b.cell(cell);
				cell = null;
			}
		} else stack.push(m[2]!);
	}
	if (dataDepth >= 0 && !done) return null; // cut off before </sheetData>
	return b.sheet;
}

/** The runs of an inline string's <is> element, given as its text; its prefix, if any, is declared for the parser. */
function inlineRuns(isXml: string, tag: string, inline: InlineRich): RichRun[] | undefined {
	const colon = tag.indexOf(":");
	const prefix = colon > 0 ? ` xmlns:${tag.slice(0, colon)}="${NS_MAIN}"` : "";
	try {
		const doc = inline.parse(`<w xmlns="${NS_MAIN}"${prefix}>${isXml}</w>`);
		const is = all(doc, "is")[0];
		return is ? richRuns(is, inline.theme, unescapeText) : undefined;
	} catch {
		return undefined;
	}
}

/** The rich runs of a workbook's shared strings, by index, kept beside the strings themselves. */
const RICH = new WeakMap<string[], (RichRun[] | undefined)[]>();

function makeCell(raw: RawCell, formula: string | undefined, shared: string[], formats: string[], date1904: boolean, held: Set<string>): Cell | null {
	const t = raw.t ?? "n";
	const v = raw.v;
	let value: CellValue = null;
	let error = false;
	let fmt = formats[Number(raw.s ?? 0)] ?? "General";
	switch (t) {
		case "s": value = v !== null ? shared[Number(v)] ?? "" : null; break;
		case "inlineStr": value = raw.is; break;
		case "str": value = unescapeText(v ?? ""); break;
		case "b": value = v !== null ? v === "1" : null; break;
		case "e": value = v ?? ""; error = true; break;
		case "d": {
			// ISO 8601 date (strict OOXML and some exporters); store it as a serial like other dates.
			const iso = v ?? "";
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
			const raw2 = v ?? "";
			const n = Number(raw2);
			value = raw2 === "" ? null : Number.isNaN(n) ? raw2 : n;
		}
	}
	if (value === null && !formula) return null;
	let display: string;
	if (typeof value === "number") display = formatNumber(value, fmt, date1904);
	else if (typeof value === "boolean") display = boolText(value);
	else display = value ?? "";
	const arrayRef = raw.f?.t === "array" ? raw.f.ref : null;
	const spill = arrayRef || undefined;
	const style = raw.s && raw.s !== "0" ? Number(raw.s) : undefined;
	const rich = formula ? undefined : t === "s" && v !== null ? RICH.get(shared)?.[Number(v)] : t === "inlineStr" ? raw.rich : undefined;
	return { value, text: display, formula, error: error || undefined, ...(spill ? { spill } : {}), ...(spill && raw.cm && !held.has(raw.cm) ? { dynamic: true as const } : {}), ...(style ? { style } : {}), ...(rich ? { rich } : {}), ...(raw.vm && !formula ? { vm: raw.vm } : {}) };
}

/** "Budget!B4", quoting sheet names that need it: "'Net Worth'!B7". */
export function cellSubpath(sheet: string, ref: string): string {
	const name = /[^A-Za-z0-9_]/.test(sheet) ? `'${sheet.replace(/'/g, "''")}'` : sheet;
	return `${name}!${ref}`;
}

export function findSheet(wb: Workbook, name?: string): Sheet | undefined {
	if (!name) return wb.sheets[0];
	const lower = name.toLowerCase();
	// A CSV file's one sheet is named after the file, so a link written before the file was renamed still finds it.
	return wb.sheets.find((s) => s.name.toLowerCase() === lower) ?? (wb.csv ? wb.sheets[0] : undefined);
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

const headingCache = new WeakMap<Sheet, Map<number, number[]>>();

/** After a sheet's cells were changed in place, its labels are found again. */
export function forgetLabels(sheet: Sheet): void {
	numberRowCache.delete(sheet);
	headingCache.delete(sheet);
}

/** Each column's rows with text in them and no number beside it, in order, found once per sheet. */
function headingsOf(sheet: Sheet): Map<number, number[]> {
	let cols = headingCache.get(sheet);
	if (!cols) {
		cols = new Map();
		const numbers = numberRowsOf(sheet);
		for (const [ref, cell] of sheet.cells) {
			const p = isLabel(cell) ? parseA1(ref) : null;
			if (!p || numbers.has(p.row)) continue;
			const rows = cols.get(p.col);
			if (rows) rows.push(p.row);
			else cols.set(p.col, [p.row]);
		}
		for (const rows of cols.values()) rows.sort((a, b) => a - b);
		headingCache.set(sheet, cols);
	}
	return cols;
}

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
	const rows = headingsOf(sheet).get(p.col) ?? [];
	let lo = 0, hi = rows.length;
	while (lo < hi) {
		const mid = (lo + hi) >> 1;
		if (rows[mid]! < p.row) lo = mid + 1;
		else hi = mid;
	}
	const above = lo ? sheet.cells.get(`${indexToCol(p.col)}${rows[lo - 1]}`) : undefined;
	if (above) out.col = above.text;
	return out;
}

/** "Food · Feb", or "" when nothing fits. */
export function labelText(l: CellLabels): string {
	return [l.row, l.col].filter(Boolean).join(" · ");
}

/** Page Layout's settings for printing a sheet. Margins are in inches, as Excel keeps them. */
export interface PageSetup {
	landscape?: boolean;
	/** Excel's paper size number: 1 is Letter, 9 is A4. */
	paper?: number;
	/** Percent to print at (Scale), when not fitting to pages. */
	scale?: number;
	/** Fit to so many pages wide (0: as many as it takes), when the sheet fits to pages. */
	fitWidth?: number;
	margins?: { left: number; right: number; top: number; bottom: number };
	gridLines?: boolean;
	headings?: boolean;
	centerH?: boolean;
	centerV?: boolean;
	/** Fit to so many pages tall (0: as many as it takes), when the sheet fits to pages. */
	fitHeight?: number;
	/** Manual page breaks: a new page starts after each of these rows (or columns). Ignored when fitting to pages. */
	rowBreaks?: number[];
	colBreaks?: number[];
	/** Pages go across, then down (Excel's usual order is down, then across). */
	overThenDown?: boolean;
	/** The number printed on the first page (&P), when the sheet sets one. */
	firstNumber?: number;
	/** Headers and footers in Excel's codes (`&L`, `&P`, …), with the inches from the paper's edge they print at. */
	headerFooter?: HeaderFooter;
}

export interface HeaderFooter {
	odd: { header?: string; footer?: string };
	even?: { header?: string; footer?: string };
	first?: { header?: string; footer?: string };
	header: number;
	footer: number;
	/** Headers and footers keep their size when the sheet is printed smaller or larger (Excel scales them). */
	fixedSize?: boolean;
	/** Pictures (&G) by where they go: L, C or R, then H or F, then FIRST or EVEN for those pages' own. */
	pictures?: Record<string, HeaderPicture>;
}

export interface HeaderPicture {
	data: Uint8Array;
	type: string;
	/** Size in pixels. */
	width: number;
	height: number;
}

/** A sheet's header and footer pictures, from the VML drawing its <legacyDrawingHF> names. */
async function headerPictures(zip: Parts, parseXml: ParseXml, part: string, xml: string): Promise<Record<string, HeaderPicture> | undefined> {
	const id = /<(?:\w+:)?legacyDrawingHF\b[^>]*\b(?:\w+:)?id\s*=\s*["']([^"']+)["']/.exec(xml)?.[1];
	const vmlPart = id ? (await readRels(zip, parseXml, part)).get(id)?.target : undefined;
	const vml = vmlPart ? await readText(zip, vmlPart) : null;
	if (!vmlPart || !vml) return undefined;
	const rels = await readRels(zip, parseXml, vmlPart);
	const out: Record<string, HeaderPicture> = {};
	for (const m of vml.matchAll(/<v:shape\b([^>]*)>([\s\S]*?)<\/v:shape>/g)) {
		const where = /\bid\s*=\s*["']([LCR][HF](?:FIRST|EVEN)?)["']/i.exec(m[1]!)?.[1]?.toUpperCase();
		const rel = /<v:imagedata\b[^>]*\b(?:o:)?relid\s*=\s*["']([^"']+)["']/.exec(m[2]!)?.[1];
		const target = rel ? rels.get(rel)?.target : undefined;
		const file = target ? zip.get(target.toLowerCase()) : undefined;
		if (!where || !target || !file) continue;
		const style = /\bstyle\s*=\s*["']([^"']*)["']/.exec(m[1]!)?.[1] ?? "";
		const size = (k: string) => {
			const v = new RegExp(`(?:^|;)\\s*${k}\\s*:\\s*([\\d.]+)(pt|px|in|cm|mm)?`).exec(style);
			if (!v) return 0;
			const n = Number(v[1]);
			return v[2] === "px" ? n : v[2] === "in" ? n * 96 : v[2] === "cm" ? (n * 96) / 2.54 : v[2] === "mm" ? (n * 96) / 25.4 : (n * 4) / 3;
		};
		const ext = target.split(".").pop()!.toLowerCase();
		const type = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml" }[ext];
		if (!type) continue;
		out[where] = { data: await file.async("uint8array"), type, width: size("width"), height: size("height") };
	}
	return Object.keys(out).length ? out : undefined;
}

function pageSetup(sheetXml: string): PageSetup | undefined {
	// A saved Custom View keeps its own copies of these, ahead of the sheet's.
	const xml = sheetXml.replace(/<(?:\w+:)?customSheetViews\b[\s\S]*?<\/(?:\w+:)?customSheetViews>/g, "");
	const attrs = (tag: string): Record<string, string> | null => {
		const m = new RegExp(`<(?:\\w+:)?${tag}\\b([^>]*)/?>`).exec(xml);
		if (!m) return null;
		const out: Record<string, string> = {};
		for (const a of m[1]!.matchAll(/([\w:]+)\s*=\s*["']([^"']*)["']/g)) out[a[1]!] = a[2]!;
		return out;
	};
	const on = (v: string | undefined) => v === "1" || v === "true";
	const page: PageSetup = {};
	const setup = attrs("pageSetup"), margins = attrs("pageMargins"), options = attrs("printOptions"), fit = attrs("pageSetUpPr");
	if (setup) {
		if (setup.orientation === "landscape") page.landscape = true;
		if (setup.paperSize) page.paper = Number(setup.paperSize);
		if (on(fit?.fitToPage)) {
			page.fitWidth = Number(setup.fitToWidth ?? 1);
			page.fitHeight = Number(setup.fitToHeight ?? 1);
		} else if (setup.scale && Number(setup.scale) !== 100) page.scale = Number(setup.scale);
		if (setup.pageOrder === "overThenDown") page.overThenDown = true;
		if (on(setup.useFirstPageNumber) && Number.isFinite(Number(setup.firstPageNumber))) page.firstNumber = Number(setup.firstPageNumber);
	} else if (on(fit?.fitToPage)) {
		page.fitWidth = 1;
		page.fitHeight = 1;
	}
	for (const [tag, key] of [["rowBreaks", "rowBreaks"], ["colBreaks", "colBreaks"]] as const) {
		const block = new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${tag}>`).exec(xml)?.[1];
		const ids = [...(block ?? "").matchAll(/<(?:\w+:)?brk\b([^>]*)\/?>/g)]
			.filter((b) => /\bman\s*=\s*["'](?:1|true)["']/.test(b[1]!))
			.map((b) => Number(/\bid\s*=\s*["'](\d+)["']/.exec(b[1]!)?.[1]))
			.filter((n) => Number.isFinite(n) && n > 0);
		if (ids.length) page[key] = ids.sort((a, b) => a - b);
	}
	const hf = /<(?:\w+:)?headerFooter\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?headerFooter>)/.exec(xml);
	if (hf?.[2]) {
		const text = (tag: string) => {
			const m = new RegExp(`<(?:\\w+:)?${tag}\\b[^>]*>([\\s\\S]*?)</(?:\\w+:)?${tag}>`).exec(hf[2]!)?.[1];
			return m ? m.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, n: string) => String.fromCodePoint(Number(n))).replace(/&#x([0-9a-f]+);/gi, (_, n: string) => String.fromCodePoint(parseInt(n, 16))).replace(/&amp;/g, "&") || undefined : undefined;
		};
		const pair = (kind: string) => {
			const header = text(`${kind}Header`), footer = text(`${kind}Footer`);
			return header || footer ? { ...(header ? { header } : {}), ...(footer ? { footer } : {}) } : undefined;
		};
		const flag = (a: string) => new RegExp(`\\b${a}\\s*=\\s*["'](?:1|true)["']`).test(hf[1]!);
		const odd = pair("odd");
		const even = flag("differentOddEven") ? pair("even") ?? {} : undefined;
		const first = flag("differentFirst") ? pair("first") ?? {} : undefined;
		if (odd || even || first) {
			const n = (k: string, d: number) => (margins?.[k] !== undefined && Number.isFinite(Number(margins[k])) ? Number(margins[k]) : d);
			const fixed = new RegExp(`\\bscaleWithDoc\\s*=\\s*["'](?:0|false)["']`).test(hf[1]!);
			page.headerFooter = { odd: odd ?? {}, ...(even ? { even } : {}), ...(first ? { first } : {}), header: n("header", 0.3), footer: n("footer", 0.3), ...(fixed ? { fixedSize: true } : {}) };
		}
	}
	if (margins) {
		const n = (k: string, d: number) => (Number.isFinite(Number(margins[k])) && margins[k] !== undefined ? Number(margins[k]) : d);
		page.margins = { left: n("left", 0.7), right: n("right", 0.7), top: n("top", 0.75), bottom: n("bottom", 0.75) };
	}
	if (options) {
		if (on(options.gridLines)) page.gridLines = true;
		if (on(options.headings)) page.headings = true;
		if (on(options.horizontalCentered)) page.centerH = true;
		if (on(options.verticalCentered)) page.centerV = true;
	}
	return Object.keys(page).length ? page : undefined;
}
