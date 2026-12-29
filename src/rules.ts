// Names, data validation, conditional formatting and tables in an .xlsx file: adding, changing and removing them as
// Excel's Name Manager, Data Validation, Conditional Formatting and Format as Table do.
import { addContentType, addRel, freePath, relativeTarget } from "./comments";
import { completeFormula, renameNames, tableRefs, toFileFormula, withTable } from "./file-formula";
import type { TablePlace } from "./file-formula";
import { mapRefs, moveFormula, parseRefBody, upperRefs, MAX_COL, MAX_ROW } from "./refs";
import { ensureStyles, insertInOrder, openPackage, save } from "./styles";
import type { Pkg, Rect } from "./styles";
import { originOf } from "./cond";
import { DrawingError, deleteTableSlicers, tableSlicerCaches } from "./drawings";
import { hiddenBy } from "./filter";
import type { AutoFilter } from "./filter";
import { isDateFormat } from "./format";
import { sheetPrefix } from "./sheets";
import { editText, typedValue } from "./typed";
import { indexToCol, newElement, readWorkbook, relsPath, resolveTarget } from "./xlsx";
import { columnAttr, columnName } from "./tables";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

export class RuleError extends Error {}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const SHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
	"protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
	"conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
	"colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
	"drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];
const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr"];
const STYLESHEET_ORDER = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];

const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const NS_XM = "http://schemas.microsoft.com/office/excel/2006/main";
/** The part of a sheet Excel 2010 and later keep their own formatting rules in. */
const RULES_URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";

const kids = (el: Element, name?: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
const overlaps = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

/** A rectangle as a reference: "B2", or "A1:C3". */
export function rectText(r: Rect): string {
	const a = `${indexToCol(r.c1)}${r.r1}`, b = `${indexToCol(r.c2)}${r.r2}`;
	return a === b ? a : `${a}:${b}`;
}

/** "A1:B3 D5" as rectangles. */
function rectsOf(sqref: string): Rect[] {
	const out: Rect[] = [];
	for (const part of sqref.trim().split(/\s+/)) {
		const p = parseRefBody(part.replace(/\$/g, ""));
		if (p) out.push({ r1: p.r1 ?? 1, c1: p.c1 ?? 1, r2: p.r2 ?? MAX_ROW, c2: p.c2 ?? MAX_COL });
	}
	return out;
}

/** What's left of `a` once `b` is taken out of it: up to four rectangles. */
export function rectMinus(a: Rect, b: Rect): Rect[] {
	if (!overlaps(a, b)) return [a];
	const out: Rect[] = [];
	if (a.r1 < b.r1) out.push({ r1: a.r1, c1: a.c1, r2: b.r1 - 1, c2: a.c2 });
	if (a.r2 > b.r2) out.push({ r1: b.r2 + 1, c1: a.c1, r2: a.r2, c2: a.c2 });
	const r1 = Math.max(a.r1, b.r1), r2 = Math.min(a.r2, b.r2);
	if (a.c1 < b.c1) out.push({ r1, c1: a.c1, r2, c2: b.c1 - 1 });
	if (a.c2 > b.c2) out.push({ r1, c1: b.c2 + 1, r2, c2: a.c2 });
	return out;
}

/** A sqref with `cut` taken out; "" when nothing's left. */
function sqrefMinus(sqref: string, cut: Rect[]): string {
	let rects = rectsOf(sqref);
	for (const c of cut) rects = rects.flatMap((r) => rectMinus(r, c));
	return rects.map(rectText).join(" ");
}

/**
 * Moves the formulas of a rule or check (or a block of rules) along when its cells' top left changes, since they're
 * written for that cell: the other cells keep the check they had. False when one would point off the sheet.
 */
function follow(el: Element, was: string, now: string): boolean {
	const a = rectsOf(was), b = rectsOf(now);
	if (!a.length || !b.length) return true;
	const from = originOf(a), to = originOf(b);
	let fits = true;
	// Excel 2010's kinds keep theirs in <xm:f>, some of them inside <x14:formula1>.
	for (const n of ["formula", "formula1", "formula2", "f"]) {
		for (const f of Array.from(el.getElementsByTagNameNS("*", n))) {
			if (kids(f).length || !f.textContent) continue;
			const moved = moveFormula(f.textContent, to.row - from.row, to.col - from.col, true);
			if (moved === f.textContent) continue;
			if (moved.split("#REF!").length > f.textContent.split("#REF!").length) fits = false;
			f.textContent = moved;
		}
	}
	return fits;
}

/** The sheet's part and its parsed XML. */
async function sheetDoc(pkg: Pkg, sheetName: string, parseXml: ParseXml): Promise<{ path: string; doc: Document }> {
	const path = await pkg.sheetPath(sheetName);
	const xml = await pkg.read(path);
	if (xml === null) throw new RuleError(`No worksheet named "${sheetName}".`);
	return { path, doc: parseXml(xml) };
}

interface SheetEntry { name: string; path: string | null; el: Element }

/** The workbook's sheets in tab order, with each worksheet's part. */
async function sheetList(pkg: Pkg, wb: Document, parseXml: ParseXml): Promise<SheetEntry[]> {
	const relsXml = await pkg.read(relsPath(pkg.wbPath));
	const rels = new Map<string, { target: string; type: string }>();
	for (const r of relsXml ? Array.from(parseXml(relsXml).getElementsByTagNameNS("*", "Relationship")) : []) {
		rels.set(r.getAttribute("Id") ?? "", { target: resolveTarget(pkg.wbPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")), type: r.getAttribute("Type") ?? "" });
	}
	return Array.from(wb.getElementsByTagNameNS("*", "sheet")).map((el) => {
		const rel = rels.get(el.getAttributeNS(NS_REL, "id") ?? el.getAttribute("r:id") ?? "");
		return { name: el.getAttribute("name") ?? "", path: rel?.type.endsWith("/worksheet") ? pkg.find(rel.target) ?? null : null, el };
	});
}

/** The parts of the tables on a sheet. */
async function tableParts(pkg: Pkg, sheetPath: string, parseXml: ParseXml): Promise<{ id: string; path: string }[]> {
	const xml = await pkg.read(relsPath(sheetPath));
	const out: { id: string; path: string }[] = [];
	for (const r of xml ? Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship")) : []) {
		if (!(r.getAttribute("Type") ?? "").endsWith("/table")) continue;
		const path = pkg.find(resolveTarget(sheetPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
		if (path) out.push({ id: r.getAttribute("Id") ?? "", path });
	}
	return out;
}

/**
 * Every formula in the workbook put through `fn`, with the sheet it's on ("" for names and charts) and, for a cell's
 * formula, its row. Parts are saved only when something changed.
 */
async function eachFormula(pkg: Pkg, wb: Document, parseXml: ParseXml, serialize: SerializeXml, fn: (formula: string, own: string, row?: number) => string): Promise<void> {
	const set = (el: Element, own: string, row?: number): boolean => {
		if (!el.textContent || kids(el).length) return false;
		const out = fn(el.textContent, own, row);
		if (out === el.textContent) return false;
		el.textContent = out;
		return true;
	};
	for (const s of await sheetList(pkg, wb, parseXml)) {
		if (!s.path) continue;
		const doc = parseXml((await pkg.read(s.path)) ?? "");
		let changed = false;
		for (const n of ["f", "formula", "formula1", "formula2"]) {
			for (const el of Array.from(doc.getElementsByTagNameNS("*", n))) {
				const cell = n === "f" ? el.parentNode as Element | null : null;
				const row = cell?.localName === "c" ? Number(/\d+$/.exec(cell.getAttribute("r") ?? "")?.[0]) || undefined : undefined;
				if (set(el, s.name, row)) changed = true;
			}
		}
		if (changed) pkg.zip.file(s.path, serialize(doc));
		for (const t of await tableParts(pkg, s.path, parseXml)) {
			const td = parseXml((await pkg.read(t.path)) ?? "");
			let any = false;
			for (const n of ["calculatedColumnFormula", "totalsRowFormula"]) for (const el of Array.from(td.getElementsByTagNameNS("*", n))) if (set(el, s.name)) any = true;
			if (any) pkg.zip.file(t.path, serialize(td));
		}
	}
	// A sheet's own name reads names as that sheet does: its own first, then the workbook's.
	const sheetNames = Array.from(wb.getElementsByTagNameNS("*", "sheet")).map((x) => x.getAttribute("name") ?? "");
	for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) {
		const local = el.getAttribute("localSheetId");
		set(el, local !== null ? sheetNames[Number(local)] ?? "" : "");
	}
	const charts: string[] = [];
	pkg.zip.forEach((name) => { if (/^xl\/(charts\/chart(ex)?\d*|chartsheets\/[^/]*)\.xml$/i.test(name)) charts.push(name); });
	for (const name of charts) {
		const doc = parseXml((await pkg.zip.file(name)!.async("string")).replace(/^\uFEFF/, ""));
		let any = false;
		for (const el of Array.from(doc.getElementsByTagNameNS("*", "f"))) if (set(el, "")) any = true;
		if (any) pkg.zip.file(name, serialize(doc));
	}
}

export async function workbookDoc(pkg: Pkg, parseXml: ParseXml): Promise<Document> {
	const xml = await pkg.read(pkg.wbPath);
	if (!xml) throw new RuleError("Not a valid .xlsx file: the workbook part is missing.");
	return parseXml(xml);
}

/** Asks Excel to work every formula out again when it opens the file. */
function calcOnLoad(wb: Document): void {
	let calcPr = wb.getElementsByTagNameNS("*", "calcPr")[0];
	if (!calcPr) {
		calcPr = newElement(wb, "calcPr");
		insertInOrder(wb.documentElement, calcPr, WORKBOOK_ORDER);
	}
	calcPr.setAttribute("fullCalcOnLoad", "1");
}

/**
 * A formula typed in a window (its "=" optional), already in English, as stored; null when Excel couldn't read it, which
 * would leave a file it takes for damaged. Excel lets only names read a table's columns: `tables` allows them.
 */
export function typedFormula(typed: string, tables = false): string | null {
	const whole = completeFormula(typed.trim().replace(/^=/, "").trim());
	const f = whole === null ? null : withTable(whole, undefined);
	return f === null || (!tables && readsTable(f)) ? null : toFileFormula(upperRefs(f));
}

/** A date or time limit of a check as it's typed back (2026-12-31, 13:30), or null when that wouldn't read as the same number again. */
export function limitShown(f: string, type: "date" | "time", date1904: boolean): string | null {
	const n = Number(f);
	if (!/^\d+(\.\d+)?(?:E[+-]?\d+)?$/i.test(f) || (type === "time" && n >= 1)) return null;
	const text = editText({ value: n, text: "" }, type === "date" ? "yyyy-mm-dd" : "h:mm:ss", { date1904 }).replace(/^\d:/, "0$&");
	const back = limitTyped(text, type, date1904);
	return back !== null && Math.abs(back - n) < 1e-12 * Math.max(1, n) ? text : null;
}

/** A date or time typed as a check's limit, as the number saved; null when it isn't one, or there's no such day. */
export function limitTyped(text: string, type: "date" | "time", date1904: boolean): number | null {
	const t = typedValue(text, { date1904 });
	if (typeof t.value !== "number" || !t.numFmt) return null;
	return (type === "date" ? /[dy]/.test(t.numFmt) : /h/.test(t.numFmt) && !/[dy]/.test(t.numFmt) && t.value < 1) ? t.value : null;
}

/** Whether a formula reads a table's columns (Sales[Qty]); [1]Sheet1!A1 is another workbook's cell. */
export function readsTable(formula: string): boolean {
	return /[\p{L}\p{N}_.\\]\[/u.test(formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'/g, ""));
}

// ---------- names ----------

/** What a name refers to, with the sheet on screen put before cells that name none, as Excel's Name Manager does: it takes a name without one for damage. */
export function onItsSheet(formula: string, sheet: string): string {
	return mapRefs(formula, (t) => (t.sheet === undefined && parseRefBody(t.body) ? sheetPrefix(sheet) : t.prefix) + t.body);
}

/** Why Excel would refuse `name` as a defined name, or null when it's fine. `taken` are the names in the same scope. */
export function badName(name: string, taken: string[]): string | null {
	if (!name) return "A name can't be empty.";
	if (name.length > 255) return "A name can be 255 characters at most.";
	if (!/^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u.test(name)) return "A name starts with a letter, _ or \\, and has only letters, numbers, _, . and \\ in it, no spaces.";
	if (/^[A-Za-z]{1,3}\d+$/.test(name) && parseRefBody(name)) return `"${name}" is a cell reference, so it can't be a name.`;
	if (/^[RrCc]$/.test(name) || /^[Rr]\d*[Cc]\d*$/.test(name) || /^[RrCc]\d+$/.test(name)) return `"${name}" reads as an R1C1 reference, so it can't be a name.`;
	if (taken.some((t) => t.toLowerCase() === name.toLowerCase())) return `There's already a name "${name}" there.`;
	return null;
}

export interface NameSpec {
	name: string;
	/** The sheet it belongs to; undefined for the whole workbook. */
	scope?: string;
	/** As stored, without "=". */
	formula: string;
	comment?: string;
}

/**
 * Adds a defined name (`next` alone), changes one (`old` and `next`) or removes one (`old` alone). A renamed name is
 * followed in every formula that uses it, as in Excel.
 */
export async function changeName(data: ArrayBuffer | Uint8Array, change: { old?: { name: string; scope?: string }; next?: NameSpec }, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const wb = await workbookDoc(pkg, parseXml);
	const sheets = await sheetList(pkg, wb, parseXml);
	const tabOf = (scope?: string): string | null => {
		if (scope === undefined) return null;
		const i = sheets.findIndex((s) => s.name.toLowerCase() === scope.toLowerCase());
		if (i < 0) throw new RuleError(`No sheet named "${scope}".`);
		return String(i);
	};
	let list = wb.getElementsByTagNameNS("*", "definedNames")[0];
	const all = list ? kids(list, "definedName") : [];
	const find = (name: string, scope?: string) => {
		const tab = tabOf(scope);
		return all.find((d) => (d.getAttribute("name") ?? "").toLowerCase() === name.toLowerCase() && d.getAttribute("localSheetId") === tab);
	};
	const old = change.old ? find(change.old.name, change.old.scope) : undefined;
	if (change.old && !old) throw new RuleError(`There's no name "${change.old.name}".`);
	const next = change.next;
	if (next) {
		const tab = tabOf(next.scope);
		const taken = all.filter((d) => d !== old && d.getAttribute("localSheetId") === tab).map((d) => d.getAttribute("name") ?? "");
		// Tables share names with defined names.
		for (const s of sheets) for (const t of s.path ? await tableParts(pkg, s.path, parseXml) : []) {
			const td = parseXml((await pkg.read(t.path)) ?? "");
			taken.push(td.documentElement.getAttribute("displayName") ?? td.documentElement.getAttribute("name") ?? "");
		}
		const bad = badName(next.name, taken);
		if (bad) throw new RuleError(bad);
		if (!next.formula.trim()) throw new RuleError("A name needs something to refer to.");
		let el = old;
		if (!el) {
			if (!list) {
				list = newElement(wb, "definedNames");
				insertInOrder(wb.documentElement, list, WORKBOOK_ORDER);
			}
			el = newElement(wb, "definedName");
			// Excel keeps names in order, A to Z.
			const after = kids(list, "definedName").find((d) => (d.getAttribute("name") ?? "").toLowerCase() > next.name.toLowerCase());
			list.insertBefore(el, after ?? null);
		}
		el.setAttribute("name", next.name);
		if (tab === null) el.removeAttribute("localSheetId");
		else el.setAttribute("localSheetId", tab);
		if (next.comment) el.setAttribute("comment", next.comment);
		else el.removeAttribute("comment");
		el.textContent = next.formula.replace(/^=/, "");
	} else if (old) {
		old.parentNode!.removeChild(old);
		if (list && !kids(list, "definedName").length) list.parentNode!.removeChild(list);
	}
	const from = change.old;
	if (from && next && from.name !== next.name) {
		const scopeName = from.scope?.toLowerCase();
		// Sheets that have a name of their own spelled the same, which a bare use there means instead.
		const shadowed = new Set(scopeName !== undefined ? [] : all.filter((d) => d !== old && d.getAttribute("localSheetId") !== null && (d.getAttribute("name") ?? "").toLowerCase() === from.name.toLowerCase()).map((d) => sheets[Number(d.getAttribute("localSheetId"))]?.name.toLowerCase()));
		await eachFormula(pkg, wb, parseXml, serialize, (f, own) => renameNames(f, (n, sheet) => {
			if (n.toLowerCase() !== from.name.toLowerCase()) return null;
			if (sheet === null) return (scopeName === undefined ? !shadowed.has(own.toLowerCase()) : own.toLowerCase() === scopeName) ? next.name : null;
			return scopeName !== undefined && sheet.toLowerCase() === scopeName ? next.name : null;
		}));
	}
	calcOnLoad(wb);
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(wb));
	return save(pkg.zip);
}

// ---------- data validation ----------

export interface ValidationSpec {
	type: "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
	/** between, notBetween, equal, notEqual, greaterThan, lessThan, greaterThanOrEqual, lessThanOrEqual. */
	operator?: string;
	/** As stored: a list's items as "a,b,c" in quotes, or a formula without "=". */
	formula1?: string;
	formula2?: string;
	allowBlank: boolean;
	/** A list shows its arrow. */
	arrow: boolean;
	/** "none": the error message is off, so a wrong entry goes in. */
	errorStyle: "stop" | "warning" | "information" | "none";
	errorTitle?: string;
	error?: string;
	promptTitle?: string;
	prompt?: string;
}

/** Takes the cells out of every check on the sheet, then (with `spec`) puts the new one on them, as Excel's Data Validation. */
export async function setValidation(data: ArrayBuffer | Uint8Array, sheetName: string, rects: Rect[], spec: ValidationSpec | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const { path, doc } = await sheetDoc(pkg, sheetName, parseXml);
	const ws = doc.documentElement;
	// Checks Excel 2010 and later keep in the extension list (lists from other sheets) have their ranges in <xm:sqref>.
	// The input message of the check being replaced stays, as the window doesn't show it.
	const first = rects[0];
	let prompt: { promptTitle?: string; prompt?: string } = {};
	for (const dv of Array.from(doc.getElementsByTagNameNS("*", "dataValidation"))) {
		const own = dv.getAttribute("sqref");
		const xm = kids(dv, "sqref")[0];
		if (first && rectsOf(own ?? xm?.textContent ?? "").some((r) => r.r1 <= first.r1 && first.r1 <= r.r2 && r.c1 <= first.c1 && first.c1 <= r.c2)) {
			prompt = { promptTitle: dv.getAttribute("promptTitle") ?? undefined, prompt: dv.getAttribute("prompt") ?? undefined };
		}
		const was = own ?? xm?.textContent ?? "", left = sqrefMinus(was, rects);
		if (left) {
			follow(dv, was, left);
			if (own !== null) dv.setAttribute("sqref", left);
			else if (xm) xm.textContent = left;
		} else dv.parentNode!.removeChild(dv);
	}
	for (const list of Array.from(doc.getElementsByTagNameNS("*", "dataValidations"))) {
		const n = kids(list, "dataValidation").length;
		if (n) {
			list.setAttribute("count", String(n));
			continue;
		}
		// An empty <x14:dataValidations> takes its <ext> (and an empty <extLst>) with it.
		const ext = list.parentNode as Element;
		ext.removeChild(list);
		if (ext.localName === "ext" && !kids(ext).length) {
			const lst = ext.parentNode as Element;
			lst.removeChild(ext);
			if (lst.localName === "extLst" && !kids(lst).length) lst.parentNode!.removeChild(lst);
		}
	}
	if (spec) {
		let list = kids(ws, "dataValidations")[0];
		if (!list) {
			list = newElement(doc, "dataValidations");
			insertInOrder(ws, list, SHEET_ORDER);
		}
		const dv = newElement(doc, "dataValidation");
		dv.setAttribute("type", spec.type);
		if (spec.errorStyle !== "stop" && spec.errorStyle !== "none") dv.setAttribute("errorStyle", spec.errorStyle);
		if (spec.type !== "list" && spec.type !== "custom" && spec.operator && spec.operator !== "between") dv.setAttribute("operator", spec.operator);
		if (spec.allowBlank) dv.setAttribute("allowBlank", "1");
		// Excel's showDropDown="1" hides the arrow.
		if (spec.type === "list" && !spec.arrow) dv.setAttribute("showDropDown", "1");
		dv.setAttribute("showInputMessage", "1");
		dv.setAttribute("showErrorMessage", spec.errorStyle === "none" ? "0" : "1");
		for (const [k, v] of [["errorTitle", spec.errorTitle], ["error", spec.error], ["promptTitle", spec.promptTitle ?? prompt.promptTitle], ["prompt", spec.prompt ?? prompt.prompt]] as const) {
			// Excel repairs a file whose titles pass 32 characters or messages 255, dropping the check.
			if (v) dv.setAttribute(k, v.slice(0, k.endsWith("Title") ? 32 : 255).replace(/[\uD800-\uDBFF]$/, ""));
		}
		dv.setAttribute("sqref", rects.map(rectText).join(" "));
		const two = spec.type !== "list" && spec.type !== "custom" && (!spec.operator || spec.operator === "between" || spec.operator === "notBetween");
		for (const [k, v] of [["formula1", spec.formula1], ["formula2", two ? spec.formula2 : undefined]] as const) {
			if (v === undefined || v === "") continue;
			const f = newElement(doc, k);
			f.textContent = v.replace(/^=/, "");
			dv.appendChild(f);
		}
		list.appendChild(dv);
		list.setAttribute("count", String(kids(list, "dataValidation").length));
	}
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

/**
 * A list's items as Excel stores them: "a,b,c" in quotes (255 characters at most), or a formula as typed. They're typed
 * apart by the reader's list separator (";" in German, as Excel there takes them).
 */
export function listSource(text: string, sep: "," | ";" = ","): string {
	const t = text.trim();
	if (t.startsWith("=")) return t.slice(1);
	const parts = t.split(sep).map((s) => s.trim()).filter(Boolean);
	// The file keeps the items apart by commas, so one can't have a comma of its own.
	if (sep === ";" && parts.some((p) => p.includes(","))) throw new RuleError("A typed list's items can't have a comma in them. Put the items in cells and point to them (=$A$1:$A$20).");
	const items = parts.join(",");
	if (items.length > 255) throw new RuleError("A typed list can be 255 characters at most. Put the items in cells and point to them (=$A$1:$A$20).");
	return `"${items.replace(/"/g, '""')}"`;
}

// ---------- conditional formatting ----------

export type ConditionSpec =
	| { kind: "cellIs"; operator: string; formulas: string[] }
	| { kind: "text"; operator: "containsText" | "notContainsText" | "beginsWith" | "endsWith"; text: string }
	| { kind: "expression"; formula: string }
	| { kind: "top10"; rank: number; percent: boolean; bottom: boolean }
	| { kind: "average"; below: boolean; equal?: boolean; stdDev?: number }
	| { kind: "duplicateValues" | "uniqueValues" | "containsBlanks" | "notContainsBlanks" | "containsErrors" | "notContainsErrors" }
	| { kind: "colorScale"; colors: string[]; stops?: Stop[] }
	| { kind: "dataBar"; color: string; stops?: Stop[] }
	| { kind: "timePeriod"; period: string }
	| { kind: "iconSet"; set: string; reverse: boolean; showValue: boolean; stops: Stop[]; icons?: { set: string; id: number }[] };

/** Where a scale's colour, a bar's end or an icon starts: Excel's cfvo, its type (min, max, num, percent, percentile,
 *  formula) and value (a number, or a formula without its "="). */
export interface Stop { type: string; val?: string; /** An icon's stop: only values above it, not at it. */ gt?: boolean }

/** The format a rule applies: CSS colours "#rrggbb". */
export interface ConditionLook { fill?: string; color?: string; bold?: boolean; italic?: boolean }

const argb = (css: string) => `FF${css.replace(/^#/, "").toUpperCase()}`;
const quoted = (s: string) => `"${s.replace(/"/g, '""')}"`;

/** Adds a rule to the cells, first in line (Excel's newest rule wins), with its format in the styles' list. */
export async function addCondition(data: ArrayBuffer | Uint8Array, sheetName: string, rects: Rect[], spec: ConditionSpec, look: ConditionLook, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	if (!rects.length) throw new RuleError("Select the cells first.");
	const pkg = await openPackage(data, parseXml);
	const { path, doc } = await sheetDoc(pkg, sheetName, parseXml);
	// The Excel 2010 part of a data bar has none: its priority is its other part's.
	for (const r of Array.from(doc.getElementsByTagNameNS("*", "cfRule"))) if (r.hasAttribute("priority")) r.setAttribute("priority", String((Number(r.getAttribute("priority")) || 0) + 1));
	const rule = buildRule(doc, spec, originOf(rects));
	const sqref = rects.map(rectText).join(" "), there = inX14(spec);
	if (!there && !isScale(spec)) rule.setAttribute("dxfId", String(await addDxf(pkg, look, parseXml, serialize)));
	rule.setAttribute("priority", "1");
	if (there) addX14Rule(doc, toX14(doc, rule, isScale(spec) ? null : lookDxf(doc, look)), sqref);
	else addMainRule(doc, rule, sqref);
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

const isScale = (spec: ConditionSpec) => spec.kind === "colorScale" || spec.kind === "dataBar" || spec.kind === "iconSet";

/** Whether a rule goes in Excel 2010's part of the sheet: one with that version's icons or icons of its own, or that reads another sheet. */
function inX14(spec: ConditionSpec): boolean {
	if (spec.kind === "iconSet" && (spec.icons || /^(?:3Stars|3Triangles|5Boxes)$/.test(spec.set))) return true;
	const formulas = spec.kind === "cellIs" ? spec.formulas : spec.kind === "expression" ? [spec.formula] : isScale(spec) && "stops" in spec ? (spec.stops ?? []).map((s) => s.val ?? "") : [];
	let other = false;
	for (const f of formulas) mapRefs(f, (t) => { other ||= t.sheet !== undefined; return t.prefix + t.body; });
	return other;
}

/** Puts a rule on some cells in the sheet's main list. */
function addMainRule(doc: Document, rule: Element, sqref: string): void {
	const block = newElement(doc, "conditionalFormatting");
	block.setAttribute("sqref", sqref);
	block.appendChild(rule);
	insertInOrder(doc.documentElement, block, SHEET_ORDER);
}

/** A rule as Excel 2010's part of the sheet has it: its formulas in <xm:f>, its format (`dxf`) with it. */
function toX14(doc: Document, rule: Element, dxf: Element | null): Element {
	const f = (text: string) => {
		const el = doc.createElementNS(NS_XM, "xm:f");
		el.textContent = text;
		return el;
	};
	const copy = (el: Element): Element => {
		if (el.localName === "formula") return f(el.textContent ?? "");
		const out = doc.createElementNS(NS_X14, el.localName === "color" && (el.parentNode as Element | null)?.localName === "dataBar" ? "x14:fillColor" : `x14:${el.localName}`);
		for (const a of Array.from(el.attributes)) if (!a.name.startsWith("xmlns") && a.name !== "dxfId" && !(el.localName === "cfvo" && a.name === "val")) out.setAttribute(a.name, a.value);
		if (el.localName === "cfvo" && el.hasAttribute("val")) out.appendChild(f(el.getAttribute("val")!));
		for (const k of kids(el)) out.appendChild(copy(k));
		return out;
	};
	const out = copy(rule);
	out.setAttribute("id", `{${crypto.randomUUID().toUpperCase()}}`);
	if (dxf) {
		const own = doc.createElementNS(NS_X14, "x14:dxf");
		for (const k of kids(dxf)) own.appendChild(k);
		out.appendChild(own);
	}
	return out;
}

/** Puts a rule on some cells in Excel 2010's part of the sheet, made if there isn't one. */
function addX14Rule(doc: Document, rule: Element, sqref: string): void {
	let list = Array.from(doc.getElementsByTagNameNS(NS_X14, "conditionalFormattings"))[0];
	if (!list) {
		const ws = doc.documentElement;
		let exts = kids(ws, "extLst")[0];
		if (!exts) {
			exts = newElement(doc, "extLst");
			insertInOrder(ws, exts, SHEET_ORDER);
		}
		const ext = newElement(doc, "ext");
		ext.setAttribute("uri", RULES_URI);
		ext.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:x14", NS_X14);
		list = doc.createElementNS(NS_X14, "x14:conditionalFormattings");
		ext.appendChild(list);
		// Excel wants its rules ahead of the sheet's other extras.
		exts.insertBefore(ext, exts.firstChild);
	}
	const block = doc.createElementNS(NS_X14, "x14:conditionalFormatting");
	block.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:xm", NS_XM);
	block.appendChild(rule);
	const cells = doc.createElementNS(NS_XM, "xm:sqref");
	cells.textContent = sqref;
	block.appendChild(cells);
	list.appendChild(block);
}

/** A rule's <cfRule> as Excel writes it, without its priority or format, its formulas for the cells from `first`. */
function buildRule(doc: Document, spec: ConditionSpec, first: { row: number; col: number }): Element {
	const cell = `${indexToCol(first.col)}${first.row}`;
	const rule = newElement(doc, "cfRule");
	const stop = (parent: Element, { type, val, gt }: Stop) => {
		const v = newElement(doc, "cfvo");
		v.setAttribute("type", type);
		if (val !== undefined) v.setAttribute("val", val.replace(/^=/, ""));
		if (gt) v.setAttribute("gte", "0");
		parent.appendChild(v);
	};
	const formula = (text: string) => {
		const f = newElement(doc, "formula");
		f.textContent = text.replace(/^=/, "");
		rule.appendChild(f);
	};
	switch (spec.kind) {
		case "cellIs":
			rule.setAttribute("type", "cellIs");
			rule.setAttribute("operator", spec.operator);
			for (const f of spec.formulas) formula(f);
			break;
		case "text":
			rule.setAttribute("type", spec.operator);
			rule.setAttribute("operator", spec.operator === "notContainsText" ? "notContains" : spec.operator);
			rule.setAttribute("text", spec.text);
			formula(ownFormula(spec.operator, cell, spec.text)!);
			break;
		case "expression":
			rule.setAttribute("type", "expression");
			formula(spec.formula);
			break;
		case "top10":
			rule.setAttribute("type", "top10");
			if (spec.percent) rule.setAttribute("percent", "1");
			if (spec.bottom) rule.setAttribute("bottom", "1");
			rule.setAttribute("rank", String(Math.max(1, Math.round(spec.rank))));
			break;
		case "average":
			rule.setAttribute("type", "aboveAverage");
			if (spec.below) rule.setAttribute("aboveAverage", "0");
			if (spec.equal) rule.setAttribute("equalAverage", "1");
			else if (spec.stdDev) rule.setAttribute("stdDev", String(spec.stdDev));
			break;
		case "containsBlanks": case "notContainsBlanks": case "containsErrors": case "notContainsErrors":
			rule.setAttribute("type", spec.kind);
			formula(ownFormula(spec.kind, cell)!);
			break;
		case "duplicateValues": case "uniqueValues":
			rule.setAttribute("type", spec.kind);
			break;
		case "colorScale": {
			rule.setAttribute("type", "colorScale");
			const cs = newElement(doc, "colorScale");
			const stops: Stop[] = spec.stops ?? (spec.colors.length === 3 ? [{ type: "min" }, { type: "percentile", val: "50" }, { type: "max" }] : [{ type: "min" }, { type: "max" }]);
			for (const st of stops) stop(cs, st);
			for (const c of spec.colors.slice(0, stops.length)) {
				const el = newElement(doc, "color");
				el.setAttribute("rgb", argb(c));
				cs.appendChild(el);
			}
			rule.appendChild(cs);
			break;
		}
		case "dataBar": {
			rule.setAttribute("type", "dataBar");
			const bar = newElement(doc, "dataBar");
			for (const st of spec.stops ?? [{ type: "min" }, { type: "max" }]) stop(bar, st);
			const el = newElement(doc, "color");
			el.setAttribute("rgb", argb(spec.color));
			bar.appendChild(el);
			rule.appendChild(bar);
			break;
		}
		case "timePeriod":
			rule.setAttribute("type", "timePeriod");
			rule.setAttribute("timePeriod", spec.period);
			formula(ownFormula(spec.period, cell)!);
			break;
		case "iconSet": {
			rule.setAttribute("type", "iconSet");
			const set = newElement(doc, "iconSet");
			set.setAttribute("iconSet", spec.set);
			if (!spec.showValue) set.setAttribute("showValue", "0");
			if (spec.reverse) set.setAttribute("reverse", "1");
			if (spec.icons) set.setAttribute("custom", "1");
			for (const st of spec.stops) stop(set, st);
			for (const icon of spec.icons ?? []) {
				const el = newElement(doc, "cfIcon");
				el.setAttribute("iconSet", icon.set);
				el.setAttribute("iconId", String(icon.id));
				set.appendChild(el);
			}
			rule.appendChild(set);
			break;
		}
	}
	return rule;
}

/** The formula Excel writes for a rule kind that has one of its own (text, blanks, errors), for the cells from `cell`. */
function ownFormula(type: string, cell: string, text = ""): string | null {
	const t = quoted(text);
	switch (type) {
		case "containsText": return `NOT(ISERROR(SEARCH(${t},${cell})))`;
		case "notContainsText": return `ISERROR(SEARCH(${t},${cell}))`;
		case "beginsWith": return `LEFT(${cell},LEN(${t}))=${t}`;
		case "endsWith": return `RIGHT(${cell},LEN(${t}))=${t}`;
		case "containsBlanks": return `LEN(TRIM(${cell}))=0`;
		case "notContainsBlanks": return `LEN(TRIM(${cell}))>0`;
		case "containsErrors": return `ISERROR(${cell})`;
		case "notContainsErrors": return `NOT(ISERROR(${cell}))`;
		// A date occurring: Excel works these out by their period, and writes these for older readers.
		case "today": return `FLOOR(${cell},1)=TODAY()`;
		case "yesterday": return `FLOOR(${cell},1)=TODAY()-1`;
		case "tomorrow": return `FLOOR(${cell},1)=TODAY()+1`;
		case "last7Days": return `AND(TODAY()-FLOOR(${cell},1)<=6,FLOOR(${cell},1)<=TODAY())`;
		case "thisWeek": return `AND(TODAY()-ROUNDDOWN(${cell},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${cell},0)-TODAY()<=7-WEEKDAY(TODAY()))`;
		case "lastWeek": return `AND(TODAY()-ROUNDDOWN(${cell},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${cell},0)<(WEEKDAY(TODAY())+7))`;
		case "nextWeek": return `AND(ROUNDDOWN(${cell},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${cell},0)-TODAY()<(15-WEEKDAY(TODAY())))`;
		case "thisMonth": return `AND(MONTH(${cell})=MONTH(TODAY()),YEAR(${cell})=YEAR(TODAY()))`;
		case "lastMonth": return `AND(MONTH(${cell})=MONTH(EDATE(TODAY(),0-1)),YEAR(${cell})=YEAR(EDATE(TODAY(),0-1)))`;
		case "nextMonth": return `AND(MONTH(${cell})=MONTH(EDATE(TODAY(),0+1)),YEAR(${cell})=YEAR(EDATE(TODAY(),0+1)))`;
		default: return null;
	}
}

/** A change to one rule (Excel's Conditional Formatting Rules Manager): deleting it, the cells it applies to, or the
 *  rule and its format (Edit Rule). */
export type ConditionChange = { delete: true } | { ranges: Rect[] } | { spec: ConditionSpec; look: ConditionLook };

/**
 * Changes the rule with `priority` on a sheet. Its place in the order stays; a deleted rule's place goes, the others
 * numbered 1, 2, 3… again as Excel saves them. A rule Excel 2010 keeps a part of in the sheet's extension list (a data
 * bar's) changes with it.
 */
export async function changeCondition(data: ArrayBuffer | Uint8Array, sheetName: string, priority: number, change: ConditionChange, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const { path, doc } = await sheetDoc(pkg, sheetName, parseXml);
	const all = Array.from(doc.getElementsByTagNameNS("*", "cfRule"));
	const found = all.filter((r) => Number(r.getAttribute("priority")) === priority);
	if (!found.length) throw new RuleError("That rule isn't on the sheet any more.");
	if (found.length > 1) throw new RuleError("Two rules on this sheet share a place in the order, so Ingot can't tell them apart. Change them in Excel.");
	const rule = found[0]!;
	const x14 = (rule.parentNode as Element).namespaceURI !== doc.documentElement.namespaceURI;
	// A data bar's Excel 2010 part: <x14:id> in the rule names the extension's rule.
	const link = Array.from(rule.getElementsByTagNameNS("*", "id")).find((e) => e.parentNode && (e.parentNode as Element).localName === "ext")?.textContent?.trim();
	const partner = link ? all.find((r) => r !== rule && r.getAttribute("id") === link) : undefined;
	const blockOf = (r: Element) => r.parentNode as Element;
	const sqrefOf = (b: Element) => b.getAttribute("sqref") ?? kids(b, "sqref")[0]?.textContent ?? "";
	const remove = (r: Element) => {
		const block = blockOf(r);
		block.removeChild(r);
		if (!kids(block, "cfRule").length) dropBlock(block);
	};
	/** Gives a rule the cells `sqref`, in a block of its own when its block has other rules. */
	const place = (r: Element, sqref: string) => {
		const block = blockOf(r);
		if (!follow(r, sqrefOf(block), sqref)) throw new RuleError("From those cells, the rule's formula would read cells off the edge of the sheet.");
		if (kids(block, "cfRule").length === 1) {
			if (block.hasAttribute("sqref")) block.setAttribute("sqref", sqref);
			else if (kids(block, "sqref")[0]) kids(block, "sqref")[0]!.textContent = sqref;
			return;
		}
		const own = doc.createElementNS(block.namespaceURI, block.nodeName);
		for (const a of Array.from(block.attributes)) if (a.name !== "sqref") own.setAttribute(a.name, a.value);
		block.parentNode!.insertBefore(own, block.nextSibling);
		own.appendChild(r);
		const xm = kids(block, "sqref")[0];
		if (xm) {
			const s = doc.createElementNS(xm.namespaceURI, xm.nodeName);
			s.textContent = sqref;
			own.appendChild(s);
		} else own.setAttribute("sqref", sqref);
	};

	if ("delete" in change) {
		remove(rule);
		if (partner) remove(partner);
		// What's left, numbered 1, 2, 3… in the same order.
		const left = Array.from(doc.getElementsByTagNameNS("*", "cfRule")).filter((r) => r.hasAttribute("priority"));
		left.map((r, i) => ({ r, i, p: Number(r.getAttribute("priority")) || 0 })).sort((a, b) => a.p - b.p || a.i - b.i).forEach((x, n) => x.r.setAttribute("priority", String(n + 1)));
	} else if ("ranges" in change) {
		if (!change.ranges.length) throw new RuleError("A rule needs cells to apply to.");
		const sqref = change.ranges.map(rectText).join(" ");
		place(rule, sqref);
		if (partner) place(partner, sqref);
	} else {
		const block = blockOf(rule);
		// A data bar Excel 2010 keeps a half of (solid fill, borders, negative bars, axis): only its colour changes.
		if (partner && change.spec.kind === "dataBar" && rule.getAttribute("type") === "dataBar") {
			const rgb = argb(change.spec.color);
			for (const c of [...kids(kids(rule, "dataBar")[0] ?? rule, "color"), ...Array.from(partner.getElementsByTagNameNS("*", "fillColor"))]) {
				for (const a of ["theme", "tint", "indexed", "auto"]) c.removeAttribute(a);
				c.setAttribute("rgb", rgb);
			}
			// Its ends, in both halves: Excel 2010's keeps its own lowest and highest (min or autoMin), its values as formulas.
			const stops = change.spec.stops ?? [{ type: "min" }, { type: "max" }];
			const mine = kids(kids(rule, "dataBar")[0] ?? rule, "cfvo");
			const theirs = Array.from(partner.getElementsByTagNameNS("*", "cfvo"));
			stops.forEach((st, i) => {
				const a = mine[i], b = theirs[i];
				if (a) {
					a.setAttribute("type", st.type);
					if (st.val === undefined) a.removeAttribute("val");
					else a.setAttribute("val", st.val.replace(/^=/, ""));
				}
				if (b) {
					const had = b.getAttribute("type") ?? "";
					const end = st.type === "min" || st.type === "max";
					if (!(end && had.toLowerCase().endsWith(st.type))) b.setAttribute("type", end ? `auto${st.type[0]!.toUpperCase()}${st.type.slice(1)}` : st.type);
					for (const f of kids(b, "f")) b.removeChild(f);
					if (st.val !== undefined) {
						const f = doc.createElementNS("http://schemas.microsoft.com/office/excel/2006/main", "xm:f");
						f.textContent = st.val.replace(/^=/, "");
						b.appendChild(f);
					}
				}
			});
			pkg.zip.file(path, serialize(doc));
			return save(pkg.zip);
		}
		const cells = rectsOf(sqrefOf(block));
		const fresh = buildRule(doc, change.spec, cells.length ? originOf(cells) : { row: 1, col: 1 });
		// What the rule window doesn't show of a data bar: its lengths, and whether the number shows with it.
		const oldBar = kids(rule, "dataBar")[0], newBar = kids(fresh, "dataBar")[0];
		if (oldBar && newBar) for (const a of Array.from(oldBar.attributes)) if (!a.name.startsWith("xmlns")) newBar.setAttribute(a.name, a.value);
		const was = rule.getAttribute("dxfId"), own = kids(rule, "dxf")[0];
		const to14 = inX14(change.spec), sqref = sqrefOf(block);
		if (!to14 && !isScale(change.spec)) fresh.setAttribute("dxfId", String(await addDxf(pkg, change.look, parseXml, serialize, was === null ? own : Number(was))));
		fresh.setAttribute("priority", String(priority));
		if (rule.getAttribute("stopIfTrue")) fresh.setAttribute("stopIfTrue", rule.getAttribute("stopIfTrue")!);
		if (to14) {
			const styles = !own && was !== null ? pkg.find("xl/styles.xml") : null;
			const old = own ?? (styles ? kids(parseXml((await pkg.read(styles)) ?? "").documentElement, "dxfs").flatMap((d) => kids(d, "dxf"))[Number(was)] : undefined);
			const made = toX14(doc, fresh, isScale(change.spec) ? null : lookDxf(doc, change.look, old ? doc.importNode(old, true) : undefined));
			if (x14) block.replaceChild(made, rule);
			else {
				remove(rule);
				addX14Rule(doc, made, sqref);
			}
		} else if (!x14) block.replaceChild(fresh, rule);
		else {
			remove(rule);
			addMainRule(doc, fresh, sqref);
		}
		if (partner) remove(partner);
	}
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

/** Removes an empty block of rules; an empty <x14:conditionalFormattings> (and its <ext> and <extLst>) goes too. */
function dropBlock(block: Element): void {
	const parent = block.parentNode as Element;
	parent.removeChild(block);
	if (parent.localName === "conditionalFormattings" && !kids(parent).length) {
		const ext = parent.parentNode as Element;
		ext.removeChild(parent);
		if (ext.localName === "ext" && !kids(ext).length) {
			const lst = ext.parentNode as Element;
			lst.removeChild(ext);
			if (!kids(lst).length) lst.parentNode!.removeChild(lst);
		}
	}
}

/** Adds a format for conditional formatting (a <dxf>) to the styles and returns its number. `base`: the format it changes, there by number or a rule's own. */
async function addDxf(pkg: Pkg, look: ConditionLook, parseXml: ParseXml, serialize: SerializeXml, base?: number | Element): Promise<number> {
	const stylesPath = await ensureStyles(pkg, parseXml, serialize);
	const doc = parseXml((await pkg.read(stylesPath)) ?? "");
	const root = doc.documentElement;
	let dxfs = kids(root, "dxfs")[0];
	if (!dxfs) {
		dxfs = newElement(doc, "dxfs");
		insertInOrder(root, dxfs, STYLESHEET_ORDER);
	}
	const old = typeof base === "number" ? kids(dxfs, "dxf")[base]?.cloneNode(true) : base && doc.importNode(base, true);
	dxfs.appendChild(lookDxf(doc, look, old as Element | undefined));
	const n = kids(dxfs, "dxf").length;
	dxfs.setAttribute("count", String(n));
	pkg.zip.file(stylesPath, serialize(doc));
	return n - 1;
}

/** A rule's format as a <dxf>. `old`: a copy of the one it had, which keeps what the rule window doesn't show (number format, borders, underline, strikethrough). */
function lookDxf(doc: Document, look: ConditionLook, old?: Element): Element {
	const dxf = newElement(doc, "dxf");
	for (const k of old ? kids(old) : []) if (k.localName !== "fill") dxf.appendChild(k);
	let font = kids(dxf, "font")[0];
	if (font) for (const k of kids(font).filter((e) => ["b", "i", "color"].includes(e.localName))) font.removeChild(k);
	if ((look.bold || look.italic || look.color) && !font) {
		font = newElement(doc, "font");
		dxf.insertBefore(font, dxf.firstChild);
	}
	if (font) {
		if (look.italic) font.insertBefore(newElement(doc, "i"), font.firstChild);
		if (look.bold) font.insertBefore(newElement(doc, "b"), font.firstChild);
		if (look.color) {
			const c = newElement(doc, "color");
			c.setAttribute("rgb", argb(look.color));
			font.insertBefore(c, kids(font).find((e) => ["name", "family", "charset", "scheme"].includes(e.localName)) ?? null);
		}
		if (!kids(font).length) dxf.removeChild(font);
	}
	if (look.fill) {
		const fill = newElement(doc, "fill"), pattern = newElement(doc, "patternFill"), bg = newElement(doc, "bgColor");
		bg.setAttribute("rgb", argb(look.fill));
		pattern.appendChild(bg);
		fill.appendChild(pattern);
		// After font and number format, before alignment, protection and border.
		dxf.insertBefore(fill, kids(dxf).find((e) => ["alignment", "protection", "border", "extLst"].includes(e.localName)) ?? null);
	}
	if (old && !kids(dxf).length) throw new RuleError("Pick a format for the rule to apply: a fill, a text colour, bold or italic.");
	return dxf;
}

/** Takes the cells (or, with null, the whole sheet) out of every conditional formatting rule, as Excel's Clear Rules. */
export async function clearConditions(data: ArrayBuffer | Uint8Array, sheetName: string, rects: Rect[] | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const { path, doc } = await sheetDoc(pkg, sheetName, parseXml);
	const cut = rects ?? [{ r1: 1, c1: 1, r2: MAX_ROW, c2: MAX_COL }];
	for (const block of Array.from(doc.getElementsByTagNameNS("*", "conditionalFormatting"))) {
		const own = block.getAttribute("sqref");
		const xm = kids(block, "sqref")[0];
		const was = own ?? xm?.textContent ?? "", left = sqrefMinus(was, cut);
		if (left) {
			follow(block, was, left);
			if (own !== null) block.setAttribute("sqref", left);
			else if (xm) xm.textContent = left;
		} else dropBlock(block);
	}
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

// ---------- tables ----------

/** A table's headings from the first row's texts: blanks become Column1, Column2…, repeats get 2, 3… as in Excel. */
export function tableHeadings(texts: string[]): string[] {
	const out: string[] = [];
	const seen = new Set<string>();
	const given = texts.map((raw) => raw.replace(/\r\n?/g, "\n").trim());
	// A blank one takes the first number no heading has.
	const free = () => { for (let n = 1; ; n++) if (!seen.has(`column${n}`) && !given.some((g) => g.toLowerCase() === `column${n}`)) return `Column${n}`; };
	given.forEach((raw) => {
		let base = raw || free();
		if (base.length > 255) base = base.slice(0, 255);
		let name = base;
		for (let n = 2; seen.has(name.toLowerCase()); n++) name = `${base}${n}`;
		seen.add(name.toLowerCase());
		out.push(name);
	});
	return out;
}

export interface TableInfo { name: string; sheet: string; rect: Rect; path: string }

/** Every table in the workbook. */
export async function listTables(pkg: Pkg, wb: Document, parseXml: ParseXml): Promise<(TableInfo & { id: number; doc: Document; rel: string; sheetPath: string })[]> {
	const out: (TableInfo & { id: number; doc: Document; rel: string; sheetPath: string })[] = [];
	for (const s of await sheetList(pkg, wb, parseXml)) {
		if (!s.path) continue;
		for (const t of await tableParts(pkg, s.path, parseXml)) {
			const doc = parseXml((await pkg.read(t.path)) ?? "");
			const root = doc.documentElement;
			const r = rectsOf(root.getAttribute("ref") ?? "")[0];
			if (!r) continue;
			out.push({ name: root.getAttribute("displayName") ?? root.getAttribute("name") ?? "", sheet: s.name, rect: r, path: t.path, id: Number(root.getAttribute("id")) || 0, doc, rel: t.id, sheetPath: s.path });
		}
	}
	return out;
}

/**
 * Makes the cells a table (Format as Table), the first row its headings. `headings` are what the header cells must hold
 * (from tableHeadings); the caller writes them. Refused where Excel refuses: over another table, merged cells or an
 * array formula.
 */
export async function addTable(data: ArrayBuffer | Uint8Array, sheetName: string, rect: Rect, headings: string[], parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; name: string }> {
	if (rect.r2 <= rect.r1) throw new RuleError("A table needs a row of headings and at least one row under it.");
	if (headings.length !== rect.c2 - rect.c1 + 1) throw new RuleError("Every column needs a heading.");
	const pkg = await openPackage(data, parseXml);
	const wb = await workbookDoc(pkg, parseXml);
	const { path, doc } = await sheetDoc(pkg, sheetName, parseXml);
	const ws = doc.documentElement;
	const tables = await listTables(pkg, wb, parseXml);
	const clash = tables.find((t) => t.sheet.toLowerCase() === sheetName.toLowerCase() && overlaps(t.rect, rect));
	if (clash) throw new RuleError(`These cells overlap the table ${clash.name}. A table can't overlap another.`);
	for (const m of Array.from(doc.getElementsByTagNameNS("*", "mergeCell"))) {
		const r = rectsOf(m.getAttribute("ref") ?? "")[0];
		if (r && overlaps(r, rect)) throw new RuleError(`${rectText(r)} is merged. A table can't hold merged cells; unmerge them first.`);
	}
	for (const f of Array.from(doc.getElementsByTagNameNS("*", "f"))) {
		if (f.getAttribute("t") !== "array" && f.getAttribute("t") !== "dataTable") continue;
		const r = rectsOf(f.getAttribute("ref") ?? "")[0];
		if (r && overlaps(r, rect)) throw new RuleError(`${rectText(r)} is an array formula. A table can't hold one.`);
	}
	const filter = kids(ws, "autoFilter")[0];
	const fr = filter ? rectsOf(filter.getAttribute("ref") ?? "")[0] : undefined;
	if (fr && overlaps(fr, rect)) throw new RuleError("The sheet's filter covers these cells. Remove the filter first; the table brings its own.");

	const names = new Set([...tables.map((t) => t.name.toLowerCase()), ...Array.from(wb.getElementsByTagNameNS("*", "definedName")).map((d) => (d.getAttribute("name") ?? "").toLowerCase())]);
	let n = 1;
	while (names.has(`table${n}`)) n++;
	const name = `Table${n}`;
	const id = Math.max(0, ...tables.map((t) => t.id)) + 1;
	const ref = rectText(rect);
	const part = freePath(pkg, "xl/tables/table", ".xml");
	const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
	const columns = headings.map((h, i) => `<tableColumn id="${i + 1}" name="${esc(columnAttr(h))}"/>`).join("");
	pkg.zip.file(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="${NS_MAIN}" id="${id}" name="${name}" displayName="${name}" ref="${ref}" totalsRowShown="0"><autoFilter ref="${ref}"/><tableColumns count="${headings.length}">${columns}</tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`);
	await addContentType(pkg, parseXml, serialize, part, "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml");
	const relsName = relsPath(path);
	const relsXml = (await pkg.read(relsName)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`;
	const rels = parseXml(relsXml);
	const rid = addRel(rels, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table", relativeTarget(path, part));
	pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
	let parts = kids(ws, "tableParts")[0];
	if (!parts) {
		parts = newElement(doc, "tableParts");
		insertInOrder(ws, parts, SHEET_ORDER);
	}
	const tp = newElement(doc, "tablePart");
	tp.setAttributeNS(NS_REL, "r:id", rid);
	parts.appendChild(tp);
	parts.setAttribute("count", String(kids(parts, "tablePart").length));
	pkg.zip.file(path, serialize(doc));
	return { bytes: await save(pkg.zip), name };
}

/** Renames a table, following it in every formula that reads it by name. */
export async function renameTable(data: ArrayBuffer | Uint8Array, from: string, to: string, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const wb = await workbookDoc(pkg, parseXml);
	const tables = await listTables(pkg, wb, parseXml);
	const t = tables.find((x) => x.name.toLowerCase() === from.toLowerCase());
	if (!t) throw new RuleError(`There's no table "${from}".`);
	const taken = [...tables.filter((x) => x !== t).map((x) => x.name), ...Array.from(wb.getElementsByTagNameNS("*", "definedName")).map((d) => d.getAttribute("name") ?? "")];
	const bad = badName(to, taken);
	if (bad) throw new RuleError(bad);
	t.doc.documentElement.setAttribute("name", to);
	t.doc.documentElement.setAttribute("displayName", to);
	pkg.zip.file(t.path, serialize(t.doc));
	await eachFormula(pkg, wb, parseXml, serialize, (f) => renameNames(f, (n, sheet) => (sheet === null && n.toLowerCase() === t.name.toLowerCase() ? to : null)));
	// Pivot tables that read the table by name follow it.
	await eachPivotSource(pkg, parseXml, serialize, t.name, (src) => src.setAttribute("name", to));
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(wb));
	return save(pkg.zip);
}

/** Calls `fn` on each pivot cache's <worksheetSource> that reads table `table` by name, saving the caches it changes. */
async function eachPivotSource(pkg: Pkg, parseXml: ParseXml, serialize: SerializeXml, table: string, fn: (src: Element) => void): Promise<void> {
	const caches: string[] = [];
	pkg.zip.forEach((name) => { if (/^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/i.test(name)) caches.push(name); });
	for (const name of caches) {
		const doc = parseXml((await pkg.zip.file(name)!.async("string")).replace(/^\uFEFF/, ""));
		let any = false;
		for (const src of Array.from(doc.getElementsByTagNameNS("*", "worksheetSource"))) {
			if ((src.getAttribute("name") ?? "").toLowerCase() !== table.toLowerCase()) continue;
			fn(src);
			any = true;
		}
		if (any) pkg.zip.file(name, serialize(doc));
	}
}

/** Whether a filter in `el` (a table, or a sheet's own filter) shows only some rows. `on`: only by the columns it's true for, from 0. */
export const filtersSomething = (el: Element, on: (colId: number) => boolean = () => true): boolean =>
	Array.from(el.getElementsByTagNameNS("*", "filterColumn")).some((f) => kids(f).length > 0 && on(Number(f.getAttribute("colId"))));

/**
 * The rows of a sheet to show again when the filters on some of its columns go (`goes`), as Excel shows them. A file
 * doesn't say whether a filter or Hide hid a row: it's the filter where the filter leaves the row out, as its cells are
 * now, and no filter that stays does too. A grouped row may be hidden by its group, and stays. With a filter Ingot can't
 * work out (by colour or icon), every hidden row under its headings counts as its, unless the sheet has rows hidden
 * outside its filters: then some were hidden by hand, and which can't be told.
 */
export async function rowsFreed(data: Uint8Array, sheetName: string, goes: (f: AutoFilter, col: number) => boolean, parseXml: ParseXml): Promise<number[]> {
	const wb = await readWorkbook(data, parseXml);
	const sheet = wb.sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
	if (!sheet?.hiddenRows?.size) return [];
	const hides = (f: AutoFilter) => {
		try {
			return hiddenBy(sheet, f, wb.date1904, (c) => isDateFormat(wb.styles?.[c.style ?? 0]?.fmt ?? "")).hide;
		} catch {
			return null; // Filtered in a way Ingot can't work out.
		}
	};
	const freed = new Set<number>(), stay: Rect[] = [], kept = new Set<number>();
	const byHand = [...sheet.hiddenRows].some((r) => !sheet.outline?.rows.has(r) && !sheet.autoFilters?.some((f) => r > f.range.r1 && r <= f.range.r2));
	for (const f of sheet.autoFilters ?? []) {
		const left = { ...f, columns: new Map([...f.columns].filter(([col]) => !goes(f, col))) };
		const still = hides(left);
		if (still) for (const r of still) kept.add(r);
		else stay.push(f.range);
		if (left.columns.size === f.columns.size) continue;
		const all = hides(f);
		for (const r of all ?? (byHand ? [] : sheet.hiddenRows)) if (sheet.hiddenRows.has(r) && r > f.range.r1 && r <= f.range.r2) freed.add(r);
	}
	return [...freed].filter((r) => !kept.has(r) && !sheet.outline?.rows.has(r) && !stay.some((s) => r > s.r1 && r <= s.r2));
}

/** Shows hidden rows again. */
export function showRows(sheet: Document, rows: number[]): void {
	if (!rows.length) return;
	const again = new Set(rows);
	for (const r of Array.from(sheet.getElementsByTagNameNS("*", "row"))) if (again.has(Number(r.getAttribute("r")))) r.removeAttribute("hidden");
}

/**
 * Turns a table back into plain cells (Convert to Range): formulas that read it by name read its cells instead, and its
 * filter buttons go. The cells keep what they hold.
 */
export async function convertTable(data: ArrayBuffer | Uint8Array, name: string, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const wb = await workbookDoc(pkg, parseXml);
	const tables = await listTables(pkg, wb, parseXml);
	const t = tables.find((x) => x.name.toLowerCase() === name.toLowerCase());
	if (!t) throw new RuleError(`There's no table "${name}".`);
	const root = t.doc.documentElement;
	const header = Number(root.getAttribute("headerRowCount") ?? 1);
	const totals = Number(root.getAttribute("totalsRowCount") ?? 0);
	const columns = Array.from(t.doc.getElementsByTagNameNS("*", "tableColumn")).map(columnName);
	const place: TablePlace = { name: t.name, sheet: t.sheet, ...t.rect, columns, headerRows: header, totalsRows: totals };
	// Its slicers go with it, as in Excel.
	const id = root.getAttribute("id"), bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
	if (id !== null) {
		const without = await deleteTableSlicers(bytes, id, null, parseXml, serialize).catch((e: unknown) => {
			throw e instanceof DrawingError ? new RuleError(e.message) : e;
		});
		if (without !== bytes) return convertTable(without, name, parseXml, serialize);
		// One that couldn't be found on any sheet would be left filtering a table that's gone.
		if ((await tableSlicerCaches(pkg, id, null, parseXml)).size) throw new RuleError(`Ingot can't remove a slicer that filters ${t.name}. Remove it in Excel first, then convert the table.`);
	}
	const again = filtersSomething(root) ? await rowsFreed(bytes, t.sheet, (f) => f.table?.toLowerCase() === t.name.toLowerCase(), parseXml) : [];
	// Pivot tables that read it by name read its cells instead.
	await eachPivotSource(pkg, parseXml, serialize, t.name, (src) => {
		src.removeAttribute("name");
		src.setAttribute("ref", `${indexToCol(t.rect.c1)}${t.rect.r1}:${indexToCol(t.rect.c2)}${t.rect.r2 - totals}`);
		src.setAttribute("sheet", t.sheet);
	});
	// The formulas of its calculated columns stay in the cells; tableRefs reads each one for its own row.
	await eachFormula(pkg, wb, parseXml, serialize, (f, _own, row) => tableRefs(f, [place], row));
	pkg.zip.remove(t.path);
	const relsName = relsPath(t.sheetPath);
	const rels = parseXml((await pkg.read(relsName)) ?? "");
	for (const r of Array.from(rels.getElementsByTagNameNS("*", "Relationship"))) if (r.getAttribute("Id") === t.rel) r.parentNode!.removeChild(r);
	pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
	const sheet = parseXml((await pkg.read(t.sheetPath)) ?? "");
	for (const tp of Array.from(sheet.getElementsByTagNameNS("*", "tablePart"))) {
		if ((tp.getAttributeNS(NS_REL, "id") ?? tp.getAttribute("r:id")) !== t.rel) continue;
		const parts = tp.parentNode as Element;
		parts.removeChild(tp);
		if (!kids(parts, "tablePart").length) parts.parentNode!.removeChild(parts);
		else parts.setAttribute("count", String(kids(parts, "tablePart").length));
	}
	showRows(sheet, again);
	pkg.zip.file(t.sheetPath, serialize(sheet));
	const ctName = pkg.find("[Content_Types].xml");
	const ct = await pkg.read("[Content_Types].xml");
	if (ctName && ct) {
		const doc = parseXml(ct);
		for (const o of Array.from(doc.getElementsByTagNameNS("*", "Override"))) if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === t.path.toLowerCase()) o.parentNode!.removeChild(o);
		pkg.zip.file(ctName, serialize(doc));
	}
	calcOnLoad(wb);
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(wb));
	return save(pkg.zip);
}

/** Stops as saved: a number for a number or percent, a formula as Excel keeps it; or why one can't be. */
export function savedStops(list: Stop[], toFormula: (typed: string) => string | null, asNumber: (typed: string) => number | null): Stop[] | string {
	const out: Stop[] = [];
	for (const st of list) {
		if (st.type === "min" || st.type === "max") { out.push({ type: st.type }); continue; }
		const typed = (st.val ?? "").trim();
		if (!typed) return "Fill in a value for each stop.";
		if (st.type === "formula") {
			const f = toFormula(typed.startsWith("=") ? typed : `=${typed}`);
			if (f === null) return `${typed} isn't a formula Ingot can read.`;
			out.push({ type: "formula", val: f.replace(/^=/, "") });
			continue;
		}
		// "50%" is 50 percent here, not a half.
		const share = st.type === "percent" || st.type === "percentile";
		const n = asNumber(share ? typed.replace(/\s*%$/, "") : typed);
		// A number can be a cell's, which Excel keeps as it is.
		const cell = n === null && st.type === "num" ? toFormula(typed.startsWith("=") ? typed : `=${typed}`)?.replace(/^=/, "") : undefined;
		if (cell && /^(?:(?:'(?:[^']|'')+'|[^'!]+)!)?\$[A-Z]{1,3}\$\d+$/i.test(cell)) {
			out.push({ type: "num", val: cell });
			continue;
		}
		if (n === null) return `${typed} isn't a number.`;
		if (share && (n < 0 || n > 100)) return "Percents and percentiles go from 0 to 100.";
		out.push({ type: st.type, val: String(n) });
	}
	list.forEach((st, i) => { if (st.gt) out[i]!.gt = true; });
	return out;
}
