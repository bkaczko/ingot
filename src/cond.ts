// Conditional formatting (Home › Conditional Formatting) and dropdown lists (Data › Data Validation), read from a
// sheet's XML and worked out for its cells. Rules that are formulas are worked out by the calculation engine; the rest
// (comparisons, text, top/bottom, averages, duplicates, dates, colour scales, data bars, icon sets) here.
import type { CellStyle } from "./styles";
import { MAX_COL, MAX_ROW, mapRefs, moveFormula, parseRefBody, rebase, relative } from "./refs";
import { indexToCol, parseA1 } from "./xlsx";
import { inlineNames, tableRefs } from "./file-formula";
import { editText, typedValue } from "./typed";
import type { TypedContext } from "./typed";
import type { Cell, CellValue, ParseXml, Sheet, TableDef } from "./xlsx";

export interface Rect { r1: number; c1: number; r2: number; c2: number }

/** One threshold of a colour scale, data bar or icon set. */
export interface Cfvo { type: string; val?: string; gte: boolean }

export interface CondRule {
	type: string;
	priority: number;
	stopIfTrue?: boolean;
	dxf?: number;
	/** The format of a rule in Excel 2010's part of the sheet, which is kept with it rather than in the styles. */
	look?: Partial<CellStyle>;
	operator?: string;
	formulas: string[];
	text?: string;
	rank?: number;
	percent?: boolean;
	bottom?: boolean;
	aboveAverage?: boolean;
	equalAverage?: boolean;
	stdDev?: number;
	timePeriod?: string;
	scale?: { cfvo: Cfvo[]; colors: string[] };
	bar?: { cfvo: Cfvo[]; color: string; showValue: boolean };
	/** `custom`: its icons one by one, lowest first, each from any set ("NoIcons" for none). */
	icons?: { set: string; cfvo: Cfvo[]; reverse: boolean; showValue: boolean; custom?: { set: string; id: number }[] };
}

export interface CondBlock { ranges: Rect[]; rules: CondRule[] }

/** A dropdown list (or other check) on some cells. */
export interface Validation {
	ranges: Rect[];
	type: string;
	/** The list's items, as written ("a,b,c"), or a formula (a range or name) giving them. */
	formula1?: string;
	formula2?: string;
	operator?: string;
	/** Excel shows no arrow when this is set (its showDropDown="1" means hide it). */
	noArrow: boolean;
	allowBlank: boolean;
	/** "stop" refuses a wrong entry; "warning" and "information" only warn; "none" lets it in, its error message being off. */
	errorStyle: string;
	error?: string;
	errorTitle?: string;
}

/** What conditional formatting changes about a cell. */
export interface CondLook {
	fill?: string;
	color?: string;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	fmt?: string;
	border?: CellStyle["border"];
	/** A data bar: how far across the cell (0 to 1) and its colour. */
	bar?: { to: number; color: string };
	/** Its set and number there (Excel's iconId), for filters by icon. */
	icon?: { glyph: string; color: string; set?: string; id?: number };
	/** The rule shows only the bar or icon. */
	hideValue?: boolean;
}

const ATTR = (el: Element, name: string) => el.getAttribute(name) ?? undefined;
const kids = (el: Element, name: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);

/** "A1:B3 D5" as rectangles. */
export function sqrefRects(sqref: string): Rect[] {
	const out: Rect[] = [];
	for (const part of sqref.trim().split(/\s+/)) {
		const p = parseRefBody(part.replace(/\$/g, ""));
		if (!p) continue;
		out.push({ r1: p.r1 ?? 1, c1: p.c1 ?? 1, r2: p.r2 ?? MAX_ROW, c2: p.c2 ?? MAX_COL });
	}
	return out;
}

/** The cell a rule's or check's formulas are written for: the top left of all its ranges together (B1 for "B3:C6 F1:G2"), as Excel saves them. */
export function originOf(ranges: Rect[]): { row: number; col: number } {
	return { row: Math.min(...ranges.map((r) => r.r1)), col: Math.min(...ranges.map((r) => r.c1)) };
}

/** The colour of a <color> element as CSS, for colour scales and bars. */
export function argbCss(el: Element | undefined, theme: string[]): string {
	if (!el) return "#638ec6";
	const rgb = el.getAttribute("rgb");
	let hex = rgb ? (rgb.length === 8 ? rgb.slice(2) : rgb) : undefined;
	const th = el.getAttribute("theme");
	if (!hex && th !== null) hex = theme[Number(th)];
	if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return "#638ec6";
	const tint = Number(el.getAttribute("tint") ?? 0);
	if (tint) {
		const mix = (c: number) => Math.round(tint < 0 ? c * (1 + tint) : c + (255 - c) * tint);
		hex = [0, 2, 4].map((i) => mix(parseInt(hex!.slice(i, i + 2), 16)).toString(16).padStart(2, "0")).join("");
	}
	return `#${hex.toLowerCase()}`;
}

/** Pulls each <tag>…</tag> (or <tag/>) out of a long sheet XML without parsing all of it. */
export function sections(xml: string, tag: string): string[] {
	const out: string[] = [];
	const open = new RegExp(`<((?:\\w+:)?${tag})\\b`, "g");
	for (let m; (m = open.exec(xml));) {
		const name = m[1]!;
		const selfClose = xml.indexOf(">", m.index);
		if (selfClose > 0 && xml[selfClose - 1] === "/") {
			out.push(xml.slice(m.index, selfClose + 1));
			continue;
		}
		const end = xml.indexOf(`</${name}>`, m.index);
		if (end < 0) break;
		out.push(xml.slice(m.index, end + name.length + 3));
		open.lastIndex = end;
	}
	return out;
}

/** Wraps a piece of sheet XML so it parses on its own, whatever prefixes it uses. */
export function fragment(parseXml: ParseXml, xml: string, root: string): Element | undefined {
	// Excel adds attributes like xr:uid whose prefix the sheet's root declares; each gets a stand-in here.
	const known: Record<string, string> = { xm: "http://schemas.microsoft.com/office/excel/2006/main", x14: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" };
	for (const m of xml.matchAll(/[<\s/](\w+):[\w-]+/g)) if (m[1] !== "xmlns" && m[1] !== "xml" && !known[m[1]!]) known[m[1]!] = `urn:ingot-${m[1]}`;
	for (const m of xml.matchAll(/xmlns:(\w+)=/g)) delete known[m[1]!];
	const decl = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ${Object.entries(known).map(([k, v]) => `xmlns:${k}="${v}"`).join(" ")}`;
	try {
		const doc = parseXml(`<r ${decl}>${xml}</r>`);
		return Array.from(doc.documentElement.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === root);
	} catch {
		return undefined;
	}
}

function readCfvo(el: Element): Cfvo {
	const v = ATTR(el, "val") ?? kids(el, "f")[0]?.textContent ?? undefined;
	return { type: ATTR(el, "type") ?? "num", ...(v !== undefined ? { val: v } : {}), gte: ATTR(el, "gte") !== "0" };
}

/** A sheet's conditional formatting rules, from its XML. `theme` gives the theme's colours for scales and bars; `readLook` reads a format kept with its rule. */
export function sheetConditions(xml: string, parseXml: ParseXml, theme: string[], readLook?: (dxf: Element) => Partial<CellStyle>): CondBlock[] {
	const out: CondBlock[] = [];
	if (!/<(?:\w+:)?conditionalFormatting\b/.test(xml)) return out;
	for (const sec of sections(xml, "conditionalFormatting")) {
		const el = fragment(parseXml, sec, "conditionalFormatting");
		if (!el) continue;
		// Excel 2010's own rules (in the sheet's extLst) give their range in <xm:sqref> and formulas in <xm:f>.
		const sqref = ATTR(el, "sqref") ?? kids(el, "sqref")[0]?.textContent ?? "";
		const ranges = sqrefRects(sqref);
		if (!ranges.length) continue;
		const rules: CondRule[] = [];
		for (const r of kids(el, "cfRule")) {
			const type = ATTR(r, "type");
			if (!type) continue;
			const rule: CondRule = {
				type,
				priority: Number(ATTR(r, "priority") ?? 1e9),
				formulas: kids(r, "formula").concat(kids(r, "f")).map((f) => f.textContent ?? ""),
			};
			if (ATTR(r, "stopIfTrue") === "1" || ATTR(r, "stopIfTrue") === "true") rule.stopIfTrue = true;
			const dxf = ATTR(r, "dxfId");
			if (dxf !== undefined) rule.dxf = Number(dxf);
			const own = kids(r, "dxf")[0];
			if (own && readLook) rule.look = readLook(own);
			const op = ATTR(r, "operator");
			if (op) rule.operator = op;
			const text = ATTR(r, "text");
			if (text !== undefined) rule.text = text;
			if (ATTR(r, "rank")) rule.rank = Number(ATTR(r, "rank"));
			if (ATTR(r, "percent") === "1") rule.percent = true;
			if (ATTR(r, "bottom") === "1") rule.bottom = true;
			if (ATTR(r, "aboveAverage") === "0") rule.aboveAverage = false;
			if (ATTR(r, "equalAverage") === "1") rule.equalAverage = true;
			if (ATTR(r, "stdDev")) rule.stdDev = Number(ATTR(r, "stdDev"));
			const tp = ATTR(r, "timePeriod");
			if (tp) rule.timePeriod = tp;
			const cs = kids(r, "colorScale")[0];
			if (cs) rule.scale = { cfvo: kids(cs, "cfvo").map(readCfvo), colors: kids(cs, "color").map((c) => argbCss(c, theme)) };
			const db = kids(r, "dataBar")[0];
			if (db) rule.bar = { cfvo: kids(db, "cfvo").map(readCfvo), color: argbCss(kids(db, "color")[0], theme), showValue: ATTR(db, "showValue") !== "0" };
			const is = kids(r, "iconSet")[0];
			const each = is ? kids(is, "cfIcon").map((c) => ({ set: ATTR(c, "iconSet") ?? "NoIcons", id: Number(ATTR(c, "iconId") ?? 0) })) : [];
			if (is) rule.icons = { ...(each.length ? { custom: each } : {}), set: ATTR(is, "iconSet") ?? "3TrafficLights1", cfvo: kids(is, "cfvo").map(readCfvo), reverse: ATTR(is, "reverse") === "1", showValue: ATTR(is, "showValue") !== "0" };
			rules.push(rule);
		}
		if (rules.length) out.push({ ranges, rules });
	}
	return out;
}

/** A sheet's data validation (dropdown lists and checks on what's typed), from its XML. */
export function sheetValidations(xml: string, parseXml: ParseXml): Validation[] {
	const out: Validation[] = [];
	if (!/<(?:\w+:)?dataValidation\b/.test(xml)) return out;
	for (const sec of sections(xml, "dataValidation")) {
		const el = fragment(parseXml, sec, "dataValidation");
		if (!el) continue;
		const ranges = sqrefRects(ATTR(el, "sqref") ?? kids(el, "sqref")[0]?.textContent ?? "");
		const type = ATTR(el, "type") ?? "none";
		if (!ranges.length || type === "none") continue;
		const f = (n: string) => {
			const e = kids(el, n)[0];
			return e ? (kids(e, "f")[0]?.textContent ?? e.textContent ?? undefined) : undefined;
		};
		const v: Validation = {
			ranges,
			type,
			noArrow: ATTR(el, "showDropDown") === "1" || ATTR(el, "showDropDown") === "true",
			allowBlank: ATTR(el, "allowBlank") === "1" || ATTR(el, "allowBlank") === "true",
			errorStyle: ATTR(el, "errorStyle") ?? "stop",
		};
		const f1 = f("formula1"), f2 = f("formula2");
		if (f1 !== undefined) v.formula1 = f1;
		if (f2 !== undefined) v.formula2 = f2;
		if (ATTR(el, "operator")) v.operator = ATTR(el, "operator");
		if (ATTR(el, "error")) v.error = ATTR(el, "error");
		if (ATTR(el, "errorTitle")) v.errorTitle = ATTR(el, "errorTitle");
		// A check whose error message is turned off, as it is when the file doesn't say, doesn't stop anything.
		if (!/^(?:1|true)$/.test(ATTR(el, "showErrorMessage") ?? "")) v.errorStyle = "none";
		out.push(v);
	}
	return out;
}

export const inRect = (r: Rect, row: number, col: number): boolean => row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;

/** The validation on a cell, if any. */
export function validationAt(sheet: Sheet, ref: string): Validation | undefined {
	const p = parseA1(ref);
	if (!p || !sheet.validations) return undefined;
	return sheet.validations.find((v) => v.ranges.some((r) => inRect(r, p.row, p.col)));
}

/** What a check's formulas are read with: the workbook's sheets, names and tables. */
export interface CheckBook { sheets: Sheet[]; names: { name: string; formula: string; scope?: number | null }[]; tables?: TableDef[]; date1904?: boolean }

/** One choice of a dropdown: what the list shows, and the cell it comes from when it isn't written in the check. */
export interface ListChoice { text: string; cell?: Cell }

type Book = Pick<CheckBook, "sheets" | "names">;
type Name = CheckBook["names"][number];

const WORDS = /[\p{L}\p{N}_.\\?]+/gu;

/** Whether a formula has one of these names in it (or text that looks like one). */
const mentions = (formula: string, names: ReadonlyMap<string, unknown>): boolean => (formula.toLowerCase().match(WORDS) ?? []).some((w) => names.has(w));

const moving = new WeakMap<Name[], { own: Set<Name>; by: Map<string, Name[]> }>();

/** The names that mean another cell from each cell, by themselves or through another name, and all names called the same. */
function movingNames(names: Name[]): { own: Set<Name>; by: Map<string, Name[]> } {
	const known = moving.get(names);
	if (known) return known;
	const own = new Set(names.filter((n) => relative(n.formula))), by = new Map<string, Name[]>();
	if (own.size) {
		const all = new Map<string, Name[]>(), users = new Map<string, Name[]>();
		const put = (to: Map<string, Name[]>, key: string, n: Name) => { const list = to.get(key); if (list) list.push(n); else to.set(key, [n]); };
		for (const n of names) {
			put(all, n.name.toLowerCase(), n);
			for (const w of new Set(n.formula.toLowerCase().match(WORDS) ?? [])) put(users, w, n);
		}
		for (const n of own) {
			const key = n.name.toLowerCase();
			by.set(key, all.get(key)!);
			for (const u of users.get(key) ?? []) own.add(u);
		}
	}
	const out = { own, by };
	moving.set(names, out);
	return out;
}

/**
 * A rule's or check's formula with each name that means another cell from each cell ("the one to the left") written out
 * for the cell at `at`.
 */
function placeNames(formula: string, sheet: Sheet, book: Book, at: { row: number; col: number }, depth = 0): string {
	const { own, by } = movingNames(book.names);
	if (!own.size || depth > 20 || !mentions(formula, by)) return formula;
	const find = (on: string | undefined, name: string, qualified: boolean): string | null => {
		const scope = on === undefined ? -1 : book.sheets.findIndex((s) => s.name.toLowerCase() === on.toLowerCase());
		const hits = by.get(name.toLowerCase()) ?? [];
		const n = hits.find((h) => typeof h.scope === "number" && h.scope === scope) ?? (qualified && !hits.some((h) => typeof h.scope !== "number") ? undefined : hits.find((h) => typeof h.scope !== "number"));
		return n && own.has(n) ? placeNames(rebase(n.formula, at.row - 1, at.col - 1), (typeof n.scope === "number" ? book.sheets[n.scope] : undefined) ?? sheet, book, at, depth + 1) : null;
	};
	const out = inlineNames(formula, sheet.name, find);
	// A name on its own is the cells themselves, not cells in brackets.
	return out !== formula && /^\s*(?:(?:'(?:[^']|'')+'|[^'!:()\s]+)!)?[^'!:()\s]+\s*$/.test(formula) && /^\(.*\)$/s.test(out) ? out.slice(1, -1) : out;
}

/** A check's formula as it reads for one cell it covers. */
const checkFormula = (v: Validation, f: string, sheet: Sheet, book: Book, at?: { row: number; col: number }): string => {
	return at ? placeNames(formulaFor(f.trim(), originOf(v.ranges), at.row, at.col), sheet, book, at) : f.trim().replace(/^=/, "");
};

/** The cells a check's formula stands for: a range, whole columns, a name, a table's column or an INDIRECT of one; null for anything else. */
function sourceCells(formula: string, sheet: Sheet, book: CheckBook, row?: number): { sheet: Sheet; r1: number; c1: number; r2: number; c2: number } | null {
	const own = book.sheets.findIndex((s) => s.name === sheet.name);
	const places = (book.tables ?? []).flatMap((t) => {
		const p = parseRefBody(t.ref);
		return p?.r1 === undefined || p.c1 === undefined ? [] : [{ name: t.name, sheet: t.sheet, r1: p.r1, c1: p.c1, r2: p.r2!, c2: p.c2!, columns: t.columns, headerRows: t.headerRows, totalsRows: t.totalsRows }];
	});
	let f = formula;
	for (let depth = 0; depth < 5; depth++) {
		f = f.trim().replace(/^=/, "").trim();
		const m = /^(?:(?:'((?:[^']|'')+)'|([^'!:()[\]"]+))!)?(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$/i.exec(f);
		const p = m ? parseRefBody(m[3]!) : null;
		if (m && p) {
			const from = m[1]?.replace(/''/g, "'") ?? m[2];
			const src = from ? book.sheets.find((s) => s.name.toLowerCase() === from.toLowerCase()) : sheet;
			// Whole columns and rows, and ranges past the last row used, stop where the sheet does.
			return src ? { sheet: src, r1: p.r1 ?? 1, c1: p.c1 ?? 1, r2: Math.min(p.r2 ?? MAX_ROW, Math.max(src.rows, p.r1 ?? 1)), c2: Math.min(p.c2 ?? MAX_COL, Math.max(src.cols, p.c1 ?? 1)) } : null;
		}
		const indirect = /^INDIRECT\(\s*(?:"((?:[^"]|"")*)"|([^"()]+))\s*\)$/i.exec(f);
		if (indirect) {
			let text = indirect[1]?.replace(/""/g, '"');
			if (text === undefined) {
				const at = sourceCells(indirect[2]!, sheet, book, row);
				const v = at && at.r1 === at.r2 && at.c1 === at.c2 ? at.sheet.cells.get(`${indexToCol(at.c1)}${at.r1}`)?.value : undefined;
				if (typeof v !== "string") return null;
				text = v;
			}
			f = text;
			continue;
		}
		if (f.includes("[")) {
			const cells = tableRefs(f, places, row);
			if (cells === f) return null;
			f = cells;
			continue;
		}
		// The sheet's own name comes before the workbook's.
		const named = /^(?:(?:'((?:[^']|'')+)'|([^'!:()]+))!)?([^'!:()\s]+)$/.exec(f);
		if (!named) return null;
		const on = named[1]?.replace(/''/g, "'") ?? named[2];
		const scope = on ? book.sheets.findIndex((s) => s.name.toLowerCase() === on.toLowerCase()) : own;
		const hits = book.names.filter((n) => n.name.toLowerCase() === named[3]!.toLowerCase());
		const name = hits.find((n) => (n.scope ?? undefined) !== undefined && n.scope === scope) ?? hits.find((n) => (n.scope ?? undefined) === undefined);
		if (!name) return null;
		f = name.formula;
	}
	return null;
}

/** A dropdown's choices: written out ("Yes,No") or from cells, for the cell at `at`; empty when Ingot can't tell. */
export function listChoices(v: Validation, sheet: Sheet, book: CheckBook, at?: { row: number; col: number }): ListChoice[] {
	const f = (v.formula1 ?? "").trim();
	if (/^".*"$/s.test(f)) return f.slice(1, -1).replace(/""/g, '"').split(",").map((s) => s.trim()).filter((s) => s !== "").map((text) => ({ text }));
	const src = sourceCells(checkFormula(v, f, sheet, book, at), sheet, book, at?.row);
	return src ? choicesIn(src) : [];
}

type Cells = NonNullable<ReturnType<typeof sourceCells>>;

function choicesIn(src: Cells): ListChoice[] {
	const out: ListChoice[] = [];
	for (let r = src.r1; r <= src.r2; r++) {
		for (let c = src.c1; c <= src.c2; c++) {
			const cell = src.sheet.cells.get(`${indexToCol(c)}${r}`);
			if (cell && cell.text !== "") out.push({ text: cell.text, cell });
		}
	}
	return out;
}

/** Works formulas out in the calculation engine, each naming the sheet of every cell it reads; null when it can't. */
export type Evaluate = (formulas: string[]) => Promise<CellValue[] | null>;

/** `text` split at `sep` where it isn't inside brackets or quotes. */
function splitTop(text: string, sep: string): string[] {
	const out = [""];
	let depth = 0, quote = "";
	for (const ch of text) {
		if (quote) quote = ch === quote ? "" : quote;
		else if (ch === '"' || ch === "'") quote = ch;
		else if ("([{".includes(ch)) depth++;
		else if (")]}".includes(ch)) depth--;
		if (ch === sep && !depth && !quote) out.push("");
		else out[out.length - 1] += ch;
	}
	return out;
}

/** The cells a formula comes to when it works out which (OFFSET, INDEX, INDIRECT, IF, CHOOSE, A2:INDEX(…), A2#); null when Ingot can't tell. */
async function workedCells(formula: string, sheet: Sheet, book: CheckBook, evaluate: Evaluate, row?: number, depth = 0): Promise<Cells | null> {
	const f = formula.trim().replace(/^=/, "").trim().replace(/^_xlfn\.(?:_xlws\.)?/i, "");
	if (depth > 12 || !f) return null;
	const cells = (g: string) => workedCells(g, sheet, book, evaluate, row, depth + 1);
	const direct = sourceCells(f, sheet, book, row);
	if (direct) return direct;
	const spilled = /^(.+)#$/.exec(f)?.[1] ?? /^ANCHORARRAY\((.+)\)$/i.exec(f)?.[1];
	if (spilled) {
		const at = sourceCells(spilled, sheet, book, row);
		const r = at && parseRefBody(at.sheet.cells.get(`${indexToCol(at.c1)}${at.r1}`)?.spill?.replace(/\$/g, "") ?? "");
		return at && r?.r1 !== undefined && r.c1 !== undefined ? { sheet: at.sheet, r1: r.r1, c1: r.c1, r2: r.r2 ?? r.r1, c2: r.c2 ?? r.c1 } : null;
	}
	const ends = splitTop(f, ":");
	if (ends.length === 2) {
		const [a, b] = [await cells(ends[0]!), await cells(ends[1]!)];
		return a && b && a.sheet === b.sheet ? { sheet: a.sheet, r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) } : null;
	}
	const name = book.names.find((n) => n.name.toLowerCase() === f.toLowerCase() && (n.scope ?? undefined) === book.sheets.findIndex((s) => s.name === sheet.name))
		?? book.names.find((n) => n.name.toLowerCase() === f.toLowerCase() && (n.scope ?? undefined) === undefined);
	if (name) return cells(name.formula);
	const call = /^([A-Z][A-Z0-9.]*)?\((.*)\)$/is.exec(f);
	// "(A)+(B)" isn't one pair of brackets.
	if (!call || splitTop(f, ")").length !== 2) return null;
	const args = splitTop(call[2]!, ",").map((a) => a.trim());
	if (!call[1]) return args.length === 1 ? cells(args[0]!) : null;
	const values = async (list: (string | undefined)[]): Promise<(CellValue | undefined)[] | null> => {
		const asked = list.filter((a): a is string => !!a);
		const got = asked.length ? await evaluate(asked.map((a) => onSheet(a, sheet.name))) : [];
		return got && list.map((a) => (a ? got[asked.indexOf(a)] : undefined));
	};
	/** Numbers for `list`, cut to whole ones as Excel does, `none` for those left out; null when one isn't a number. */
	const whole = async (list: (string | undefined)[], none: number[]): Promise<number[] | null> => {
		const got = await values(list);
		const out = got?.map((v, i) => (v === undefined || v === null ? none[i]! : typeof v === "number" ? Math.trunc(v) : NaN));
		return out && !out.some(Number.isNaN) ? out : null;
	};
	switch (call[1].toUpperCase()) {
		case "OFFSET": {
			const base = await cells(args[0] ?? "");
			const n = base && await whole([args[1], args[2], args[3], args[4]], [0, 0, base.r2 - base.r1 + 1, base.c2 - base.c1 + 1]);
			if (!base || !n || !n[2] || !n[3]) return null;
			const span = (from: number, size: number): [number, number] => (size > 0 ? [from, from + size - 1] : [from + size + 1, from]);
			const [r1, r2] = span(base.r1 + n[0]!, n[2]), [c1, c2] = span(base.c1 + n[1]!, n[3]);
			return r1 < 1 || c1 < 1 || r2 > MAX_ROW || c2 > MAX_COL ? null : { sheet: base.sheet, r1, c1, r2: Math.min(r2, Math.max(r1, base.sheet.rows)), c2: Math.min(c2, Math.max(c1, base.sheet.cols)) };
		}
		case "INDEX": {
			const base = await cells(args[0] ?? "");
			// One number counts along a single row.
			const along = !!base && args.length === 2 && base.r1 === base.r2;
			const n = base && await whole(along ? [undefined, args[1]] : [args[1], args[2]], [0, 0]);
			if (!base || !n) return null;
			const [r, c] = [n[0]!, n[1]!];
			// Whole columns were cut to the rows in use, so past those there's only an empty cell.
			if (r < 0 || c < 0 || c > base.c2 - base.c1 + 1 || (base.r2 < base.sheet.rows && r > base.r2 - base.r1 + 1)) return null;
			return { sheet: base.sheet, r1: r ? base.r1 + r - 1 : base.r1, r2: r ? base.r1 + r - 1 : base.r2, c1: c ? base.c1 + c - 1 : base.c1, c2: c ? base.c1 + c - 1 : base.c2 };
		}
		case "INDIRECT": {
			const to = args.length === 1 || /^(?:TRUE|1)?$/i.test(args[1]!) ? (await values([args[0]]))?.[0] : undefined;
			return typeof to === "string" && !to.startsWith("#") ? cells(to) : null;
		}
		case "IF": {
			const is = (await values([args[0]]))?.[0];
			return typeof is === "boolean" || typeof is === "number" ? cells(args[is ? 1 : 2] ?? "") : null;
		}
		case "CHOOSE": {
			const n = (await whole([args[0]], [0]))?.[0];
			return n && n > 0 && n < args.length ? cells(args[n]!) : null;
		}
		case "IFERROR":
		case "IFNA": return (await cells(args[0] ?? "")) ?? cells(args[1] ?? "");
		default: return null;
	}
}

/** What a check needs the calculation engine for: a dropdown's choices when a formula works out its cells, and limits that are formulas. */
export interface WorkedCheck { choices?: ListChoice[]; limits?: (number | undefined)[] }

/** Works out what `checkAllows` and `listChoices` can't on their own for the cell at `at`; null when there's nothing to, or it can't be. */
export async function workOutCheck(v: Validation, sheet: Sheet, book: CheckBook, at: { row: number; col: number }, evaluate: Evaluate): Promise<WorkedCheck | null> {
	if (v.type === "list") {
		const f = (v.formula1 ?? "").trim();
		if (/^".*"$/s.test(f) || listChoices(v, sheet, book, at).length) return null;
		const src = await workedCells(checkFormula(v, f, sheet, book, at), sheet, book, evaluate, at.row);
		return src ? { choices: choicesIn(src) } : null;
	}
	if (v.type === "custom") return null;
	const list = [v.formula1, v.formula2];
	// With Ignore blank on, an empty cell as a limit sets none, as in Excel.
	const unset = (f: string) => {
		const src = v.allowBlank ? sourceCells(checkFormula(v, f, sheet, book, at), sheet, book, at.row) : null;
		return !!src && src.r1 === src.r2 && src.c1 === src.c2 && (src.sheet.cells.get(`${indexToCol(src.c1)}${src.r1}`)?.value ?? null) === null;
	};
	const ask = list.filter((f): f is string => f !== undefined && limitValue(v, f, sheet, book, at, new Date()) === undefined && !unset(f));
	if (!ask.length) return null;
	const got = await evaluate(ask.map((f) => onSheet(checkFormula(v, f, sheet, book, at), sheet.name)));
	if (!got) return null;
	return { limits: list.map((f) => { const x = f === undefined || !ask.includes(f) ? undefined : got[ask.indexOf(f)]; return typeof x === "number" ? x : undefined; }) };
}

/** A limit's value for one cell: a number, one cell's value, or TODAY() with days added; undefined when it takes the engine to know. */
function limitValue(v: Validation, f: string | undefined, sheet: Sheet, book: CheckBook, at: { row: number; col: number }, today: Date): number | undefined {
	if (f === undefined) return undefined;
	const moved = checkFormula(v, f, sheet, book, at);
	const day = /^TODAY\(\s*\)\s*(?:([+-])\s*(\d+))?$/i.exec(moved.trim());
	if (day) {
		const now = typedValue(`${today.getFullYear()}-${today.getMonth() + 1}-${today.getDate()}`, { date1904: book.date1904 }).value;
		return typeof now === "number" ? now + Number(day[2] ?? 0) * (day[1] === "-" ? -1 : 1) : undefined;
	}
	let got = simpleOperand(moved, sheet, 0, 0)?.v;
	if (got === undefined) {
		const src = sourceCells(moved, sheet, book, at.row);
		if (src && src.r1 === src.r2 && src.c1 === src.c2) got = src.sheet.cells.get(`${indexToCol(src.c1)}${src.r1}`)?.value;
	}
	return typeof got === "number" ? got : undefined;
}

/**
 * Whether a cell's check lets in what's typed, `input` as Ingot reads typing and `shown` as it was typed or picked;
 * undefined when Ingot can't tell (a formula of its own, a limit it can't work out here). `worked`: what workOutCheck found.
 */
export function checkAllows(v: Validation, sheet: Sheet, book: CheckBook, at: { row: number; col: number }, input: string, shown: string, ctx: TypedContext = {}, worked?: WorkedCheck | null): boolean | undefined {
	const value = typedValue(input, ctx).value;
	if (v.type === "list") {
		const choices = worked?.choices ?? listChoices(v, sheet, book, at);
		if (!choices.length) return undefined;
		const typed = [input, shown].map((s) => s.trim().toLowerCase());
		// The choices are as the cells show them, so what's typed is compared as typed, and as the value it is.
		return choices.some((c) => typed.includes(c.text.toLowerCase()) || (typeof value === "number" && (c.cell ? c.cell.value : typedValue(c.text).value) === value));
	}
	if (!["whole", "decimal", "date", "time", "textLength"].includes(v.type)) return undefined;
	const n = v.type === "textLength" ? String(value ?? "").length : value;
	if (typeof n !== "number" || (v.type === "whole" && !Number.isInteger(n))) return false;
	const today = ctx.today ?? new Date();
	const a = limitValue(v, v.formula1, sheet, book, at, today) ?? worked?.limits?.[0], b = limitValue(v, v.formula2, sheet, book, at, today) ?? worked?.limits?.[1];
	const op = v.operator ?? "between";
	if (a === undefined || ((op === "between" || op === "notBetween") && b === undefined)) return undefined;
	// Times are fractions of a day, saved with their last digit rounded.
	const near = v.type === "date" || v.type === "time" ? 1e-9 : 0;
	const same = (x: number) => Math.abs(n - x) <= near;
	const lo = Math.min(a, b ?? a), hi = Math.max(a, b ?? a);
	switch (op) {
		case "between": return (n >= lo && n <= hi) || same(lo) || same(hi);
		case "notBetween": return (n < lo || n > hi) && !same(lo) && !same(hi);
		case "equal": return same(a);
		case "notEqual": return !same(a);
		case "greaterThan": return n > a && !same(a);
		case "lessThan": return n < a && !same(a);
		case "greaterThanOrEqual": return n > a || same(a);
		case "lessThanOrEqual": return n < a || same(a);
		default: return undefined;
	}
}

/**
 * Whether a check that's a formula of its own lets in what the cell at `at` now holds, `evaluate` working formulas out
 * with it there; undefined when that can't be told. With Ignore blank on, one that reads an empty cell lets anything in,
 * as in Excel.
 */
export async function customAllows(v: Validation, sheet: Sheet, book: CheckBook, at: { row: number; col: number }, evaluate: Evaluate): Promise<boolean | undefined> {
	if (v.type !== "custom" || !v.formula1?.trim()) return undefined;
	const f = checkFormula(v, v.formula1, sheet, book, at);
	if (v.allowBlank) {
		let blank = false;
		mapRefs(f, (t) => {
			const p = parseRefBody(t.body);
			if (p?.r1 !== undefined && p.c1 !== undefined && p.r1 === p.r2 && p.c1 === p.c2) {
				const on = t.sheet === undefined ? sheet : book.sheets.find((s) => s.name.toLowerCase() === t.sheet!.toLowerCase());
				if (on && !(on.name === sheet.name && p.r1 === at.row && p.c1 === at.col)) {
					const c = on.cells.get(`${indexToCol(p.c1)}${p.r1}`);
					blank ||= !c || (c.value === null && !c.formula);
				}
			}
			return t.prefix + t.body;
		});
		if (blank) return undefined;
	}
	const got = (await evaluate([onSheet(f, sheet.name)]))?.[0];
	return typeof got === "boolean" ? got : typeof got === "number" ? got !== 0 : undefined;
}

/** What picking a choice puts in a cell: the text to type when it reads back as the source cell's value (a date then looks like one), else that exact value. */
export function pickedInput(choice: ListChoice, fmt: string | undefined, ctx: TypedContext): { typed: string } | { value: CellValue; error?: boolean } | null {
	const cell = choice.cell;
	if (!cell) return null;
	const typed = editText({ ...cell, formula: undefined }, fmt, { date1904: ctx.date1904 });
	const back = cell.error || cell.value === null ? undefined : typedValue(typed, ctx);
	return back && back.value === cell.value && !typed.trim().startsWith("=") ? { typed } : { value: cell.value, ...(cell.error ? { error: true } : {}) };
}

// ---------- working rules out ----------

/** A rule's formula worked out for one cell, by the calculation engine. */
export interface FormulaJob { key: string; sheet: string; at: string; formula: string }

/** Cells a sheet's rules cover are worked out for at most this many; past it, rules apply only within. */
const MAX_CELLS = 100_000;

/** The cells a block covers, within what the sheet uses. */
function* cellsOf(block: CondBlock, sheet: Sheet): Generator<[number, number]> {
	let n = 0;
	for (const r of block.ranges) {
		for (let row = r.r1; row <= Math.min(r.r2, Math.max(sheet.rows, r.r1)); row++) {
			for (let col = r.c1; col <= Math.min(r.c2, Math.max(sheet.cols, r.c1)); col++) {
				if (++n > MAX_CELLS) return;
				yield [row, col];
			}
		}
	}
}

/** Formula rules are worked out for at most this many cells a sheet; the engine does them all in one go. */
const MAX_JOBS = 20_000;

/** A literal operand ("5", "\"Yes\"", "TRUE", "$B$1") worked out here; undefined when it needs the engine. */
function simpleOperand(formula: string, sheet: Sheet, dRow: number, dCol: number): { v: CellValue } | undefined {
	const f = formula.trim().replace(/^=/, "");
	if (/^[-+]?(?:\d+\.?\d*|\.\d+)(?:E[-+]?\d+)?$/i.test(f)) return { v: Number(f) };
	if (/^"(?:[^"]|"")*"$/.test(f)) return { v: f.slice(1, -1).replace(/""/g, '"') };
	if (/^(TRUE|FALSE)$/i.test(f)) return { v: f.toUpperCase() === "TRUE" };
	const ref = /^\$?[A-Z]{1,3}\$?\d+$/i.exec(f);
	if (ref) {
		const moved = moveFormula(f, dRow, dCol, true).replace(/\$/g, "");
		const cell = sheet.cells.get(moved.toUpperCase());
		return { v: cell?.value ?? null };
	}
	return undefined;
}

/** A rule's formula as written for its cells' top left, moved to cell (row, col). */
function formulaFor(f: string, from: { row: number; col: number }, row: number, col: number): string {
	const at = `${indexToCol(col)}${row}`;
	// ROW() and COLUMN() with nothing in them mean the cell itself, wherever the formula is worked out.
	return moveFormula(f.replace(/^=/, ""), row - from.row, col - from.col, true).replace(/\b(ROW|COLUMN)\(\s*\)/gi, `$1(${at})`);
}

/** Every reference in a formula made to point at `sheet`, so it can be worked out on another one. */
export function onSheet(formula: string, sheet: string): string {
	const q = `'${sheet.replace(/'/g, "''")}'!`;
	return mapRefs(formula, (t) => (t.sheet === undefined && parseRefBody(t.body) ? q + t.body : t.prefix + t.body));
}

/** A rule about a cell's text that doesn't say which text: it's in another cell, which only its formula names. */
const byFormula = (rule: CondRule): boolean => rule.text === undefined && !!rule.formulas[0] && /^(?:containsText|notContainsText|beginsWith|endsWith)$/.test(rule.type);

/** The formulas a sheet's rules need the engine for, one per cell. */
export function formulaJobs(sheet: Sheet, book: Book = { sheets: [sheet], names: [] }): FormulaJob[] {
	const jobs: FormulaJob[] = [];
	const moves = book.names.some((n) => relative(n.formula));
	const put = (f: string, at: { row: number; col: number }) => (moves ? placeNames(f, sheet, book, at) : f);
	(sheet.conditions ?? []).forEach((block, b) => {
		const from = originOf(block.ranges);
		block.rules.forEach((rule, i) => {
			// The ends and stops of a scale: one answer for all its cells.
			(rule.scale ?? rule.bar ?? rule.icons)?.cfvo.forEach((c, k) => {
				if (c.val === undefined || Number.isFinite(Number(c.val)) || simpleOperand(c.val, sheet, 0, 0)) return;
				jobs.push({ key: `${b}.${i}.stop${k}`, sheet: sheet.name, at: `${indexToCol(from.col)}${from.row}`, formula: put(c.val.replace(/^=/, ""), from) });
			});
			const needs = rule.type === "expression" ? [0] : rule.type === "cellIs" ? rule.formulas.map((_, k) => k) : byFormula(rule) ? [0] : [];
			for (const k of needs) {
				const f = rule.formulas[k];
				if (f === undefined) continue;
				for (const [row, col] of cellsOf(block, sheet)) {
					if (rule.type === "cellIs" && simpleOperand(f, sheet, row - from.row, col - from.col)) break;
					if (jobs.length >= MAX_JOBS) return;
					jobs.push({ key: `${b}.${i}.${k}@${indexToCol(col)}${row}`, sheet: sheet.name, at: `${indexToCol(col)}${row}`, formula: put(formulaFor(f, from, row, col), { row, col }) });
				}
			}
		});
	});
	return jobs;
}

const num = (v: CellValue | undefined): number | undefined => (typeof v === "number" ? v : undefined);

function compare(a: CellValue, b: CellValue): number {
	// Excel: numbers before text before logicals; text ignores case. An empty cell counts as 0 or "".
	const rank = (v: CellValue) => (typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
	if (a === null) a = typeof b === "string" ? "" : 0;
	if (b === null) b = typeof a === "string" ? "" : 0;
	if (rank(a) !== rank(b)) return rank(a) - rank(b);
	if (typeof a === "string") return a.toLowerCase().localeCompare((b as string).toLowerCase());
	return Number(a) - Number(b);
}

function truthy(v: CellValue | undefined): boolean {
	return v === true || (typeof v === "number" && v !== 0);
}

function percentile(sorted: number[], p: number): number {
	if (!sorted.length) return 0;
	const at = (sorted.length - 1) * Math.min(1, Math.max(0, p));
	const lo = Math.floor(at), hi = Math.ceil(at);
	return sorted[lo]! + (sorted[hi]! - sorted[lo]!) * (at - lo);
}

/** A threshold's value among `sorted` numbers. */
function threshold(c: Cfvo, sorted: number[], sheet: Sheet, worked?: CellValue): number | undefined {
	const min = sorted[0] ?? 0, max = sorted[sorted.length - 1] ?? 0;
	const val = c.val !== undefined ? simpleOperand(c.val, sheet, 0, 0)?.v ?? worked : undefined;
	const n = typeof val === "number" ? val : Number(c.val);
	switch (c.type) {
		case "min": case "autoMin": return min;
		case "max": case "autoMax": return max;
		case "percent": return Number.isFinite(n) ? min + ((max - min) * n) / 100 : undefined;
		case "percentile": return Number.isFinite(n) ? percentile(sorted, n / 100) : undefined;
		default: return Number.isFinite(n) ? n : undefined;
	}
}

function mixColor(a: string, b: string, t: number): string {
	const p = (s: string, i: number) => parseInt(s.slice(1 + i * 2, 3 + i * 2), 16);
	return `#${[0, 1, 2].map((i) => Math.round(p(a, i) + (p(b, i) - p(a, i)) * t).toString(16).padStart(2, "0")).join("")}`;
}

const RED = "#e5484d", YELLOW = "#f5b800", GREEN = "#30a46c", GRAY = "#8b8d98", BLACK = "#3a3a3a", GOLD = "#f0b400", BLUE = "#3e7bd6";

/** An icon set's icons, lowest first. */
export function iconsOf(set: string): { glyph: string; color: string }[] {
	const n = Number(set[0]) || 3;
	const gray = /Gray/.test(set);
	const tone = (cs: string[]) => cs.map((c) => (gray ? GRAY : c));
	if (/Arrows/.test(set)) {
		const g = n === 3 ? ["↓", "→", "↑"] : n === 4 ? ["↓", "↘", "↗", "↑"] : ["↓", "↘", "→", "↗", "↑"];
		const c = tone(n === 3 ? [RED, YELLOW, GREEN] : n === 4 ? [RED, YELLOW, YELLOW, GREEN] : [RED, YELLOW, YELLOW, YELLOW, GREEN]);
		return g.map((glyph, i) => ({ glyph, color: c[i]! }));
	}
	if (/Triangles/.test(set)) return [{ glyph: "▼", color: RED }, { glyph: "▬", color: YELLOW }, { glyph: "▲", color: GREEN }];
	if (/Symbols/.test(set)) return [{ glyph: "✖", color: RED }, { glyph: "!", color: YELLOW }, { glyph: "✔", color: GREEN }];
	if (/Flags/.test(set)) return [{ glyph: "⚑", color: RED }, { glyph: "⚑", color: YELLOW }, { glyph: "⚑", color: GREEN }];
	if (/Stars/.test(set)) return [{ glyph: "☆", color: GOLD }, { glyph: "✬", color: GOLD }, { glyph: "★", color: GOLD }];
	if (/Rating/.test(set)) return ["▁", "▃", "▅", "▇", "█"].slice(5 - n).map((glyph) => ({ glyph, color: BLUE }));
	if (/Quarters/.test(set)) return ["○", "◔", "◑", "◕", "●"].map((glyph) => ({ glyph, color: BLACK }));
	if (/Boxes/.test(set)) return ["□", "▖", "▚", "▙", "■"].map((glyph) => ({ glyph, color: BLUE }));
	if (set === "4RedToBlack") return [BLACK, GRAY, "#e8a0a0", RED].map((color) => ({ glyph: "●", color }));
	if (set === "4TrafficLights") return [BLACK, RED, YELLOW, GREEN].map((color) => ({ glyph: "●", color }));
	return [RED, YELLOW, GREEN].map((color) => ({ glyph: "●", color }));
}

/** Days since 1900 (or 1904) for a date, as Excel counts them. */
function serialOf(d: Date, date1904: boolean): number {
	const utc = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate());
	return Math.round(utc / 86400000) + (date1904 ? 24107 : 25569);
}

function inPeriod(v: number, period: string, date1904: boolean, now = new Date()): boolean {
	const day = Math.floor(v), today = serialOf(now, date1904);
	const startOfWeek = today - now.getDay();
	const month = (offset: number) => {
		const a = new Date(now.getFullYear(), now.getMonth() + offset, 1), b = new Date(now.getFullYear(), now.getMonth() + offset + 1, 1);
		return day >= serialOf(a, date1904) && day < serialOf(b, date1904);
	};
	switch (period) {
		case "today": return day === today;
		case "yesterday": return day === today - 1;
		case "tomorrow": return day === today + 1;
		case "last7Days": return day > today - 7 && day <= today;
		case "thisWeek": return day >= startOfWeek && day < startOfWeek + 7;
		case "lastWeek": return day >= startOfWeek - 7 && day < startOfWeek;
		case "nextWeek": return day >= startOfWeek + 7 && day < startOfWeek + 14;
		case "thisMonth": return month(0);
		case "lastMonth": return month(-1);
		case "nextMonth": return month(1);
		default: return false;
	}
}

/**
 * What each cell of a sheet looks like under its conditional formatting. `values` holds what the engine worked out for
 * the formula rules (by FormulaJob key); a rule whose formulas aren't there yet is left out.
 */
export function conditionalLooks(sheet: Sheet, dxfs: Partial<CellStyle>[], date1904: boolean, values?: Map<string, CellValue>): Map<string, CondLook> {
	const looks = new Map<string, CondLook>();
	const blocks = sheet.conditions ?? [];
	if (!blocks.length) return looks;
	const all: { block: CondBlock; b: number; rule: CondRule; i: number }[] = [];
	blocks.forEach((block, b) => block.rules.forEach((rule, i) => all.push({ block, b, rule, i })));
	all.sort((x, y) => x.rule.priority - y.rule.priority);
	const stopped = new Set<string>();
	const valueAt = (row: number, col: number) => sheet.cells.get(`${indexToCol(col)}${row}`);

	for (const { block, b, rule, i } of all) {
		const cells = [...cellsOf(block, sheet)];
		const from = originOf(block.ranges);
		const stopAt = (k: number) => values?.get(`${b}.${i}.stop${k}`);
		// What rules over the whole range need: its numbers in order, and how often each value comes up.
		let sorted: number[] | undefined;
		const numbers = () => (sorted ??= cells.map(([r, c]) => num(valueAt(r, c)?.value)).filter((n): n is number => n !== undefined).sort((a, z) => a - z));
		let counts: Map<string, number> | undefined;
		const keyOf = (v: CellValue) => (typeof v === "string" ? `s${v.toLowerCase()}` : `${typeof v}${String(v)}`);
		const countOf = (v: CellValue) => {
			if (!counts) {
				counts = new Map();
				for (const [r, c] of cells) {
					const x = valueAt(r, c)?.value;
					if (x !== null && x !== undefined && x !== "") counts.set(keyOf(x), (counts.get(keyOf(x)) ?? 0) + 1);
				}
			}
			return counts.get(keyOf(v)) ?? 0;
		};
		let stats: { avg: number; sd: number } | undefined;
		const statsOf = () => {
			if (stats) return stats;
			const ns = numbers();
			const avg = ns.reduce((a, z) => a + z, 0) / (ns.length || 1);
			const sd = Math.sqrt(ns.reduce((a, z) => a + (z - avg) ** 2, 0) / Math.max(1, ns.length - 1));
			return (stats = { avg, sd });
		};

		for (const [row, col] of cells) {
			const ref = `${indexToCol(col)}${row}`;
			if (stopped.has(ref)) continue;
			const cell = valueAt(row, col);
			const v = cell?.value ?? null;
			const job = (k: number) => values?.get(`${b}.${i}.${k}@${ref}`);
			const operand = (k: number): CellValue | undefined => {
				const f = rule.formulas[k];
				if (f === undefined) return undefined;
				const simple = simpleOperand(f, sheet, row - from.row, col - from.col);
				return simple ? simple.v : job(k);
			};
			let hit = false;
			const look: CondLook = {};
			switch (rule.type) {
				case "cellIs": {
					const a = operand(0), z = operand(1);
					if (a === undefined || cell?.error) break;
					const c = compare(v, a);
					switch (rule.operator) {
						case "equal": hit = c === 0; break;
						case "notEqual": hit = c !== 0; break;
						case "greaterThan": hit = c > 0; break;
						case "greaterThanOrEqual": hit = c >= 0; break;
						case "lessThan": hit = c < 0; break;
						case "lessThanOrEqual": hit = c <= 0; break;
						case "between": case "notBetween": {
							if (z === undefined) break;
							const [lo, hi] = compare(a, z) <= 0 ? [a, z] : [z, a];
							const inside = compare(v, lo) >= 0 && compare(v, hi) <= 0;
							hit = rule.operator === "between" ? inside : !inside;
						}
					}
					break;
				}
				case "expression": hit = truthy(job(0)); break;
				case "containsText": case "notContainsText": case "beginsWith": case "endsWith": {
					if (byFormula(rule)) {
						hit = truthy(job(0));
						break;
					}
					const t = (rule.text ?? "").toLowerCase(), s = (cell?.text ?? "").toLowerCase();
					hit = rule.type === "containsText" ? s.includes(t) : rule.type === "notContainsText" ? !s.includes(t) : rule.type === "beginsWith" ? s.startsWith(t) : s.endsWith(t);
					break;
				}
				case "containsBlanks": hit = v === null || (typeof v === "string" && v.trim() === ""); break;
				case "notContainsBlanks": hit = !(v === null || (typeof v === "string" && v.trim() === "")); break;
				case "containsErrors": hit = !!cell?.error; break;
				case "notContainsErrors": hit = !cell?.error; break;
				case "duplicateValues": hit = v !== null && v !== "" && countOf(v) > 1; break;
				case "uniqueValues": hit = v !== null && v !== "" && countOf(v) === 1; break;
				case "top10": {
					if (typeof v !== "number") break;
					const ns = numbers();
					const n = Math.max(1, rule.percent ? Math.floor((ns.length * (rule.rank ?? 10)) / 100) : (rule.rank ?? 10));
					hit = rule.bottom ? v <= (ns[Math.min(n, ns.length) - 1] ?? -Infinity) : v >= (ns[Math.max(0, ns.length - n)] ?? Infinity);
					break;
				}
				case "aboveAverage": {
					if (typeof v !== "number") break;
					const { avg, sd } = statsOf();
					const above = rule.aboveAverage !== false, edge = avg + (above ? 1 : -1) * (rule.stdDev ?? 0) * sd;
					hit = above ? (rule.equalAverage ? v >= edge : v > edge) : (rule.equalAverage ? v <= edge : v < edge);
					break;
				}
				case "timePeriod": hit = typeof v === "number" && inPeriod(v, rule.timePeriod ?? "", date1904); break;
				case "colorScale": {
					const s = rule.scale;
					if (typeof v !== "number" || !s || s.colors.length < 2) break;
					const ns = numbers();
					const t = s.cfvo.map((c, k) => threshold(c, ns, sheet, stopAt(k)));
					if (t.some((x) => x === undefined)) break;
					const th = t as number[];
					let fill: string;
					if (th.length >= 3 && s.colors.length >= 3) {
						fill = v <= th[1]! ? mixColor(s.colors[0]!, s.colors[1]!, th[1] === th[0] ? 1 : Math.max(0, (v - th[0]!) / (th[1]! - th[0]!))) : mixColor(s.colors[1]!, s.colors[2]!, th[2] === th[1] ? 1 : Math.min(1, (v - th[1]!) / (th[2]! - th[1]!)));
					} else fill = mixColor(s.colors[0]!, s.colors[1]!, th[1] === th[0] ? 1 : Math.min(1, Math.max(0, (v - th[0]!) / (th[1]! - th[0]!))));
					look.fill = fill;
					hit = true;
					break;
				}
				case "dataBar": {
					const d = rule.bar;
					if (typeof v !== "number" || !d) break;
					const ns = numbers();
					const lo = threshold(d.cfvo[0] ?? { type: "min", gte: true }, ns, sheet, stopAt(0)) ?? 0, hi = threshold(d.cfvo[1] ?? { type: "max", gte: true }, ns, sheet, stopAt(1)) ?? 0;
					const t = hi === lo ? 1 : Math.min(1, Math.max(0, (v - lo) / (hi - lo)));
					// Excel 2007's bars run from a tenth of the cell to nine tenths.
					look.bar = { to: 0.1 + 0.8 * t, color: d.color };
					if (!d.showValue) look.hideValue = true;
					hit = true;
					break;
				}
				case "iconSet": {
					const s = rule.icons;
					if (typeof v !== "number" || !s) break;
					const icons = iconsOf(s.set);
					const ns = numbers();
					let level = 0;
					s.cfvo.forEach((c, k) => {
						if (!k) return;
						const t = threshold(c, ns, sheet, stopAt(k));
						if (t !== undefined && (c.gte ? v >= t : v > t)) level = k;
					});
					const id = Math.min(s.reverse ? icons.length - 1 - level : level, icons.length - 1);
					const one = s.custom?.[level];
					const of = one ? iconsOf(one.set)[one.id] : icons[id];
					if (one?.set !== "NoIcons" && of) look.icon = { ...of, set: one?.set ?? s.set, id: one?.id ?? id };
					if (!s.showValue) look.hideValue = true;
					hit = true;
					break;
				}
			}
			if (!hit) continue;
			const d = rule.look ?? (rule.dxf !== undefined ? dxfs[rule.dxf] : undefined);
			if (d) Object.assign(look, d);
			// A rule earlier in the order (lower priority number) keeps what it set.
			const have = looks.get(ref) ?? {};
			for (const [k, x] of Object.entries(look)) if (x !== undefined && (have as Record<string, unknown>)[k] === undefined) (have as Record<string, unknown>)[k] = x;
			looks.set(ref, have);
			if (rule.stopIfTrue) stopped.add(ref);
		}
	}
	return looks;
}
