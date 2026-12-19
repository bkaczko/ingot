// Filters as Excel's Data › Filter and a table's header buttons have them: reading which values each column shows,
// working out which rows that hides, and saving a change. Ingot changes the plain "show these values" kind of filter;
// a column filtered some other way (by condition, colour, top 10, or date groups) is kept as it is.
import { indexToCol, newElement, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { Cell, Sheet } from "./xlsx";
import { insertInOrder } from "./xlsx-write";
import { openPackage, setHidden } from "./styles";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;
export interface Rect { r1: number; c1: number; r2: number; c2: number }

/** Excel's comparisons in a custom filter. Text compared for equality takes * and ? wildcards. */
export type FilterOp = "equal" | "notEqual" | "greaterThan" | "greaterThanOrEqual" | "lessThan" | "lessThanOrEqual";
export interface FilterCondition { op: FilterOp; val: string }
/** A date group ticked in the list: a year, or a month of one, a day, down to the second. */
export interface DateGroupItem { grouping: "year" | "month" | "day" | "hour" | "minute" | "second"; year: number; month?: number; day?: number; hour?: number; minute?: number; second?: number }

/**
 * One column's filter, as Excel saves it: the values it shows (as displayed, any case) with whether empty cells show
 * and any date groups; one or two conditions; the top or bottom items or percent; above or below average; or another
 * kind (by colour, icon, or a date period like "this month"), which Ingot keeps but can't work out.
 */
export type ColumnFilter =
	| { values: string[]; blank: boolean; dates?: DateGroupItem[] }
	| { custom: FilterCondition[]; and: boolean }
	| { top10: { top: boolean; percent: boolean; val: number } }
	| { dynamic: "aboveAverage" | "belowAverage" }
	| { other: true };

export interface AutoFilter {
	/** The range, headings included. */
	range: Rect;
	/** The table it belongs to, or none for the sheet's own (Data › Filter). */
	table?: string;
	/** By the sheet's column number. */
	columns: Map<number, ColumnFilter>;
}

export class FilterError extends Error {}

const SHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
	"protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
	"conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
	"colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
	"drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];

function rectOf(ref: string): Rect | null {
	const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(ref.trim());
	if (!m) return null;
	const col = (s: string) => [...s.toUpperCase()].reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0);
	const a = { r: +m[2]!, c: col(m[1]!) }, b = m[3] ? { r: +m[4]!, c: col(m[3]) } : a;
	return { r1: Math.min(a.r, b.r), c1: Math.min(a.c, b.c), r2: Math.max(a.r, b.r), c2: Math.max(a.c, b.c) };
}
/** An attribute's value as written in XML: entities and character references decoded. */
const attrText = (s: string) => unescapeText(s.replace(/&(?:(lt|gt|quot|apos|amp)|#(\d+)|#x([0-9a-f]+));/gi, (_m, e: string | undefined, d: string | undefined, h: string | undefined) =>
	e ? ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&" } as Record<string, string>)[e.toLowerCase()]! : String.fromCodePoint(d ? Number(d) : parseInt(h!, 16))));
const refOf = (r: Rect) => `${indexToCol(r.c1)}${r.r1}:${indexToCol(r.c2)}${r.r2}`;

/** An autoFilter element's XML (from a sheet or a table part) as an AutoFilter; null without a usable range. */
export function readAutoFilter(xml: string, table?: string, tableRef?: string): AutoFilter | null {
	const open = /<(?:\w+:)?autoFilter\b([^>]*)>/.exec(xml);
	if (!open) return null;
	const range = rectOf(/\bref\s*=\s*["']([^"']+)["']/.exec(open[1]!)?.[1] ?? tableRef ?? "");
	if (!range) return null;
	const body = open[0].endsWith("/>") ? "" : xml.slice(open.index + open[0].length, xml.search(/<\/(?:\w+:)?autoFilter>/));
	const columns = new Map<number, ColumnFilter>();
	for (const m of body.matchAll(/<(?:\w+:)?filterColumn\b([^>]*?)(\/>|>([\s\S]*?)<\/(?:\w+:)?filterColumn>)/g)) {
		const id = Number(/\bcolId\s*=\s*["'](\d+)["']/.exec(m[1]!)?.[1]);
		const inner = m[3] ?? "";
		if (!Number.isFinite(id) || !inner.trim()) continue;
		columns.set(range.c1 + id, readColumn(inner));
	}
	return { range, table, columns };
}

const attrOf = (attrs: string, name: string) => {
	const m = new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(attrs);
	return m ? attrText(m[1] ?? m[2] ?? "") : null;
};
const isOn = (v: string | null) => v === "1" || v === "true";
const OPS: FilterOp[] = ["equal", "notEqual", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual"];
const GROUPS = ["year", "month", "day", "hour", "minute", "second"] as const;

/** A filterColumn's insides as one of the kinds Ingot works out, or "other". */
function readColumn(inner: string): ColumnFilter {
	const filters = /<(?:\w+:)?filters\b([^>]*?)(\/>|>([\s\S]*?)<\/(?:\w+:)?filters>)/.exec(inner);
	if (filters) {
		if (/\bcalendarType\s*=/.test(filters[1]!) && !/calendarType\s*=\s*["']gregorian["']/i.test(filters[1]!)) return { other: true };
		const body = filters[3] ?? "";
		const dates: DateGroupItem[] = [];
		for (const d of body.matchAll(/<(?:\w+:)?dateGroupItem\b([^>]*?)\/?>/g)) {
			const grouping = attrOf(d[1]!, "dateTimeGrouping") as DateGroupItem["grouping"] | null;
			const year = Number(attrOf(d[1]!, "year"));
			if (!grouping || !GROUPS.includes(grouping) || !Number.isFinite(year)) return { other: true };
			const item: DateGroupItem = { grouping, year };
			for (const k of ["month", "day", "hour", "minute", "second"] as const) {
				const v = attrOf(d[1]!, k);
				if (v !== null) item[k] = Number(v);
			}
			dates.push(item);
		}
		return {
			values: [...body.matchAll(/<(?:\w+:)?filter\b[^>]*?\bval\s*=\s*"([^"]*)"/g)].map((v) => attrText(v[1]!)),
			blank: isOn(attrOf(filters[1]!, "blank")),
			...(dates.length ? { dates } : {}),
		};
	}
	const custom = /<(?:\w+:)?customFilters\b([^>]*?)(\/>|>([\s\S]*?)<\/(?:\w+:)?customFilters>)/.exec(inner);
	if (custom) {
		const rules = [...(custom[3] ?? "").matchAll(/<(?:\w+:)?customFilter\b([^>]*?)\/?>/g)].map((m) => ({ op: (attrOf(m[1]!, "operator") ?? "equal") as FilterOp, val: attrOf(m[1]!, "val") ?? "" }));
		if (!rules.length || rules.length > 2 || rules.some((r) => !OPS.includes(r.op))) return { other: true };
		return { custom: rules, and: isOn(attrOf(custom[1]!, "and")) };
	}
	const top = /<(?:\w+:)?top10\b([^>]*?)\/?>/.exec(inner);
	if (top) {
		const val = Number(attrOf(top[1]!, "val"));
		if (!(val > 0)) return { other: true };
		return { top10: { top: attrOf(top[1]!, "top") !== "0" && attrOf(top[1]!, "top") !== "false", percent: isOn(attrOf(top[1]!, "percent")), val } };
	}
	const dyn = /<(?:\w+:)?dynamicFilter\b([^>]*?)\/?>/.exec(inner);
	const type = dyn ? attrOf(dyn[1]!, "type") : null;
	if (type === "aboveAverage" || type === "belowAverage") return { dynamic: type };
	return { other: true };
}

/** Excel's wildcards (* ? and ~ before either) as a whole-text pattern, ignoring case. */
function wildcard(val: string): RegExp {
	let body = "";
	for (let i = 0; i < val.length; i++) {
		const ch = val[i]!;
		if (ch === "~" && i + 1 < val.length && "*?~".includes(val[i + 1]!)) body += `\\${val[++i]!}`;
		else if (ch === "*") body += "[\\s\\S]*";
		else if (ch === "?") body += "[\\s\\S]";
		else body += ch.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");
	}
	return new RegExp(`^${body}$`, "i");
}

/** Whether a cell passes one condition, as Excel compares: numbers as numbers, text ignoring case, = with wildcards. */
export function meets(cell: { value: unknown; text: string } | undefined, c: FilterCondition): boolean {
	const text = (cell?.text ?? "").trim();
	const num = typeof cell?.value === "number" ? cell.value : null;
	const want = c.val.trim() === "" ? null : Number(c.val);
	if (c.op === "equal" || c.op === "notEqual") {
		let same: boolean;
		const wild = /(^|[^~])[*?]/.test(c.val);
		if (c.val === "" || c.val === " ") same = text === "";
		else if (num !== null && wild) same = false; // wildcards match text only, as in Excel
		else if (num !== null && want !== null && Number.isFinite(want)) same = num === want || text.toLowerCase() === c.val.toLowerCase();
		else same = wildcard(c.val).test(text);
		return c.op === "equal" ? same : !same;
	}
	if (!text) return false;
	let d: number;
	if (want !== null && Number.isFinite(want)) {
		if (num === null) return false; // numbers compared only with numbers
		d = num - want;
	} else {
		if (num !== null) return false;
		d = text.localeCompare(c.val, undefined, { sensitivity: "base" });
	}
	return c.op === "greaterThan" ? d > 0 : c.op === "greaterThanOrEqual" ? d >= 0 : c.op === "lessThan" ? d < 0 : d <= 0;
}

/** A serial date's parts, from Excel's 1900 count (with its 29 February 1900) or the 1904 one. */
function dateParts(serial: number, date1904: boolean): number[] {
	if (!date1904 && Math.floor(serial) === 60) {
		const t = Math.round((serial - 60) * 86400);
		return [1900, 2, 29, Math.floor(t / 3600), Math.floor(t / 60) % 60, t % 60];
	}
	const days = date1904 ? serial + 1462 : serial < 60 ? serial + 1 : serial;
	const ms = Math.round((days - 25569) * 86400000);
	const d = new Date(ms);
	return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds()];
}

/** Whether a date falls in a ticked date group: the same year, and so on down to its grouping. */
function inGroup(parts: number[], g: DateGroupItem): boolean {
	const want = [g.year, g.month, g.day, g.hour, g.minute, g.second];
	const depth = GROUPS.indexOf(g.grouping);
	for (let i = 0; i <= depth; i++) if (want[i] !== undefined && want[i] !== parts[i]) return false;
	return true;
}

/** What a cell shows, as a filter compares it. */
const shown = (sheet: Sheet, row: number, col: number) => (sheet.cells.get(`${indexToCol(col)}${row}`)?.text ?? "").trim();

/** The values a column's dropdown lists, in order, and whether it has empty cells. */
export function columnValues(sheet: Sheet, f: AutoFilter, col: number): { values: string[]; blank: boolean } {
	const seen = new Map<string, { text: string; value: unknown }>();
	let blank = false;
	for (let row = f.range.r1 + 1; row <= f.range.r2; row++) {
		const text = shown(sheet, row, col);
		if (!text) { blank = true; continue; }
		if (!seen.has(text.toLowerCase())) seen.set(text.toLowerCase(), { text, value: sheet.cells.get(`${indexToCol(col)}${row}`)?.value });
	}
	const values = [...seen.values()].sort((a, b) => {
		const na = typeof a.value === "number", nb = typeof b.value === "number";
		if (na && nb) return (a.value as number) - (b.value as number);
		if (na !== nb) return na ? -1 : 1;
		return a.text.localeCompare(b.text, undefined, { sensitivity: "base" });
	}).map((v) => v.text);
	return { values, blank };
}

/** The rows (under the headings) that the filter's columns hide. Throws when a column is filtered some other way. */
export function hiddenBy(sheet: Sheet, f: AutoFilter, date1904 = false, isDate: (c: Cell) => boolean = () => true): { hide: number[]; show: number[] } {
	const rows = Array.from({ length: Math.max(0, f.range.r2 - f.range.r1) }, (_, i) => f.range.r1 + 1 + i);
	const cell = (row: number, col: number) => sheet.cells.get(`${indexToCol(col)}${row}`);
	const tests = [...f.columns].map(([col, cf]): ((row: number) => boolean) => {
		if ("other" in cf) throw new FilterError("Another column here is filtered by colour, icon or a date period, which Ingot can't work out. Change this filter in Excel.");
		if ("values" in cf) {
			const keep = new Set(cf.values.map((v) => v.toLowerCase()));
			return (row) => {
				const text = shown(sheet, row, col);
				if (!text) return cf.blank;
				if (keep.has(text.toLowerCase())) return true;
				const c = cell(row, col);
				const v = c?.value;
				return !!cf.dates?.length && typeof v === "number" && isDate(c!) && cf.dates.some((g) => inGroup(dateParts(v, date1904), g));
			};
		}
		if ("custom" in cf) return (row) => (cf.and ? cf.custom.every((c) => meets(cell(row, col), c)) : cf.custom.some((c) => meets(cell(row, col), c)));
		// Top 10 and average go by the column's numbers, all of them, as in Excel.
		const nums = rows.map((r) => cell(r, col)).filter((c) => typeof c?.value === "number" && !c.error).map((c) => c!.value as number);
		if ("dynamic" in cf) {
			const avg = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0;
			return (row) => {
				const v = cell(row, col)?.value;
				return typeof v === "number" && (cf.dynamic === "aboveAverage" ? v > avg : v < avg);
			};
		}
		const { top, percent, val } = cf.top10;
		const sorted = [...nums].sort((a, b) => (top ? b - a : a - b));
		const n = Math.max(1, percent ? Math.floor((sorted.length * val) / 100) : Math.floor(val));
		const edge = sorted[Math.min(n, sorted.length) - 1];
		return (row) => {
			const v = cell(row, col)?.value;
			return typeof v === "number" && edge !== undefined && (top ? v >= edge : v <= edge);
		};
	});
	const hide: number[] = [], show: number[] = [];
	for (const row of rows) (tests.every((t) => t(row)) ? show : hide).push(row);
	return { hide, show };
}

/** The value a top 10 or average filter turns on, which Excel saves with it. */
function threshold(sheet: Sheet, f: AutoFilter, col: number, cf: ColumnFilter): number | null {
	const nums: number[] = [];
	for (let row = f.range.r1 + 1; row <= f.range.r2; row++) {
		const v = sheet.cells.get(`${indexToCol(col)}${row}`)?.value;
		if (typeof v === "number") nums.push(v);
	}
	if (!nums.length) return null;
	if ("dynamic" in cf) return nums.reduce((a, b) => a + b, 0) / nums.length;
	if (!("top10" in cf)) return null;
	const { top, percent, val } = cf.top10;
	const sorted = nums.sort((a, b) => (top ? b - a : a - b));
	return sorted[Math.min(Math.max(1, percent ? Math.floor((sorted.length * val) / 100) : Math.floor(val)), sorted.length) - 1] ?? null;
}

/**
 * Saves a filter: `columns` replaces its filter columns (empty: nothing filtered), and the rows are hidden or shown to
 * match. `add` gives the sheet a filter over `range` first; `remove` takes the sheet's filter away, showing its rows.
 */
export async function saveFilter(data: Uint8Array, sheet: Sheet, f: AutoFilter, how: { columns?: Map<number, ColumnFilter>; add?: boolean; remove?: boolean }, parseXml: ParseXml, serialize: SerializeXml, date1904 = false, isDate?: (c: Cell) => boolean): Promise<Uint8Array> {
	const columns = how.remove ? new Map<number, ColumnFilter>() : how.columns ?? f.columns;
	// Works out the rows first: a column filtered another way stops it here.
	const rows = how.remove
		? { hide: [] as number[], show: Array.from({ length: f.range.r2 - f.range.r1 }, (_, i) => f.range.r1 + 1 + i) }
		: hiddenBy(sheet, { ...f, columns }, date1904, isDate);
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheet.name);
	// The part holding the filter: the sheet's own, or its table's.
	let part = sheetZip;
	if (f.table) {
		const rels = await pkg.read(relsPath(sheetZip));
		const targets = rels ? Array.from(parseXml(rels).getElementsByTagNameNS("*", "Relationship")).filter((r) => (r.getAttribute("Type") ?? "").endsWith("/table")).map((r) => resolveTarget(sheetZip, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"))) : [];
		let hit: string | undefined;
		for (const t of targets) {
			const xml = await pkg.read(t);
			const name = xml ? /<(?:\w+:)?table\b[^>]*\b(?:displayName|name)\s*=\s*"([^"]*)"/.exec(xml)?.[1] : undefined;
			if (name && attrText(name).toLowerCase() === f.table.toLowerCase()) hit = pkg.find(t);
		}
		if (!hit) throw new FilterError(`Can't find table ${f.table}.`);
		part = hit;
	}
	const doc = parseXml((await pkg.zip.file(part)!.async("string")).replace(/^\uFEFF/, ""));
	const root = doc.documentElement;
	const kids = (el: Element, name: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);
	let af = kids(root, "autoFilter")[0];
	if (how.remove) {
		if (af) root.removeChild(af);
	} else {
		if (!af) {
			af = newElement(doc, "autoFilter");
			af.setAttribute("ref", refOf(f.range));
			if (f.table) {
				const after = kids(root, "tableColumns")[0] ?? null;
				root.insertBefore(af, after);
			} else insertInOrder(root, af, SHEET_ORDER);
		}
		for (const el of kids(af, "filterColumn")) af.removeChild(el);
		const first = af.firstChild;
		for (const [col, cf] of [...columns].sort((a, b) => a[0] - b[0])) {
			const fc = newElement(doc, "filterColumn");
			fc.setAttribute("colId", String(col - f.range.c1));
			if ("other" in cf) continue; // refused above
			const add = (parent: Element, name: string, attrs: Record<string, string>) => {
				const el = newElement(doc, name);
				for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
				parent.appendChild(el);
				return el;
			};
			if ("values" in cf) {
				const fs = add(fc, "filters", cf.blank ? { blank: "1" } : {});
				for (const v of cf.values) add(fs, "filter", { val: v });
				for (const g of cf.dates ?? []) {
					const attrs: Record<string, string> = { year: String(g.year) };
					for (const k of ["month", "day", "hour", "minute", "second"] as const) if (g[k] !== undefined) attrs[k] = String(g[k]);
					add(fs, "dateGroupItem", { ...attrs, dateTimeGrouping: g.grouping });
				}
			} else if ("custom" in cf) {
				const cs = add(fc, "customFilters", cf.and && cf.custom.length > 1 ? { and: "1" } : {});
				for (const c of cf.custom) add(cs, "customFilter", { ...(c.op === "equal" ? {} : { operator: c.op }), val: c.val });
			} else {
				const at = threshold(sheet, f, col, cf);
				if ("top10" in cf) add(fc, "top10", { ...(cf.top10.top ? {} : { top: "0" }), ...(cf.top10.percent ? { percent: "1" } : {}), val: String(cf.top10.val), ...(at !== null ? { filterVal: String(at) } : {}) });
				else add(fc, "dynamicFilter", { type: cf.dynamic, ...(at !== null ? { val: String(at) } : {}) });
			}
			af.insertBefore(fc, first);
		}
	}
	pkg.zip.file(part, serialize(doc));
	if (!f.table) await filterName(pkg, sheet.name, how.remove ? null : f.range, parseXml, serialize);
	let bytes = await pkg.zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
	if (rows.hide.length) bytes = await setHidden(bytes, sheet.name, "row", rows.hide, true, parseXml, serialize);
	const back = rows.show.filter((r) => sheet.hiddenRows?.has(r));
	if (back.length) bytes = await setHidden(bytes, sheet.name, "row", back, false, parseXml, serialize);
	return bytes;
}

/** Excel's hidden name for a sheet's filter range (_xlnm._FilterDatabase), set to `range`, or taken away. */
async function filterName(pkg: Awaited<ReturnType<typeof openPackage>>, sheetName: string, range: Rect | null, parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const xml = await pkg.read(pkg.wbPath);
	if (!xml) return;
	const doc = parseXml(xml);
	const sheets = Array.from(doc.getElementsByTagNameNS("*", "sheet"));
	const index = sheets.findIndex((s) => (s.getAttribute("name") ?? "").toLowerCase() === sheetName.toLowerCase());
	if (index < 0) return;
	const root = doc.documentElement;
	let names = Array.from(root.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "definedNames");
	const old = names ? Array.from(names.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).getAttribute("name") === "_xlnm._FilterDatabase" && (n as Element).getAttribute("localSheetId") === String(index)) : [];
	for (const el of old) names!.removeChild(el);
	if (range) {
		if (!names) {
			names = newElement(doc, "definedNames");
			insertInOrder(root, names, ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"]);
		}
		const el = newElement(doc, "definedName");
		el.setAttribute("name", "_xlnm._FilterDatabase");
		el.setAttribute("localSheetId", String(index));
		el.setAttribute("hidden", "1");
		const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName) ? sheetName : `'${sheetName.replace(/'/g, "''")}'`;
		el.appendChild(doc.createTextNode(`${quoted}!$${indexToCol(range.c1)}$${range.r1}:$${indexToCol(range.c2)}$${range.r2}`));
		names.appendChild(el);
	} else if (names && !Array.from(names.childNodes).some((n) => n.nodeType === 1)) root.removeChild(names);
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(doc));
}
