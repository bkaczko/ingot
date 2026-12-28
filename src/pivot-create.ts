// Insert › PivotTable: a new pivot table on a sheet of its own, laid out as Excel lays one out (compact unless picked
// otherwise, its items sorted), its values worked out by Refresh. Excel refreshes it again when it opens the file.
import JSZip from "jszip";
import { addContentType, addRel, freePath, relativeTarget } from "./comments";
import { WORDS, keyOf, layoutPivot, order, orderDown, subtotalsOf } from "./pivot-layout";
import type { LayoutField, PivotForm, PivotWords } from "./pivot-layout";
import { badGroups, numberGroup, numberGroups } from "./pivot-numbers";
import type { NumberGroups } from "./pivot-numbers";
import { DATE_UNITS, badDates, isDateUnit, calcAt, calcNumber, dateGroups, fieldKey, fieldLabel, fieldUnit, groupField, groupItemKey, isoSecond } from "./pivot-dates";
import type { DateGroups, DateRule, DateUnit, FieldUnit } from "./pivot-dates";
import { calcField, filteredRecords, headingOf, refreshPivots } from "./pivot-refresh";
import type { PivotRecord } from "./pivot-refresh";
import { CALC_ITEM_FNS, MAX_ROWS, readItem } from "./pivot-items";
import { mergesAt, sharedAttrs } from "./pivot-relay";
import { pasteMerges } from "./merge";
import { changeSheets, newSheetName } from "./sheets";
import { insertInOrder, openPackage, save } from "./styles";
import { transitionally } from "./strict";
import type { Rect } from "./styles";
import { escapeText, indexToCol, newElement, parseTarget, readWorkbook, relsPath } from "./xlsx";
import type { CellValue, ParseXml, Workbook } from "./xlsx";
import { applyEdits } from "./xlsx-write";
import { formatNumber, isDateFormat } from "./format";
import { applyCellFormats, applyNumberFormats } from "./styles";
import type { CellFormat } from "./styles";
import type { CellEdit, SerializeXml } from "./xlsx-write";

export { keyOf, order };
export type { PivotForm };

export class PivotError extends Error {}

export type PivotFn = "sum" | "count" | "average" | "max" | "min" | "product" | "countNums" | "stdDev" | "stdDevp" | "var" | "varp";
/** Excel's Summarize Values By list, in its order, with the word each value's name starts with ("Count Numbers" too
 *  names a value "Count of …"). */
export const PIVOT_FNS: { fn: PivotFn; label: string; name: string }[] = [
	{ fn: "sum", label: "Sum", name: "Sum" }, { fn: "count", label: "Count", name: "Count" }, { fn: "average", label: "Average", name: "Average" },
	{ fn: "max", label: "Max", name: "Max" }, { fn: "min", label: "Min", name: "Min" }, { fn: "product", label: "Product", name: "Product" },
	{ fn: "countNums", label: "Count Numbers", name: "Count" }, { fn: "stdDev", label: "StdDev", name: "StdDev" }, { fn: "stdDevp", label: "StdDevp", name: "StdDevp" },
	{ fn: "var", label: "Var", name: "Var" }, { fn: "varp", label: "Varp", name: "Varp" },
];
const FN_NAME = Object.fromEntries(PIVOT_FNS.map((f) => [f.fn, f.name])) as Record<PivotFn, string>;

export interface PivotSpec {
	/** The cells it summarises, headings in the first row. */
	sheet: string;
	rect: Rect;
	/** The table those cells are, by name: the pivot table reads it as it grows, without its totals. */
	source?: string;
	/** Field numbers (columns of the source, from 0), or a date column's groups (`groupField`): its years, months… */
	/** Row fields, outermost first; nested in one column as Excel's compact form shows them. */
	rows: number[];
	/** Column fields, outermost first. */
	cols: number[];
	values: PivotValue[];
	/** Filter (page) fields, top first, each showing (All). */
	pages?: number[];
	/** Its report layout (compact when not given), whether the grand totals' row at the bottom and column at the right
	 *  show, and where each item's subtotal goes; a changed pivot table's fields keep their own when it's not given. */
	layout?: PivotForm;
	grandRow?: boolean;
	grandCol?: boolean;
	subtotals?: PivotSubtotals;
	/** Several values are listed along the rows rather than the columns, before the field at `valuesAt` there when
	 *  they aren't inside them all. */
	valuesOnRows?: boolean;
	valuesAt?: number;
	/** Calculated fields, summed as values by their numbers (`calcNumber`): a name and a formula of other fields' sums. */
	calculated?: PivotCalc[];
	/** Calculated items: rows or columns of their own, in the order Excel solves them. */
	items?: PivotCalcItem[];
	/** Label, value and top-10 filters on row and column fields. */
	filters?: PivotFilter[];
	/** Fields sorted by a value's totals, or by label; the others keep the order they have. */
	sorts?: PivotSort[];
	/** Columns of numbers grouped by range ("10-19"). */
	numberGroups?: NumberGroups[];
	/** Columns of dates grouped by several days, or from and up to days of their own. */
	dateRules?: DateRule[];
}

/** How a field's items are sorted: largest (or last) first or not, by a value (its place in `values`) or their labels. */
/** `at`: by its values for these items only, of the fields across from it. */
export interface PivotSort { field: number; down: boolean; measure?: number; at?: { field: number; key: string }[] }

/** Groups made in Excel (of numbers, of items picked by hand, of dates with their own ends), which Ingot keeps: the field
 *  they're of (`base`), and theirs when it's one after the columns (`unit`, `name`); the group a value is in, by its
 *  place in `items`, or null when none is. `after`: how many calculated fields come before it. `range`: its rule as the file has it, whose groups go in the order they're listed. `made`: Ingot's own, not Excel's; `blankLast`: its first group is the empty cells', listed last. */
export interface OwnGroup { key: string; base: number; unit?: FieldUnit; name: string; after: number; items: CellValue[]; range?: string; index: (v: CellValue, error: boolean) => number | null; made?: boolean; blankLast?: boolean }
export const ownKey = (k: number) => `o${k}`;

/** A line's place among a pivot table's rows or columns, by its fields and items. */
export const lineKey = (path: { field: string; key: string }[]): string => JSON.stringify(path.map((p) => [p.field, p.key]));

/** What a value's own name and number format are kept by: its field (a calculated one's name, as their numbers move up
 *  when one is removed) and how it's summarised. */
export const valueKey = (spec: PivotSpec, k: number, width: number) => {
	const v = spec.values[k]!, c = spec.calculated?.[calcAt(width, v.field)];
	return `${c ? `=${c.name.trim().toLowerCase()}` : v.field}:${v.fn}`;
};

export interface PivotCalc { name: string; formula: string }
/** A calculated item: an item of a column made from others of its items ("Coasts" = East + West). */
export interface PivotCalcItem { field: number; name: string; formula: string }
/** What tells a calculated item from its field's others. */
export const calcItemKey = (name: string) => `c${name.trim().toLowerCase()}`;

/** A filter as Excel saves it: its kind (captionBeginsWith, valueGreaterThan, count…), the value it goes by (its place in
 *  `values`), what was typed, and its conditions. */
export interface PivotFilter { field: number; type: string; measure?: number; value1?: string; value2?: string; auto: string }
/** The filters Ingot makes; `by`: it goes by a value's totals. */
export const PIVOT_FILTERS: { type: string; label: string; by?: boolean; bottom?: boolean; op?: string; around?: [string, string] }[] = [
	{ type: "count", label: "Top items", by: true }, { type: "count", label: "Bottom items", by: true, bottom: true },
	{ type: "valueGreaterThan", label: "Value greater than", by: true, op: "greaterThan" }, { type: "valueGreaterThanOrEqual", label: "Value at least", by: true, op: "greaterThanOrEqual" },
	{ type: "valueLessThan", label: "Value less than", by: true, op: "lessThan" }, { type: "valueLessThanOrEqual", label: "Value at most", by: true, op: "lessThanOrEqual" },
	{ type: "captionContains", label: "Label contains", around: ["*", "*"] }, { type: "captionNotContains", label: "Label doesn't contain", op: "notEqual", around: ["*", "*"] },
	{ type: "captionBeginsWith", label: "Label begins with", around: ["", "*"] }, { type: "captionEndsWith", label: "Label ends with", around: ["*", ""] },
];
/** A filter's place in that list, or -1 for one only Excel sets. */
export const filterKind = (f: PivotFilter) => PIVOT_FILTERS.findIndex((k) => k.type === f.type && !!k.bottom === /<top10\b[^>]*\btop="(?:0|false)"/.test(f.auto) && f.value2 === undefined);
/** What's typed for a filter: a top-10's number, or a label's or value's. */
export const filterText = (f: PivotFilter) => f.value1 ?? /<top10\b[^>]*\bval="([^"]*)"/.exec(f.auto)?.[1] ?? /<customFilter\b[^>]*\bval="([^"]*)"/.exec(f.auto)?.[1] ?? "";
export function makeFilter(field: number, kind: number, text: string, measure = 0): PivotFilter {
	const k = PIVOT_FILTERS[kind]!, typed = text.trim();
	// A number as Excel writes it, however it was typed (0x2).
	const t = k.by && typed && Number.isFinite(Number(typed)) ? String(Number(typed)) : typed;
	const auto = (inner: string) => `<autoFilter ref="A1"><filterColumn colId="0">${inner}</filterColumn></autoFilter>`;
	if (k.type === "count") return { field, type: k.type, measure, auto: auto(`<top10${k.bottom ? ` top="0"` : ""} val="${esc(t)}" filterVal="${esc(t)}"/>`) };
	// A ? or * typed is the character itself.
	const val = k.around ? `${k.around[0]}${t.replace(/[~*?]/g, "~$&")}${k.around[1]}` : t;
	return { field, type: k.type, ...(k.by ? { measure } : {}), value1: t, auto: auto(`<customFilters><customFilter${k.op ? ` operator="${k.op}"` : ""} val="${escName(val)}"/></customFilters>`) };
}

export type PivotSubtotals = "top" | "bottom" | "off";
export interface PivotValue { field: number; fn: PivotFn; show?: PivotShow }

/** Show Values As: Excel's name for it, the field it goes along (a row or column field) and the item it compares with
 *  ("previous" and "next": the one before or after), the one before when not given. */
export interface PivotShow { as: string; base?: number; item?: CellValue }
/** Excel's Show Values As list, the kinds Ingot sets; `along`: worked out along a field's items. */
export const PIVOT_SHOWS: { as: string; label: string; along?: boolean }[] = [
	{ as: "normal", label: "As they are" }, { as: "percentOfTotal", label: "% of grand total" }, { as: "percentOfCol", label: "% of column total" }, { as: "percentOfRow", label: "% of row total" },
	{ as: "difference", label: "Difference from the one before", along: true }, { as: "percentDiff", label: "% difference from the one before", along: true },
	{ as: "runTotal", label: "Running total", along: true }, { as: "percentOfRunningTotal", label: "% running total", along: true },
	{ as: "rankAscending", label: "Rank, smallest first", along: true }, { as: "rankDescending", label: "Rank, largest first", along: true },
];
/** Kinds based on a field, which must be a row or column field. */
export const ALONG = new Set(["difference", "percentDiff", "percent", "runTotal", "percentOfRunningTotal", "rankAscending", "rankDescending", "percentOfParent"]);
/** Kinds Excel 2010 added, saved in an extension. */
const NEWER = new Set(["percentOfRunningTotal", "rankAscending", "rankDescending", "percentOfParent", "percentOfParentRow", "percentOfParentCol"]);
/** Whether values shown this way are percentages, which Excel formats as 0.00%. */
export const isPercent = (as: string | undefined) => !!as && as.startsWith("percent");


const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
/** A name or an item's text in an attribute, a line break or tab in it as _x000a_ or _x0009_, as Excel writes it (XML
 *  reads either as a space there). */
const escName = (s: string) => esc(escapeText(s).replace(/[\t\n]/g, (ch) => (ch === "\n" ? "_x000a_" : "_x0009_")));

const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const isOff = (v: string | undefined) => v === "0" || v === "false";
const isOn = (v: string | undefined) => v === "1" || v === "true";

type V = CellValue;
const blank = (v: V) => v === null || v === "";

/** The name a value field gets: "Sum of Amount". */
export function valueName(fn: PivotFn, field: string): string {
	return `${FN_NAME[fn]} of ${field}`;
}

/** The table a pivot table made from `sel` reads, as Excel picks it: the one its cell is in, or that it's all of. By name,
 *  its cells without its totals. */
export function tableSource(tables: Workbook["tables"], sheet: string, sel: Rect): { source: string; rect: Rect } | null {
	for (const t of tables ?? []) {
		const at = t.sheet === sheet && t.headerRows ? parseTarget(t.ref) : null;
		if (!at) continue;
		const rect = { r1: at.start.row, c1: at.start.col, r2: at.end.row - t.totalsRows, c2: at.end.col };
		const one = sel.r1 === sel.r2 && sel.c1 === sel.c2 && sel.r1 >= rect.r1 && sel.r1 <= at.end.row && sel.c1 >= rect.c1 && sel.c1 <= rect.c2;
		if (one || (sel.r1 === rect.r1 && sel.c1 === rect.c1 && sel.c2 === rect.c2 && (sel.r2 === rect.r2 || sel.r2 === at.end.row))) return { source: t.name, rect };
	}
	return null;
}

/** Why a pivot table can't be made from these choices, or null. */
export function badPivot(spec: PivotSpec, headings: string[]): string | null {
	if (spec.rect.r2 <= spec.rect.r1) return "A pivot table needs a row of headings and at least one row of data under it.";
	const empty = headings.findIndex((h) => !h.trim());
	if (empty >= 0) return `Column ${indexToCol(spec.rect.c1 + empty)} has no heading. Every column a pivot table reads needs one.`;
	const twice = headings.findIndex((h, i) => headings.findIndex((x) => x.trim().toLowerCase() === h.trim().toLowerCase()) < i);
	if (twice >= 0) return `Column ${indexToCol(spec.rect.c1 + twice)} has the same heading as another. Give each column its own heading.`;
	if (!spec.values.length) return "Pick a field to summarise.";
	const placed = [...spec.rows, ...spec.cols, ...(spec.pages ?? [])];
	const again = placed.findIndex((f, i) => placed.indexOf(f) < i);
	if (again >= 0) return `${fieldLabel(headings, placed[again]!)} is picked twice. A field can be in the rows, the columns or the filters once.`;
	const units = placed.map((f) => fieldUnit(headings.length, f));
	const both = units.find((u) => isDateUnit(u.unit) && units.some((x) => x.field === u.field && !x.unit));
	if (both) return `${headings[both.field]!} is there both as it is and grouped. Use one or the other; "${fieldLabel(headings, both.field)} (days)" goes with its other groups.`;
	const calc = badCalc(spec.calculated ?? [], headings);
	if (calc) return calc;
	const item = badItems(spec, headings);
	if (item) return item;
	for (const g of spec.dateRules ?? []) {
		const by = units.flatMap((u) => (u.field === g.field && isDateUnit(u.unit) ? [u.unit] : [])), why = by.length ? badDates(g, headings[g.field]!, by) : null;
		if (why) return why;
	}
	for (const g of spec.numberGroups ?? []) {
		const why = placed.includes(g.field) ? badGroups(g, headings[g.field]!) : null;
		if (why) return why;
	}
	for (const f of spec.filters ?? []) {
		const name = fieldLabel(headings, f.field), kind = PIVOT_FILTERS[filterKind(f)];
		if (![...spec.rows, ...spec.cols].includes(f.field)) return `${name} has a filter but isn't in the rows or columns.`;
		if (spec.filters!.some((x) => x !== f && x.field === f.field)) return `${name} has two filters. Keep one.`;
		if (f.measure !== undefined && !spec.values[f.measure]) return `Pick the value ${name}'s filter goes by.`;
		const text = filterText(f).trim();
		if (kind && !text) return `Fill in ${name}'s filter.`;
		if (kind?.by && (!Number.isFinite(Number(text)) || (kind.type === "count" && !(Number.isInteger(Number(text)) && Number(text) > 0)))) return `${name}'s filter needs ${kind.type === "count" ? "a whole number above 0" : "a number"}.`;
		if (kind && !kind.by && (fieldUnit(headings.length, f.field).unit || spec.numberGroups?.some((g) => g.field === f.field))) return `${name} is grouped, so it can be filtered by its values here but not by its labels.`;
	}
	for (const s of spec.sorts ?? []) {
		if (s.measure === undefined || ![...spec.rows, ...spec.cols].includes(s.field)) continue;
		const v = spec.values[s.measure], name = fieldLabel(headings, s.field);
		if (!v) return `Pick the value ${name} is sorted by.`;
		// Excel may go by what's shown there, which Ingot hasn't seen.
		if (v.show && (ALONG.has(v.show.as) || /rank/i.test(v.show.as))) return `${name} is sorted by a value shown as a difference, a running total or a rank. Sort it by another value, or show that one as it is.`;
	}
	const lost = spec.values.find((v) => v.show && ALONG.has(v.show.as) && ![...spec.rows, ...spec.cols].includes(v.show.base ?? -1));
	if (lost) return `${valueName(lost.fn, headings[lost.field] ?? "")} is worked out along a field. Pick one of the rows or columns for it.`;
	return null;
}

/** Why a pivot table can't have these calculated items, or null; their formulas are read once its items are known. */
function badItems(spec: PivotSpec, headings: string[]): string | null {
	const list = spec.items ?? [], width = headings.length;
	if (!list.length) return null;
	for (const [i, it] of list.entries()) {
		const name = it.name.trim(), field = headings[it.field] ?? "";
		if (!name) return `Give ${field}'s calculated item a name.`;
		if (list.some((x, k) => k !== i && x.field === it.field && x.name.trim().toLowerCase() === name.toLowerCase())) return `${field} has two calculated items named ${name}.`;
		if (!it.formula.trim().replace(/^=/, "").trim()) return `Fill in ${name}'s formula, like =East+West with ${field}'s own items.`;
		if (spec.values.some((v) => v.field === it.field)) return `${field} has calculated items, so it can't be a value too.`;
		if (spec.pages?.includes(it.field)) return `${field} has calculated items, so it can't be a filter over the pivot table. Put it in the rows or columns.`;
	}
	const placed = [...spec.rows, ...spec.cols, ...(spec.pages ?? [])];
	if (spec.values.some((v) => !CALC_ITEM_FNS.has(v.fn))) return "Calculated items only go with Sum, Count, Max, Min, Product and Count Numbers.";
	if (spec.values.some((v, i) => spec.values.findIndex((x) => x.field === v.field) < i)) return "With calculated items, a field can be a value only once.";
	if (placed.some((f) => fieldUnit(width, f).unit || spec.numberGroups?.some((g) => g.field === f))) return "A pivot table with calculated items can't have grouped fields.";
	return null;
}

/** Why these calculated fields won't do, or null. */
export function badCalc(list: PivotCalc[], headings: string[]): string | null {
	const names = [...headings, ...list.map((c) => c.name)], formulas = [...headings.map(() => null), ...list.map((c) => c.formula.trim().replace(/^=/, ""))];
	for (const [i, c] of list.entries()) {
		if (!c.name.trim()) return "Give the calculated field a name.";
		if (names.some((n, k) => k !== headings.length + i && n.trim().toLowerCase() === c.name.trim().toLowerCase())) return `There's already a field named ${c.name.trim()}.`;
		if (!formulas[headings.length + i]) return `Fill in ${c.name.trim()}'s formula, like =${/^\w+$/.test(headings[0] ?? "") ? headings[0]! : `'${headings[0] ?? "Amount"}'`}*2.`;
		const fn = calcField(headings.length + i, names, formulas, names.map((_, k) => k));
		if (typeof fn === "string") return `${fn[0]!.toUpperCase()}${fn.slice(1)}.`.replace(/^Its c/, "C");
	}
	return null;
}

/** Where a pivot table goes when it isn't on a new sheet (its fields changed): the sheet, the top left of its area
 *  (filters included, a blank row below them), its name, look, and its values' own names by "field:fn", in the order
 *  the pivot table has them when a field is summarised the same way twice. */
export interface PivotPlace {
	sheet: string;
	row: number;
	col: number;
	name: string;
	style?: string;
	valueNames?: Map<string, (string | undefined)[]>;
	/** Values' own number formats by "field:fn", likewise: the file's format id and its code. */
	valueFormats?: Map<string, ({ id: number; code: string } | undefined)[]>;
	/** Fields' own names, by their heading in lower case. */
	fieldNames?: Map<string, string>;
	/** Headings given their own words: Row Labels, Column Labels and Grand Total. */
	captions?: { row?: string; col?: string; grand?: string };
	/** Its style's options (banded rows or columns, row and column headers, last column), as they were. */
	styleOptions?: Record<string, string>;
	/** Fields whose items are in an order of their own, by heading in lower case: the items' keys (`keyOf`), in order. */
	itemOrder?: Map<string, string[]>;
	/** The pivot table's own options, and each field's by heading in lower case: attributes kept as they were. */
	options?: Record<string, string>;
	fieldOptions?: Map<string, Record<string, string>>;
	/** The most items no longer in the data that Excel keeps listing (the cache's missingItemsLimit). */
	missingItemsLimit?: string;
	/** Items given names of their own, by heading in lower case, then by the item's key. */
	itemNames?: Map<string, Map<string, string>>;
	/** Items a field's filter leaves out and those it shows, by heading in lower case, as items' keys; `one` when it's a
	 *  filter over the pivot table with a single item picked. */
	filtered?: Map<string, { hidden: Set<string>; shown: Set<string>; one: boolean }>;
	/** Each field's own layout, by heading in lower case, when they aren't all the same. */
	forms?: Map<string, PivotForm>;
	/** The values' form among the row fields, when it isn't the fields'. */
	valuesForm?: PivotForm;
	/** Fields that show their items with no data, by heading in lower case. */
	empties?: Set<string>;
	/** Fields whose items' labels are repeated on each line, by heading in lower case. */
	fill?: Set<string>;
	/** Excel's own words in the file's language, read from its cells: totals, (blank), (All) and (Multiple Items). */
	words?: Partial<PivotWords> & { blank?: string; all?: string; several?: string; errors?: Map<string, string> };
	/** Its source by name, a table's or a defined name's. */
	source?: string;
	/** Several values' names take one heading row, without the "Values" row over them. */
	noValuesRow?: boolean;
	/** Its date groups: what each date column (by heading in lower case) is grouped by, used or not, with their names and
	 *  items by the group's key, in the file's language. */
	groups?: Map<string, DateUnit[]>;
	groupNames?: Map<string, string>;
	groupItems?: Map<string, string[]>;
	/** Groups made in Excel, kept as they are. */
	own?: OwnGroup[];
	/** The items collapsed, by their field's key, as items' keys. */
	closed?: Map<string, Set<string>>;
	/** The lines a pivot table sorted by a value has, by their items' keys (`lineKey`), in order: Excel leaves items
	 *  with the same total in the order they were in. */
	lineOrder?: Map<string, number>;
	/** Fields a slicer filters it by, by their keys: they list their items and filter it wherever they are. */
	sliced?: Set<string>;
	/** Its timelines' filters, as the file has them. */
	timed?: string[];
	/** Excel 2010's options for it (its <extLst>), kept as they were. */
	extLst?: string;
}

/**
 * Adds a sheet after the source's with a new pivot table at A3 (or lays one out at `place`). Returns the file and the
 * sheet's name. The pivot cache keeps no copy of the records; Excel reads the cells again when it opens the file.
 */
export async function createPivot(data: Uint8Array, spec: PivotSpec, parseXml: ParseXml, serialize: SerializeXml, place?: PivotPlace, passing?: [Set<number>, Set<number>]): Promise<{ bytes: Uint8Array; sheet: string; ref: string; path: string }> {
	const asked = spec;
	if ((await openPackage(data, parseXml)).strict) {
		let made = { sheet: "", ref: "", path: "" };
		const bytes = await transitionally(data, async (plain) => { const m = await createPivot(plain, spec, parseXml, serialize, place); made = m; return m.bytes; });
		return { ...made, bytes };
	}
	const wb = await readWorkbook(data, parseXml);
	const src = wb.sheets.find((s) => s.name.toLowerCase() === spec.sheet.toLowerCase());
	if (!src) throw new PivotError(`No sheet named "${spec.sheet}".`);
	const { r1, c1, r2, c2 } = spec.rect;
	const at = (r: number, c: number): V => src.cells.get(`${indexToCol(c)}${r}`)?.value ?? null;
	const headings: string[] = [];
	// A date or formatted number over a column names its field as it shows.
	for (let c = c1; c <= c2; c++) headings.push(headingOf(src.cells.get(`${indexToCol(c)}${r1}`)).text);
	const bad = badPivot(spec, headings);
	if (bad) throw new PivotError(bad);
	const records: PivotRecord[] = [];
	for (let r = r1 + 1; r <= r2; r++) {
		const rec: PivotRecord = [];
		for (let c = c1; c <= c2; c++) {
			rec.push(at(r, c));
			if (src.cells.get(`${indexToCol(c)}${r}`)?.error) (rec.errors ??= new Set()).add(c - c1);
		}
		records.push(rec);
	}

	// Grouped dates: the finest group used takes the column's own place, as Excel saves them, and the others follow the
	// columns, finer first.
	const width = headings.length, lower = headings.map((h) => fieldKey(h));
	const groups = new Map<number, { base: number; unit: DateUnit; of: DateGroups; items: string[] }>(), last = new Map<number, number>();
	const numbers = new Map<number, number>();
	const placedUnits = [...spec.rows, ...spec.cols, ...(spec.pages ?? [])].map((n) => fieldUnit(width, n)).filter((u): u is { field: number; unit: DateUnit } => isDateUnit(u.unit));
	for (const base of new Set(placedUnits.map((u) => u.field))) {
		const heading = headings[base]!, key = lower[base]!, had = place?.groups?.get(key) ?? [];
		const vals = records.map((rec) => rec[base] ?? null);
		if (vals.some((v) => (typeof v !== "number" && !blank(v)) || (typeof v === "number" && v < 0)) || vals.every(blank)) throw new PivotError(`${heading} has cells that aren't dates, so it can't be grouped. Change them first.`);
		const rule = spec.dateRules?.find((g) => g.field === base), several = (rule?.days ?? 1) > 1;
		const of = dateGroups(vals.filter((v): v is number => typeof v === "number"), wb.date1904, rule), empty = vals.some(blank) ? place?.words?.blank ?? "(blank)" : undefined;
		if (typeof of === "string") throw new PivotError(`${heading} can't be grouped: ${of}.`);
		const used = DATE_UNITS.filter((u) => (had.includes(u) && !several) || placedUnits.some((p) => p.field === base && p.unit === u));
		for (const [i, unit] of used.entries()) {
			const own = fieldKey(heading, unit), f = i === 0 ? base : headings.length;
			if (i > 0) {
				const name = place?.groupNames?.get(own) ?? `${unit[0]!.toUpperCase()}${unit.slice(1)} (${heading})`;
				let free = name;
				for (let n = 2; headings.some((h) => h.trim().toLowerCase() === free.trim().toLowerCase()); n++) free = `${name}${n}`;
				headings.push(free);
			}
			lower[f] = own;
			groups.set(f, { base, unit, of, items: of.items(unit, place?.groupItems?.get(own), i === 0 ? empty : undefined) });
			numbers.set(width * (DATE_UNITS.indexOf(unit) + 1) + base, f);
			if (i > 0) last.set(base, f);
		}
	}
	// Groups made in Excel follow, and calculated fields, in the order the pivot table had them; new calculated fields come last.
	const owns = new Map<number, OwnGroup>(), calcs = new Map<number, PivotCalc>();
	const addOwn = (g: OwnGroup) => {
		if (placedUnits.some((u) => u.field === g.base)) throw new PivotError(`${headings[g.base]!} is grouped already, in a way made in Excel. Ungroup it in Excel first.`);
		const f = g.unit ? headings.length : g.base;
		if (g.unit) { headings.push(g.name); numbers.set(groupField(width, g.base, g.unit), f); }
		lower[f] = g.key;
		owns.set(f, g);
	};
	for (const [i, c] of (spec.calculated ?? []).entries()) {
		for (const g of place?.own ?? []) if (g.after === i) addOwn(g);
		const f = headings.length;
		headings.push(c.name.trim());
		lower[f] = fieldKey(c.name);
		calcs.set(f, { name: c.name.trim(), formula: c.formula.trim().replace(/^=/, "") });
		numbers.set(calcNumber(width, i), f);
	}
	for (const g of place?.own ?? []) if (g.after >= (spec.calculated ?? []).length) addOwn(g);
	for (const g of spec.numberGroups ?? []) {
		if (![...spec.rows, ...spec.cols, ...(spec.pages ?? [])].includes(g.field) || [...owns.values()].some((o) => o.base === g.field)) continue;
		const heading = headings[g.field]!, vals = records.map((rec) => rec[g.field] ?? null);
		if (vals.some((v) => typeof v !== "number" && !blank(v))) throw new PivotError(`${heading} has cells that aren't numbers, so it can't be grouped. Change them first.`);
		const of = numberGroups(g, vals.filter((v): v is number => typeof v === "number"), vals.some(blank) ? place?.words?.blank ?? "(blank)" : undefined);
		if (typeof of === "string") throw new PivotError(`${heading} can't be grouped: ${of}.`);
		const range = `<rangePr${g.start === undefined ? "" : ` autoStart="0"`}${g.end === undefined ? "" : ` autoEnd="0"`} startNum="${of.start}" endNum="${of.end}" groupInterval="${g.step}"/>`;
		addOwn({ key: lower[g.field]!, base: g.field, name: "", after: 0, items: of.items, range, made: true, blankLast: g.start === undefined && vals.some(blank), index: (v) => numberGroup(v, of.start, of.end, g.step, of.items.length) });
	}
	const twice = headings.find((h, f) => f >= width && headings.findIndex((x) => x.trim().toLowerCase() === h.trim().toLowerCase()) < f);
	if (twice !== undefined) throw new PivotError(`There's already a field named ${twice.trim()}.`);
	const real = (n: number) => numbers.get(n) ?? n;
	spec = { ...spec, rows: spec.rows.map(real), cols: spec.cols.map(real), pages: spec.pages?.map(real), values: spec.values.map((v) => ({ ...v, field: real(v.field), ...(v.show?.base === undefined ? {} : { show: { ...v.show, base: real(v.show.base) } }) })), filters: spec.filters?.map((f) => ({ ...f, field: real(f.field) })), sorts: spec.sorts?.map((s) => ({ ...s, field: real(s.field), ...(s.at ? { at: s.at.map((x) => ({ ...x, field: real(x.field) })) } : {}) })) };
	// A field that's not in the table can keep a sort by a value, unless the value is gone or can't be sorted by.
	const used = new Set([...spec.rows, ...spec.cols]);
	if (spec.sorts) spec.sorts = spec.sorts.filter((s) => { const show = spec.values[s.measure ?? 0]?.show; return s.measure === undefined || used.has(s.field) || (!!spec.values[s.measure] && !(show && (ALONG.has(show.as) || /rank/i.test(show.as)))); });

	/** An item, and what tells it from the others: an error isn't the text that reads the same. */
	interface Item { v: V; key: string; calc?: boolean }
	const keyAt = (rec: PivotRecord, f: number) => {
		const made = owns.get(f);
		if (made) {
			const k = made.index(rec[made.base] ?? null, !!rec.errors?.has(made.base));
			if (k === null) throw new PivotError(`Its data has items that the groups of ${headings[made.base]!} don't take in. Refresh the pivot table first.`);
			return ownKey(k);
		}
		const g = groups.get(f);
		return g ? shared[f]![g.of.index(g.unit, rec[g.base] ?? null)]!.key : keyOf(rec[f] ?? null, rec.errors?.has(f));
	};
	const itemsOf = (f: number) => (f < width ? (spec.items ?? []).filter((it) => it.field === f) : []);
	// Each field's items in the order they first appear (the cache's), and their sorted order (the pivot table's).
	const shared = headings.map((_, f) => {
		const g = groups.get(f), made = owns.get(f);
		if (made) return made.items.map((v, i): Item => ({ v, key: ownKey(i) }));
		// Every group is listed, those with no dates too.
		if (g) return g.items.map((v, i): Item => ({ v, key: groupItemKey(v, i, g.items.length) }));
		const seen = new Map<string, Item>();
		for (const rec of records) {
			const key = keyAt(rec, f);
			if (!seen.has(key)) seen.set(key, { v: blank(rec[f] ?? null) ? null : rec[f]!, key });
		}
		return [...seen.values(), ...itemsOf(f).map((it): Item => ({ v: it.name.trim(), key: calcItemKey(it.name), calc: true }))];
	});
	const pages = spec.pages ?? [];
	const axisOf = (f: number) => (spec.rows.includes(f) ? "axisRow" : spec.cols.includes(f) ? "axisCol" : pages.includes(f) ? "axisPage" : null);
	const cacheField = (f: number): string => {
		const calc = calcs.get(f), g = groups.get(f);
		if (calc) return `<cacheField name="${escName(calc.name)}" numFmtId="0" formula="${escName(calc.formula)}" databaseField="0"/>`;
		// Only until it's back on its own cache, which has them whole.
		const made = owns.get(f);
		if (made) {
			const base = made.base, rule = made.range ?? `<discretePr count="${shared[base]!.length}">${[...new Map(records.map((rec) => [keyAt(rec, base), rec])).values()].map((rec) => `<x v="${made.index(rec[base] ?? null, !!rec.errors?.has(base)) ?? 0}"/>`).join("")}</discretePr>`;
			// Its own numbers, which the groups are of.
			const ranged = made.made && made.range;
			const vals = ranged ? records.map((rec) => (blank(rec[f] ?? null) ? null : rec[f]!)) : [], list = [...new Set(vals)];
			const numbers = ranged ? `<sharedItems${sharedAttrs(vals, true, list.length).map(([k, v]) => ` ${k}="${v}"`).join("")}>${list.map((v) => (v === null ? "<m/>" : `<n v="${v}"/>`)).join("")}</sharedItems>` : "";
			return `<cacheField name="${escName(headings[f]!)}" numFmtId="0"${made.unit ? ` databaseField="0"` : ""}>${numbers}<fieldGroup base="${base}">${rule}<groupItems count="${made.items.length}">${made.items.map((v) => (typeof v === "number" ? `<n v="${v}"/>` : v === null && made.made ? "<m/>" : `<s v="${escName(typeof v === "boolean" ? String(v).toUpperCase() : String(v ?? ""))}"/>`)).join("")}</groupItems></fieldGroup></cacheField>`;
		}
		if (g) {
			const range = `<rangePr${g.of.rule} groupBy="${g.unit}" startDate="${g.of.start}" endDate="${g.of.end}"${g.of.every > 1 ? ` groupInterval="${g.of.every}"` : ""}/><groupItems count="${g.items.length}">${g.items.map((v) => `<s v="${escName(v)}"/>`).join("")}</groupItems></fieldGroup></cacheField>`;
			if (f !== g.base) return `<cacheField name="${escName(headings[f]!)}" numFmtId="0" databaseField="0"><fieldGroup base="${g.base}">${range}`;
			const dates = [...new Set(records.flatMap((rec) => (typeof rec[f] === "number" ? [isoSecond(rec[f], wb.date1904)] : [])))], none = records.some((rec) => blank(rec[f] ?? null)), par = last.get(f);
			const min = dates.reduce((a, b) => (a < b ? a : b)), max = dates.reduce((a, b) => (a > b ? a : b));
			// Excel ends whole days at the day after the last.
			return `<cacheField name="${escName(headings[f]!)}" numFmtId="14"><sharedItems${none ? "" : ` containsSemiMixedTypes="0"`} containsNonDate="0" containsDate="1" containsString="0"${none ? ` containsBlank="1"` : ""} minDate="${min}" maxDate="${max.endsWith("T00:00:00") ? g.of.past : max}" count="${dates.length + (none ? 1 : 0)}">${dates.map((v) => `<d v="${v}"/>`).join("")}${none ? "<m/>" : ""}</sharedItems><fieldGroup${par === undefined ? "" : ` par="${par}"`} base="${f}">${range}`;
		}
		const vals = records.map((rec) => rec[f] ?? null);
		// A field of numbers only that isn't rows or columns needs no list of its items, as Excel saves it.
		const list = !!axisOf(f) || [...owns.values()].some((g) => g.base === f) || !!place?.sliced?.has(lower[f]!) || itemsOf(f).length > 0 || vals.some((v) => typeof v === "boolean" || (typeof v === "string" && v !== ""));
		const items = list ? shared[f]!.map(({ v, key, calc }) => (calc ? `<s v="${escName(String(v))}" f="1"/>` : v === null ? "<m/>" : typeof v === "number" ? `<n v="${v}"/>` : typeof v === "boolean" ? `<b v="${v ? 1 : 0}"/>` : `<${key.startsWith("e") ? "e" : "s"} v="${escName(v)}"/>`)) : [];
		// The field its groups picked by hand are.
		const picked = [...owns].find(([, g]) => g.made && g.unit && g.base === f)?.[0] ?? -1;
		// A calculated item is text among its field's items, whatever they are.
		const attrs = sharedAttrs([...vals, ...itemsOf(f).map((it) => it.name.trim())], list, items.length).map(([k, v]) => `${k}="${v}"`);
		return `<cacheField name="${escName(headings[f]!)}" numFmtId="0"><sharedItems${attrs.length ? ` ${attrs.join(" ")}` : ""}${items.length ? `>${items.join("")}</sharedItems>` : "/>"}${picked < 0 ? "" : `<fieldGroup par="${picked}"/>`}</cacheField>`;
	};
	// What an item shows: its own name, when it was given one.
	const nameOf = (f: number, it: Item): V => place?.itemNames?.get(lower[f]!)?.get(it.key) ?? (it.key === keyOf(it.v, true) && typeof it.v === "string" ? place?.words?.errors?.get(it.v) : undefined) ?? it.v;
	// Items put in an order by hand keep it, new ones after them.
	const sorted = headings.map((_, f) => {
		// A field sorted by a value lists its items by label, and only its lines are in the value's order, as Excel saves it.
		const sort = spec.sorts?.find((s) => s.field === f);
		const own = new Map((sort && sort.measure === undefined ? [] : place?.itemOrder?.get(lower[f]!) ?? []).map((k, i) => [k, i]));
		const at = (it: Item) => own.get(it.key) ?? own.size;
		const by = !own.size && (sort ? sort.measure === undefined && sort.down : place?.fieldOptions?.get(lower[f]!)?.["sortType"] === "descending") ? orderDown : order;
		return shared[f]!.map((it, x) => ({ ...it, x })).sort((a, b) => at(a) - at(b) || (own.size || !(sort || place?.fieldOptions?.get(lower[f]!)?.["sortType"]) ? Number(!!a.calc) - Number(!!b.calc) : 0) || (!own.size && owns.get(f)?.blankLast ? Number(a.x === 0) - Number(b.x === 0) : 0) || (groups.has(f) || owns.get(f)?.range ? (by === orderDown ? b.x - a.x : a.x - b.x) : by(nameOf(f, a), nameOf(f, b))));
	});

	// Each calculated item's formula, by the items its field has now.
	const listed = (spec.items ?? []).map((it) => {
		const f = it.field, name = it.name.trim(), list = shared[f]!.map((x) => String(x.v === null ? "(blank)" : typeof x.v === "boolean" ? String(x.v).toUpperCase() : x.v)), at = shared[f]!.findIndex((x) => x.key === calcItemKey(name));
		if (list.findIndex((x) => x.trim().toLowerCase() === name.toLowerCase()) < at) throw new PivotError(`${headings[f]!} already has an item named ${name}.`);
		const formula = it.formula.trim().replace(/^=/, "").trim(), read = readItem(formula, headings[f]!, list, sorted[f]!.map((x) => x.x), at);
		if (typeof read === "string") throw new PivotError(`Calculated item ${name} ${read}.`);
		return `<calculatedItem formula="${escName(formula)}"><pivotArea cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference field="${f}" count="1"><x v="${at}"/></reference></references></pivotArea></calculatedItem>`;
	});

	// The new sheet, after the source.
	const sheetName = place?.sheet ?? newSheetName(wb.sheets.map((s) => s.name));
	let bytes = place ? data : await changeSheets(data, { kind: "add", name: sheetName, after: src.name }, parseXml, serialize);

	const pkg = await openPackage(bytes, parseXml);
	const wbXml = await pkg.read(pkg.wbPath);
	if (!wbXml) throw new PivotError("Not a valid .xlsx file: the workbook part is missing.");
	const wbDoc = parseXml(wbXml);
	const cacheIds = Array.from(wbDoc.getElementsByTagNameNS("*", "pivotCache")).map((p) => Number(p.getAttribute("cacheId")) || 0);
	const cacheId = Math.max(0, ...cacheIds) + 1;
	// A pivot table's name need only be unique on its sheet, and the sheet is new.
	const tableName = place?.name ?? "PivotTable1";

	// The cache: where the records are, and each field's items.
	const cachePath = freePath(pkg, "xl/pivotCache/pivotCacheDefinition", ".xml");
	const srcRef = `${indexToCol(c1)}${r1}:${indexToCol(c2)}${r2}`;
	pkg.zip.file(cachePath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_REL}" saveData="0" refreshOnLoad="1"${place?.missingItemsLimit !== undefined ? ` missingItemsLimit="${esc(place.missingItemsLimit)}"` : ""} createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${records.length}"><cacheSource type="worksheet"><worksheetSource ${place?.source !== undefined || spec.source !== undefined ? `name="${escName((place?.source ?? spec.source)!)}"` : `ref="${srcRef}" sheet="${esc(src.name)}"`}/></cacheSource><cacheFields count="${headings.length}">${headings.map((_, f) => cacheField(f)).join("")}</cacheFields>${listed.length ? `<calculatedItems count="${listed.length}">${listed.join("")}</calculatedItems>` : ""}</pivotCacheDefinition>`);
	await addContentType(pkg, parseXml, serialize, cachePath, "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml");
	const wbRelsName = relsPath(pkg.wbPath);
	const wbRels = parseXml((await pkg.read(wbRelsName)) ?? "");
	const cacheRid = addRel(wbRels, `${NS_REL}/pivotCacheDefinition`, relativeTarget(pkg.wbPath, cachePath));
	pkg.zip.file(pkg.find(wbRelsName) ?? wbRelsName, serialize(wbRels));
	let caches = wbDoc.getElementsByTagNameNS("*", "pivotCaches")[0];
	if (!caches) {
		caches = newElement(wbDoc, "pivotCaches");
		insertInOrder(wbDoc.documentElement, caches, WORKBOOK_ORDER);
	}
	const pc = newElement(wbDoc, "pivotCache");
	pc.setAttribute("cacheId", String(cacheId));
	pc.setAttributeNS(NS_REL, "r:id", cacheRid);
	caches.appendChild(pc);
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(wbDoc));

	// The layout; the filters above, a blank row between. Rows and columns below are counted from the area's top left:
	// A1 on a new sheet.
	const row0 = place?.row ?? 1, col0 = place?.col ?? 1;
	const spot = (r: number, c: number) => `${indexToCol(c + col0 - 1)}${r + row0 - 1}`;
	const top = Math.max(3, pages.length + 2);
	const label = (f: number, it: Item): V => nameOf(f, it) ?? place?.words?.blank ?? "(blank)";
	const edits: CellEdit[] = [];
	const put = (r: number, c: number, value: V) => edits.push({ sheet: sheetName, ref: spot(r, c), value });
	// Dates among a field's items show as the cells they come from do (Excel takes the field's format from its source).
	const dateFormats = new Map<number, string | null>();
	const dateFormat = (f: number): string | null => {
		if (!dateFormats.has(f)) dateFormats.set(f, readFormat(f));
		return dateFormats.get(f)!;
	};
	const readFormat = (f: number): string | null => {
		for (let r = r1 + 1; r <= r2; r++) {
			const cell = src.cells.get(`${indexToCol(c1 + f)}${r}`);
			if (typeof cell?.value !== "number") continue;
			const fmt = wb.styles?.[cell.style ?? 0]?.fmt ?? "";
			return isDateFormat(fmt) ? fmt : null;
		}
		return null;
	};
	const formats = new Map<string, string>();
	const looks = new Map<string, CellFormat>();
	const putItem = (r: number, c: number, v: V, f: number) => {
		put(r, c, v);
		const fmt = typeof v === "number" ? dateFormat(f) : null;
		if (fmt) formats.set(spot(r, c), fmt);
	};

	// Each item's place in the pivot table's list of the field's items.
	const posOf = headings.map((_, f) => new Map(sorted[f]!.map((it, k) => [it.key, k])));

	/** A date field's first or last group by its text, whichever dates it was made from. */
	const endGroup = (f: number, want: unknown) => (owns.has(f) ? posOf[f]!.get(ownKey(owns.get(f)!.items.findIndex((v) => v === want))) : !groups.has(f) || typeof want !== "string" ? undefined : want.startsWith(">") ? posOf[f]!.get("glast") : want.startsWith("<") || want === (place?.words?.blank ?? "(blank)") ? posOf[f]!.get("gfirst") : undefined);

	const cols = spec.cols;
	// Each field's own options, with this layout's and its subtotals'.
	const form = spec.layout ?? "compact";
	const valuesForm = place?.valuesForm ?? form;
	const formOf = (f: number): PivotForm => place?.forms?.get(lower[f]!) ?? form;
	const fieldAttrs = headings.map((_, f) => {
		const form = formOf(f);
		const o: Record<string, string> = { ...place?.fieldOptions?.get(lower[f]!) };
		for (const k of ["compact", "outline", "multipleItemSelectionAllowed", "measureFilter"]) delete o[k];
		if (form !== "compact") o["compact"] = "0";
		if (form === "tabular") o["outline"] = "0";
		if (spec.subtotals && (spec.rows.includes(f) || cols.includes(f))) {
			delete o["defaultSubtotal"];
			if (spec.subtotals !== "off") delete o["subtotalTop"];
			if (spec.subtotals === "bottom") o["subtotalTop"] = "0";
			if (spec.subtotals === "off") { o["defaultSubtotal"] = "0"; for (const fn of subtotalsOf((a) => o[a] ?? null)) delete o[`${fn}Subtotal`]; }
		}
		const sort = spec.sorts?.find((s) => s.field === f);
		if (sort) o["sortType"] = sort.down ? "descending" : "ascending";
		return o;
	});
	// Items its filters leave out, and the one a filter over the table shows. A filter on an item that's gone shows all.
	const left = new Map<number, Set<number>>(), one = new Map<number, number>();
	const off = headings.flatMap((_, f) => (place?.sliced?.has(lower[f]!) && !axisOf(f) && !calcs.has(f) ? [f] : []));
	for (const f of [...spec.rows, ...spec.cols, ...pages, ...off]) {
		const has = place?.filtered?.get(lower[f]!);
		if (!has) continue;
		const all = sorted[f]!.map((it) => it.key);
		if (has.one && !all.some((k) => has.shown.has(k))) continue;
		// One that hides only the blank goes with the blanks, as when the table is refreshed.
		if (!has.one && axisOf(f) && !place?.sliced?.has(lower[f]!) && has.hidden.size === 1 && has.hidden.has(keyOf(null)) && !all.includes(keyOf(null))) continue;
		const takesNew = !has.one && fieldAttrs[f]!["includeNewItemsInFilter"] === "1";
		const out = new Set(all.flatMap((k, i) => ((takesNew || sorted[f]![i]!.calc ? has.hidden.has(k) : !has.shown.has(k)) ? [i] : [])));
		// It picks all there is just now: still that filter, for when there's more.
		if (!out.size && !(pages.includes(f) && !takesNew && (has.one || has.hidden.size))) continue;
		// Excel always shows one item: those this filter shows are gone from the data, which this pivot table is made from.
		if (out.size && out.size === all.length) throw new PivotError(`The items that the filter on ${headings[f]!} shows aren't in the data any more. Show others in Excel first.`);
		if (has.one && pages.includes(f)) one.set(f, all.findIndex((k) => has.shown.has(k)));
		else {
			left.set(f, out);
			fieldAttrs[f]!["multipleItemSelectionAllowed"] = "1";
		}
	}
	const shown = records.filter((rec) => [...left].every(([f, out]) => !out.has(posOf[f]!.get(keyAt(rec, f))!)) && [...one].every(([f, k]) => posOf[f]!.get(keyAt(rec, f)) === k));
	// Filters that leave nothing: laid out with one record, for filling it in to empty as a refresh does.
	const kept = shown.length ? shown : records.slice(0, 1);
	pages.forEach((f, i) => {
		put(i + 1, 1, place?.fieldNames?.get(lower[f]!) ?? headings[f]!);
		if (one.has(f)) putItem(i + 1, 2, label(f, sorted[f]![one.get(f)!]!), f);
		// With one item left of several, Excel says which.
		else if (left.has(f) && sorted[f]!.length - left.get(f)!.size === 1) { const k = sorted[f]!.findIndex((_, x) => !left.get(f)!.has(x)); putItem(i + 1, 2, label(f, sorted[f]![k]!), f); }
		else put(i + 1, 2, left.has(f) ? place?.words?.several ?? "(Multiple Items)" : place?.words?.all ?? "(All)");
	});

	const valueNames: string[] = [];
	const nth = spec.values.map((v, k) => spec.values.slice(0, k).filter((x) => x.field === v.field && x.fn === v.fn).length);
	// A value can't have a field's name in Excel, nor another value's.
	const fieldNames = new Set([...headings, ...(place?.fieldNames?.values() ?? [])].map((h) => h.toLowerCase()));
	const taken = (nm: string) => fieldNames.has(nm.toLowerCase()) || valueNames.some((x) => x.toLowerCase() === nm.toLowerCase());
	spec.values.forEach((v, k) => {
		// Two of the same get a number, as in Excel: Sum of Amt2.
		const own = place?.valueNames?.get(valueKey(asked, k, width))?.[nth[k]!];
		const base = own && !taken(own) ? own : valueName(v.fn, headings[v.field]!);
		let nm = base;
		for (let n = 2; taken(nm); n++) nm = `${base}${n}`;
		valueNames.push(nm);
	});
	const many = spec.values.length > 1;
	const filtered = !!(spec.filters?.length || place?.timed?.length);
	// Excel's classic layout goes with the tabular form.
	const classic = form === "tabular" && isOn(place?.options?.["gridDropZones"]);
	const layoutField = (f: number, L: number, axis: number[]): LayoutField => {
		const lines = place?.lineOrder, byValue = spec.sorts?.some((s) => s.field === f && s.measure !== undefined);
		const shut = place?.closed?.get(lower[f]!);
		const fmt = dateFormat(f), o = fieldAttrs[f]!, fns = subtotalsOf((a) => o[a] ?? null), at = (k: number) => label(f, sorted[f]![k]!);
		return {
			name: place?.fieldNames?.get(lower[f]!) ?? headings[f]!, label: at,
			text: (k) => { const v = at(k); return typeof v === "number" && fmt ? formatNumber(v, fmt, wb.date1904) : typeof v === "boolean" ? String(v).toUpperCase() : String(v); },
			subtotal: !!fns.length || !isOff(o["defaultSubtotal"]), top: !isOff(o["subtotalTop"]) && fns.length < 2, ...(fns.length ? { fns } : {}),
			// With filters, filling it in lays those with no data out, where they pass.
			all: !!place?.empties?.has(lower[f]!) && !filtered, list: sorted[f]!.flatMap((_, k) => (left.get(f)?.has(k) ? [] : [k])), blank: isOn(o["insertBlankRow"]), fill: !!place?.fill?.has(lower[f]!),
			closed: (k) => !!shut?.has(sorted[f]![k]!.key),
			...(lines?.size && byValue ? { rank: (path: number[]) => lines.get(lineKey(path.map((k, i) => ({ field: lower[axis[i]!]!, key: sorted[axis[i]!]![k]!.key })))) ?? lines.size + path[L]! } : {}),
		};
	};
	const captions = place?.captions;
	const said = { ...WORDS, ...place?.words };
	const words = { ...said, grand: captions?.grand ?? said.grand, row: captions?.row ?? said.row, col: captions?.col ?? said.col, values: place?.options?.["dataCaption"] ?? said.values };
	const grandRow = spec.grandRow ?? !isOff(place?.options?.["rowGrandTotals"]), grandCol = spec.grandCol ?? !isOff(place?.options?.["colGrandTotals"]);
	// A calculated item is on a line with every item that shows of the other fields.
	const axes = [...spec.rows, ...cols], sets = axes.map((f) => sorted[f]!.flatMap((_, k) => (left.get(f)?.has(k) ? [] : [k])));
	let made: number[][] = [];
	if (axes.some((f) => itemsOf(f).length)) {
		if (sets.reduce((n, s) => n * s.length, 1) > MAX_ROWS) throw new PivotError("Its calculated items would make too many rows. Use fewer fields with them.");
		made = sets.reduce<number[][]>((paths, s) => paths.flatMap((p) => s.map((k) => [...p, k])), [[]]).filter((p) => p.some((k, i) => sorted[axes[i]!]![k]!.calc));
	}
	const placeIn = passing && new Map(records.map((rec, i) => [rec, i]));
	const pathOf = (fields: number[], axis: 0 | 1) => [...kept.filter((rec) => !passing || passing[axis].has(placeIn!.get(rec)!)).map((rec) => fields.map((f) => posOf[f]!.get(keyAt(rec, f))!)), ...made.map((p) => fields.map((f) => p[axes.indexOf(f)]!))];
	const lay = { form, colCompact: headings.some((_, f) => formOf(f) === "compact"), rows: spec.rows.map((f, i, all) => ({ ...layoutField(f, i, all), form: formOf(f) })), cols: cols.map(layoutField), rowLeaves: pathOf(spec.rows, 0), colLeaves: cols.length ? pathOf(cols, 1) : [], values: valueNames, grandRow, grandCol, headers: !isOff(place?.options?.["showHeaders"]), valuesRow: !place?.noValuesRow, classic, merge: isOn(place?.options?.["mergeItem"]), words, valuesOnRows: spec.valuesOnRows, valuesAt: spec.valuesAt, valuesForm };
	const layout = layoutPivot(lay);
	if (typeof layout === "string") throw new PivotError(`Ingot can't lay the pivot table out with these fields: ${layout}. Change them in Excel.`);
	for (const cell of layout.cells) {
		const r = top - 1 + cell.r, at = cell.item;
		if (at) putItem(r, cell.c, cell.value, (at.axis === "row" ? spec.rows : cols)[at.level]!);
		else put(r, cell.c, cell.value);
		// Row labels go to the left, inner ones a step in for each level, as Excel formats them in the compact layout.
		if (cell.indent !== undefined) looks.set(spot(r, cell.c), { change: { align: "left", ...(cell.indent ? { indent: cell.indent } : {}) } });
		// Merged labels are centred, and the headings and labels that aren't merged with them.
		else if (lay.merge) looks.set(spot(r, cell.c), { change: { align: "center", valign: "center" } });
	}
	const body = top + layout.heads, lastRow = top - 1 + layout.height;

	const attrsOf = (o: Record<string, string>) => Object.entries(o).map(([k, v]) => ` ${k}="${esc(v)}"`).join("");
	const measured = new Set((spec.filters ?? []).filter((x) => x.measure !== undefined).map((x) => x.field));
	const pivotField = (f: number) => {
		if (calcs.has(f)) {
			const own = place?.fieldNames?.get(lower[f]!);
			return `<pivotField${own !== undefined ? ` name="${escName(own)}"` : ""}${spec.values.some((v) => v.field === f) ? ` dataField="1"` : ""}${formOf(f) === "compact" ? "" : ` compact="0"${formOf(f) === "tabular" ? ` outline="0"` : ""}`} dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" defaultSubtotal="0"/>`;
		}
		const axis = axisOf(f);
		const own = place?.fieldNames?.get(lower[f]!);
		const data = `${own !== undefined ? ` name="${escName(own)}"` : ""}${attrsOf(fieldAttrs[f]!)}${spec.values.some((v) => v.field === f) ? ` dataField="1"` : ""}`;
		const ext = place?.fill?.has(lower[f]!) ? `<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" xmlns:x14="${NS_X14}"><x14:pivotField fillDownLabels="1"/></ext></extLst>` : "";
		const sort = spec.sorts?.find((s) => s.field === f);
		// By one item's values, while its field is still across from this one and has it.
		const beside = spec.rows.includes(f) ? cols : spec.rows, found = (sort?.at ?? []).map((x) => ({ field: x.field, k: beside.includes(x.field) ? posOf[x.field]!.get(x.key) : undefined })), across = found.some((x) => x.k === undefined) ? [] : found;
		const scope = sort?.measure === undefined ? "" : `<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="${1 + across.length}"><reference field="4294967294" count="1" selected="0"><x v="${sort.measure}"/></reference>${across.map((x) => `<reference field="${x.field}" count="1" selected="0"><x v="${x.k!}"/></reference>`).join("")}</references></pivotArea></autoSortScope>`;
		// A field with calculated items lists them wherever it is, or Excel repairs the file.
		if (!axis && !off.includes(f) && !itemsOf(f).length) return ext || scope ? `<pivotField${data} showAll="0">${scope}${ext}</pivotField>` : `<pivotField${data} showAll="0"/>`;
		const fns = subtotalsOf((a) => fieldAttrs[f]![a] ?? null), totals = fns.length ? fns : isOff(fieldAttrs[f]!["defaultSubtotal"]) ? [] : ["default"];
		const items = sorted[f]!.map((it, k) => {
			const named = place?.itemNames?.get(lower[f]!)?.get(it.key);
			return `<item${it.calc ? ` f="1"` : ""}${named !== undefined ? ` n="${escName(named)}"` : ""}${left.get(f)?.has(k) ? ` h="1"` : ""}${place?.closed?.get(lower[f]!)?.has(it.key) ? ` sd="0"` : ""} x="${it.x}"/>`;
		});
		return `<pivotField${axis ? ` axis="${axis}"` : ""}${data}${place?.empties?.has(lower[f]!) ? "" : ` showAll="0"`}${measured.has(f) ? ` measureFilter="1"` : ""}><items count="${items.length + totals.length}">${items.join("")}${totals.map((t) => `<item t="${t}"/>`).join("")}</items>${scope}${ext}</pivotField>`;
	};
	const onRows = many && !!spec.valuesOnRows, axis = onRows ? spec.rows : cols, valuesAt = Math.min(spec.valuesAt ?? axis.length, axis.length);
	const withValues = (fields: number[], here: boolean) => (here ? [...fields.slice(0, valuesAt), -2, ...fields.slice(valuesAt)] : fields);
	const rowOrder = withValues(spec.rows, onRows);
	const rowPart = `${rowOrder.length ? `<rowFields count="${rowOrder.length}">${rowOrder.map((f) => `<field x="${f}"/>`).join("")}</rowFields>` : ""}<rowItems count="${layout.rows.length}">${layout.rowXml}</rowItems>`;
	const colOrder = withValues(cols, many && !onRows);
	const colPart = `${colOrder.length ? `<colFields count="${colOrder.length}">${colOrder.map((f) => `<field x="${f}"/>`).join("")}</colFields>` : ""}<colItems count="${layout.cols.length}">${layout.colXml}</colItems>`;
	const pagePart = pages.length ? `<pageFields count="${pages.length}">${pages.map((f) => `<pageField fld="${f}"${one.has(f) ? ` item="${one.get(f)}"` : ""} hier="-1"/>`).join("")}</pageFields>` : "";
	// A value's own number format, or a percentage's as Excel gives it.
	const fmtOf = (k: number) => place?.valueFormats?.get(valueKey(asked, k, width))?.[nth[k]!] ?? (isPercent(spec.values[k]!.show?.as) ? { id: 10, code: "0.00%" } : undefined);
	const dataFields = spec.values.map((v, k) => {
		const show = v.show && v.show.as !== "normal" ? v.show : null, along = !!show && ALONG.has(show.as);
		const base = along ? show.base! : 0;
		let item = 0;
		if (show && ["difference", "percentDiff", "percent"].includes(show.as)) {
			const want = show.item === undefined ? "previous" : show.item;
			item = want === "previous" ? 1048828 : want === "next" ? 1048829 : posOf[base]!.get(keyOf(want)) ?? posOf[base]!.get(keyOf(want, true)) ?? endGroup(base, want) ?? -1;
			if (item < 0 || left.get(base)?.has(item)) throw new PivotError(`${valueNames[k]!} is compared with ${String(want ?? "(blank)")}, which the pivot table doesn't show.`);
		}
		const newer = show && NEWER.has(show.as) ? `<extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" xmlns:x14="${NS_X14}"><x14:dataField pivotShowAs="${show.as}"/></ext></extLst>` : "";
		return `<dataField name="${escName(valueNames[k]!)}" fld="${v.field}"${v.fn === "sum" ? "" : ` subtotal="${v.fn}"`}${show && !newer ? ` showDataAs="${show.as}"` : ""} baseField="${base}" baseItem="${item}"${fmtOf(k) ? ` numFmtId="${fmtOf(k)!.id}"` : ""}${newer ? `>${newer}</dataField>` : "/>"}`;
	}).join("");
	const captionAttrs = `${captions?.grand !== undefined ? ` grandTotalCaption="${escName(captions.grand)}"` : ""}${captions?.row !== undefined ? ` rowHeaderCaption="${escName(captions.row)}"` : ""}${captions?.col !== undefined ? ` colHeaderCaption="${escName(captions.col)}"` : ""}`;
	// A value's own number format goes on its cells too, as Excel keeps it.
	const valueFormats = new Map<string, string>();
	layout.cols.forEach((line, j) => layout.rows.forEach((row, i) => {
		const fmt = fmtOf(row.v ? row.d : line.d);
		if (fmt && row.v === (onRows || undefined)) valueFormats.set(spot(body + i, layout.labelCols + 1 + j), fmt.code);
	}));
	const options = { showRowHeaders: "1", showColHeaders: "1", showRowStripes: "0", showColStripes: "0", showLastColumn: "1", ...place?.styleOptions };
	const styleOptions = attrsOf(options);
	// Its options: a new pivot table's as Excel starts them, or its own, but for what this layout sets.
	const own: Record<string, string> = { ...(place?.options ?? { applyNumberFormats: "0", applyBorderFormats: "0", applyFontFormats: "0", applyPatternFormats: "0", applyAlignmentFormats: "0", applyWidthHeightFormats: "1", useAutoFormatting: "1", itemPrintTitles: "1", indent: "0", multipleFieldFilters: "0" }) };
	for (const k of [...(classic ? [] : ["gridDropZones"]), "compact", "compactData", "outline", "outlineData", "rowGrandTotals", "colGrandTotals"]) delete own[k];
	const tableOptions = {
		dataCaption: "Values", ...own, updatedVersion: "6", minRefreshableVersion: "3", createdVersion: "6",
		...(onRows ? { dataOnRows: "1" } : {}), ...(many && valuesAt < axis.length ? { dataPosition: String(valuesAt) } : {}),
		...(grandRow ? {} : { rowGrandTotals: "0" }), ...(grandCol ? {} : { colGrandTotals: "0" }),
		...(valuesForm === "compact" ? {} : { compact: "0", compactData: "0" }), ...(valuesForm === "tabular" ? {} : { outline: "1", outlineData: "1" }),
	};
	const pageCounts = pages.length ? ` rowPageCount="${pages.length}" colPageCount="1"` : "";
	const ref = `${spot(top, 1)}:${spot(lastRow, layout.width)}`;
	const defPath = freePath(pkg, "xl/pivotTables/pivotTable", ".xml");
	const timed = place?.timed ?? [], ids = Math.max(0, ...timed.map((x) => Number(/\sid="(\d+)"/.exec(x)?.[1] ?? 0)));
	const filterPart = spec.filters?.length || timed.length ? `<filters count="${(spec.filters?.length ?? 0) + timed.length}">${timed.join("")}${(spec.filters ?? []).map((f, i) => `<filter fld="${f.field}" type="${esc(f.type)}" evalOrder="-1" id="${ids + i + 1}"${f.measure === undefined ? "" : ` iMeasureFld="${f.measure}"`}${f.value1 === undefined ? "" : ` stringValue1="${escName(f.value1)}"`}${f.value2 === undefined ? "" : ` stringValue2="${escName(f.value2)}"`}>${f.auto}</filter>`).join("")}</filters>` : "";
	const defXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${NS_MAIN}" name="${escName(tableName)}" cacheId="${cacheId}"${attrsOf(tableOptions)}${captionAttrs}><location ref="${ref}" firstHeaderRow="${layout.firstHeaderRow}" firstDataRow="${layout.heads}" firstDataCol="${layout.labelCols}"${pageCounts}/><pivotFields count="${headings.length}">${headings.map((_, f) => pivotField(f)).join("")}</pivotFields>${rowPart}${colPart}${pagePart}<dataFields count="${spec.values.length}">${dataFields}</dataFields><pivotTableStyleInfo name="${esc(place?.style ?? "PivotStyleLight16")}"${styleOptions}/>${filterPart}${place?.extLst ?? ""}</pivotTableDefinition>`;
	if (filterPart && !passing) {
		// Laid out with everything first, to work out what its filters keep, then with just those.
		const keeps = filteredRecords(parseXml(defXml), parseXml((await pkg.read(cachePath))!), records, wb.date1904);
		if (typeof keeps === "string") throw new PivotError(`Ingot can't work out the pivot table's filters: ${keeps}. Change them in Excel.`);
		const at = new Map(records.map((rec, i) => [rec, i]));
		if (!keeps[0].length) { const one = new Set([at.get(kept[0]!)!]); return createPivot(data, asked, parseXml, serialize, place, [one, one]); }
		const nth = (recs: PivotRecord[]) => new Set(recs.flatMap((rec) => at.get(rec) ?? []));
		return createPivot(data, asked, parseXml, serialize, place, [nth(keeps[0]), nth(keeps[1])]);
	}
	pkg.zip.file(defPath, defXml);
	await addContentType(pkg, parseXml, serialize, defPath, "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml");
	const defRels = parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`);
	addRel(defRels, `${NS_REL}/pivotCacheDefinition`, relativeTarget(defPath, cachePath));
	pkg.zip.file(relsPath(defPath), serialize(defRels));
	const sheetPath = await pkg.sheetPath(sheetName);
	const sheetRelsName = relsPath(sheetPath);
	const sheetRels = parseXml((await pkg.read(sheetRelsName)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`);
	addRel(sheetRels, `${NS_REL}/pivotTable`, relativeTarget(sheetPath, defPath));
	pkg.zip.file(pkg.find(sheetRelsName) ?? sheetRelsName, serialize(sheetRels));
	bytes = await save(pkg.zip);

	bytes = await applyEdits(bytes, edits, parseXml, serialize);
	// The values' too: filling it in may move its rows, and their formats go with them.
	const under = wb.sheets.find((x) => x.name === sheetName);
	for (const [at, numFmt] of valueFormats) {
		const has = wb.styles?.[under?.cells.get(at)?.style ?? under?.blank?.get(at) ?? 0]?.fmt ?? "General";
		if (has === "General") looks.set(at, { change: { ...looks.get(at)?.change, numFmt } });
	}
	if (formats.size) bytes = await applyNumberFormats(bytes, sheetName, formats, parseXml, serialize);
	bytes = await applyCellFormats(bytes, sheetName, looks, parseXml, serialize);
	if (layout.merges.length) bytes = await pasteMerges(bytes, sheetName, mergesAt(layout, { r1: top + row0 - 1, c1: col0 }), true, parseXml, serialize);
	// Only this one: the workbook's others keep what they show until they're refreshed.
	const { bytes: filled, report } = await refreshPivots(bytes, parseXml, serialize, { only: defPath, sorted: !!spec.sorts?.some((s) => s.measure !== undefined && [...spec.rows, ...spec.cols].includes(s.field)) });
	if (report.skipped.length) throw new PivotError(`The new pivot table couldn't be worked out: ${report.skipped.join("; ")}.`);
	const now = report.relaid.length ? /<(?:\w+:)?location\b[^>]*?\sref="([^"]+)"/.exec((await (await JSZip.loadAsync(filled)).file(defPath)?.async("string")) ?? "")?.[1] : undefined;
	return { bytes: filled, sheet: sheetName, ref: now ?? ref, path: defPath };
}
