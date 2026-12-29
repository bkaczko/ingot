// A pivot table laid out again where it is, as Excel's Refresh does when its data has new items or combinations of
// items, or some no longer occur: its definition gets the new lines (and its cache the new items) and its cells move.
// Everything else in the file stays. Ingot does this only when laying out the lines the file has now gives exactly
// what the file and its cells have; any other pivot table is left with its rows and columns.
import { formatNumber } from "./format";
import { NO_ITEM, WORDS, keyOf, layoutPivot, lineText, order, orderDown, SUBTOTALS, subtotalsOf, withEmpty, sameNumber, secondsOf, carried } from "./pivot-layout";
import type { Layout, LayoutField, LayoutOptions, PivotLine, PivotWords, PivotForm } from "./pivot-layout";
import type { AxisRecords, PivotPlan, PivotRecord } from "./pivot-refresh";
import { coverage, formatAreas, formatChanges, formatsFit, looksFor, withoutFormats } from "./pivot-formats";
import type { PivotShape } from "./pivot-formats";
import { dropRules, pivotRules, rulePlaces, rulesFit } from "./pivot-rules";
import type { CellFormat, FormatChange, Rect } from "./styles";
import { colToIndex, escapeText, indexToCol, unescapeText } from "./xlsx";
import type { CellValue, ParseXml, Sheet, Workbook } from "./xlsx";

type El = Element;
const elements = (el: El | null | undefined): El[] => Array.from(el?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const num = (v: string | null | undefined, d = 0) => (v === null || v === undefined || v === "" ? d : Number(v));
const on = (v: string | null | undefined) => v === "1" || v === "true";
const off = (v: string | null | undefined) => v === "0" || v === "false";

export const rectOf = (ref: string): Rect | null => {
	const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref.trim());
	if (!m) return null;
	const c1 = colToIndex(m[1]!.toUpperCase()), r1 = Number(m[2]);
	return { r1, c1, r2: m[4] ? Number(m[4]) : r1, c2: m[3] ? colToIndex(m[3].toUpperCase()) : c1 };
};
const inside = (areas: Rect[], r: number, c: number) => areas.some((a) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2);

/** The cells of a pivot table's filters, `down` rows of them over the table and a blank row; what's beside them isn't its. */
export const pageCells = (table: Rect, down: number, across = 1): Rect[] => (down ? [{ r1: table.r1 - down - 1, c1: table.c1, r2: table.r1 - 2, c2: table.c1 + 3 * across - 2 }] : []);

/** The areas a pivot table's definition covers: the table, and its filters over it. */
export function pivotAreas(def: Document): Rect[] {
	const root = def.documentElement, loc = kid(root, "location"), where = rectOf(loc?.getAttribute("ref") ?? "");
	if (!where) return [];
	const across = Math.max(1, num(loc?.getAttribute("colPageCount"), 1) || 1);
	return [where, ...pageCells(where, Math.ceil(kids(kid(root, "pageFields"), "pageField").length / across), across)];
}

/** Why a pivot table can't take these cells: something is there that isn't its own (`old`), or another pivot table is. */
export function blocked(areas: Rect[], old: Rect[], sheet: Sheet, wb: Workbook, others: Rect[]): string | null {
	const move = "Move what's there, or the pivot table, first.";
	if (areas.some((a) => a.r2 > 1048576 || a.c2 > 16384)) return "The pivot table would grow past the end of the sheet.";
	for (const [ref, cell] of sheet.cells) {
		const m = /^([A-Z]+)(\d+)$/.exec(ref);
		if (!m || ((cell.value === null || cell.value === "") && !cell.formula)) continue;
		const r = Number(m[2]), c = colToIndex(m[1]!);
		if (inside(areas, r, c) && !inside(old, r, c)) return `The pivot table would grow over ${ref}, which isn't empty. ${move}`;
	}
	const over = (b: Rect) => areas.some((a) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2);
	const were = (b: Rect) => old.some((a) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2);
	if (others.some((b) => over(b) && !were(b))) return `The pivot table would grow over another pivot table. ${move}`;
	const table = (wb.tables ?? []).find((t) => { const b = t.sheet === sheet.name ? rectOf(t.ref) : null; return !!b && over(b) && !were(b); });
	if (table) return `The pivot table would grow over the table ${table.name}. ${move}`;
	if ((sheet.merges ?? []).some((b) => over(b) && !were(b))) return `The pivot table would grow over merged cells. ${move}`;
	return null;
}

/** A cache item as the cell value it stands for. */
export function itemValue(el: El | undefined, date1904: boolean): CellValue {
	const v = el?.getAttribute("v") ?? null;
	if (!el || v === null) return null;
	switch (el.localName) {
		case "n": return Number(v);
		case "b": return v === "1" || v === "true";
		case "d": {
			const t = Date.parse(`${v.replace(/Z$/, "")}Z`) / 86400000 + 25569 - (date1904 ? 1462 : 0);
			return t < 61 && !date1904 ? t - 1 : t;
		}
		default: return unescapeText(v);
	}
}

/** The attributes of a field's list of shared items (or of its values, when they aren't listed): what kinds it has. */
export function sharedAttrs(vals: CellValue[], list: boolean, count: number): [string, string][] {
	const blank = (v: CellValue) => v === null || v === "";
	const nums = vals.filter((v): v is number => typeof v === "number");
	const hasText = vals.some((v) => typeof v === "string" && v !== ""), hasBool = vals.some((v) => typeof v === "boolean"), hasBlank = vals.some(blank);
	const out: [string, string][] = [];
	// Blanks make a field "semi-mixed" in Excel's terms.
	if (!hasText && !hasBool) out.push(...(hasBlank ? [] : [["containsSemiMixedTypes", "0"] as [string, string]]), ["containsString", "0"]);
	if (nums.length && (hasText || hasBool)) out.push(["containsMixedTypes", "1"]);
	if (nums.length) {
		out.push(["containsNumber", "1"]);
		if (nums.every(Number.isInteger)) out.push(["containsInteger", "1"]);
		out.push(["minValue", String(nums.reduce((a, b) => Math.min(a, b)))], ["maxValue", String(nums.reduce((a, b) => Math.max(a, b)))]);
	}
	if (hasBlank) out.push(["containsBlank", "1"]);
	if (list) out.push(["count", String(count)]);
	// Text longer than a cell of an older Excel held is marked, as Excel marks it.
	if (vals.some((v) => typeof v === "string" && v.length > 255)) out.push(["longText", "1"]);
	return out;
}

/** What a pivot table's definition says of its layout. */
interface Shape { opts: LayoutOptions; rowOrder: number[]; colOrder: number[]; items: El[][]; rows: PivotLine[]; cols: PivotLine[]; byValue: Map<number, { d: number; down: boolean; at: { f: number; x: string }[] }> }

const ERROR = /^#(N\/A|[A-Z]+[!?]|DIV\/0!|GETTING_DATA)$/;
/** A date's format for a field's items in a total's label ("1/5/2026 Total"), and Excel's words, learnt from the cells. */
interface Learnt { words: PivotWords; blank: string; fmt: Map<number, string>; errors: Map<string, string> }

const itemsOf = (pf: El | undefined) => kids(kid(pf, "items"), "item");
const cacheItems = (cf: El | undefined) => { const g = elements(kid(kid(cf, "fieldGroup"), "groupItems")); return g.length ? g : elements(kid(cf, "sharedItems")); };
const nameOf = (el: El | undefined, a: string) => { const v = el?.getAttribute(a) ?? null; return v === null ? null : unescapeText(v); };

function linesOf(root: El, list: string, fields: number[]): PivotLine[] {
	const values = fields.indexOf(-2), prev: number[] = [];
	return kids(kid(root, list), "i").map((i, n) => {
		const said = i.getAttribute("t") ?? "data", fn = said in SUBTOTALS ? said : undefined, t = (fn ? "default" : said) as PivotLine["t"];
		const now = [...carried(prev, num(i.getAttribute("r"))), ...kids(i, "x").map((x) => num(x.getAttribute("v")))];
		let d = num(i.getAttribute("i"));
		if (t === "grand") return { path: [], t, d, at: [] };
		if (fields.length === 1 && values === 0 && !now.length) now.push(n);
		prev.splice(0, prev.length, ...now);
		// A blank row doesn't say which value it's under.
		if (t === "blank") return { path: now.filter((x, k) => k !== values && x !== NO_ITEM), t, d: 0, at: now };
		if (values >= 0 && now.length > values && now[values] !== NO_ITEM) d = now[values]!;
		return { path: fn && now[0] === NO_ITEM ? [] : values >= 0 ? now.filter((x, k) => k !== values && x !== NO_ITEM) : now, t, d, at: now, ...(fn ? { fn } : {}), ...(values >= 0 && (now.length > values || t === "default") ? { v: true } : {}) };
	});
}

/** What a field is sorted by: the value (by its place among them), for which items of the fields across from it. */
export function sortedBy(scope: El): { d: number; at: { f: number; k: number }[] } | null {
	let d: number | null = null;
	const at: { f: number; k: number }[] = [];
	for (const r of Array.from(scope.getElementsByTagNameNS("*", "reference"))) {
		const xs = kids(r, "x"), f = num(r.getAttribute("field"), -1);
		if (xs.length !== 1 || f < 0) return null;
		const k = num(xs[0]!.getAttribute("v"));
		if (f !== 4294967294) at.push({ f, k });
		else if (d === null) d = k;
		else return null;
	}
	return d === null ? null : { d, at };
}

/** Whether the sheet has the page breaks a pivot table's fields ask for after their items, which Ingot doesn't move (Excel
 *  for the web saves none). */
export const breaksPages = (root: El, sheet?: Document): boolean => itemBreaks(root) && Array.from(sheet?.getElementsByTagNameNS("*", "brk") ?? []).some((b) => on(b.getAttribute("pt")));
export const itemBreaks = (root: El): boolean => kids(kid(root, "pivotFields"), "pivotField").some((pf) => on(pf.getAttribute("insertPageBreak")));

/** Groups that are gone, still listed for the cells that show them until the pivot table is laid out again. */
export const SPARE = new WeakSet<El>();
/** Items a pivot table has been given that its cells don't show yet. */
export const AHEAD = new WeakSet<El>();
export const itemsOfField = (def: Document, f: number): El[] => { const pf = kids(kid(def.documentElement, "pivotFields"), "pivotField")[f]; return pf ? itemsOf(pf) : []; };

/** `bare`: whether the rows, and the columns, are without their grand total though it's on, as the file has them when not given. */
function shapeOf(def: Document, cache: Document, learnt: Learnt, date1904: boolean, bare?: [boolean, boolean]): Shape | string {
	const root = def.documentElement, loc = kid(root, "location");
	const pivotFields = kids(kid(root, "pivotFields"), "pivotField"), cacheFields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	const rowAll = kids(kid(root, "rowFields"), "field").map((f) => num(f.getAttribute("x"))), colAll = kids(kid(root, "colFields"), "field").map((f) => num(f.getAttribute("x")));
	const rowOrder = rowAll.filter((f) => f >= 0), colOrder = colAll.filter((f) => f >= 0);
	const data = kids(kid(root, "dataFields"), "dataField");
	const onRows = rowAll.includes(-2), valuesAt = (onRows ? rowAll : colAll).indexOf(-2);
	if (data.length > 1 !== valuesAt >= 0 || (onRows && colAll.includes(-2))) return "its values can't be read";
	const items = pivotFields.map(itemsOf);
	const formOf = (f: number) => (off(pivotFields[f]?.getAttribute("outline")) ? "tabular" : off(pivotFields[f]?.getAttribute("compact")) ? "outline" : "compact");
	for (const f of [...rowOrder, ...colOrder]) {
		const pf = pivotFields[f];
		if (!pf) return "its fields can't be read";
	}
	// Fields sorted by a value (its total for each item, over the whole pivot table).
	const byValue: Shape["byValue"] = new Map();
	for (const f of [...rowOrder, ...colOrder]) {
		const scope = kid(pivotFields[f], "autoSortScope");
		if (!scope) continue;
		const by = sortedBy(scope), across = rowOrder.includes(f) ? colOrder : rowOrder;
		if (!by || by.d >= data.length || by.at.some((x) => !across.includes(x.f) || !items[x.f]?.[x.k]?.getAttribute("x"))) return "it's sorted in a way Ingot can't read";
		byValue.set(f, { d: by.d, down: pivotFields[f]!.getAttribute("sortType") === "descending", at: by.at.map((x) => ({ f: x.f, x: items[x.f]![x.k]!.getAttribute("x")! })) });
	}
	const forms = new Set(rowOrder.map(formOf));
	const rows = linesOf(root, "rowItems", rowAll), cols = linesOf(root, "colItems", colAll);
	/** Whether an item has no line though its field shows those with no data: a filter left it out until now, or it's gone
	 *  from the data and its table's fields were changed since. The first gets one when it's laid out again. */
	const unseen = (f: number, k: number) => { const L = rowOrder.indexOf(f), at = L >= 0 ? L : colOrder.indexOf(f); return (!bare || on(items[f]![k]!.getAttribute("m"))) && !(L >= 0 ? rows : cols).some((l) => l.path[at] === k); };
	const field = (f: number): LayoutField => {
		const pf = pivotFields[f]!, fns = subtotalsOf((a) => pf.getAttribute(a)), shared = cacheItems(cacheFields[f]), els = items[f]!.map((it) => ({ own: nameOf(it, "n"), el: shared[num(it.getAttribute("x"), -1)] }));
		const label = (k: number): CellValue => { const it = els[k]; return it?.own ?? (it?.el?.localName === "m" || !it?.el ? learnt.blank : it.el.localName === "e" ? learnt.errors.get(it.el.getAttribute("v") ?? "") ?? itemValue(it.el, date1904) : itemValue(it.el, date1904)); };
		return {
			name: nameOf(pf, "name") ?? nameOf(cacheFields[f], "name") ?? "",
			label, closed: (k) => off(items[f]![k]?.getAttribute("sd")),
			text: (k) => { const v = label(k), fmt = learnt.fmt.get(f); return typeof v === "number" && fmt ? formatNumber(v, fmt, date1904) : typeof v === "boolean" ? String(v).toUpperCase() : String(v); },
			subtotal: !!fns.length || !off(pf.getAttribute("defaultSubtotal")), top: !off(pf.getAttribute("subtotalTop")) && fns.length < 2, ...(fns.length ? { fns } : {}),
			// With filters, those with no data have lines of their own already, where they pass.
			all: !off(pf.getAttribute("showAll")) && !kid(root, "filters"), list: items[f]!.flatMap((it, k) => (it.getAttribute("x") !== null && !on(it.getAttribute("h")) && !(bare ? els[k]!.el && SPARE.has(els[k]!.el) : AHEAD.has(it)) && !unseen(f, k) ? [k] : [])), blank: on(pf.getAttribute("insertBlankRow")),
			fill: Array.from(pf.getElementsByTagNameNS("*", "pivotField")).some((x) => on(x.getAttribute("fillDownLabels"))),
		};
	};
	// A collapsed item is a line without the items inside it.
	const leaves = (lines: PivotLine[], order: number[]) => lines.filter((l) => l.t === "data" && l.path.length > 0 && (l.path.length === order.length || off(items[order[l.path.length - 1]!]?.[l.path.at(-1)!]?.getAttribute("sd")))).map((l) => l.path);
	const opts: LayoutOptions = {
		form: (on(root.getAttribute("gridDropZones")) ? undefined : [...forms][0]) ?? (off(root.getAttribute("compact")) ? (on(root.getAttribute("outline")) ? "outline" : "tabular") : "compact"), colCompact: pivotFields.some((pf) => !off(pf.getAttribute("compact"))), rows: rowOrder.map((f) => ({ ...field(f), form: formOf(f) })), cols: colOrder.map(field),
		rowLeaves: leaves(rows, rowOrder), colLeaves: leaves(cols, colOrder), values: data.map((d) => nameOf(d, "name") ?? nameOf(cacheFields[num(d.getAttribute("fld"))], "name") ?? ""),
		grandRow: !off(root.getAttribute("rowGrandTotals")) && !(bare ? bare[0] : rowOrder.length && !rows.length), grandCol: !off(root.getAttribute("colGrandTotals")) && !(bare ? bare[1] : colOrder.length && !cols.length), headers: !off(root.getAttribute("showHeaders")),
		valuesRow: loc?.getAttribute("firstHeaderRow") !== "0", classic: on(root.getAttribute("gridDropZones")), merge: on(root.getAttribute("mergeItem")), ...(valuesAt >= 0 ? { valuesOnRows: onRows, valuesAt, valuesForm: valuesFormOf(root) } : {}), words: learnt.words,
	};
	// Items sorted by a value are in the order the file has them.
	for (const [fields, order, lines] of [[opts.rows, rowOrder, rows], [opts.cols, colOrder, cols]] as const) {
		const at = new Map<string, number>();
		lines.forEach((l, i) => l.path.forEach((_, L) => { const k = l.path.slice(0, L + 1).join(","); if (!at.has(k)) at.set(k, i); }));
		order.forEach((f, L) => { if (byValue.has(f)) fields[L]!.rank = (path) => at.get(path.join(",")) ?? -1; });
	}
	return { opts, rowOrder, colOrder, items, rows, cols, byValue };
}

/** A pivot table as it's laid out now, checked: the lines in its definition and the headings in its cells are just what
 *  laying it out gives. */
export interface ReadLayout { shape: Shape; layout: Layout; where: Rect; learnt: Learnt }
/** What the formats kept with it go by. */
export const shapeFor = ({ shape, layout }: { shape: Shape; layout: Layout }): PivotShape => ({
	layout, rowOrder: shape.rowOrder, colOrder: shape.colOrder, ...((shape.rowOrder.length && !shape.opts.rowLeaves.length) || (shape.colOrder.length && !shape.opts.colLeaves.length) ? { emptied: true } : {}), compact: layout.labelCols <= 1 && shape.opts.form === "compact", colCompact: shape.opts.colCompact,
	...(shape.opts.valuesOnRows && shape.opts.values.length > 1 ? { valuesAt: shape.opts.valuesAt ?? shape.rowOrder.length } : {}),
});

/** A layout's merged cells on the sheet. */
export const mergesAt = (l: Layout, at: { r1: number; c1: number }): Rect[] => l.merges.map((m) => ({ r1: at.r1 + m.r1 - 1, c1: at.c1 + m.c1 - 1, r2: at.r1 + m.r2 - 1, c2: at.c1 + m.c2 - 1 }));

/** The form the values have among the row fields. */
export const valuesFormOf = (root: El): PivotForm => (!on(root.getAttribute("outlineData")) ? "tabular" : off(root.getAttribute("compactData")) ? "outline" : "compact");

const onlyCalcsCompact = (root: El, cache: Document) => {
	const calcs = kids(kid(cache.documentElement, "cacheFields"), "cacheField").map((cf) => cf.getAttribute("formula") !== null);
	return kids(kid(root, "pivotFields"), "pivotField").every((pf, f) => off(pf.getAttribute("compact")) || calcs[f]);
};
/** Whether a pivot table has a filter that can leave it nothing: by label or value, on items by hand or by a slicer, or over
 *  the table. */
export const narrowed = (root: El): boolean => !!kid(root, "filters") || kids(kid(root, "pageFields"), "pageField").some((p) => p.getAttribute("item") !== null) ||
	kids(kid(root, "pivotFields"), "pivotField").some((pf) => kids(kid(pf, "items"), "item").some((it) => on(it.getAttribute("h"))));

export function readLayout(def: Document, cache: Document, sheet: Sheet, styles: Workbook["styles"], date1904: boolean): ReadLayout | string {
	const root = def.documentElement, loc = kid(root, "location"), where = rectOf(loc?.getAttribute("ref") ?? "");
	if (!loc || !where) return "its place on the sheet can't be read";
	const learnt: Learnt = {
		words: { ...WORDS, values: nameOf(root, "dataCaption") ?? WORDS.values, grand: nameOf(root, "grandTotalCaption") ?? WORDS.grand, row: nameOf(root, "rowHeaderCaption") ?? WORDS.row, col: nameOf(root, "colHeaderCaption") ?? WORDS.col },
		blank: "(blank)", fmt: new Map(), errors: new Map(),
	};
	const cellAt = (r: number, c: number) => sheet.cells.get(`${indexToCol(where.c1 + c - 1)}${where.r1 + r - 1}`);
	// A date's label can have the part of a second its item in the cache doesn't.
	const same = (a: CellValue, b: CellValue, date: boolean) => (typeof a === "number" && typeof b === "number" ? sameNumber(a, b) || (date && Math.abs(a - b) * 86400 < 0.51) : ((a ?? "") === "" && (b ?? "") === "") || (typeof a === "number") === (typeof b === "number") && String(a).toLowerCase() === String(b).toLowerCase());
	const dates = new Set(kids(kid(cache.documentElement, "cacheFields"), "cacheField").flatMap((cf, f) => (kid(kid(cf, "sharedItems"), "d") ? [f] : [])));
	const odd = "its rows and columns aren't laid out as Ingot lays them out";
	// Once to learn the words Excel has in its own language, and once to check.
	for (let pass = 0; ; pass++) {
		const shape = shapeOf(def, cache, learnt, date1904);
		if (typeof shape === "string") return shape;
		// Up to 0.3.6 Ingot named the fields over a tabular table with a calculated field, whose own field it left compact.
		if (shape.opts.colCompact && onlyCalcsCompact(root, cache)) {
			const named = layoutPivot({ ...shape.opts, colCompact: false });
			if (typeof named !== "string" && named.cells.filter((c) => c.r <= named.heads && !c.item && !c.word).every((c) => same(c.value, cellAt(c.r, c.c)?.value ?? null, false))) shape.opts.colCompact = false;
		}
		const layout = layoutPivot(shape.opts);
		if (typeof layout === "string") return layout;
		const lines = (ls: PivotLine[]) => ls.map(lineText).join(";");
		// Without any rows or columns its filters left nothing.
		const emptied = (shape.rowOrder.length > 0 && !shape.opts.rowLeaves.length) || (shape.colOrder.length > 0 && !shape.opts.colLeaves.length);
		if ((emptied && !narrowed(root)) || lines(layout.rows) !== lines(shape.rows) || lines(layout.cols) !== lines(shape.cols)) return odd;
		if (layout.height !== where.r2 - where.r1 + 1 || layout.width !== where.c2 - where.c1 + 1) return odd;
		if (num(loc.getAttribute("firstHeaderRow")) !== layout.firstHeaderRow || num(loc.getAttribute("firstDataRow")) !== layout.heads || num(loc.getAttribute("firstDataCol")) !== layout.labelCols) return odd;
		let learning = false;
		const seen = new Set<string>();
		for (const cell of layout.cells) {
			const has = cellAt(cell.r, cell.c), value = has?.value ?? null;
			seen.add(`${cell.r},${cell.c}`);
			if (cell.item && typeof value === "number") {
				const f = (cell.item.axis === "row" ? shape.rowOrder : shape.colOrder)[cell.item.level]!, fmt = styles?.[has?.style ?? 0]?.fmt;
				if (fmt && fmt !== "General" && !learnt.fmt.has(f)) { learnt.fmt.set(f, fmt); learning = true; }
			}
			const field = cell.item && (cell.item.axis === "row" ? shape.rowOrder : shape.colOrder)[cell.item.level]!;
			if (same(cell.value, value, field !== undefined && dates.has(field))) continue;
			if (pass > 0 || typeof value !== "string" || !value) { if (pass === 0 && learning) continue; return odd; }
			const w = cell.word;
			if (w === "total" || w === "grandOf") {
				const at = value.indexOf(cell.of!);
				if (at < 0) { learning = true; continue; }
				learnt.words = { ...learnt.words, [w]: [value.slice(0, at), value.slice(at + cell.of!.length)] };
			} else if (w) learnt.words = { ...learnt.words, [w]: value };
			else if (cell.item && cell.value === learnt.blank) learnt.blank = value;
			// An error's name (#N/A) is in the file's language too.
			else if (cell.item && typeof cell.value === "string" && ERROR.test(cell.value) && value.startsWith("#") && !learnt.errors.has(cell.value)) learnt.errors.set(cell.value, value);
			// A total named after a date, shown as just learnt: the next pass checks it.
			else if (cell.item || !learnt.fmt.size) return odd;
			learning = true;
		}
		for (let r = 1; r <= layout.height; r++) for (let c = 1; c <= (r <= layout.heads ? layout.width : layout.labelCols); c++) {
			const v = cellAt(r, c)?.value ?? null;
			if (v !== null && v !== "" && !seen.has(`${r},${c}`)) return odd;
		}
		if (shape.opts.merge) {
			const text = (ms: Rect[]) => ms.map((m) => [m.r1, m.c1, m.r2, m.c2].join()).sort().join(";"), here = (sheet.merges ?? []).filter((m) => m.r1 <= where.r2 && m.r2 >= where.r1 && m.c1 <= where.c2 && m.c2 >= where.c1);
			if (text(here) !== text(mergesAt(layout, where))) return "its labels aren't merged as Excel merges them";
		}
		if (!learning || pass > 0) return { shape, layout, where, learnt };
	}
}

/** A pivot field's list with items added: each where the field's sort puts it (`byPlace`: where the cache lists it, as
 *  groups of dates go), or at the end when it has none; whatever names an item by its place in the list (lines, filters' picks, formats) follows. */
export function addItems(def: Document, f: number, added: number[], values: CellValue[], byPlace: boolean | ((x: number) => number) = false): void {
	const place = typeof byPlace === "function" ? byPlace : (x: number) => x;
	const root = def.documentElement, pf = kids(kid(root, "pivotFields"), "pivotField")[f], list = kid(pf, "items");
	if (!pf || !list) return;
	const real = itemsOf(pf).filter((it) => it.getAttribute("x") !== null && !it.getAttribute("t"));
	const old = itemsOf(pf);
	const have = new Set(real.map((it) => num(it.getAttribute("x"))));
	const valueOf = (it: El) => (byPlace ? place(num(it.getAttribute("x"))) : null) ?? nameOf(it, "n") ?? values[num(it.getAttribute("x"))] ?? null;
	const type = pf.getAttribute("sortType");
	// A field sorted by a value lists its items A to Z.
	const cmp = type === "descending" && !kid(pf, "autoSortScope") ? orderDown : order;
	// With no sort saved, Excel puts new items last, even when the ones there are in order. Groups of dates go in time's.
	const byHand = type !== "ascending" && type !== "descending" && (!byPlace || real.some((it, i) => i > 0 && order(valueOf(real[i - 1]!), valueOf(it)) > 0));
	// A filter on the field leaves new items out, unless it's set to take them in.
	const hide = real.some((it) => on(it.getAttribute("h"))) && !on(pf.getAttribute("includeNewItemsInFilter"));
	const end = old.find((it) => it.getAttribute("t")) ?? null;
	const now = real.map((it) => ({ it, v: valueOf(it) }));
	for (const x of added) {
		if (have.has(x)) continue;
		const it = def.createElementNS(root.namespaceURI, "item");
		AHEAD.add(it);
		if (hide) it.setAttribute("h", "1");
		it.setAttribute("x", String(x));
		const v = byPlace ? place(x) : values[x] ?? null;
		const at = byHand ? -1 : now.findIndex((o) => cmp(o.v, v) > 0);
		list.insertBefore(it, at < 0 ? end : now[at]!.it);
		now.splice(at < 0 ? now.length : at, 0, { it, v });
	}
	follow(def, f, old);
}

/** Takes a field's items from place `n` in the cache on out of its list. */
export function dropItems(def: Document, f: number, n: number): void {
	const pf = kids(kid(def.documentElement, "pivotFields"), "pivotField")[f], list = kid(pf, "items");
	if (!pf || !list) return;
	const old = itemsOf(pf), out = old.filter((it) => num(it.getAttribute("x"), -1) >= n);
	if (!out.length) return;
	for (const it of out) list.removeChild(it);
	follow(def, f, old);
}

/** Whether the item picked in a pivot table's filter by field `f` is one of those `of` the cache's list. */
export function pickedItem(def: Document, f: number, of: (x: number) => boolean): boolean {
	const root = def.documentElement, pf = kids(kid(root, "pivotFields"), "pivotField")[f], items = pf ? itemsOf(pf) : [];
	return kids(kid(root, "pageFields"), "pageField").some((p) => num(p.getAttribute("fld")) === f && p.getAttribute("item") !== null && of(num(items[num(p.getAttribute("item"))]?.getAttribute("x"), -1)));
}

/** Whether a filter, a "show values as", a sort or a format goes by one of a field's items `gone` from the cache's list. */
export function usesItem(def: Document, f: number, gone: (x: number) => boolean): boolean {
	const root = def.documentElement, pf = kids(kid(root, "pivotFields"), "pivotField")[f], old = pf ? itemsOf(pf) : [];
	const is = (place: string | null) => place !== null && gone(num(old[num(place)]?.getAttribute("x"), -1));
	return pickedItem(def, f, gone) ||
		kids(kid(root, "dataFields"), "dataField").some((d) => !!d.getAttribute("showDataAs") && num(d.getAttribute("baseField")) === f && is(d.getAttribute("baseItem"))) ||
		Array.from(def.getElementsByTagNameNS("*", "reference")).some((r) => r.getAttribute("field") === String(f) && kids(r, "x").some((x) => is(x.getAttribute("v") ?? "0")));
}

/** Has whatever names a field's items by their places in its list (`old`) name them by the places they have now. */
function follow(def: Document, f: number, old: El[]): void {
	const root = def.documentElement, pf = kids(kid(root, "pivotFields"), "pivotField")[f]!, after = itemsOf(pf);
	kid(pf, "items")!.setAttribute("count", String(after.length));
	const moved = (v: string | null, d = 0) => { const it = old[num(v, d)]; return it ? String(Math.max(0, after.indexOf(it))) : v; };
	const setPlace = (el: El, a: string, first = false) => { const v = moved(el.getAttribute(a)); if (v === null) return; if (first && v === "0") el.removeAttribute(a); else el.setAttribute(a, v); };
	for (const [fields, lines] of [["rowFields", "rowItems"], ["colFields", "colItems"]] as const) {
		const at = kids(kid(root, fields), "field").findIndex((x) => num(x.getAttribute("x")) === f);
		if (at < 0) continue;
		for (const i of kids(kid(root, lines), "i")) {
			if (i.getAttribute("t") === "grand") continue;
			const x = kids(i, "x")[at - num(i.getAttribute("r"))];
			if (x && at >= num(i.getAttribute("r"))) setPlace(x, "v", true);
		}
	}
	for (const p of kids(kid(root, "pageFields"), "pageField")) if (num(p.getAttribute("fld")) === f && p.getAttribute("item") !== null) setPlace(p, "item");
	for (const d of kids(kid(root, "dataFields"), "dataField")) if (num(d.getAttribute("baseField")) === f && d.getAttribute("baseItem") !== null && num(d.getAttribute("baseItem")) < old.length) setPlace(d, "baseItem");
	for (const ref of Array.from(def.getElementsByTagNameNS("*", "reference"))) if (ref.getAttribute("field") === String(f)) for (const x of kids(ref, "x")) setPlace(x, "v");
}

/** A date's cell value as the cache writes it. */
const isoOf = (serial: number, date1904: boolean) => new Date(secondsOf(serial, date1904) * 1000).toISOString().slice(0, 19);

export interface Relaid {
	/** Each cell it takes or leaves, with its heading (null for a value, still to be worked out) and format. */
	cells: Map<string, { value: CellValue; style: number }>;
	areas: Rect[];
	/** Items new to the cache, by field: their places in its lists. */
	added: Map<number, number[]>;
	/** The formats kept with it, for the cells they're on now. */
	formats?: Map<string, CellFormat>;
	/** Where the conditional formatting kept with it goes, by its priority. */
	rules?: Map<string, string>;
	/** Its merged labels: the area they're taken from, and where they go. */
	merges?: { from: Rect; to: Rect[] };
	/** Nothing to move: its lines are the ones it has. */
	same: boolean;
}

/**
 * Lays a pivot table out again for the records it summarises now (`recs`, those its filters keep; `lines`, those with a row line and those with a column line), changing its
 * definition and cache in place. `sharing`: the definitions of other pivot tables on the same cache, whose lists get the
 * new items too. Returns why when it can't be, with `over` when it's what's in the cells it would take.
 */
export function relayPivot(o: { def: Document; cache: Document; plan: PivotPlan; recs: PivotRecord[]; lines: AxisRecords; bare: [boolean, boolean]; dates: () => Map<number, string>; numFmt: (id: number) => string | undefined; sheet: Sheet; wb: Workbook; others: Rect[]; sharing: Document[]; total: (d: number, recs: PivotRecord[]) => CellValue; parseXml: ParseXml; dxfs?: Element[]; sheetDoc?: Document; renamed?: Map<El, string>; grew?: boolean }): Relaid | { why: string; over?: boolean } {
	const { def, cache, plan, recs, sheet, wb } = o, date1904 = wb.date1904;
	const root = def.documentElement;
	// Groups named otherwise now are still in the cells by the names they had.
	const names = [...(o.renamed ?? [])].map(([el, was]) => ({ el, was, now: el.getAttribute("v") ?? "" }));
	for (const n of names) n.el.setAttribute("v", n.was);
	const read = readLayout(def, cache, sheet, wb.styles, date1904);
	for (const n of names) n.el.setAttribute("v", n.now);
	if (typeof read === "string") return { why: read };
	const { shape, layout, where, learnt } = read;
	if (breaksPages(root, o.sheetDoc)) return { why: "it has page breaks after items" };
	const rules = pivotRules(root);
	if (!rules || (rules.length && !(o.sheetDoc && rulesFit(rules, o.sheetDoc, shapeFor(read), where)))) return { why: "it has conditional formats of its own" };
	const cacheFields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	// The formats kept with it, where Ingot reads them as Excel does.
	const areasWas = o.dxfs ? formatAreas(root) : null, looks = areasWas?.length ? looksFor(areasWas, o.dxfs!, wb.dxfs) : null;
	const lookAt = (r: number, c: number) => { const ref = `${indexToCol(where.c1 + c - 1)}${where.r1 + r - 1}`; return wb.styles?.[sheet.cells.get(ref)?.style ?? sheet.blank?.get(ref) ?? 0]; };
	const kept = areasWas && looks && formatsFit(areasWas, looks, shapeFor(read), lookAt) ? { cover: coverage(areasWas, shapeFor(read)), looks } : null;

	// Each record's items, those the cache doesn't list added to it.
	const added = new Map<number, number[]>(), fresh = new Map<number, { v: CellValue; error: boolean }[]>();
	const memo = new Map<string, number>();
	let why = "";
	const datedMemo = new Map<number, boolean>();
	const dated = (f: number) => { if (!datedMemo.has(f)) datedMemo.set(f, !!kid(kid(cacheFields[f], "sharedItems"), "d")); return datedMemo.get(f)!; };
	const placeOf = (f: number, rec: PivotRecord): number => {
		const from = plan.from[f]!, v = rec[from] ?? null, error = !!rec.errors?.has(from);
		const key = `${f}|${v === "" ? "empty text" : typeof v === "number" && dated(f) ? secondsOf(v, date1904) : keyOf(v, error)}`;
		const had = memo.get(key);
		if (had !== undefined) return had;
		const known = plan.axes.get(f) ?? [];
		let x = known.findIndex((it) => plan.is(f, rec, it));
		const group = kid(cacheFields[f], "fieldGroup"), range = kid(group, "rangePr");
		// Numbers past the ends of their groups, when Excel sets the ends itself: it groups them again.
		if (range && (range.getAttribute("groupBy") ?? "range") === "range" && typeof v === "number") {
			if ((!off(range.getAttribute("autoStart")) && v < num(range.getAttribute("startNum"))) || (!off(range.getAttribute("autoEnd")) && v > num(range.getAttribute("endNum")))) why ||= "its groups would change";
		}
		if (x < 0) {
			if (group || cacheFields.some((cf) => num(kid(cf, "fieldGroup")?.getAttribute("base"), -1) === f)) why ||= "its groups would change";
			const list = fresh.get(f) ?? [];
			fresh.set(f, list);
			// Empty cells and those with empty text are one item, unless the cache tells them apart.
			const has = v === "" || v === null ? list.findIndex((it) => it.v === null) : -1;
			x = known.length + (has >= 0 ? has : list.length);
			if (has < 0) list.push({ v: v === "" ? null : v, error });
		}
		memo.set(key, x);
		return x;
	};
	const rowX = o.lines[0].map((rec) => shape.rowOrder.map((f) => placeOf(f, rec))), colX = o.lines[1].map((rec) => shape.colOrder.map((f) => placeOf(f, rec)));
	if (why) return { why };
	// Rows or columns that had none have no cell to tell how their dates are shown: the source's do.
	const refilled = ([[shape.rowOrder, shape.opts.rowLeaves, rowX], [shape.colOrder, shape.opts.colLeaves, colX]] as const).flatMap(([order, was, xs]) => (!was.length && xs.length ? order : []));
	const dates = refilled.length ? o.dates() : null;
	if (refilled.some((f) => kid(kid(cacheFields[f], "sharedItems"), "d") && !dates!.has(f))) return { why: "the format of its dates can't be read" };
	for (const f of refilled) if (dates!.has(f) && !learnt.fmt.has(f)) learnt.fmt.set(f, dates!.get(f)!);
	for (const [f, list] of fresh) {
		const shared = kid(cacheFields[f], "sharedItems");
		if (!shared) return { why: "its items can't be read" };
		const before = elements(shared), dates = before.some((e) => e.localName === "d");
		if (dates && list.some(({ v }) => v !== null && typeof v !== "number")) return { why: "a field of dates has other values now" };
		const start = before.length;
		for (const { v, error } of list) {
			const kind = v === null ? "m" : typeof v === "number" ? (dates ? "d" : "n") : typeof v === "boolean" ? "b" : error ? "e" : "s";
			const el = cache.createElementNS(cache.documentElement.namespaceURI, kind);
			if (v !== null) el.setAttribute("v", kind === "d" ? isoOf(v as number, date1904) : typeof v === "boolean" ? (v ? "1" : "0") : typeof v === "string" ? escapeText(v) : String(v));
			shared.appendChild(el);
		}
		const all = elements(shared), values = all.map((e) => itemValue(e, date1904));
		if (dates) {
			shared.setAttribute("count", String(all.length));
			if (list.some(({ v }) => v === null)) { shared.setAttribute("containsBlank", "1"); shared.removeAttribute("containsSemiMixedTypes"); }
			const days = all.filter((e) => e.localName === "d").map((e) => e.getAttribute("v")!).sort();
			if (days[0]! < (shared.getAttribute("minDate") ?? "")) shared.setAttribute("minDate", days[0]!);
			// Excel ends whole days at the day after the last.
			const last = days.at(-1)!, end = /T00:00:00$/.test(last) ? new Date(Date.parse(`${last}Z`) + 86400000).toISOString().slice(0, 19) : last;
			if (end > (shared.getAttribute("maxDate") ?? "9")) shared.setAttribute("maxDate", end);
		} else {
			for (const a of Array.from(shared.attributes)) if (/^(contains|m(in|ax)Value|count|longText)/.test(a.name)) shared.removeAttribute(a.name);
			for (const [k, v] of sharedAttrs(values, true, all.length)) shared.setAttribute(k, v);
		}
		added.set(f, list.map((_, i) => start + i));
		for (const d of [def, ...o.sharing]) addItems(d, f, added.get(f)!, values);
	}

	// The lines the data has now.
	const now = shapeOf(def, cache, learnt, date1904, o.bare);
	if (typeof now === "string") return { why: now };
	const places = now.items.map((its) => new Map(its.map((it, k) => [it.getAttribute("x"), k])));
	const pathsOf = (fields: number[], xs: number[][]) => xs.map((path) => path.map((x, L) => places[fields[L]!]!.get(String(x)) ?? -1));
	const rowLeaves = pathsOf(now.rowOrder, rowX), colLeaves = now.colOrder.length ? pathsOf(now.colOrder, colX) : [];
	if ([...rowLeaves, ...colLeaves].some((p) => p.includes(-1))) return { why: "its items can't be read" };
	// An item that was gone from the data and is back isn't marked as gone.
	[...now.rowOrder, ...now.colOrder].forEach((f, i) => {
		const shared = cacheItems(cacheFields[f]), row = i < now.rowOrder.length, had = o.lines[row ? 0 : 1];
		for (const k of new Set((row ? rowLeaves : colLeaves).filter((_, n) => !had[n]!.empty).map((p) => p[row ? i : i - now.rowOrder.length]!))) {
			const it = now.items[f]![k]!;
			it.removeAttribute("m");
			shared[num(it.getAttribute("x"))]?.removeAttribute("u");
		}
	});
	// Fields sorted by a value: the items beside each other by their totals now, those with the same one as they were.
	const counted = new Set(recs);
	for (const [fields, order, leaves] of [[now.opts.rows, now.rowOrder, rowLeaves], [now.opts.cols, now.colOrder, colLeaves]] as const) for (const [L, f] of order.entries()) {
		const by = now.byValue.get(f), was = fields[L]!.rank;
		if (!by || !was) continue;
		const groups = new Map<string, { path: number[]; recs: PivotRecord[] }>();
		// By one item's values: only its records count, and an item without any is a 0 among the others, as in Excel.
		const across = order === now.rowOrder ? now.colOrder : now.rowOrder, side = order === now.rowOrder ? 0 : 1, xs = side ? rowX : colX;
		const beside = by.at.length ? new Map(o.lines[side ? 0 : 1].map((rec, i) => [rec, xs[i]!])) : null;
		const counts = (rec: PivotRecord) => counted.has(rec) && by.at.every((x) => String(beside!.get(rec)?.[across.indexOf(x.f)]) === x.x);
		leaves.forEach((leaf, i) => {
			const path = leaf.slice(0, L + 1), key = path.join(","), g = groups.get(key) ?? { path, recs: [] };
			const rec = o.lines[side][i]!;
			if (counts(rec)) g.recs.push(rec);
			groups.set(key, g);
		});
		for (const leaf of withEmpty(leaves, fields)) { const path = leaf.slice(0, L + 1); if (!groups.has(path.join(","))) groups.set(path.join(","), { path, recs: [] }); }
		const all = [...groups.values()].map((g) => ({ ...g, v: g.recs.length ? o.total(by.d, g.recs) ?? 0 : 0, at: was(g.path) }));
		if (all.some((g) => typeof g.v !== "number")) return { why: "it's sorted by a value some items don't have" };
		all.sort((a, b) => {
			const d = (a.v as number) - (b.v as number);
			if (!sameNumber(a.v as number, b.v as number)) return by.down ? -d : d;
			return a.at >= 0 && b.at >= 0 ? a.at - b.at : a.at >= 0 ? -1 : b.at >= 0 ? 1 : a.path[L]! - b.path[L]!;
		});
		const rank = new Map(all.map((g, i) => [g.path.join(","), i]));
		fields[L]!.rank = (path) => rank.get(path.join(",")) ?? -1;
	}
	const next = layoutPivot({ ...now.opts, rowLeaves, colLeaves });
	if (typeof next === "string") return { why: next };
	const words = (ls: PivotLine[]) => ls.map(lineText).join(";");
	if (!names.length && !o.grew && !added.size && words(next.rows) === words(layout.rows) && words(next.cols) === words(layout.cols)) return { cells: new Map(), areas: [], added, same: true };

	// Room for it.
	const table: Rect = { r1: where.r1, c1: where.c1, r2: where.r1 + next.height - 1, c2: where.c1 + next.width - 1 };
	const old = pivotAreas(def), areas = [table, ...old.slice(1)];
	const over = blocked(areas, old, sheet, wb, o.others);
	if (over) return { why: over, over: true };

	const ns = root.namespaceURI ?? "";
	for (const [name, xml, count] of [["rowItems", next.rowXml, next.rows.length], ["colItems", next.colXml, next.cols.length]] as const) {
		const had = kid(root, name), after = kid(root, name === "rowItems" ? "rowFields" : "colFields");
		if (count) {
			const list = def.importNode(o.parseXml(`<${name} xmlns="${ns}" count="${count}">${xml}</${name}>`).documentElement, true);
			if (had) root.replaceChild(list, had);
			else root.insertBefore(list, after?.nextSibling ?? null);
		} else if (had) root.removeChild(had);
	}
	const spot = (r: number, c: number) => `${indexToCol(where.c1 + c - 1)}${where.r1 + r - 1}`;
	kid(root, "location")!.setAttribute("ref", `${spot(1, 1)}:${spot(next.height, next.width)}`);

	// Its cells' formats: a line's own when it was there, or those of lines like it.
	const styleOf = (ref: string) => sheet.cells.get(ref)?.style ?? sheet.blank?.get(ref) ?? 0;
	const xsOf = (its: El[][], fields: number[], line: PivotLine) => line.path.map((k, L) => its[fields[L]!]![k]!.getAttribute("x")).join(",");
	/** What a cell is, from just which one to just what kind. */
	const roles = (l: Layout, its: El[][], r: number, c: number): string[] => {
		const row = l.rows[r - l.heads - 1], col = l.cols[c - l.labelCols - 1];
		// The row of the column fields' own headings (or the word Values), over the rest.
		if (!row && r === 1 && col && l.heads > 1) return [`T|${Math.min(c - l.labelCols, 1 + now.colOrder.length)}`];
		const colIs = col ? [`${col.fn ?? col.t}|${col.d}|${xsOf(its, now.colOrder, col)}`, `${col.fn ?? col.t}|${col.d}|level ${col.path.length}`] : [];
		if (!row) return col ? colIs.map((k) => `H|${r}|${k}`) : [`H|${r}|${c}`];
		const t = row.fn ?? row.t, kind = row.v ? `${t} ${row.d}` : t;
		const rowIs = [`${kind}|${xsOf(its, now.rowOrder, row)}`, `${kind}|level ${row.at.length}`];
		if (!col) return rowIs.map((k) => `L|${c}|${k}`);
		return [`V|${rowIs[0]}|${colIs[0]}`, `V|${rowIs[1]}|${colIs[0]}`, `V|${rowIs[0]}|${colIs[1]}`, `V|${rowIs[1]}|${colIs[1]}`, `V|${row.v ? row.d : col.d}`];
	};
	// The formats kept with it go where their items are now; a cell takes what's under them from cells they covered alike.
	const over1 = kept?.cover ?? null, areasNow = kept ? formatAreas(root) : null;
	const newShape = shapeFor({ shape: { ...now, opts: { ...now.opts, rowLeaves, colLeaves } }, layout: next }), over2 = kept && areasNow ? coverage(areasNow, newShape) : null;
	const seen = new Map<string, Map<number, number>>(), coverOf = new Map<string, string>();
	for (let r = 1; r <= layout.height; r++) for (let c = 1; c <= layout.width; c++) for (const is of roles(layout, shape.items, r, c)) for (const role of over1 ? [is, `${over1.get(`${r},${c}`) ?? ""}/${is}`] : [is]) {
		const by = seen.get(role) ?? new Map<number, number>(), s = styleOf(spot(r, c));
		// A cell with a value counts before any number of empty ones, which may have no format.
		// Which formats a style came with, if every cell of the kind that has it did.
		const has = over1?.get(`${r},${c}`) ?? "", before = coverOf.get(`${role}/${s}`);
		coverOf.set(`${role}/${s}`, before === undefined || before === has ? has : "");
		seen.set(role, by.set(s, (by.get(s) ?? 0) + ((sheet.cells.get(spot(r, c))?.value ?? null) === null ? 1 : 1e6)));
	}
	const usual = (role: string) => [...(seen.get(role) ?? [])].sort((a, b) => b[1] - a[1])[0];
	const cells: Relaid["cells"] = new Map(), undone = new Map<string, FormatChange>();
	for (let r = 1; r <= layout.height; r++) for (let c = 1; c <= layout.width; c++) if (r > next.height || c > next.width) cells.set(spot(r, c), { value: null, style: 0 });
	for (let r = 1; r <= next.height; r++) for (let c = 1; c <= next.width; c++) {
		const is = roles(next, now.items, r, c), alike = over2 ? is.map((k) => `${over2.get(`${r},${c}`) ?? ""}/${k}`) : [];
		const has = [...alike, ...is].flatMap((role) => { const u = usual(role); return u ? [{ role, style: u[0], n: u[1] }] : []; });
		const as = has.find((u) => u.n >= 1e6) ?? has[0], cover = as && kept ? coverOf.get(`${as.role}/${as.style}`) ?? "" : "", own = over2?.get(`${r},${c}`) ?? "";
		cells.set(spot(r, c), { value: null, style: as?.style ?? 0 });
		// Only cells with a format of their own were left to go by: it stays theirs.
		if (kept && cover && cover !== own) {
			const change = withoutFormats(kept.looks, cover, own);
			if (Object.keys(change).length) undone.set(spot(r, c), change);
		}
	}
	for (const cell of next.cells) cells.get(spot(cell.r, cell.c))!.value = cell.value;
	const formats = kept && areasNow ? new Map([...formatChanges(areasNow, kept.looks, newShape)].map(([at, f]) => { const [r, c] = at.split(",").map(Number); return [spot(r!, c!), f]; })) : null;
	const ruled = rules.length ? rulePlaces(pivotRules(root)!, newShape, where) : null;
	const shows = new Map(formats ?? []);
	for (const [at, change] of undone) { const has = shows.get(at); shows.set(at, { ...has, change: { ...change, ...has?.change } }); }
	if (dates || (shape.rowOrder.length && !shape.opts.rowLeaves.length) || (shape.colOrder.length && !shape.opts.colLeaves.length)) {
		// Nor any to take a value's number format or a label's place from.
		const show = (r: number, c: number, change: FormatChange) => { const at = spot(r, c), has = shows.get(at); shows.set(at, { ...has, change: { ...change, ...has?.change } }); };
		const styleAt = (r: number, c: number) => wb.styles?.[cells.get(spot(r, c))!.style];
		for (const { r, c, value, item, indent } of next.cells) {
			const f = item && (item.axis === "row" ? now.rowOrder : now.colOrder)[item.level], isNew = f !== undefined && refilled.includes(f);
			const numFmt = isNew && typeof value === "number" ? dates?.get(f) : undefined;
			if (numFmt) show(r, c, { numFmt });
			const placed = styleAt(r, c)?.align;
			if (indent !== undefined && r > next.heads && !placed) show(r, c, { align: "left", ...(indent ? { indent } : {}) });
			else if (isNew && indent === undefined && now.opts.merge && !placed) show(r, c, { align: "center", valign: "center" });
		}
		const codes = kids(kid(root, "dataFields"), "dataField").map((d) => o.numFmt(num(d.getAttribute("numFmtId"))));
		next.rows.forEach((row, i) => next.cols.forEach((col, j) => {
			const r = next.heads + 1 + i, c = next.labelCols + 1 + j, numFmt = codes[row.v ? row.d : col.d];
			// With the values on the rows, a heading's row has none.
			if (numFmt && (row.v || !now.rowOrder.some((f) => f < 0)) && (styleAt(r, c)?.fmt ?? "General") === "General") show(r, c, { numFmt });
		}));
	}
	if (ruled) dropRules(root, ruled);
	return { cells, areas, added, same: false, ...(shows.size ? { formats: shows } : {}), ...(ruled ? { rules: ruled } : {}), ...(now.opts.merge ? { merges: { from: where, to: mergesAt(next, where) } } : {}) };
}
