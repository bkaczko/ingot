// Insert › PivotTable: a new pivot table on a sheet of its own, laid out as Excel lays out a new one (compact, its
// items sorted, with grand totals), its values worked out by Refresh. Excel refreshes it again when it opens the file.
import { addContentType, addRel, freePath, relativeTarget } from "./comments";
import { headingOf, refreshPivots } from "./pivot-refresh";
import { changeSheets, newSheetName } from "./sheets";
import { insertInOrder, openPackage, save } from "./styles";
import type { Rect } from "./styles";
import { escapeText, indexToCol, newElement, readWorkbook, relsPath } from "./xlsx";
import type { CellValue, ParseXml } from "./xlsx";
import { applyEdits } from "./xlsx-write";
import { formatNumber, isDateFormat } from "./format";
import { applyCellFormats, applyNumberFormats } from "./styles";
import type { CellFormat } from "./styles";
import type { CellEdit, SerializeXml } from "./xlsx-write";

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
	/** Field numbers (columns of the source, from 0). */
	/** Row fields, outermost first; nested in one column as Excel's compact form shows them. */
	rows: number[];
	/** Column fields, outermost first. */
	cols: number[];
	values: { field: number; fn: PivotFn }[];
	/** Filter (page) fields, top first, each showing (All). */
	pages?: number[];
}

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
/** A name or an item's text in an attribute, a line break or tab in it as _x000a_ or _x0009_, as Excel writes it (XML
 *  reads either as a space there). */
const escName = (s: string) => esc(escapeText(s).replace(/[\t\n]/g, (ch) => (ch === "\n" ? "_x000a_" : "_x0009_")));

type V = CellValue;
const blank = (v: V) => v === null || v === "";
/** Excel matches items without regard to case. */
export const keyOf = (v: V) => (blank(v) ? "\u0000" : typeof v === "string" ? `s${v.toLowerCase()}` : typeof v === "number" ? `n${v}` : `b${String(v)}`);
/** Items in the order a new pivot table lists them: numbers, then text A to Z, then TRUE/FALSE, then (blank). */
export const order = (a: V, b: V): number => {
	const rank = (v: V) => (blank(v) ? 3 : typeof v === "number" ? 0 : typeof v === "string" ? 1 : 2);
	const d = rank(a) - rank(b);
	if (d) return d;
	if (typeof a === "number" && typeof b === "number") return a - b;
	return String(a).localeCompare(String(b), undefined, { sensitivity: "base" });
};

/** The name a value field gets: "Sum of Amount". */
export function valueName(fn: PivotFn, field: string): string {
	return `${FN_NAME[fn]} of ${field}`;
}

/** Why a pivot table can't be made from these choices, or null. */
export function badPivot(spec: PivotSpec, headings: string[]): string | null {
	if (spec.rect.r2 <= spec.rect.r1) return "A pivot table needs a row of headings and at least one row of data under it.";
	const empty = headings.findIndex((h) => !h.trim());
	if (empty >= 0) return `Column ${indexToCol(spec.rect.c1 + empty)} has no heading. Every column a pivot table reads needs one.`;
	const twice = headings.findIndex((h, i) => headings.findIndex((x) => x.trim().toLowerCase() === h.trim().toLowerCase()) < i);
	if (twice >= 0) return `Column ${indexToCol(spec.rect.c1 + twice)} has the same heading as another. Give each column its own heading.`;
	if (!spec.rows.length) return "Pick a field for the rows.";
	if (!spec.values.length) return "Pick a field to summarise.";
	const placed = [...spec.rows, ...spec.cols, ...(spec.pages ?? [])];
	const again = placed.findIndex((f, i) => placed.indexOf(f) < i);
	if (again >= 0) return `${headings[placed[again]!] ?? "A field"} is picked twice. A field can be in the rows, the columns or the filters once.`;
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
	/** Several values' names take one heading row, without the "Values" row over them. */
	noValuesRow?: boolean;
	/** Excel 2010's options for it (its <extLst>), kept as they were. */
	extLst?: string;
}

/**
 * Adds a sheet after the source's with a new pivot table at A3 (or lays one out at `place`). Returns the file and the
 * sheet's name. The pivot cache keeps no copy of the records; Excel reads the cells again when it opens the file.
 */
export async function createPivot(data: Uint8Array, spec: PivotSpec, parseXml: ParseXml, serialize: SerializeXml, place?: PivotPlace): Promise<{ bytes: Uint8Array; sheet: string; ref: string }> {
	const wb = await readWorkbook(data, parseXml);
	const src = wb.sheets.find((s) => s.name.toLowerCase() === spec.sheet.toLowerCase());
	if (!src) throw new PivotError(`No sheet named "${spec.sheet}".`);
	const { r1, c1, r2, c2 } = spec.rect;
	const at = (r: number, c: number): V => src.cells.get(`${indexToCol(c)}${r}`)?.value ?? null;
	const headings: string[] = [];
	// A date or formatted number over a column names its field as it shows.
	for (let c = c1; c <= c2; c++) headings.push(headingOf(src.cells.get(`${indexToCol(c)}${r1}`)).text);
	const lower = headings.map((h) => h.trim().toLowerCase());
	const bad = badPivot(spec, headings);
	if (bad) throw new PivotError(bad);
	const records: V[][] = [];
	for (let r = r1 + 1; r <= r2; r++) {
		const rec: V[] = [];
		for (let c = c1; c <= c2; c++) rec.push(at(r, c));
		records.push(rec);
	}

	// Each field's items in the order they first appear (the cache's), and their sorted order (the pivot table's).
	const shared = headings.map((_, f) => {
		const seen = new Map<string, V>();
		for (const rec of records) {
			const v = blank(rec[f] ?? null) ? null : rec[f]!;
			if (!seen.has(keyOf(v))) seen.set(keyOf(v), v);
		}
		return [...seen.values()];
	});
	// Items that are errors in the cells.
	const errors = headings.map((_, f) => {
		const out = new Set<string>();
		for (let r = r1 + 1; r <= r2; r++) {
			const cell = src.cells.get(`${indexToCol(c1 + f)}${r}`);
			if (cell?.error) out.add(keyOf(cell.value));
		}
		return out;
	});
	const pages = spec.pages ?? [];
	const axisOf = (f: number) => (spec.rows.includes(f) ? "axisRow" : spec.cols.includes(f) ? "axisCol" : pages.includes(f) ? "axisPage" : null);
	const cacheField = (f: number): string => {
		const vals = records.map((rec) => rec[f] ?? null);
		const nums = vals.filter((v): v is number => typeof v === "number");
		const hasText = vals.some((v) => typeof v === "string" && v !== ""), hasBool = vals.some((v) => typeof v === "boolean");
		const hasBlank = vals.some(blank);
		const attrs: string[] = [];
		// Blanks make a field "semi-mixed" in Excel's terms.
		if (!hasText && !hasBool) attrs.push(...(hasBlank ? [] : [`containsSemiMixedTypes="0"`]), `containsString="0"`);
		if (nums.length && (hasText || hasBool)) attrs.push(`containsMixedTypes="1"`);
		if (nums.length) {
			attrs.push(`containsNumber="1"`);
			if (nums.every(Number.isInteger)) attrs.push(`containsInteger="1"`);
			attrs.push(`minValue="${nums.reduce((a, b) => Math.min(a, b))}"`, `maxValue="${nums.reduce((a, b) => Math.max(a, b))}"`);
		}
		if (hasBlank) attrs.push(`containsBlank="1"`);
		// A field of numbers only that isn't rows or columns needs no list of its items, as Excel saves it.
		const list = axisOf(f) || hasText || hasBool;
		const items = list ? shared[f]!.map((v) => (v === null ? "<m/>" : typeof v === "number" ? `<n v="${v}"/>` : typeof v === "boolean" ? `<b v="${v ? 1 : 0}"/>` : `<${errors[f]!.has(keyOf(v)) ? "e" : "s"} v="${escName(v)}"/>`)) : [];
		if (list) attrs.push(`count="${items.length}"`);
		return `<cacheField name="${escName(headings[f]!)}" numFmtId="0"><sharedItems${attrs.length ? ` ${attrs.join(" ")}` : ""}${items.length ? `>${items.join("")}</sharedItems>` : "/>"}</cacheField>`;
	};
	// Items put in an order by hand keep it, new ones after them.
	const sorted = headings.map((_, f) => {
		const own = new Map((place?.itemOrder?.get(lower[f]!) ?? []).map((k, i) => [k, i]));
		const at = (v: V) => own.get(keyOf(v)) ?? own.size;
		return shared[f]!.map((v, x) => ({ v, x })).sort((a, b) => at(a.v) - at(b.v) || order(a.v, b.v));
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
	pkg.zip.file(cachePath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_REL}" saveData="0" refreshOnLoad="1"${place?.missingItemsLimit !== undefined ? ` missingItemsLimit="${esc(place.missingItemsLimit)}"` : ""} createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${records.length}"><cacheSource type="worksheet"><worksheetSource ref="${srcRef}" sheet="${esc(src.name)}"/></cacheSource><cacheFields count="${headings.length}">${headings.map((_, f) => cacheField(f)).join("")}</cacheFields></pivotCacheDefinition>`);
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

	// The layout, as Excel's compact form: the row fields nested in column A, each a step further in, an outer item's
	// line showing its subtotal; the filters above, a blank row between.
	// Rows and columns below are counted from the area's top left: A1 on a new sheet.
	const row0 = place?.row ?? 1, col0 = place?.col ?? 1;
	const spot = (r: number, c: number) => `${indexToCol(c + col0 - 1)}${r + row0 - 1}`;
	const top = Math.max(3, pages.length + 2);
	const label = (v: V) => (v === null ? "(blank)" : v);
	const edits: CellEdit[] = [];
	const put = (r: number, c: number, value: V) => edits.push({ sheet: sheetName, ref: spot(r, c), value });
	// Dates among a field's items show as the cells they come from do (Excel takes the field's format from its source).
	const dateFormat = (f: number | undefined): string | null => {
		if (f === undefined) return null;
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
	const putItem = (r: number, c: number, v: V, fmt: string | null) => {
		put(r, c, label(v));
		if (fmt && typeof v === "number") formats.set(spot(r, c), fmt);
	};
	// Row labels go to the left, inner ones a step in for each level, as Excel formats them.
	const rowLabel = (r: number, v: V, level: number, fmt: string | null) => {
		putItem(r, 1, v, fmt);
		looks.set(spot(r, 1), { change: { align: "left", ...(level ? { indent: level } : {}) } });
	};
	pages.forEach((f, i) => {
		put(i + 1, 1, place?.fieldNames?.get(lower[f]!) ?? headings[f]!);
		put(i + 1, 2, "(All)");
	});

	// Each item's place in the pivot table's list of the field's items.
	const posOf = headings.map((_, f) => new Map(sorted[f]!.map((it, k) => [keyOf(it.v), k])));
	const keyAt = (rec: V[], f: number) => keyOf(blank(rec[f] ?? null) ? null : rec[f]!);
	// The row lines: each item of the outer field that has records, then the items of the next field within it.
	const lines: number[][] = [];
	const nest = (recs: V[][], level: number, path: number[]) => {
		const f = spec.rows[level]!;
		const by = new Map<number, V[][]>();
		for (const rec of recs) {
			const k = posOf[f]!.get(keyAt(rec, f))!;
			if (!by.has(k)) by.set(k, []);
			by.get(k)!.push(rec);
		}
		for (const k of [...by.keys()].sort((a, b) => a - b)) {
			lines.push([...path, k]);
			if (level + 1 < spec.rows.length) nest(by.get(k)!, level + 1, [...path, k]);
		}
	};
	nest(records, 0, []);
	const cols = spec.cols;
	const valueNames: string[] = [];
	const nth = spec.values.map((v, k) => spec.values.slice(0, k).filter((x) => x.field === v.field && x.fn === v.fn).length);
	// A value can't have a field's name in Excel, nor another value's.
	const fieldNames = new Set([...headings, ...(place?.fieldNames?.values() ?? [])].map((h) => h.toLowerCase()));
	const taken = (nm: string) => fieldNames.has(nm.toLowerCase()) || valueNames.some((x) => x.toLowerCase() === nm.toLowerCase());
	spec.values.forEach((v, k) => {
		// Two of the same get a number, as in Excel: Sum of Amt2.
		const own = place?.valueNames?.get(`${v.field}:${v.fn}`)?.[nth[k]!];
		const base = own && !taken(own) ? own : valueName(v.fn, headings[v.field]!);
		let nm = base;
		for (let n = 2; taken(nm); n++) nm = `${base}${n}`;
		valueNames.push(nm);
	});
	const many = spec.values.length > 1;
	const rowFmts = spec.rows.map((f) => dateFormat(f)), colFmts = cols.map((f) => dateFormat(f));
	// The column lines, as the row lines but with each outer item's subtotal after its items (as Excel lays out columns),
	// then the grand total; with several values, each line once for each value.
	type ColLine = { path: number[]; t: "data" | "default" | "grand"; d: number };
	const colLines: ColLine[] = [];
	const each = (path: number[], t: ColLine["t"]) => spec.values.forEach((_, d) => { if (d === 0 || many) colLines.push({ path, t, d }); });
	const nestCols = (recs: V[][], level: number, path: number[]) => {
		const f = cols[level]!;
		const by = new Map<number, V[][]>();
		for (const rec of recs) {
			const k = posOf[f]!.get(keyAt(rec, f))!;
			if (!by.has(k)) by.set(k, []);
			by.get(k)!.push(rec);
		}
		for (const k of [...by.keys()].sort((a, b) => a - b)) {
			if (level + 1 < cols.length) {
				nestCols(by.get(k)!, level + 1, [...path, k]);
				each([...path, k], "default");
			} else each([...path, k], "data");
		}
	};
	if (cols.length) nestCols(records, 0, []);
	else each([], "data");
	if (cols.length) each([], "grand");
	// Heading rows: one, one for each column field, and one for the values' names when there are several (unless the
	// "Values" row over them is hidden, as Excel does by default for its own).
	const valuesRow = many && !cols.length && !place?.noValuesRow;
	const heads = 1 + cols.length + (many && cols.length ? 1 : 0) + (valuesRow ? 1 : 0);
	const body = top + heads;
	const grand = place?.captions?.grand ?? "Grand Total";
	put(body - 1, 1, place?.captions?.row ?? "Row Labels");
	if (!cols.length) {
		if (valuesRow) put(top, 2, place?.options?.["dataCaption"] ?? "Values");
		valueNames.forEach((nm, i) => put(body - 1, 2 + i, nm));
	} else {
		if (!many) put(top, 1, valueNames[0]!);
		put(top, 2, place?.captions?.col ?? "Column Labels");
		let prevLeaf: number[] = [];
		colLines.forEach((line, j) => {
			const c = 2 + j;
			if (line.t === "grand") put(top + 1, c, many ? `Total ${valueNames[line.d]}` : grand);
			else if (line.t === "default") {
				const level = line.path.length - 1, f = cols[level]!;
				const it = sorted[f]![line.path[level]!]!.v;
				const shown = typeof it === "number" && colFmts[level] ? formatNumber(it, colFmts[level], wb.date1904) : String(label(it));
				put(top + 1 + level, c, `${shown}${many ? ` ${valueNames[line.d]}` : " Total"}`);
			} else {
				// An item's label over the first of its columns.
				if (line.d === 0) {
					const from = line.path.findIndex((k, L) => k !== prevLeaf[L]);
					for (let L = from < 0 ? line.path.length : from; L < line.path.length; L++) putItem(top + 1 + L, c, sorted[cols[L]!]![line.path[L]!]!.v, colFmts[L]!);
					prevLeaf = line.path;
				}
				if (many) put(body - 1, c, valueNames[line.d]!);
			}
		});
	}
	lines.forEach((path, i) => {
		const level = path.length - 1, f = spec.rows[level]!;
		rowLabel(body + i, sorted[f]![path[level]!]!.v, level, rowFmts[level]!);
	});
	put(body + lines.length, 1, grand);
	looks.set(spot(body + lines.length, 1), { change: { align: "left" } });
	const lastRow = body + lines.length;
	const lastCol = 1 + colLines.length;

	const xs = (ks: number[]) => ks.map((k) => (k ? `<x v="${k}"/>` : "<x/>")).join("");
	const rowXml = lines.map((path, i) => {
		// r: how many of the line's items are the line before's, left out.
		const prev = lines[i - 1] ?? [];
		let r = 0;
		while (r < path.length - 1 && prev[r] === path[r]) r++;
		return `<i${r ? ` r="${r}"` : ""}>${xs(path.slice(r))}</i>`;
	}).join("");
	const attrsOf = (o: Record<string, string>) => Object.entries(o).map(([k, v]) => ` ${k}="${esc(v)}"`).join("");
	const pivotField = (f: number) => {
		const axis = axisOf(f);
		const own = place?.fieldNames?.get(lower[f]!);
		const data = `${own !== undefined ? ` name="${escName(own)}"` : ""}${attrsOf(place?.fieldOptions?.get(lower[f]!) ?? {})}${spec.values.some((v) => v.field === f) ? ` dataField="1"` : ""}`;
		if (!axis) return `<pivotField${data} showAll="0"/>`;
		return `<pivotField axis="${axis}"${data} showAll="0"><items count="${sorted[f]!.length + 1}">${sorted[f]!.map((it) => `<item x="${it.x}"/>`).join("")}<item t="default"/></items></pivotField>`;
	};
	const rowPart = `<rowFields count="${spec.rows.length}">${spec.rows.map((f) => `<field x="${f}"/>`).join("")}</rowFields><rowItems count="${lines.length + 1}">${rowXml}<i t="grand"><x/></i></rowItems>`;
	const dataIs = (d: number) => (d ? ` i="${d}"` : "");
	let prevVec: number[] = [];
	const colXml = colLines.map((line) => {
		if (line.t === "grand") return `<i t="grand"${dataIs(line.d)}><x/></i>`;
		const vec = line.t === "data" && many ? [...line.path, line.d] : line.path;
		let r = 0;
		while (r < vec.length - 1 && prevVec[r] === vec[r]) r++;
		prevVec = vec;
		const open = `<i${line.t === "default" ? ` t="default"` : ""}${r ? ` r="${r}"` : ""}${dataIs(line.d)}`;
		return vec.length ? `${open}>${xs(vec.slice(r))}</i>` : `${open}/>`;
	}).join("");
	const colOrder = [...cols, ...(many ? [-2] : [])];
	const colPart = `${colOrder.length ? `<colFields count="${colOrder.length}">${colOrder.map((f) => `<field x="${f}"/>`).join("")}</colFields>` : ""}<colItems count="${colLines.length}">${colXml}</colItems>`;
	const pagePart = pages.length ? `<pageFields count="${pages.length}">${pages.map((f) => `<pageField fld="${f}" hier="-1"/>`).join("")}</pageFields>` : "";
	const fmtOf = (k: number) => place?.valueFormats?.get(`${spec.values[k]!.field}:${spec.values[k]!.fn}`)?.[nth[k]!];
	const dataFields = spec.values.map((v, k) => `<dataField name="${escName(valueNames[k]!)}" fld="${v.field}"${v.fn === "sum" ? "" : ` subtotal="${v.fn}"`} baseField="0" baseItem="0"${fmtOf(k) ? ` numFmtId="${fmtOf(k)!.id}"` : ""}/>`).join("");
	const captions = place?.captions;
	const captionAttrs = `${captions?.grand !== undefined ? ` grandTotalCaption="${escName(captions.grand)}"` : ""}${captions?.row !== undefined ? ` rowHeaderCaption="${escName(captions.row)}"` : ""}${captions?.col !== undefined ? ` colHeaderCaption="${escName(captions.col)}"` : ""}`;
	// A value's own number format goes on its cells too, as Excel keeps it.
	const valueFormats = new Map<string, string>();
	colLines.forEach((line, j) => {
		const fmt = fmtOf(line.d);
		if (fmt) for (let r = body; r <= lastRow; r++) valueFormats.set(spot(r, 2 + j), fmt.code);
	});
	const options = { showRowHeaders: "1", showColHeaders: "1", showRowStripes: "0", showColStripes: "0", showLastColumn: "1", ...place?.styleOptions };
	const styleOptions = attrsOf(options);
	// Its options: a new pivot table's as Excel starts them, or its own, but for what this layout sets.
	const tableOptions = { dataCaption: "Values", ...(place?.options ?? { applyNumberFormats: "0", applyBorderFormats: "0", applyFontFormats: "0", applyPatternFormats: "0", applyAlignmentFormats: "0", applyWidthHeightFormats: "1", useAutoFormatting: "1", itemPrintTitles: "1", indent: "0", multipleFieldFilters: "0" }), updatedVersion: "6", minRefreshableVersion: "3", createdVersion: "6", outline: "1", outlineData: "1" };
	const pageCounts = pages.length ? ` rowPageCount="${pages.length}" colPageCount="1"` : "";
	const ref = `${spot(top, 1)}:${spot(lastRow, lastCol)}`;
	const defPath = freePath(pkg, "xl/pivotTables/pivotTable", ".xml");
	pkg.zip.file(defPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${NS_MAIN}" name="${escName(tableName)}" cacheId="${cacheId}"${attrsOf(tableOptions)}${captionAttrs}><location ref="${ref}" firstHeaderRow="${many && !cols.length && !valuesRow ? 0 : 1}" firstDataRow="${heads}" firstDataCol="1"${pageCounts}/><pivotFields count="${headings.length}">${headings.map((_, f) => pivotField(f)).join("")}</pivotFields>${rowPart}${colPart}${pagePart}<dataFields count="${spec.values.length}">${dataFields}</dataFields><pivotTableStyleInfo name="${esc(place?.style ?? "PivotStyleLight16")}"${styleOptions}/>${place?.extLst ?? ""}</pivotTableDefinition>`);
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
	if (formats.size) bytes = await applyNumberFormats(bytes, sheetName, formats, parseXml, serialize);
	bytes = await applyCellFormats(bytes, sheetName, looks, parseXml, serialize);
	// Only this one: the workbook's others keep what they show until they're refreshed.
	const { bytes: filled, report } = await refreshPivots(bytes, parseXml, serialize, { only: defPath });
	if (report.skipped.length) throw new PivotError(`The new pivot table couldn't be worked out: ${report.skipped.join("; ")}.`);
	return { bytes: valueFormats.size ? await applyNumberFormats(filled, sheetName, valueFormats, parseXml, serialize) : filled, sheet: sheetName, ref };
}
