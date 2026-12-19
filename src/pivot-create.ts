// Insert › PivotTable: a new pivot table on a sheet of its own, laid out as Excel lays out a new one (compact, its
// items sorted, with grand totals), its values worked out by Refresh. Excel refreshes it again when it opens the file.
import { addContentType, addRel, freePath, relativeTarget } from "./comments";
import { refreshPivots } from "./pivot-refresh";
import { changeSheets, newSheetName } from "./sheets";
import { insertInOrder, openPackage, save } from "./styles";
import type { Rect } from "./styles";
import { indexToCol, newElement, readWorkbook, relsPath } from "./xlsx";
import type { CellValue, ParseXml } from "./xlsx";
import { applyEdits } from "./xlsx-write";
import { isDateFormat } from "./format";
import { applyNumberFormats } from "./styles";
import type { CellEdit, SerializeXml } from "./xlsx-write";

export class PivotError extends Error {}

export type PivotFn = "sum" | "count" | "average" | "max" | "min";
const FN_NAME: Record<PivotFn, string> = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min" };

export interface PivotSpec {
	/** The cells it summarises, headings in the first row. */
	sheet: string;
	rect: Rect;
	/** Field numbers (columns of the source, from 0). */
	rows: number[];
	cols: number[];
	values: { field: number; fn: PivotFn }[];
}

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

type V = CellValue;
const blank = (v: V) => v === null || v === "";
/** Excel matches items without regard to case. */
const keyOf = (v: V) => (blank(v) ? "\u0000" : typeof v === "string" ? `s${v.toLowerCase()}` : typeof v === "number" ? `n${v}` : `b${String(v)}`);
/** Items in the order a new pivot table lists them: numbers, then text A to Z, then TRUE/FALSE, then (blank). */
const order = (a: V, b: V): number => {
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
	if (!spec.rows.length && !spec.cols.length) return "Pick a field for the rows.";
	if (!spec.values.length) return "Pick a field to summarise.";
	if (spec.rows.length > 1 || spec.cols.length > 1) return "Ingot makes pivot tables with one row field and at most one column field. Add more in Excel.";
	if (spec.cols.length && spec.values.length > 1) return "With a column field, pick one value to summarise.";
	if (spec.cols.length && spec.rows[0] === spec.cols[0]) return "A field can be the rows or the columns, not both.";
	return null;
}

/**
 * Adds a sheet after the source's with a new pivot table at A3. Returns the file and the new sheet's name. The pivot
 * cache keeps no copy of the records; Excel reads the cells again when it opens the file.
 */
export async function createPivot(data: Uint8Array, spec: PivotSpec, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; sheet: string }> {
	const wb = await readWorkbook(data, parseXml);
	const src = wb.sheets.find((s) => s.name.toLowerCase() === spec.sheet.toLowerCase());
	if (!src) throw new PivotError(`No sheet named "${spec.sheet}".`);
	const { r1, c1, r2, c2 } = spec.rect;
	const at = (r: number, c: number): V => src.cells.get(`${indexToCol(c)}${r}`)?.value ?? null;
	const headings: string[] = [];
	for (let c = c1; c <= c2; c++) {
		const v = at(r1, c);
		headings.push(v === null ? "" : String(v));
	}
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
	const axisOf = (f: number) => (spec.rows.includes(f) ? "axisRow" : spec.cols.includes(f) ? "axisCol" : null);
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
		const items = list ? shared[f]!.map((v) => (v === null ? "<m/>" : typeof v === "number" ? `<n v="${v}"/>` : typeof v === "boolean" ? `<b v="${v ? 1 : 0}"/>` : `<s v="${esc(v)}"/>`)) : [];
		if (list) attrs.push(`count="${items.length}"`);
		return `<cacheField name="${esc(headings[f]!)}" numFmtId="0"><sharedItems${attrs.length ? ` ${attrs.join(" ")}` : ""}${items.length ? `>${items.join("")}</sharedItems>` : "/>"}</cacheField>`;
	};
	const sorted = headings.map((_, f) => shared[f]!.map((v, x) => ({ v, x })).sort((a, b) => order(a.v, b.v)));

	// The new sheet, after the source.
	const sheetName = newSheetName(wb.sheets.map((s) => s.name));
	let bytes = await changeSheets(data, { kind: "add", name: sheetName, after: src.name }, parseXml, serialize);

	const pkg = await openPackage(bytes, parseXml);
	const wbXml = await pkg.read(pkg.wbPath);
	if (!wbXml) throw new PivotError("Not a valid .xlsx file: the workbook part is missing.");
	const wbDoc = parseXml(wbXml);
	const cacheIds = Array.from(wbDoc.getElementsByTagNameNS("*", "pivotCache")).map((p) => Number(p.getAttribute("cacheId")) || 0);
	const cacheId = Math.max(0, ...cacheIds) + 1;
	// A pivot table's name need only be unique on its sheet, and the sheet is new.
	const tableName = "PivotTable1";

	// The cache: where the records are, and each field's items.
	const cachePath = freePath(pkg, "xl/pivotCache/pivotCacheDefinition", ".xml");
	const srcRef = `${indexToCol(c1)}${r1}:${indexToCol(c2)}${r2}`;
	pkg.zip.file(cachePath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_REL}" saveData="0" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${records.length}"><cacheSource type="worksheet"><worksheetSource ref="${srcRef}" sheet="${esc(src.name)}"/></cacheSource><cacheFields count="${headings.length}">${headings.map((_, f) => cacheField(f)).join("")}</cacheFields></pivotCacheDefinition>`);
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

	// The layout. Rows from 3: headings, then an item a row, then Grand Total.
	const row = spec.rows[0], col = spec.cols[0];
	const rowItems = row === undefined ? [] : sorted[row]!;
	const colItems = col === undefined ? [] : sorted[col]!;
	const top = 3;
	const label = (v: V) => (v === null ? "(blank)" : v);
	const edits: CellEdit[] = [];
	const put = (r: number, c: number, value: V) => edits.push({ sheet: sheetName, ref: `${indexToCol(c)}${r}`, value });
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
	const rowFmt = dateFormat(row), colFmt = dateFormat(col);
	const formats = new Map<string, string>();
	const putItem = (r: number, c: number, v: V, fmt: string | null) => {
		put(r, c, label(v));
		if (fmt && typeof v === "number") formats.set(`${indexToCol(c)}${r}`, fmt);
	};
	const valueNames = spec.values.map((v) => valueName(v.fn, headings[v.field]!));
	let lastRow: number, lastCol: number, firstDataRow: number;
	if (col === undefined) {
		// Two values or more go across under a "Values" heading of their own, as in Excel.
		const head = spec.values.length > 1 ? top + 1 : top;
		if (head > top) put(top, 2, "Values");
		put(head, 1, "Row Labels");
		valueNames.forEach((nm, i) => put(head, 2 + i, nm));
		rowItems.forEach((it, i) => putItem(head + 1 + i, 1, it.v, rowFmt));
		put(head + 1 + rowItems.length, 1, "Grand Total");
		lastRow = head + 1 + rowItems.length;
		lastCol = 1 + valueNames.length;
		firstDataRow = head - top + 1;
	} else {
		put(top, 1, valueNames[0]!);
		put(top, 2, "Column Labels");
		put(top + 1, 1, "Row Labels");
		colItems.forEach((it, i) => putItem(top + 1, 2 + i, it.v, colFmt));
		put(top + 1, 2 + colItems.length, "Grand Total");
		rowItems.forEach((it, i) => putItem(top + 2 + i, 1, it.v, rowFmt));
		put(top + 2 + rowItems.length, 1, "Grand Total");
		lastRow = top + 2 + rowItems.length;
		lastCol = 2 + colItems.length;
		firstDataRow = 2;
	}
	const xs = (k: number) => (k ? `<x v="${k}"/>` : "<x/>");
	const lines = (items: { x: number }[]) => `${items.map((_, k) => `<i>${xs(k)}</i>`).join("")}<i t="grand"><x/></i>`;
	const pivotField = (f: number) => {
		const axis = axisOf(f);
		const data = spec.values.some((v) => v.field === f) ? ` dataField="1"` : "";
		if (!axis) return `<pivotField${data} showAll="0"/>`;
		return `<pivotField axis="${axis}"${data} showAll="0"><items count="${sorted[f]!.length + 1}">${sorted[f]!.map((it) => `<item x="${it.x}"/>`).join("")}<item t="default"/></items></pivotField>`;
	};
	const many = spec.values.length > 1;
	const rowPart = row === undefined ? `<rowItems count="1"><i/></rowItems>` : `<rowFields count="1"><field x="${row}"/></rowFields><rowItems count="${rowItems.length + 1}">${lines(rowItems)}</rowItems>`;
	const colPart = col !== undefined
		? `<colFields count="1"><field x="${col}"/></colFields><colItems count="${colItems.length + 1}">${lines(colItems)}</colItems>`
		: many
			? `<colFields count="1"><field x="-2"/></colFields><colItems count="${spec.values.length}">${spec.values.map((_, k) => (k ? `<i i="${k}"><x v="${k}"/></i>` : "<i><x/></i>")).join("")}</colItems>`
			: `<colItems count="1"><i/></colItems>`;
	const dataFields = spec.values.map((v, k) => `<dataField name="${esc(valueNames[k]!)}" fld="${v.field}"${v.fn === "sum" ? "" : ` subtotal="${v.fn}"`} baseField="0" baseItem="0"/>`).join("");
	const ref = `A${top}:${indexToCol(lastCol)}${lastRow}`;
	const defPath = freePath(pkg, "xl/pivotTables/pivotTable", ".xml");
	pkg.zip.file(defPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${NS_MAIN}" name="${tableName}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"><location ref="${ref}" firstHeaderRow="1" firstDataRow="${firstDataRow}" firstDataCol="1"/><pivotFields count="${headings.length}">${headings.map((_, f) => pivotField(f)).join("")}</pivotFields>${rowPart}${colPart}<dataFields count="${spec.values.length}">${dataFields}</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`);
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
	const { bytes: filled, report } = await refreshPivots(bytes, parseXml, serialize);
	if (report.skipped.length) throw new PivotError(`The new pivot table couldn't be worked out: ${report.skipped.join("; ")}.`);
	return { bytes: filled, sheet: sheetName };
}
