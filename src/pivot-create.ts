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
import { applyCellFormats, applyNumberFormats } from "./styles";
import type { CellFormat } from "./styles";
import type { CellEdit, SerializeXml } from "./xlsx-write";

export class PivotError extends Error {}

export type PivotFn = "sum" | "count" | "average" | "max" | "min";
const FN_NAME: Record<PivotFn, string> = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min" };

export interface PivotSpec {
	/** The cells it summarises, headings in the first row. */
	sheet: string;
	rect: Rect;
	/** Field numbers (columns of the source, from 0). */
	/** Row fields, outermost first; nested in one column as Excel's compact form shows them. */
	rows: number[];
	/** At most one column field. */
	cols: number[];
	values: { field: number; fn: PivotFn }[];
	/** Filter (page) fields, top first, each showing (All). */
	pages?: number[];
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
	if (!spec.rows.length) return "Pick a field for the rows.";
	if (!spec.values.length) return "Pick a field to summarise.";
	if (spec.cols.length > 1) return "Ingot makes pivot tables with at most one column field. Add more in Excel.";
	const placed = [...spec.rows, ...spec.cols, ...(spec.pages ?? [])];
	const again = placed.findIndex((f, i) => placed.indexOf(f) < i);
	if (again >= 0) return `${headings[placed[again]!] ?? "A field"} is picked twice. A field can be in the rows, the columns or the filters once.`;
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

	// The layout, as Excel's compact form: the row fields nested in column A, each a step further in, an outer item's
	// line showing its subtotal; the filters above, a blank row between.
	const top = Math.max(3, pages.length + 2);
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
	const formats = new Map<string, string>();
	const looks = new Map<string, CellFormat>();
	const putItem = (r: number, c: number, v: V, fmt: string | null) => {
		put(r, c, label(v));
		if (fmt && typeof v === "number") formats.set(`${indexToCol(c)}${r}`, fmt);
	};
	// Row labels go to the left, inner ones a step in for each level, as Excel formats them.
	const rowLabel = (r: number, v: V, level: number, fmt: string | null) => {
		putItem(r, 1, v, fmt);
		looks.set(`A${r}`, { change: { align: "left", ...(level ? { indent: level } : {}) } });
	};
	pages.forEach((f, i) => {
		put(i + 1, 1, headings[f]!);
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
	const col = spec.cols[0];
	const colItems = col === undefined ? [] : sorted[col]!;
	const valueNames: string[] = [];
	for (const v of spec.values) {
		// Two of the same get a number, as in Excel: Sum of Amt2.
		const base = valueName(v.fn, headings[v.field]!);
		let nm = base;
		for (let n = 2; valueNames.some((x) => x.toLowerCase() === nm.toLowerCase()); n++) nm = `${base}${n}`;
		valueNames.push(nm);
	}
	const many = spec.values.length > 1;
	const rowFmts = spec.rows.map((f) => dateFormat(f)), colFmt = dateFormat(col);
	// Heading rows: one, plus one for the values' names when there are several, plus one for the column items.
	const heads = 1 + (many ? 1 : 0) + (col === undefined ? 0 : 1);
	const body = top + heads;
	if (col === undefined) {
		if (many) put(top, 2, "Values");
		put(body - 1, 1, "Row Labels");
		valueNames.forEach((nm, i) => put(body - 1, 2 + i, nm));
	} else {
		if (many) put(top, 2, "Column Labels");
		else {
			put(top, 1, valueNames[0]!);
			put(top, 2, "Column Labels");
		}
		const itemRow = many ? top + 1 : top;
		colItems.forEach((it, k) => {
			putItem(itemRow + (many ? 0 : 1), 2 + k * spec.values.length, it.v, colFmt);
			if (many) valueNames.forEach((nm, d) => put(body - 1, 2 + k * spec.values.length + d, nm));
		});
		const after = 2 + colItems.length * spec.values.length;
		if (many) valueNames.forEach((nm, d) => put(itemRow, after + d, `Total ${nm}`));
		else put(itemRow + 1, after, "Grand Total");
		put(body - 1, 1, "Row Labels");
	}
	lines.forEach((path, i) => {
		const level = path.length - 1, f = spec.rows[level]!;
		rowLabel(body + i, sorted[f]![path[level]!]!.v, level, rowFmts[level]!);
	});
	put(body + lines.length, 1, "Grand Total");
	looks.set(`A${body + lines.length}`, { change: { align: "left" } });
	const lastRow = body + lines.length;
	const lastCol = 1 + (col === undefined ? spec.values.length : (colItems.length + 1) * spec.values.length);

	const xs = (ks: number[]) => ks.map((k) => (k ? `<x v="${k}"/>` : "<x/>")).join("");
	const rowXml = lines.map((path, i) => {
		// r: how many of the line's items are the line before's, left out.
		const prev = lines[i - 1] ?? [];
		let r = 0;
		while (r < path.length - 1 && prev[r] === path[r]) r++;
		return `<i${r ? ` r="${r}"` : ""}>${xs(path.slice(r))}</i>`;
	}).join("");
	const pivotField = (f: number) => {
		const axis = axisOf(f);
		const data = spec.values.some((v) => v.field === f) ? ` dataField="1"` : "";
		if (!axis) return `<pivotField${data} showAll="0"/>`;
		return `<pivotField axis="${axis}"${data} showAll="0"><items count="${sorted[f]!.length + 1}">${sorted[f]!.map((it) => `<item x="${it.x}"/>`).join("")}<item t="default"/></items></pivotField>`;
	};
	const rowPart = `<rowFields count="${spec.rows.length}">${spec.rows.map((f) => `<field x="${f}"/>`).join("")}</rowFields><rowItems count="${lines.length + 1}">${rowXml}<i t="grand"><x/></i></rowItems>`;
	const dataIs = (d: number) => (d ? ` i="${d}"` : "");
	let colPart: string;
	if (col === undefined) {
		colPart = many
			? `<colFields count="1"><field x="-2"/></colFields><colItems count="${spec.values.length}">${spec.values.map((_, d) => `<i${dataIs(d)}>${xs([d])}</i>`).join("")}</colItems>`
			: `<colItems count="1"><i/></colItems>`;
	} else if (!many) {
		colPart = `<colFields count="1"><field x="${col}"/></colFields><colItems count="${colItems.length + 1}">${colItems.map((_, k) => `<i>${xs([k])}</i>`).join("")}<i t="grand"><x/></i></colItems>`;
	} else {
		// Each column item with each value under it, then each value's grand total.
		const its = colItems.flatMap((_, k) => spec.values.map((__, d) => (d ? `<i r="1"${dataIs(d)}>${xs([d])}</i>` : `<i>${xs([k, 0])}</i>`)));
		const grand = spec.values.map((_, d) => `<i t="grand"${dataIs(d)}><x/></i>`);
		colPart = `<colFields count="2"><field x="${col}"/><field x="-2"/></colFields><colItems count="${its.length + grand.length}">${its.join("")}${grand.join("")}</colItems>`;
	}
	const pagePart = pages.length ? `<pageFields count="${pages.length}">${pages.map((f) => `<pageField fld="${f}" hier="-1"/>`).join("")}</pageFields>` : "";
	const dataFields = spec.values.map((v, k) => `<dataField name="${esc(valueNames[k]!)}" fld="${v.field}"${v.fn === "sum" ? "" : ` subtotal="${v.fn}"`} baseField="0" baseItem="0"/>`).join("");
	const pageCounts = pages.length ? ` rowPageCount="${pages.length}" colPageCount="1"` : "";
	const ref = `A${top}:${indexToCol(lastCol)}${lastRow}`;
	const defPath = freePath(pkg, "xl/pivotTables/pivotTable", ".xml");
	pkg.zip.file(defPath, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${NS_MAIN}" name="${tableName}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0"><location ref="${ref}" firstHeaderRow="1" firstDataRow="${heads}" firstDataCol="1"${pageCounts}/><pivotFields count="${headings.length}">${headings.map((_, f) => pivotField(f)).join("")}</pivotFields>${rowPart}${colPart}${pagePart}<dataFields count="${spec.values.length}">${dataFields}</dataFields><pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`);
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
	const { bytes: filled, report } = await refreshPivots(bytes, parseXml, serialize);
	if (report.skipped.length) throw new PivotError(`The new pivot table couldn't be worked out: ${report.skipped.join("; ")}.`);
	return { bytes: filled, sheet: sheetName };
}
