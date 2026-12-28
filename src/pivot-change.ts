// Changing an existing pivot table's fields, as Excel's field list does: the pivot table is laid out again in its place
// from the same cells, keeping its name, look and its values' own names. Ingot does this only for pivot tables it can
// lay out again without losing anything Excel would keep (groups, calculated fields, label filters…).
import { ALONG, PivotError, calcItemKey, createPivot, isPercent, keyOf, lineKey, order, ownKey, valueKey } from "./pivot-create";
import type { OwnGroup, PivotCalc, PivotFilter, PivotFn, PivotForm, PivotPlace, PivotShow, PivotSort, PivotSpec, PivotSubtotals } from "./pivot-create";
import { serializeXml } from "./xml";
import { awayAt, bringHome } from "./pivot-away";
import { pickedField, sameGroups } from "./pivot-picked";
import { isDateFormat } from "./format";
import type { PickedField, PickedGroup, PickedItem } from "./pivot-picked";
import { groupsOf, numberColumns } from "./pivot-numbers";
import { calcAt, calcNumber, dateColumns, fieldKey, fieldUnit, groupField, groupItemKey, isDateUnit, readGroups } from "./pivot-dates";
import type { DateUnit } from "./pivot-dates";
import { groupReader, headingIndexes, headingOf } from "./pivot-refresh";
import { followPivots } from "./pivot-chart";
import { orderDown, secondsOf, subtotalsOf } from "./pivot-layout";
import { rejoinCache } from "./pivot-rejoin";
import type { Tied } from "./pivot-rejoin";
import { transitionally } from "./strict";
import { moveMerges } from "./merge";
import { blocked, breaksPages, itemBreaks, itemValue, pageCells, pivotAreas, readLayout, rectOf, shapeFor, sortedBy, valuesFormOf } from "./pivot-relay";
import type { ReadLayout } from "./pivot-relay";
import { carryChartFormats, carryFormats, chartFormats, formatAreas, formatChanges, formatsFit, looksFor } from "./pivot-formats";
import type { ChartFormat, FormatArea } from "./pivot-formats";
import { carryRules, dropRules, pivotRules, placeRules, rulePlaces, rulesFit } from "./pivot-rules";
import type { PivotRule } from "./pivot-rules";
import { BUILTIN_FORMATS, applyCellFormats, openPackage, save } from "./styles";
import type { CellFormat, CellStyle, Rect } from "./styles";
import { colToIndex, indexToCol, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { CellValue, ParseXml, Sheet, Workbook } from "./xlsx";
import { applyEdits } from "./xlsx-write";
import type { CellEdit, SerializeXml } from "./xlsx-write";

type El = Element;
const kids = (el: El | null | undefined, name: string): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1 && (n as El).localName === name) : []);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const on = (v: string | null) => v === "1" || v === "true";
const off = (v: string | null) => v === "0" || v === "false";
const FNS = new Set(["sum", "count", "average", "max", "min", "product", "countNums", "stdDev", "stdDevp", "var", "varp"]);

/** A name in an attribute, as it reads (Excel writes a line break in one as _x000a_). */
const nameOf = (el: El, attr: string): string | null => { const v = el.getAttribute(attr); return v === null ? null : unescapeText(v); };
/** What laying it out again sets itself; an element's other options are kept as they are. */
const TABLE_SET = new Set(["name", "cacheId", "dataOnRows", "dataPosition", "grandTotalCaption", "rowHeaderCaption", "colHeaderCaption", "updatedVersion", "minRefreshableVersion", "createdVersion", "outline", "outlineData", "compact", "compactData"]);
const FIELD_SET = new Set(["name", "axis", "dataField", "showAll"]);
const optionsOf = (el: El, set: Set<string>): Record<string, string> => Object.fromEntries(Array.from(el.attributes).filter((a) => !a.name.includes(":") && a.name !== "xmlns" && !set.has(a.name)).map((a) => [a.name, a.value]));

/** A pivot table's fields as the pivot window shows them, and what's needed to lay it out again. */
export interface PivotFields {
	name: string;
	/** Its source, as `createPivot` takes it. */
	spec: PivotSpec;
	/** The source's headings, for the window. */
	headings: string[];
	/** The columns that hold only dates, which can be grouped. */
	dates: number[];
	/** The columns of numbers, which can be grouped by range. */
	numbers: number[];
	/** The fields that are groups made in Excel, by their numbers. */
	grouped: number[];
	/** Where its data is, when that's another workbook: `spec` then names a sheet its copy is on while it's changed. */
	away?: string;
	/** Where it is, as "A3:D9", and its filters' rows above. */
	ref: string;
	place: PivotPlace;
	/** The row or column item at the cell asked about, when there are items inside it: its field's key, its own keys, and
	 *  whether it's collapsed. */
	item?: { field: string; keys: string[]; closed: boolean; label: string };
	/** The cells it's in now, its filters' too: cleared before it's laid out again. */
	areas: Rect[];
}

interface Found {
	fields: PivotFields;
	defPath: string;
	cachePath: string;
	/** Other pivot tables use its cache too: it stays for them, and this one gets its own. */
	shared: boolean;
	/** The formats kept with it and what each sets, and how it's laid out. */
	formats: { areas: FormatArea[]; looks: Partial<CellStyle>[]; charts: ChartFormat[]; rules: PivotRule[] };
	was: ReadLayout | string;
	/** The slicers and timelines that filter it, or null when none do, and its definition. */
	tied: Tied | null;
	root: Element;
	date1904: boolean;
	/** Its fields by number: what tells each from the others, and its items' keys by their place; null for one not in use. */
	index: () => ({ key: string; items: string[][] } | null)[];
	/** The items of the field at the cell asked about and their groups picked by hand, or why Ingot can't group them. */
	picked: () => PickedField | string;
}

/** Whether a pivot table was written for Excel to lay out when it opens the file, and never was: it has no cells yet. */
const isUnlaid = (croot: Element, where: Rect, sheet: Sheet | undefined) => on(croot.getAttribute("refreshOnLoad")) && !!sheet && ![...sheet.cells].some(([ref, c]) => {
	const m = /^([A-Z]+)(\d+)$/.exec(ref)!, r = Number(m[2]), col = colToIndex(m[1]!);
	return r >= where.r1 && r <= where.r2 && col >= where.c1 && col <= where.c2 && c.value !== null && c.value !== "";
});

/** The pivot tables that were never laid out, and where they start. */
export async function neverLaid(data: Uint8Array, parseXml: ParseXml): Promise<{ sheet: string; row: number; col: number; name: string }[]> {
	const pkg = await openPackage(data, parseXml), out: { sheet: string; row: number; col: number; name: string }[] = [];
	if (!Object.keys(pkg.zip.files).some((n) => /pivotTables\/[^/]+\.xml$/i.test(n))) return out;
	const rels = async (part: string, type: string) => Array.from(parseXml((await pkg.read(relsPath(part))) ?? "<x/>").getElementsByTagNameNS("*", "Relationship")).filter((r) => (r.getAttribute("Type") ?? "").endsWith(type)).map((r) => resolveTarget(part, r.getAttribute("Target") ?? ""));
	let wb: Workbook | undefined;
	for (const s of Array.from(parseXml((await pkg.read(pkg.wbPath))!).getElementsByTagNameNS("*", "sheet"))) {
		const sheet = nameOf(s, "name") ?? "", part = await pkg.sheetPath(sheet);
		for (const path of await rels(part, "/pivotTable")) {
			const cache = (await rels(path, "/pivotCacheDefinition"))[0], cacheXml = cache ? await pkg.read(cache) : null, root = parseXml((await pkg.read(path)) ?? "<x/>").documentElement;
			const where = rectOf(kid(root, "location")?.getAttribute("ref") ?? "");
			if (!cacheXml || !where) continue;
			const croot = parseXml(cacheXml).documentElement;
			if (!on(croot.getAttribute("refreshOnLoad"))) continue;
			wb ??= await readWorkbook(data, parseXml);
			if (isUnlaid(croot, where, wb.sheets.find((x) => x.name === sheet))) out.push({ sheet, row: where.r1, col: where.c1, name: nameOf(root, "name") ?? "PivotTable" });
		}
	}
	return out;
}

/** The pivot table on `sheet` that covers the cell (row, col), with its fields, or why Ingot can't change them. */
async function findPivot(data: Uint8Array, sheetName: string, row: number, col: number, parseXml: ParseXml): Promise<Found | string> {
	const pkg = await openPackage(data, parseXml);
	const sheetPath = await pkg.sheetPath(sheetName);
	const relsXml = await pkg.read(relsPath(sheetPath));
	const rels = relsXml ? Array.from(parseXml(relsXml).getElementsByTagNameNS("*", "Relationship")) : [];
	for (const rel of rels) {
		if (!(rel.getAttribute("Type") ?? "").endsWith("/pivotTable")) continue;
		const defPath = resolveTarget(sheetPath, rel.getAttribute("Target") ?? "");
		const defXml = await pkg.read(defPath);
		if (!defXml) continue;
		const root = parseXml(defXml).documentElement;
		const loc = kid(root, "location");
		const where = rectOf(loc?.getAttribute("ref") ?? "");
		if (!loc || !where) continue;
		const pages = kids(kid(root, "pageFields"), "pageField");
		// Its filters can be side by side, each a name and a choice with a column between them.
		const across = Math.max(1, Number(loc.getAttribute("colPageCount") ?? 1) || 1), down = Math.ceil(pages.length / across);
		const area: Rect = { ...where, r1: down ? where.r1 - down - 1 : where.r1 };
		const areas = [where, ...pageCells(where, down, across)];
		if (row < area.r1 || row > area.r2 || col < area.c1 || col > area.c2) continue;
		const name = nameOf(root, "name") ?? "PivotTable";
		const no = (why: string) => `Ingot can't change this pivot table's fields: ${why}. Change them in Excel.`;
		// Its cache, which only it may use.
		const defRels = await pkg.read(relsPath(defPath));
		const cacheRel = defRels ? Array.from(parseXml(defRels).getElementsByTagNameNS("*", "Relationship")).find((r) => (r.getAttribute("Type") ?? "").endsWith("/pivotCacheDefinition")) : undefined;
		if (!cacheRel) return no("its cache can't be found");
		const cachePath = resolveTarget(defPath, cacheRel.getAttribute("Target") ?? "");
		const cacheXml = await pkg.read(cachePath);
		if (!cacheXml) return no("its cache can't be found");
		const croot = parseXml(cacheXml).documentElement;
		let sharers = 0;
		for (const name of Object.keys(pkg.zip.files)) {
			if (!/pivotTables\/_rels\/[^/]+\.rels$/i.test(name)) continue;
			const xml = await pkg.zip.file(name)!.async("string");
			const def = name.replace(/_rels\/([^/]+)\.rels$/i, "$1");
			for (const r of Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship"))) {
				if ((r.getAttribute("Type") ?? "").endsWith("/pivotCacheDefinition") && resolveTarget(def, r.getAttribute("Target") ?? "").toLowerCase() === cachePath.toLowerCase()) sharers++;
			}
		}
		// Slicers and timelines name the pivot tables they filter.
		const tab = Array.from(parseXml((await pkg.read(pkg.wbPath))!).getElementsByTagNameNS("*", "sheet")).find((s) => (nameOf(s, "name") ?? "").toLowerCase() === sheetName.toLowerCase())?.getAttribute("sheetId");
		const slicers = new Set<number>(), timelines = new Set<number>();
		for (const n of Object.keys(pkg.zip.files)) {
			const kind = /(slicerCaches|timelineCaches)\/[^/]+\.xml$/i.exec(n)?.[1];
			if (!kind) continue;
			const doc = parseXml(await pkg.zip.file(n)!.async("string"));
			if (!Array.from(doc.getElementsByTagNameNS("*", "pivotTable")).some((p) => nameOf(p, "name") === name && p.getAttribute("tabId") === tab)) continue;
			const by = (nameOf(doc.documentElement, "sourceName") ?? "").toLowerCase(), f = kids(kid(croot, "cacheFields"), "cacheField").findIndex((x) => (nameOf(x, "name") ?? "").toLowerCase() === by);
			if (f < 0) return no("a slicer or timeline filters it by a field it hasn't");
			(kind.toLowerCase() === "slicercaches" ? slicers : timelines).add(f);
		}
		const tied: Tied | null = slicers.size || timelines.size ? { slicers, timelines } : null;
		const src = kid(kid(croot, "cacheSource"), "worksheetSource");
		if (kid(croot, "cacheSource")?.getAttribute("type") !== "worksheet" || !src) return no("it summarises data from outside the workbook");
		if (src.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") || src.getAttribute("r:id")) return no("it summarises another workbook");
		const wb = await readWorkbook(data, parseXml);
		// A table's cells as they are now, without its totals, or a name's.
		const srcName = src.getAttribute("name") ? nameOf(src, "name")! : null;
		let srcSheet = src.getAttribute("sheet") ?? sheetName, srcRect = rectOf(src.getAttribute("ref") ?? "");
		if (srcName !== null) {
			const t = (wb.tables ?? []).find((x) => x.name.toLowerCase() === srcName.toLowerCase()), n = wb.names.find((x) => x.name.toLowerCase() === srcName.toLowerCase() && x.scope === undefined);
			const at = n ? /^'?(.+?)'?!(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?\d+)$/i.exec(n.formula.replace(/^=/, "")) : null;
			srcRect = rectOf(t?.ref ?? at?.[2] ?? "");
			if (!srcRect) return no(n ? `the name it summarises, ${srcName}, isn't one block of cells` : `the table or name it summarises, ${srcName}, isn't in the workbook`);
			if (t) srcRect.r2 -= t.totalsRows;
			srcSheet = t?.sheet ?? at![1]!.replace(/''/g, "'");
		}
		if (!srcRect) return no("its cells can't be found");
		const cacheFields = kids(kid(croot, "cacheFields"), "cacheField");
		if (cacheFields.some((f) => f.getAttribute("formula") === null && off(f.getAttribute("databaseField")) && !kid(f, "fieldGroup"))) return no("a field of its can't be read");
		// Calculated fields, each with its place among them.
		const calcs = new Map<number, number>(), calculated: PivotCalc[] = [];
		cacheFields.forEach((cf, f) => {
			if (cf.getAttribute("formula") === null) return;
			calcs.set(f, calculated.length);
			calculated.push({ name: nameOf(cf, "name") ?? "", formula: nameOf(cf, "formula") ?? "" });
		});
		const date1904 = wb.date1904 ?? false, bySecond = new Map<number, Map<number, string[]>>();
		const groups = readGroups(cacheFields, date1904);
		if (typeof groups === "string") return no(groups);
		// Calculated items, each its field's and its place among that one's.
		const madeItems: { f: number; at: number; formula: string }[] = [];
		for (const ci of kids(kid(croot, "calculatedItems"), "calculatedItem")) {
			const refs = Array.from(ci.getElementsByTagNameNS("*", "reference")), xs = Array.from(ci.getElementsByTagNameNS("*", "x"));
			if (refs.length !== 1 || xs.length !== 1 ) return no("it has a calculated item Ingot can't read");
			if (!nameOf(ci, "formula")?.trim()) return no("it has a calculated item with no formula");
			madeItems.push({ f: Number(refs[0]!.getAttribute("field") ?? -1), at: Number(xs[0]!.getAttribute("v") ?? 0), formula: nameOf(ci, "formula")! });
		}
		if (madeItems.length && tied) return no("it has calculated items and a slicer or timeline");
		if (madeItems.length && groups.size) return no("it has calculated items and groups");
		const pivotFields = kids(kid(root, "pivotFields"), "pivotField");
		const hasItems = (pf: El) => kids(kid(pf, "items"), "item");
		const rowFields = kids(kid(root, "rowFields"), "field").map((f) => Number(f.getAttribute("x")));
		const colFields = kids(kid(root, "colFields"), "field").map((f) => Number(f.getAttribute("x")));
		const valuesOnRows = rowFields.includes(-2), valuesAt = (valuesOnRows ? rowFields : colFields).indexOf(-2);
		const rowOrder = rowFields.filter((f) => f >= 0), colOrder = colFields.filter((f) => f >= 0);
		const pageEls = pages;
		if (across > 1) return no("its filters are in several columns");
		const dataEls = kids(kid(root, "dataFields"), "dataField");
		// Show Values As, by Excel's name for it (those of Excel 2010 are saved in an extension).
		const newer = (d: El) => Array.from(d.getElementsByTagNameNS("*", "dataField")).find((e) => e !== d)?.getAttribute("pivotShowAs") ?? null;
		const showOf = (d: El) => newer(d) ?? d.getAttribute("showDataAs") ?? "normal";
		const shows = dataEls.some((d) => showOf(d) !== "normal");
		if (dataEls.some((d) => newer(d) && (d.getAttribute("showDataAs") ?? "normal") !== "normal")) return no("it shows a value two ways");
		if (dataEls.some((d) => !FNS.has(d.getAttribute("subtotal") ?? "sum"))) return no("a value is summarised in a way Ingot doesn't know");
		const ownEmpty = on(root.getAttribute("showError")) || off(root.getAttribute("showMissing")) || !!root.getAttribute("missingCaption");
		if (shows && ownEmpty) return no("it shows errors or empty values its own way beside percentages, differences or ranks");
		// Looks Ingot would lay out again without: formats kept with the pivot table.
		const rules = pivotRules(root), ruled = "it keeps conditional formatting that Ingot can't lay out again";
		if (!rules) return no(ruled);
		const charts = chartFormats(root);
		if (!charts) return no("it keeps a chart's formats that Ingot doesn't know");
		const kept = formatAreas(root), own = "it keeps formats of its own that Ingot can't lay out again";
		if (!kept) return no(own);
		if (itemBreaks(root) && breaksPages(root, parseXml((await pkg.read(await pkg.sheetPath(sheetName))) ?? "<worksheet/>"))) return no("it has page breaks after items");
		const fills = (pf: El) => Array.from(pf.getElementsByTagNameNS("*", "pivotField")).some((x) => on(x.getAttribute("fillDownLabels")));
		const form: PivotForm = pivotFields.some((pf) => off(pf.getAttribute("outline"))) ? "tabular" : pivotFields.some((pf) => off(pf.getAttribute("compact"))) ? "outline" : "compact";
		// Anything but a new pivot table's own layout: only when Ingot lays it out as it is now just as Excel did.
		const placed = [...rowFields, ...colFields].filter((f) => f >= 0).map((f) => pivotFields[f]!);
		const special = !!tied || madeItems.length > 0 || valuesOnRows || (valuesAt >= 0 && valuesAt < colOrder.length) || !rowOrder.length || groups.size > 0 || kept.length > 0 || rules.length > 0 || kids(kid(root, "filters"), "filter").length > 0 || pivotFields.some((pf) => hasItems(pf).some((it) => off(it.getAttribute("sd")))) || on(root.getAttribute("mergeItem")) || form !== "compact" || off(root.getAttribute("compact")) || off(root.getAttribute("rowGrandTotals")) || off(root.getAttribute("colGrandTotals")) || off(root.getAttribute("showHeaders")) || on(root.getAttribute("gridDropZones")) || ownEmpty
			|| pivotFields.some((pf) => fills(pf) || on(pf.getAttribute("insertBlankRow")) || pf.getAttribute("sortType") === "descending" || kid(pf, "autoSortScope") || hasItems(pf).some((it) => it.getAttribute("n") !== null || on(it.getAttribute("h"))))
			|| placed.some((pf) => !off(pf.getAttribute("showAll")) || subtotalsOf((a) => pf.getAttribute(a)).length || off(pf.getAttribute("defaultSubtotal")) || off(pf.getAttribute("subtotalTop")));
		const here = wb.sheets.find((s) => s.name.toLowerCase() === sheetName.toLowerCase());
		const was = here ? readLayout(parseXml(defXml), parseXml(cacheXml), here, wb.styles, wb.date1904) : "its sheet can't be read";
		// One never laid out has nothing to be true to but its fields.
		const plain = isUnlaid(croot, where, here) && !kept.length && !rules.length && !tied;
		if (special && typeof was === "string" && !plain) return no(was);
		if (rules.length && typeof was !== "string" && !rulesFit(rules, parseXml((await pkg.read(await pkg.sheetPath(sheetName))) ?? "<worksheet/>"), shapeFor(was), where)) return no(ruled);
		let looks: Partial<CellStyle>[] = [];
		if (kept.length && typeof was !== "string") {
			const doc = parseXml((await readStylesXml(data, parseXml)) || "<styleSheet/>"), dxfs = kids(kid(doc.documentElement, "dxfs"), "dxf");
			const all = looksFor(kept, dxfs, wb.dxfs);
			if (!all) return no(own);
			looks = all;
			const styleAt = (r: number, c: number) => { const ref = `${indexToCol(where.c1 + c - 1)}${where.r1 + r - 1}`; return wb.styles?.[here!.cells.get(ref)?.style ?? here!.blank?.get(ref) ?? 0]; };
			if (!formatsFit(kept, looks, shapeFor(was), styleAt)) return no(own);
		}
		// Excel's words in the file's language, and those for a filter showing all or several items.
		const words: NonNullable<PivotPlace["words"]> = typeof was === "string" ? {} : { ...was.learnt.words, blank: was.learnt.blank, ...(was.learnt.errors.size ? { errors: was.learnt.errors } : {}) };
		pages.forEach((p, i) => {
			const v = here?.cells.get(`${indexToCol(where.c1 + 1)}${area.r1 + i}`)?.value;
			if (p.getAttribute("item") === null && typeof v === "string" && v) words[hasItems(pivotFields[Number(p.getAttribute("fld"))]!).some((it) => on(it.getAttribute("h"))) ? "several" : "all"] = v;
		});

		// Its fields, by the source's headings now (the cache's names may be older).
		const source = wb.sheets.find((s) => s.name.toLowerCase() === srcSheet.toLowerCase());
		if (!source) return no(`its source sheet "${srcSheet}" is missing`);
		const heads = Array.from({ length: srcRect.c2 - srcRect.c1 + 1 }, (_, i) => headingOf(source.cells.get(`${indexToCol(srcRect.c1 + i)}${srcRect.r1}`)));
		const headings = heads.map((h) => h.text);
		const places = headingIndexes(heads, cacheFields.map((cf, f) => (calcs.has(f) || (groups.get(f)?.base ?? f) !== f ? null : nameOf(cf, "name") ?? "")));
		// The column a field reads, and its number: a date column's groups have numbers of their own.
		const colOf = (f: number) => places[groups.get(f)?.base ?? f] ?? -1;
		const valueAt = (f: number) => (calcs.has(f) ? calcNumber(headings.length, calcs.get(f)!) : colOf(f));
		const byName = (f: number) => { const c = colOf(f), g = groups.get(f); return g?.unit && c >= 0 ? groupField(headings.length, c, g.unit) : c; };
		const map = (fs: number[]) => fs.map(byName);
		const sharedOf = (f: number) => Array.from((groups.has(f) ? kid(kid(cacheFields[f], "fieldGroup"), "groupItems") : kid(cacheFields[f], "sharedItems"))?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
		const valueOf = (f: number, it: El | undefined) => itemValue(sharedOf(f)[Number(it?.getAttribute("x") ?? -1)], wb.date1904 ?? false);
		// What tells an item from the others as it's laid out again. The cache keeps dates to the second, so one can be
		// several of the cells' values.
		const keysOf = (f: number, it: El): string[] => {
			const all = sharedOf(f), x = Number(it.getAttribute("x") ?? -1);
			if (groups.get(f)?.own) return [ownKey(x)];
			if (groups.has(f)) return [groupItemKey(nameOf(all[x]!, "v") ?? "", x, all.length)];
			if (on(all[x]?.getAttribute("f") ?? null)) return [calcItemKey(nameOf(all[x]!, "v") ?? "")];
			const el = all[x], v = itemValue(el, date1904), own = keyOf(v, el?.localName === "e");
			if (el?.localName !== "d" || typeof v !== "number") return [own];
			const cells = bySecond.get(f) ?? new Map<number, string[]>();
			if (!bySecond.has(f)) {
				bySecond.set(f, cells);
				for (let r = srcRect.r1 + 1; r <= srcRect.r2; r++) {
					const x = source.cells.get(`${indexToCol(srcRect.c1 + byName(f))}${r}`)?.value;
					if (typeof x !== "number") continue;
					const s = secondsOf(x, date1904), has = cells.get(s) ?? [];
					if (!has.includes(keyOf(x))) cells.set(s, [...has, keyOf(x)]);
				}
			}
			return cells.get(secondsOf(v, date1904)) ?? [own];
		};
		const showAs = (d: El): { show?: PivotShow } => {
			const as = showOf(d);
			if (as === "normal") return {};
			const base = Number(d.getAttribute("baseField") ?? 0), item = Number(d.getAttribute("baseItem") ?? 0), el = pivotFields[base] ? hasItems(pivotFields[base])[item] : undefined;
			if (!pivotFields[base]?.getAttribute("axis") || !ALONG.has(as)) return { show: { as } };
			return { show: { as, base: byName(base), ...(item === 1048828 ? { item: "previous" } : item === 1048829 ? { item: "next" } : el?.getAttribute("x") ? { item: valueOf(base, el) } : {}) } };
		};
		// Subtotals, when each row and column field has them in the same place.
		const subs = new Set(placed.map((pf): PivotSubtotals => (off(pf.getAttribute("defaultSubtotal")) ? "off" : off(pf.getAttribute("subtotalTop")) ? "bottom" : "top")));
		const spec: PivotSpec = {
			sheet: source.name,
			rect: srcRect,
			rows: map(rowOrder),
			cols: map(colOrder),
			values: dataEls.map((d) => ({ field: valueAt(Number(d.getAttribute("fld"))), fn: (d.getAttribute("subtotal") ?? "sum") as PivotFn, ...showAs(d) })),
			pages: map(pageEls.map((p) => Number(p.getAttribute("fld")))),
			layout: form,
			grandRow: !off(root.getAttribute("rowGrandTotals")),
			grandCol: !off(root.getAttribute("colGrandTotals")),
			...(valuesOnRows ? { valuesOnRows } : {}), ...(valuesAt >= 0 && valuesAt < (valuesOnRows ? rowOrder : colOrder).length ? { valuesAt } : {}),
			...(subs.size === 1 ? { subtotals: [...subs][0] } : {}),
			...(calculated.length ? { calculated } : {}),
			...(madeItems.length ? { items: madeItems.map((m) => ({ field: colOf(m.f), name: nameOf(sharedOf(m.f)[m.at] ?? croot, "v") ?? "", formula: m.formula })) } : {}),
		};
		const filters: PivotFilter[] = [];
		// A timeline's filters go back as they are: its cache, and so its fields' numbers, stay.
		const timed: string[] = [], texts = [...(/<filters\b[\s\S]*?<\/filters>/.exec(defXml)?.[0] ?? "").matchAll(/<filter\b[\s\S]*?<\/filter>/g)].map((m) => m[0]);
		for (const [i, fl] of kids(kid(root, "filters"), "filter").entries()) {
			if (timelines.has(Number(fl.getAttribute("fld"))) && (fl.getAttribute("type") ?? "").startsWith("date")) {
				const text = texts[i], needs = [...(text ?? "").matchAll(/<\/?(\w+):/g)].map((m) => m[1]!);
				if (!text || texts.length !== kids(kid(root, "filters"), "filter").length || needs.some((x) => !text.includes(`xmlns:${x}=`))) return no("its timeline's filter can't be read");
				timed.push(text);
				continue;
			}
			const f = Number(fl.getAttribute("fld")), auto = kid(fl, "autoFilter"), measure = fl.getAttribute("iMeasureFld"), at = byName(f);
			if (!auto || at < 0 || ![...spec.rows, ...spec.cols].includes(at) || fl.getAttribute("mpFld") !== null) return no("it has a filter Ingot can't set again");
			filters.push({ field: at, type: fl.getAttribute("type") ?? "", ...(measure === null ? {} : { measure: Number(measure) }), ...(fl.getAttribute("stringValue1") === null ? {} : { value1: nameOf(fl, "stringValue1")! }), ...(fl.getAttribute("stringValue2") === null ? {} : { value2: nameOf(fl, "stringValue2")! }), auto: plainXml(auto) });
		}
		if (filters.length) spec.filters = filters;
		const sorts: PivotSort[] = [];
		for (const [f, pf] of pivotFields.entries()) {
			const scope = kid(pf, "autoSortScope");
			if (!scope) continue;
			const by = sortedBy(scope);
			if (!by || !dataEls[by.d]) return no("it's sorted in a way Ingot can't read");
			const at = by.at.map((x) => ({ field: byName(x.f), key: pivotFields[x.f] && hasItems(pivotFields[x.f]!)[x.k] ? keysOf(x.f, hasItems(pivotFields[x.f]!)[x.k]!)[0]! : "" }));
			if (byName(f) >= 0) sorts.push({ field: byName(f), down: pf.getAttribute("sortType") === "descending", measure: by.d, ...(at.length ? { at } : {}) });
		}
		if (sorts.length) spec.sorts = sorts;
		if ([...spec.rows, ...spec.cols, ...(spec.pages ?? []), ...spec.values.map((v) => v.field), ...(spec.items ?? []).map((it) => it.field)].some((f) => f < 0)) return no("a field it uses has lost its heading; refresh it in Excel first");
		// A field summarised the same way twice has a name and a format for each.
		const keep = <T>(to: Map<string, T[]>, i: number, x: T) => { const k = valueKey(spec, i, headings.length); to.set(k, [...(to.get(k) ?? []), x]); };
		const valueNames = new Map<string, (string | undefined)[]>();
		dataEls.forEach((d, i) => keep(valueNames, i, nameOf(d, "name") || undefined));
		const styleInfo = kid(root, "pivotTableStyleInfo");
		const style = styleInfo?.getAttribute("name") ?? undefined;
		const styleOptions: Record<string, string> = {};
		for (const k of ["showRowHeaders", "showColHeaders", "showRowStripes", "showColStripes", "showLastColumn"]) {
			const v = styleInfo?.getAttribute(k);
			if (v !== null && v !== undefined) styleOptions[k] = v;
		}
		// Excel 2010's options for the pivot table, the last thing in it.
		// Kept only when it declares every prefix it uses, since it's copied into a new definition.
		const ext = /(<extLst>(?:(?!<extLst>)[\s\S])*<\/extLst>)\s*<\/pivotTableDefinition>\s*$/.exec(defXml)?.[1];
		const declared = new Set([...(ext ?? "").matchAll(/\bxmlns:(\w+)=/g)].map((m) => m[1]!));
		const used = [...(ext ?? "").matchAll(/<\/?(\w+):|\s(\w+):[\w-]+=/g)].map((m) => m[1] ?? m[2]!).filter((x) => x !== "xmlns" && x !== "xml");
		const extLst = ext && used.every((x) => declared.has(x)) ? ext : undefined;
		// Values' own number formats: their codes from the file's styles, or Excel's built-in ones.
		const valueFormats = new Map<string, ({ id: number; code: string } | undefined)[]>();
		const fmtIds = dataEls.map((d) => Number(d.getAttribute("numFmtId") ?? "0"));
		if (fmtIds.some((id) => id)) {
			const custom = new Map<number, string>();
			const stylesXml = await readStylesXml(data, parseXml);
			for (const m of stylesXml.matchAll(/<(?:\w+:)?numFmt\b[^>]*?numFmtId\s*=\s*"(\d+)"[^>]*?formatCode\s*=\s*"([^"]*)"/g)) custom.set(Number(m[1]), unescapeXml(m[2]!));
			for (const m of stylesXml.matchAll(/<(?:\w+:)?numFmt\b[^>]*?formatCode\s*=\s*"([^"]*)"[^>]*?numFmtId\s*=\s*"(\d+)"/g)) custom.set(Number(m[2]), unescapeXml(m[1]!));
			for (const [i, id] of fmtIds.entries()) {
				const code = custom.get(id) ?? BUILTIN_FORMATS[id];
				keep(valueFormats, i, id && code ? { id, code } : undefined);
			}
		}
		const fieldNames = new Map<string, string>();
		const itemOrder = new Map<string, string[]>();
		const fieldOptions = new Map<string, Record<string, string>>();
		const itemNames = new Map<string, Map<string, string>>(), filtered: NonNullable<PivotPlace["filtered"]> = new Map(), fill = new Set<string>(), empties = new Set<string>(), forms = new Map<string, PivotForm>();
		const closed = new Map<string, Set<string>>();
		const groupUnits = new Map<string, DateUnit[]>(), groupNames = new Map<string, string>(), groupItems = new Map<string, string[]>();
		pivotFields.forEach((pf, f) => {
			const g = groups.get(f), at = headings[colOf(f)];
			if (!at?.trim()) return;
			const heading = fieldKey(at, g?.unit);
			if (g && isDateUnit(g.unit)) {
				if (g.rule && !spec.dateRules?.some((x) => x.field === colOf(f))) (spec.dateRules ??= []).push({ ...g.rule, field: colOf(f) });
				groupUnits.set(fieldKey(at), [...(groupUnits.get(fieldKey(at)) ?? []), g.unit]);
				if (g.base !== f) groupNames.set(heading, nameOf(cacheFields[f]!, "name") ?? "");
				groupItems.set(heading, sharedOf(f).slice(1, -1).map((el) => nameOf(el, "v") ?? ""));
			}
			const own = nameOf(pf, "name");
			if (own !== null) fieldNames.set(heading, own);
			const options = optionsOf(pf, FIELD_SET);
			// Its direction goes with the value it's sorted by, which is in the spec.
			if (kid(pf, "autoSortScope")) delete options["sortType"];
			fieldOptions.set(heading, options);
			if (fills(pf)) fill.add(heading);
			forms.set(heading, off(pf.getAttribute("outline")) ? "tabular" : off(pf.getAttribute("compact")) ? "outline" : "compact");
			if (pf.getAttribute("axis") && !off(pf.getAttribute("showAll"))) empties.add(heading);
			const real = hasItems(pf).filter((it) => it.getAttribute("x") !== null), values = real.map((it) => valueOf(f, it));
			const names = real.map((it) => nameOf(it, "n"));
			const shut = real.filter((it) => off(it.getAttribute("sd")));
			if (shut.length) closed.set(heading, new Set(shut.flatMap((it) => keysOf(f, it))));
			if (names.some((n) => n !== null)) itemNames.set(heading, new Map(names.flatMap((n, i): [string, string][] => (n === null ? [] : keysOf(f, real[i]!).map((k): [string, string] => [k, n])))));
			// The items its filter leaves out: hidden ones, or all but the one picked over the table.
			const pick = pageEls.find((p) => Number(p.getAttribute("fld")) === f)?.getAttribute("item") ?? null;
			const picked = pick === null ? null : hasItems(pf)[Number(pick)];
			const out = real.map((it) => (picked ? it !== picked : on(it.getAttribute("h"))));
			if (out.some(Boolean)) filtered.set(heading, { hidden: new Set(real.filter((_, i) => out[i]).flatMap((it) => keysOf(f, it))), shown: new Set(real.filter((_, i) => !out[i]).flatMap((it) => keysOf(f, it))), one: !!picked });
			// Items moved by hand, or in a list's order (Jan, Feb, Mar), stay in that order; sorted ones are sorted again.
			const down = pf.getAttribute("sortType") === "descending" && !kid(pf, "autoSortScope");
			if (pf.getAttribute("sortType") === "ascending" && !kid(pf, "autoSortScope") && !itemNames.has(heading)) return;
			if (g && g.own !== "picked") {
				// Groups go in the order of time (or of their numbers) unless they were moved.
				const xs = real.map((it) => Number(it.getAttribute("x")));
				if (xs.some((x, i) => i > 0 && (down ? x > xs[i - 1]! : x < xs[i - 1]!))) itemOrder.set(heading, real.flatMap((it) => keysOf(f, it)));
				return;
			}
			const shown = values.map((v, i) => names[i] ?? v);
			// So do those with no sort saved: items that are new go after them.
			if (!pf.getAttribute("sortType") || pf.getAttribute("sortType") === "manual" || shown.some((v, i) => i > 0 && (down ? orderDown : order)(shown[i - 1]!, v) > 0)) itemOrder.set(heading, real.flatMap((it) => keysOf(f, it)));
		});
		// Groups made in Excel stay as they are, with the cache that has them.
		const reader = groupReader(cacheFields, date1904), madeInExcel: OwnGroup[] = [];
		for (const [f, g] of groups) {
			const at = headings[colOf(f)];
			if (!g.own) continue;
			if (!at?.trim()) return no("a field it groups has lost its heading; refresh it in Excel first");
			const items = sharedOf(f), range = kid(kid(cacheFields[f], "fieldGroup"), "rangePr");
			if (range && g.own === "range" && !g.unit && (range.getAttribute("groupBy") ?? "range") === "range") (spec.numberGroups ??= []).push(groupsOf(colOf(f), range));
			madeInExcel.push({ key: fieldKey(at, g.unit), base: colOf(f), unit: g.unit, name: nameOf(cacheFields[f]!, "name") ?? "", after: [...calcs.keys()].filter((c) => c < f).length, items: items.map((el) => itemValue(el, date1904)), ...(range ? { range: plainXml(range) } : {}), index: (v, error) => {
				// Past an end Excel sets itself, it would group them again.
				if (range && pastEnd(range, v, date1904)) return null;
				const k = reader.groupIndex(f, v, error);
				return k !== null && k >= 0 && k < items.length ? k : null;
			} });
		}
		const lineOrder = new Map<string, number>();
		if (sorts.length && typeof was !== "string") for (const [lines, axis] of [[was.shape.rows, rowOrder], [was.shape.cols, colOrder]] as const) {
			for (const line of lines) {
				const k = lineKey(line.path.map((k, L) => ({ field: fieldKey(headings[colOf(axis[L]!)] ?? "", groups.get(axis[L]!)?.unit), key: keysOf(axis[L]!, hasItems(pivotFields[axis[L]!]!)[k]!)[0]! })));
				if (line.path.length && !lineOrder.has(k)) lineOrder.set(k, lineOrder.size);
			}
		}
		const caption = (a: string) => nameOf(root, a) ?? undefined;
		const captions = { row: caption("rowHeaderCaption"), col: caption("colHeaderCaption"), grand: caption("grandTotalCaption") };
		const sliced = new Set([...slicers].flatMap((f) => { const at = headings[colOf(f)]; return at?.trim() ? [fieldKey(at, groups.get(f)?.unit)] : []; }));
		if (sliced.size !== slicers.size) return no("a slicer filters it by a field Ingot can't change");
		const place: PivotPlace = { sheet: sheetName, row: where.r1, col: where.c1, name, style, valueNames, valueFormats, fieldNames, captions, styleOptions, itemOrder, fieldOptions, itemNames, filtered, fill, empties, ...(new Set(forms.values()).size > 1 ? { forms } : {}), valuesForm: valuesFormOf(root), words, groups: groupUnits, ...(madeInExcel.length ? { own: madeInExcel } : {}), groupNames, groupItems, closed, lineOrder, ...(sliced.size ? { sliced } : {}), ...(timed.length ? { timed } : {}), ...(srcName !== null ? { source: srcName } : {}), options: optionsOf(root, TABLE_SET), missingItemsLimit: croot.getAttribute("missingItemsLimit") ?? undefined,
			// The classic layout shows it whatever that says.
			noValuesRow: (!on(root.getAttribute("gridDropZones")) && /\bhideValuesRow\s*=\s*"(?:1|true)"/.test(ext ?? "")) || loc.getAttribute("firstHeaderRow") === "0", ...(extLst ? { extLst } : {}) };
		// The item at the cell, when it has items inside it.
		const cell = typeof was === "string" ? undefined : was.layout.cells.find((c) => c.r === row - where.r1 + 1 && c.c === col - where.c1 + 1 && c.item);
		const along = cell?.item?.axis === "row" ? rowOrder : colOrder, itsField = cell?.item && cell.item.level < along.length - 1 ? along[cell.item.level]! : undefined;
		const el = itsField === undefined ? undefined : hasItems(pivotFields[itsField]!)[cell!.item!.k];
		const pickedItem = el && itsField !== undefined ? { field: fieldKey(headings[colOf(itsField)]!, groups.get(itsField)?.unit), keys: keysOf(itsField, el), closed: off(el.getAttribute("sd")), label: String(cell!.value) } : undefined;
		const dated = dateColumns(source, srcRect, wb.styles);
		// Numbers with groups picked by hand, or groups of those, are Excel's to group again.
		const ranged = numberColumns(source, srcRect, dated).filter((c) => madeInExcel.every((g) => g.base !== c || (!g.unit && spec.numberGroups?.some((x) => x.field === c))));
		return { fields: { name, spec, headings, ...(pickedItem ? { item: pickedItem } : {}), numbers: ranged, dates: dated.filter((c) => !madeInExcel.some((g) => g.base === c)), grouped: madeInExcel.flatMap((g) => (g.unit ? [groupField(headings.length, g.base, g.unit)] : [])), ref: `${indexToCol(where.c1)}${where.r1}:${indexToCol(where.c2)}${where.r2}`, place, areas }, defPath, cachePath, shared: sharers > 1, formats: { areas: kept, looks, charts, rules }, was, tied: tied ?? (madeInExcel.length ? { slicers, timelines } : null), root, date1904,
			picked: () => {
				if (typeof was === "string") return no(was);
				if (!cell?.item) return "Pick a row or column label of the pivot table, then group its items.";
				const f = along[cell.item.level]!, base = groups.get(f)?.base ?? f, of = [...groups].filter(([, g]) => g.base === base), heading = headings[colOf(base)], group = of[0]?.[0];
				if (madeItems.length) return no("it has calculated items, which can't go with groups");
				if (!heading?.trim() || calcs.has(base)) return no("the field at the cell can't be grouped");
				if (of.some(([, g]) => isDateUnit(g.unit) || g.own === "range") || kid(kid(cacheFields[base], "sharedItems"), "d")) return `${heading} is dates or ranges of numbers. Group those under "Change pivot table fields…".`;
				if (of.length > 1) return no(`${heading} has groups of groups`);
				const has = new Set<string>();
				for (let r = srcRect.r1 + 1; r <= srcRect.r2; r++) { const c = source.cells.get(`${indexToCol(srcRect.c1 + colOf(base))}${r}`), v = c?.value ?? null; if (typeof v === "number" && isDateFormat(wb.styles?.[c?.style ?? 0]?.fmt ?? "")) return `${heading} has dates, which are grouped under "Change pivot table fields…".`; has.add(keyOf(v === "" ? null : v, !!c?.error)); }
				const listed = hasItems(pivotFields[base]!).filter((it) => it.getAttribute("x") !== null), shared = Array.from(kid(cacheFields[base], "sharedItems")?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
				const all = (listed.length ? listed.map((it) => ({ x: Number(it.getAttribute("x")), own: nameOf(it, "n") })) : shared.map((_, x) => ({ x, own: null }))).flatMap(({ x, own }): (PickedItem & { x: number })[] => {
					const el = shared[x], raw = itemValue(el, date1904), value = raw === "" ? null : raw, key = keyOf(value, el?.localName === "e");
					return el && has.has(key) ? [{ x, key, value, label: own ?? (value === null ? words.blank ?? "(blank)" : typeof value === "boolean" ? String(value).toUpperCase() : String(value)) }] : [];
				});
				// Those that are new, or that a filter kept out when it was refreshed, follow.
				const seen = new Set(all.map((i) => i.key)), label = (v: CellValue) => (v === null ? words.blank ?? "(blank)" : typeof v === "boolean" ? String(v).toUpperCase() : String(v));
				for (let r = srcRect.r1 + 1; r <= srcRect.r2; r++) {
					const c = source.cells.get(`${indexToCol(srcRect.c1 + colOf(base))}${r}`), v = c?.value === "" ? null : c?.value ?? null, key = keyOf(v, !!c?.error);
					if (!seen.has(key)) all.push({ x: -1, key, value: v, label: label(v) });
					seen.add(key);
				}
				const at = group === undefined ? [] : kids(kid(kid(cacheFields[group], "fieldGroup"), "discretePr"), "x").map((x) => Number(x.getAttribute("v"))), made = new Map<number, PickedGroup>();
				if (group !== undefined) {
					const names = new Map(hasItems(pivotFields[group]!).map((it) => [Number(it.getAttribute("x") ?? -1), nameOf(it, "n")]));
					sharedOf(group).forEach((el, k) => {
						const mine = all.filter((i) => at[i.x] === k), v = itemValue(el, date1904);
						// An item in no group is one by itself, unless it was renamed.
						if (mine.length > 1 || (mine.length === 1 && (names.get(k) ?? String(v ?? "")) !== String(mine[0]!.value ?? ""))) made.set(k, { name: names.get(k) ?? String(v ?? ""), keys: mine.map((i) => i.key) });
					});
				}
				const k = Number(hasItems(pivotFields[f]!)[cell.item.k]?.getAttribute("x") ?? -1), here = f === base ? all.find((i) => i.x === k) : all.find((i) => at[i.x] === k);
				const n = f === base ? -1 : [...made.keys()].indexOf(k), sort = pivotFields[base]!.getAttribute("sortType");
				return { field: colOf(base), heading, name: (group === undefined ? null : nameOf(cacheFields[group]!, "name")) ?? freeName(heading, cacheFields.map((cf) => nameOf(cf, "name") ?? "")), items: all.map(({ key, value, label }) => ({ key, value, label })), groups: [...made.values()], ...(n >= 0 ? { group: n } : here ? { item: here.key } : {}), ...(sort === "ascending" || sort === "descending" ? { sort } : {}) };
			},
			index: () => pivotFields.map((pf, f) => { const at = headings[colOf(f)]; return at === undefined || (!pf.getAttribute("axis") && !slicers.has(f)) ? null : { key: fieldKey(at, groups.get(f)?.unit), items: hasItems(pf).map((it) => (it.getAttribute("x") === null ? [] : keysOf(f, it))) }; }) };
	}
	return "Select a cell of a pivot table first.";
}

/** The name Excel gives a field's groups: Region2, or the next number no field has. */
function freeName(heading: string, names: string[]): string {
	const taken = new Set(names.map((n) => n.trim().toLowerCase()));
	for (let n = 2; ; n++) if (!taken.has(`${heading}${n}`.trim().toLowerCase())) return `${heading}${n}`;
}

/** The items `L` levels into `paths`, in one order for all the groups they're in: each group's own, where they agree. */
function inOneOrder(paths: number[][], L: number): number[] {
	const groups = new Map<string, number[]>();
	for (const p of paths) if (p.length > L) {
		const k = p.slice(0, L).join(","), g = groups.get(k) ?? [];
		if (!g.includes(p[L]!)) groups.set(k, [...g, p[L]!]);
	}
	let lists = [...groups.values()];
	const out: number[] = [];
	while (lists.length) {
		const next = (lists.find((l) => lists.every((x) => x.indexOf(l[0]!) <= 0)) ?? lists[0]!)[0]!;
		out.push(next);
		lists = lists.map((l) => l.filter((x) => x !== next)).filter((l) => l.length);
	}
	return out;
}


/** The fields of the pivot table at (row, col), for the pivot window, or why Ingot can't change them. */
export async function pivotFieldsAt(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml, serialize: SerializeXml = serializeXml): Promise<PivotFields | string> {
	const home = await homeOf(data, sheet, row, col, parseXml, serialize), found = await findPivot(home?.bytes ?? data, sheet, row, col, parseXml);
	return typeof found === "string" ? found : home ? { ...found.fields, away: home.from } : found.fields;
}

/** The items of the field at (row, col), a label of a pivot table, and their groups picked by hand; or why not. */
export async function pivotItemsAt(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml, serialize: SerializeXml = serializeXml): Promise<PickedField | string> {
	const found = await findPivot((await homeOf(data, sheet, row, col, parseXml, serialize))?.bytes ?? data, sheet, row, col, parseXml);
	return typeof found === "string" ? found : found.picked();
}

/** The workbook with the data of the pivot table at (row, col) on a sheet, when it's in another workbook. */
async function homeOf(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml, serialize: SerializeXml) {
	const cache = await awayAt(data, sheet, row, col, parseXml);
	return cache ? bringHome(data, cache, parseXml, serialize) : null;
}

/**
 * Lays the pivot table at (row, col) out again with `spec`'s fields, in its place: it keeps its top left (moving down
 * only to fit more filters above), its name, look and its values' own names. Refuses, as Excel asks first, if it would
 * grow over cells that aren't empty. "toggle": the same fields, the item at the cell collapsed or expanded; `groups`: the groups of its field's items, picked by hand, all of them. `charts`: its name when its chart couldn't be drawn from it again. `away`: its data is here only for now, so it stays on its cache.
 */
export async function changePivot(data: Uint8Array, sheet: string, row: number, col: number, spec: PivotSpec | "toggle" | { groups: PickedGroup[] }, parseXml: ParseXml, serialize: SerializeXml, away = false): Promise<{ bytes: Uint8Array; ref: string; charts: string[] }> {
	const home = away ? null : await homeOf(data, sheet, row, col, parseXml, serialize);
	if (home) {
		const m = await changePivot(home.bytes, sheet, row, col, typeof spec === "object" && "rect" in spec ? { ...spec, sheet: home.sheet, rect: home.rect } : spec, parseXml, serialize, true);
		return { ...m, bytes: await home.back(m.bytes) };
	}
	if ((await openPackage(data, parseXml)).strict) {
		let made: { ref: string; charts: string[] } = { ref: "", charts: [] };
		const bytes = await transitionally(data, async (plain) => { const m = await changePivot(plain, sheet, row, col, spec, parseXml, serialize); made = m; return m.bytes; });
		return { ...made, bytes };
	}
	const found = await findPivot(data, sheet, row, col, parseXml);
	if (typeof found === "string") throw new PivotError(found);
	const { fields, defPath, cachePath, shared } = found;
	const closed = new Map([...(fields.place.closed ?? [])].map(([k, v]) => [k, new Set(v)]));
	if (spec === "toggle") {
		const it = fields.item;
		if (!it) throw new PivotError("Pick a row or column label with others inside it.");
		const has = closed.get(it.field) ?? new Set<string>();
		closed.set(it.field, has);
		for (const k of it.keys) if (it.closed) has.delete(k); else has.add(k);
		spec = fields.spec;
	}
	let picked: PickedField | undefined, groups: PickedGroup[] = [];
	if ("groups" in spec) {
		const p = found.picked();
		if (typeof p === "string") throw new PivotError(p);
		picked = p;
		groups = spec.groups;
		const was = fields.spec, f = p.field, g = groupField(fields.headings.length, f, "group"), used = [...was.rows, ...was.cols, ...(was.pages ?? [])];
		// The groups go just outside their items, or give way to them.
		const lay = (list: number[]) => (!groups.length ? (used.includes(f) ? list.filter((x) => x !== g) : list.map((x) => (x === g ? f : x))) : used.includes(g) ? list : list.flatMap((x) => (x === f ? [g, f] : [x])));
		const there = <T extends { field: number }>(list: T[] | undefined) => (groups.length ? list : list?.filter((x) => x.field !== g));
		// Values listed before a field stay before it.
		const rows = lay(was.rows), cols = lay(was.cols), [had, has] = was.valuesOnRows ? [was.rows, rows] : [was.cols, cols];
		const valuesAt = was.valuesAt === undefined ? undefined : was.valuesAt + (has.length > had.length ? Number(had.indexOf(f) < was.valuesAt) : has.length < had.length ? -Number(had.indexOf(g) < was.valuesAt) : 0);
		spec = { ...was, valuesAt, rows, cols, pages: was.pages && lay(was.pages), filters: there(was.filters), sorts: there(was.sorts) };
	}
	let wants: PivotSpec = spec;
	if (wants.items?.length && (away || found.tied)) throw new PivotError(`Ingot can't give this pivot table calculated items: ${away ? "its data is in another workbook" : "a slicer or timeline filters it"}.`);
	const pages = wants.pages?.length ?? 0;
	// The table's first row stays where it is when there's room above for its filters.
	const lead = Math.max(3, pages + 2) - 1;
	const top = Math.max(fields.place.row, pages ? pages + 2 : 1);
	const place: PivotPlace = { ...fields.place, row: top - lead, closed };
	const width = fields.headings.length;
	// Numbers grouped another way, or no longer: their old groups' names, order and filters go with them.
	const groupedNow = (of: PivotSpec, field: number) => { const g = of.numberGroups?.find((x) => x.field === field); return g ? [g.step, g.start ?? "", g.end ?? ""].join("|") : ""; };
	const regrouped = wants.numberGroups ? [...new Set([...wants.numberGroups, ...(fields.spec.numberGroups ?? [])].map((g) => g.field))].filter((f) => groupedNow(wants, f) !== groupedNow(fields.spec, f)) : [];
	const regroupedKeys = new Set(regrouped.map((f) => fieldKey(fields.headings[f] ?? "")));
	// So do dates' when they're grouped by several days now, by another number, or no longer.
	const daysNow = (of: PivotSpec, field: number) => { const g = of.dateRules?.find((x) => x.field === field), n = g?.days ?? 1; return n > 1 ? `${n}|${g!.start ?? ""}` : ""; };
	const redated = wants.dateRules ? fields.dates.filter((f) => daysNow(wants, f) !== daysNow(fields.spec, f)) : [];
	for (const f of redated) regroupedKeys.add(fieldKey(fields.headings[f] ?? "", "days"));
	if (regrouped.length) {
		const lost = regrouped.find((f) => !fields.numbers.includes(f));
		if (lost !== undefined) throw new PivotError(`${fields.headings[lost] ?? "A field"} can't be grouped by number here: it has other groups, or cells that aren't numbers.`);
		place.own = place.own?.filter((g) => !regrouped.includes(g.base));
	}
	if (regrouped.length || redated.length) {
		const without = <T>(m: Map<string, T> | undefined) => m && new Map([...m].filter(([k]) => !regroupedKeys.has(k)));
		place.itemOrder = without(place.itemOrder);
		place.itemNames = without(place.itemNames);
		place.filtered = without(place.filtered);
		place.closed = without(place.closed);
		if (found.tied && !found.tied.slicers.size && !found.tied.timelines.size && !place.own?.length) found.tied = null;
	}
	const regroupedTo = new Map<string, string[]>();
	if (picked) {
		const key = fieldKey(picked.heading, "group"), had = place.itemNames?.get(key), base = picked.field, oldOwn = place.own?.find((g) => g.base === base);
		const wasOrder = place.itemOrder?.get(key), wasFiltered = place.filtered?.get(key), wasClosed = place.closed?.get(key), wasSort = place.fieldOptions?.get(key)?.["sortType"];
		if (found.tied && !found.tied.slicers.size && !found.tied.timelines.size && !place.own?.some((g) => g.base !== base)) found.tied = null;
		if (had || place.closed?.has(key) || place.filtered?.has(key) || place.itemOrder?.has(key)) for (const m of ["itemNames", "closed", "filtered", "itemOrder"] as const) { const next = new Map<string, unknown>(place[m] ?? []); next.delete(key); (place as unknown as Record<string, unknown>)[m] = next; }
		regroupedKeys.add(key);
		place.own = place.own?.filter((g) => g.base !== base);
		if (groups.length) {
			const { own, order } = pickedField(picked, groups, (wants.calculated ?? []).length);
			place.own = [...(place.own ?? []), own];
			const same = oldOwn && sameGroups(picked, groups, oldOwn, own);
			if (same && wasOrder) {
				// Each stays where it was, a new one where the first of its items was.
				const from = (k: string) => Math.min(...(same.from.get(k) ?? []).map((x) => { const i = wasOrder.indexOf(x); return i < 0 ? wasOrder.length : i; }), wasOrder.length);
				place.itemOrder = new Map([...(place.itemOrder ?? []), [key, [...order].sort((a, b) => from(a) - from(b))]]);
			} else if (!same || (wasSort !== "ascending" && wasSort !== "descending")) {
				if (picked.sort) place.fieldOptions = new Map([...(place.fieldOptions ?? []), [key, { ...place.fieldOptions?.get(key), sortType: picked.sort }]]);
				else place.itemOrder = new Map([...(place.itemOrder ?? []), [key, order]]);
			}
			if (same) {
				for (const [k, x] of same.is) regroupedTo.set(x, [...(regroupedTo.get(x) ?? []), k]);
				const goes = (keys: Set<string>) => [...keys].flatMap((k) => regroupedTo.get(k) ?? []);
				if (wasClosed) place.closed = new Map([...(place.closed ?? []), [key, new Set(goes(wasClosed))]]);
				if (wasFiltered) {
					// The one picked over the table stays picked, or what its items are in now; a new group shows unless all its items were left out.
					const picks = wasFiltered.one ? order.filter((k) => same.from.get(k)?.some((o) => wasFiltered.shown.has(o))) : [], kept = picks.filter((k) => wasFiltered.shown.has(same.is.get(k) ?? ""));
					const shows = (k: string) => { if (wasFiltered.one) return (kept.length ? kept : picks).includes(k); const x = same.is.get(k); return x !== undefined ? wasFiltered.shown.has(x) : !!same.from.get(k)?.some((o) => wasFiltered.shown.has(o)); };
					place.filtered = new Map([...(place.filtered ?? []), [key, { hidden: new Set(order.filter((k) => !shows(k))), shown: new Set(order.filter(shows)), one: wasFiltered.one && (kept.length ? kept : picks).length === 1 }]]);
				}
				if (place.lineOrder?.size) place.lineOrder = new Map([...place.lineOrder].flatMap(([line, n]): [string, number][] => {
					const path = (JSON.parse(line) as [string, string][]).map(([field, k]) => ({ field, key: field === key ? regroupedTo.get(k)?.[0] : k }));
					return path.every((x): x is { field: string; key: string } => x.key !== undefined) ? [[lineKey(path), n]] : [];
				}));
			}
		}
	}
	if (picked) {
		// What goes by a group goes by the same one now: a sort by its column, a value compared with it.
		const f = picked.field, g = groupField(width, f, "group"), now = groups.length ? place.own?.find((x) => x.base === f) : undefined, old = found.fields.place.own?.find((x) => x.base === f), across = [...wants.rows, ...wants.cols].includes(g);
		const inNow = (key: string) => { const i = picked.items.find((x) => x.key === key), k = i && now ? now.index(i.value, i.key !== keyOf(i.value)) : null; return k === null ? undefined : ownKey(k); };
		wants = {
			...wants,
			sorts: wants.sorts?.flatMap((s) => {
				if (!s.at?.some((x) => x.field === g || x.field === f)) return [s];
				const at = s.at.flatMap((x) => (x.field !== g ? [x] : now ? [{ field: g, key: regroupedTo.get(x.key)?.[0] }] : [])), own = at.find((x) => x.field === f);
				if (own?.key !== undefined && now && across && !at.some((x) => x.field === g)) at.unshift({ field: g, key: inNow(own.key) });
				// By one that's gone, its items stay in the order they're in.
				return at.length && at.every((x): x is { field: number; key: string } => x.key !== undefined) ? [{ ...s, at }] : [];
			}),
			values: wants.values.map((v) => {
				const k = v.show?.base === g && old && now ? old.items.findIndex((x) => x === v.show!.item) : -1, to = k < 0 ? undefined : regroupedTo.get(ownKey(k))?.[0];
				return to === undefined ? v : { ...v, show: { ...v.show!, item: now!.items[Number(to.slice(1))]! } };
			}),
		};
	}
	// A value shown as a percentage now, or no longer, takes the format for it.
	const nth = (of: PivotSpec, i: number) => of.values.slice(0, i).filter((_, j) => valueKey(of, j, width) === valueKey(of, i, width)).length;
	const formats = new Map([...(place.valueFormats ?? [])].map(([k, v]) => [k, [...v]]));
	wants.values.forEach((v, i) => {
		const key = valueKey(wants, i, width), n = nth(wants, i), was = fields.spec.values.find((_, j) => valueKey(fields.spec, j, width) === key && nth(fields.spec, j) === n);
		const list = formats.get(key);
		if (list && was && isPercent(was.show?.as) !== isPercent(v.show?.as)) list[n] = undefined;
	});
	place.valueFormats = formats;
	// Picking another layout gives it to every field.
	if (wants.layout !== fields.spec.layout) { delete place.forms; delete place.valuesForm; }
	// A field no longer sorted by a value keeps its items in the order they were shown.
	const was = found.was, listed = found.index();
	const keyOfField = (n: number) => { const u = fieldUnit(width, n); return fieldKey(fields.headings[u.field] ?? "", u.unit); };
	const loose = new Set((fields.spec.sorts ?? []).filter((s) => s.measure !== undefined && !wants.sorts?.some((x) => x.field === s.field)).map((s) => keyOfField(s.field)));
	if (loose.size && typeof was !== "string") {
		place.itemOrder = new Map(place.itemOrder);
		for (const [lines, axis] of [[was.shape.rows, was.shape.rowOrder], [was.shape.cols, was.shape.colOrder]] as const) axis.forEach((f, L) => {
			const at = listed[f];
			if (at && loose.has(at.key)) place.itemOrder!.set(at.key, inOneOrder(lines.map((l) => l.path), L).flatMap((k) => at.items[k] ?? []));
		});
	}

	if (away) found.tied ??= { slicers: new Set(), timelines: new Set() };

	// The old pivot table and its cache go.
	const pkg = await openPackage(data, parseXml);
	const ctXml = await pkg.read("[Content_Types].xml");
	const ct = ctXml ? parseXml(ctXml) : null;
	const dropType = (path: string) => {
		for (const o of ct ? Array.from(ct.getElementsByTagNameNS("*", "Override")) : []) if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === path.toLowerCase()) o.parentNode?.removeChild(o);
	};
	const dropPart = (path: string) => {
		const name = pkg.find(path);
		if (name) pkg.zip.remove(name);
		const rels = pkg.find(relsPath(path));
		if (rels) pkg.zip.remove(rels);
		dropType(path);
	};
	const dropRel = async (owner: string, target: string): Promise<string | null> => {
		const relsName = pkg.find(relsPath(owner));
		if (!relsName) return null;
		const doc = parseXml(await pkg.zip.file(relsName)!.async("string"));
		let id: string | null = null;
		for (const r of Array.from(doc.getElementsByTagNameNS("*", "Relationship"))) {
			if (resolveTarget(owner, r.getAttribute("Target") ?? "").toLowerCase() === target.toLowerCase()) {
				id = r.getAttribute("Id");
				r.parentNode?.removeChild(r);
			}
		}
		pkg.zip.file(relsName, serialize(doc));
		return id;
	};
	dropPart(defPath);
	await dropRel(await pkg.sheetPath(sheet), defPath);
	let cacheRid: string | null = null;
	// Slicers and timelines name its cache, so it goes back on it.
	if (!shared && !found.tied) {
		const cacheRels = await pkg.read(relsPath(cachePath));
		for (const r of cacheRels ? Array.from(parseXml(cacheRels).getElementsByTagNameNS("*", "Relationship")) : []) {
			if ((r.getAttribute("Type") ?? "").endsWith("/pivotCacheRecords")) dropPart(resolveTarget(cachePath, r.getAttribute("Target") ?? ""));
		}
		dropPart(cachePath);
		cacheRid = await dropRel(pkg.wbPath, cachePath);
	}
	const wbDoc = parseXml((await pkg.read(pkg.wbPath))!);
	for (const pc of Array.from(wbDoc.getElementsByTagNameNS("*", "pivotCache"))) {
		const rid = pc.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? pc.getAttribute("r:id");
		if (cacheRid && rid === cacheRid) pc.parentNode?.removeChild(pc);
	}
	const caches = wbDoc.getElementsByTagNameNS("*", "pivotCaches")[0];
	if (caches && !kids(caches, "pivotCache").length) caches.parentNode?.removeChild(caches);
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(wbDoc));
	if (ct) pkg.zip.file(pkg.find("[Content_Types].xml") ?? "[Content_Types].xml", serialize(ct));
	let bytes = await save(pkg.zip);

	// Its cells are cleared, values and formats, before it's laid out again.
	const wb = await readWorkbook(data, parseXml);
	const ws = wb.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())!;
	const within = (areas: Rect[], r: number, c: number) => areas.some((a) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2);
	const inOld = (r: number, c: number) => within(fields.areas, r, c);
	const clear: CellEdit[] = [];
	for (const ref of [...ws.cells.keys(), ...(ws.blank?.keys() ?? [])]) {
		const m = /^([A-Z]+)(\d+)$/.exec(ref);
		if (m && inOld(Number(m[2]), colToIndex(m[1]!))) clear.push({ sheet: ws.name, ref, value: null, style: 0 });
	}
	if (clear.length) bytes = await applyEdits(bytes, clear, parseXml, serialize);
	if (typeof was !== "string" && was.layout.merges.length) bytes = await moveMerges(bytes, ws.name, fields.areas[0]!, [], parseXml, serialize);
	const made = await createPivot(bytes, wants, parseXml, serialize, place);

	// As Excel asks before a pivot table grows over cells that aren't empty, Ingot won't.
	const now = rectOf(made.ref)!;
	const others: Rect[] = [];
	const sheetRels = await pkg.read(relsPath(await pkg.sheetPath(sheet)));
	for (const r of sheetRels ? Array.from(parseXml(sheetRels).getElementsByTagNameNS("*", "Relationship")) : []) {
		const x = (r.getAttribute("Type") ?? "").endsWith("/pivotTable") ? await pkg.read(resolveTarget(await pkg.sheetPath(sheet), r.getAttribute("Target") ?? "")) : null;
		if (x) others.push(...pivotAreas(parseXml(x)));
	}
	const over = blocked([now, ...pageCells(now, pages)], fields.areas, ws, wb, others);
	if (over) throw new PivotError(over);
	let bytesNow = made.bytes;
	if (found.tied) {
		const back = await rejoinCache(bytesNow, made.path, cachePath, found.root, found.tied, new Set((place.own ?? []).filter((g) => !g.made).map((g) => (g.name || fields.headings[g.base] || "").trim().toLowerCase())), wants.rect.r2 - wants.rect.r1, found.date1904, parseXml, serialize);
		if (typeof back === "string") throw new PivotError(`Ingot can't change this pivot table's fields: ${back}.`);
		bytesNow = back;
	}
	if (found.formats.areas.length || found.formats.charts.length || found.formats.rules.length) {
		// The formats kept with it go to the same fields, items and values, where they are now.
		const next = await findPivot(bytesNow, sheet, now.r1, now.c1, parseXml);
		if (typeof next === "string" || (typeof next.was === "string" && (found.formats.areas.length || found.formats.rules.length))) throw new PivotError("Ingot can't put the pivot table's own formats back after this change. Change it in Excel.");
		const before = found.index().map((x) => (x && regroupedKeys.has(x.key) ? { ...x, items: x.items.map((ks) => ks.flatMap((k) => regroupedTo.get(k) ?? [])) } : x)), after = next.index();
		// A value summarised another way is still that value, unless another is a closer match.
		const from = fields.spec.values, to = wants.values, goes = new Map<number, number>();
		from.forEach((_, d) => { const i = to.findIndex((_x, j) => valueKey(wants, j, width) === valueKey(fields.spec, d, width) && nth(wants, j) === nth(fields.spec, d)); if (i >= 0) goes.set(d, i); });
		from.forEach((v, d) => { if (goes.has(d)) return; const taken = new Set(goes.values()), i = to.findIndex((x, j) => x.field === v.field && !taken.has(j)); if (i >= 0 && calcAt(width, v.field) < 0) goes.set(d, i); });
		const root = parseXml((await (await openPackage(bytesNow, parseXml)).read(made.path))!).documentElement, shape = typeof next.was === "string" ? null : shapeFor(next.was);
		const axes: [string, number[]][] = [["axisRow", shape?.rowOrder ?? []], ["axisCol", shape?.colOrder ?? []], ["axisPage", kids(kid(root, "pageFields"), "pageField").map((p) => Number(p.getAttribute("fld")))]];
		const at = (f: number) => { const old = before[f]; return old ? after.findIndex((x) => x?.key === old.key) : -1; };
		const wasCompact = typeof found.was !== "string" && shapeFor(found.was).compact;
		const field = (f: number) => {
			const old = before[f], now = at(f);
			return now < 0 ? null : { field: now, item: (k: number) => { const i = after[now]!.items.findIndex((ks) => ks.some((x) => old!.items[k]?.includes(x))); return i < 0 ? null : i; } };
		}, value = (d: number) => goes.get(d) ?? null;
		const xml = carryFormats(found.formats.areas, field, value, (f, axis, was) => {
			// The compact form has one heading for all of an axis: its first field's.
			const all = axes.find(([a]) => a === axis)?.[1] ?? [];
			if (shape?.compact && wasCompact && axis !== "axisPage" && was === 0 && all.length) return { field: all[0]!, axis, at: 0 };
			const now = at(f), [name, order] = axes.find(([, fs]) => fs.includes(now)) ?? [];
			if (now < 0 || !name || !order) return null;
			const k = order.indexOf(now);
			return shape?.compact && name !== "axisPage" && k > 0 ? null : { field: now, axis: name, at: k };
		}) + carryRules(found.formats.rules, field, value) + carryChartFormats(found.formats.charts, field, value);
		if (xml || found.formats.rules.length) {
			const p = await openPackage(bytesNow, parseXml), def = (await p.read(made.path))!, root = parseXml(def.replace("</dataFields>", `</dataFields>${xml}`));
			if (found.formats.rules.length) {
				// Its rules in the sheet go where their items are now, or away with them.
				const now = shape ? rulePlaces(pivotRules(root.documentElement)!, shape, rectOf(made.ref)!) : new Map<string, string>();
				const left = new Set(pivotRules(root.documentElement)!.map((r) => r.priority)), places = new Map(found.formats.rules.filter((r) => !shape?.emptied || !left.has(r.priority) || now.has(r.priority)).map((r) => [r.priority, now.get(r.priority) ?? ""])), path = p.find(await p.sheetPath(sheet))!, doc = parseXml((await p.read(path))!);
				placeRules(doc, places);
				dropRules(root.documentElement, places);
				p.zip.file(path, serialize(doc));
			}
			p.zip.file(p.find(made.path)!, serialize(root));
			bytesNow = await save(p.zip);
			const areas = formatAreas(root.documentElement)!, w = rectOf(made.ref)!;
			const changes = !shape ? new Map<string, CellFormat>() : formatChanges(areas, areas.map((a) => found.formats.looks[found.formats.areas.findIndex((x) => x.dxf === a.dxf)]!), shape);
			if (changes.size) bytesNow = await applyCellFormats(bytesNow, sheet, new Map([...changes].map(([at, f]) => { const [r, c] = at.split(",").map(Number); return [`${indexToCol(w.c1 + c! - 1)}${w.r1 + r! - 1}`, f]; })), parseXml, serialize);
		}
	}
	const drawn = await followPivots(data, bytesNow, parseXml, serialize);
	return { bytes: drawn.bytes, ref: made.ref, charts: drawn.left };
}

/** Whether a value is past the first or last of a group's range, at an end that's Excel's to set. */
function pastEnd(range: El, v: CellValue, date1904: boolean): boolean {
	if (typeof v !== "number") return false;
	const dates = (range.getAttribute("groupBy") ?? "range") !== "range";
	const end = (a: string) => { const x = range.getAttribute(a); return x === null || x === "" ? NaN : dates ? Date.parse(`${x.replace(/Z$/, "")}Z`) / 1000 : Number(x); };
	const at = dates ? secondsOf(v, date1904) : v;
	return (!off(range.getAttribute("autoStart")) && at < end(dates ? "startDate" : "startNum")) || (!off(range.getAttribute("autoEnd")) && at > end(dates ? "endDate" : "endNum"));
}

/** An element of the file as text without prefixes, to put in a definition Ingot writes. */
function plainXml(el: El): string {
	const attrs = Array.from(el.attributes).filter((a) => a.name !== "xmlns" && !a.name.includes(":")).map((a) => ` ${a.name}="${a.value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;")}"`).join("");
	const inner = Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1 && (n as El).localName !== "extLst").map(plainXml).join("");
	return `<${el.localName}${attrs}${inner ? `>${inner}</${el.localName}>` : "/>"}`;
}

/** The workbook's styles part as text, or "" when it has none. */
async function readStylesXml(data: Uint8Array, parseXml: ParseXml): Promise<string> {
	const pkg = await openPackage(data, parseXml);
	const rels = parseXml((await pkg.read(relsPath(pkg.wbPath))) ?? "<Relationships/>");
	const rel = Array.from(rels.getElementsByTagNameNS("*", "Relationship")).find((r) => (r.getAttribute("Type") ?? "").endsWith("/styles"));
	return rel ? (await pkg.read(resolveTarget(pkg.wbPath, rel.getAttribute("Target") ?? ""))) ?? "" : "";
}

function unescapeXml(s: string): string {
	return s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
}
