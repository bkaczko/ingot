// Changing an existing pivot table's fields, as Excel's field list does: the pivot table is laid out again in its place
// from the same cells, keeping its name, look and its values' own names. Ingot does this only for pivot tables it can
// lay out again without losing anything Excel would keep (filters, groups, calculated fields, other layouts…).
import { PivotError, createPivot, keyOf, order } from "./pivot-create";
import type { PivotFn, PivotPlace, PivotSpec } from "./pivot-create";
import { headingIndex, headingOf } from "./pivot-refresh";
import { BUILTIN_FORMATS } from "./styles";
import { openPackage, save } from "./styles";
import type { Rect } from "./styles";
import { colToIndex, indexToCol, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { CellValue, ParseXml } from "./xlsx";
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
const TABLE_SET = new Set(["name", "cacheId", "dataOnRows", "dataPosition", "grandTotalCaption", "rowHeaderCaption", "colHeaderCaption", "updatedVersion", "minRefreshableVersion", "createdVersion", "outline", "outlineData"]);
const FIELD_SET = new Set(["name", "axis", "dataField", "showAll"]);
const optionsOf = (el: El, set: Set<string>): Record<string, string> => Object.fromEntries(Array.from(el.attributes).filter((a) => !a.name.includes(":") && a.name !== "xmlns" && !set.has(a.name)).map((a) => [a.name, a.value]));

/** A cache item as the cell value it stands for. */
function itemValue(el: El | undefined, date1904: boolean): CellValue {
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

/** A pivot table's fields as the pivot window shows them, and what's needed to lay it out again. */
export interface PivotFields {
	name: string;
	/** Its source, as `createPivot` takes it. */
	spec: PivotSpec;
	/** The source's headings, for the window. */
	headings: string[];
	/** Where it is, as "A3:D9", and its filters' rows above. */
	ref: string;
	place: PivotPlace;
	/** Its area now, filters included: cleared before it's laid out again. */
	area: Rect;
}

const rectOf = (ref: string): Rect | null => {
	const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref.trim());
	if (!m) return null;
	const c1 = colToIndex(m[1]!.toUpperCase()), r1 = Number(m[2]);
	return { r1, c1, r2: m[4] ? Number(m[4]) : r1, c2: m[3] ? colToIndex(m[3].toUpperCase()) : c1 };
};

interface Found {
	fields: PivotFields;
	defPath: string;
	cachePath: string;
	/** Other pivot tables use its cache too: it stays for them, and this one gets its own. */
	shared: boolean;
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
		const area: Rect = { ...where, r1: pages.length ? where.r1 - pages.length - 1 : where.r1 };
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
		for (const n of Object.keys(pkg.zip.files)) {
			if (!/(slicerCaches|timelineCaches)\/[^/]+\.xml$/i.test(n)) continue;
			const doc = parseXml(await pkg.zip.file(n)!.async("string"));
			if (Array.from(doc.getElementsByTagNameNS("*", "pivotTable")).some((p) => nameOf(p, "name") === name)) return no("a slicer or timeline filters it");
		}
		const src = kid(kid(croot, "cacheSource"), "worksheetSource");
		if (kid(croot, "cacheSource")?.getAttribute("type") !== "worksheet" || !src) return no("it summarises data from outside the workbook");
		const srcRect = rectOf(src.getAttribute("ref") ?? "");
		if (src.getAttribute("name") || !srcRect || src.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") || src.getAttribute("r:id")) return no("it summarises a table, a name or another workbook");
		const srcSheet = src.getAttribute("sheet") ?? sheetName;
		const cacheFields = kids(kid(croot, "cacheFields"), "cacheField");
		if (cacheFields.some((f) => f.getAttribute("formula") !== null || kid(f, "fieldGroup") || off(f.getAttribute("databaseField")))) return no("it has grouped or calculated fields");
		if (kid(root, "calculatedItems") || kid(croot, "calculatedItems")) return no("it has calculated items");
		if (kids(kid(root, "filters"), "filter").length) return no("it has label or value filters");
		const pivotFields = kids(kid(root, "pivotFields"), "pivotField");
		const hasItems = (pf: El) => kids(kid(pf, "items"), "item");
		if (pivotFields.some((pf) => hasItems(pf).some((it) => on(it.getAttribute("h")) || off(it.getAttribute("sd"))))) return no("some of its items are hidden or collapsed");
		if (pivotFields.some((pf) => off(pf.getAttribute("defaultSubtotal")) || off(pf.getAttribute("subtotalTop")) || ["sumSubtotal", "countASubtotal", "avgSubtotal", "maxSubtotal", "minSubtotal", "productSubtotal", "countSubtotal", "stdDevSubtotal", "stdDevPSubtotal", "varSubtotal", "varPSubtotal"].some((a) => on(pf.getAttribute(a))))) return no("its subtotals aren't the usual ones");
		if (pivotFields.some((pf) => off(pf.getAttribute("compact")) || off(pf.getAttribute("outline")) || ["descending"].includes(pf.getAttribute("sortType") ?? "") || kid(pf, "autoSortScope")) || off(root.getAttribute("compact")) || off(root.getAttribute("outline")) || off(root.getAttribute("compactData"))) return no("it's laid out or sorted other than Excel's default way");
		if (off(root.getAttribute("rowGrandTotals")) || off(root.getAttribute("colGrandTotals"))) return no("it hides its grand totals");
		const rowFields = kids(kid(root, "rowFields"), "field").map((f) => Number(f.getAttribute("x")));
		if (on(root.getAttribute("showError")) || off(root.getAttribute("showMissing"))) return no("it shows errors or empty values its own way");
		if ([...rowFields, ...kids(kid(root, "colFields"), "field").map((f) => Number(f.getAttribute("x")))].some((f) => f >= 0 && pivotFields[f] && !off(pivotFields[f].getAttribute("showAll")))) return no("a row or column field shows its items that have no data");
		if (rowFields.includes(-2)) return no("its values are in rows");
		const colFields = kids(kid(root, "colFields"), "field").map((f) => Number(f.getAttribute("x")));
		if (colFields.includes(-2) && colFields.at(-1) !== -2) return no("its values are among its column fields");
		const pageEls = pages;
		if (pageEls.some((p) => p.getAttribute("item") !== null) || Number(loc.getAttribute("colPageCount") ?? "1") > 1) return no("a filter field has a pick or the filters are in several columns");
		const dataEls = kids(kid(root, "dataFields"), "dataField");
		if (dataEls.some((d) => (d.getAttribute("showDataAs") ?? "normal") !== "normal" || Array.from(d.getElementsByTagNameNS("*", "dataField")).some((e) => e !== d && e.getAttribute("pivotShowAs")))) return no("it shows values as a percent, a difference or a rank");
		if (dataEls.some((d) => !FNS.has(d.getAttribute("subtotal") ?? "sum"))) return no("a value is summarised in a way Ingot doesn't know");
		// Looks Ingot would lay out again without: a value's number format, names given to fields, items or headings, and formats kept with the pivot table.
		// (A value's format, and renamed fields and headings, are kept; renamed items, and what errors and blanks show, aren't.)
		if (pivotFields.some((pf) => hasItems(pf).some((it) => it.getAttribute("n") !== null)) || ["errorCaption", "missingCaption"].some((a) => root.getAttribute(a) !== null)) return no("it has items renamed, or words of its own for errors or blanks");
		if (["formats", "conditionalFormats", "chartFormats"].some((k) => kids(kid(root, k), k.replace(/s$/, "")).length)) return no("it keeps formats of its own");
		if (pivotFields.some((pf) => Array.from(pf.getElementsByTagNameNS("*", "pivotField")).some((x) => on(x.getAttribute("fillDownLabels"))))) return no("it repeats item labels");
		if (pivotFields.some((pf) => on(pf.getAttribute("insertBlankRow")) || on(pf.getAttribute("insertPageBreak"))) || off(root.getAttribute("showHeaders")) || on(root.getAttribute("mergeItem"))) return no("it has blank rows or page breaks after items, or its labels merged or headers hidden");

		// Its fields, by the source's headings now (the cache's names may be older).
		const wb = await readWorkbook(data, parseXml);
		const source = wb.sheets.find((s) => s.name.toLowerCase() === srcSheet.toLowerCase());
		if (!source) return no(`its source sheet "${srcSheet}" is missing`);
		const heads = Array.from({ length: srcRect.c2 - srcRect.c1 + 1 }, (_, i) => headingOf(source.cells.get(`${indexToCol(srcRect.c1 + i)}${srcRect.r1}`)));
		const headings = heads.map((h) => h.text);
		const byName = (f: number) => (cacheFields[f] ? headingIndex(heads, nameOf(cacheFields[f], "name") ?? "") : -1);
		const map = (fs: number[]) => fs.map(byName);
		const spec: PivotSpec = {
			sheet: source.name,
			rect: srcRect,
			rows: map(rowFields),
			cols: map(colFields.filter((f) => f >= 0)),
			values: dataEls.map((d) => ({ field: byName(Number(d.getAttribute("fld"))), fn: (d.getAttribute("subtotal") ?? "sum") as PivotFn })),
			pages: map(pageEls.map((p) => Number(p.getAttribute("fld")))),
		};
		if ([...spec.rows, ...spec.cols, ...(spec.pages ?? []), ...spec.values.map((v) => v.field)].some((f) => f < 0)) return no("a field it uses has lost its heading; refresh it in Excel first");
		// A field summarised the same way twice has a name and a format for each.
		const keep = <T>(to: Map<string, T[]>, i: number, x: T) => { const k = `${spec.values[i]!.field}:${spec.values[i]!.fn}`; to.set(k, [...(to.get(k) ?? []), x]); };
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
		pivotFields.forEach((pf, f) => {
			const heading = headings[byName(f)]?.trim().toLowerCase();
			if (!heading) return;
			const own = nameOf(pf, "name");
			if (own !== null) fieldNames.set(heading, own);
			fieldOptions.set(heading, optionsOf(pf, FIELD_SET));
			// Items moved by hand, or in a list's order (Jan, Feb, Mar), stay in that order; sorted ones are sorted again.
			if (pf.getAttribute("sortType") === "ascending") return;
			const shared = Array.from(kid(cacheFields[f], "sharedItems")?.childNodes ?? []).filter((n): n is El => n.nodeType === 1);
			const items = hasItems(pf).filter((it) => it.getAttribute("x") !== null).map((it) => itemValue(shared[Number(it.getAttribute("x"))], wb.date1904 ?? false));
			if (items.some((v, i) => i > 0 && order(items[i - 1]!, v) > 0)) itemOrder.set(heading, items.map(keyOf));
		});
		const caption = (a: string) => nameOf(root, a) ?? undefined;
		const captions = { row: caption("rowHeaderCaption"), col: caption("colHeaderCaption"), grand: caption("grandTotalCaption") };
		const place: PivotPlace = { sheet: sheetName, row: where.r1, col: where.c1, name, style, valueNames, valueFormats, fieldNames, captions, styleOptions, itemOrder, fieldOptions, options: optionsOf(root, TABLE_SET), missingItemsLimit: croot.getAttribute("missingItemsLimit") ?? undefined,
			noValuesRow: /\bhideValuesRow\s*=\s*"(?:1|true)"/.test(ext ?? "") || loc.getAttribute("firstHeaderRow") === "0", ...(extLst ? { extLst } : {}) };
		return { fields: { name, spec, headings, ref: `${indexToCol(where.c1)}${where.r1}:${indexToCol(where.c2)}${where.r2}`, place, area }, defPath, cachePath, shared: sharers > 1 };
	}
	return "Select a cell of a pivot table first.";
}

/** The fields of the pivot table at (row, col), for the pivot window, or why Ingot can't change them. */
export async function pivotFieldsAt(data: Uint8Array, sheet: string, row: number, col: number, parseXml: ParseXml): Promise<PivotFields | string> {
	const found = await findPivot(data, sheet, row, col, parseXml);
	return typeof found === "string" ? found : found.fields;
}

/**
 * Lays the pivot table at (row, col) out again with `spec`'s fields, in its place: it keeps its top left (moving down
 * only to fit more filters above), its name, look and its values' own names. Refuses, as Excel asks first, if it would
 * grow over cells that aren't empty.
 */
export async function changePivot(data: Uint8Array, sheet: string, row: number, col: number, spec: PivotSpec, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; ref: string }> {
	const found = await findPivot(data, sheet, row, col, parseXml);
	if (typeof found === "string") throw new PivotError(found);
	const { fields, defPath, cachePath, shared } = found;
	const pages = spec.pages?.length ?? 0;
	// The table's first row stays where it is when there's room above for its filters.
	const lead = Math.max(3, pages + 2) - 1;
	const top = Math.max(fields.place.row, pages ? pages + 2 : 1);
	const place: PivotPlace = { ...fields.place, row: top - lead };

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
	if (!shared) {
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
	const a = fields.area;
	const inOld = (r: number, c: number) => r >= a.r1 && r <= a.r2 && c >= a.c1 && c <= a.c2;
	const clear: CellEdit[] = [];
	for (const ref of ws.cells.keys()) {
		const m = /^([A-Z]+)(\d+)$/.exec(ref);
		if (m && inOld(Number(m[2]), colToIndex(m[1]!))) clear.push({ sheet: ws.name, ref, value: null, style: 0 });
	}
	if (clear.length) bytes = await applyEdits(bytes, clear, parseXml, serialize);
	const made = await createPivot(bytes, spec, parseXml, serialize, place);

	// As Excel asks before a pivot table grows over cells that aren't empty, Ingot won't.
	const now = rectOf(made.ref)!;
	const area: Rect = { ...now, r1: pages ? now.r1 - pages - 1 : now.r1 };
	for (const [ref, cell] of ws.cells) {
		const m = /^([A-Z]+)(\d+)$/.exec(ref);
		if (!m || ((cell.value === null || cell.value === "") && !cell.formula)) continue;
		const r = Number(m[2]), c = colToIndex(m[1]!);
		if (r >= area.r1 && r <= area.r2 && c >= area.c1 && c <= area.c2 && !inOld(r, c)) throw new PivotError(`The pivot table would grow over ${ref}, which isn't empty. Move what's there, or the pivot table, first.`);
	}
	return { bytes: made.bytes, ref: made.ref };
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
