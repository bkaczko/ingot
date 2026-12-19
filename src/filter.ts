// Filters as Excel's Data › Filter and a table's header buttons have them: reading which values each column shows,
// working out which rows that hides, and saving a change. Ingot changes the plain "show these values" kind of filter;
// a column filtered some other way (by condition, colour, top 10, or date groups) is kept as it is.
import { indexToCol, newElement, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { Sheet } from "./xlsx";
import { insertInOrder } from "./xlsx-write";
import { openPackage, setHidden } from "./styles";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;
export interface Rect { r1: number; c1: number; r2: number; c2: number }

/** One column's filter: the values it shows (as displayed, any case), and whether empty cells show; or another kind. */
export type ColumnFilter = { values: string[]; blank: boolean } | { other: true };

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
		const filters = /<(?:\w+:)?filters\b([^>]*?)(\/>|>([\s\S]*?)<\/(?:\w+:)?filters>)/.exec(inner);
		const plain = filters && !/<(?:\w+:)?dateGroupItem\b/.test(filters[3] ?? "") && !/\bcalendarType\s*=/.test(filters[1]!);
		columns.set(range.c1 + id, plain ? {
			values: [...(filters[3] ?? "").matchAll(/<(?:\w+:)?filter\b[^>]*?\bval\s*=\s*"([^"]*)"/g)].map((v) => attrText(v[1]!)),
			blank: /\bblank\s*=\s*["'](1|true)["']/.test(filters[1]!),
		} : { other: true });
	}
	return { range, table, columns };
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
export function hiddenBy(sheet: Sheet, f: AutoFilter): { hide: number[]; show: number[] } {
	const cols = [...f.columns].map(([col, cf]) => {
		if ("other" in cf) throw new FilterError("Another column here is filtered by a condition, colour or date group, which Ingot can't work out. Change this filter in Excel.");
		return { col, keep: new Set(cf.values.map((v) => v.toLowerCase())), blank: cf.blank };
	});
	const hide: number[] = [], show: number[] = [];
	for (let row = f.range.r1 + 1; row <= f.range.r2; row++) {
		const out = cols.some(({ col, keep, blank }) => {
			const text = shown(sheet, row, col);
			return text ? !keep.has(text.toLowerCase()) : !blank;
		});
		(out ? hide : show).push(row);
	}
	return { hide, show };
}

/**
 * Saves a filter: `columns` replaces its filter columns (empty: nothing filtered), and the rows are hidden or shown to
 * match. `add` gives the sheet a filter over `range` first; `remove` takes the sheet's filter away, showing its rows.
 */
export async function saveFilter(data: Uint8Array, sheet: Sheet, f: AutoFilter, how: { columns?: Map<number, ColumnFilter>; add?: boolean; remove?: boolean }, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const columns = how.remove ? new Map<number, ColumnFilter>() : how.columns ?? f.columns;
	// Works out the rows first: a column filtered another way stops it here.
	const rows = how.remove
		? { hide: [] as number[], show: Array.from({ length: f.range.r2 - f.range.r1 }, (_, i) => f.range.r1 + 1 + i) }
		: hiddenBy(sheet, { ...f, columns });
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
			const fs = newElement(doc, "filters");
			if (cf.blank) fs.setAttribute("blank", "1");
			for (const v of cf.values) {
				const el = newElement(doc, "filter");
				el.setAttribute("val", v);
				fs.appendChild(el);
			}
			fc.appendChild(fs);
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
