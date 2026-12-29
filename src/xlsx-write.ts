// Edits cells in an .xlsx file in place. Only the worksheets with edited cells (and, when formulas change, the workbook's
// calculation settings) are rewritten; every other part of the file is copied as it was, so charts, comments, styles,
// pivot tables and anything Ingot doesn't understand survive the save.
import { blockFinder } from "./blocks";
import type { RichRun } from "./styles";
import JSZip from "jszip";
import { escapeText, indexToCol, newElement, parseA1, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { CellValue, ParseXml } from "./xlsx";
import { moveFormula } from "./refs";
import { ColumnRename, columnAttr, nameColumns, renameColumns } from "./tables";

export type SerializeXml = (doc: Document) => string;

export interface CellEdit {
	sheet: string;
	ref: string;
	/** null clears the cell's content (its formatting stays). */
	value: string | number | boolean | null;
	/** Formula text without the leading "=". `value` is then its calculated result, saved so other apps can show it. */
	formula?: string;
	/** Only update the saved result of the formula already in the cell (after a recalculation); the formula is kept as is. */
	resultOnly?: boolean;
	/** Give the cell this format from the file's style list (0 for none); left as it is when not given. */
	style?: number;
	/** The looks of a text value's parts (a cell's rich text moved or copied); saved only if they spell out `value`. */
	rich?: RichRun[];
	/** A formula moved from a cell that didn't spill: saved as the old kind, as it was, even if it could spill. */
	legacy?: boolean;
	/** A formula worked out over whole ranges (an array formula moved or copied): saved as a dynamic array, whatever it holds. */
	array?: boolean;
	/** `value` is an error, like #N/A, kept as an error rather than as text (Paste special › Values of an error). */
	error?: boolean;
	/** The file's number for a picture in the cell or a linked data type, moved or copied with `value`. */
	vm?: string;
}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export interface WriteOptions {
	/** Ask spreadsheet apps to recalculate on open even if no formula changed (Ingot couldn't recalculate this time). */
	recalcOnOpen?: boolean;
	/** Dynamic array formulas whose results fill other cells than the file says, with those results. */
	arrays?: { sheet: string; ref: string; values: CellEdit["value"][][] }[];
}

export async function applyEdits(data: ArrayBuffer | Uint8Array, edits: CellEdit[], parseXml: ParseXml, serialize: SerializeXml, options: WriteOptions = {}): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data);
	const find = (path: string) => {
		const want = path.toLowerCase();
		let hit: string | undefined;
		zip.forEach((name) => {
			// The last match wins, as in the reader, when a zip has two names differing only in case.
			if (name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase() === want) hit = name;
		});
		return hit;
	};
	const read = async (path: string) => {
		const name = find(path);
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};

	const wbPath = await workbookPath(read, parseXml);
	const wbXml = await read(wbPath);
	if (!wbXml) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const wbDoc = parseXml(wbXml);
	const wbRelsPath = relsPath(wbPath);
	const wbRelsXml = await read(wbRelsPath);
	const wbRels = wbRelsXml ? parseXml(wbRelsXml) : null;
	const relTargets = new Map<string, { el: Element; target: string; type: string }>();
	for (const r of wbRels ? Array.from(wbRels.getElementsByTagNameNS("*", "Relationship")) : []) {
		relTargets.set(r.getAttribute("Id") ?? "", { el: r, target: resolveTarget(wbPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")), type: r.getAttribute("Type") ?? "" });
	}

	const bySheet = new Map<string, CellEdit[]>();
	for (const a of options.arrays ?? []) bySheet.set(a.sheet.toLowerCase(), []);
	for (const e of edits) {
		const key = e.sheet.toLowerCase(), list = bySheet.get(key);
		if (list) list.push(e);
		else bySheet.set(key, [e]);
	}

	// A formula typed with a function that spills (FILTER, UNIQUE, GROUPBY…) is saved as Excel saves one: an array
	// formula marked with the dynamic array cell metadata. Without it Excel reads it as an old formula, showing one value.
	const ranges = edits.some((e) => e.formula && !e.array && !e.legacy) ? await rangeNames(zip, wbDoc) : () => false;
	const spillMeta = edits.some((e) => e.formula && (e.array || (!e.legacy && SPILLS.test(e.formula, ranges)))) ? await dynamicArrayMetadata(zip, find, read, wbPath, wbRels, parseXml, serialize) : null;

	// A table's column takes its name from its heading, so typing in the heading renames the column (as in Excel, which
	// otherwise finds fault with the file).
	const renamed: ColumnRename[] = [];
	const tableHeaders = async (sheetPath: string, sheetEdits: CellEdit[]): Promise<{ edits: CellEdit[]; renamed: ColumnRename[] }> => {
		const relsXml = await read(relsPath(sheetPath));
		let out = { edits: sheetEdits, renamed: [] as ColumnRename[] };
		for (const r of relsXml ? Array.from(parseXml(relsXml).getElementsByTagNameNS("*", "Relationship")) : []) {
			if (!(r.getAttribute("Type") ?? "").endsWith("/table")) continue;
			const path = find(resolveTarget(sheetPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
			if (!path) continue;
			const table = parseXml((await zip.file(path)!.async("string")).replace(/^\uFEFF/, ""));
			const named = nameColumns(table, out.edits);
			out = { edits: named.edits, renamed: [...out.renamed, ...named.renamed] };
			if (named.renamed.length) zip.file(path, serialize(table));
		}
		return out;
	};

	let formulasChanged = false;
	for (const sheetEl of Array.from(wbDoc.getElementsByTagNameNS("*", "sheet"))) {
		const name = sheetEl.getAttribute("name") ?? "";
		const sheetEdits = bySheet.get(name.toLowerCase());
		if (!sheetEdits) continue;
		bySheet.delete(name.toLowerCase());
		const rid = sheetEl.getAttributeNS(NS_REL, "id") ?? sheetEl.getAttribute("r:id") ?? "";
		const target = relTargets.get(rid)?.target;
		const zipName = target ? find(target) : undefined;
		if (!target || !zipName) throw new Error(`Can't find the worksheet part for "${name}".`);
		const doc = parseXml((await zip.file(zipName)!.async("string")).replace(/^\uFEFF/, ""));
		const headers = await tableHeaders(target, sheetEdits);
		if (editSheet(doc, headers.edits, spillMeta, ranges)) formulasChanged = true;
		const arrays = options.arrays?.filter((a) => a.sheet.toLowerCase() === name.toLowerCase()) ?? [];
		if (arrays.length && fillArrays(doc, arrays, new Set(sheetEdits.filter((e) => !e.resultOnly).map((e) => e.ref.toUpperCase())))) formulasChanged = true;
		renamed.push(...headers.renamed);
		zip.file(zipName, serialize(doc));
	}
	if (bySheet.size) throw new Error(`No sheet named "${[...bySheet.values()][0]![0]!.sheet}".`);

	if (renamed.length) {
		// Formulas that read a renamed column by name follow it.
		const follow = (doc: Document, names: string[]): boolean => {
			let any = false;
			for (const n of names) for (const el of Array.from(doc.getElementsByTagNameNS("*", n))) {
				if (children(el).length) continue; // its formula is in an <f> inside, done on its own
				const was = el.textContent ?? "";
				const now = renameColumns(was, renamed);
				if (now !== was) { el.textContent = now; any = true; }
			}
			return any;
		};
		for (const name of Object.keys(zip.files)) {
			if (zip.files[name]!.dir || !/(^|[\\/])(worksheets|tables)[\\/][^\\/]*\.xml$/i.test(name)) continue;
			const doc = parseXml((await zip.file(name)!.async("string")).replace(/^\uFEFF/, ""));
			if (follow(doc, ["f", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula"])) zip.file(name, serialize(doc));
		}
		if (follow(wbDoc, ["definedName"])) zip.file(find(wbPath) ?? wbPath, serialize(wbDoc));
		// A table's slicer names its column too.
		const caches = Object.keys(zip.files).filter((n) => /(^|[\\/])slicerCaches[\\/][^\\/]*\.xml$/i.test(n));
		const ids = new Map<string, string>();
		for (const name of caches.length ? Object.keys(zip.files) : []) {
			if (!/(^|[\\/])tables[\\/][^\\/]*\.xml$/i.test(name)) continue;
			const root = parseXml((await zip.file(name)!.async("string")).replace(/^\uFEFF/, "")).documentElement;
			ids.set(root.getAttribute("id") ?? "", (root.getAttribute("displayName") ?? root.getAttribute("name") ?? "").toLowerCase());
		}
		for (const name of caches) {
			const doc = parseXml((await zip.file(name)!.async("string")).replace(/^\uFEFF/, "")), root = doc.documentElement;
			const table = ids.get(doc.getElementsByTagNameNS("*", "tableSlicerCache")[0]?.getAttribute("tableId") ?? "none");
			const to = table && renamed.find((r) => r.tables.includes(table) && r.from.toLowerCase() === unescapeText(root.getAttribute("sourceName") ?? "").toLowerCase())?.to;
			if (!to) continue;
			root.setAttribute("sourceName", columnAttr(to));
			zip.file(name, serialize(doc));
		}
		formulasChanged = true;
	}

	if (formulasChanged || options.recalcOnOpen) {
		// Excel's calcChain lists formula cells; a stale one makes Excel "repair" the file, and Excel rebuilds it anyway.
		for (const [id, r] of relTargets) {
			if (!r.type.endsWith("/calcChain")) continue;
			const name = find(r.target);
			if (name) zip.remove(name);
			r.el.parentNode?.removeChild(r.el);
			relTargets.delete(id);
			const ct = await read("[Content_Types].xml");
			const ctName = find("[Content_Types].xml");
			if (ct && ctName) {
				const ctDoc = parseXml(ct);
				for (const o of Array.from(ctDoc.getElementsByTagNameNS("*", "Override"))) {
					if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === r.target.toLowerCase()) o.parentNode?.removeChild(o);
				}
				zip.file(ctName, serialize(ctDoc));
			}
		}
		if (wbRels) zip.file(find(wbRelsPath) ?? wbRelsPath, serialize(wbRels));
		// Ask spreadsheet apps to recalculate everything on open, in case a function Ingot can't calculate is involved.
		let calcPr = wbDoc.getElementsByTagNameNS("*", "calcPr")[0];
		if (!calcPr) {
			calcPr = newElement(wbDoc, "calcPr");
			insertInOrder(wbDoc.documentElement, calcPr, WORKBOOK_ORDER);
		}
		calcPr.setAttribute("fullCalcOnLoad", "1");
		zip.file(find(wbPath) ?? wbPath, serialize(wbDoc));
	}

	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** Whether a name in a formula is a range of cells: a defined name for one, or a table on its own. */
async function rangeNames(zip: JSZip, wbDoc: Document): Promise<(name: string) => boolean> {
	const found = new Set<string>();
	for (const n of Array.from(wbDoc.getElementsByTagNameNS("*", "definedName"))) if (SPILLS.test(n.textContent ?? "")) found.add((n.getAttribute("name") ?? "").toLowerCase());
	for (const path of Object.keys(zip.files)) {
		if (!/(^|[\\/])tables[\\/][^\\/]*\.xml$/i.test(path)) continue;
		const name = /\bdisplayName="([^"]*)"/.exec(await zip.file(path)!.async("string"))?.[1];
		if (name) found.add(name.toLowerCase());
	}
	return (name) => found.has(name.toLowerCase());
}

/** Functions whose result spills over cells (dynamic arrays), the older array ones included. */
const SPILL_FNS = /(?:^|[^\w.])(?:_xlfn\.)?(?:_xlws\.)?(?:FILTER|SORT|SORTBY|UNIQUE|SEQUENCE|RANDARRAY|GROUPBY|PIVOTBY|VSTACK|HSTACK|TOCOL|TOROW|WRAPROWS|WRAPCOLS|TAKE|DROP|CHOOSEROWS|CHOOSECOLS|EXPAND|TEXTSPLIT|MAKEARRAY|MAP|SCAN|BYROW|BYCOL|TRIMRANGE|_TRO_ALL|_TRO_LEADING|_TRO_TRAILING|TRANSPOSE|MMULT|MUNIT|MINVERSE|FREQUENCY|LINEST|LOGEST|TREND|GROWTH|ANCHORARRAY|OFFSET|INDIRECT)\s*\(/i;

/** Functions that take a range and give one value: a range inside one of them doesn't make the formula spill. */
const REDUCERS = new Set(("SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 PRODUCT COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS " +
	"AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS MAX MAXA MAXIFS MIN MINA MINIFS MEDIAN MODE MODE.SNGL STDEV STDEV.S STDEV.P STDEVA STDEVP " +
	"STDEVPA VAR VAR.S VAR.P VARA VARP VARPA LARGE SMALL RANK RANK.EQ RANK.AVG PERCENTILE PERCENTILE.INC PERCENTILE.EXC QUARTILE " +
	"QUARTILE.INC QUARTILE.EXC PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC VLOOKUP HLOOKUP LOOKUP MATCH INDEX ROWS COLUMNS AREAS " +
	"AND OR XOR CONCAT CONCATENATE TEXTJOIN NPV IRR XNPV XIRR MIRR CORREL COVAR COVARIANCE.P COVARIANCE.S PEARSON RSQ SLOPE " +
	"INTERCEPT STEYX FORECAST FORECAST.LINEAR SUBTOTAL AGGREGATE GEOMEAN HARMEAN AVEDEV DEVSQ KURT SKEW TRIMMEAN DSUM DCOUNT " +
	"DCOUNTA DAVERAGE DMAX DMIN DGET DPRODUCT DSTDEV DSTDEVP DVAR DVARP CELL ISREF ARRAYTOTEXT PERCENTOF").split(" "));

/**
 * Whether a formula can give more than one value, so it's saved as Excel saves a dynamic array (else Excel reads it
 * the old way and shows it with @): a spilling function, or a range that isn't inside a function that sums or looks
 * it up (=A1:A5, =A1:A5*2, =ROUND(A1:A5,0), =IF(A1>0,B1:B5,0)). Text in quotes doesn't count.
 */
export const SPILLS = {
	test(formula: string, isRange: (name: string) => boolean = () => false): boolean {
		const plain = formula.replace(/"(?:[^"]|"")*"/g, '""')
			// A table's column (Sales[Qty]) is a range; its own row's cell (Sales[@Qty]) and a heading aren't.
			.replace(/'(?:[^']|'')*'!|([\p{L}_\\][\p{L}\p{N}_.\\]*)\[((?:[^[\]']|'.|\[(?:[^[\]']|'.)*\])*)\]/gu, (all: string, table: string | undefined, inner: string | undefined) =>
				table === undefined ? all : /^\s*@|\[#(?:This Row|Headers|Totals)\]/i.test(inner ?? "") && !/\]\s*:\s*\[/.test(inner ?? "") ? "$A$1" : "$A$1:$A$2")
			// A name on its own, not part of a reference or a call.
			.replace(/([\p{L}\p{N}_.$!:'\\]+)([([])?/gu, (all: string, name: string, call?: string) => (!call && /^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name) && isRange(name) ? "$A$1:$A$2" : all));
		if (SPILL_FNS.test(plain)) return true;
		const range = /(?:'(?:[^']|'')+'!|[\p{L}_][\p{L}\p{N}_.]*!)?\$?[A-Za-z]{1,3}\$?\d*:\$?[A-Za-z]{0,3}\$?\d*(?![\w(])/uy;
		const stack: string[] = [];
		for (let i = 0; i < plain.length; i++) {
			const ch = plain[i]!;
			if (ch === "(") {
				const name = /([\p{L}_][\p{L}\p{N}_.]*)\s*$/u.exec(plain.slice(0, i))?.[1] ?? "";
				stack.push(name.toUpperCase().replace(/^(?:_XLFN\.)?(?:_XLWS\.)?/, ""));
			} else if (ch === ")") stack.pop();
			else if (/[\w$'.]/.test(ch) && (i === 0 || !/[\w.$]/.test(plain[i - 1]!))) {
				range.lastIndex = i;
				const m = range.exec(plain);
				if (!m || !/:\$?(?:[A-Za-z]{1,3}|\d)/.test(m[0])) continue;
				// The function the range is given to, past any brackets that only group.
				const fn = [...stack].reverse().find((f) => f !== "");
				if (fn === undefined || !REDUCERS.has(fn)) return true;
				// Worked on cell by cell before it's summed, as in SUM((A1:A9="x")*B1:B9), which only these take as it is.
				const near = /[-+*/^&=<>]\s*$/.test(plain.slice(0, i)) || /^\s*[-+*/^&=<>%]/.test(plain.slice(i + m[0].length));
				if (near && fn !== "SUMPRODUCT" && fn !== "LOOKUP") return true;
				i += m[0].length - 1;
			}
		}
		return false;
	},
};

const NS_DA = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

/** The part that says cells marked cm="1" hold dynamic arrays, as Excel writes it. */
export const DYNAMIC_METADATA = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="${NS_DA}"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>`;

/**
 * The same for array formulas held at the range they were entered in, as all of an .ods file's are. Cells marked so can
 * still be edited, unlike an old array formula's, which have no mark.
 */
export const HELD_METADATA = DYNAMIC_METADATA.replace('fDynamic="1"', 'fDynamic="0"');

/**
 * The cell metadata index (cm) that marks a dynamic array formula, from the workbook's metadata part, added if it has
 * none (or the XLDAPR type and its blocks, added to a part that holds other metadata).
 */
async function dynamicArrayMetadata(zip: JSZip, find: (p: string) => string | undefined, read: (p: string) => Promise<string | null>, wbPath: string, wbRels: Document | null, parseXml: ParseXml, serialize: SerializeXml): Promise<string | null> {
	const rel = wbRels ? Array.from(wbRels.getElementsByTagNameNS("*", "Relationship")).find((r) => (r.getAttribute("Type") ?? "").endsWith("/sheetMetadata")) : undefined;
	if (rel) {
		const path = resolveTarget(wbPath, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		const xml = await read(path);
		if (!xml) return null;
		const doc = parseXml(xml);
		const root = doc.documentElement;
		const ns = root.namespaceURI, prefix = root.prefix ? `${root.prefix}:` : "";
		const make = (local: string) => doc.createElementNS(ns, prefix + local);
		const kidsOf = (el: Element, local: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === local);
		// In the order the part's schema keeps its children.
		const ORDER = ["metadataTypes", "metadataStrings", "mdxMetadata", "futureMetadata", "cellMetadata", "valueMetadata", "extLst"];
		const place = (el: Element) => {
			const at = ORDER.indexOf(el.localName);
			const before = Array.from(root.childNodes).find((n): n is Element => n.nodeType === 1 && ORDER.indexOf((n as Element).localName) > at);
			root.insertBefore(el, before ?? null);
		};
		let changed = false;
		// The XLDAPR metadata type (a part holding only, say, rich values has none yet).
		let typesEl = kidsOf(root, "metadataTypes")[0];
		if (!typesEl) { typesEl = make("metadataTypes"); place(typesEl); changed = true; }
		let types = kidsOf(typesEl, "metadataType");
		let t = types.findIndex((x) => x.getAttribute("name") === "XLDAPR") + 1;
		if (!t) {
			const type = make("metadataType");
			for (const [k, v] of Object.entries({ name: "XLDAPR", minSupportedVersion: "120000", copy: "1", pasteAll: "1", pasteValues: "1", merge: "1", splitFirst: "1", rowColShift: "1", clearFormats: "1", clearComments: "1", assign: "1", coerce: "1", cellMeta: "1" })) type.setAttribute(k, v);
			typesEl.appendChild(type);
			types = kidsOf(typesEl, "metadataType");
			typesEl.setAttribute("count", String(types.length));
			t = types.length;
			changed = true;
		}
		// The future metadata block that says "dynamic".
		if (!root.getAttribute("xmlns:xda")) root.setAttribute("xmlns:xda", NS_DA);
		let future = kidsOf(root, "futureMetadata").find((x) => x.getAttribute("name") === "XLDAPR");
		if (!future) { future = make("futureMetadata"); future.setAttribute("name", "XLDAPR"); place(future); changed = true; }
		let bks = kidsOf(future, "bk");
		let v = bks.findIndex((bk) => Array.from(bk.getElementsByTagNameNS("*", "dynamicArrayProperties")).some((p) => p.getAttribute("fDynamic") === "1"));
		if (v < 0) {
			const bk = make("bk"), lst = make("extLst"), ext = make("ext"), props = doc.createElementNS(NS_DA, "xda:dynamicArrayProperties");
			ext.setAttribute("uri", "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}");
			props.setAttribute("fDynamic", "1");
			props.setAttribute("fCollapsed", "0");
			ext.appendChild(props); lst.appendChild(ext); bk.appendChild(lst); future.appendChild(bk);
			bks = kidsOf(future, "bk");
			future.setAttribute("count", String(bks.length));
			v = bks.length - 1;
			changed = true;
		}
		// The cell metadata block pointing at it.
		let cell = kidsOf(root, "cellMetadata")[0];
		if (!cell) { cell = make("cellMetadata"); place(cell); changed = true; }
		let cellBks = kidsOf(cell, "bk");
		let k = cellBks.findIndex((bk) => Array.from(bk.getElementsByTagNameNS("*", "rc")).some((rc) => rc.getAttribute("t") === String(t) && rc.getAttribute("v") === String(v)));
		if (k < 0) {
			const bk = make("bk"), rc = make("rc");
			rc.setAttribute("t", String(t));
			rc.setAttribute("v", String(v));
			bk.appendChild(rc); cell.appendChild(bk);
			cellBks = kidsOf(cell, "bk");
			cell.setAttribute("count", String(cellBks.length));
			k = cellBks.length - 1;
			changed = true;
		}
		if (changed) zip.file(find(path) ?? path, serialize(doc));
		return String(k + 1);
	}
	if (!wbRels) return null;
	// A new metadata part, as Excel writes it.
	const dir = wbPath.includes("/") ? wbPath.slice(0, wbPath.lastIndexOf("/") + 1) : "";
	const path = `${dir}metadata.xml`;
	if (find(path)) return null;
	zip.file(path, DYNAMIC_METADATA);
	const root = wbRels.documentElement;
	const ids = new Set(Array.from(root.getElementsByTagNameNS("*", "Relationship")).map((r) => r.getAttribute("Id")));
	let n = 1;
	while (ids.has(`rId${n}`)) n++;
	const r = wbRels.createElementNS("http://schemas.openxmlformats.org/package/2006/relationships", "Relationship");
	r.setAttribute("Id", `rId${n}`);
	r.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata");
	r.setAttribute("Target", "metadata.xml");
	root.appendChild(r);
	zip.file(find(relsPath(wbPath)) ?? relsPath(wbPath), serialize(wbRels));
	const ctName = find("[Content_Types].xml");
	const ct = await read("[Content_Types].xml");
	if (ctName && ct) {
		const ctDoc = parseXml(ct);
		const o = ctDoc.createElementNS("http://schemas.openxmlformats.org/package/2006/content-types", "Override");
		o.setAttribute("PartName", `/${path}`);
		o.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml");
		ctDoc.documentElement.appendChild(o);
		zip.file(ctName, serialize(ctDoc));
	}
	return "1";
}

/** Applies edits to one worksheet document. Returns true if any formula was added, changed or removed. */
function editSheet(doc: Document, edits: CellEdit[], spillMeta: string | null = null, ranges: (name: string) => boolean = () => false): boolean {
	const ws = doc.documentElement;
	let sheetData = ws.getElementsByTagNameNS("*", "sheetData")[0];
	if (!sheetData) {
		sheetData = newElement(doc, "sheetData");
		insertInOrder(ws, sheetData, WORKSHEET_ORDER);
	}
	let formulas = false;
	let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
	/** The row of the last cell found, where looking for the next one starts. */
	let near: Element | null = null;
	nameCells(sheetData);
	const locked = lockedRanges(sheetData);
	/** The cell metadata of formulas changed along with all their results. */
	const freed = freeArrays(doc, sheetData, locked, edits);
	if (freed.size) formulas = true;
	const lockedAt = blockFinder(locked, (r) => ({ r1: r.r0, c1: r.c0, r2: r.r1, c2: r.c1 })), gone = new Set<Locked>();
	const colStyles = columnStyles(ws);
	const styledRows = new Set(children(sheetData, "row").filter((r) => Number(r.getAttribute("s"))).map((r) => Number(r.getAttribute("r"))));
	/** Whether a place is in a row or column with a format, which a cell without one has to be in the file to go against. */
	const inLine = (row: number, col: number) => styledRows.has(row) || colStyles.some((c) => col >= c.min && col <= c.max);
	for (const e of edits) {
		const pos = parseA1(e.ref);
		if (!pos) throw new Error(`"${e.ref}" isn't a cell reference.`);
		const ref = `${indexToCol(pos.col)}${pos.row}`;
		const hit = e.resultOnly ? undefined : lockedAt(pos.row, pos.col, (r) => !gone.has(r));
		// Like Excel, a cell in an old (Ctrl+Shift+Enter) array formula's or a data table's range can't be changed on its own.
		if (hit && !hit.spill) throw new Error(`${ref} is part of an array formula or data table; edit it in Excel.`);
		let spilling: string | null = e.formula && !e.legacy ? freed.get(ref) ?? null : null;
		if (hit?.spill) {
			const top = pos.row === hit.r0 && pos.col === hit.c0;
			// Delete on a cell a formula spills into does nothing, as in Excel: its value is the formula's.
			if (!top && e.value === null && !e.formula) continue;
			gone.add(hit);
			// The values it spilled go. Excel works them out again when it opens the file (Ingot's engine doesn't spill).
			clearSpill(doc, sheetData, hit, ref, colStyles);
			if (top) spilling = hit.spill;
			else {
				// Typing over a spilled cell blocks the spill: the formula shows #SPILL! until the cell is cleared, as in Excel.
				const anchor = hit.f.parentNode as Element;
				hit.f.setAttribute("ref", `${indexToCol(hit.c0)}${hit.r0}`);
				for (const n of Array.from(anchor.childNodes)) if (n !== hit.f) anchor.removeChild(n);
				anchor.setAttribute("t", "e");
				appendV(doc, anchor, "#SPILL!");
				formulas = true;
			}
		}
		const c = findOrCreateCell(doc, sheetData, pos.row, pos.col, ref, e.value === null && !e.formula && !e.style && !(e.style === 0 && inLine(pos.row, pos.col)), colStyles, near);
		if (!c) continue; // clearing a cell that doesn't exist
		near = c.parentNode as Element;
		const oldF = child(c, "f");
		if (e.resultOnly) {
			// A data table's results are in its cells, with the TABLE formula only on the first; so are an array formula's.
			const inTable = !oldF && !!lockedAt(pos.row, pos.col, (r) => !gone.has(r) && ["dataTable", "array"].includes(r.f.getAttribute("t") ?? ""));
			if (!oldF && !inTable) continue; // the formula is gone; nothing to update
			for (const n of Array.from(c.childNodes)) if (n !== oldF) c.removeChild(n);
			c.removeAttribute("t");
			c.removeAttribute("vm");
			writeValue(doc, c, e.value, !!oldF);
			continue;
		}
		if (!spilling && (oldF?.getAttribute("t") === "array" || oldF?.getAttribute("t") === "dataTable")) {
			throw new Error(`${ref} is part of an array formula or data table; edit it in Excel.`);
		}
		if (oldF?.getAttribute("t") === "shared" && oldF.getAttribute("ref")) expandSharedFormula(doc, sheetData, oldF.getAttribute("si") ?? "");
		if (oldF || e.formula) formulas = true;

		// Keep the style (s) and other attributes, unless the edit brings its own; replace type and content.
		for (const n of Array.from(c.childNodes)) c.removeChild(n);
		c.removeAttribute("t");
		// What else it held (a picture or a linked data type, or how its array formula fills).
		c.removeAttribute("vm");
		c.removeAttribute("cm");
		if (e.vm && !e.formula) c.setAttribute("vm", e.vm);
		if (e.style !== undefined) {
			if (e.style > 0) c.setAttribute("s", String(e.style));
			else c.removeAttribute("s");
		}
		if (e.formula) {
			if (!spilling && spillMeta && (e.array || (!e.legacy && SPILLS.test(e.formula, ranges)))) spilling = spillMeta;
			const f = newElement(doc, "f");
			// eslint-disable-next-line no-control-regex -- characters XML can't hold, which a formula has no use for
			f.textContent = e.formula.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, "");
			c.appendChild(f);
			// A spilling formula's cell changed to another formula still spills, if its result is more than one value.
			if (spilling) {
				f.setAttribute("t", "array");
				f.setAttribute("ref", ref);
				c.setAttribute("cm", spilling);
			}
		}
		if (!e.formula && e.error && typeof e.value === "string" && isErrorValue(e.value)) {
			c.setAttribute("t", "e");
			appendV(doc, c, e.value);
		} else writeValue(doc, c, e.value, !!e.formula, e.formula ? undefined : e.rich);
		r1 = Math.min(r1, pos.row); c1 = Math.min(c1, pos.col); r2 = Math.max(r2, pos.row); c2 = Math.max(c2, pos.col);
	}
	if (r2) { growDimension(ws, r1, c1); growDimension(ws, r2, c2); }
	return formulas;
}

/** Gives each row and cell its own reference: a file may leave them out, when each follows the one before. */
export function nameCells(sheetData: Element): void {
	let row = 0;
	for (const r of children(sheetData, "row")) {
		row = Number(r.getAttribute("r")) || row + 1;
		if (!r.getAttribute("r")) r.setAttribute("r", String(row));
		let col = 0;
		for (const c of children(r, "c")) {
			const ref = c.getAttribute("r");
			col = (ref ? parseA1(ref)?.col : undefined) ?? col + 1;
			if (!ref) c.setAttribute("r", `${indexToCol(col)}${row}`);
		}
	}
}

/** Array formulas (and data tables) every cell of which is changed or cleared at once, which Excel allows: they go first. */
function freeArrays(doc: Document, sheetData: Element, locked: Locked[], edits: CellEdit[]): Map<string, string> {
	const freed = new Map<string, string>();
	const wide = locked.filter((r) => r.r1 > r.r0 || r.c1 > r.c0);
	if (!wide.length) return freed;
	const changed = new Set(edits.filter((e) => !e.resultOnly).map((e) => e.ref.toUpperCase()));
	for (const r of wide) {
		if ((r.r1 - r.r0 + 1) * (r.c1 - r.c0 + 1) > changed.size) continue;
		let whole = true;
		for (let row = r.r0; whole && row <= r.r1; row++) for (let col = r.c0; whole && col <= r.c1; col++) whole = changed.has(`${indexToCol(col)}${row}`);
		if (!whole) continue;
		locked.splice(locked.indexOf(r), 1);
		const anchor = `${indexToCol(r.c0)}${r.r0}`, cell = r.f.parentNode as Element;
		clearSpill(doc, sheetData, r, anchor, []);
		for (const n of Array.from(cell.childNodes)) cell.removeChild(n);
		for (const a of ["t", "vm", "cm"]) cell.removeAttribute(a);
		if (r.spill) freed.set(anchor, r.spill);
	}
	return freed;
}

/** Saves what dynamic array formulas now fill: their results in the cells, and none in those they filled before. `typed`: cells just typed in, which are left. */
function fillArrays(doc: Document, arrays: NonNullable<WriteOptions["arrays"]>, typed: Set<string>): boolean {
	const ws = doc.documentElement, sheetData = ws.getElementsByTagNameNS("*", "sheetData")[0];
	if (!sheetData) return false;
	const cells = new Map<string, Element>(), colStyles = columnStyles(ws);
	let last = 0, any = false;
	for (const r of children(sheetData, "row")) {
		last = Number(r.getAttribute("r"));
		for (const c of children(r, "c")) cells.set(c.getAttribute("r") ?? "", c);
	}
	const empty = (c: Element) => {
		for (const n of Array.from(c.childNodes)) c.removeChild(n);
		for (const x of ["t", "vm"]) c.removeAttribute(x);
	};
	const shrink = (own: Locked, rows: number, cols: number) => {
		const r1 = Math.min(own.r1, own.r0 + rows - 1), c1 = Math.min(own.c1, own.c0 + cols - 1);
		for (let row = own.r0; row <= own.r1; row++) for (let col = own.c0; col <= own.c1; col++) {
			const ref = `${indexToCol(col)}${row}`, c = (row <= r1 && col <= c1) || typed.has(ref) ? undefined : cells.get(ref);
			if (c && !child(c, "f")) empty(c);
		}
		own.f.setAttribute("ref", `${indexToCol(own.c0)}${own.r0}${r1 > own.r0 || c1 > own.c0 ? `:${indexToCol(c1)}${r1}` : ""}`);
	};
	const result = (c: Element, v: CellValue) => {
		for (const n of children(c, "v")) c.removeChild(n);
		for (const x of ["t", "vm"]) c.removeAttribute(x);
		writeValue(doc, c, v, true);
	};
	// Those that fill less now first, so that another can take the cells they leave.
	for (const own of lockedRanges(sheetData)) {
		const a = own.spill && arrays.find((x) => cells.get(x.ref) === own.f.parentNode);
		if (a) shrink(own, a.values.length, a.values[0]?.length ?? 1);
	}
	for (const a of arrays) {
		const anchor = cells.get(a.ref), locked = lockedRanges(sheetData), own = locked.find((r) => r.f.parentNode === anchor);
		if (!anchor || !own?.spill) continue;
		const rows = a.values.length, cols = a.values[0]?.length ?? 1;
		const now = { r0: own.r0, c0: own.c0, r1: own.r0 + rows - 1, c1: own.c0 + cols - 1 };
		const within = (r: { r0: number; c0: number; r1: number; c1: number }, row: number, col: number) => row >= r.r0 && row <= r.r1 && col >= r.c0 && col <= r.c1;
		const each = (f: (row: number, col: number, ref: string) => boolean): boolean => {
			for (let row = now.r0; row <= now.r1; row++) for (let col = now.c0; col <= now.c1; col++) if ((row !== own.r0 || col !== own.c0) && f(row, col, `${indexToCol(col)}${row}`)) return true;
			return false;
		};
		// Never over a cell that holds something: Excel says #SPILL! there.
		if (now.r1 > 1048576 || now.c1 > 16384 || each((row, col, ref) => {
			const c = cells.get(ref);
			return locked.some((r) => r !== own && within(r, row, col)) || (!!c && (!!child(c, "f") || ((!within(own, row, col) || typed.has(ref)) && (!!child(c, "v") || !!child(c, "is")))));
		})) {
			shrink(own, 1, 1);
			result(anchor, "#SPILL!");
			any = true;
			continue;
		}
		result(anchor, a.values[0]?.[0] ?? null);
		own.f.setAttribute("ref", `${indexToCol(now.c0)}${now.r0}${rows * cols > 1 ? `:${indexToCol(now.c1)}${now.r1}` : ""}`);
		each((row, col, ref) => {
			let c = cells.get(ref);
			if (!c) {
				if (row > last) {
					const r = newElement(doc, "row");
					r.setAttribute("r", String(row));
					sheetData.appendChild(r);
					last = row;
				}
				c = findOrCreateCell(doc, sheetData, row, col, ref, false, colStyles)!;
				cells.set(ref, c);
			}
			empty(c);
			writeValue(doc, c, a.values[row - now.r0]![col - now.c0] ?? null, true);
			return false;
		});
		growDimension(ws, now.r1, now.c1);
		any = true;
	}
	return any;
}

type Locked = { r0: number; c0: number; r1: number; c1: number; f: Element; spill?: string };

/** Empties the cells a formula spilled into, apart from its own and `keep`. */
function clearSpill(doc: Document, sheetData: Element, r: Locked, keep: string, colStyles: ColumnStyle[]): void {
	for (let row = r.r0; row <= Math.min(r.r1, r.r0 + 100_000); row++) {
		for (let col = r.c0; col <= r.c1; col++) {
			if (row === r.r0 && col === r.c0) continue;
			const ref = `${indexToCol(col)}${row}`;
			if (ref === keep) continue;
			const c = findOrCreateCell(doc, sheetData, row, col, ref, true, colStyles);
			if (!c || child(c, "f")) continue;
			for (const n of Array.from(c.childNodes)) c.removeChild(n);
			c.removeAttribute("t");
			c.removeAttribute("vm");
		}
	}
}

/** The ranges filled by array formulas and data tables on a sheet; `spill` (its cell metadata) marks a dynamic array. */
function lockedRanges(sheetData: Element): Locked[] {
	const out: Locked[] = [];
	for (const f of Array.from(sheetData.getElementsByTagNameNS("*", "f"))) {
		const t = f.getAttribute("t");
		if (t !== "array" && t !== "dataTable") continue;
		const [a, b] = (f.getAttribute("ref") ?? "").split(":");
		const p = a ? parseA1(a) : null;
		const q = b ? parseA1(b) : p;
		// Excel marks a dynamic array (one that spills) with cell metadata; an old array formula has none.
		const cm = t === "array" ? (f.parentNode as Element | null)?.getAttribute("cm") : null;
		if (p && q) out.push({ r0: Math.min(p.row, q.row), c0: Math.min(p.col, q.col), r1: Math.max(p.row, q.row), c1: Math.max(p.col, q.col), f, ...(cm ? { spill: cm } : {}) });
	}
	return out;
}

/** Writes a value (or a formula's result) into a cell whose old value and type were removed. */
function writeValue(doc: Document, c: Element, v: CellEdit["value"], isResult: boolean, rich?: RichRun[]): void {
	if (v === null) {
		// nothing more: a formula without a cached value, or an empty (styled) cell
	} else if (typeof v === "number") {
		if (!Number.isFinite(v)) throw new Error(`${c.getAttribute("r")}: ${v} can't be saved in a spreadsheet.`);
		appendV(doc, c, String(v));
	} else if (typeof v === "boolean") {
		c.setAttribute("t", "b");
		appendV(doc, c, v ? "1" : "0");
	} else if (isResult) {
		c.setAttribute("t", isErrorValue(v) ? "e" : "str");
		appendV(doc, c, escapeText(v));
	} else {
		// Inline strings avoid rewriting the shared string table; Excel converts them on its next save.
		c.setAttribute("t", "inlineStr");
		const is = newElement(doc, "is");
		if (rich?.length && rich.map((r) => r.text).join("") === v) for (const run of rich) is.appendChild(runElement(doc, run));
		else is.appendChild(textElement(doc, v));
		c.appendChild(is);
	}
}

function textElement(doc: Document, v: string): Element {
	const t = newElement(doc, "t");
	if (/^\s|\s$|\n/.test(v)) t.setAttribute("xml:space", "preserve");
	t.textContent = escapeText(v);
	return t;
}

/** One run of rich text, <r>: its font (when it has its own) in Excel's order, then its text. */
function runElement(doc: Document, run: RichRun): Element {
	const r = newElement(doc, "r");
	if (run.own) {
		const pr = newElement(doc, "rPr");
		const add = (name: string, val?: string) => {
			const el = newElement(doc, name);
			if (val !== undefined) el.setAttribute("val", val);
			pr.appendChild(el);
		};
		if (run.font) add("rFont", run.font);
		if (run.bold) add("b");
		if (run.italic) add("i");
		if (run.strike) add("strike");
		const hex = run.color && /^#([0-9a-f]{6})$/i.exec(run.color)?.[1];
		if (hex) {
			const color = newElement(doc, "color");
			color.setAttribute("rgb", `FF${hex.toUpperCase()}`);
			pr.appendChild(color);
		}
		if (run.size) add("sz", String(run.size));
		if (run.underline) add("u");
		if (run.vert) add("vertAlign", run.vert);
		r.appendChild(pr);
	}
	r.appendChild(textElement(doc, run.text));
	return r;
}

const isRow = (n: Node): n is Element => n.nodeType === 1 && (n as Element).localName === "row";

/** The cell at a place, made when it isn't there. `near`: a row with its number, to look from when it's above. */
export function findOrCreateCell(doc: Document, sheetData: Element, row: number, col: number, ref: string, onlyFind: boolean, colStyles: ColumnStyle[], near?: Element | null): Element | null {
	let rowEl: Element | null = null;
	let rowAfter: Element | null = null;
	let lastRow = 0;
	const ahead = near?.parentNode === sheetData && Number(near.getAttribute("r")) <= row ? near : null;
	for (let r: ChildNode | null = ahead ?? sheetData.firstChild; r; r = r.nextSibling) {
		if (!isRow(r)) continue;
		const n = Number(r.getAttribute("r") ?? lastRow + 1);
		lastRow = n;
		if (n === row) { rowEl = r; break; }
		if (n > row) { rowAfter = r; break; }
	}
	if (!rowEl) {
		if (onlyFind) return null;
		rowEl = newElement(doc, "row");
		rowEl.setAttribute("r", String(row));
		sheetData.insertBefore(rowEl, rowAfter);
	}
	let after: Element | null = null;
	let lastCol = 0;
	for (const c of children(rowEl, "c")) {
		const p = parseA1(c.getAttribute("r") ?? "");
		const n = p ? p.col : lastCol + 1;
		lastCol = n;
		if (n === col) {
			if (!c.getAttribute("r")) c.setAttribute("r", ref);
			return c;
		}
		if (n > col) { after = c; break; }
	}
	if (onlyFind) return null;
	const c = newElement(doc, "c");
	c.setAttribute("r", ref);
	// New cells take the row's or column's default style, as Excel does.
	const style = newCellStyle(rowEl, col, colStyles);
	if (style) c.setAttribute("s", style);
	rowEl.insertBefore(c, after);
	// Rows may list the columns they span; widen it so the new cell is inside.
	const spans = rowEl.getAttribute("spans");
	const m = spans ? /^(\d+):(\d+)$/.exec(spans) : null;
	if (m) rowEl.setAttribute("spans", `${Math.min(Number(m[1]), col)}:${Math.max(Number(m[2]), col)}`);
	return c;
}

export interface ColumnStyle { min: number; max: number; style: string }

/** The formats a sheet gives whole columns. */
export function columnStyles(ws: Element): ColumnStyle[] {
	const cols = child(ws, "cols");
	return (cols ? children(cols, "col") : []).map((c) => ({ min: Number(c.getAttribute("min")), max: Number(c.getAttribute("max")), style: c.getAttribute("style") ?? "0" })).filter((c) => c.style !== "0");
}

/** The format an empty place on a sheet gives a cell put there: its row's, or its column's. */
export function newCellStyle(rowEl: Element | null, col: number, cols: ColumnStyle[]): string | null {
	if (rowEl && /^(?:1|true)$/.test(rowEl?.getAttribute("customFormat") ?? "") && rowEl.getAttribute("s")) return rowEl.getAttribute("s");
	return cols.find((c) => col >= c.min && col <= c.max)?.style ?? null;
}

/** Turns every cell of a shared formula group into its own formula, so editing the cell that holds the text is safe. */
export function expandSharedFormula(doc: Document, sheetData: Element, si: string): void {
	let master: { formula: string; row: number; col: number } | null = null;
	for (const r of children(sheetData, "row")) {
		for (const c of children(r, "c")) {
			const f = child(c, "f");
			if (f?.getAttribute("t") !== "shared" || f.getAttribute("si") !== si) continue;
			const p = parseA1(c.getAttribute("r") ?? "");
			if (!p) continue;
			if (f.textContent && f.getAttribute("ref")) master = { formula: f.textContent, row: p.row, col: p.col };
			if (!master) continue;
			f.textContent = moveFormula(master.formula, p.row - master.row, p.col - master.col);
			f.removeAttribute("t");
			f.removeAttribute("si");
			f.removeAttribute("ref");
		}
	}
}

function growDimension(ws: Element, row: number, col: number): void {
	const dim = ws.getElementsByTagNameNS("*", "dimension")[0];
	const ref = dim?.getAttribute("ref");
	if (!dim || !ref) return;
	const [a, b] = ref.split(":");
	const start = a ? parseA1(a) : null;
	const end = b ? parseA1(b) : start;
	if (!start || !end) return;
	const r1 = Math.min(start.row, row), c1 = Math.min(start.col, col), r2 = Math.max(end.row, row), c2 = Math.max(end.col, col);
	dim.setAttribute("ref", r1 === r2 && c1 === c2 ? `${indexToCol(c1)}${r1}` : `${indexToCol(c1)}${r1}:${indexToCol(c2)}${r2}`);
}

const isErrorValue = (v: string) => /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!)$/.test(v);

function appendV(doc: Document, c: Element, text: string): void {
	const v = newElement(doc, "v");
	v.textContent = text;
	c.appendChild(v);
}

// The schema fixes the order of a worksheet's and workbook's child elements; new ones must go in the right place.
const WORKSHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData"];
export const WORKBOOK_ORDER = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "definedNames", "calcPr"];

/** Puts a new element in its place: after the last of the ones that come before it. Ones not in `order` stay where they are. */
export function insertInOrder(parent: Element, el: Element, order: string[]): void {
	const idx = order.indexOf(el.localName);
	const before = children(parent).filter((c) => { const i = order.indexOf(c.localName); return i !== -1 && i <= idx; }).pop();
	parent.insertBefore(el, before ? before.nextSibling : parent.firstChild);
}

function children(el: Element, name?: string): Element[] {
	const out: Element[] = [];
	for (let n = el.firstChild; n; n = n.nextSibling) {
		if (n.nodeType === 1 && (!name || (n as Element).localName === name)) out.push(n as Element);
	}
	return out;
}

function child(el: Element, name: string): Element | undefined {
	return children(el, name)[0];
}

async function workbookPath(read: (p: string) => Promise<string | null>, parseXml: ParseXml): Promise<string> {
	const rels = await read("_rels/.rels");
	if (rels) {
		for (const r of Array.from(parseXml(rels).getElementsByTagNameNS("*", "Relationship"))) {
			if ((r.getAttribute("Type") ?? "").endsWith("/officeDocument")) return resolveTarget("", (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		}
	}
	return "xl/workbook.xml";
}

/** The file's save time (docProps/core.xml) set to now, as Excel sets it: what the next opening takes TODAY() to have been. */
export async function stampSaved(bytes: Uint8Array, parseXml: ParseXml, serialize: SerializeXml, when = new Date()): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const rels = await zip.file("_rels/.rels")?.async("string");
	const rel = rels ? [...rels.matchAll(/<Relationship\b[^>]*>/g)].map((m) => m[0]).find((r) => /\/core-properties"/.test(r)) : undefined;
	const path = (rel && /Target="\/?([^"]+)"/.exec(rel)?.[1]) || "docProps/core.xml";
	const xml = await zip.file(path)?.async("string");
	if (!xml) return bytes;
	const doc = parseXml(xml.replace(/^\uFEFF/, ""));
	const el = doc.getElementsByTagNameNS("http://purl.org/dc/terms/", "modified")[0];
	if (!el) return bytes;
	el.textContent = `${when.toISOString().slice(0, 19)}Z`;
	zip.file(path, serialize(doc));
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
