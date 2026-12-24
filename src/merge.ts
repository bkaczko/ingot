// Merges and unmerges cells in an .xlsx sheet, as Excel's Merge Cells and Unmerge Cells do. Merging keeps the top-left
// cell's contents and empties the others; merges it overlaps become part of it. As in Excel, cells in a table or part of
// an array formula can't be merged.
import JSZip from "jszip";
import { indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import { insertInOrder } from "./xlsx-write";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;
export interface Rect { r1: number; c1: number; r2: number; c2: number }

export class MergeError extends Error {}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
	"protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
	"conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
	"colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
	"drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];

const overlaps = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
const inside = (a: Rect, b: Rect) => a.r1 >= b.r1 && a.r2 <= b.r2 && a.c1 >= b.c1 && a.c2 <= b.c2;
const rectText = (r: Rect) => `${indexToCol(r.c1)}${r.r1}:${indexToCol(r.c2)}${r.r2}`;

/** "A1:C3" (or "B2") as a rectangle. */
export function rectOf(ref: string): Rect | null {
	const [a, b] = ref.split(":");
	const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
	if (!p || !q) return null;
	return { r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col) };
}

/**
 * Merges `rect` into one cell (`merge`), or unmerges every merge in it. Returns the new file; `cleared` lists the cells
 * whose contents merging emptied.
 */
export async function setMerge(data: ArrayBuffer | Uint8Array, sheetName: string, rect: Rect, merge: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; cleared: string[] }> {
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name, entry) => entry.dir || names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
	const read = async (path: string) => {
		const name = names.get(path.toLowerCase());
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	const relsOf = async (part: string) => {
		const xml = await read(relsPath(part));
		return xml ? Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship")).map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	const wbPath = (await relsOf("")).find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wbXml = await read(wbPath);
	if (!wbXml) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const sheetEl = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "sheet")).find((el) => (el.getAttribute("name") ?? "").toLowerCase() === sheetName.toLowerCase());
	const rid = sheetEl?.getAttributeNS(NS_REL, "id") ?? sheetEl?.getAttribute("r:id");
	const path = (await relsOf(wbPath)).find((r) => r.id === rid)?.target;
	const xml = path ? await read(path) : null;
	if (!path || xml === null) throw new MergeError(`No worksheet named "${sheetName}".`);
	const doc = parseXml(xml);
	const ws = doc.documentElement;
	const kids = (el: Element, name: string) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);

	let list = kids(ws, "mergeCells")[0];
	const existing = list ? kids(list, "mergeCell").map((el) => ({ el, rect: rectOf(el.getAttribute("ref") ?? "") })) : [];
	const cleared: string[] = [];
	let formulas = false;

	if (merge) {
		if (rect.r1 === rect.r2 && rect.c1 === rect.c2) throw new MergeError("Select more than one cell to merge.");
		for (const r of (await relsOf(path)).filter((x) => x.type.endsWith("/table"))) {
			const t = await read(r.target);
			const ref = t ? /<(?:\w+:)?table\b[^>]*\bref="([^"]+)"/.exec(t)?.[1] : undefined;
			const tr = ref ? rectOf(ref) : null;
			if (tr && overlaps(tr, rect)) throw new MergeError("Cells in a table can't be merged, as in Excel.");
		}
		const sheetData = kids(ws, "sheetData")[0];
		const cells = sheetData ? Array.from(sheetData.getElementsByTagNameNS("*", "c")) : [];
		for (const c of cells) {
			const f = kids(c, "f")[0];
			const ar = f?.getAttribute("t") === "array" || f?.getAttribute("t") === "dataTable" ? rectOf(f.getAttribute("ref") ?? c.getAttribute("r") ?? "") : null;
			if (ar && overlaps(ar, rect)) throw new MergeError("Part of an array formula or data table can't be merged.");
		}
		// The other cells' contents go; their formats stay, as in Excel.
		const anchor = `${indexToCol(rect.c1)}${rect.r1}`;
		for (const c of cells) {
			const at = rectOf(c.getAttribute("r") ?? "");
			if (!at || !inside(at, rect) || c.getAttribute("r") === anchor) continue;
			const content = Array.from(c.childNodes).filter((n): n is Element => n.nodeType === 1 && ["f", "v", "is"].includes((n as Element).localName));
			if (!content.length) continue;
			// A shared formula's first cell gives the others their formula: they keep it, written out.
			const f = kids(c, "f")[0];
			if (f?.getAttribute("t") === "shared" && f.getAttribute("ref")) throw new MergeError("Merging here would cut through a formula Excel fills from one cell. Merge these cells in Excel.");
			for (const k of content) c.removeChild(k);
			c.removeAttribute("t");
			formulas ||= !!f;
			cleared.push(c.getAttribute("r")!);
		}
		// Merges it overlaps become part of it.
		for (const m of existing) if (m.rect && overlaps(m.rect, rect)) {
			if (!inside(m.rect, rect)) throw new MergeError(`This would cut through the merged cells ${rectText(m.rect)}. Select all of them, or unmerge them first.`);
			list!.removeChild(m.el);
		}
		if (!list) {
			list = newElement(doc, "mergeCells");
			insertInOrder(ws, list, SHEET_ORDER);
		}
		const el = newElement(doc, "mergeCell");
		el.setAttribute("ref", rectText(rect));
		list.appendChild(el);
	} else {
		const gone = existing.filter((m) => m.rect && overlaps(m.rect, rect));
		if (!gone.length) throw new MergeError("There are no merged cells here.");
		for (const m of gone) list!.removeChild(m.el);
	}
	if (list) {
		const n = kids(list, "mergeCell").length;
		if (n) list.setAttribute("count", String(n));
		else ws.removeChild(list);
	}
	zip.file(names.get(path.toLowerCase()) ?? path, serialize(doc));
	// The calculation chain lists formula cells, and Excel repairs a file whose chain names one that's gone. Excel makes another.
	const chain = formulas ? (await relsOf(wbPath)).find((r) => r.type.endsWith("/calcChain")) : undefined;
	if (chain) {
		const part = names.get(chain.target.toLowerCase());
		if (part) zip.remove(part);
		const drop = async (from: string, tag: string, gone: (el: Element) => boolean) => {
			const text = await read(from);
			if (!text) return;
			const d = parseXml(text);
			for (const el of Array.from(d.getElementsByTagNameNS("*", tag))) if (gone(el)) el.parentNode?.removeChild(el);
			zip.file(names.get(from.toLowerCase()) ?? from, serialize(d));
		};
		await drop(relsPath(wbPath), "Relationship", (el) => el.getAttribute("Id") === chain.id);
		await drop("[Content_Types].xml", "Override", (el) => (el.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === chain.target.toLowerCase());
	}
	return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), cleared };
}
