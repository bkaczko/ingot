// Merges and unmerges cells in an .xlsx sheet, as Excel's Merge Cells and Unmerge Cells do. Merging keeps the top-left
// cell's contents and empties the others; merges it overlaps become part of it. As in Excel, cells in a table or part of
// an array formula can't be merged.
import JSZip from "jszip";
import { indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import { expandSharedFormula, insertInOrder, nameCells } from "./xlsx-write";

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
export function setMerge(data: ArrayBuffer | Uint8Array, sheetName: string, rect: Rect, merge: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; cleared: string[] }> {
	return change(data, sheetName, [rect], merge, parseXml, serialize);
}

/**
 * Makes merges that are pasted, all in one go. Ones Excel wouldn't make there (in a table, over an array formula) are
 * left out, their cells staying apart. `keep`: the cells they cover keep what's in them, unseen, as when Excel pastes formats.
 */
export async function pasteMerges(data: Uint8Array, sheetName: string, rects: Rect[], keep: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return rects.length ? (await change(data, sheetName, rects, true, parseXml, serialize, { keep, skip: true })).bytes : data;
}

/** Merges what was pasted or filled brings, once those in the cells it landed on have come apart, as in Excel. */
export async function replaceMerges(data: Uint8Array, sheetName: string, gone: Rect[], rects: Rect[], keep: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const apart = gone.length ? (await change(data, sheetName, gone, false, parseXml, serialize, { skip: true })).bytes : data;
	return pasteMerges(apart, sheetName, rects, keep, parseXml, serialize);
}

/** Moves a pivot table's merged labels: those in `from` go, and `to` are merged. */
export async function moveMerges(data: Uint8Array, sheetName: string, from: Rect, to: Rect[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const { bytes } = await change(data, sheetName, [from], false, parseXml, serialize, { skip: true });
	return to.length ? (await change(bytes, sheetName, to, true, parseXml, serialize, { keep: true })).bytes : bytes;
}

async function change(data: ArrayBuffer | Uint8Array, sheetName: string, rects: Rect[], merge: boolean, parseXml: ParseXml, serialize: SerializeXml, how: { keep?: boolean; skip?: boolean } = {}): Promise<{ bytes: Uint8Array; cleared: string[] }> {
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
		const tables: Rect[] = [];
		for (const r of (await relsOf(path)).filter((x) => x.type.endsWith("/table"))) {
			const t = await read(r.target);
			const ref = t ? /<(?:\w+:)?table\b[^>]*\bref="([^"]+)"/.exec(t)?.[1] : undefined;
			const tr = ref ? rectOf(ref) : null;
			if (tr) tables.push(tr);
		}
		const sheetData = kids(ws, "sheetData")[0];
		if (sheetData) nameCells(sheetData);
		const cells = new Map<string, Element>();
		const arrays: Rect[] = [];
		for (const c of sheetData ? Array.from(sheetData.getElementsByTagNameNS("*", "c")) : []) {
			cells.set(c.getAttribute("r") ?? "", c);
			const f = kids(c, "f")[0];
			const ar = f?.getAttribute("t") === "array" || f?.getAttribute("t") === "dataTable" ? rectOf(f.getAttribute("ref") ?? c.getAttribute("r") ?? "") : null;
			if (ar) arrays.push(ar);
		}
		const contentOf = (c: Element) => Array.from(c.childNodes).filter((n): n is Element => n.nodeType === 1 && ["f", "v", "is"].includes((n as Element).localName));
		const gone = new Set<Element>();
		// Merges made here, by the rows they're on.
		const made = new Map<number, Rect[]>();
		const one = (rect: Rect) => {
			if (rect.r1 === rect.r2 && rect.c1 === rect.c2) throw new MergeError("Select more than one cell to merge.");
			if (tables.some((t) => overlaps(t, rect))) throw new MergeError("Cells in a table can't be merged, as in Excel.");
			if (arrays.some((a) => overlaps(a, rect))) throw new MergeError("Part of an array formula or data table can't be merged.");
			// Merges it overlaps become part of it.
			const taken = existing.filter((m) => m.rect && !gone.has(m.el) && overlaps(m.rect, rect));
			for (const m of taken) if (!inside(m.rect!, rect)) throw new MergeError(`This would cut through the merged cells ${rectText(m.rect!)}. Select all of them, or unmerge them first.`);
			for (let r = rect.r1; r <= rect.r2; r++) if (made.get(r)?.some((m) => overlaps(m, rect))) throw new MergeError("These merged cells overlap.");
			// The other cells' contents go; their formats stay, as in Excel.
			const emptied: { c: Element; content: Element[] }[] = [];
			if (!how.keep) for (let r = rect.r1; r <= rect.r2; r++) for (let k = rect.c1; k <= rect.c2; k++) {
				const c = r === rect.r1 && k === rect.c1 ? undefined : cells.get(`${indexToCol(k)}${r}`);
				const content = c ? contentOf(c) : [];
				if (!c || !content.length) continue;
				// A shared formula's first cell gives the others their formula: they keep it, written out.
				const f = kids(c, "f")[0];
				if (f?.getAttribute("t") === "shared" && f.getAttribute("ref")) expandSharedFormula(doc, sheetData!, f.getAttribute("si") ?? "");
				emptied.push({ c, content });
			}
			for (const { c, content } of emptied) {
				formulas ||= content.some((n) => n.localName === "f");
				for (const n of content) c.removeChild(n);
				c.removeAttribute("t");
				cleared.push(c.getAttribute("r")!);
			}
			for (const m of taken) {
				list!.removeChild(m.el);
				gone.add(m.el);
			}
			if (!list) {
				list = newElement(doc, "mergeCells");
				insertInOrder(ws, list, SHEET_ORDER);
			}
			const el = newElement(doc, "mergeCell");
			el.setAttribute("ref", rectText(rect));
			list.appendChild(el);
			for (let r = rect.r1; r <= rect.r2; r++) made.set(r, [...(made.get(r) ?? []), rect]);
		};
		for (const rect of rects) {
			try {
				one(rect);
			} catch (e) {
				if (!how.skip || !(e instanceof MergeError)) throw e;
			}
		}
	} else {
		const gone = existing.filter((m) => m.rect && rects.some((r) => overlaps(m.rect!, r)));
		if (!gone.length && !how.skip) throw new MergeError("There are no merged cells here.");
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
