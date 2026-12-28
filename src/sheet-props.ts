// A sheet's own settings, as Excel's sheet tab and cell menus set them: Protect Sheet, Tab Color and Link.
import { addRel } from "./comments";
import { newPasswordAttrs } from "./protection";
import { openPackage, save } from "./styles";
import { parseA1, relsPath } from "./xlsx";
import type { ParseXml } from "./xlsx";
import { columnStyles, findOrCreateCell, insertInOrder } from "./xlsx-write";
import type { SerializeXml } from "./xlsx-write";

export class LinkError extends Error {}

// File name endings that make a typed address a file, not a web site.
const DOCUMENT = /^(?:xlsx|xlsm|xlsb|xls|xltx|csv|tsv|ods|fods|md|txt|pdf|docx?|pptx?|odt|odp|rtf|png|jpe?g|gif|svg|webp|zip|json|xml|canvas)$/i;

const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STRICT_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const SHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
	"protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
	"conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
	"colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
	"drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];

const kids = (el: Element, name?: string) => Array.from(el.childNodes).filter((c): c is Element => c.nodeType === 1 && (!name || (c as Element).localName === name));

async function sheetDoc(data: ArrayBuffer | Uint8Array, sheetName: string, parseXml: ParseXml) {
	const pkg = await openPackage(data, parseXml);
	const part = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.zip.file(part)!.async("string")).replace(/^\uFEFF/, ""));
	return { pkg, part, doc, ws: doc.documentElement };
}

/**
 * Protect Sheet, with Excel's defaults: every cell locked unless its format says otherwise, and only selecting cells
 * allowed. A password is kept as Excel 2010 and later keep it, or as LibreOffice does when `odf` (an .ods file).
 */
export async function protectSheet(data: ArrayBuffer | Uint8Array, sheetName: string, password: string, odf: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const { pkg, part, doc, ws } = await sheetDoc(data, sheetName, parseXml);
	for (const el of kids(ws, "sheetProtection")) ws.removeChild(el);
	const el = doc.createElementNS(ws.namespaceURI, "sheetProtection");
	for (const [k, v] of Object.entries(newPasswordAttrs(password, odf))) el.setAttribute(k, v);
	el.setAttribute("sheet", "1");
	el.setAttribute("objects", "1");
	el.setAttribute("scenarios", "1");
	insertInOrder(ws, el, SHEET_ORDER);
	pkg.zip.file(part, serialize(doc));
	return save(pkg.zip);
}

/** Tab Color: `hex` ("4472C4") colours the sheet's tab; null takes the colour away. */
export async function setTabColor(data: ArrayBuffer | Uint8Array, sheetName: string, hex: string | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const { pkg, part, doc, ws } = await sheetDoc(data, sheetName, parseXml);
	let pr = kids(ws, "sheetPr")[0];
	if (!pr && hex === null) return new Uint8Array(data instanceof Uint8Array ? data : new Uint8Array(data));
	if (!pr) {
		pr = doc.createElementNS(ws.namespaceURI, "sheetPr");
		insertInOrder(ws, pr, SHEET_ORDER);
	}
	for (const old of kids(pr, "tabColor")) pr.removeChild(old);
	if (hex !== null) {
		const tab = doc.createElementNS(ws.namespaceURI, "tabColor");
		tab.setAttribute("rgb", `FF${hex.replace(/^#/, "").toUpperCase()}`);
		// <tabColor> comes first in <sheetPr>, before <outlinePr> and <pageSetUpPr>.
		pr.insertBefore(tab, pr.firstChild);
	} else if (!pr.attributes.length && !kids(pr).length) ws.removeChild(pr);
	pkg.zip.file(part, serialize(doc));
	return save(pkg.zip);
}

/** What a cell's link goes to: a web address (or a file, mailto: and the like), or a place in the workbook ("Sheet2!A1"). */
export type LinkTarget = { url: string } | { location: string };

/**
 * What's typed as a link's address: a web or mail address, or a place in this workbook ("Sheet2!B4", or a cell on this
 * sheet). Null when it's neither. `sheets` are the workbook's sheet names, `here` the sheet the link is on.
 */
export function linkTarget(typed: string, sheets: string[], here: string): LinkTarget | null {
	const t = typed.trim();
	if (!t) return null;
	if (/^(?:https?|mailto|ftp|file|obsidian):/i.test(t)) return { url: t };
	if (/^www\./i.test(t)) return { url: `https://${t}` };
	if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(t)) return { url: `mailto:${t}` };
	const m = /^(?:(?:'((?:[^']|'')+)'|([^!'\s][^!]*))!)?\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/.exec(t.replace(/^#/, ""));
	// A web address without its https:// ("example.com", "example.com/page"), as Excel's Insert Link takes it.
	const host = /^([\w-]+(?:\.[\w-]+)*\.([A-Za-z]{2,24}))(?:[/?#]\S*)?$/.exec(t);
	if (!m && host && !DOCUMENT.test(host[2]!) && !host[1]!.includes("_")) return { url: `https://${t}` };
	// A file next to this one ("Budget 2025.xlsx", "../Notes/plan.md"), as Excel links to files.
	// Excel writes a file's address with its spaces and the like %-encoded.
	if (!m) return /\.[A-Za-z0-9]{1,5}(?:#.*)?$/.test(t) && !t.includes("!") ? { url: /%[0-9A-Fa-f]{2}/.test(t) ? t : encodeURI(t) } : null;
	const named = m[1]?.replace(/''/g, "'") ?? m[2]?.trim() ?? here;
	const sheet = sheets.find((s) => s.toLowerCase() === named.toLowerCase());
	if (!sheet) return null;
	const cell = `${m[3]!.toUpperCase()}${m[4]}${m[5] ? `:${m[5].toUpperCase()}${m[6]}` : ""}`;
	return { location: `${/^[A-Za-z_][\w.]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${cell}` };
}

/**
 * Insert Link on one cell, or Remove Link (`link` null). A link over several cells that this one is part of can't be
 * changed from one cell, so that's refused.
 */
export async function setHyperlink(data: ArrayBuffer | Uint8Array, sheetName: string, ref: string, link: LinkTarget | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const at = parseA1(ref);
	if (!at) throw new LinkError(`Not a cell: ${ref}`);
	ref = ref.replace(/\$/g, "").toUpperCase();
	const { pkg, part, doc, ws } = await sheetDoc(data, sheetName, parseXml);
	const relNs = pkg.strict ? STRICT_REL : NS_REL;
	const relsName = relsPath(part.replace(/\\/g, "/").replace(/^\//, ""));
	const rels = parseXml((await pkg.read(relsName)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
	let relsChanged = false;
	let list = kids(ws, "hyperlinks")[0];
	/** The tip it shows, which stays when only where it goes changes. */
	let tip: string | null = null;
	const rid = (h: Element) => h.getAttributeNS(relNs, "id") ?? h.getAttributeNS(NS_REL, "id") ?? h.getAttribute("r:id");
	for (const h of list ? kids(list, "hyperlink") : []) {
		const [a, b] = (h.getAttribute("ref") ?? "").replace(/\$/g, "").toUpperCase().split(":");
		const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
		if (!p || !q || at.row < Math.min(p.row, q.row) || at.row > Math.max(p.row, q.row) || at.col < Math.min(p.col, q.col) || at.col > Math.max(p.col, q.col)) continue;
		if (b && b !== a) throw new LinkError(`${ref} is part of a link over ${a}:${b}. Change it in Excel.`);
		tip = h.getAttribute("tooltip");
		list!.removeChild(h);
		// Its web address goes too, unless another link uses it.
		const id = rid(h);
		if (id && !kids(list!, "hyperlink").some((o) => rid(o) === id)) {
			for (const r of Array.from(rels.getElementsByTagNameNS("*", "Relationship"))) {
				if (r.getAttribute("Id") === id && r.getAttribute("TargetMode") === "External") {
					r.parentNode?.removeChild(r);
					relsChanged = true;
				}
			}
		}
	}
	if (link) {
		if (!list) {
			list = doc.createElementNS(ws.namespaceURI, "hyperlinks");
			insertInOrder(ws, list, SHEET_ORDER);
		}
		const h = doc.createElementNS(ws.namespaceURI, "hyperlink");
		h.setAttribute("ref", ref);
		if ("url" in link) {
			const id = addRel(rels, `${relNs}/hyperlink`, link.url);
			const rel = Array.from(rels.getElementsByTagNameNS("*", "Relationship")).find((r) => r.getAttribute("Id") === id)!;
			rel.setAttribute("TargetMode", "External");
			relsChanged = true;
			h.setAttributeNS(relNs, `${ws.lookupPrefix(relNs) ?? "r"}:id`, id);
		} else h.setAttribute("location", link.location);
		if (tip) h.setAttribute("tooltip", tip);
		list.appendChild(h);
	} else if (list && !kids(list).length) ws.removeChild(list);
	pkg.zip.file(part, serialize(doc));
	if (relsChanged) pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
	return save(pkg.zip);
}

/** Gives cells formats from the file's style list (0 for none) and nothing else: what's in them stays (Paste special › Formats). */
export async function setCellStyles(data: ArrayBuffer | Uint8Array, sheetName: string, styles: Map<string, number>, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const { pkg, part, doc, ws } = await sheetDoc(data, sheetName, parseXml);
	const sheetData = kids(ws, "sheetData")[0];
	if (!sheetData) throw new Error("The sheet has no cells part.");
	const cols = columnStyles(ws);
	for (const [ref, style] of styles) {
		const at = parseA1(ref);
		const c = at ? findOrCreateCell(doc, sheetData, at.row, at.col, ref, false, cols) : null;
		if (!c) continue;
		if (style > 0) c.setAttribute("s", String(style));
		else c.removeAttribute("s");
	}
	pkg.zip.file(part, serialize(doc));
	return save(pkg.zip);
}
