// Adding to a sheet's drawing (xl/drawings/drawingN.xml), which places its charts, pictures and slicers: found when the
// sheet has one, else made and listed as Excel lists a sheet's first.
import { SHEET_ORDER, addContentType, addRel, freePath, relativeTarget } from "./comments";
import { insertInOrder } from "./styles";
import type { Pkg } from "./styles";
import { newElement, relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const REL_DRAWING = `${NS_REL}/drawing`;
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`;
export const EMPTY_RELS = `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`;

/** A sheet and its drawing, read for something to be added; `saveDrawing` writes them. */
export interface SheetDrawing {
	sheetZip: string;
	sheetPart: string;
	sheetDoc: Document;
	sheetRels: Document;
	path: string;
	doc: Document;
	rels: Document;
	/** The sheet had no drawing. */
	isNew: boolean;
}

const elements = (doc: Document, name: string) => Array.from(doc.getElementsByTagNameNS("*", name));

export async function openDrawing(pkg: Pkg, sheet: string, parseXml: ParseXml): Promise<SheetDrawing> {
	const sheetZip = await pkg.sheetPath(sheet);
	const sheetPart = sheetZip.replace(/\\/g, "/").replace(/^\//, "");
	const sheetRels = parseXml((await pkg.read(relsPath(sheetPart))) ?? EMPTY_RELS);
	const sheetDoc = parseXml((await pkg.read(sheetZip))!);
	const el = Array.from(sheetDoc.documentElement.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "drawing");
	const id = el?.getAttributeNS(NS_REL, "id") || el?.getAttribute("r:id");
	const rel = id ? elements(sheetRels, "Relationship").find((r) => r.getAttribute("Id") === id && r.getAttribute("Type") === REL_DRAWING) : undefined;
	// A <drawing> that leads nowhere is replaced.
	if (el && !rel) sheetDoc.documentElement.removeChild(el);
	const path = rel ? resolveTarget(sheetPart, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : freePath(pkg, "xl/drawings/drawing", ".xml");
	const doc = parseXml((rel ? await pkg.read(path) : null) ?? `${HEAD}<xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"/>`);
	const rels = parseXml((rel ? await pkg.read(relsPath(path)) : null) ?? EMPTY_RELS);
	return { sheetZip, sheetPart, sheetDoc, sheetRels, path, doc, rels, isNew: !rel };
}

/** An id for a new shape in the drawing: one past the highest. */
export const freeShapeId = (d: SheetDrawing): number => Math.max(1, ...elements(d.doc, "cNvPr").map((e) => Number(e.getAttribute("id")) || 0)) + 1;

export async function saveDrawing(pkg: Pkg, d: SheetDrawing, parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const put = (path: string, doc: Document) => pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	put(d.path, d.doc);
	if (elements(d.rels, "Relationship").length) put(relsPath(d.path), d.rels);
	if (d.isNew) {
		const el = newElement(d.sheetDoc, "drawing");
		el.setAttributeNS(NS_REL, "r:id", addRel(d.sheetRels, REL_DRAWING, relativeTarget(d.sheetPart, d.path)));
		insertInOrder(d.sheetDoc.documentElement, el, SHEET_ORDER);
		await addContentType(pkg, parseXml, serialize, d.path, "application/vnd.openxmlformats-officedocument.drawing+xml");
	}
	pkg.zip.file(d.sheetZip, serialize(d.sheetDoc));
	put(relsPath(d.sheetPart), d.sheetRels);
}
