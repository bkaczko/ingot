// Moving, resizing, deleting and reordering the charts, pictures and shapes on a sheet, and Insert › Picture. Each is
// placed by its anchor in the sheet's drawing (xl/drawings/drawingN.xml): the cell its corners are in and how far into
// it, in EMUs. A change rewrites the anchor from the sheet's column widths and row heights, as Excel does; a deleted
// object's chart part or picture goes too when nothing else uses it.
import type { Pkg } from "./styles";
import { insertInOrder, openPackage, save } from "./styles";
import { relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { SHEET_ORDER, addContentType, addRel, relativeTarget } from "./comments";
import { drawingKey, isQuarter, sheetGrid, turnOf } from "./pictures";
import type { Grid } from "./pictures";
import { lineBleed } from "./shapes";
import { dropFromGroup, orderInGroup, pieceOf, placeInGroup } from "./group-chart";
import { readProtection } from "./protection";
import { transitionally } from "./strict";
import { unlinkRid } from "./sheets";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const REL_DRAWING = `${NS_REL}/drawing`, REL_IMAGE = `${NS_REL}/image`;
const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";

export const EMU_PER_PX = 9525;

export class DrawingError extends Error {}

/** A chart (by its part) or another object (by its drawing and which of its anchors) on a sheet. */
export type DrawingTarget = { sheet: string; chart: string } | { sheet: string; drawing: string; index: number; key?: string };

/** A cell, counted from 1, and how many pixels into it. */
export interface Spot { col: number; row: number; x: number; y: number }

/** A move or resize, in pixels: how far the top-left corner goes, and how much wider and taller it gets. A move says the
 *  cells it goes `from` and `to` too, which count instead of how far: on screen, rows and columns aren't quite as big as in
 *  the file. */
export interface Placement { dx: number; dy: number; dw: number; dh: number; from?: Spot; to?: Spot }

/** How far a move goes in the file's own pixels. */
function moveIn(p: Placement, grid: Grid): Placement {
	if (!p.from || !p.to) return p;
	const at = (s: Spot) => {
		const c = cornerToPx(grid, { col: s.col - 1, colOff: 0, row: s.row - 1, rowOff: 0 });
		return { x: c.x + Math.min(s.x, Math.max(0, grid.col(s.col) - 1)), y: c.y + Math.min(s.y, Math.max(0, grid.row(s.row) - 1)) };
	};
	const from = at(p.from), to = at(p.to);
	return { dx: p.dx ? Math.round(to.x - from.x) : 0, dy: p.dy ? Math.round(to.y - from.y) : 0, dw: p.dw, dh: p.dh };
}

/** A corner of an anchor as the file has it: a column and row from 0, and how far into each, in EMUs. */
export interface Corner { col: number; colOff: number; row: number; rowOff: number }

const elements = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const kids = (el: Element | null | undefined, name: string): Element[] => (el ? elements(el).filter((e) => e.localName === name) : []);
const kid = (el: Element | null | undefined, name: string): Element | null => kids(el, name)[0] ?? null;
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const ANCHORS = ["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"];

/** Where a corner is, in pixels from the sheet's top left. */
export function cornerToPx(grid: Grid, c: Corner): { x: number; y: number } {
	let x = 0, y = 0;
	for (let i = 1; i <= c.col; i++) x += grid.col(i);
	for (let i = 1; i <= c.row; i++) y += grid.row(i);
	return { x: x + c.colOff / EMU_PER_PX, y: y + c.rowOff / EMU_PER_PX };
}

/** The corner at a point, in pixels from the sheet's top left: the cell it's in (hidden ones skipped) and how far into it. */
export function pxToCorner(grid: Grid, x: number, y: number): Corner {
	const walk = (at: number, size: (n: number) => number, last: number) => {
		let n = 0, start = 0;
		at = Math.max(0, at);
		while (n < last) {
			const w = size(n + 1);
			if (at < start + w) break;
			start += w;
			n++;
		}
		return { n, off: Math.max(0, Math.round((at - start) * EMU_PER_PX)) };
	};
	const c = walk(x, grid.col, 16383), r = walk(y, grid.row, 1048575);
	return { col: c.n, colOff: c.off, row: r.n, rowOff: r.off };
}

function readCorner(el: Element): Corner {
	const num = (n: string) => Math.round(Number(kid(el, n)?.textContent ?? 0)) || 0;
	return { col: num("col"), colOff: num("colOff"), row: num("row"), rowOff: num("rowOff") };
}

function writeCorner(el: Element, c: Corner): void {
	for (const [name, v] of [["col", c.col], ["colOff", c.colOff], ["row", c.row], ["rowOff", c.rowOff]] as const) {
		let part = kid(el, name);
		if (!part) {
			part = el.ownerDocument.createElementNS(NS_XDR, el.prefix ? `${el.prefix}:${name}` : name);
			el.appendChild(part);
		}
		part.textContent = String(v);
	}
}

/** What an anchor draws: its picture, shape, group, connector or frame. */
function drawnIn(anchor: Element): Element | null {
	return elements(anchor).find((e) => !["from", "to", "pos", "ext", "clientData"].includes(e.localName)) ?? null;
}

/** The xfrm that gives a drawn object's own place and size, if it has one. */
function xfrmOf(obj: Element): Element | null {
	if (obj.localName === "graphicFrame") return kid(obj, "xfrm");
	const pr = kid(obj, obj.localName === "grpSp" ? "grpSpPr" : "spPr");
	return kid(pr, "xfrm");
}

const emu = (el: Element | null, a: string) => Number(el?.getAttribute(a) ?? 0) || 0;

/** Where an anchor is on its sheet and its size, in pixels. */
function anchorBox(anchor: Element, grid: Grid): { x: number; y: number; w: number; h: number } {
	const kind = anchor.localName;
	const fromEl = kid(anchor, "from"), toEl = kid(anchor, "to"), posEl = kid(anchor, "pos"), extEl = kid(anchor, "ext");
	const from = kind === "absoluteAnchor" ? { x: emu(posEl, "x") / EMU_PER_PX, y: emu(posEl, "y") / EMU_PER_PX } : fromEl ? cornerToPx(grid, readCorner(fromEl)) : { x: 0, y: 0 };
	if (kind === "twoCellAnchor" && toEl) {
		const to = cornerToPx(grid, readCorner(toEl));
		return { ...from, w: to.x - from.x, h: to.y - from.y };
	}
	return { ...from, w: emu(extEl, "cx") / EMU_PER_PX, h: emu(extEl, "cy") / EMU_PER_PX };
}

/** Moves and resizes one anchor by `p`, keeping its kind and editAs. */
function placeAnchor(anchor: Element, p: Placement, grid: Grid): void {
	const kind = anchor.localName;
	const fromEl = kid(anchor, "from"), toEl = kid(anchor, "to"), posEl = kid(anchor, "pos"), extEl = kid(anchor, "ext");
	const from = anchorBox(anchor, grid);
	let { w, h } = from;
	const obj = drawnIn(anchor);
	const xfrm = obj ? xfrmOf(obj) : null;
	const ownExt = kid(xfrm, "ext");
	// Turned a quarter, its own width runs down its box.
	const quarter = isQuarter(turnOf(xfrm)?.rot ?? 0);
	// A picture is the size its own box gives (as Ingot draws it); its anchor follows.
	if (obj?.localName === "pic" && emu(ownExt, "cx") > 0 && emu(ownExt, "cy") > 0) {
		w = emu(ownExt, quarter ? "cy" : "cx") / EMU_PER_PX;
		h = emu(ownExt, quarter ? "cx" : "cy") / EMU_PER_PX;
	}
	// A line can be flat, straight across or down.
	const line = !!obj && lineBleed(obj) !== null;
	const nw = Math.max(line ? 0 : 1, w + p.dw), nh = Math.max(line && nw >= 1 ? 0 : 1, h + p.dh);
	const nx = Math.max(0, from.x + p.dx), ny = Math.max(0, from.y + p.dy);
	const E = (px: number) => Math.round(px * EMU_PER_PX);
	if (kind === "absoluteAnchor") {
		posEl?.setAttribute("x", String(E(nx)));
		posEl?.setAttribute("y", String(E(ny)));
	} else if (fromEl) writeCorner(fromEl, pxToCorner(grid, nx, ny));
	if (kind === "twoCellAnchor" && toEl) writeCorner(toEl, pxToCorner(grid, nx + nw, ny + nh));
	else if (extEl) {
		extEl.setAttribute("cx", String(E(nw)));
		extEl.setAttribute("cy", String(E(nh)));
	}
	// The object's own box: scaled with the anchor and kept centred in it (a turned shape's box isn't its anchor's).
	// A chart's frame, which Excel leaves at 0, stays so.
	const off = kid(xfrm, "off");
	if (ownExt && (emu(ownExt, "cx") > 0 || emu(ownExt, "cy") > 0)) {
		const wider = w > 0 ? nw / w : 1, taller = h > 0 ? nh / h : 1;
		// A flat line made to slope has no height of its own to scale.
		const flat = line && (w <= 0 || h <= 0);
		const cx = flat ? E(quarter ? nh : nw) : Math.round(emu(ownExt, "cx") * (quarter ? taller : wider)), cy = flat ? E(quarter ? nw : nh) : Math.round(emu(ownExt, "cy") * (quarter ? wider : taller));
		ownExt.setAttribute("cx", String(cx));
		ownExt.setAttribute("cy", String(cy));
		if (off) {
			off.setAttribute("x", String(Math.max(0, Math.round(E(nx + nw / 2) - cx / 2))));
			off.setAttribute("y", String(Math.max(0, Math.round(E(ny + nh / 2) - cy / 2))));
		}
	}
}

/** The sheet, its drawing and their parts, read for a change. */
interface Opened {
	pkg: Pkg;
	sheetZip: string;
	sheetPart: string;
	sheetDoc: Document;
	sheetRelsName: string;
	sheetRels: Document;
	/** The sheet's drawing; created (but not yet listed) when it had none and `create` was asked. */
	drawingPath: string;
	drawingDoc: Document;
	drawingRelsName: string;
	drawingRels: Document;
	isNew: boolean;
	grid: Grid;
}

const EMPTY_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`;

async function openSheet(pkg: Pkg, sheetName: string, parseXml: ParseXml, create: boolean): Promise<Opened> {
	const sheetZip = await pkg.sheetPath(sheetName);
	const sheetPart = sheetZip.replace(/\\/g, "/").replace(/^\//, "");
	const sheetRelsName = relsPath(sheetPart);
	const sheetRels = parseXml((await pkg.read(sheetRelsName)) ?? EMPTY_RELS);
	const sheetXml = (await pkg.read(sheetZip))!;
	const sheetDoc = parseXml(sheetXml);
	const drawingEl = elements(sheetDoc.documentElement).find((e) => e.localName === "drawing");
	const rid = drawingEl?.getAttributeNS(NS_REL, "id") || drawingEl?.getAttribute("r:id");
	const rel = all(sheetRels, "Relationship").find((r) => r.getAttribute("Id") === rid && r.getAttribute("Type") === REL_DRAWING);
	let drawingPath: string, xml: string | null = null;
	if (rel) {
		drawingPath = resolveTarget(sheetPart, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		xml = await pkg.read(drawingPath);
	} else {
		if (!create) throw new DrawingError("This sheet has no pictures or charts.");
		drawingPath = "";
		for (let n = 1; !drawingPath; n++) if (!pkg.find(`xl/drawings/drawing${n}.xml`)) drawingPath = `xl/drawings/drawing${n}.xml`;
	}
	if (rel && !xml) throw new DrawingError("The sheet's drawing is missing from the file.");
	const drawingDoc = parseXml(xml ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"/>`);
	const drawingRelsName = relsPath(drawingPath);
	const drawingRels = parseXml((rel ? await pkg.read(drawingRelsName) : null) ?? EMPTY_RELS);
	return { pkg, sheetZip, sheetPart, sheetDoc, sheetRelsName, sheetRels, drawingPath, drawingDoc, drawingRelsName, drawingRels, isNew: !rel, grid: sheetGrid(sheetXml) };
}

/** The anchor, or mc:AlternateContent holding anchors, that a target names, as a child of the drawing's root; and for a
 *  chart grouped with shapes, the part of its group that's the chart. */
function locate(o: Opened, target: DrawingTarget): { top: Element; piece?: Element } {
	const root = o.drawingDoc.documentElement;
	const tops = elements(root);
	if ("chart" in target) {
		const rids = new Set(all(o.drawingRels, "Relationship").filter((r) => r.getAttribute("TargetMode") !== "External" && resolveTarget(o.drawingPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase() === target.chart.toLowerCase()).map((r) => r.getAttribute("Id")));
		for (const top of tops) {
			const hit = all(top, "graphicData").find((g) => all(g, "*").some((e) => rids.has(e.getAttributeNS(NS_REL, "id") || e.getAttribute("r:id"))));
			if (!hit) continue;
			const piece = pieceOf(hit);
			return { top, ...(piece ? { piece } : {}) };
		}
		throw new DrawingError("Couldn't find the chart on its sheet.");
	}
	if (resolveTarget("", target.drawing).toLowerCase() !== o.drawingPath.toLowerCase()) throw new DrawingError("Couldn't find the picture on its sheet.");
	let top = tops[target.index];
	// The anchors may have moved since it was drawn (one deleted or sent back): found again by what it draws.
	if (target.key !== undefined && (!top || drawingKey(top) !== target.key)) {
		const same = tops.filter((t) => drawingKey(t) === target.key);
		if (same.length !== 1) throw new DrawingError("The picture changed since it was shown. Try again.");
		top = same[0];
	}
	if (!top || (!ANCHORS.includes(top.localName) && top.localName !== "AlternateContent")) throw new DrawingError("Couldn't find the picture on its sheet.");
	return { top };
}

/** The anchor holding a part of a group. */
function anchorOf(piece: Element): Element {
	let el = piece;
	while (!ANCHORS.includes(el.localName)) el = el.parentNode as Element;
	return el;
}

/** The anchors in a child of the drawing's root: itself, or each choice of an mc:AlternateContent. */
const anchorsIn = (top: Element): Element[] => (ANCHORS.includes(top.localName) ? [top] : ANCHORS.flatMap((a) => all(top, a)));

async function write(o: Opened, parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const { pkg } = o;
	pkg.zip.file(pkg.find(o.drawingPath) ?? o.drawingPath, serialize(o.drawingDoc));
	if (all(o.drawingRels, "Relationship").length || pkg.find(o.drawingRelsName)) pkg.zip.file(pkg.find(o.drawingRelsName) ?? o.drawingRelsName, serialize(o.drawingRels));
	if (o.isNew) {
		// A sheet with no drawing yet: Excel's <drawing r:id> and the part's content type.
		const id = addRel(o.sheetRels, REL_DRAWING, relativeTarget(o.sheetPart, o.drawingPath));
		const root = o.sheetDoc.documentElement;
		const el = o.sheetDoc.createElementNS(root.namespaceURI ?? NS_MAIN, root.prefix ? `${root.prefix}:drawing` : "drawing");
		el.setAttributeNS(NS_REL, "r:id", id);
		insertInOrder(root, el, SHEET_ORDER);
		pkg.zip.file(o.sheetZip, serialize(o.sheetDoc));
		pkg.zip.file(pkg.find(o.sheetRelsName) ?? o.sheetRelsName, serialize(o.sheetRels));
		await addContentType(pkg, parseXml, serialize, o.drawingPath, CT_DRAWING);
	}
}

/** Runs a change in the usual (transitional) form, so a Strict file is changed as any other and kept Strict. */
async function change(data: Uint8Array, parseXml: ParseXml, run: (pkg: Pkg) => Promise<Uint8Array>): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, async (plain) => run(await openPackage(plain, parseXml)));
	return run(pkg);
}

/** Moves or resizes a chart, picture or shape: its anchor is rewritten for its new place, as Excel would save it. */
export function placeDrawing(data: Uint8Array, target: DrawingTarget, p: Placement, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return change(data, parseXml, async (pkg) => {
		const o = await openSheet(pkg, target.sheet, parseXml, false);
		const { top, piece } = locate(o, target);
		p = moveIn(p, o.grid);
		if (piece) {
			// A chart in a group moves alone in it, and the group's box follows what it holds.
			const anchor = anchorOf(piece), by = placeInGroup(piece, p, anchorBox(anchor, o.grid));
			if (!by) throw new DrawingError("This chart is in a turned group of shapes. Move or resize it in Excel.");
			placeAnchor(anchor, by, o.grid);
		} else for (const anchor of anchorsIn(top)) placeAnchor(anchor, p, o.grid);
		await write(o, parseXml, serialize);
		return save(pkg.zip);
	});
}

/**
 * Changes what one of a sheet's drawings draws: `edit` is given the anchor holding it (or the mc:AlternateContent round it)
 * and the workbook's parts, and says false when it only looked. A picture nothing in the drawing uses any more goes.
 */
export function editDrawing(data: Uint8Array, target: DrawingTarget, edit: (top: Element, pkg: Pkg) => Promise<boolean>, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return change(data, parseXml, async (pkg) => {
		const o = await openSheet(pkg, target.sheet, parseXml, false);
		const { top } = locate(o, target), had = ridsIn(top);
		if (!(await edit(top, pkg))) return data;
		const still = new Set(ridsIn(o.drawingDoc.documentElement)), gone: string[] = [];
		for (const r of all(o.drawingRels, "Relationship").filter((x) => had.includes(x.getAttribute("Id") ?? "") && !still.has(x.getAttribute("Id") ?? ""))) {
			if (r.getAttribute("TargetMode") !== "External") gone.push(resolveTarget(o.drawingPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
			r.parentNode?.removeChild(r);
		}
		await write(o, parseXml, serialize);
		for (const part of gone) await dropIfUnused(pkg, part, parseXml, serialize);
		return save(pkg.zip);
	});
}

/** Brings a chart, picture or shape in front of the others on its sheet, or sends it behind them. */
export function orderDrawing(data: Uint8Array, target: DrawingTarget, to: "front" | "back", parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return change(data, parseXml, async (pkg) => {
		const o = await openSheet(pkg, target.sheet, parseXml, false);
		const { top, piece } = locate(o, target), root = o.drawingDoc.documentElement;
		if (piece) orderInGroup(piece, to);
		else {
			root.removeChild(top);
			if (to === "front") root.appendChild(top);
			else root.insertBefore(top, root.firstChild);
		}
		await write(o, parseXml, serialize);
		return save(pkg.zip);
	});
}

/** Every relationship-id attribute in an element and those inside it. */
function ridsIn(el: Element): string[] {
	const out: string[] = [];
	for (const e of [el, ...all(el, "*")]) for (const a of Array.from(e.attributes)) if (a.namespaceURI === NS_REL && a.value) out.push(a.value);
	return out;
}

/** Deletes a part nothing links to any more, with its own links, its content type, and the parts only it used. */
async function dropIfUnused(pkg: Pkg, path: string, parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const name = pkg.find(path);
	if (!name) return;
	const want = path.toLowerCase();
	for (const relsName of Object.keys(pkg.zip.files).filter((n) => /\.rels$/i.test(n) && !pkg.zip.files[n]!.dir)) {
		const owner = relsName.replace(/\\/g, "/").replace(/^\//, "").replace(/_rels\/([^/]*)\.rels$/i, "$1");
		const doc = parseXml(await pkg.zip.file(relsName)!.async("string"));
		for (const r of all(doc, "Relationship")) {
			if (r.getAttribute("TargetMode") === "External") continue;
			if (resolveTarget(owner, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase() === want) return;
		}
	}
	const ownRels = pkg.find(relsPath(path));
	const targets: string[] = [];
	if (ownRels) {
		for (const r of all(parseXml(await pkg.zip.file(ownRels)!.async("string")), "Relationship")) {
			if (r.getAttribute("TargetMode") !== "External") targets.push(resolveTarget(path, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
		}
		pkg.zip.remove(ownRels);
	}
	pkg.zip.remove(name);
	const ctName = pkg.find("[Content_Types].xml");
	const ct = await pkg.read("[Content_Types].xml");
	if (ctName && ct) {
		const doc = parseXml(ct);
		const over = all(doc, "Override").filter((e) => (e.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === want);
		if (over.length) {
			for (const e of over) e.parentNode?.removeChild(e);
			pkg.zip.file(ctName, serialize(doc));
		}
	}
	for (const t of targets) await dropIfUnused(pkg, t, parseXml, serialize);
}

/**
 * After a slicer's or timeline's shape is deleted, as Excel does: it goes from its sheet's slicers or timelines (the part
 * too, once empty), and its cache, with the workbook's name for it, once no other uses it. What a slicer filtered stays
 * filtered; timeline-delete.ts clears a timeline's filter.
 */
async function dropSlicers(o: Opened, kind: "slicer" | "timeline", names: Set<string>, parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const { pkg } = o;
	const caches = new Set<string>();
	const gone: string[] = [];
	for (const r of all(o.sheetRels, "Relationship")) {
		if (!(r.getAttribute("Type") ?? "").endsWith(`/${kind}`)) continue;
		const path = resolveTarget(o.sheetPart, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		const xml = await pkg.read(path);
		if (!xml) continue;
		const doc = parseXml(xml);
		for (const el of elements(doc.documentElement)) {
			if (!names.has(el.getAttribute("name") ?? "")) continue;
			caches.add(el.getAttribute("cache") ?? "");
			doc.documentElement.removeChild(el);
		}
		pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
		if (elements(doc.documentElement).length) continue;
		// None left in the part: the sheet stops listing it.
		const id = r.getAttribute("Id") ?? "";
		r.parentNode?.removeChild(r);
		unlinkRid(o.sheetDoc, id);
		gone.push(path);
	}
	pkg.zip.file(o.sheetZip, serialize(o.sheetDoc));
	const sheetRels = pkg.find(o.sheetRelsName);
	if (all(o.sheetRels, "Relationship").length) pkg.zip.file(sheetRels ?? o.sheetRelsName, serialize(o.sheetRels));
	else if (sheetRels) pkg.zip.remove(sheetRels);
	for (const path of gone) await dropIfUnused(pkg, path, parseXml, serialize);
	// Caches another slicer or timeline still shows stay.
	for (const n of Object.keys(pkg.zip.files)) {
		if (!/^xl\/(?:slicers|timelines)\/[^/]+\.xml$/i.test(n)) continue;
		for (const el of elements(parseXml((await pkg.zip.file(n)!.async("string"))).documentElement)) caches.delete(el.getAttribute("cache") ?? "");
	}
	caches.delete("");
	if (!caches.size) return;
	const wbRelsName = relsPath(pkg.wbPath);
	const wbRels = parseXml((await pkg.read(wbRelsName)) ?? EMPTY_RELS);
	const wb = parseXml((await pkg.read(pkg.wbPath))!);
	const drop: string[] = [];
	for (const r of all(wbRels, "Relationship")) {
		if (!(r.getAttribute("Type") ?? "").endsWith(`/${kind}Cache`)) continue;
		const path = resolveTarget(pkg.wbPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
		const xml = await pkg.read(path);
		const name = xml ? parseXml(xml).documentElement.getAttribute("name") ?? "" : "";
		if (!caches.has(name)) continue;
		const id = r.getAttribute("Id") ?? "";
		r.parentNode?.removeChild(r);
		unlinkRid(wb, id);
		// Excel names each slicer cache in the workbook's names.
		for (const d of all(wb, "definedName")) {
			// A name of the same spelling kept on a sheet is someone's own.
			if (d.getAttribute("name") !== name || d.hasAttribute("localSheetId")) continue;
			const list = d.parentNode as Element;
			list.removeChild(d);
			if (!elements(list).length) list.parentNode?.removeChild(list);
		}
		drop.push(path);
	}
	pkg.zip.file(pkg.find(pkg.wbPath) ?? pkg.wbPath, serialize(wb));
	pkg.zip.file(pkg.find(wbRelsName) ?? wbRelsName, serialize(wbRels));
	for (const path of drop) await dropIfUnused(pkg, path, parseXml, serialize);
}

/**
 * Deletes a chart, picture, shape, slicer or timeline from its sheet. Its chart part (with its colours, style and other parts) or
 * its picture goes too once nothing else uses it, and the drawing itself once it's empty; a slicer's or
 * timeline's own parts go as dropSlicers says.
 */
export function deleteDrawing(data: Uint8Array, target: DrawingTarget, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return change(data, parseXml, async (pkg) => {
		const o = await openSheet(pkg, target.sheet, parseXml, false);
		const { top, piece } = locate(o, target), root = o.drawingDoc.documentElement;
		const named = (tag: string) => new Set(all(piece ?? top, tag).map((e) => e.getAttribute("name") ?? ""));
		const slicers = named("slicer"), timelines = named("timeslicer");
		const rids = new Set(ridsIn(piece ?? top));
		// A chart in a group leaves the group's other shapes where they are.
		const anchor = piece && anchorOf(piece), left = piece && dropFromGroup(piece, anchorBox(anchor!, o.grid));
		if (left && !left.empty) placeAnchor(anchor!, left.by, o.grid);
		else root.removeChild(top);
		const still = new Set(ridsIn(root));
		const gone: string[] = [];
		for (const r of all(o.drawingRels, "Relationship")) {
			const id = r.getAttribute("Id") ?? "";
			if (!rids.has(id) || still.has(id)) continue;
			if (r.getAttribute("TargetMode") !== "External") gone.push(resolveTarget(o.drawingPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")));
			r.parentNode?.removeChild(r);
		}
		if (!elements(root).length && !all(o.drawingRels, "Relationship").length) {
			// Nothing left on the sheet: the drawing goes, as Excel leaves a sheet with no drawing.
			const sheetRoot = o.sheetDoc.documentElement;
			for (const el of elements(sheetRoot).filter((e) => e.localName === "drawing")) {
				const id = el.getAttributeNS(NS_REL, "id") || el.getAttribute("r:id");
				for (const r of all(o.sheetRels, "Relationship").filter((x) => x.getAttribute("Id") === id)) r.parentNode?.removeChild(r);
				sheetRoot.removeChild(el);
			}
			pkg.zip.file(o.sheetZip, serialize(o.sheetDoc));
			const sheetRels = pkg.find(o.sheetRelsName);
			if (all(o.sheetRels, "Relationship").length) pkg.zip.file(sheetRels ?? o.sheetRelsName, serialize(o.sheetRels));
			else if (sheetRels) pkg.zip.remove(sheetRels);
			const rels = pkg.find(o.drawingRelsName);
			if (rels) pkg.zip.remove(rels);
			await dropIfUnused(pkg, o.drawingPath, parseXml, serialize);
		} else await write(o, parseXml, serialize);
		for (const part of gone) await dropIfUnused(pkg, part, parseXml, serialize);
		if (slicers.size) await dropSlicers(o, "slicer", slicers, parseXml, serialize);
		if (timelines.size) await dropSlicers(o, "timeline", timelines, parseXml, serialize);
		return save(pkg.zip);
	});
}

export type ImageKind = "png" | "jpeg" | "gif";

/** A picture's kind and size in pixels, from its first bytes; null for one Ingot can't put in a workbook. */
export function imageInfo(b: Uint8Array): { kind: ImageKind; width: number; height: number } | null {
	const u16 = (i: number) => (b[i]! << 8) | b[i + 1]!, u32 = (i: number) => ((b[i]! << 24) | (b[i + 1]! << 16) | (b[i + 2]! << 8) | b[i + 3]!) >>> 0;
	if (b.length > 24 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return { kind: "png", width: u32(16), height: u32(20) };
	if (b.length > 10 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { kind: "gif", width: b[6]! | (b[7]! << 8), height: b[8]! | (b[9]! << 8) };
	if (b.length > 4 && b[0] === 0xff && b[1] === 0xd8) {
		// The frame header (SOF0-SOF15, but not DHT, JPG or DAC) gives the size.
		for (let i = 2; i + 9 < b.length;) {
			if (b[i] !== 0xff) { i++; continue; }
			const m = b[i + 1]!;
			if (m === 0xff) { i++; continue; }
			if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) { i += 2; continue; }
			if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { kind: "jpeg", width: u16(i + 7), height: u16(i + 5) };
			i += 2 + u16(i + 2);
		}
	}
	return null;
}

/** Where a JPEG photo says which way up it is (its EXIF orientation, 1 to 8), or null when it doesn't. */
function orientationAt(b: Uint8Array): { value: number; at: number; little: boolean } | null {
	if (b[0] !== 0xff || b[1] !== 0xd8) return null;
	const view = new DataView(b.buffer, b.byteOffset, b.byteLength);
	for (let i = 2; i + 4 <= b.length && b[i] === 0xff && b[i + 1] !== 0xda;) {
		if (b[i + 1] === 0xff) { i++; continue; }
		const end = Math.min(b.length, i + 2 + view.getUint16(i + 2)), tiff = i + 10;
		if (b[i + 1] === 0xe1 && tiff + 8 <= end && String.fromCharCode(...b.subarray(i + 4, i + 10)) === "Exif\0\0") {
			const little = b[tiff] === 0x49, dir = tiff + view.getUint32(tiff + 4, little);
			if (dir + 2 > end) return null;
			for (let n = view.getUint16(dir, little), at = dir + 2; n > 0 && at + 12 <= end; n--, at += 12) {
				if (view.getUint16(at, little) !== 0x112 || view.getUint16(at + 2, little) !== 3) continue;
				const value = view.getUint16(at + 8, little);
				return value >= 1 && value <= 8 ? { value, at: at + 8, little } : null;
			}
			return null;
		}
		i = Math.max(i + 4, end);
	}
	return null;
}

/** The turn (degrees clockwise) and mirroring, done first, that put a photo the right way up, by its EXIF orientation. */
const UPRIGHT: Record<number, { rot: number; flipH?: true; flipV?: true }> = { 2: { rot: 0, flipH: true }, 3: { rot: 180 }, 4: { rot: 0, flipV: true }, 5: { rot: 270, flipH: true }, 6: { rot: 90 }, 7: { rot: 90, flipH: true }, 8: { rot: 270 } };

/** The largest a new picture is placed, in pixels on its longer side; a bigger one is scaled down to this. */
export const MAX_PICTURE_PX = 800;

const CONTENT_TYPE: Record<ImageKind, string> = { png: "image/png", jpeg: "image/jpeg", gif: "image/gif" };

/**
 * Insert › Picture: the image placed with its top left at a cell (from 1), at its own size (scaled down past
 * MAX_PICTURE_PX), as Excel places one: a twoCellAnchor that moves with its cells (editAs="oneCell") holding an xdr:pic
 * whose picture is a new part in xl/media. The sheet gets a drawing if it had none. A photo taken with the phone or camera
 * turned is turned in its place: Excel doesn't go by what the photo itself says, which is reset so that nothing turns it twice.
 */
export function insertPicture(data: Uint8Array, sheetName: string, at: { row: number; col: number }, image: Uint8Array, name: string, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const info = imageInfo(image);
	if (!info || !info.width || !info.height) return Promise.reject(new DrawingError("Ingot can insert .png, .jpg and .gif pictures."));
	const said = info.kind === "jpeg" ? orientationAt(image) : null, upright = said ? UPRIGHT[said.value] : undefined;
	if (said && upright) {
		image = image.slice();
		new DataView(image.buffer).setUint16(said.at, 1, said.little);
	}
	return change(data, parseXml, async (pkg) => {
		const o = await openSheet(pkg, sheetName, parseXml, true);
		let media = "";
		for (let n = 1; !media; n++) {
			const stem = `xl/media/image${n}.`;
			let taken = false;
			pkg.zip.forEach((f) => { if (f.replace(/^\//, "").toLowerCase().startsWith(stem)) taken = true; });
			if (!taken) media = `${stem}${info.kind}`;
		}
		pkg.zip.file(media, image);
		await addContentType(pkg, parseXml, serialize, media, CONTENT_TYPE[info.kind], info.kind);
		const rid = addRel(o.drawingRels, REL_IMAGE, relativeTarget(o.drawingPath, media));
		const ids = all(o.drawingDoc, "cNvPr").map((e) => Number(e.getAttribute("id")) || 0);
		const id = Math.max(1, ...ids) + 1;
		const scale = Math.min(1, MAX_PICTURE_PX / Math.max(info.width, info.height));
		const w = Math.max(1, Math.round(info.width * scale)), h = Math.max(1, Math.round(info.height * scale));
		const from: Corner = { col: Math.max(0, at.col - 1), colOff: 0, row: Math.max(0, at.row - 1), rowOff: 0 };
		const start = cornerToPx(o.grid, from);
		const [bw, bh] = upright && isQuarter(upright.rot) ? [h, w] : [w, h];
		const to = pxToCorner(o.grid, start.x + bw, start.y + bh);
		const turned = upright ? `${upright.rot ? ` rot="${upright.rot * 60000}"` : ""}${upright.flipH ? ' flipH="1"' : ""}${upright.flipV ? ' flipV="1"' : ""}` : "";
		const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
		const corner = (tag: string, c: Corner) => `<xdr:${tag}><xdr:col>${c.col}</xdr:col><xdr:colOff>${c.colOff}</xdr:colOff><xdr:row>${c.row}</xdr:row><xdr:rowOff>${c.rowOff}</xdr:rowOff></xdr:${tag}>`;
		const E = (px: number) => Math.round(px * EMU_PER_PX);
		const xml = `<xdr:twoCellAnchor xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}" editAs="oneCell">${corner("from", from)}${corner("to", to)}<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id - 1}" descr="${esc(name)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${NS_REL}" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm${turned}><a:off x="${Math.max(0, E(start.x + (bw - w) / 2))}" y="${Math.max(0, E(start.y + (bh - h) / 2))}"/><a:ext cx="${E(w)}" cy="${E(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>`;
		o.drawingDoc.documentElement.appendChild(o.drawingDoc.importNode(parseXml(xml).documentElement, true));
		await write(o, parseXml, serialize);
		return save(pkg.zip);
	});
}

/** The names of the slicer caches that filter a table (`columns`: only those on these columns, by id). */
export async function tableSlicerCaches(pkg: Pkg, tableId: string, columns: string[] | null, parseXml: ParseXml): Promise<Set<string>> {
	const out = new Set<string>();
	for (const n of Object.keys(pkg.zip.files)) {
		if (!/^\/?xl[\\/]slicerCaches[\\/][^\\/]+\.xml$/i.test(n)) continue;
		const root = parseXml(await pkg.zip.file(n)!.async("string")).documentElement;
		if (all(root, "tableSlicerCache").some((t) => t.getAttribute("tableId") === tableId && (!columns || columns.includes(t.getAttribute("column") ?? "")))) out.add(root.getAttribute("name") ?? "");
	}
	return out;
}

/**
 * Deletes the slicers that filter a table (`columns`: only those on these columns, by id), as Excel does when the table
 * is turned into a range or the column goes. The file as it was when there are none. Refused for one on a sheet whose
 * protection keeps its objects from being changed.
 */
export async function deleteTableSlicers(data: Uint8Array, tableId: string, columns: string[] | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	if ((await openPackage(data, parseXml)).strict) {
		let changed = false;
		const out = await transitionally(data, async (plain) => {
			const without = await deleteTableSlicers(plain, tableId, columns, parseXml, serialize);
			changed = without !== plain;
			return without;
		});
		return changed ? out : data;
	}
	for (;;) {
		const pkg = await openPackage(data, parseXml);
		const caches = await tableSlicerCaches(pkg, tableId, columns, parseXml);
		if (!caches.size) return data;
		const names = new Set<string | null>();
		for (const n of Object.keys(pkg.zip.files)) {
			if (!/^\/?xl[\\/]slicers[\\/][^\\/]+\.xml$/i.test(n)) continue;
			for (const s of elements(parseXml(await pkg.zip.file(n)!.async("string")).documentElement)) if (caches.has(s.getAttribute("cache") ?? "")) names.add(s.getAttribute("name"));
		}
		let target: DrawingTarget | undefined;
		for (const s of names.size ? all(parseXml((await pkg.read(pkg.wbPath))!), "sheet") : []) {
			const sheet = s.getAttribute("name") ?? "";
			const o = await pkg.sheetPath(sheet).then(() => openSheet(pkg, sheet, parseXml, false)).catch(() => null);
			const tops = o ? elements(o.drawingDoc.documentElement) : [], index = tops.findIndex((t) => all(t, "slicer").some((x) => names.has(x.getAttribute("name"))));
			if (!o || index < 0) continue;
			const locked = readProtection((await pkg.read(o.sheetZip)) ?? "");
			if (locked && !locked.allowed.has("objects")) throw new DrawingError(`A slicer of this table is on ${sheet}, which is protected. Unprotect ${sheet} first.`);
			if (all(tops[index]!, "grpSp").length) throw new DrawingError("A slicer of this table is in a group with other shapes. Ungroup it in Excel first.");
			target = { sheet, drawing: o.drawingPath, index };
			break;
		}
		if (!target) return data;
		data = await deleteDrawing(data, target, parseXml, serialize);
	}
}
