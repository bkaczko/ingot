// Pictures and charts in an .ods file: inserted, moved, resized, sent back or forward, and deleted. LibreOffice keeps
// each in a frame (draw:frame) inside the cell it's anchored to, or in the sheet's shapes when it's anchored to the
// sheet, with its size and place beside the frame's cell; a picture's file is in Pictures, and a chart's in a folder
// of its own. The changes are found by comparing the drawings of the .xlsx copy before and after.
import JSZip from "jszip";
import { indexToCol, relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import { isQuarter, sheetGrid, turnOf } from "./pictures";
import type { OdsGrid } from "./ods";
import { odfSheet } from "./ods-sheets";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const XLINK = "http://www.w3.org/1999/xlink";
const MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const EMU_PER_PX = 9525;

export class OdsDrawingError extends Error {}

const elements = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const kid = (el: Element | null | undefined, name: string): Element | undefined => (el ? elements(el).find((e) => e.localName === name) : undefined);
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));

// ---------- turned pictures ----------

/** How a picture is turned (degrees clockwise) and mirrored. */
export interface FrameTurn { rot: number; flipH: boolean; flipV: boolean }

/** Where the point `x`, `y` goes when it's turned clockwise about 0, 0. */
const turnPoint = (rot: number, x: number, y: number) => {
	const a = (rot * Math.PI) / 180;
	return { x: x * Math.cos(a) - y * Math.sin(a), y: x * Math.sin(a) + y * Math.cos(a) };
};

/**
 * A frame's draw:transform ("rotate (-1.57) translate (1cm 2cm)"): its turn, and the top left of the box Excel places a
 * picture of this size (before it's turned) by, in pixels. Null without one, or with a kind LibreOffice's pictures don't have.
 */
export function frameTurn(transform: string | null, w: number, h: number, length: (v: string) => number): { rot: number; x: number; y: number } | null {
	if (!transform || /matrix|skew|scale/i.test(transform)) return null;
	const angle = Number(/rotate\s*\(\s*([^)]+?)\s*\)/i.exec(transform)?.[1] ?? 0);
	const move = /translate\s*\(\s*([^\s,)]+)(?:[\s,]+([^\s,)]+))?\s*\)/i.exec(transform);
	if (!Number.isFinite(angle)) return null;
	// OpenDocument turns the other way, in radians.
	const rot = (((Math.round(((-angle * 180) / Math.PI) * 1000) / 1000) % 360) + 360) % 360;
	const mid = turnPoint(rot, w / 2, h / 2);
	const [bw, bh] = isQuarter(rot) ? [h, w] : [w, h];
	return { rot, x: length(move?.[1] ?? "0cm") + mid.x - bw / 2, y: length(move?.[2] ?? "0cm") + mid.y - bh / 2 };
}

/** The draw:transform that turns a picture and puts its box's top left at `x`, `y` (in pixels). */
export function turnTransform(rot: number, x: number, y: number, w: number, h: number): string {
	const mid = turnPoint(rot, w / 2, h / 2);
	const [bw, bh] = isQuarter(rot) ? [h, w] : [w, h];
	return `rotate (${Number(((-rot * Math.PI) / 180).toFixed(13))}) translate (${inches(x + bw / 2 - mid.x)} ${inches(y + bh / 2 - mid.y)})`;
}

const inches = (px: number): string => `${Number((px / 96).toFixed(6))}in`;

// ---------- the copy's drawings ----------

/** A picture or chart in the .xlsx copy: its place (the cell its box starts in, from 1, and pixels into it) and its own size. */
export interface CopyDrawing {
	/** What it is, the same before and after a change: its number, name and part. */
	key: string;
	kind: "picture" | "chart" | "other";
	part: string;
	name: string;
	desc?: string;
	col: number;
	row: number;
	x: number;
	y: number;
	width: number;
	height: number;
	turn: FrameTurn;
}

/** Every sheet's drawings in an .xlsx file Ingot made or changed, furthest back first. */
export async function copyDrawings(zip: JSZip, parseXml: ParseXml): Promise<CopyDrawing[][]> {
	const names = new Map<string, string>();
	zip.forEach((n, e) => e.dir || names.set(n.replace(/^\//, "").toLowerCase(), n));
	const text = async (p: string) => { const n = names.get(p.toLowerCase()); return n ? (await zip.file(n)!.async("string")).replace(/^\uFEFF/, "") : null; };
	const rels = async (part: string) => {
		const xml = await text(relsPath(part));
		return xml ? all(parseXml(xml), "Relationship").map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	const wb = await text("xl/workbook.xml");
	const wbRels = await rels("xl/workbook.xml");
	const out: CopyDrawing[][] = [];
	for (const s of wb ? all(parseXml(wb), "sheet") : []) {
		const list: CopyDrawing[] = [];
		out.push(list);
		const part = wbRels.find((r) => r.id === (s.getAttributeNS(NS_REL, "id") || s.getAttribute("r:id")))?.target;
		for (const d of part ? (await rels(part)).filter((r) => r.type.endsWith("/drawing")) : []) {
			const xml = await text(d.target);
			if (!xml) continue;
			const own = await rels(d.target), grid = sheetGrid((await text(part!)) ?? "");
			for (const anchor of elements(parseXml(xml).documentElement)) {
				const corner = (el: Element | undefined) => {
					const num = (n: string) => Number(kid(el, n)?.textContent ?? 0) || 0;
					return { col: num("col") + 1, row: num("row") + 1, x: num("colOff") / EMU_PER_PX, y: num("rowOff") / EMU_PER_PX };
				};
				const from = corner(kid(anchor, "from")), toEl = kid(anchor, "to"), label = all(anchor, "cNvPr")[0];
				const pic = kid(anchor, "pic"), chart = all(anchor, "chart")[0];
				const at = (pic ? all(pic, "blip")[0] : chart), rid = at?.getAttributeNS(NS_REL, pic ? "embed" : "id") || at?.getAttribute(pic ? "r:embed" : "r:id");
				const target = own.find((r) => r.id === rid)?.target ?? "";
				const size = (el: Element | undefined) => ({ w: (Number(el?.getAttribute("cx")) || 0) / EMU_PER_PX, h: (Number(el?.getAttribute("cy")) || 0) / EMU_PER_PX });
				const xfrm = kid(kid(pic, "spPr"), "xfrm");
				const turn = turnOf(xfrm) ?? { rot: 0, flipH: false, flipV: false };
				// A picture is the size its own box gives; a chart, the cells its anchor spans or the size it says.
				let { w, h } = size(kid(xfrm, "ext"));
				if (!w || !h) {
					({ w, h } = size(kid(anchor, "ext")));
					if (toEl) {
						const to = corner(toEl);
						w = to.x - from.x;
						h = to.y - from.y;
						for (let c = from.col; c < to.col; c++) w += grid.col(c);
						for (let r = from.row; r < to.row; r++) h += grid.row(r);
					}
				}
				list.push({
					key: `${label?.getAttribute("id") ?? ""}|${label?.getAttribute("name") ?? ""}|${target}`, kind: pic && target ? "picture" : chart && target ? "chart" : "other",
					part: target, name: label?.getAttribute("name") ?? "", desc: label?.getAttribute("descr") || undefined, ...from, width: w, height: h, turn,
				});
			}
		}
	}
	return out;
}

// ---------- the file ----------

/** What changing the file's drawings needs from its save. */
export interface OdsDrawingContext {
	zip: JSZip;
	doc: Document;
	/** A flat file (.fods), whose pictures are in its XML. */
	flat: boolean;
	tables: Element[];
	/** The sheets' own names. */
	names: string[];
	/** For each sheet: every frame in it, in the file's order, before any change. */
	frames: Element[][];
	/** For each sheet, by the copy's order: its drawings' frames and chart folders. */
	links: { frame: number; object?: string }[][];
	grids: OdsGrid[];
	/** The files of the changed copy. */
	edited: JSZip;
	/** Anchors a frame to a cell, once the sheet's cells are saved. */
	anchor: (sheet: number, row: number, col: number, frame: Element) => void;
	parseXml: ParseXml;
	serialize: (doc: Document) => string;
}

const attrName = (root: Element, ns: string, local: string) => { const p = root.lookupPrefix(ns); return p ? `${p}:${local}` : local; };

/** The namespaces frames need, declared on the document if they aren't. */
export function declareDrawing(doc: Document): void {
	for (const [p, ns] of [["draw", DRAW], ["svg", SVG], ["xlink", XLINK]] as const) if (!doc.documentElement.lookupPrefix(ns)) doc.documentElement.setAttributeNS(XMLNS, `xmlns:${p}`, ns);
}

/** The frames in each sheet, in the file's order. */
export const sheetFrames = (tables: Element[]): Element[][] => tables.map((t) => Array.from(t.getElementsByTagNameNS(DRAW, "frame")));

/**
 * Makes the changes to pictures and charts (`was` before, `now` after) in the file. Charts new in the copy are written
 * elsewhere (ods-write.ts), as they need a chart object. Returns whether anything changed.
 */
export async function changeOdsDrawings(was: CopyDrawing[][], now: CopyDrawing[][], ctx: OdsDrawingContext): Promise<boolean> {
	const { doc, zip } = ctx, root = doc.documentElement;
	let changed = false;
	const gone: string[] = [];
	const set = (el: Element, ns: string, local: string, value: string) => el.setAttributeNS(ns, attrName(root, ns, local), value);
	const make = (ns: string, local: string) => doc.createElementNS(ns, attrName(root, ns, local));
	for (const [i, after] of now.entries()) {
		const before = was[i] ?? [];
		if (JSON.stringify(before) === JSON.stringify(after)) continue;
		declareDrawing(doc);
		const frameOf = (d: CopyDrawing): Element => {
			const f = ctx.frames[i]?.[ctx.links[i]?.[before.indexOf(d)]?.frame ?? -1];
			if (!f) throw new OdsDrawingError("The file changed while it was being saved. Try again.");
			return f;
		};
		const kept = new Map<string, CopyDrawing>(before.map((d) => [d.key, d]));
		const order: Element[] = [];
		const frames = new Map(before.map((d) => [d.key, frameOf(d)]));
		const depths = Array.from(ctx.tables[i]!.getElementsByTagNameNS(DRAW, "*")).map((e) => Number(e.getAttributeNS(DRAW, "z-index")) || 0);
		let top = Math.max(-1, ...depths);
		for (const d of after) {
			const old = kept.get(d.key);
			if (old) {
				const frame = frames.get(d.key)!;
				order.push(frame);
				if (place(frame, old, d)) changed = true;
				kept.delete(d.key);
			} else if (d.kind === "picture") {
				const frame = await picture(d);
				set(frame, DRAW, "z-index", String(++top));
				order.push(frame);
				changed = true;
			} else if (d.kind === "other") throw new OdsDrawingError("Ingot can't save shapes in an .ods file. Convert it to .xlsx (in the file's menu) for that.");
		}
		for (const d of kept.values()) {
			const frame = frames.get(d.key)!;
			for (const el of [frame, ...Array.from(frame.getElementsByTagNameNS("*", "*"))]) {
				const href = el.getAttributeNS(XLINK, "href");
				if (href && !/^[a-z][a-z0-9+.-]*:|^#/i.test(href)) gone.push(href.replace(/^\.\//, "").replace(/\/$/, ""));
			}
			const parent = frame.parentNode as Element;
			parent.removeChild(frame);
			if (parent.localName === "shapes" && !elements(parent).length) parent.parentNode!.removeChild(parent);
			changed = true;
		}
		// Which is in front: the depths they had, shared out in the new order.
		const drawn = order.map((f) => Number(f.getAttributeNS(DRAW, "z-index")) || 0);
		if (drawn.some((n, k) => k > 0 && n <= drawn[k - 1]!) && before.filter((d) => after.some((a) => a.key === d.key)).map((d) => d.key).join() !== after.filter((d) => before.some((b) => b.key === d.key)).map((d) => d.key).join()) {
			const sorted = [...drawn].sort((a, b) => a - b);
			for (let k = 1; k < sorted.length; k++) if (sorted[k]! <= sorted[k - 1]!) sorted[k] = sorted[k - 1]! + 1;
			order.forEach((f, k) => set(f, DRAW, "z-index", String(sorted[k]!)));
			changed = true;
		}

		/** Gives a frame its new place and size, leaving what didn't change as LibreOffice wrote it. */
		function place(frame: Element, a: CopyDrawing, b: CopyDrawing): boolean {
			const near = (m: number, n: number) => Math.abs(m - n) < 0.01;
			const sized = !near(a.width, b.width) || !near(a.height, b.height);
			const moved = a.col !== b.col || a.row !== b.row || !near(a.x, b.x) || !near(a.y, b.y);
			if (!sized && !moved) return false;
			if (/matrix|skew|scale/i.test(frame.getAttributeNS(DRAW, "transform") ?? "")) throw new OdsDrawingError("Ingot can't move or resize a slanted picture in an .ods file. Do that in LibreOffice.");
			if (sized) {
				set(frame, SVG, "width", inches(b.width));
				set(frame, SVG, "height", inches(b.height));
				// A size of its own, not a share of the page or of the other side.
				for (const n of ["rel-width", "rel-height"]) frame.removeAttributeNS(STYLE, n);
			}
			const shapes = (frame.parentNode as Element).localName === "shapes";
			if (moved || b.turn.rot || frame.hasAttributeNS(DRAW, "transform")) put(frame, b, shapes);
			if (moved && !shapes) ctx.anchor(i, b.row, b.col, frame);
			ends(frame, b);
			return true;
		}

		/** Writes where a frame is: beside its cell's corner, or the sheet's for one anchored to the sheet. */
		function put(frame: Element, d: CopyDrawing, absolute: boolean): void {
			let { x, y } = d;
			if (absolute) {
				for (let c = 1; c < d.col; c++) x += ctx.grids[i]!.col(c);
				for (let r = 1; r < d.row; r++) y += ctx.grids[i]!.row(r);
			}
			if (d.turn.rot) {
				set(frame, DRAW, "transform", turnTransform(d.turn.rot, x, y, d.width, d.height));
				frame.removeAttributeNS(SVG, "x");
				frame.removeAttributeNS(SVG, "y");
			} else {
				frame.removeAttributeNS(DRAW, "transform");
				set(frame, SVG, "x", inches(x));
				set(frame, SVG, "y", inches(y));
			}
		}

		/** Where a frame that's resized with its cells ends, when it says so. */
		function ends(frame: Element, d: CopyDrawing): void {
			if (!frame.hasAttributeNS(TABLE, "end-cell-address")) return;
			if (d.turn.rot) {
				for (const n of ["end-cell-address", "end-x", "end-y"]) frame.removeAttributeNS(TABLE, n);
				return;
			}
			const grid = ctx.grids[i]!;
			let { col, row } = d, x = d.x + d.width, y = d.y + d.height;
			while (col < 16384 && x >= grid.col(col)) x -= grid.col(col++);
			while (row < 1048576 && y >= grid.row(row)) y -= grid.row(row++);
			set(frame, TABLE, "end-cell-address", `${odfSheet(ctx.names[i]!)}.${indexToCol(col)}${row}`);
			set(frame, TABLE, "end-x", inches(x));
			set(frame, TABLE, "end-y", inches(y));
		}

		/** A new picture: its file, a frame for it and the frame's style, as LibreOffice writes one. */
		async function picture(given: CopyDrawing): Promise<Element> {
			// LibreOffice has no picture mirrored top to bottom: it's the other way round, turned half round.
			const { rot, flipH, flipV } = given.turn;
			const d: CopyDrawing = flipV ? { ...given, turn: { rot: (rot + 180) % 360, flipH: !flipH, flipV: false } } : given;
			const entry = Object.keys(ctx.edited.files).find((n) => n.replace(/^\//, "").toLowerCase() === d.part.toLowerCase());
			const data = entry ? await ctx.edited.file(entry)!.async("uint8array") : null;
			const ext = /\.(\w+)$/.exec(d.part)?.[1]?.toLowerCase() ?? "";
			const kind = ({ png: "png", jpg: "jpeg", jpeg: "jpeg", gif: "gif" } as Record<string, string>)[ext];
			if (!data || !kind) throw new OdsDrawingError("Ingot can put .png, .jpg and .gif pictures in an .ods file.");
			const frame = make(DRAW, "frame"), image = make(DRAW, "image");
			const names = new Set(Array.from(doc.getElementsByTagNameNS(DRAW, "frame")).map((f) => f.getAttributeNS(DRAW, "name")));
			let name = d.name || "Picture 1";
			for (let n = 1; names.has(name); n++) name = `Picture ${n}`;
			set(frame, DRAW, "name", name);
			set(frame, DRAW, "style-name", pictureStyle(doc, d.turn));
			set(frame, SVG, "width", inches(d.width));
			set(frame, SVG, "height", inches(d.height));
			put(frame, d, false);
			if (ctx.flat) {
				const bin = make(OFFICE, "binary-data");
				let text = "";
				for (let k = 0; k < data.length; k += 0x8000) text += String.fromCharCode(...data.subarray(k, k + 0x8000));
				bin.appendChild(doc.createTextNode(btoa(text)));
				image.appendChild(bin);
			} else {
				let n = 1;
				while (["png", "jpg", "gif"].some((e) => zip.file(`Pictures/ingot${n}.${e}`))) n++;
				const path = `Pictures/ingot${n}.${kind === "jpeg" ? "jpg" : kind}`;
				zip.file(path, data);
				await listFiles(zip, [[path, `image/${kind}`]], ctx.parseXml, ctx.serialize);
				for (const [k, v] of [["href", path], ["type", "simple"], ["show", "embed"], ["actuate", "onLoad"]] as const) set(image, XLINK, k, v);
			}
			set(image, DRAW, "mime-type", `image/${kind}`);
			frame.appendChild(image);
			if (d.desc) {
				const desc = make(SVG, "desc");
				desc.appendChild(doc.createTextNode(d.desc));
				frame.appendChild(desc);
			}
			ctx.anchor(i, d.row, d.col, frame);
			return frame;
		}
	}
	if (gone.length) await dropFiles(ctx, gone);
	return changed;
}

/** The name of an automatic style for a picture: no line, no fill, mirrored as asked. */
function pictureStyle(doc: Document, turn: FrameTurn): string {
	const root = doc.documentElement;
	const make = (local: string) => doc.createElementNS(STYLE, attrName(root, STYLE, local));
	const mirror = turn.flipH ? "horizontal" : "none";
	const styles = Array.from(doc.getElementsByTagNameNS(STYLE, "style"));
	const known = styles.find((s) => /^ingot-gr\d+$/.test(s.getAttributeNS(STYLE, "name") ?? "") && kid(s, "graphic-properties")?.getAttributeNS(STYLE, "mirror") === mirror);
	if (known) return known.getAttributeNS(STYLE, "name")!;
	const taken = new Set(styles.map((s) => s.getAttributeNS(STYLE, "name")));
	let n = 1;
	while (taken.has(`ingot-gr${n}`)) n++;
	const style = make("style"), props = make("graphic-properties");
	style.setAttributeNS(STYLE, attrName(root, STYLE, "name"), `ingot-gr${n}`);
	style.setAttributeNS(STYLE, attrName(root, STYLE, "family"), "graphic");
	props.setAttributeNS(DRAW, attrName(root, DRAW, "stroke"), "none");
	props.setAttributeNS(DRAW, attrName(root, DRAW, "fill"), "none");
	props.setAttributeNS(STYLE, attrName(root, STYLE, "mirror"), mirror);
	style.appendChild(props);
	doc.getElementsByTagNameNS(OFFICE, "automatic-styles")[0]!.appendChild(style);
	return `ingot-gr${n}`;
}

/** Adds files to the list the package keeps of what's in it. */
export async function listFiles(zip: JSZip, files: [string, string][], parseXml: ParseXml, serialize: (doc: Document) => string): Promise<void> {
	const xml = await zip.file("META-INF/manifest.xml")?.async("string");
	if (!xml) return;
	const doc = parseXml(xml.replace(/^\uFEFF/, "")), root = doc.documentElement;
	for (const [path, type] of files) {
		const e = doc.createElementNS(MANIFEST, attrName(root, MANIFEST, "file-entry"));
		e.setAttributeNS(MANIFEST, attrName(root, MANIFEST, "full-path"), path);
		if (path.endsWith("/")) e.setAttributeNS(MANIFEST, attrName(root, MANIFEST, "version"), "1.3");
		e.setAttributeNS(MANIFEST, attrName(root, MANIFEST, "media-type"), type);
		root.appendChild(e);
	}
	zip.file("META-INF/manifest.xml", serialize(doc));
}

/** Takes the files of deleted pictures and charts out of the package, unless something else in it still shows them. */
async function dropFiles(ctx: OdsDrawingContext, hrefs: string[]): Promise<void> {
	const { zip, doc, parseXml, serialize } = ctx;
	const used = new Set<string>();
	const styles = await zip.file("styles.xml")?.async("string");
	for (const d of [doc, ...styles ? [parseXml(styles.replace(/^\uFEFF/, ""))] : []]) {
		for (const el of Array.from(d.getElementsByTagNameNS("*", "*"))) {
			const href = el.getAttributeNS(XLINK, "href");
			if (href) used.add(href.replace(/^\.\//, "").replace(/\/$/, ""));
		}
	}
	const drop = [...new Set(hrefs)].filter((h) => !used.has(h));
	const mine = (path: string) => drop.some((h) => path === h || path.startsWith(`${h}/`));
	const files = Object.keys(zip.files).filter(mine);
	if (!files.length) return;
	for (const f of files) zip.remove(f);
	const xml = await zip.file("META-INF/manifest.xml")?.async("string");
	if (!xml) return;
	const m = parseXml(xml.replace(/^\uFEFF/, ""));
	for (const e of Array.from(m.getElementsByTagNameNS(MANIFEST, "file-entry"))) if (mine((e.getAttributeNS(MANIFEST, "full-path") ?? ""))) e.parentNode!.removeChild(e);
	zip.file("META-INF/manifest.xml", serialize(m));
}
