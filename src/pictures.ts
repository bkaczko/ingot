// Pictures and shapes placed over a sheet's cells (Insert › Pictures, Insert › Shapes, text boxes), read from each
// sheet's drawing: where each sits and its image; a shape, or a group, is drawn as an SVG image. Charts in the same
// drawing are read by the chart converter, and slicers by slicers.ts; pictures Excel keeps in a cell, and formats a
// browser can't show (EMF, WMF, TIFF), are left out.
import JSZip from "jszip";
import { relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import { ptToPx, sheetColumns, themeColors } from "./styles";
import { lineBleed, shapeSvg } from "./shapes";
import { readSlicer, readTimeline, slicerLayout, slicerSvg, timelineView } from "./slicers";
import type { TimelineData } from "./slicers";
import type { Workbook } from "./xlsx";

export interface Turn { rot: number; flipH: boolean; flipV: boolean; width: number; height: number }

export interface Picture {
	sheet: string;
	/** Its top-left corner: a cell (from 1) and how far into it, in pixels. */
	from: { col: number; row: number; x: number; y: number };
	width: number;
	height: number;
	mime: string;
	data: Uint8Array;
	/** How it's turned (degrees clockwise) and mirrored in that box, and its own size before it's turned. */
	turn?: Turn;
	/** A line or arrow, which can be flat: how far past its box, in pixels, its image goes on every side, to have room for
	 *  its thickness and arrowheads. */
	bleed?: number;
	name?: string;
	/** Where it is in the file: its drawing part, and which of that drawing's anchors (by place among its children). */
	drawing?: string;
	index?: number;
	/** The ids and names of what that anchor draws, to find it again if the anchors moved since. */
	key?: string;
	/** A shape, text box, line or group, whose text and colours can be changed. */
	shape?: true;
	/** A slicer: what it filters (a table's column, or the pivot tables of a slicer cache), and where each of its buttons
	 *  is in the picture (`item` is a pivot slicer's item in its pivot cache). A slicer's own name is `name`;
	 *  a timeline's `strip` is what it's drawn from, to draw another part of it. */
	slicer?: { name?: string; table?: string; sheet?: string; col?: number; pivot?: string; timeline?: string; strip?: { data: TimelineData; accent?: string };
		/** All of a slicer's values, those with no room for a button too. */
		items?: { text: string; picked: boolean; item?: number }[];
		buttons: { text: string; picked: boolean; x: number; y: number; w: number; h: number; item?: number; start?: string; end?: string }[] };
}

const MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" };

/** Images past this many bytes in all aren't read, so a huge workbook stays quick to open. */
const MAX_BYTES = 40_000_000;

const EMU_PER_PX = 9525;

/** A sheet's column widths and row heights in pixels, by number from 1, as the file sets them. */
export interface Grid { col: (c: number) => number; row: (r: number) => number }

/** Where a sheet's columns and rows end, from its XML: drawings are placed by these. */
export function sheetGrid(xml: string): Grid {
	const sx = xml.replace(/<(?:\w+:)?sheetData[\s>][\s\S]*?<\/(?:\w+:)?sheetData>/, (m) => m.replace(/<(?:\w+:)?c\b[\s\S]*?(?:\/>|<\/(?:\w+:)?c>)/g, ""));
	const cols = sheetColumns(sx);
	const defW = cols.defaultWidth ?? 64;
	const pr = /<(?:\w+:)?sheetFormatPr\b([^>]*)>/.exec(sx)?.[1] ?? "";
	const defH = ptToPx(Number(/\bdefaultRowHeight\s*=\s*"([\d.]+)"/.exec(pr)?.[1] ?? 15));
	const heights = new Map<number, number>();
	for (const m of sx.matchAll(/<(?:\w+:)?row\b([^>]*)>/g)) {
		const r = Number(/\br\s*=\s*"(\d+)"/.exec(m[1]!)?.[1]);
		const ht = /\bht\s*=\s*"([\d.]+)"/.exec(m[1]!)?.[1];
		if (r) heights.set(r, /\bhidden\s*=\s*"(1|true)"/.test(m[1]!) ? 0 : ht ? ptToPx(Number(ht)) : defH);
	}
	return {
		col: (c) => (cols.hidden.has(c) ? 0 : cols.widths.get(c) ?? defW),
		row: (r) => heights.get(r) ?? defH,
	};
}

const kids = (el: Element, name: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));

/** Whether a turn is nearer upright than lying down: then the box of what's turned is as wide as it is tall. */
export const isQuarter = (rot: number): boolean => { const d = ((rot % 180) + 180) % 180; return d >= 45 && d < 135; };

/** How an xfrm turns and mirrors what it places, or null when it doesn't. */
export function turnOf(xfrm: Element | null | undefined): { rot: number; flipH: boolean; flipV: boolean } | null {
	const on = (a: string) => ["1", "true"].includes(xfrm?.getAttribute(a) ?? "");
	const rot = Number(xfrm?.getAttribute("rot") ?? 0) / 60000 || 0;
	return rot || on("flipH") || on("flipV") ? { rot, flipH: on("flipH"), flipV: on("flipV") } : null;
}

/** What a drawing's anchor (or mc:AlternateContent) draws, by its shapes' ids and names: it stays as other anchors move. */
export const drawingKey = (top: Element): string => all(top, "cNvPr").map((c) => `${c.getAttribute("id") ?? ""}:${c.getAttribute("name") ?? ""}`).join("|");

/** A theme's colours by their names in a drawing. */
export function themeMap(doc: Document | null): Record<string, string> {
	const colors = themeColors(doc);
	return Object.fromEntries(["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"].map((n, i) => [n, colors[i]!]));
}

async function rels(zip: JSZip, part: string, parseXml: ParseXml): Promise<Map<string, { type: string; target: string; external: boolean }>> {
	const out = new Map<string, { type: string; target: string; external: boolean }>();
	const xml = await zip.file(relsPath(part))?.async("string");
	if (!xml) return out;
	for (const r of all(parseXml(xml), "Relationship")) {
		const external = r.getAttribute("TargetMode") === "External";
		const target = r.getAttribute("Target") ?? "";
		out.set(r.getAttribute("Id") ?? "", { type: r.getAttribute("Type") ?? "", target: external ? target : resolveTarget(part, target), external });
	}
	return out;
}

/** The pictures on each sheet of an .xlsx or .xlsm file. */
export async function readPictures(data: Uint8Array, parseXml: ParseXml, workbook?: Workbook): Promise<Picture[]> {
	const zip = await JSZip.loadAsync(data);
	const out: Picture[] = [];
	const root = await zip.file("_rels/.rels")?.async("string");
	const main = root ? all(parseXml(root), "Relationship").find((r) => (r.getAttribute("Type") ?? "").endsWith("/officeDocument"))?.getAttribute("Target") : null;
	const wbPart = main ? resolveTarget("", main) : "xl/workbook.xml";
	const wbXml = await zip.file(wbPart)?.async("string");
	if (!wbXml) return out;
	const wbRels = await rels(zip, wbPart, parseXml);
	let bytes = 0;
	let theme: Record<string, string> | null = null;
	const themeOf = async () => {
		if (theme) return theme;
		const part = [...wbRels.values()].find((r) => r.type.endsWith("/theme"))?.target;
		const xml = part ? await zip.file(part)?.async("string") : undefined;
		const names = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
		const colors = themeColors(xml ? parseXml(xml) : null);
		theme = Object.fromEntries(names.map((n, i) => [n, colors[i]!]));
		return theme;
	};
	for (const s of all(parseXml(wbXml), "sheet")) {
		const sheetName = s.getAttribute("name") ?? "";
		const id = s.getAttribute("r:id") ?? s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? "";
		const part = wbRels.get(id)?.target;
		if (!part || !zip.file(part)) continue;
		// Where columns and rows end, for a shape the file sizes only by the cells its corners are in.
		let grid: Grid | null = null;
		const gridOf = async () => (grid ??= sheetGrid(await zip.file(part)!.async("string")));
		for (const d of (await rels(zip, part, parseXml)).values()) {
			if (!d.type.endsWith("/drawing") || d.external) continue;
			const xml = await zip.file(d.target)?.async("string");
			if (!xml || !/<(?:\w+:)?(?:pic|sp|cxnSp|slicer|timeslicer)\b/.test(xml)) continue;
			const drawingRels = await rels(zip, d.target, parseXml);
			const doc = parseXml(xml);
			const image = async (pic: Element): Promise<{ mime: string; data: Uint8Array } | null> => {
				const embed = all(pic, "blip")[0];
				const rid = embed?.getAttribute("r:embed") ?? embed?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
				const img = rid ? drawingRels.get(rid) : undefined;
				if (!img || img.external) return null;
				const mime = MIME[/\.(\w+)$/.exec(img.target)?.[1]?.toLowerCase() ?? ""];
				const file = zip.file(img.target);
				if (!mime || !file) return null;
				const bin = await file.async("uint8array");
				bytes += bin.length;
				return bytes > MAX_BYTES ? null : { mime, data: bin };
			};
			const sizeOf = (el: Element, anchor: Element) => {
				const xfrm = all(el, "xfrm")[0];
				const ext = (xfrm && kids(xfrm, "ext")[0]) ?? kids(anchor, "ext")[0];
				return { w: Math.round(Number(ext?.getAttribute("cx") ?? 0) / EMU_PER_PX), h: Math.round(Number(ext?.getAttribute("cy") ?? 0) / EMU_PER_PX) };
			};
			// An anchor in an mc:Fallback is the stand-in for the one in its Choice.
			const inFallback = (el: Element) => { for (let p = el.parentNode as Element | null; p && p.nodeType === 1; p = p.parentNode as Element | null) if (p.localName === "Fallback") return true; return false; };
			for (const anchor of [...all(doc, "twoCellAnchor"), ...all(doc, "oneCellAnchor"), ...all(doc, "absoluteAnchor")].filter((a) => !inFallback(a))) {
				const corner = (el: Element | undefined) => {
					const num = (n: string) => Number(kids(el!, n)[0]?.textContent ?? 0);
					return el ? { col: num("col") + 1, row: num("row") + 1, x: Math.round(num("colOff") / EMU_PER_PX), y: Math.round(num("rowOff") / EMU_PER_PX) } : undefined;
				};
				// An absolute anchor gives a position in the sheet, not a cell: placed at the top left.
				const from = corner(kids(anchor, "from")[0]) ?? { col: 1, row: 1, x: 0, y: 0 };
				let top: Element = anchor;
				while (top.parentNode && top.parentNode !== doc.documentElement && top.parentNode.nodeType === 1) top = top.parentNode as Element;
				const at = { drawing: d.target, index: Array.from(doc.documentElement.childNodes).filter((n) => n.nodeType === 1).indexOf(top), key: drawingKey(top) };
				for (const el of drawn(anchor)) {
					const label = all(el, "cNvPr")[0];
					// Hidden: a form control's stand-in, or a shape hidden in Excel's Selection pane.
					if (label?.getAttribute("hidden") === "1" || label?.getAttribute("hidden") === "true") continue;
					const ext = sizeOf(el, anchor);
					let { w, h } = ext;
					const to = corner(kids(anchor, "to")[0]);
					// A shape's box is the cells its anchor spans (a picture keeps its own size).
					if (to && (el.localName !== "pic" || w <= 0 || h <= 0)) {
						const g = await gridOf();
						const span = (a: number, b: number, size: (n: number) => number) => { let n = 0; for (let i = a; i < b; i++) n += size(i); return n; };
						w = span(from.col, to.col, g.col) - from.x + to.x;
						h = span(from.row, to.row, g.row) - from.y + to.y;
					}
					// A line can run straight across or down.
					const bleed = lineBleed(el);
					if (bleed === null ? w <= 0 || h <= 0 : w < 0 || h < 0 || w + h <= 0) continue;
					const name = label?.getAttribute("descr") || label?.getAttribute("name") || undefined;
					if (el.localName === "pic") {
						const img = await image(el);
						if (!img) { if (bytes > MAX_BYTES) return out; continue; }
						const turn = turnOf(all(el, "xfrm")[0]);
						// Its own size is before it's turned; its box, on the sheet, is after, to the nearest quarter, as in Excel.
						const own = ext.w > 0 && ext.h > 0, quarter = !!turn && isQuarter(turn.rot);
						if (quarter && own) [w, h] = [h, w];
						out.push({ sheet: sheetName, from, width: w, height: h, ...img, ...(turn ? { turn: { ...turn, width: quarter ? h : w, height: quarter ? w : h } } : {}), ...(name ? { name } : {}), ...at });
						continue;
					}
					if (el.localName === "graphicFrame" && all(el, "timeslicer").length) {
						const name = all(el, "timeslicer")[0]!.getAttribute("name");
						const timeline = name ? await readTimeline(zip, name, parseXml).catch(() => null) : null;
						if (!timeline) continue;
						const accent = (await themeOf()).accent1, { svg, buttons } = timelineView(timeline, w, h, accent);
						out.push({ sheet: sheetName, from, width: w, height: h, mime: "image/svg+xml", data: new TextEncoder().encode(svg), name: timeline.caption, ...at,
							...(timeline.cache ? { slicer: { timeline: timeline.cache, strip: { data: timeline, accent }, buttons } } : {}) });
						continue;
					}
					if (el.localName === "graphicFrame") {
						const name = all(el, "slicer")[0]?.getAttribute("name");
						const slicer = name ? await readSlicer(zip, name, parseXml, workbook).catch(() => null) : null;
						if (!slicer) continue;
						const svg = slicerSvg(slicer, w, h, await themeOf());
						const buttons = slicerLayout(slicer, w, h).map((b) => ({ text: b.item.text, picked: b.item.picked, x: b.x, y: b.y, w: b.w, h: b.h, ...(b.item.x !== undefined ? { item: b.item.x } : {}) }));
						const items = slicer.items.map((i) => ({ text: i.text, picked: i.picked, ...(i.x !== undefined ? { item: i.x } : {}) }));
						out.push({ sheet: sheetName, from, width: w, height: h, mime: "image/svg+xml", data: new TextEncoder().encode(svg), name: slicer.caption, ...at,
							...(slicer.table ? { slicer: { name: name!, table: slicer.table.name, sheet: slicer.table.sheet, col: slicer.table.col, buttons, items } } : slicer.pivot ? { slicer: { name: name!, pivot: slicer.pivot, buttons, items } } : {}) });
						continue;
					}
					// A shape, line or group, drawn as SVG.
					const svg = el.localName === "grpSp" ? await groupSvg(el, w, h, await themeOf(), image) : shapeSvg(el, w, h, { theme: await themeOf(), inner: ext, ...(bleed !== null ? { bleed } : {}) });
					if (!svg) continue;
					out.push({ sheet: sheetName, from, width: w, height: h, mime: "image/svg+xml", data: new TextEncoder().encode(svg), ...(name ? { name } : {}), ...(bleed !== null ? { bleed } : {}), shape: true, ...at });
				}
			}
		}
	}
	return out;
}

const BASE64 = (data: Uint8Array) => {
	let bin = "";
	for (let i = 0; i < data.length; i += 0x8000) bin += String.fromCharCode(...data.subarray(i, i + 0x8000));
	return btoa(bin);
};

/**
 * What an anchor draws: a picture, shape, line or group. Newer drawing features come in mc:AlternateContent, whose
 * first choice is used when it holds a shape; one holding a slicer, timeline or newer chart is drawn elsewhere, so its
 * stand-in box ("This shape represents a slicer…") isn't.
 */
function drawn(parent: Element): Element[] {
	const out: Element[] = [];
	for (const el of Array.from(parent.childNodes).filter((n): n is Element => n.nodeType === 1)) {
		if (["pic", "sp", "cxnSp", "grpSp"].includes(el.localName)) out.push(el);
		// A slicer; a chart's frame is drawn by the chart converter.
		else if (el.localName === "graphicFrame" && (all(el, "slicer").length || all(el, "timeslicer").length)) out.push(el);
		else if (el.localName === "AlternateContent") {
			const choice = kids(el, "Choice")[0];
			if (choice) out.push(...drawn(choice));
		}
	}
	return out;
}

/** A group: its shapes and pictures as one SVG, each where the group's own coordinates put it, scaled to w by h. */
async function groupSvg(group: Element, w: number, h: number, theme: Record<string, string>, image: (pic: Element) => Promise<{ mime: string; data: Uint8Array } | null>): Promise<string | null> {
	const xfrm = all(kids(group, "grpSpPr")[0] ?? group, "xfrm")[0];
	const num = (el: Element | undefined, a: string) => Number(el?.getAttribute(a) ?? 0);
	const chOff = xfrm ? kids(xfrm, "chOff")[0] : undefined, chExt = xfrm ? kids(xfrm, "chExt")[0] : undefined;
	const ox = num(chOff, "x"), oy = num(chOff, "y");
	const sx = chExt && num(chExt, "cx") ? w / (num(chExt, "cx") / EMU_PER_PX) : 1, sy = chExt && num(chExt, "cy") ? h / (num(chExt, "cy") / EMU_PER_PX) : 1;
	const parts: string[] = [];
	for (const el of drawn(group)) {
		const own = el.localName === "grpSp" ? all(kids(el, "grpSpPr")[0] ?? el, "xfrm")[0] : all(kids(el, el.localName === "pic" ? "spPr" : "spPr")[0] ?? el, "xfrm")[0];
		const off = own ? kids(own, "off")[0] : undefined, ext = own ? kids(own, "ext")[0] : undefined;
		if (!off || !ext) continue;
		const x = ((num(off, "x") - ox) / EMU_PER_PX) * sx, y = ((num(off, "y") - oy) / EMU_PER_PX) * sy;
		const cw = (num(ext, "cx") / EMU_PER_PX) * sx, ch = (num(ext, "cy") / EMU_PER_PX) * sy;
		if (cw <= 0 && ch <= 0) continue;
		const r = (n: number) => Math.round(n * 100) / 100;
		if (el.localName === "pic") {
			const img = await image(el);
			const turn = turnOf(own), mx = r(x + cw / 2), my = r(y + ch / 2);
			const moved = turn ? ` transform="translate(${mx} ${my}) rotate(${turn.rot}) scale(${turn.flipH ? -1 : 1} ${turn.flipV ? -1 : 1}) translate(${-mx} ${-my})"` : "";
			if (img && img.mime !== "image/svg+xml") parts.push(`<image x="${r(x)}" y="${r(y)}" width="${r(cw)}" height="${r(ch)}"${moved} style="image-orientation:none" preserveAspectRatio="none" href="data:${img.mime};base64,${BASE64(img.data)}"/>`);
			continue;
		}
		const inner = el.localName === "grpSp" ? await groupSvg(el, Math.max(1, cw), Math.max(1, ch), theme, image) : shapeSvg(el, Math.max(1, cw), Math.max(1, ch), { theme });
		if (inner) parts.push(inner.replace(/^<svg /, `<svg x="${r(x)}" y="${r(y)}" `));
	}
	return parts.length ? `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" overflow="visible">${parts.join("")}</svg>` : null;
}
