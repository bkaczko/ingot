// Pictures placed over a sheet's cells (Insert › Pictures), read from each sheet's drawing: where each sits and its
// image. Charts in the same drawing are read by the chart converter; pictures Excel keeps in a cell, and formats a
// browser can't show (EMF, WMF, TIFF), are left out.
import JSZip from "jszip";
import { relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";

export interface Picture {
	sheet: string;
	/** Its top-left corner: a cell (from 1) and how far into it, in pixels. */
	from: { col: number; row: number; x: number; y: number };
	width: number;
	height: number;
	mime: string;
	data: Uint8Array;
	name?: string;
}

const MIME: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", svg: "image/svg+xml", webp: "image/webp" };

/** Images past this many bytes in all aren't read, so a huge workbook stays quick to open. */
const MAX_BYTES = 40_000_000;

const EMU_PER_PX = 9525;

const kids = (el: Element, name: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));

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
export async function readPictures(data: Uint8Array, parseXml: ParseXml): Promise<Picture[]> {
	const zip = await JSZip.loadAsync(data);
	const out: Picture[] = [];
	if (!Object.keys(zip.files).some((n) => /^xl\/media\//i.test(n))) return out;
	const root = await zip.file("_rels/.rels")?.async("string");
	const main = root ? all(parseXml(root), "Relationship").find((r) => (r.getAttribute("Type") ?? "").endsWith("/officeDocument"))?.getAttribute("Target") : null;
	const wbPart = main ? resolveTarget("", main) : "xl/workbook.xml";
	const wbXml = await zip.file(wbPart)?.async("string");
	if (!wbXml) return out;
	const wbRels = await rels(zip, wbPart, parseXml);
	let bytes = 0;
	for (const s of all(parseXml(wbXml), "sheet")) {
		const name = s.getAttribute("name") ?? "";
		const id = s.getAttribute("r:id") ?? s.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? "";
		const part = wbRels.get(id)?.target;
		if (!part || !zip.file(part)) continue;
		for (const d of (await rels(zip, part, parseXml)).values()) {
			if (!d.type.endsWith("/drawing") || d.external) continue;
			const xml = await zip.file(d.target)?.async("string");
			if (!xml || !/<(?:\w+:)?pic\b/.test(xml)) continue;
			const drawingRels = await rels(zip, d.target, parseXml);
			const doc = parseXml(xml);
			for (const anchor of [...all(doc, "twoCellAnchor"), ...all(doc, "oneCellAnchor"), ...all(doc, "absoluteAnchor")]) {
				// A picture of its own, or the pictures in a group.
				for (const pic of all(anchor, "pic")) {
					const embed = all(pic, "blip")[0];
					const rid = embed?.getAttribute("r:embed") ?? embed?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
					const img = rid ? drawingRels.get(rid) : undefined;
					if (!img || img.external) continue;
					const ext = /\.(\w+)$/.exec(img.target)?.[1]?.toLowerCase() ?? "";
					const mime = MIME[ext];
					const file = zip.file(img.target);
					if (!mime || !file) continue;
					const corner = (el: Element | undefined) => {
						const num = (n: string) => Number(kids(el!, n)[0]?.textContent ?? 0);
						return el ? { col: num("col") + 1, row: num("row") + 1, x: Math.round(num("colOff") / EMU_PER_PX), y: Math.round(num("rowOff") / EMU_PER_PX) } : undefined;
					};
					// The picture's own size; a group's pictures are placed at the group's corner.
					const xfrm = all(pic, "xfrm")[0];
					const size = (xfrm && kids(xfrm, "ext")[0]) ?? kids(anchor, "ext")[0];
					let from = corner(kids(anchor, "from")[0]);
					if (!from) {
						// An absolute anchor gives a position in the sheet, not a cell: placed at the top left.
						from = { col: 1, row: 1, x: 0, y: 0 };
					}
					const width = Math.round(Number(size?.getAttribute("cx") ?? 0) / EMU_PER_PX), height = Math.round(Number(size?.getAttribute("cy") ?? 0) / EMU_PER_PX);
					if (width <= 0 || height <= 0) continue;
					const bin = await file.async("uint8array");
					bytes += bin.length;
					if (bytes > MAX_BYTES) return out;
					const label = all(pic, "cNvPr")[0];
					out.push({ sheet: name, from, width, height, mime, data: bin, ...(label?.getAttribute("descr") || label?.getAttribute("name") ? { name: label.getAttribute("descr") || label.getAttribute("name")! } : {}) });
				}
			}
		}
	}
	return out;
}
