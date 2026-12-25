// A slicer's settings: the caption, columns, style and button height Excel has on its Slicer tab, kept with its look in
// xl/slicers. Only those changed are written. slicers.ts draws it by them.
import { SlicerError, partsIn } from "./slicer-insert";
import { usualSlicerStyle } from "./slicers";
import { transitionally } from "./strict";
import { openPackage, save } from "./styles";
import type { Pkg } from "./styles";
import { escapeText, unescapeText } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

const EMU_PER_PT = 12700, USUAL_HEIGHT = 241300;
export const MAX_COLUMNS = 100;
/** A button's height in points: from what still holds its text, to Excel's tallest row. */
export const BUTTON_HEIGHT = { min: 11, max: 409 };

export interface SlicerLook {
	caption: string;
	columns: number;
	/** A button's height in points. */
	height: number;
	/** The name of one of Excel's styles, or of the workbook's own. */
	style: string;
}

/** The slicer named `name` (no two in a workbook share one) and its part. */
async function find(pkg: Pkg, name: string, parseXml: ParseXml): Promise<{ part: string; doc: Document; el: Element }> {
	for (const part of partsIn(pkg, /^xl\/slicers\/[^/]+\.xml$/i)) {
		const doc = parseXml((await pkg.zip.file(part)!.async("string")).replace(/^\uFEFF/, ""));
		const el = Array.from(doc.getElementsByTagNameNS("*", "slicer")).find((s) => s.getAttribute("name") === name);
		if (el) return { part, doc, el };
	}
	throw new SlicerError("Ingot couldn't find this slicer in the file.");
}

export async function slicerLook(data: Uint8Array, name: string, parseXml: ParseXml): Promise<SlicerLook> {
	const pkg = await openPackage(data, parseXml), { el } = await find(pkg, name, parseXml);
	return {
		caption: unescapeText(el.getAttribute("caption") ?? name),
		columns: Math.max(1, Number(el.getAttribute("columnCount") ?? 1) || 1),
		height: Math.round(((Number(el.getAttribute("rowHeight")) || USUAL_HEIGHT) / EMU_PER_PT) * 100) / 100,
		style: el.getAttribute("style") || usualSlicerStyle(await pkg.read("xl/styles.xml")),
	};
}

/** Changes a slicer's settings; those not in `change` stay as they are. */
export async function editSlicer(data: Uint8Array, name: string, change: Partial<SlicerLook>, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const { caption, columns, height, style } = change;
	if (caption !== undefined && !caption.trim()) throw new SlicerError("Give the slicer a caption.");
	if (columns !== undefined && !(Number.isInteger(columns) && columns >= 1 && columns <= MAX_COLUMNS)) throw new SlicerError(`Columns go from 1 to ${MAX_COLUMNS}.`);
	if (height !== undefined && !(height >= BUTTON_HEIGHT.min && height <= BUTTON_HEIGHT.max)) throw new SlicerError(`A button's height goes from ${BUTTON_HEIGHT.min} to ${BUTTON_HEIGHT.max} points.`);
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, (plain) => editSlicer(plain, name, change, parseXml, serialize));
	const { part, doc, el } = await find(pkg, name, parseXml);
	if (caption !== undefined) el.setAttribute("caption", escapeText(caption.replace(/\s+/g, " ").trim()));
	if (columns !== undefined) el.setAttribute("columnCount", String(columns));
	if (height !== undefined) el.setAttribute("rowHeight", String(Math.round(height * EMU_PER_PT)));
	if (style) el.setAttribute("style", style);
	pkg.zip.file(part, serialize(doc));
	return save(pkg.zip);
}
