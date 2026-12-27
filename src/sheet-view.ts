// How a sheet's view is set in the file (its first <sheetView>): the zoom it was saved at, and View › Headings.
import { openPackage, save } from "./styles";
import { newElement } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

/** The zooms Excel takes, in percent. */
const MIN_ZOOM = 10, MAX_ZOOM = 400;
/** What a phone keeps a saved zoom within: smaller can't be read or tapped, and larger leaves room for a column or two. */
const PHONE_MIN = 75, PHONE_MAX = 125;

/** The zooms offered in the cell menu's Zoom, in percent. */
export const ZOOMS = [50, 75, 90, 100, 125, 150, 200];

/** The zoom a sheet was saved at, in percent, and whether its row and column headings are off; each only when it's set. */
export function savedView(xml: string): { zoom?: number; headingsOff?: true } {
	const end = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	const view = /<(?:\w+:)?sheetView\b([^>]*)>/.exec(end < 0 ? xml : xml.slice(0, end))?.[1] ?? "";
	const attr = (n: string) => new RegExp(`\\s${n}\\s*=\\s*["']([^"']*)["']`).exec(view)?.[1];
	// Saved in Page Layout or Page Break Preview, zoomScale is that view's own: the grid's is zoomScaleNormal (0: not set).
	const normal = (attr("view") ?? "normal") === "normal";
	const zoom = Math.round(Number(attr(normal ? "zoomScale" : "zoomScaleNormal") ?? 100));
	const off = ["0", "false"].includes(attr("showRowColHeaders") ?? "1");
	return { ...(zoom >= MIN_ZOOM && zoom <= MAX_ZOOM && zoom !== 100 ? { zoom } : {}), ...(off ? { headingsOff: true as const } : {}) };
}

/** How large a sheet saved at `percent` is first shown (1: its usual size). */
export const openingZoom = (percent: number | undefined, phone: boolean): number => (phone ? Math.min(PHONE_MAX, Math.max(PHONE_MIN, percent ?? 100)) : percent ?? 100) / 100;

/** A size in pixels at a zoom, in whole pixels: Safari lays tables out in those, and rows placed by any others would drift apart from them. */
export const zoomed = (px: number, zoom: number): number => (zoom === 1 || px <= 0 ? px : Math.max(1, Math.round(px * zoom)));

/** View › Headings: whether the sheet shows its row and column headings. */
export function setHeadings(data: ArrayBuffer | Uint8Array, sheetName: string, show: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return changeView(data, sheetName, (view) => {
		if (show) view.removeAttribute("showRowColHeaders");
		else view.setAttribute("showRowColHeaders", "0");
	}, parseXml, serialize);
}

/** View › Zoom: the zoom the sheet is saved at, in percent. */
export function setZoom(data: ArrayBuffer | Uint8Array, sheetName: string, percent: number, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return changeView(data, sheetName, (view) => {
		// Page Layout and Page Break Preview keep a zoom of their own there.
		if ((view.getAttribute("view") || "normal") === "normal") view.setAttribute("zoomScale", String(percent));
		view.setAttribute("zoomScaleNormal", String(percent));
	}, parseXml, serialize);
}

/** Changes a sheet's first <sheetView>, made when it has none. */
async function changeView(data: ArrayBuffer | Uint8Array, sheetName: string, change: (view: Element) => void, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const part = await pkg.sheetPath(sheetName);
	const doc = parseXml((await pkg.read(part))!), ws = doc.documentElement;
	const kids = (el: Element) => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
	let views = kids(ws).find((e) => e.localName === "sheetViews");
	if (!views) ws.insertBefore(views = newElement(doc, "sheetViews"), kids(ws).find((e) => e.localName !== "sheetPr" && e.localName !== "dimension") ?? null);
	let view = kids(views).find((e) => e.localName === "sheetView");
	if (!view) {
		views.insertBefore(view = newElement(doc, "sheetView"), views.firstChild);
		view.setAttribute("workbookViewId", "0");
	}
	change(view);
	pkg.zip.file(part, serialize(doc));
	return save(pkg.zip);
}
