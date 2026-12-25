// Insert › Shapes and Text box: a rectangle, oval, line or arrow, or a box of text, at a cell, written in the sheet's
// drawing as Excel writes a new one. shapes.ts draws them; shape-edit.ts changes their text and colours; drawings.ts moves,
// resizes and deletes them.
import { freeShapeId, openDrawing, saveDrawing } from "./drawing-add";
import { DrawingError, EMU_PER_PX, cornerToPx, pxToCorner } from "./drawings";
import { sheetGrid } from "./pictures";
import { transitionally } from "./strict";
import { openPackage, save } from "./styles";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

export type ShapeKind = "textBox" | "rect" | "roundRect" | "ellipse" | "line" | "arrow";

/** The shapes offered, each with its name here and the one Excel gives a new one. */
export const SHAPES: { kind: ShapeKind; label: string; name: string }[] = [
	{ kind: "textBox", label: "Text box", name: "TextBox" },
	{ kind: "rect", label: "Rectangle", name: "Rectangle" },
	{ kind: "roundRect", label: "Rounded rectangle", name: "Rectangle: Rounded Corners" },
	{ kind: "ellipse", label: "Ellipse", name: "Oval" },
	{ kind: "line", label: "Line", name: "Straight Connector" },
	{ kind: "arrow", label: "Arrow", name: "Straight Arrow Connector" },
];
export const isLine = (kind: ShapeKind): boolean => kind === "line" || kind === "arrow";

export interface NewShape {
	kind: ShapeKind;
	text: string;
	/** Colours as "#rrggbb"; null for none. A line has only its outline's. */
	fill: string | null;
	outline: string | null;
}

/** The colours a new one starts with: Excel's for its usual theme. */
export const shapeColors = (kind: ShapeKind): { fill: string; outline: string } => (kind === "textBox" ? { fill: "#ffffff", outline: "#bcbcbc" } : { fill: "#4472c4", outline: isLine(kind) ? "#4472c4" : "#2f528f" });

/** Its size in pixels; a box grows down for more text. */
function sizeOf(s: NewShape): { w: number; h: number } {
	if (isLine(s.kind)) return { w: 192, h: 0 };
	const w = s.kind === "textBox" ? 240 : 192, room = (s.kind === "ellipse" ? w * 0.7 : w) - 20;
	const lines = s.text.split("\n").reduce((n, l) => n + Math.max(1, Math.ceil((l.length * 7) / room)), 0);
	return { w, h: Math.max(s.kind === "textBox" ? 48 : 96, Math.round((lines * 20) / (s.kind === "ellipse" ? 0.7 : 1)) + 16) };
}

/** Text as XML can hold it: with no control characters. */
// eslint-disable-next-line no-control-regex -- the characters XML can't hold
export const plainText = (s: string) => s.replace(/[\u0000-\u0008\u000b-\u001f\ufffe\uffff]/g, "");
const xmlText = (s: string) => plainText(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** Black or white, whichever reads better on a fill. */
function onFill(fill: string | null): string {
	if (!fill) return "000000";
	const [r, g, b] = [1, 3, 5].map((i) => parseInt(fill.slice(i, i + 2), 16)) as [number, number, number];
	return r * 0.299 + g * 0.587 + b * 0.114 > 150 ? "000000" : "FFFFFF";
}

/** The shape in its anchor: from one corner's cell to the other's, moving and resizing with the cells as Excel's do. */
function shapeXml(s: NewShape, id: number, corners: string, at: { x: number; y: number; w: number; h: number }): string {
	const E = (px: number) => Math.round(px * EMU_PER_PX);
	const color = (c: string | null) => (c ? `<a:solidFill><a:srgbClr val="${c.slice(1).toUpperCase()}"/></a:solidFill>` : "<a:noFill/>");
	const name = `${SHAPES.find((x) => x.kind === s.kind)!.name} ${id - 1}`, box = s.kind === "textBox";
	const xfrm = `<a:xfrm><a:off x="${E(at.x)}" y="${E(at.y)}"/><a:ext cx="${E(at.w)}" cy="${E(at.h)}"/></a:xfrm>`;
	const geom = (prst: string) => `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`;
	const ref = (n: string, idx: number, c: string) => `<a:${n} idx="${idx}"><a:schemeClr val="${c}"/></a:${n}>`;
	const none = (n: string) => `<a:${n} idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:${n}>`;
	const font = (c: string) => `<a:fontRef idx="minor"><a:schemeClr val="${c}"/></a:fontRef>`;
	let shape: string;
	if (isLine(s.kind)) {
		shape = `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr>${xfrm}${geom(s.kind === "arrow" ? "straightConnector1" : "line")}<a:ln w="19050">${color(s.outline)}${s.kind === "arrow" ? `<a:tailEnd type="triangle"/>` : ""}</a:ln></xdr:spPr><xdr:style>${ref("lnRef", 1, "accent1")}${ref("fillRef", 0, "accent1")}${ref("effectRef", 0, "accent1")}${font("tx1")}</xdr:style></xdr:cxnSp>`;
	} else {
		const run = `lang="en-US" sz="1100"`, ink = `<a:solidFill><a:srgbClr val="${onFill(s.fill)}"/></a:solidFill>`;
		const align = box ? "" : `<a:pPr algn="ctr"/>`;
		const text = s.text.replace(/\r\n?/g, "\n").replace(/\s+$/, "");
		const body = text.split("\n").map((l) => `<a:p>${align}${l ? `<a:r><a:rPr ${run}>${ink}</a:rPr><a:t>${xmlText(l)}</a:t></a:r>` : `<a:endParaRPr ${run}>${ink}</a:endParaRPr>`}</a:p>`).join("");
		const style = box ? `${none("lnRef")}${none("fillRef")}${none("effectRef")}${font("dk1")}` : `<a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef>${ref("fillRef", 1, "accent1")}${ref("effectRef", 0, "accent1")}${font("lt1")}`;
		shape = `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvSpPr${box ? ` txBox="1"` : ""}/></xdr:nvSpPr><xdr:spPr>${xfrm}${geom(box ? "rect" : s.kind)}${color(s.fill)}<a:ln w="${box ? 9525 : 12700}">${color(s.outline)}</a:ln></xdr:spPr><xdr:style>${style}</xdr:style><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"${box ? ` wrap="square"` : ""} rtlCol="0" anchor="${box ? "t" : "ctr"}"/><a:lstStyle/>${body}</xdr:txBody></xdr:sp>`;
	}
	return `<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${corners}${shape}<xdr:clientData/></xdr:twoCellAnchor>`;
}

/** Adds a shape or text box to `sheet`, its top left at `cell` (a line halfway down it), over what's there. */
export async function insertShape(data: Uint8Array, sheet: string, cell: { row: number; col: number }, s: NewShape, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	for (const c of [s.fill, s.outline]) if (c !== null && !/^#[0-9a-f]{6}$/i.test(c)) throw new DrawingError("Pick a colour like #1f77b4.");
	if (!s.outline && (isLine(s.kind) || (!s.fill && !s.text.trim()))) throw new DrawingError("Give it text, a fill or an outline, or there's nothing to see.");
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, (plain) => insertShape(plain, sheet, cell, s, parseXml, serialize));
	const drawing = await openDrawing(pkg, sheet, parseXml);
	const grid = sheetGrid((await pkg.read(drawing.sheetZip))!);
	const start = cornerToPx(grid, { col: cell.col - 1, colOff: 0, row: cell.row - 1, rowOff: 0 });
	const at = { ...start, y: start.y + (isLine(s.kind) ? Math.floor(grid.row(cell.row) / 2) : 0), ...sizeOf(s) };
	const corner = (tag: string, x: number, y: number) => { const c = pxToCorner(grid, x, y); return `<xdr:${tag}><xdr:col>${c.col}</xdr:col><xdr:colOff>${c.colOff}</xdr:colOff><xdr:row>${c.row}</xdr:row><xdr:rowOff>${c.rowOff}</xdr:rowOff></xdr:${tag}>`; };
	const anchor = parseXml(shapeXml(s, freeShapeId(drawing), corner("from", at.x, at.y) + corner("to", at.x + at.w, at.y + at.h), at)).documentElement;
	drawing.doc.documentElement.appendChild(drawing.doc.importNode(anchor, true));
	await saveDrawing(pkg, drawing, parseXml, serialize);
	return save(pkg.zip);
}
