// The formatting of an Excel binary workbook (.xlsb), which SheetJS doesn't read: its fonts, fills, borders, number
// formats and cell formats from xl/styles.bin, and each cell's format from its sheet, as BIFF12 records (MS-XLSB).
// Read into the same looks as an .xls file's (xls-styles.ts), which are merged into the .xlsx copy Ingot shows.
import type { XlsLooks } from "./xls-styles";

/** A record: its type and its bytes. */
interface Rec {
	type: number;
	data: Uint8Array;
}

function* records(bytes: Uint8Array): Generator<Rec> {
	let i = 0;
	while (i < bytes.length) {
		// Type: one or two bytes of 7 bits; size: up to four.
		let type = bytes[i++]!;
		if (type & 0x80) type = (type & 0x7f) | ((bytes[i++]! & 0x7f) << 7);
		let size = 0;
		for (let k = 0; k < 4; k++) {
			const b = bytes[i++];
			if (b === undefined) return;
			size |= (b & 0x7f) << (7 * k);
			if (!(b & 0x80)) break;
		}
		if (i + size > bytes.length) return;
		yield { type, data: bytes.subarray(i, i + size) };
		i += size;
	}
}

const u16 = (d: Uint8Array, at: number) => (d[at] ?? 0) | ((d[at + 1] ?? 0) << 8);
const i16 = (d: Uint8Array, at: number) => (u16(d, at) << 16) >> 16;
const u32 = (d: Uint8Array, at: number) => ((d[at] ?? 0) | ((d[at + 1] ?? 0) << 8) | ((d[at + 2] ?? 0) << 16) | ((d[at + 3] ?? 0) << 24)) >>> 0;

/** An XLWideString: a 32-bit count, then that many UTF-16 characters. */
function wide(d: Uint8Array, at: number): string {
	const n = u32(d, at);
	if (n > 32767 || at + 4 + 2 * n > d.length) return "";
	let s = "";
	for (let k = 0; k < n; k++) s += String.fromCharCode(u16(d, at + 4 + 2 * k));
	return s;
}

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** A BrtColor (8 bytes) as the attributes of a styles.xml color, or "" for automatic. */
function color(d: Uint8Array, at: number): string {
	const kind = (d[at]! >> 1) & 0x7f, index = d[at + 1]!, tint = i16(d, at + 2) / 32767;
	const t = tint ? ` tint="${Math.round(tint * 1e6) / 1e6}"` : "";
	if (kind === 1) return ` indexed="${index}"${t}`;
	if (kind === 2) return ` rgb="FF${[d[at + 4]!, d[at + 5]!, d[at + 6]!].map((b) => b.toString(16).padStart(2, "0")).join("").toUpperCase()}"${t}`;
	if (kind === 3) return ` theme="${index}"${t}`;
	return "";
}

const PATTERNS = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid",
	"darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"];
const BORDERS = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
const H_ALIGN = ["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
const V_ALIGN = ["top", "center", "bottom", "justify", "distributed"];

const BrtFont = 43, BrtFill = 45, BrtBorder = 46, BrtXF = 47;
const BrtBeginCellXFs = 617, BrtEndCellXFs = 618;

/** The looks in xl/styles.bin (by cell format, in cellXfs order), and each sheet's cells' formats, as an .xls file's are. */
export function xlsbLooks(stylesBin: Uint8Array, sheetBins: Uint8Array[]): XlsLooks | null {
	const fonts: string[] = [], fills: string[] = [], borders: string[] = [], looks: XlsLooks["looks"] = [];
	let inCell = false;
	for (const { type, data: d } of records(stylesBin)) {
		if (type === BrtBeginCellXFs) inCell = true;
		else if (type === BrtEndCellXFs) inCell = false;
		else if (type === BrtFont && d.length >= 21) {
			const size = u16(d, 0) / 20, grbit = u16(d, 2), bold = u16(d, 4) >= 700, script = u16(d, 6), under = d[8]!;
			const name = wide(d, 21);
			const c = color(d, 12);
			fonts.push("<font>"
				+ (bold ? "<b/>" : "") + (grbit & 2 ? "<i/>" : "") + (grbit & 8 ? "<strike/>" : "")
				+ (under === 1 ? "<u/>" : under === 2 ? '<u val="double"/>' : under === 0x21 ? '<u val="singleAccounting"/>' : under === 0x22 ? '<u val="doubleAccounting"/>' : "")
				+ (script === 1 ? '<vertAlign val="superscript"/>' : script === 2 ? '<vertAlign val="subscript"/>' : "")
				+ `<sz val="${size || 11}"/>${c ? `<color${c}/>` : ""}${name ? `<name val="${esc(name)}"/>` : ""}</font>`);
		} else if (type === BrtFill && d.length >= 20) {
			const pattern = PATTERNS[u32(d, 0)] ?? "none";
			const fg = color(d, 4), bg = color(d, 12);
			fills.push(pattern === "none" ? '<fill><patternFill patternType="none"/></fill>' : `<fill><patternFill patternType="${pattern}">${fg ? `<fgColor${fg}/>` : ""}${bg ? `<bgColor${bg}/>` : ""}</patternFill></fill>`);
		} else if (type === BrtBorder && d.length >= 51) {
			const side = (tag: string, at: number) => {
				const style = BORDERS[d[at]!] ?? "";
				const c = color(d, at + 2);
				return style ? `<${tag} style="${style}">${c ? `<color${c}/>` : '<color auto="1"/>'}</${tag}>` : `<${tag}/>`;
			};
			// Kept as top, bottom, left, right, diagonal; written left, right, top, bottom, diagonal.
			borders.push(`<border>${side("left", 21)}${side("right", 31)}${side("top", 1)}${side("bottom", 11)}<diagonal/></border>`);
		} else if (type === BrtXF && d.length >= 14 && inCell) {
			const font = u16(d, 4), fill = u16(d, 6), border = u16(d, 8), rot = d[10]!, indent = d[11]!, flags = u16(d, 12);
			const h = H_ALIGN[flags & 7] ?? "general", v = V_ALIGN[(flags >> 3) & 7] ?? "bottom", wrap = !!(flags & 0x40);
			const attrs = [h !== "general" && `horizontal="${h}"`, v !== "bottom" && `vertical="${v}"`, wrap && 'wrapText="1"', (flags & 0x100) && 'shrinkToFit="1"', rot && `textRotation="${rot}"`, indent && `indent="${indent}"`].filter(Boolean);
			looks.push({ font: String(font), fill: String(fill), border: String(border), alignment: attrs.length ? `<alignment ${attrs.join(" ")}/>` : "", wrap });
		}
	}
	if (!fonts.length || !looks.length) return null;
	// Each look's font, fill and border by index, now that they're all read.
	const none = '<fill><patternFill patternType="none"/></fill>', plain = "<border><left/><right/><top/><bottom/><diagonal/></border>";
	for (const l of looks) {
		l.font = fonts[Number(l.font)] ?? fonts[0]!;
		l.fill = fills[Number(l.fill)] ?? none;
		l.border = borders[Number(l.border)] ?? plain;
	}
	const sheets = sheetBins.map((bin) => {
		const cells = new Map<string, number>();
		for (const [row, cols] of xlsbCellStyles(bin)) for (const [col, xf] of cols) if (xf < looks.length) cells.set(`${row},${col}`, xf);
		return cells;
	});
	return { defaultFont: fonts[0]!, looks, sheets };
}

/** The cell records that carry a format: blank, number, error, boolean, text and formula cells. */
const CELLS = new Set([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
const BrtRowHdr = 0;

/** Most cells a sheet's formats are read for. */
const MAX_CELLS = 2_000_000;

/** Each cell's format (an index into cellXfs) in a sheet's .bin part, by row then column (from 1). */
export function xlsbCellStyles(bin: Uint8Array): Map<number, Map<number, number>> {
	const out = new Map<number, Map<number, number>>();
	let row = 0, n = 0;
	for (const { type, data: d } of records(bin)) {
		if (type === BrtRowHdr && d.length >= 4) row = u32(d, 0) + 1;
		else if (CELLS.has(type) && d.length >= 8 && row) {
			const col = u32(d, 0) + 1, style = (d[4]! | (d[5]! << 8) | (d[6]! << 16));
			if (col > 16384 || row > 1048576) continue;
			let cells = out.get(row);
			if (!cells) out.set(row, cells = new Map<number, number>());
			cells.set(col, style);
			if (++n > MAX_CELLS) break;
		}
	}
	return out;
}

/** The workbook's sheets in order: their names and the parts that hold them, from workbook.bin and its rels. */
export function xlsbSheets(workbookBin: Uint8Array, rels: string): { name: string; part: string }[] {
	const targets = new Map<string, string>();
	for (const m of rels.matchAll(/<Relationship\b[^>]*>/g)) {
		const id = /\bId="([^"]*)"/.exec(m[0])?.[1], target = /\bTarget="([^"]*)"/.exec(m[0])?.[1];
		if (id && target) targets.set(id, target.startsWith("/") ? target.slice(1) : `xl/${target}`);
	}
	const out: { name: string; part: string }[] = [];
	for (const { type, data: d } of records(workbookBin)) {
		if (type !== 156 || d.length < 12) continue; // BrtBundleSh: state, tab id, relationship id, name
		const relLen = u32(d, 8);
		const rel = relLen === 0xffffffff ? "" : wide(d, 8);
		const name = wide(d, 12 + (relLen === 0xffffffff ? 0 : 2 * relLen));
		const part = targets.get(rel);
		if (part) out.push({ name, part: part.replace(/\/\.\//g, "/") });
	}
	return out;
}
