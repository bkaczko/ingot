// The look of an old Excel workbook (.xls): its fonts, fills, borders and alignment, read from its own records, since the
// SheetJS that turns it into .xlsx keeps only number formats. They're merged into the .xlsx SheetJS writes: each cell gets
// a style with its number format (from SheetJS) and the rest (from here), and empty cells that only have a style (often
// borders) are added. Excel 95 (BIFF5) and later; older files keep SheetJS's plain look. [MS-XLS] 2.4.122, 2.4.353.

/** One cell style's look, in .xlsx terms (the XML of its font, fill and border, and its alignment). */
interface Look {
	font: string;
	fill: string;
	border: string;
	alignment: string;
	wrap: boolean;
}

/** What the records say: each cell style's look, and each sheet's cells' styles. */
export interface XlsLooks {
	defaultFont: string;
	looks: Look[];
	/** Per worksheet, in order: "row,col" (from 1) → cell style index. */
	sheets: Map<string, number>[];
	/** An .xls file's colours, its fonts by the number its records have them by, and where each sheet starts (-1 for a chart sheet). */
	xls?: { palette: string[]; fonts: string[]; starts: number[] };
}

export const DEFAULT_PALETTE = [
	"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
	"000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000",
	"800080", "008080", "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
	"000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99",
	"99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
	"003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];
const LINES = ["", "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"];
const PATTERNS = ["none", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis", "gray125", "gray0625"];
const HORIZONTAL = ["", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
const VERTICAL = ["top", "center", "", "justify", "distributed"];
const UNDERLINE: Record<number, string> = { 1: "single", 2: "double", 0x21: "singleAccounting", 0x22: "doubleAccounting" };

const escape = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** Reads the looks from an .xls workbook stream (decrypted). Null for a file too old, or records that don't add up. */
export function readXlsLooks(stream: Uint8Array): XlsLooks | null {
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const record = (at: number) => (at + 4 <= stream.length ? { type: view.getUint16(at, true), length: view.getUint16(at + 2, true) } : null);
	const first = record(0);
	if (!first || first.type !== 0x0809 || first.length < 2) return null;
	const version = view.getUint16(4, true);
	const biff8 = version === 0x0600;
	if (!biff8 && version !== 0x0500) return null;

	const palette = [...DEFAULT_PALETTE];
	// Where each font record is: read once the colour table, which comes after them, is known.
	const fontRecords: { at: number; length: number }[] = [];
	const xfs: Xf[] = [];
	const sheetStarts: number[] = [];
	// Excel 2007 and later also save each style's colours in full (any RGB, or a theme colour), beside the 56-colour table.
	const extended = new Map<number, Map<number, string>>();
	let at = 0;
	for (let r = record(at); r; r = record(at)) {
		const d = at + 4;
		if (d + r.length > stream.length) return null;
		if (r.type === 0x000a) break; // The workbook part's end.
		if (r.type === 0x0092 && r.length >= 2) {
			const n = view.getUint16(d, true);
			for (let i = 0; i < n && d + 2 + i * 4 + 3 <= d + r.length; i++) {
				const o = d + 2 + i * 4;
				palette[8 + i] = [stream[o]!, stream[o + 1]!, stream[o + 2]!].map((b) => b.toString(16).padStart(2, "0")).join("").toUpperCase();
			}
		} else if (r.type === 0x0031 && r.length >= 15) {
			fontRecords.push({ at: d, length: r.length });
		} else if (r.type === 0x00e0 && r.length >= (biff8 ? 20 : 16)) {
			if (biff8) {
				xfs.push({
					font: view.getUint16(d, true),
					align: stream[d + 6]!,
					rotation: stream[d + 7]!,
					shrink: !!(stream[d + 8]! & 0x10),
					border: [view.getUint32(d + 10, true), view.getUint32(d + 14, true)],
					fill: [view.getUint16(d + 18, true)],
				});
			} else {
				xfs.push({ font: view.getUint16(d, true), align: stream[d + 6]!, rotation: 0, border: [view.getUint32(d + 8, true), view.getUint32(d + 12, true)], fill: [] });
			}
		} else if (r.type === 0x087d && r.length >= 20) {
			const ixfe = view.getUint16(d + 14, true), count = view.getUint16(d + 18, true);
			const props = new Map<number, string>();
			for (let p = d + 20, i = 0; i < count && p + 4 <= d + r.length; i++) {
				const type = view.getUint16(p, true), cb = view.getUint16(p + 2, true);
				if (cb < 4 || p + cb > d + r.length) break;
				// The colours: fill, border lines and text, each a FullColorExt.
				if ([4, 5, 7, 8, 9, 10, 13].includes(type) && cb >= 12) {
					const kind = view.getUint16(p + 4, true), tint = view.getInt16(p + 6, true), value = p + 8;
					const tintAttr = tint ? ` tint="${Math.round((tint / 32767) * 1e6) / 1e6}"` : "";
					if (kind === 2) props.set(type, `rgb="FF${[0, 1, 2].map((k) => stream[value + k]!.toString(16).padStart(2, "0")).join("").toUpperCase()}"`);
					// A theme colour, numbered as in .xlsx.
					else if (kind === 3) props.set(type, `theme="${view.getUint32(value, true)}"${tintAttr}`);
					else if (kind === 1) {
						const rgb = color(palette, view.getUint32(value, true));
						if (rgb) props.set(type, `rgb="${rgb}"`);
					}
				}
				p += cb;
			}
			if (props.size) extended.set(ixfe, props);
		} else if (r.type === 0x0085 && r.length >= 6) {
			// A sheet and where it starts. A chart sheet has no cells, but SheetJS still lists it.
			sheetStarts.push((stream[d + 5] ?? 0) === 2 ? -1 : view.getUint32(d, true));
		}
		at = d + r.length;
	}
	const fonts = fontRecords.map((f) => fontXml(stream, view, f.at, f.length, biff8, (icv) => color(palette, icv)));
	if (!fonts.length || !xfs.length) return null;
	// Font 4 was never written: the numbers skip it.
	const fontAt = (i: number) => fonts[i < 4 ? i : i - 1] ?? fonts[0]!;
	// Each cell style holds its whole look, already merged with its named style (as LibreOffice reads them too).
	const looks = xfs.map((xf, i) => look(xf, biff8, fontAt(xf.font), palette, extended.get(i)));

	const sheets = sheetStarts.map((start) => {
		const cells = new Map<string, number>();
		if (start < 0) return cells;
		let depth = 0;
		for (let p = start, r = record(p); r; r = record(p)) {
			const d = p + 4;
			if (d + r.length > stream.length) break;
			if (r.type === 0x0809) depth++;
			else if (r.type === 0x000a && --depth <= 0) break;
			else if (depth === 1) cellStyles(view, r.type, d, r.length, cells, looks.length);
			p = d + r.length;
		}
		return cells;
	});
	return { defaultFont: fontAt(0), looks, sheets, xls: { palette, fonts: Array.from({ length: fonts.length + 1 }, (_, i) => fontAt(i)), starts: sheetStarts } };
}

/** The cells a record sets and their styles. */
function cellStyles(view: DataView, type: number, d: number, length: number, cells: Map<string, number>, count: number): void {
	const set = (row: number, col: number, xf: number) => {
		if (xf < count) cells.set(`${row + 1},${col + 1}`, xf);
	};
	switch (type) {
		// NUMBER, RK, LABELSST, LABEL, BLANK, BOOLERR, FORMULA: row, column, style.
		case 0x0203: case 0x027e: case 0x00fd: case 0x0204: case 0x0201: case 0x0205: case 0x0006:
			if (length >= 6) set(view.getUint16(d, true), view.getUint16(d + 2, true), view.getUint16(d + 4, true));
			break;
		// MULRK and MULBLANK: a row of cells, each with its style.
		case 0x00bd: case 0x00be: {
			if (length < 6) break;
			const row = view.getUint16(d, true), from = view.getUint16(d + 2, true);
			const step = type === 0x00bd ? 6 : 2;
			const n = Math.floor((length - 6) / step);
			for (let i = 0; i < n; i++) set(row, from + i, view.getUint16(d + 4 + i * step, true));
			break;
		}
	}
}

function color(palette: string[], icv: number): string | null {
	// 64 and up are the system's own colours (window text, background): left as automatic.
	const rgb = icv < 64 ? palette[icv] : undefined;
	return rgb ? `FF${rgb}` : null;
}

function fontXml(stream: Uint8Array, view: DataView, d: number, length: number, biff8: boolean, colorOf: (icv: number) => string | null): string {
	const height = view.getUint16(d, true), flags = view.getUint16(d + 2, true), icv = view.getUint16(d + 4, true);
	const weight = view.getUint16(d + 6, true), script = view.getUint16(d + 8, true), underline = stream[d + 10]!;
	// The name: a count of characters, then (in BIFF8) whether they're one byte or two each.
	const count = stream[d + 14] ?? 0;
	let name = "";
	if (biff8) {
		const wide = (stream[d + 15] ?? 0) & 1;
		for (let i = 0; i < count && d + 16 + (i + 1) * (wide ? 2 : 1) <= d + length; i++) name += String.fromCharCode(wide ? view.getUint16(d + 16 + i * 2, true) : stream[d + 16 + i]!);
	} else {
		for (let i = 0; i < count && d + 15 + i < d + length; i++) name += String.fromCharCode(stream[d + 15 + i]!);
	}
	const rgb = colorOf(icv);
	return [
		"<font>",
		weight >= 700 ? "<b/>" : "",
		flags & 0x2 ? "<i/>" : "",
		flags & 0x8 ? "<strike/>" : "",
		UNDERLINE[underline] ? `<u${underline === 1 ? "" : ` val="${UNDERLINE[underline]}"`}/>` : "",
		script === 1 ? '<vertAlign val="superscript"/>' : script === 2 ? '<vertAlign val="subscript"/>' : "",
		`<sz val="${height / 20}"/>`,
		rgb ? `<color rgb="${rgb}"/>` : "",
		`<name val="${escape(name.replace(/\0/g, "") || "Arial")}"/>`,
		"</font>",
	].join("");
}

interface Xf {
	font: number;
	align: number;
	rotation: number;
	shrink?: boolean;
	border: number[];
	fill: number[];
}

function look(xf: Xf, biff8: boolean, font: string, palette: string[], ext?: Map<number, string>): Look {
	const c = (icv: number) => color(palette, icv);
	const colorAttr = (icv: number, extType: number) => ext?.get(extType) ?? (c(icv) ? `rgb="${c(icv)}"` : null);
	const text = ext?.get(13);
	if (text) font = font.replace(/<color [^>]*\/>/, "").replace(/<name /, `<color ${text}/><name `);
	let lines: { side: string; style: number; icv: number }[];
	let pattern: number, fore: number, back: number;
	const [b1, b2] = xf.border as [number, number];
	if (biff8) {
		lines = [
			{ side: "left", style: b1 & 0xf, icv: (b1 >>> 16) & 0x7f },
			{ side: "right", style: (b1 >>> 4) & 0xf, icv: (b1 >>> 23) & 0x7f },
			{ side: "top", style: (b1 >>> 8) & 0xf, icv: b2 & 0x7f },
			{ side: "bottom", style: (b1 >>> 12) & 0xf, icv: (b2 >>> 7) & 0x7f },
		];
		pattern = (b2 >>> 26) & 0x3f;
		fore = xf.fill[0]! & 0x7f;
		back = (xf.fill[0]! >>> 7) & 0x7f;
	} else {
		// Excel 95 packs the fill and the bottom line together, then the other lines.
		lines = [
			{ side: "left", style: (b2 >>> 3) & 0x7, icv: (b2 >>> 16) & 0x7f },
			{ side: "right", style: (b2 >>> 6) & 0x7, icv: (b2 >>> 23) & 0x7f },
			{ side: "top", style: b2 & 0x7, icv: (b2 >>> 9) & 0x7f },
			{ side: "bottom", style: (b1 >>> 22) & 0x7, icv: (b1 >>> 25) & 0x7f },
		];
		pattern = (b1 >>> 16) & 0x3f;
		fore = b1 & 0x7f;
		back = (b1 >>> 7) & 0x7f;
	}
	const sideExt: Record<string, number> = { top: 7, bottom: 8, left: 9, right: 10 };
	const border = `<border>${lines.map(({ side, style, icv }) => {
		const line = LINES[style];
		if (!line) return `<${side}/>`;
		const attr = colorAttr(icv, sideExt[side]!);
		return `<${side} style="${line}">${attr ? `<color ${attr}/>` : '<color auto="1"/>'}</${side}>`;
	}).join("")}<diagonal/></border>`;
	const kind = PATTERNS[pattern] ?? "none";
	const fg = colorAttr(fore, 4), bg = colorAttr(back, 5);
	const fill = kind === "none"
		? '<fill><patternFill patternType="none"/></fill>'
		: `<fill><patternFill patternType="${kind}">${fg ? `<fgColor ${fg}/>` : ""}${bg ? `<bgColor ${bg}/>` : ""}</patternFill></fill>`;
	const h = HORIZONTAL[xf.align & 7] ?? "", v = VERTICAL[(xf.align >> 4) & 7] ?? "";
	const wrap = !!(xf.align & 8);
	// Rotation: 1-90 up, 91-180 down (as 90 + degrees), 255 stacked letters; .xlsx uses the same numbers.
	const rotation = biff8 ? xf.rotation : 0;
	const attrs = [h && `horizontal="${h}"`, v && `vertical="${v}"`, wrap && 'wrapText="1"', rotation && rotation <= 180 || rotation === 255 ? `textRotation="${rotation}"` : "", biff8 && xf.shrink && !wrap && 'shrinkToFit="1"'].filter(Boolean);
	return { font, fill, border, alignment: attrs.length ? `<alignment ${attrs.join(" ")}/>` : "", wrap };
}

/**
 * The styles part and worksheets SheetJS wrote, with each cell's look added. `sheetXml` are the worksheets in workbook
 * order; returns them changed, or null if the sheets don't line up with the records'.
 */
export function addLooks(looks: XlsLooks, stylesXml: string, sheetXml: string[]): { styles: string; sheets: string[] } | null {
	if (looks.sheets.length !== sheetXml.length) return null;
	const oldXfs = [...(/<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] ?? "").matchAll(/<xf\b[^>]*?numFmtId="(\d+)"/g)].map((m) => m[1]!);
	const fonts = [looks.defaultFont], fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'], borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>"];
	const index = (list: string[], xml: string) => {
		const i = list.indexOf(xml);
		return i >= 0 ? i : list.push(xml) - 1;
	};
	const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
	const xfIndex = new Map<string, number>();
	const styleFor = (numFmt: string, xf: number | undefined): number => {
		const key = `${numFmt}:${xf ?? ""}`;
		const known = xfIndex.get(key);
		if (known !== undefined) return known;
		const l = xf === undefined ? null : looks.looks[xf]!;
		const font = l ? index(fonts, l.font) : 0, fill = l ? index(fills, l.fill) : 0, border = l ? index(borders, l.border) : 0;
		const applied = [numFmt !== "0" && 'applyNumberFormat="1"', font && 'applyFont="1"', fill && 'applyFill="1"', border && 'applyBorder="1"', l?.alignment && 'applyAlignment="1"'].filter(Boolean).join(" ");
		const xml = `<xf numFmtId="${numFmt}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"${applied ? ` ${applied}` : ""}${l?.alignment ? `>${l.alignment}</xf>` : "/>"}`;
		const i = numFmt === "0" && !font && !fill && !border && !l?.alignment ? 0 : xfs.push(xml) - 1;
		xfIndex.set(key, i);
		return i;
	};
	// Looks that show on an empty cell: a fill or a border.
	const visible = (xf: number) => {
		const l = looks.looks[xf];
		return !!l && (!l.fill.includes('"none"') || /style=/.test(l.border));
	};

	const sheets = sheetXml.map((xml, s) => {
		const cells = looks.sheets[s]!;
		const seen = new Set<string>();
		const colOf = (ref: string) => { let n = 0; for (const ch of ref.replace(/\d+$/, "")) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
		const letters = (n: number) => { let out = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out; return out; };
		// Existing cells: their number format's style joined with their look.
		let body = xml.replace(/<c r="([A-Z]+)(\d+)"((?:\s+[\w:]+="[^"]*")*)(\/?)>/g, (_m, col: string, row: string, attrs: string, close: string) => {
			const key = `${row},${colOf(col)}`;
			seen.add(key);
			const numFmt = oldXfs[Number(/\ss="(\d+)"/.exec(attrs)?.[1] ?? 0)] ?? "0";
			const s = styleFor(numFmt, cells.get(key));
			const rest = attrs.replace(/\ss="\d+"/, "");
			return `<c r="${col}${row}"${s ? ` s="${s}"` : ""}${rest}${close}>`;
		});
		// Empty cells with a fill or border, which SheetJS leaves out.
		const blanks = new Map<number, number[]>();
		for (const [key, xf] of cells) {
			if (seen.has(key) || !visible(xf)) continue;
			const [row, col] = key.split(",").map(Number) as [number, number];
			blanks.set(row, [...(blanks.get(row) ?? []), col]);
		}
		if (!blanks.size) return body;
		const blank = (row: number, col: number) => `<c r="${letters(col)}${row}" s="${styleFor("0", cells.get(`${row},${col}`))}"/>`;
		body = body.replace(/<row r="(\d+)"([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g, (m, r: string, attrs: string, _end: string, inner: string | undefined) => {
			const row = Number(r);
			const add = blanks.get(row);
			if (!add) return m;
			blanks.delete(row);
			const parts = [...(inner ?? "").matchAll(/<c r="([A-Z]+)\d+"[\s\S]*?(?:\/>|<\/c>)/g)].map((c) => ({ col: colOf(c[1]!), xml: c[0] }));
			for (const col of add) parts.push({ col, xml: blank(row, col) });
			parts.sort((a, b) => a.col - b.col);
			return `<row r="${r}"${attrs.replace(/\sspans="[^"]*"/, "")}>${parts.map((p) => p.xml).join("")}</row>`;
		});
		// Rows that hold nothing else.
		const rest = [...blanks.entries()].sort((a, b) => a[0] - b[0]);
		if (rest.length) {
			body = body.replace(/<sheetData\/>/, "<sheetData></sheetData>");
			body = body.replace(/<sheetData>([\s\S]*?)<\/sheetData>/, (_m, inner: string) => {
				const rows = [...inner.matchAll(/<row r="(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/row>)/g)].map((x) => ({ row: Number(x[1]), xml: x[0] }));
				for (const [row, cols] of rest) rows.push({ row, xml: `<row r="${row}">${cols.sort((a, b) => a - b).map((c) => blank(row, c)).join("")}</row>` });
				rows.sort((a, b) => a.row - b.row);
				return `<sheetData>${rows.map((x) => x.xml).join("")}</sheetData>`;
			});
		}
		return body;
	});

	const list = (tag: string, items: string[]) => `<${tag} count="${items.length}">${items.join("")}</${tag}>`;
	let styles = stylesXml
		.replace(/<fonts[^>]*>[\s\S]*?<\/fonts>/, list("fonts", fonts))
		.replace(/<fills[^>]*>[\s\S]*?<\/fills>/, list("fills", fills))
		.replace(/<borders[^>]*>[\s\S]*?<\/borders>/, list("borders", borders))
		.replace(/<cellXfs[^>]*>[\s\S]*?<\/cellXfs>/, list("cellXfs", xfs));
	// The workbook's own default font, not SheetJS's.
	styles = styles.replace(/<cellStyleXfs[^>]*>[\s\S]*?<\/cellStyleXfs>/, '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>');
	return { styles, sheets };
}
