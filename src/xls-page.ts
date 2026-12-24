// The rest of an old Excel workbook's sheets (.xls, .xlsb) that SheetJS leaves out: frozen panes and hidden gridlines, tab
// colours, page setup (margins, headers and footers, page breaks), text formatted part by part, and links on empty cells.
// Read from the sheets' own records and added to the worksheets SheetJS writes. [MS-XLS] 2.4, [MS-XLSB] 2.4.
import type { XlsLooks } from "./xls-styles";
import { xlsbLooks } from "./xlsb-styles";

/** Text formatted part by part: its length, and where each part starts with the number of its font. */
interface Rich {
	length: number;
	runs: [number, number][];
}

/** What a sheet's records say, as the worksheet's XML has it. */
export interface SheetPage {
	/** The tab colour's attributes. */
	tab: string;
	fit: boolean;
	/** The sheet view's attributes: what's hidden, the zoom, and the cell a frozen window starts at. Each apart, as a damaged file can say one twice. */
	view: string;
	zoom: string;
	corner: string;
	pane: string;
	options: string;
	/** Left, right, top, bottom, header, footer. */
	margins: number[] | null;
	setup: string;
	headerFooter: string;
	breaks: string;
	/** By cell. */
	rich: Map<string, Rich>;
}

const blank = (): SheetPage => ({ tab: "", fit: false, view: "", zoom: "", corner: "", pane: "", options: "", margins: null, setup: "", headerFooter: "", breaks: "", rich: new Map() });

// eslint-disable-next-line no-control-regex -- control characters aren't allowed in XML
const escape = (text: string) => text.replace(/[\0-\x08\x0b-\x1f\ufffe\uffff]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

/** A cell's reference, from its row and column (from 0). */
function cellRef(row: number, col: number): string {
	let letters = "";
	for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters;
	return `${letters}${row + 1}`;
}

/** The attributes whose bit is set. */
const flagged = (bits: number, names: [number, string][]) => names.filter(([bit]) => bits & bit).map(([, name]) => ` ${name}`).join("");

const zoom = (percent: number) => (percent >= 10 && percent <= 400 && percent !== 100 ? ` zoomScale="${percent}" zoomScaleNormal="${percent}"` : "");

/** Frozen panes: `x` columns and `y` rows from the cell the window starts at, and the first cell shown past them. */
function frozen(page: SheetPage, x: number, y: number, top: number, left: number, windowTop: number, windowLeft: number): void {
	if (!(x > 0 || y > 0) || !Number.isInteger(x) || !Number.isInteger(y) || x >= 16384 || y >= 1048576 || Math.max(top, windowTop) >= 1048576 || Math.max(left, windowLeft) >= 16384) return;
	page.corner = windowTop || windowLeft ? ` topLeftCell="${cellRef(windowTop, windowLeft)}"` : "";
	page.pane = `<pane${x ? ` xSplit="${x}"` : ""}${y ? ` ySplit="${y}"` : ""} topLeftCell="${cellRef(y ? top : windowTop, x ? left : windowLeft)}" activePane="${x && y ? "bottomRight" : x ? "topRight" : "bottomLeft"}" state="frozen"/>`;
}

interface Setup {
	/** Undefined for a printer's settings the file doesn't have. */
	paper?: number;
	scale?: number;
	landscape?: boolean;
	first: number | null;
	fitWidth: number;
	fitHeight: number;
	across: boolean;
	gray: boolean;
	draft: boolean;
}

function setupAttrs(s: Setup): string {
	const pages = (n: number) => n !== 1 && n >= 0 && n <= 32767;
	// Pages can be numbered from below 0, which .xlsx's number, never negative, has no plain way to say: left out.
	const first = s.first !== null && s.first >= 0 ? s.first : null;
	return [
		s.paper && s.paper < 0x7fffffff ? ` paperSize="${s.paper}"` : "",
		s.scale && s.scale >= 10 && s.scale <= 400 && s.scale !== 100 ? ` scale="${s.scale}"` : "",
		first === null ? "" : ` firstPageNumber="${first}"`,
		pages(s.fitWidth) ? ` fitToWidth="${s.fitWidth}"` : "",
		pages(s.fitHeight) ? ` fitToHeight="${s.fitHeight}"` : "",
		s.across ? ' pageOrder="overThenDown"' : "",
		s.landscape === undefined ? "" : ` orientation="${s.landscape ? "landscape" : "portrait"}"`,
		s.gray ? ' blackAndWhite="1"' : "",
		s.draft ? ' draft="1"' : "",
		first === null ? "" : ' useFirstPageNumber="1"',
	].join("");
}

/** Headers and footers, in the order odd, even, first; `bits` are the record's own flags. A picture's code (&G) goes: the picture isn't read. */
function headerFooterXml(bits: number, texts: string[]): string {
	const inner = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"].map((tag, i) => {
		const text = (texts[i] ?? "").replace(/&&|&G/g, (m) => (m === "&G" ? "" : m));
		return text ? `<${tag}>${escape(text)}</${tag}>` : "";
	}).join("");
	const attrs = flagged(bits, [[1, 'differentOddEven="1"'], [2, 'differentFirst="1"']]) + flagged(~bits, [[4, 'scaleWithDoc="0"'], [8, 'alignWithMargins="0"']]);
	return inner ? `<headerFooter${attrs}>${inner}</headerFooter>` : "";
}

/** Manual page breaks: after which rows (or columns). */
function breaksXml(tag: string, at: number[], max: number): string {
	const ids = [...new Set(at)].filter((n) => n > 0 && n < (tag === "rowBreaks" ? 1048576 : 16384)).sort((a, b) => a - b);
	return ids.length ? `<${tag} count="${ids.length}" manualBreakCount="${ids.length}">${ids.map((id) => `<brk id="${id}" max="${max}" man="1"/>`).join("")}</${tag}>` : "";
}
const rowBreaks = (at: number[]) => breaksXml("rowBreaks", at, 16383);
const colBreaks = (at: number[]) => breaksXml("colBreaks", at, 1048575);

const goodMargins = (m: number[]) => m.length === 6 && m.every((n) => n >= 0 && n < 50);

/** What comes after a worksheet's page setup. */
const AFTER = /<(?:customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b|<\/worksheet>/;

/** A worksheet SheetJS wrote, with what its records say added. `fonts` are the workbook's, by the number the parts of a text have them by. */
export function addPage(xml: string, page: SheetPage, fonts: string[]): string {
	if (page.tab || page.fit) {
		const own = /<sheetPr>([\s\S]*?)<\/sheetPr>/.exec(xml);
		const pr = `<sheetPr>${page.tab ? `<tabColor ${page.tab}/>` : ""}${own?.[1] ?? ""}${page.fit ? '<pageSetUpPr fitToPage="1"/>' : ""}</sheetPr>`;
		xml = own ? xml.replace(own[0], pr) : xml.replace("<dimension", `${pr}<dimension`);
	}
	const view = page.view + page.zoom + page.corner;
	if (view || page.pane) xml = xml.replace(/<sheetView ([^>]*?)\/>/, (_, attrs: string) => `<sheetView ${attrs}${view}${page.pane ? `>${page.pane}</sheetView>` : "/>"}`);
	if (page.rich.size) xml = xml.replace(/<c r="([A-Z]+\d+)"([^>]*?) t="str"[^>]*><v[^>]*>([^<]*)<\/v><\/c>/g, (cell, ref: string, attrs: string, text: string) => {
		const is = page.rich.has(ref) && richXml(text, page.rich.get(ref)!, fonts);
		return is ? `<c r="${ref}"${attrs} t="inlineStr"><is>${is}</is></c>` : cell;
	});
	let print = page.options && `<printOptions${page.options}/>`;
	if (page.margins) {
		xml = xml.replace(/<pageMargins\b[^>]*\/>/, "");
		print += `<pageMargins${["left", "right", "top", "bottom", "header", "footer"].map((k, i) => ` ${k}="${page.margins![i]}"`).join("")}/>`;
	}
	const rest = (page.setup && `<pageSetup${page.setup}/>`) + page.headerFooter + page.breaks;
	// Margins SheetJS wrote stay between the print options and the rest.
	const margins = /<pageMargins\b[^>]*\/>/.exec(xml);
	if (margins) return xml.replace(margins[0], () => print + margins[0] + rest);
	return print || rest ? xml.replace(AFTER, (next) => print + rest + next) : xml;
}

/** The runs of a cell's text (as escaped in the XML), or "" when the records' lengths don't fit it. */
function richXml(text: string, rich: Rich, fonts: string[]): string {
	// One entry per character, however it's escaped.
	const chars = text.match(/&\w+;|_x[0-9a-f]{4}_|[\s\S]/g) ?? [];
	if (chars.length !== rich.length) return "";
	const runs = rich.runs.filter(([at], i, all) => at < chars.length && (!i || at > all[i - 1]![0]));
	if (!runs.length) return "";
	// The text before the first part has the cell's own font.
	return (runs[0]![0] > 0 ? [[0, -1] as [number, number], ...runs] : runs).map(([at, font], i, all) => {
		const pr = fonts[font]?.replace("<font>", "<rPr>").replace("</font>", "</rPr>").replace("<name ", "<rFont ") ?? "";
		return `<r>${pr}<t xml:space="preserve">${chars.slice(at, all[i + 1]?.[0]).join("")}</t></r>`;
	}).join("");
}

/** The shared strings of an .xls file formatted part by part, by their number. The record at `at` goes on in Continue records. */
function richStrings(stream: Uint8Array, view: DataView, at: number): Map<number, Rich> {
	const out = new Map<number, Rich>();
	let p = at + 4, stop = p + view.getUint16(at + 2, true);
	const next = (): boolean => {
		while (p >= stop) {
			if (stop + 4 > stream.length || view.getUint16(stop, true) !== 0x3c) return false;
			p = stop + 4;
			stop = Math.min(stream.length, p + view.getUint16(stop + 2, true));
		}
		return true;
	};
	const byte = () => (next() ? stream[p++]! : 0);
	const u16 = () => byte() | byte() << 8;
	const u32 = () => (u16() | u16() << 16) >>> 0;
	u32();
	const count = u32();
	for (let i = 0; i < count && next(); i++) {
		const length = u16(), flags = byte(), parts = flags & 8 ? u16() : 0;
		let more = flags & 4 ? u32() : 0, wide = flags & 1;
		for (let left = length; left > 0;) {
			if (p >= stop) {
				// Text cut by a Continue record starts there with its width again.
				if (!next()) return out;
				wide = stream[p++]! & 1;
			}
			const n = Math.min(left, (stop - p) >> wide);
			left -= n;
			p = n ? p + (n << wide) : stop;
		}
		const runs: [number, number][] = [];
		for (let k = 0; k < parts && next(); k++) runs.push([u16(), u16()]);
		if (runs.length) out.set(i, { length, runs });
		while (more > 0 && next()) {
			const n = Math.min(more, stop - p);
			p += n;
			more -= n;
		}
	}
	return out;
}

/** The records of each sheet of an .xls stream (from `starts`; a chart sheet's is -1), without what's inside its charts and saved views. */
function* sheetRecords(view: DataView, start: number): Generator<{ type: number; d: number; length: number }> {
	if (start < 0) return;
	let depth = 0, saved = false;
	for (let at = start; at + 4 <= view.byteLength;) {
		const type = view.getUint16(at, true), length = view.getUint16(at + 2, true), d = at + 4;
		if (d + length > view.byteLength) return;
		if (type === 0x0809) depth++;
		else if (type === 0x000a) {
			if (--depth <= 0) return;
		} else if (type === 0x01aa || type === 0x01ab) saved = type === 0x01aa;
		else if (depth === 1 && !saved) yield { type, d, length };
		at = d + length;
	}
}

/** Excel 95's code pages beside Windows' own (1250 to 1258), by the names a decoder has them by. */
const CODE_PAGES: Record<number, string> = { 367: "windows-1252", 866: "ibm866", 874: "windows-874", 932: "shift_jis", 936: "gbk", 949: "euc-kr", 950: "big5", 10000: "macintosh", 0x8000: "macintosh", 0x8001: "windows-1252" };

/** Reads each sheet's page from an .xls workbook stream (decrypted; Excel 95 and later), with its fonts and colours as readXlsLooks gives them. */
export function readXlsPages(stream: Uint8Array, looks: XlsLooks): SheetPage[] {
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const biff8 = view.getUint16(4, true) === 0x0600;
	const { palette, starts } = looks.xls!;
	let strings = new Map<number, Rich>(), decoder: TextDecoder | null = new TextDecoder("windows-1252");
	for (let at = 0; at + 4 <= stream.length;) {
		const type = view.getUint16(at, true), length = view.getUint16(at + 2, true);
		if (type === 0x000a || at + 4 + length > stream.length) break;
		if (type === 0x00fc) strings = richStrings(stream, view, at);
		else if (type === 0x0042 && length >= 2) {
			// The code page of Excel 95's text.
			const page = view.getUint16(at + 4, true);
			const label = page >= 1250 && page <= 1258 ? `windows-${page}` : CODE_PAGES[page];
			decoder = label ? new TextDecoder(label) : null;
		}
		at += 4 + length;
	}
	/** Text with its length before it, and where it ends. */
	const text = (at: number, end: number): [string, number] => {
		if (at + (biff8 ? 3 : 1) > end) return ["", end];
		const n = biff8 ? view.getUint16(at, true) : stream[at]!, wide = biff8 ? stream[at + 2]! & 1 : 0, from = at + (biff8 ? 3 : 1), to = Math.min(end, from + (n << wide));
		if (biff8) return [characters(stream, from, (to - from) >> wide, wide), to];
		const bytes = stream.subarray(from, to);
		// Of a code page no decoder knows, only plain letters can be read.
		return [decoder ? decoder.decode(bytes) : bytes.some((b) => b > 127) ? "" : characters(stream, from, to - from, 0), to];
	};
	return starts.map((start) => {
		const page = blank(), margins = [0.75, 0.75, 1, 1, 0.5, 0.5], hf = ["", "", "", "", "", ""];
		let window = 0, top = 0, left = 0, print = 0, hfBits = 4, margin = false, rows = "", cols = "";
		const read = (type: number, d: number, length: number): void => {
			const u16 = (o: number) => view.getUint16(d + o, true), end = d + length;
			switch (type) {
				case 0x023e: // WINDOW2
					if (length < 6) return;
					window = u16(0);
					top = u16(2);
					left = u16(4);
					page.view = flagged(~window, [[2, 'showGridLines="0"'], [4, 'showRowColHeaders="0"'], [16, 'showZeros="0"']]);
					return;
				case 0x00a0: // SCL
					if (length >= 4 && u16(2)) page.zoom = zoom(Math.round((u16(0) * 100) / u16(2)));
					return;
				case 0x0041: // PANE
					if (length >= 8 && window & 8) frozen(page, u16(0), u16(2), u16(4), u16(6), top, left);
					return;
				case 0x0862: { // SHEETEXT: a colour of the 56, and from Excel 2007 in full too.
					if (length < 20) return;
					const kind = length >= 40 ? view.getUint32(d + 24, true) : 0, rgb = palette[u16(16) & 0x7f];
					if ((u16(16) & 0x7f) === 0x7f) return;
					if (kind === 2) page.tab = `rgb="FF${hex(stream, d + 28)}"`;
					else if (kind === 3) {
						const tint = length >= 40 ? view.getFloat64(d + 32, true) : 0;
						page.tab = `theme="${view.getUint32(d + 28, true)}"${tint && Math.abs(tint) <= 1 ? ` tint="${tint}"` : ""}`;
					} else if (rgb) page.tab = `rgb="FF${rgb}"`;
					return;
				}
				case 0x0081: // WSBOOL
					page.fit = length >= 2 && !!(u16(0) & 0x100);
					return;
				case 0x002a: case 0x002b: case 0x0083: case 0x0084: // PRINTHEADERS, PRINTGRIDLINES, HCENTER, VCENTER
					if (length >= 2 && u16(0) & 1) print |= type === 0x83 ? 1 : type === 0x84 ? 2 : type === 0x2a ? 4 : 8;
					return;
				case 0x0026: case 0x0027: case 0x0028: case 0x0029: // LEFT, RIGHT, TOP and BOTTOMMARGIN
					if (length < 8) return;
					margins[type - 0x26] = view.getFloat64(d, true);
					margin = true;
					return;
				case 0x00a1: { // SETUP
					if (length < 32) return;
					const bits = u16(10), printer = !(bits & 4);
					page.setup = setupAttrs({
						...(printer ? { paper: u16(0), scale: u16(2) } : {}),
						...(printer && !(bits & 0x40) ? { landscape: !(bits & 2) } : {}),
						first: bits & 0x80 ? view.getInt16(d + 4, true) : null,
						fitWidth: u16(6), fitHeight: u16(8), across: !!(bits & 1), gray: !!(bits & 8), draft: !!(bits & 16),
					});
					margins[4] = view.getFloat64(d + 16, true);
					margins[5] = view.getFloat64(d + 24, true);
					margin = true;
					return;
				}
				case 0x0014: case 0x0015: // HEADER, FOOTER
					hf[type - 0x14] = text(d, end)[0];
					return;
				case 0x089c: { // HEADERFOOTER: those of even pages and the first, from Excel 2007.
					if (length < 38 || stream.subarray(d + 12, d + 28).some((b) => b)) return;
					hfBits = u16(28);
					let at = d + 38;
					for (let i = 0; i < 4; i++) if (u16(30 + 2 * i)) [hf[2 + i], at] = text(at, end);
					return;
				}
				case 0x001b: case 0x001a: { // HORIZONTALPAGEBREAKS, VERTICALPAGEBREAKS
					const step = biff8 ? 6 : 2, at: number[] = [];
					for (let i = 0; i < u16(0) && 2 + (i + 1) * step <= length; i++) at.push(u16(2 + i * step));
					if (type === 0x1b) rows = rowBreaks(at);
					else cols = colBreaks(at);
					return;
				}
				case 0x00fd: { // LABELSST
					const rich = length >= 10 && strings.size ? strings.get(view.getUint32(d + 6, true)) : undefined;
					if (rich) page.rich.set(cellRef(u16(0), u16(2)), rich);
					return;
				}
				case 0x00d6: { // RSTRING: text kept in the cell, its parts after it.
					if (length < 9) return;
					const n = u16(6), wide = biff8 ? stream[d + 8]! & 1 : 0;
					let at = (biff8 ? 9 : 8) + (n << wide);
					const parts = at + 2 > length ? 0 : biff8 ? u16(at) : stream[d + at]!;
					at += biff8 ? 2 : 1;
					const runs: [number, number][] = [];
					for (let i = 0; i < parts && at + (biff8 ? 4 : 2) <= length; i++, at += biff8 ? 4 : 2) runs.push(biff8 ? [u16(at), u16(at + 2)] : [stream[d + at]!, stream[d + at + 1]!]);
					if (runs.length) page.rich.set(cellRef(u16(0), u16(2)), { length: n, runs });
				}
			}
		};
		for (const { type, d, length } of sheetRecords(view, start)) {
			try {
				read(type, d, length);
			} catch {
				// A record too short for what it says is passed over.
			}
		}
		if (margin && goodMargins(margins)) page.margins = margins;
		page.options = printOptions(print);
		page.headerFooter = headerFooterXml(hfBits, hf);
		page.breaks = rows + cols;
		return page;
	});
}

const printOptions = (bits: number) => flagged(bits, [[1, 'horizontalCentered="1"'], [2, 'verticalCentered="1"'], [4, 'headings="1"'], [8, 'gridLines="1"']]);

const hex = (d: Uint8Array, at: number) => [d[at]!, d[at + 1]!, d[at + 2]!].map((b) => b.toString(16).padStart(2, "0")).join("").toUpperCase();

/** `n` characters of one byte each, or two (`wide`). */
function characters(d: Uint8Array, at: number, n: number, wide: number): string {
	let s = "";
	for (let i = 0; i < n; i++) s += String.fromCharCode(wide ? d[at + 2 * i]! | d[at + 2 * i + 1]! << 8 : d[at + i]!);
	return s;
}

/** A link and the cells it's on (from 0). */
export interface XlsLink {
	r1: number;
	r2: number;
	c1: number;
	c2: number;
	target: string;
	tip?: string;
}

/** Each sheet's links in an .xls workbook stream: SheetJS puts them only on cells that hold something. */
export function readXlsLinks(stream: Uint8Array, starts: number[]): XlsLink[][] {
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	return starts.map((start) => {
		const out: XlsLink[] = [];
		for (const { type, d, length } of sheetRecords(view, start)) {
			if (type !== 0x01b8 && type !== 0x0800 || length < 10) continue;
			try {
				const at = type === 0x0800 ? d + 2 : d;
				const [r1, r2, c1, c2] = [0, 2, 4, 6].map((o) => view.getUint16(at + o, true)) as [number, number, number, number];
				if (type === 0x01b8) {
					const target = linkTarget(stream.subarray(d, d + length));
					if (target && r1 <= r2 && c1 <= c2) out.push({ r1, r2, c1, c2, target });
				} else {
					// Its ScreenTip comes after it.
					const link = out.find((l) => l.r1 === r1 && l.c1 === c1 && l.r2 === r2 && l.c2 === c2);
					if (link) link.tip = characters(stream, d + 10, (length - 10) >> 1, 1).replace(/\0[\s\S]*$/, "");
				}
			} catch {
				// A damaged link is passed over.
			}
		}
		return out;
	});
}

/** Where a HLINK record points: a file or address, then "#" and a place in it. */
function linkTarget(d: Uint8Array): string {
	const view = new DataView(d.buffer, d.byteOffset, d.byteLength);
	const bits = view.getUint32(28, true);
	let p = 32;
	const chars = (bytes: number) => {
		if (p + bytes > d.length) throw new RangeError("cut short");
		const s = characters(d, p, bytes >> 1, 1).replace(/\0[\s\S]*$/, "");
		p += bytes;
		return s;
	};
	const u32 = () => view.getUint32((p += 4) - 4, true);
	const text = () => chars(u32() * 2);
	if (bits & 0x10) text(); // The text shown.
	if (bits & 0x80) text(); // The frame it opens in.
	let target = "";
	if (bits & 0x100) target = text();
	else if (bits & 1) {
		const kind = d[p]!;
		p += 16;
		if (kind === 0xe0) target = chars(u32());
		else if (kind === 0x03) {
			// A file: how many folders up, its short name, then its full one if that differs.
			const up = view.getUint16(p, true);
			p += 2;
			const n = u32();
			target = characters(d, p, Math.min(n, d.length - p), 0).replace(/\0[\s\S]*$/, "");
			p += n + 24;
			const size = u32(), end = p + size;
			if (size) {
				const bytes = u32();
				p += 2;
				target = chars(bytes);
				p = end;
			}
			target = "../".repeat(Math.min(up, 50)) + target.replace(/\\/g, "/");
		} else return "";
	}
	const place = bits & 8 ? text() : "";
	return place ? `${target}#${place}` : target;
}

/** The records of an .xlsb part: a type in one or two bytes, a length in up to four, 7 bits each. */
function* xlsbRecords(d: Uint8Array): Generator<{ type: number; data: Uint8Array }> {
	for (let p = 0; p < d.length;) {
		let type = d[p++]!, length = 0;
		if (type & 0x80) type = (type & 0x7f) | ((d[p++] ?? 0) & 0x7f) << 7;
		for (let k = 0; k < 4; k++) {
			const b = d[p++] ?? 0;
			length |= (b & 0x7f) << (7 * k);
			if (!(b & 0x80)) break;
		}
		if (p + length > d.length) return;
		yield { type, data: d.subarray(p, p + length) };
		p += length;
	}
}

/** An .xlsb text's parts, when it has any (a RichStr). */
function xlsbRich(d: Uint8Array): Rich | null {
	const view = new DataView(d.buffer, d.byteOffset, d.byteLength);
	if (d.length < 9 || !(d[0]! & 1)) return null;
	const length = view.getUint32(1, true);
	let p = 5 + 2 * length;
	if (p + 4 > d.length) return null;
	const count = view.getUint32(p, true), runs: [number, number][] = [];
	for (p += 4; runs.length < count && p + 4 <= d.length; p += 4) runs.push([view.getUint16(p, true), view.getUint16(p + 2, true)]);
	return runs.length ? { length, runs } : null;
}

/** Reads each sheet's page from an .xlsb workbook's sheets, shared strings and styles, and the fonts its texts' parts use. */
export function readXlsbPages(sheets: Uint8Array[], sharedStrings: Uint8Array | null, stylesBin: Uint8Array | null): { pages: SheetPage[]; fonts: string[] } {
	const strings = new Map<number, Rich>();
	let i = 0, lastFont = -1;
	const note = (rich: Rich) => {
		for (const [, font] of rich.runs) lastFont = Math.max(lastFont, font);
		return rich;
	};
	for (const { type, data } of sharedStrings ? xlsbRecords(sharedStrings) : []) {
		if (type !== 19) continue; // BrtSSTItem
		const rich = xlsbRich(data);
		if (rich) strings.set(i, note(rich));
		i++;
	}
	const pages = sheets.map((bin) => {
		const page = blank(), rows: number[] = [], cols: number[] = [];
		let row = 0, top = 0, left = 0, saved = false, breaks = rows;
		const read = (type: number, d: Uint8Array): void => {
			const v = new DataView(d.buffer, d.byteOffset, d.byteLength), u32 = (at: number) => v.getUint32(at, true);
			switch (type) {
				case 0: // BrtRowHdr
					row = u32(0);
					return;
				case 7: case 62: { // BrtCellIsst, BrtCellRString
					const rich = type === 7 ? strings.size && strings.get(u32(8)) : xlsbRich(d.subarray(8));
					if (rich) page.rich.set(cellRef(row, u32(0)), type === 7 ? rich : note(rich));
					return;
				}
				case 147: { // BrtWsProp
					page.fit = !!(d[1]! & 1);
					const kind = d[3]! >> 1, tint = v.getInt16(5, true) / 32767, shade = tint ? ` tint="${Math.round(tint * 1e6) / 1e6}"` : "";
					page.tab = kind === 1 ? `indexed="${d[4]!}"${shade}` : kind === 2 ? `rgb="FF${hex(d, 7)}"${shade}` : kind === 3 ? `theme="${d[4]!}"${shade}` : "";
					return;
				}
				case 137: // BrtBeginWsView
					top = u32(6);
					left = u32(10);
					page.view = flagged(~v.getUint16(0, true), [[4, 'showGridLines="0"'], [8, 'showRowColHeaders="0"'], [16, 'showZeros="0"']]);
					page.zoom = zoom(v.getUint16(18, true));
					return;
				case 151: // BrtPane
					if (d[28]! & 3) frozen(page, v.getFloat64(0, true), v.getFloat64(8, true), u32(16), u32(20), top, left);
					return;
				case 477: // BrtPrintOptions
					page.options = printOptions(d[0]!);
					return;
				case 476: { // BrtMargins
					const margins = [0, 8, 16, 24, 32, 40].map((at) => v.getFloat64(at, true));
					if (goodMargins(margins)) page.margins = margins;
					return;
				}
				case 478: { // BrtPageSetup
					const bits = v.getUint16(32, true);
					page.setup = setupAttrs({
						paper: u32(0), scale: u32(4), ...(bits & 0x40 ? {} : { landscape: !!(bits & 2) }), first: bits & 0x80 ? v.getInt32(20, true) : null,
						fitWidth: u32(24), fitHeight: u32(28), across: !!(bits & 1), gray: !!(bits & 8), draft: !!(bits & 16),
					});
					return;
				}
				case 479: { // BrtBeginHeaderFooter
					let at = 2;
					page.headerFooter = headerFooterXml(v.getUint16(0, true), Array.from({ length: 6 }, () => {
						const n = u32(at), from = (at += 4);
						if (n === 0xffffffff) return "";
						if (from + 2 * n > d.length) throw new RangeError("cut short");
						at += 2 * n;
						return characters(d, from, n, 1);
					}));
					return;
				}
				case 392: case 394: // BrtBeginRwBrk, BrtBeginColBrk
					breaks = type === 392 ? rows : cols;
					return;
				case 396: // BrtBrk
					if (u32(12)) breaks.push(u32(0));
			}
		};
		for (const { type, data } of xlsbRecords(bin)) {
			// Between BrtBeginUserShView and its end: a saved view's own settings.
			if (type === 423 || type === 424) saved = type === 423;
			if (saved) continue;
			try {
				read(type, data);
			} catch {
				// A record too short for what it says is passed over.
			}
		}
		page.breaks = rowBreaks(rows) + colBreaks(cols);
		return page;
	});
	// The fonts by their number: the styles part is read with a cell format of each added at its end.
	const fonts: string[] = [];
	if (stylesBin && lastFont >= 0) {
		const added = [0xe9, 0x04, 0]; // BrtBeginCellXFs
		for (let f = 0; f <= lastFont; f++) added.push(47, 16, 0, 0, 0, 0, f & 255, f >> 8, ...Array<number>(10).fill(0));
		const all = new Uint8Array(stylesBin.length + added.length);
		all.set(stylesBin);
		all.set(added, stylesBin.length);
		fonts.push(...(xlsbLooks(all, [])?.looks.slice(-lastFont - 1).map((l) => l.font) ?? []));
	}
	return { pages, fonts };
}
