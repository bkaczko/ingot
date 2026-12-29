// Reads old Excel workbooks (.xls, Excel 97-2003 and earlier) with SheetJS and turns them into .xlsx bytes, which the
// rest of Ingot works on. They're shown but not saved: "Convert to .xlsx" makes a copy to edit.
import { CFB as SheetCFB, read, utils, write, type CellObject, type WorkBook, type WorkSheet } from "xlsx";
import { Inflate } from "pako/lib/inflate";
import { deflateRaw } from "pako/lib/deflate";
import { EndlessFile, isCompoundFile, readCompound, writeCompound } from "./crypt/cfb";
import { XlsKey, decryptXlsStream, filePass, xlsKey } from "./crypt/biff";
import { DEFAULT_PASSWORD } from "./crypt/office";
import { toFileFormula } from "./file-formula";
import { renameSheetRefs } from "./ods";
import { XlsLooks, addLooks, readXlsLooks } from "./xls-styles";
import { xlsbLooks, xlsbSheets } from "./xlsb-styles";
import { addRules, readXlsRules } from "./xls-rules";
import { SheetPage, addPage, readXlsLinks, readXlsPages, readXlsbPages } from "./xls-page";
import { XLS_MEDIA_TYPES, readXlsDrawings } from "./xls-drawing";
import type { CellSizes } from "./xls-drawing";

export class XlsError extends Error {}

/** An .xls workbook with a password, which hasn't been given. */
export class XlsLocked extends Error {}

/** The workbook stream of an .xls compound file, by either name it goes by. */
const workbookStream = (streams: Map<string, Uint8Array>) => {
	const name = streams.has("Workbook") ? "Workbook" : streams.has("Book") ? "Book" : null;
	return name ? { name, stream: streams.get(name)! } : null;
};

/** Whether the .xls file is password-protected (its workbook records encrypted). */
export function isLockedXls(bytes: Uint8Array): boolean {
	if (!isCompoundFile(bytes)) return false;
	try {
		const w = workbookStream(readCompound(bytes));
		return !!w && !!filePass(w.stream);
	} catch {
		return false;
	}
}

/** The key that opens a password-protected .xls file; throws WrongPassword if the password doesn't. */
export function unlockXls(bytes: Uint8Array, password: string): XlsKey {
	const w = workbookStream(readCompound(bytes));
	if (!w) throw damaged();
	return xlsKey(w.stream, password);
}

/** The key for an .xls file encrypted with Excel's no-password default (one only protected from changes), if it is. */
export function defaultXlsKey(bytes: Uint8Array): XlsKey | null {
	try {
		return unlockXls(bytes, DEFAULT_PASSWORD);
	} catch {
		return null;
	}
}

/** The part of SheetJS's reader of compound files used here (its types leave it untyped). */
interface Container { readonly kind?: "container"; FullPaths?: string[]; FileIndex?: { content?: ArrayLike<number>; size?: number }[] }
const CFB = SheetCFB as {
	read(data: Uint8Array, options: { type: "array" }): Container;
	find(container: Container, path: string): { content?: ArrayLike<number>; size?: number } | null;
	write(container: Container, options: { fileType: "zip"; type: "array"; compression: boolean }): ArrayLike<number>;
	utils: { use_zlib(zlib: unknown): void; cfb_add(container: Container, path: string, content: Uint8Array): unknown };
};

/**
 * SheetJS unzips a theme kept inside an .xls file with its own inflate, which loops forever on some damaged data. It
 * takes a zlib in its place: this one is pako (which JSZip bundles anyway), and it refuses damaged data.
 */
class InflateRaw {
	readonly _finishFlushFlag = 4;
	bytesRead = 0;
	_processChunk(chunk: Uint8Array): Uint8Array {
		const inflate = new Inflate({ raw: true });
		// Not marked as the last chunk: then pako says it ended only if the data really ends, not when it's cut short.
		inflate.push(chunk instanceof Uint8Array ? chunk : Uint8Array.from(chunk), false);
		if (inflate.err || !inflate.ended) throw new Error("damaged compressed data");
		this.bytesRead = inflate.strm.total_in;
		return inflate.result ?? new Uint8Array(0);
	}
}
let zlibSet = false;
function useSafeZlib(): void {
	if (zlibSet) return;
	zlibSet = true;
	CFB.utils.use_zlib({ InflateRaw, deflateRawSync: (data: Uint8Array) => deflateRaw(data) });
}

/** More cells than this is likely a damaged or hostile file, and would be slow to show. */
const MAX_CELLS = 3_000_000;
const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;
/** The longest text a cell holds in Excel. */
const MAX_TEXT = 32_767;

const damaged = (why?: string) => new XlsError(`The file is damaged${why ? `: ${why}` : ""}.`);

/**
 * Checks the workbook's records before SheetJS reads them: a record running past the end of the file, or one SheetJS
 * would loop on without end (an EXTERNSHEET too short for its count), means a damaged file. A hang or running out of
 * memory would take Obsidian down with it.
 */
function checkRecords(bytes: Uint8Array): void {
	let stream: Uint8Array;
	if (isCompoundFile(bytes)) {
		// SheetJS's own reader of the file's parts, which is what it reads the workbook with next.
		let container: Container;
		try {
			container = CFB.read(bytes, { type: "array" });
		} catch {
			throw damaged();
		}
		if (CFB.find(container, "EncryptedPackage")) throw new XlsError("This workbook is password-protected and named .xls. Rename it to .xlsx and Ingot will ask for the password.");
		const entry = CFB.find(container, "/Workbook") ?? CFB.find(container, "/Book");
		if (!entry?.content) return; // SheetJS says what's missing.
		stream = entry.content instanceof Uint8Array ? entry.content : Uint8Array.from(entry.content);
	} else stream = bytes;
	let biff8 = false;
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	for (let at = 0; at + 4 <= stream.length;) {
		const type = view.getUint16(at, true), length = view.getUint16(at + 2, true);
		if (type === 0 && length === 0) break; // Padding after the last record.
		if (at + 4 + length > stream.length) break; // SheetJS stops at a cut-off last record by itself.
		// The first BOF record says which version of the format the file is in.
		if (type === 0x0809 && at === 0 && length >= 2) biff8 = view.getUint16(at + 4, true) === 0x0600;
		// FILEPASS: the records after it are encrypted, and SheetJS refuses the file.
		if (type === 0x002f) break;
		if (type === 0x0017 && biff8) {
			// EXTERNSHEET: a count of 6-byte entries, or (as SheetJS reads it) a name in the older form.
			const older = length >= 1 && length === stream[at + 4]! + (stream[at + 5] === 0x03 ? 1 : 0) + 1;
			// SheetJS reads a long one together with the CONTINUE records after it.
			let full = length;
			for (let next = at + 4 + length; next + 4 <= stream.length && view.getUint16(next, true) === 0x003c;) {
				const more = view.getUint16(next + 2, true);
				full += more;
				next += 4 + more;
			}
			if (!older && (length < 2 || view.getUint16(at + 4, true) * 6 + 2 > full)) throw damaged("a list of sheets in it is cut short");
		}
		at += 4 + length;
	}
}

const bytesOf = (content: ArrayLike<number>) => (content instanceof Uint8Array ? content : Uint8Array.from(content));

/** Refuses an .xls file whose parts go round in a circle, which SheetJS would follow without end. It puts up with more damage than Ingot's own reader, so nothing else counts. */
function checkChains(bytes: Uint8Array): void {
	try {
		readCompound(bytes);
	} catch (e) {
		if (e instanceof EndlessFile) throw damaged();
	}
}

/** Checks an .xlsb workbook's records for what SheetJS would go on about without end: rows and columns past the last there can be. */
function checkXlsbRecords(bytes: Uint8Array): void {
	let book: Container;
	try {
		book = CFB.read(bytes, { type: "array" });
	} catch {
		throw damaged();
	}
	book.FullPaths?.forEach((path, n) => {
		const content = book.FileIndex?.[n]?.content;
		if (!content || !/\/(?:worksheets|macrosheets|chartsheets|dialogsheets)\/[^/]+\.bin$/i.test(path)) return;
		const d = bytesOf(content), v = new DataView(d.buffer, d.byteOffset, d.byteLength);
		for (let i = 0; i < d.length;) {
			let type = d[i++]!;
			if (type & 0x80) type = (type & 0x7f) | ((d[i++]! & 0x7f) << 7);
			let length = 0;
			for (let k = 0; k < 4 && i < d.length; k++) {
				const b = d[i++]!;
				length |= (b & 0x7f) << (7 * k);
				if (!(b & 0x80)) break;
			}
			// SheetJS reads what's there of a record cut off by the end.
			const u32 = (at: number) => (i + at + 4 <= d.length ? v.getUint32(i + at, true) : 0);
			// BrtColInfo, BrtRowHdr and BrtMergeCell.
			const wrong = type === 60 ? u32(0) >= MAX_COLS || u32(4) >= MAX_COLS : type === 0 ? u32(0) >= MAX_ROWS : type === 176 && (u32(4) >= MAX_ROWS || u32(12) >= MAX_COLS);
			if (wrong) throw damaged();
			i += length;
		}
	});
}

/** The workbook stream of an .xls compound file, or null. By its full path: a workbook embedded in a sheet has a stream of the same name. */
function workbookOf(bytes: Uint8Array): Uint8Array | null {
	try {
		const container = CFB.read(bytes, { type: "array" });
		const entry = CFB.find(container, "/Workbook") ?? CFB.find(container, "/Book");
		return entry?.content ? Uint8Array.from(entry.content) : null;
	} catch {
		return null;
	}
}

/** What `read` gives, or null if what it reads is damaged. */
function attempt<T>(read: () => T): T | null {
	try {
		return read();
	} catch {
		return null;
	}
}

/** The .xlsx SheetJS wrote, with the fonts, fills, borders and alignment of the .xls file's cells added, and its sheets' view and page setup. */
function withLooks(xlsx: Uint8Array, stream: Uint8Array | null, looks: XlsLooks | null, sheetCount: number): Uint8Array {
	return looks ? mergeLooks(xlsx, looks, sheetCount, stream && attempt(() => readXlsPages(stream, looks)), looks.xls?.fonts) : xlsx;
}

function mergeLooks(xlsx: Uint8Array, looks: XlsLooks | null, sheetCount: number, pages: SheetPage[] | null, fonts: string[] = []): Uint8Array {
	try {
		return patchParts(xlsx, sheetCount, (styles, sheets) => {
			const out = (looks && addLooks(looks, styles, sheets)) ?? { styles, sheets };
			return pages?.length === sheetCount ? { styles: out.styles, sheets: out.sheets.map((xml, i) => addPage(xml, pages[i]!, fonts)) } : out;
		});
	} catch {
		// The look is a nicety: without it the workbook still shows.
		return xlsx;
	}
}

/** The .xlsx with its styles part and worksheets changed by `change`, or as it was if that gives null. */
function patchParts(xlsx: Uint8Array, sheetCount: number, change: (styles: string, sheets: string[]) => { styles: string; sheets: string[] } | null): Uint8Array {
	const zip = CFB.read(xlsx, { type: "array" });
	const text = (path: string) => {
		const e = CFB.find(zip, path);
		return e?.content ? new TextDecoder().decode(Uint8Array.from(e.content)) : null;
	};
	const styles = text("/xl/styles.xml");
	const sheets = Array.from({ length: sheetCount }, (_, i) => text(`/xl/worksheets/sheet${i + 1}.xml`));
	if (!styles || sheets.some((x) => x === null)) return xlsx;
	const out = change(styles, sheets as string[]);
	if (!out) return xlsx;
	const put = (path: string, xml: string) => {
		const e = CFB.find(zip, path)!;
		const data = new TextEncoder().encode(xml);
		e.content = data;
		e.size = data.length;
	};
	put("/xl/styles.xml", out.styles);
	out.sheets.forEach((xml, i) => put(`/xl/worksheets/sheet${i + 1}.xml`, xml));
	return Uint8Array.from(CFB.write(zip, { fileType: "zip", type: "array", compression: true }));
}

/** The .xlsx, with the .xls file's conditional formats and data validation added. */
function withRules(xlsx: Uint8Array, stream: Uint8Array | null, sheetNames: string[]): Uint8Array {
	try {
		const rules = stream ? readXlsRules(stream, sheetNames) : null;
		if (!rules) return xlsx;
		return patchParts(xlsx, sheetNames.length, (styles, sheets) => addRules(rules, styles, sheets));
	} catch {
		// Like the look, the rules are a nicety: without them the workbook still shows.
		return xlsx;
	}
}

/** Unique sheet names Excel accepts: at most 31 characters, none of []:*?/\, not blank. */
function fixSheetNames(wb: WorkBook): void {
	const used = new Set<string>();
	const renamed = new Map<string, string>();
	// A new name can be another sheet's old one, so the sheets move into a fresh table rather than in place.
	const sheets = wb.Sheets;
	wb.Sheets = {};
	wb.SheetNames = wb.SheetNames.map((original, i) => {
		// eslint-disable-next-line no-control-regex -- control characters aren't allowed in a sheet's name
		const base = original.replace(/[\u0000-\u001f[\]:*?/\\]/g, "_").replace(/^'+|'+$/g, "").slice(0, 31) || `Sheet${i + 1}`;
		let name = base.trim() ? base : `Sheet${i + 1}`;
		for (let n = 2; used.has(name.toLowerCase()); n++) name = `${base.slice(0, 31 - String(n).length - 1)}_${n}`;
		used.add(name.toLowerCase());
		if (sheets[original]) wb.Sheets[name] = sheets[original];
		if (name !== original) renamed.set(original, name);
		return name;
	});
	if (!renamed.size) return;
	// Formulas and names that point at a renamed sheet point at its new name.
	const rename = (formula: string) => renameSheetRefs(formula, renamed);
	for (const name of wb.SheetNames) {
		const sheet = wb.Sheets[name];
		if (!sheet) continue;
		for (const key of Object.keys(sheet)) {
			const cell = sheet[key] as { f?: unknown } | undefined;
			if (key[0] !== "!" && typeof cell?.f === "string") cell.f = rename(cell.f);
		}
	}
	for (const n of wb.Workbook?.Names ?? []) if (typeof n.Ref === "string") n.Ref = rename(n.Ref);
}

/**
 * Whether a formula reads another workbook. SheetJS doesn't say which: an .xlsb's gets a made-up sheet name, an .xls's
 * only its sheet's name (which markLinks has blotted out), and a name in one is "undefined".
 */
// eslint-disable-next-line no-control-regex -- the character markLinks writes
const readsElsewhere = (f: string): boolean => /\u0001|\bSH33TJS(?:SRC|SAME|ERR)\d*\b|\bundefined!|!undefined\b/.test(f.replace(/"[^"]*"/g, '""'));

/** An .xls workbook stream with the sheet names of the workbooks it links to blotted out, so none passes for one of its own; null without links. */
export function markLinks(stream: Uint8Array): Uint8Array | null {
	const out = Uint8Array.from(stream), view = new DataView(out.buffer);
	let found = false;
	for (let at = 0; at + 4 <= out.length;) {
		const type = view.getUint16(at, true);
		let end = at + 4 + view.getUint16(at + 2, true);
		if (end > out.length || type === 0 && end === at + 4) break;
		// SupBook: how many sheets, the file's path, and each sheet's name. A long one goes on in Continue records.
		if (type === 0x01ae && end >= at + 9 && view.getUint16(at + 6, true) >= 1 && view.getUint16(at + 6, true) <= 0xff) {
			let p = at + 4, stop = end;
			const next = (): boolean => {
				while (p >= stop) {
					if (stop + 4 > out.length || view.getUint16(stop, true) !== 0x3c) return false;
					p = stop + 4;
					stop = Math.min(out.length, p + view.getUint16(stop + 2, true));
				}
				return true;
			};
			const byte = () => (next() ? out[p++]! : 0);
			// A string cut by a Continue record starts there with its width again.
			const text = (n: number, blot: boolean) => {
				let wide = byte() & 1;
				for (let k = 0; k < n; k++) {
					if (p >= stop) {
						if (!next()) return;
						wide = out[p++]! & 1;
					}
					for (let j = 0; j <= wide && p < stop; j++, p++) if (blot) out[p] = j ? 0 : 1;
				}
			};
			p += 2;
			text(byte() | byte() << 8, false);
			while (next()) {
				text(byte() | byte() << 8, true);
				found = true;
			}
			end = stop;
		}
		at = end;
	}
	return found ? out : null;
}

/** Whether a name reads as a cell, by its letters and number (TAX2010) or by R1C1. */
function cellLike(name: string): boolean {
	const m = /^([A-Z]{1,3})(\d{1,7})$/i.exec(name), at = m && utils.decode_cell(m[1]!.toUpperCase() + m[2]!);
	return !!at && at.r >= 0 && at.r < MAX_ROWS && at.c < MAX_COLS || /^(?:R\d*)?(?:C\d*)?$/i.test(name);
}

const DEAD_REF = String.raw`#REF!(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![\w.(])`;
const BARE_SHEET = String.raw`[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?!`;
const REFS = new RegExp(`"[^"]*"|'(?:[^']|'')*'|${DEAD_REF}|${BARE_SHEET}`, "gu");

/**
 * A formula's references spelled as Excel has them, or it repairs the workbook: those to deleted sheets as #REF! alone
 * (not "#REF!$G$44"), and a sheet whose name reads as a cell or a number in quotes ('S2'!A1, '2024'!A1).
 */
export function spellRefs(f: string): string {
	return f.includes("!") ? f.replace(REFS, (m) => {
		if (m.startsWith("#")) return "#REF!";
		if (/^["']/.test(m)) return m;
		const sheets = m.slice(0, -1);
		return sheets !== "REF" && sheets.split(":").some((n) => cellLike(n) || /^(?:[\d.]|(?:true|false)$)/i.test(n)) ? `'${sheets}'!` : m;
	}) : f;
}

/** Names Excel accepts, one of each in each scope: other programs save some with a space or other character in them. */
function fixNameSpelling(wb: WorkBook): void {
	const names = wb.Workbook?.Names;
	if (!names) return;
	const key = (sheet: number | undefined, name: string) => `${sheet ?? -1}\n${name.toLowerCase()}`;
	// One that .xlsx has as a cell (TAX2010, now that columns go on to XFD) gets an underscore first, as Excel does.
	const good = (name: string) => /^[\p{L}_\\][\p{L}\p{M}\p{N}_.?\\]*$/u.test(name) && name.length <= 255 && !cellLike(name);
	const used = new Set(names.filter((n) => good(n.Name)).map((n) => key(n.Sheet, n.Name)));
	const renamed = new Map<string, string>(), seen = new Set<string>();
	// A sheet's own print area, titles and filter belong to it: Excel repairs a workbook that has one for all its sheets.
	const own = (n: { Name: string; Sheet?: number }) => /^_xlnm\.(Print_Area|Print_Titles|_FilterDatabase)$/i.test(n.Name) && n.Sheet === undefined;
	const taken = new Set(names.filter((n) => n.Sheet !== undefined).map((n) => key(n.Sheet, n.Name)));
	wb.Workbook!.Names = names.filter((n) => {
		if (own(n)) {
			const i = wb.SheetNames.findIndex((s) => [`${s}!`, `'${s.replace(/'/g, "''")}'!`].some((at) => n.Ref.startsWith(at)));
			if (i < 0 || taken.has(key(i, n.Name))) return false;
			n.Sheet = i;
			taken.add(key(i, n.Name));
		}
		// Cells without their sheet are the sheet's own, or the only one's; with several sheets nothing says whose.
		const home = wb.SheetNames[n.Sheet ?? (wb.SheetNames.length === 1 ? 0 : -1)];
		if (/^\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?$/.test(n.Ref)) n.Ref = home === undefined ? "#REF!" : `'${home.replace(/'/g, "''")}'!${n.Ref}`;
		if (!good(n.Name)) {
			const old = n.Name;
			let base = old.replace(/[^\p{L}\p{M}\p{N}_.?\\]/gu, "_").slice(0, 240);
			if (!/^[\p{L}_\\]/u.test(base) || cellLike(base)) base = `_${base}`;
			let name = base;
			for (let i = 2; used.has(key(n.Sheet, name)); i++) name = `${base}_${i}`;
			used.add(key(n.Sheet, name));
			n.Name = name;
			if (old.trim()) renamed.set(old.toLowerCase(), name);
		}
		const k = key(n.Sheet, n.Name);
		return !seen.has(k) && !!seen.add(k);
	});
	if (!renamed.size) return;
	const escaped = [...renamed.keys()].sort((x, y) => y.length - x.length).map((n) => n.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"));
	const finder = new RegExp(`"[^"]*"|'(?:[^']|'')*'!?|([\\p{L}\\p{N}_.$:]?)(${escaped.join("|")})(?![\\p{L}\\p{N}_.(!:])`, "giu");
	const follow = (f: string) => f.replace(finder, (all, before: string | undefined, name: string | undefined) => (name && !before ? renamed.get(name.toLowerCase()) ?? all : all));
	for (const n of wb.Workbook!.Names) if (typeof n.Ref === "string") n.Ref = follow(n.Ref);
	for (const name of wb.SheetNames) {
		const sheet = wb.Sheets[name];
		if (sheet) for (const at of Object.keys(sheet)) {
			const cell = sheet[at] as { f?: unknown } | undefined;
			if (at[0] !== "!" && typeof cell?.f === "string") cell.f = follow(cell.f);
		}
	}
}

/**
 * Names' formulas with their newer functions as a file has them, like the cells' (fixSheet). An .xls file lists each
 * such function as a name of its own ("_xlfn.CONCAT"), which SheetJS shows a name's formula calling by its number.
 */
export function fixNames(wb: WorkBook): void {
	const names = wb.Workbook?.Names;
	if (!names) return;
	for (const n of names) {
		if (typeof n.Ref !== "string") continue;
		const ref = n.Ref.replace(/\bSH33TJSNAME(\d+)/g, (all, i: string) => names[Number(i) - 1]?.Name ?? all);
		n.Ref = readsElsewhere(ref) ? "#REF!" : spellRefs(toFileFormula(ref));
	}
	wb.Workbook!.Names = names.filter((n) => !/^_xlfn\./i.test(n.Name));
	fixNameSpelling(wb);
}

/** The file's title, author and so on without spaces around them: SheetJS marks those to be kept (xml:space), which Excel repairs. */
function fixProps(wb: WorkBook): void {
	const props = wb.Props as Record<string, unknown> | undefined;
	for (const [k, v] of Object.entries(props ?? {})) if (typeof v === "string") {
		// eslint-disable-next-line no-control-regex -- control characters can't be in XML
		const text = v.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/\s+/g, " ").trim();
		if (text) props![k] = text;
		else delete props![k];
	}
}

/** The workbook's theme as text: SheetJS keeps an .xls file's theme as raw bytes, one character each. */
function fixTheme(wb: WorkBook): void {
	const themes = (wb as { Themes?: { raw?: unknown } }).Themes;
	if (!themes || typeof themes.raw !== "string") return;
	const raw = themes.raw;
	let text: string | null = null;
	if (![...raw].some((c) => c.charCodeAt(0) > 0xff)) {
		try {
			text = new TextDecoder("utf-8", { fatal: true }).decode(Uint8Array.from(raw, (c) => c.charCodeAt(0)));
		} catch {
			text = null;
		}
	} else text = raw.replace(/^\uFEFF/, "");
	// One that isn't XML is left out, and the standard Office theme written instead.
	if (text && /^\s*<(\?xml|a:theme)/.test(text) && /<\/a:theme>\s*$/.test(text)) themes.raw = text.trim();
	else delete themes.raw;
}

/** Most empty cells of a sheet that get their links: a link can be on whole columns. */
const MAX_EMPTY_LINKS = 1000;

/** The .xls file's links on empty cells, and any other SheetJS passed over. */
function addEmptyLinks(wb: WorkBook, stream: Uint8Array, starts: number[]): void {
	const links = attempt(() => readXlsLinks(stream, starts));
	if (links?.length !== wb.SheetNames.length) return;
	links.forEach((list, i) => {
		const sheet = wb.Sheets[wb.SheetNames[i]!];
		let left = MAX_EMPTY_LINKS;
		if (sheet) for (const l of list) {
			for (let r = l.r1; r <= l.r2 && left > 0; r++) for (let c = l.c1; c <= l.c2 && left > 0; c++, left--) {
				const cell = (sheet[utils.encode_cell({ r, c })] ??= { t: "z" }) as CellObject;
				cell.l ??= { Target: l.target, ...(l.tip ? { Tooltip: l.tip } : {}) };
			}
		}
	});
}

/** Drops what Excel can't hold (cells past its last row or column), cuts over-long text, and fixes the sheet's extent and merges. */
function fixSheet(sheet: WorkSheet): number {
	let cells = 0, maxR = -1, maxC = -1, emptyLinks = 0;
	for (const key of Object.keys(sheet)) {
		if (key[0] === "!") continue;
		const at = utils.decode_cell(key);
		if (!(at.r >= 0 && at.r < MAX_ROWS && at.c >= 0 && at.c < MAX_COLS)) {
			delete sheet[key];
			continue;
		}
		const cell = sheet[key] as CellObject | undefined;
		if (cell && typeof cell.v === "string" && cell.v.length > MAX_TEXT) cell.v = cell.v.slice(0, MAX_TEXT);
		// SheetJS runs a comment's formatting, in bytes, on at the end of its text.
		for (const c of cell?.c ?? []) if (typeof c.t === "string" && c.t.includes("\0")) c.t = c.t.slice(0, c.t.indexOf("\0"));
		// SheetJS gives newer functions without the prefix a file has them by (_xlfn.CONCAT); without it Excel shows #NAME?.
		if (cell && typeof cell.f === "string") {
			// A data table's formula comes as "undefined". A link to another workbook can't be written without knowing which: the cell keeps its last value, as Excel's Break Links leaves it.
			if (cell.f === "undefined" || readsElsewhere(cell.f)) {
				delete cell.f;
				delete cell.F;
			} else cell.f = spellRefs(toFileFormula(cell.f));
		}
		if (cell && typeof cell.f === "string" && cell.f.length > 8192) delete cell.f;
		// SheetJS writes an empty cell, and so its link, only if it has a format. The cells a merged one covers go without.
		if (cell?.t === "z" && cell.l && !cell.z && emptyLinks < MAX_EMPTY_LINKS && !(sheet["!merges"] ?? []).some((m) => at.r >= m.s.r && at.r <= m.e.r && at.c >= m.s.c && at.c <= m.e.c && (at.r > m.s.r || at.c > m.s.c))) {
			emptyLinks++;
			cell.z = "General";
			cell.l = { ...cell.l };
		}
		if (cells++ > MAX_CELLS) throw new XlsError("The workbook is too big for Ingot to show.");
		maxR = Math.max(maxR, at.r);
		maxC = Math.max(maxC, at.c);
	}
	const merges = (sheet["!merges"] ?? []).map((m) => ({
		s: { r: Math.min(m.s.r, m.e.r), c: Math.min(m.s.c, m.e.c) },
		e: { r: Math.max(m.s.r, m.e.r), c: Math.max(m.s.c, m.e.c) },
	})).filter((m) => m.s.r >= 0 && m.s.c >= 0 && m.e.r < MAX_ROWS && m.e.c < MAX_COLS && (m.e.r > m.s.r || m.e.c > m.s.c));
	if (merges.length) sheet["!merges"] = merges;
	else delete sheet["!merges"];
	for (const m of merges) {
		maxR = Math.max(maxR, m.e.r);
		maxC = Math.max(maxC, m.e.c);
	}
	// The extent the file claims can be far past its cells (a forged dimension record): use where the cells are.
	if (maxR >= 0) sheet["!ref"] = utils.encode_range({ s: { r: 0, c: 0 }, e: { r: maxR, c: maxC } });
	else delete sheet["!ref"];
	if (sheet["!rows"] && sheet["!rows"].length > maxR + 1) sheet["!rows"].length = maxR + 1;
	if (sheet["!cols"] && sheet["!cols"].length > MAX_COLS) sheet["!cols"].length = MAX_COLS;
	// Wider than Excel's widest column, or a taller row than its tallest, and Excel repairs the workbook.
	for (const c of sheet["!cols"] ?? []) if (c?.width && c.width > 255) c.width = 255;
	for (const r of sheet["!rows"] ?? []) if (r) {
		if (r.hpt && r.hpt > 409.5) r.hpt = 409.5;
		if (r.hpx && r.hpx > 409.5) r.hpx = 409.5;
	}
	return cells;
}

/** Runs SheetJS without its notes to the console about records it skips, which would fill Obsidian's console. */
function quietly<T>(run: () => T): T {
	const c = console as unknown as Record<"log" | "warn" | "error" | "info" | "debug", (...a: unknown[]) => void>;
	const saved = { log: c.log, warn: c.warn, error: c.error, info: c.info, debug: c.debug };
	const none = () => {};
	Object.assign(c, { log: none, warn: none, error: none, info: none, debug: none });
	try {
		return run();
	} finally {
		Object.assign(c, saved);
	}
}

/**
 * An Excel binary workbook (.xlsb) as .xlsx bytes: values, formulas, number formats, merges, column widths, comments,
 * hidden sheets and names, as for an .xls file, with its fonts, fills and borders (xlsb-styles.ts).
 */
export function xlsbToXlsx(bytes: Uint8Array): Uint8Array {
	if (isCompoundFile(bytes)) throw new XlsError("This .xlsb workbook is password-protected, which Ingot can't open. Open it in Excel and save it as .xlsx.");
	useSafeZlib();
	checkXlsbRecords(bytes);
	let wb: WorkBook;
	try {
		wb = quietly(() => read(bytes, { type: "array", cellFormula: true, cellNF: true, cellDates: false, cellStyles: true, sheetStubs: false, WTF: false }));
	} catch {
		throw damaged();
	}
	if (!wb.SheetNames.length) throw damaged("it has no sheets");
	fixSheetNames(wb);
	fixNames(wb);
	fixTheme(wb);
	fixProps(wb);
	let cells = 0;
	for (const name of wb.SheetNames) {
		const sheet = wb.Sheets[name];
		if (sheet) cells += fixSheet(sheet);
		if (cells > MAX_CELLS) throw new XlsError("The workbook is too big for Ingot to show.");
	}
	let xlsx: Uint8Array;
	try {
		xlsx = new Uint8Array(quietly(() => write(wb, { type: "array", bookType: "xlsx", compression: true, cellStyles: true }) as ArrayBuffer));
	} catch {
		throw damaged();
	}
	return withXlsbDrawings(withXlsbLooks(xlsx, bytes, wb.SheetNames.length), bytes, wb.SheetNames);
}

/** A worksheet's column widths and row heights in EMU, from its XML (widths in characters of 7 pixels, heights in points). */
function cellSizes(xml: string): CellSizes {
	const fmt = /<sheetFormatPr\b[^>]*>/.exec(xml)?.[0] ?? "";
	const num = (tag: string, name: string) => { const m = new RegExp(`\\b${name}="([\\d.]+)"`).exec(tag); return m ? Number(m[1]) : undefined; };
	const px = (w: number) => Math.trunc(w * 7 + 0.5);
	const baseCol = num(fmt, "defaultColWidth") ?? ((num(fmt, "baseColWidth") ?? 8) + 5 / 7);
	const defRow = num(fmt, "defaultRowHeight") ?? 15;
	const cols: [number, number, number][] = [];
	for (const m of xml.matchAll(/<col\b[^>]*>/g)) {
		const min = num(m[0], "min"), max = num(m[0], "max"), width = num(m[0], "width"), hidden = /\bhidden="(1|true)"/.test(m[0]);
		if (min !== undefined && max !== undefined) cols.push([min - 1, max - 1, hidden ? 0 : width ?? baseCol]);
	}
	const rows = new Map<number, number>();
	for (const m of xml.matchAll(/<row\b[^>]*>/g)) {
		const r = num(m[0], "r"), ht = num(m[0], "ht"), hidden = /\bhidden="(1|true)"/.test(m[0]);
		if (r !== undefined && (ht !== undefined || hidden)) rows.set(r - 1, hidden ? 0 : ht!);
	}
	return {
		col: (c) => px(cols.find(([a, b]) => c >= a && c <= b)?.[2] ?? baseCol) * 9525,
		row: (r) => Math.round((rows.get(r) ?? defRow) * 12700),
	};
}

/** The .xlsx, with the .xls file's pictures and charts added as drawings on their sheets. */
function withXlsDrawings(xlsx: Uint8Array, stream: Uint8Array | null, sheetNames: string[]): Uint8Array {
	try {
		if (!stream) return xlsx;
		const out = CFB.read(xlsx, { type: "array" });
		const outText = (path: string) => { const e = CFB.find(out, `/${path}`); return e?.content ? new TextDecoder().decode(Uint8Array.from(e.content)) : null; };
		const drawings = readXlsDrawings(stream, sheetNames, (i) => cellSizes(outText(`xl/worksheets/sheet${i + 1}.xml`) ?? ""));
		if (!drawings.size) return xlsx;
		const put = (path: string, data: Uint8Array) => {
			const e = CFB.find(out, `/${path}`);
			if (e) { e.content = data; e.size = data.length; } else CFB.utils.cfb_add(out, `/${path}`, data);
		};
		let types = outText("[Content_Types].xml");
		if (!types) return xlsx;
		// The parts are numbered from 1: none may be there already.
		for (const d of drawings.values()) if ([d.path, ...d.parts.map((p) => p.path)].some((p) => CFB.find(out, `/${p}`))) return xlsx;
		for (const [i, d] of drawings) {
			const sheetPath = `xl/worksheets/sheet${i + 1}.xml`;
			const sheetXml = outText(sheetPath);
			if (!sheetXml || /<drawing\b/.test(sheetXml)) continue;
			put(d.path, new TextEncoder().encode(d.drawing));
			put(d.path.replace(/([^/]+)$/, "_rels/$1.rels"), new TextEncoder().encode(d.rels));
			types = types.replace("</Types>", `<Override PartName="/${d.path}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`);
			for (const p of d.parts) {
				put(p.path, p.data);
				const ext = p.path.split(".").pop()!;
				if (p.type) types = types.replace("</Types>", `<Override PartName="/${p.path}" ContentType="${p.type}"/></Types>`);
				else if (!new RegExp(`Extension="${ext}"`, "i").test(types)) types = types.replace("<Override", `<Default Extension="${ext}" ContentType="${XLS_MEDIA_TYPES[ext] ?? "application/octet-stream"}"/><Override`);
			}
			const relsPath = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`;
			let rels = outText(relsPath) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
			rels = rels.replace("</Relationships>", `<Relationship Id="rIdIngotDrawing1" Type="${REL_DRAWING}" Target="../drawings/${d.path.split("/").pop()}"/></Relationships>`);
			put(relsPath, new TextEncoder().encode(rels));
			const el = `<drawing r:id="rIdIngotDrawing1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>`;
			const after = /<(legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/.exec(sheetXml);
			put(sheetPath, new TextEncoder().encode(after ? sheetXml.slice(0, after.index) + el + sheetXml.slice(after.index) : sheetXml.replace(/<\/worksheet>\s*$/, `${el}</worksheet>`)));
		}
		put("[Content_Types].xml", new TextEncoder().encode(types));
		return Uint8Array.from(CFB.write(out, { fileType: "zip", type: "array", compression: true }));
	} catch {
		// The drawings are a nicety: without them the workbook still shows.
		return xlsx;
	}
}

const REL_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
/** Content types of the parts a drawing brings, by folder and extension. */
const PART_TYPES: [RegExp, string][] = [
	[/^xl\/drawings\/[^/]+\.xml$/i, "application/vnd.openxmlformats-officedocument.drawing+xml"],
	[/^xl\/charts\/chart\d*\.xml$/i, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"],
	[/^xl\/charts\/chartEx\d*\.xml$/i, "application/vnd.ms-office.chartex+xml"],
	[/^xl\/charts\/style\d*\.xml$/i, "application/vnd.ms-office.chartstyle+xml"],
	[/^xl\/charts\/colors\d*\.xml$/i, "application/vnd.ms-office.chartcolorstyle+xml"],
	[/^xl\/drawings\/[^/]+\.vml$/i, "application/vnd.openxmlformats-officedocument.vmlDrawing"],
];
const MEDIA_TYPES: Record<string, string> = { png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", emf: "image/x-emf", wmf: "image/x-wmf", tif: "image/tiff", tiff: "image/tiff", svg: "image/svg+xml", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", bin: "application/vnd.openxmlformats-officedocument.oleObject" };

/**
 * The .xlsx SheetJS wrote from an .xlsb file, with each sheet's drawing (charts, pictures, shapes) added: in an .xlsb
 * file they're the same XML parts an .xlsx keeps, so they're copied, with every part they bring.
 */
function withXlsbDrawings(xlsx: Uint8Array, xlsb: Uint8Array, sheetNames: string[]): Uint8Array {
	try {
		const book = CFB.read(xlsb, { type: "array" });
		const part = (path: string) => {
			const e = CFB.find(book, `/${path.replace(/^\//, "")}`);
			return e?.content ? Uint8Array.from(e.content) : null;
		};
		const text = (path: string) => { const b = part(path); return b ? new TextDecoder().decode(b) : null; };
		const workbookBin = part("xl/workbook.bin"), wbRels = text("xl/_rels/workbook.bin.rels");
		if (!workbookBin || !wbRels) return xlsx;
		const relsOf = (from: string) => {
			const xml = text(from.replace(/([^/]+)$/, "_rels/$1.rels"));
			if (!xml) return [];
			const dir = from.split("/").slice(0, -1);
			return [...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => {
				const at = (n: string) => new RegExp(`\\b${n}="([^"]*)"`).exec(m[0])?.[1] ?? "";
				const t = at("Target");
				const parts = t.startsWith("/") ? t.slice(1).split("/") : [...dir, ...t.split("/")];
				const path: string[] = [];
				for (const p of parts) { if (p === "..") path.pop(); else if (p !== "." && p) path.push(p); }
				return { id: at("Id"), type: at("Type"), target: path.join("/"), external: at("TargetMode") === "External" };
			});
		};
		const out = CFB.read(xlsx, { type: "array" });
		const outText = (path: string) => { const e = CFB.find(out, `/${path}`); return e?.content ? new TextDecoder().decode(Uint8Array.from(e.content)) : null; };
		const put = (path: string, data: Uint8Array) => {
			const e = CFB.find(out, `/${path}`);
			if (e) { e.content = data; e.size = data.length; } else CFB.utils.cfb_add(out, `/${path}`, data);
		};
		const copied = new Set<string>();
		// A part and, through its relationships, every part it brings.
		const copy = (path: string) => {
			if (copied.has(path)) return;
			const data = part(path);
			if (!data) return;
			copied.add(path);
			put(path, data);
			const rels = part(path.replace(/([^/]+)$/, "_rels/$1.rels"));
			if (rels) put(path.replace(/([^/]+)$/, "_rels/$1.rels"), rels);
			for (const r of relsOf(path)) if (!r.external) copy(r.target);
		};
		let added = 0;
		for (const s of xlsbSheets(workbookBin, wbRels)) {
			const i = sheetNames.indexOf(s.name);
			if (i < 0 || !/^xl\/(worksheets|chartsheets)\//i.test(s.part)) continue;
			const drawing = relsOf(s.part).find((r) => r.type === REL_DRAWING);
			if (!drawing) continue;
			const sheetPath = `xl/worksheets/sheet${i + 1}.xml`;
			const sheetXml = outText(sheetPath);
			if (!sheetXml || /<drawing\b/.test(sheetXml)) continue;
			copy(drawing.target);
			// The sheet points at its drawing, in the place the schema gives it.
			const relsPath = `xl/worksheets/_rels/sheet${i + 1}.xml.rels`;
			let rels = outText(relsPath) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
			let n = 1;
			while (rels.includes(`Id="rIdIngotDrawing${n}"`)) n++;
			const rid = `rIdIngotDrawing${n}`;
			const target = drawing.target.replace(/^xl\//, "../");
			rels = rels.replace("</Relationships>", `<Relationship Id="${rid}" Type="${REL_DRAWING}" Target="${target}"/></Relationships>`);
			put(relsPath, new TextEncoder().encode(rels));
			const el = `<drawing r:id="${rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>`;
			const after = /<(legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/.exec(sheetXml);
			put(sheetPath, new TextEncoder().encode(after ? sheetXml.slice(0, after.index) + el + sheetXml.slice(after.index) : sheetXml.replace(/<\/worksheet>\s*$/, `${el}</worksheet>`)));
			added++;
		}
		if (!added) return xlsx;
		let types = outText("[Content_Types].xml");
		if (types) {
			for (const p of copied) {
				const ct = PART_TYPES.find(([re]) => re.test(p))?.[1];
				if (ct && !types.includes(`PartName="/${p}"`)) types = types.replace("</Types>", `<Override PartName="/${p}" ContentType="${ct}"/></Types>`);
				const ext = /\.([a-z0-9]+)$/i.exec(p)?.[1]?.toLowerCase();
				if (!ct && ext && MEDIA_TYPES[ext] && !new RegExp(`Extension="${ext}"`, "i").test(types)) types = types.replace("<Override", `<Default Extension="${ext}" ContentType="${MEDIA_TYPES[ext]}"/><Override`);
			}
			put("[Content_Types].xml", new TextEncoder().encode(types));
		}
		return Uint8Array.from(CFB.write(out, { fileType: "zip", type: "array", compression: true }));
	} catch {
		// Like the look, the drawings are a nicety: without them the workbook still shows.
		return xlsx;
	}
}

/** The .xlsx SheetJS wrote from an .xlsb file, with the fonts, fills, borders and alignment of its cells added, and its sheets' view and page setup. */
function withXlsbLooks(xlsx: Uint8Array, xlsb: Uint8Array, sheetCount: number): Uint8Array {
	try {
		const book = CFB.read(xlsb, { type: "array" });
		const part = (path: string) => {
			const e = CFB.find(book, `/${path.replace(/^\//, "")}`);
			return e?.content ? Uint8Array.from(e.content) : null;
		};
		const stylesBin = part("xl/styles.bin"), workbookBin = part("xl/workbook.bin"), rels = part("xl/_rels/workbook.bin.rels");
		if (!workbookBin || !rels) return xlsx;
		const sheets = xlsbSheets(workbookBin, new TextDecoder().decode(rels));
		if (sheets.length !== sheetCount) return xlsx;
		const bins = sheets.map((s) => part(s.part));
		if (bins.some((b) => !b)) return xlsx;
		const looks = stylesBin && attempt(() => xlsbLooks(stylesBin, bins as Uint8Array[]));
		const read = attempt(() => readXlsbPages(bins as Uint8Array[], part("xl/sharedStrings.bin"), stylesBin));
		return mergeLooks(xlsx, looks, sheetCount, read && read.pages, read?.fonts);
	} catch {
		return xlsx;
	}
}

/** An .xls workbook as .xlsx bytes: values, formulas, number formats, merges, column widths, comments, hidden sheets and names. */
export function xlsToXlsx(bytes: Uint8Array, key?: XlsKey): Uint8Array {
	const compound = isCompoundFile(bytes);
	let stream: Uint8Array | null = null;
	if (compound && isLockedXls(bytes)) {
		if (!key) throw new XlsLocked("This .xls workbook is password-protected. Open it to type its password.");
		// Decrypted in place, then read as if it never was encrypted.
		const streams = readCompound(bytes);
		const w = workbookStream(streams)!;
		stream = decryptXlsStream(w.stream, key);
		streams.set(w.name, stream);
		bytes = writeCompound(streams);
	}
	// Excel 2.x-4.x saved bare BIFF records, starting with a BOF record (09 00, 09 02, 09 04).
	const bare = bytes.length > 4 && bytes[0] === 0x09 && (bytes[1] === 0x00 || bytes[1] === 0x02 || bytes[1] === 0x04);
	if (!compound && !bare) throw new XlsError("The file isn't an Excel .xls workbook, or it's damaged.");
	useSafeZlib();
	if (compound) checkChains(bytes);
	checkRecords(bytes);
	let wb: WorkBook;
	try {
		const plain = compound ? stream ?? workbookOf(bytes) : null, marked = plain && markLinks(plain);
		if (marked) {
			const streams = readCompound(bytes), w = workbookStream(streams);
			if (w) {
				streams.set(w.name, marked);
				bytes = writeCompound(streams);
			}
		}
		wb = quietly(() => read(bytes, { type: "array", cellFormula: true, cellNF: true, cellDates: false, cellStyles: true, sheetStubs: false, WTF: false }));
	} catch (e) {
		const message = e instanceof Error ? e.message : String(e);
		if (/password|encrypt/i.test(message)) throw new XlsError("This .xls workbook is encrypted in a way Ingot can't open. Open it in Excel or LibreOffice and save it as .xlsx.");
		throw damaged();
	}
	if (!wb.SheetNames.length) throw damaged("it has no sheets");
	fixSheetNames(wb);
	fixNames(wb);
	fixTheme(wb);
	fixProps(wb);
	const book = compound ? stream ?? workbookOf(bytes) : null, looks = book && attempt(() => readXlsLooks(book));
	if (book && looks?.xls) addEmptyLinks(wb, book, looks.xls.starts);
	let cells = 0;
	for (const name of wb.SheetNames) {
		const sheet = wb.Sheets[name];
		if (sheet) cells += fixSheet(sheet);
		if (cells > MAX_CELLS) throw new XlsError("The workbook is too big for Ingot to show.");
	}
	try {
		const out = new Uint8Array(quietly(() => write(wb, { type: "array", bookType: "xlsx", compression: true, cellStyles: true }) as ArrayBuffer));
		if (!compound) return out;
		return withXlsDrawings(withRules(withLooks(out, book, looks, wb.SheetNames.length), book, wb.SheetNames), book, wb.SheetNames);
	} catch {
		throw damaged();
	}
}
