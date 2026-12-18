// Reads old Excel workbooks (.xls, Excel 97-2003 and earlier) with SheetJS and turns them into .xlsx bytes, which the
// rest of Ingot works on. Like .ods files, they're shown but not saved: "Convert to .xlsx" makes a copy to edit.
import { CFB as SheetCFB, read, utils, write, type CellObject, type WorkBook, type WorkSheet } from "xlsx";
import { Inflate } from "pako/lib/inflate";
import { deflateRaw } from "pako/lib/deflate";
import { isCompoundFile, readCompound, writeCompound } from "./crypt/cfb";
import { XlsKey, decryptXlsStream, filePass, xlsKey } from "./crypt/biff";
import { DEFAULT_PASSWORD } from "./crypt/office";
import { renameSheetRefs } from "./ods";
import { XlsLooks, addLooks, readXlsLooks } from "./xls-styles";
import { xlsbLooks, xlsbSheets } from "./xlsb-styles";
import { addRules, readXlsRules } from "./xls-rules";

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
interface Container { readonly kind?: "container" }
const CFB = SheetCFB as {
	read(data: Uint8Array, options: { type: "array" }): Container;
	find(container: Container, path: string): { content?: ArrayLike<number>; size?: number } | null;
	write(container: Container, options: { fileType: "zip"; type: "array"; compression: boolean }): ArrayLike<number>;
	utils: { use_zlib(zlib: unknown): void };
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
		const entry = CFB.find(container, "Workbook") ?? CFB.find(container, "Book");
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

/** The workbook stream of an .xls compound file, or null. */
function workbookOf(bytes: Uint8Array): Uint8Array | null {
	try {
		const container = CFB.read(bytes, { type: "array" });
		const entry = CFB.find(container, "Workbook") ?? CFB.find(container, "Book");
		return entry?.content ? Uint8Array.from(entry.content) : null;
	} catch {
		return null;
	}
}

/** The .xlsx SheetJS wrote, with the fonts, fills, borders and alignment of the .xls file's cells added. */
function withLooks(xlsx: Uint8Array, stream: Uint8Array | null, sheetCount: number): Uint8Array {
	const looks = stream ? readXlsLooks(stream) : null;
	return looks ? mergeLooks(xlsx, looks, sheetCount) : xlsx;
}

function mergeLooks(xlsx: Uint8Array, looks: XlsLooks, sheetCount: number): Uint8Array {
	try {
		return patchParts(xlsx, sheetCount, (styles, sheets) => addLooks(looks, styles, sheets));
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

/** Drops what Excel can't hold (cells past its last row or column), cuts over-long text, and fixes the sheet's extent and merges. */
function fixSheet(sheet: WorkSheet): number {
	let cells = 0, maxR = -1, maxC = -1;
	for (const key of Object.keys(sheet)) {
		if (key[0] === "!") continue;
		const at = utils.decode_cell(key);
		if (!(at.r >= 0 && at.r < MAX_ROWS && at.c >= 0 && at.c < MAX_COLS)) {
			delete sheet[key];
			continue;
		}
		const cell = sheet[key] as CellObject | undefined;
		if (cell && typeof cell.v === "string" && cell.v.length > MAX_TEXT) cell.v = cell.v.slice(0, MAX_TEXT);
		if (cell && typeof cell.f === "string" && cell.f.length > 8192) delete cell.f;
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
 * hidden sheets and names, as for an .xls file. Its fonts, fills and borders aren't read.
 */
export function xlsbToXlsx(bytes: Uint8Array): Uint8Array {
	if (isCompoundFile(bytes)) throw new XlsError("This .xlsb workbook is password-protected, which Ingot can't open. Open it in Excel and save it as .xlsx.");
	useSafeZlib();
	let wb: WorkBook;
	try {
		wb = quietly(() => read(bytes, { type: "array", cellFormula: true, cellNF: true, cellDates: false, cellStyles: true, sheetStubs: false, WTF: false }));
	} catch {
		throw damaged();
	}
	if (!wb.SheetNames.length) throw damaged("it has no sheets");
	fixSheetNames(wb);
	fixTheme(wb);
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
	return withXlsbLooks(xlsx, bytes, wb.SheetNames.length);
}

/** The .xlsx SheetJS wrote from an .xlsb file, with the fonts, fills, borders and alignment of its cells added. */
function withXlsbLooks(xlsx: Uint8Array, xlsb: Uint8Array, sheetCount: number): Uint8Array {
	try {
		const book = CFB.read(xlsb, { type: "array" });
		const part = (path: string) => {
			const e = CFB.find(book, `/${path.replace(/^\//, "")}`);
			return e?.content ? Uint8Array.from(e.content) : null;
		};
		const stylesBin = part("xl/styles.bin"), workbookBin = part("xl/workbook.bin"), rels = part("xl/_rels/workbook.bin.rels");
		if (!stylesBin || !workbookBin || !rels) return xlsx;
		const sheets = xlsbSheets(workbookBin, new TextDecoder().decode(rels));
		if (sheets.length !== sheetCount) return xlsx;
		const bins = sheets.map((s) => part(s.part));
		if (bins.some((b) => !b)) return xlsx;
		const looks = xlsbLooks(stylesBin, bins as Uint8Array[]);
		return looks ? mergeLooks(xlsx, looks, sheetCount) : xlsx;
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
	checkRecords(bytes);
	let wb: WorkBook;
	try {
		wb = quietly(() => read(bytes, { type: "array", cellFormula: true, cellNF: true, cellDates: false, cellStyles: true, sheetStubs: false, WTF: false }));
	} catch (e) {
		const message = e instanceof Error ? e.message : String(e);
		if (/password|encrypt/i.test(message)) throw new XlsError("This .xls workbook is encrypted in a way Ingot can't open. Open it in Excel or LibreOffice and save it as .xlsx.");
		throw damaged();
	}
	if (!wb.SheetNames.length) throw damaged("it has no sheets");
	fixSheetNames(wb);
	fixTheme(wb);
	let cells = 0;
	for (const name of wb.SheetNames) {
		const sheet = wb.Sheets[name];
		if (sheet) cells += fixSheet(sheet);
		if (cells > MAX_CELLS) throw new XlsError("The workbook is too big for Ingot to show.");
	}
	try {
		const out = new Uint8Array(quietly(() => write(wb, { type: "array", bookType: "xlsx", compression: true, cellStyles: true }) as ArrayBuffer));
		if (!compound) return out;
		const book = stream ?? workbookOf(bytes);
		return withRules(withLooks(out, book, wb.SheetNames.length), book, wb.SheetNames);
	} catch {
		throw damaged();
	}
}
