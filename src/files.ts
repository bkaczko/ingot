// Reads and writes the files Ingot opens. Everything inside Ingot works on .xlsx bytes; a .csv or .tsv file is turned
// into a one-sheet workbook as it's read and back into CSV as it's saved.
import JSZip from "jszip";
import { Notice, TAbstractFile, TFile, Vault } from "obsidian";
import { CalcClient } from "./calc-client";
import { CsvStyle, CsvWidths, FormulaValues, csvFormulas, csvSheetName, csvToXlsx, csvWidths, decodeCsv, encodeCsv, parseCsv, saveCsv, sniff } from "./csv";
import { isCompoundFile, readCompound } from "./crypt/cfb";
import { DEFAULT_PASSWORD, UnsupportedEncryption, WorkbookKey, WrongPassword, decryptWorkbook, encryptWorkbook, isEncryptedWorkbook, newKey } from "./crypt/office";
import { readWorkbook } from "./xlsx";
import { OdsError, fodsToOds, isFods, isOds, odsToFods, odsToXlsx } from "./ods";
import { OdsKey, decryptOds, encryptOds, isEncryptedOds, lockOds, newOdsKey, unlockOds } from "./crypt/odf";
import type { Shift } from "./refs";
import { XlsError, defaultXlsKey, isLockedXls, unlockXls, xlsToXlsx, xlsbToXlsx } from "./xls";
import type { XlsKey } from "./crypt/biff";
import { parseXml, serializeXml } from "./xml";
import { saveOds } from "./ods-write";


/** Workbooks, opened and saved as they are. An .xlsm file's macros are kept but never run. */
export const WORKBOOK_EXTENSIONS = ["xlsx", "xlsm", "xltx", "xltm"];
/** Text files, read into a one-sheet workbook and saved back as text. */
export const CSV_EXTENSIONS = ["csv", "tsv"];
/** OpenDocument spreadsheets (LibreOffice, Google Sheets' download): read as a workbook, and their changes written back into the file. */
export const ODS_EXTENSIONS = ["ods", "fods"];
/** Old Excel workbooks (Excel 97-2003 and earlier), shown but not saved: "Convert to .xlsx" to edit. */
export const XLS_EXTENSIONS = ["xls"];
/** Excel binary workbooks, also shown but not saved. */
export const OTHER_READ_ONLY = ["xlsb"];
/** Files Ingot shows but doesn't save. */
export const READ_ONLY_EXTENSIONS = [...XLS_EXTENSIONS, ...OTHER_READ_ONLY];
export const SHEET_EXTENSIONS = [...WORKBOOK_EXTENSIONS, ...CSV_EXTENSIONS, ...ODS_EXTENSIONS, ...READ_ONLY_EXTENSIONS];

/** A file Ingot opens: a workbook or a CSV file. */
export function isSheetFile(f: TAbstractFile | null | undefined): f is TFile {
	return f instanceof TFile && SHEET_EXTENSIONS.includes(f.extension.toLowerCase());
}

/** Text that names a spreadsheet file, which a link to a cell in one always does. */
export const LINKED = new RegExp(`\\.(?:${SHEET_EXTENSIONS.join("|")})\\b`, "i");

export const isSheetPath = (path: string): boolean => SHEET_EXTENSIONS.includes(path.slice(path.lastIndexOf(".") + 1).toLowerCase());

export const isCsv = (file: TFile): boolean => CSV_EXTENSIONS.includes(file.extension.toLowerCase());

/** An .ods file, which Ingot saves cell by cell into the file as it is. */
export const isOdsFile = (file: TFile): boolean => ODS_EXTENSIONS.includes(file.extension.toLowerCase());

/** A file Ingot shows but can't save (an .xls file). */
export const isReadOnly = (file: TFile): boolean => READ_ONLY_EXTENSIONS.includes(file.extension.toLowerCase());

/** Saving a file Ingot only shows. */
export class ReadOnlyFile extends Error {
	constructor(extension: string) {
		super(`Ingot can't save .${extension.toLowerCase()} files. Convert it to .xlsx (in the file's menu) to edit it.`);
	}
}

/** The workspace event for a password-protected workbook just unlocked, with its file. */
export const UNLOCKED = "ingot:unlocked";

/** A password-protected workbook that hasn't been unlocked this session. */
export class Locked extends Error {
	constructor() {
		super("This workbook is password-protected. Open it to type its password.");
	}
}

/**
 * The keys for the password-protected workbooks unlocked this session, to read them and save them encrypted again.
 * They're kept only in memory, until Obsidian or Ingot is closed; the password itself is never kept.
 */
const keys = new WeakMap<TFile, WorkbookKey>();

/** The keys for the password-protected .ods files unlocked this session, which their changes are saved with. */
const odsKeys = new WeakMap<TFile, OdsKey>();

/** .ods files last read or saved with a password. */
const odsLocked = new WeakSet<TFile>();
/** .ods files given a new password (or with "" none) that hasn't been saved yet. */
const odsPassword = new WeakMap<TFile, string>();

/** A password-protected .ods file's bytes as a plain .ods file, if it's been unlocked; as they are if it has no password. */
async function plainOds(file: TFile, bytes: Uint8Array): Promise<Uint8Array> {
	if (!await isEncryptedOds(bytes)) return bytes;
	const key = odsKeys.get(file);
	if (!key) throw new Locked();
	try {
		return await decryptOds(bytes, key);
	} catch (e) {
		// Saved elsewhere with another password.
		if (e instanceof WrongPassword) {
			odsKeys.delete(file);
			throw new Locked();
		}
		throw e;
	}
}

/** The keys for the password-protected .xls workbooks unlocked this session (shown only, so never saved with). */
const xlsKeys = new WeakMap<TFile, XlsKey>();

/** Unlocks a password-protected workbook for this session. Throws WrongPassword if the password doesn't open it. */
export async function unlockSheetFile(vault: Vault, file: TFile, password: string): Promise<void> {
	const bytes = new Uint8Array(await vault.readBinary(file));
	if (XLS_EXTENSIONS.includes(file.extension.toLowerCase())) {
		xlsKeys.set(file, unlockXls(bytes, password));
		return;
	}
	if (isOdsFile(file)) {
		odsKeys.set(file, await unlockOds(bytes, password));
		return;
	}
	const { key } = await decryptWorkbook(bytes, password);
	keys.set(file, key);
}

/** A password-protected .xls file's bytes as .xlsx, with the key it was unlocked with (or Excel's no-password default). */
function lockedXls(file: TFile, bytes: Uint8Array): Uint8Array {
	let key = xlsKeys.get(file);
	if (!key && notDefault.get(file) !== version(file)) {
		key = defaultXlsKey(bytes) ?? undefined;
		if (key) xlsKeys.set(file, key);
		else notDefault.set(file, version(file));
	}
	if (!key) throw new Locked();
	try {
		return xlsToXlsx(bytes, key);
	} catch (e) {
		// Changed elsewhere with another password.
		if (e instanceof WrongPassword) {
			xlsKeys.delete(file);
			throw new Locked();
		}
		throw e;
	}
}

/** Workbooks that are encrypted only with Excel's no-password default, which open without asking. */
const unasked = new WeakSet<WorkbookKey>();

/** Whether opening the workbook asks for a password (not one that's only protected from changes). */
export const hasPassword = (file: TFile): boolean => {
	if (isOdsFile(file)) return odsLocked.has(file);
	const key = keys.get(file);
	return !!key && !unasked.has(key);
};

/** Workbooks whose password was just removed: the next save writes them unencrypted. */
const unprotecting = new WeakSet<TFile>();
/** Workbooks given a new password that hasn't been saved yet. */
const settingPassword = new WeakSet<TFile>();

/**
 * Sets the password the workbook is saved with from now on, or with "" none. Takes effect when it's next saved; the
 * workbook must be readable (unlocked) first. Returns what puts the old password back, should that save fail.
 */
export function setSavePassword(file: TFile, password: string): () => void {
	if (isOdsFile(file)) {
		// The key is made when the file is saved: it takes a moment.
		odsPassword.set(file, password);
		return () => odsPassword.delete(file);
	}
	const was = keys.get(file);
	const undo = () => {
		if (was) keys.set(file, was);
		else keys.delete(file);
		unprotecting.delete(file);
		settingPassword.delete(file);
	};
	if (password) {
		keys.set(file, newKey(password, keys.get(file)?.streams ?? new Map<string, Uint8Array>()));
		unprotecting.delete(file);
		settingPassword.add(file);
	} else {
		keys.delete(file);
		unprotecting.add(file);
	}
	return undo;
}

/** Locked workbooks that Excel's no-password default didn't open, as they were then, so it isn't tried on every read. */
const notDefault = new WeakMap<TFile, string>();
const version = (file: TFile) => `${file.stat.mtime}:${file.stat.size}`;

/** The workbook's .xlsx bytes, decrypted if it's password-protected and has been unlocked. */
/** How many times Ingot has started saving each workbook, so a read can tell it was overtaken by a save. */
const saves = new WeakMap<TFile, number>();

async function readWorkbookFile(vault: Vault, file: TFile): Promise<Uint8Array> {
	// The file's modified time can update only later (on phones), so Ingot counts its own saves.
	const was = saves.get(file) ?? 0;
	const bytes = new Uint8Array(await vault.readBinary(file));
	if (!isCompoundFile(bytes)) {
		// Its password was removed elsewhere (Excel, or an older copy put back), so it isn't saved with one again; unless
		// Ingot is about to save it with a new one, or has just saved it with one since these bytes were read.
		if (!settingPassword.has(file) && (saves.get(file) ?? 0) === was) keys.delete(file);
		return bytes;
	}
	if (!isEncryptedWorkbook(readCompound(bytes))) throw new Error("This is an old .xls workbook named .xlsx. Rename it to .xls and Ingot will show it.");
	// A workbook that's encrypted but asks for no password (one that's only protected from changes) opens as Excel opens it.
	const tried = keys.get(file);
	const secrets = [tried, notDefault.get(file) === version(file) ? undefined : DEFAULT_PASSWORD];
	for (const secret of secrets) {
		if (!secret) continue;
		try {
			const { xlsx, key } = await decryptWorkbook(bytes, secret);
			if (secret === DEFAULT_PASSWORD || unasked.has(secret as WorkbookKey)) unasked.add(key);
			// Unless it was unlocked again while this was being read.
			if (keys.get(file) === tried) keys.set(file, key);
			return xlsx;
		} catch (e) {
			if (!(e instanceof WrongPassword)) throw e;
			// Hashing the password takes a moment, which every read of the file would otherwise spend again.
			if (secret === DEFAULT_PASSWORD) notDefault.set(file, version(file));
		}
	}
	// Changed elsewhere with another password, or not unlocked yet; a password typed meanwhile is kept.
	if (keys.get(file) === tried) keys.delete(file);
	throw new Locked();
}

/** The file as .xlsx bytes. */
export async function readSheetFile(vault: Vault, file: TFile, marks = true): Promise<Uint8Array> {
	if (isReadOnly(file) || isOdsFile(file)) {
		const bytes = new Uint8Array(await vault.readBinary(file));
		try {
			const ext = file.extension.toLowerCase();
			if (XLS_EXTENSIONS.includes(ext)) return isLockedXls(bytes) ? lockedXls(file, bytes) : xlsToXlsx(bytes);
			// A password-protected .xlsb is encrypted as an .xlsx is, and unlocked the same way.
			if (ext === "xlsb") return xlsbToXlsx(isCompoundFile(bytes) ? await readWorkbookFile(vault, file) : bytes);
			if (ext !== "fods") {
				if (await isEncryptedOds(bytes)) odsLocked.add(file);
				else odsLocked.delete(file);
			}
			return await odsToXlsx(ext === "fods" ? await fodsToOds(bytes) : await plainOds(file, bytes), parseXml);
		} catch (e) {
			throw e instanceof OdsError || e instanceof XlsError || e instanceof Locked || e instanceof UnsupportedEncryption ? e : new Error(e instanceof Error && e.message ? `The file is damaged: ${e.message}` : "The file is damaged.");
		}
	}
	if (!isCsv(file)) return readWorkbookFile(vault, file);
	const text = decodeCsv(new Uint8Array(await vault.readBinary(file))).text;
	const rows = parseCsv(text, sniff(text, file.extension).delimiter);
	const name = csvSheetName(file.basename);
	const bytes = await csvToXlsx(rows, name, undefined, marks);
	const formulas = csvFormulas(rows);
	return formulas.length ? csvToXlsx(rows, name, await calculate(bytes, name, formulas), marks) : bytes;
}

export async function csvStyle(vault: Vault, file: TFile): Promise<CsvStyle> {
	const { text, encoding } = decodeCsv(new Uint8Array(await vault.readBinary(file)));
	return { dialect: sniff(text, file.extension), encoding };
}

/** Saves .xlsx bytes to the file, as CSV text for a CSV file, in its style. `fit` adjusts how wide its rows are. */
export async function writeSheetFile(vault: Vault, file: TFile, bytes: Uint8Array, style?: CsvStyle, fit?: (widths: CsvWidths) => CsvWidths, shift?: Shift): Promise<void> {
	if (isReadOnly(file)) throw new ReadOnlyFile(file.extension);
	if (isOdsFile(file)) {
		// Undo puts back an .ods file as it was; anything else is its .xlsx copy, with the changes to save into it.
		const was = new Uint8Array(await vault.readBinary(file));
		let key = odsKeys.get(file);
		const password = odsPassword.get(file);
		const locked = await isEncryptedOds(was);
		let ods: Uint8Array;
		if (isFods(bytes) || isFods(was)) {
			// A flat file (which has no password): saved as an .ods package would be, then flat again.
			ods = isFods(bytes) ? bytes : await odsToFods(await saveOds(await fodsToOds(was), bytes, parseXml, serializeXml, shift), parseXml, serializeXml);
		} else {
			// The file as it's to be, without a password: a version put back by undo, or the changes saved into it.
			const plain = await isOds(bytes) ? await plainOds(file, bytes) : await saveOds(await plainOds(file, was), bytes, parseXml, serializeXml, shift);
			if (password !== undefined) {
				// A new password, saved as LibreOffice saves one; or none.
				if (password) key = await newOdsKey(password, key);
				ods = password ? await lockOds(plain, key!) : plain;
			} else if (locked) {
				// Saved with the password it has, encrypted as it was; undo keeps the password the file has now.
				if (!key) throw new Locked();
				ods = key.fresh ? await lockOds(plain, key) : await encryptOds(plain, was, key);
			} else ods = plain;
		}
		// The new key is in place before the file changes, so the read that follows opens it.
		const hadKey = odsKeys.get(file), hadLock = odsLocked.has(file);
		if (password !== undefined) {
			if (password) {
				odsKeys.set(file, key!);
				odsLocked.add(file);
			} else odsLocked.delete(file);
		}
		saves.set(file, (saves.get(file) ?? 0) + 1);
		try {
			await vault.modifyBinary(file, toArrayBuffer(ods));
		} catch (e) {
			if (hadKey) odsKeys.set(file, hadKey);
			else odsKeys.delete(file);
			if (hadLock) odsLocked.add(file);
			else odsLocked.delete(file);
			throw e;
		}
		odsPassword.delete(file);
		return;
	}
	if (!isCsv(file)) {
		const key = keys.get(file);
		if (key) bytes = await encryptWorkbook(bytes, key);
		// Never saves a password-protected workbook without its password, unless the password was just removed.
		else if (!unprotecting.has(file) && isCompoundFile(new Uint8Array(await vault.readBinary(file)))) throw new Locked();
		saves.set(file, (saves.get(file) ?? 0) + 1);
		await vault.modifyBinary(file, toArrayBuffer(bytes));
		unprotecting.delete(file);
		settingPassword.delete(file);
		return;
	}
	const { dialect, encoding } = style ?? await csvStyle(vault, file);
	const widths = await csvWidths(bytes, parseXml);
	const was = decodeCsv(new Uint8Array(await vault.readBinary(file))).text;
	const csv = saveCsv(await readWorkbook(bytes, parseXml), dialect, file.extension, fit ? fit(widths) : widths, was);
	let out: Uint8Array;
	try {
		out = encodeCsv(csv, encoding);
	} catch {
		// Text the file's old encoding (Windows-1252) can't hold: saved as UTF-8 with the mark Excel looks for, so Excel
		// and other apps still read every character, rather than turning some into "?" as Excel would.
		out = encodeCsv(csv.startsWith("\uFEFF") ? csv : `\uFEFF${csv}`, "utf-8");
		new Notice(`${file.name} is now saved as UTF-8, so that every character you typed is kept.`);
	}
	await vault.modifyBinary(file, toArrayBuffer(out));
}

/** Saves a copy of a CSV, .ods or .xls file as a workbook beside it ("people.xlsx", or "people 2.xlsx" if that's taken), which can keep formatting. */
export async function convertToXlsx(vault: Vault, file: TFile): Promise<TFile> {
	const zip = await JSZip.loadAsync(await readSheetFile(vault, file, false));
	const bytes = await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
	const dir = file.parent && !file.parent.isRoot() ? `${file.parent.path}/` : "";
	let path = `${dir}${file.basename}.xlsx`;
	for (let n = 2; vault.getAbstractFileByPath(path); n++) path = `${dir}${file.basename} ${n}.xlsx`;
	return vault.createBinary(path, toArrayBuffer(bytes));
}

const toArrayBuffer = (b: Uint8Array) => b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;

/** The values of a CSV file's formulas (=SUM(A1:A3) typed in a cell), which a CSV file doesn't store. */
async function calculate(bytes: Uint8Array, sheet: string, formulas: { ref: string; input: string }[]): Promise<FormulaValues> {
	const values: FormulaValues = new Map();
	const client = new CalcClient();
	try {
		await client.load(await readWorkbook(bytes, parseXml));
		const r = await client.set(sheet, formulas);
		formulas.forEach(({ ref }, i) => {
			const v = r.values?.[i];
			if (v) values.set(ref, v);
		});
	} catch {
		// Shown as not calculated yet.
	} finally {
		client.terminate();
	}
	return values;
}
