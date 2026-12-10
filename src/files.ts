// Reads and writes the files Ingot opens. Everything inside Ingot works on .xlsx bytes; a .csv or .tsv file is turned
// into a one-sheet workbook as it's read and back into CSV as it's saved.
import JSZip from "jszip";
import { TAbstractFile, TFile, Vault } from "obsidian";
import { CalcClient } from "./calc-client";
import { CsvStyle, CsvWidths, FormulaValues, csvFormulas, csvSheetName, csvToXlsx, csvWidths, decodeCsv, encodeCsv, parseCsv, saveCsv, sniff } from "./csv";
import { readWorkbook } from "./xlsx";
import { parseXml } from "./xml";


/** Workbooks, opened and saved as they are. An .xlsm file's macros are kept but never run. */
export const WORKBOOK_EXTENSIONS = ["xlsx", "xlsm"];
/** Text files, read into a one-sheet workbook and saved back as text. */
export const CSV_EXTENSIONS = ["csv", "tsv"];
export const SHEET_EXTENSIONS = [...WORKBOOK_EXTENSIONS, ...CSV_EXTENSIONS];

/** A file Ingot opens: a workbook or a CSV file. */
export function isSheetFile(f: TAbstractFile | null | undefined): f is TFile {
	return f instanceof TFile && SHEET_EXTENSIONS.includes(f.extension.toLowerCase());
}

export const isSheetPath = (path: string): boolean => SHEET_EXTENSIONS.includes(path.slice(path.lastIndexOf(".") + 1).toLowerCase());

export const isCsv = (file: TFile): boolean => CSV_EXTENSIONS.includes(file.extension.toLowerCase());

/** The file as .xlsx bytes. */
export async function readSheetFile(vault: Vault, file: TFile, marks = true): Promise<Uint8Array> {
	if (!isCsv(file)) return new Uint8Array(await vault.readBinary(file));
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
export async function writeSheetFile(vault: Vault, file: TFile, bytes: Uint8Array, style?: CsvStyle, fit?: (widths: CsvWidths) => CsvWidths): Promise<void> {
	if (!isCsv(file)) {
		await vault.modifyBinary(file, toArrayBuffer(bytes));
		return;
	}
	const { dialect, encoding } = style ?? await csvStyle(vault, file);
	const widths = await csvWidths(bytes, parseXml);
	const csv = saveCsv(await readWorkbook(bytes, parseXml), dialect, file.extension, fit ? fit(widths) : widths);
	await vault.modifyBinary(file, toArrayBuffer(encodeCsv(csv, encoding)));
}

/** Saves a copy of a CSV file as a workbook beside it ("people.xlsx", or "people 2.xlsx" if that's taken), which can keep formatting. */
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
