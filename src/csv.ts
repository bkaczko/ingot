// .csv and .tsv files. Ingot edits a workbook, so a CSV file is read into a one-sheet workbook in memory, and each save
// writes the sheet's values back as CSV in the file's own style: its delimiter, line endings and byte order mark. A
// value nobody changed is written back as the same text it was read from.
import JSZip from "jszip";
import { fromFileFormula, toFileFormula } from "./file-formula";
import type { Shift } from "./refs";
import { CellValue, ParseXml, Workbook, escapeText, indexToCol, parseA1 } from "./xlsx";

export interface Dialect {
	delimiter: string;
	newline: string;
	bom: boolean;
	trailingNewline: boolean;
}

/** How a CSV file is written, and in which encoding. */
export interface CsvStyle {
	dialect: Dialect;
	encoding: CsvEncoding;
}

const DELIMITERS = [",", ";", "\t", "|"];

/** How a CSV file is written, worked out from its text. */
export function sniff(text: string, extension: string): Dialect {
	const bom = text.startsWith("﻿");
	const body = bom ? text.slice(1) : text;
	// Line breaks inside quotes are part of a field, and may differ from the ones between rows.
	const unquoted = body.replace(/"[^"]*"/g, "");
	const ends = /[\r\n]/.test(unquoted) ? unquoted : body;
	const newline = /\r\n/.test(ends) ? "\r\n" : /\r(?!\n)/.test(ends) && !ends.includes("\n") ? "\r" : "\n";
	const trailingNewline = /[\r\n]$/.test(body) || body === "";
	let delimiter = extension.toLowerCase() === "tsv" ? "\t" : ",";
	if (extension.toLowerCase() !== "tsv") {
		// The delimiter is whichever of these appears the same, non-zero number of times on the most of the first lines.
		const lines = splitRecords(body.slice(0, 64 * 1024)).slice(0, 20).filter((l) => l.length);
		let best = 0;
		for (const d of DELIMITERS) {
			const counts = lines.map((l) => countOutsideQuotes(l, d));
			const first = counts[0] ?? 0;
			if (!first) continue;
			const score = counts.filter((n) => n === first).length * 1000 + first;
			if (score > best) {
				best = score;
				delimiter = d;
			}
		}
	}
	return { delimiter, newline, bom, trailingNewline };
}

/** The records of a CSV text, as raw lines (quoted line breaks kept inside their record). */
function splitRecords(text: string): string[] {
	const out: string[] = [];
	let quoted = false, start = 0;
	for (let i = 0; i < text.length; i++) {
		const ch = text[i];
		if (ch === "\"") quoted = !quoted;
		else if (!quoted && (ch === "\n" || ch === "\r")) {
			out.push(text.slice(start, i));
			if (ch === "\r" && text[i + 1] === "\n") i++;
			start = i + 1;
		}
	}
	if (start < text.length) out.push(text.slice(start));
	return out;
}

function countOutsideQuotes(line: string, d: string): number {
	let n = 0, quoted = false;
	for (const ch of line) {
		if (ch === "\"") quoted = !quoted;
		else if (!quoted && ch === d) n++;
	}
	return n;
}

/** Parses CSV text into rows of fields (RFC 4180: quoted fields may hold delimiters, quotes and line breaks). */
export function parseCsv(text: string, delimiter: string): string[][] {
	if (text.startsWith("﻿")) text = text.slice(1);
	const rows: string[][] = [];
	let row: string[] = [], field = "", quoted = false, i = 0;
	const n = text.length;
	while (i < n) {
		const ch = text[i]!;
		if (quoted) {
			if (ch === "\"") {
				if (text[i + 1] === "\"") { field += "\""; i += 2; continue; }
				quoted = false;
				i++;
				continue;
			}
			field += ch;
			i++;
			continue;
		}
		if (ch === "\"" && field === "") { quoted = true; i++; continue; }
		if (ch === delimiter) { row.push(field); field = ""; i++; continue; }
		if (ch === "\n" || ch === "\r") {
			row.push(field);
			rows.push(row);
			row = [];
			field = "";
			i += ch === "\r" && text[i + 1] === "\n" ? 2 : 1;
			continue;
		}
		field += ch;
		i++;
	}
	// A last line without a line break, be it only "" (an empty field in quotes).
	if (field !== "" || row.length || (n && !/[\r\n]$/.test(text))) {
		row.push(field);
		rows.push(row);
	}
	return rows;
}

/**
 * How a CSV file writes each of its fields, for keeping the ones nobody changed as they were ("quoted" though they needn't
 * be, or a formula in small letters): by place, or, for one that moved, by what it says when it's always written the same.
 */
export function rawFields(text: string, delimiter: string): (row: number, col: number, field: string) => string | undefined {
	const body = text.startsWith("\uFEFF") ? text.slice(1) : text;
	const rows = parseCsv(body, delimiter);
	const same = (a: string, b: string) => a === b || (a.startsWith("=") && b.startsWith("=") && fromFileFormula(toFileFormula(a.slice(1))) === b.slice(1));
	const raw: (string | undefined)[][] = [], written = new Map<string, string | null>();
	let i = 0;
	for (const row of rows) {
		const line: (string | undefined)[] = [];
		for (let c = 0; c < row.length; c++) {
			const start = i;
			// As parseCsv reads one: quotes open only where nothing came before them, and may open again after an empty "".
			let field = "", quoted = false;
			for (; i < body.length; i++) {
				const ch = body[i]!;
				if (quoted) {
					if (ch !== "\"") field += ch;
					else if (body[i + 1] === "\"") { field += ch; i++; } else quoted = false;
				} else if (ch === "\"" && field === "") quoted = true;
				else if (ch === delimiter || ch === "\n" || ch === "\r") break;
				else field += ch;
			}
			const was = body.slice(start, i);
			// A quote never closed would take in whatever is written after it, so that one is written afresh.
			if (quoted) {
				line.push(undefined);
				written.set(row[c]!, null);
				continue;
			}
			line.push(was);
			const key = row[c]!, had = written.get(key);
			written.set(key, had === undefined || had === was ? was : null);
			i += body[i] === "\r" && body[i + 1] === "\n" ? 2 : 1;
		}
		raw.push(line);
	}
	return (r, c, field) => {
		const was = rows[r - 1]?.[c - 1];
		if (was !== undefined && same(was, field)) return raw[r - 1]![c - 1];
		return written.get(field) ?? undefined;
	};
}

/** A CSV field as a cell: a number only when writing the number back gives the same text, so nothing is lost. */
export type CsvCell = { kind: "text"; text: string } | { kind: "number"; value: number; decimals: number } | { kind: "formula"; formula: string };

export function csvCell(field: string): CsvCell | null {
	if (field === "") return null;
	if (field.startsWith("=") && field.length > 1) return { kind: "formula", formula: field.slice(1) };
	if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(field)) {
		const value = Number(field);
		if (String(value) === field) return { kind: "number", value, decimals: 0 };
		// "1.50": a number shown with two decimals, as long as the digits survive.
		const decimals = field.includes(".") ? field.length - field.indexOf(".") - 1 : 0;
		if (decimals && decimals <= 15 && value.toFixed(decimals) === field) return { kind: "number", value, decimals };
	}
	return { kind: "text", text: field };
}

/** A sheet name from a file name, within Excel's rules: no []:*?/\ and at most 31 characters. */
export function csvSheetName(basename: string): string {
	const name = basename.replace(/[[\]:*?/\\]/g, "_").replace(/^'+|'+$/g, "").slice(0, 31).trim();
	return name || "Sheet1";
}

const xml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const esc = (s: string) => xml(escapeText(s));
/** A formula has no way to hold the characters XML can't, and nothing in it is escaped the way text is. */
// eslint-disable-next-line no-control-regex -- the characters XML can't hold
const escFormula = (s: string) => xml(s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, ""));

/** Formats that mark a CSV file's empty cells, which a workbook has no other way to keep: an empty field, and (one past it) the end of a row shorter than the others. */
const CSV_BLANK = 1;
const CSV_END = 2;
/** The format of a number written with some decimals ("1.50" has two); always the same one, so a copied cell's format stays right. */
const csvStyle = (decimals: number) => (decimals ? CSV_END + decimals : 0);
const MAX_DECIMALS = 15;

/** How wide a CSV file's rows are, and how many there are, from the marks left in its workbook. */
export interface CsvWidths {
	/** The last row with an empty field: empty rows at the end have nothing else to show they're there. */
	rows: number;
	cols: number;
	/** Rows shorter than the rest, by number. */
	short: Map<number, number>;
}

/** Leaves out the empty cells past the ones in `own`, the file as it was: typing far out fills the way there with empty cells, which go when it's cleared. */
export function withoutAdded(widths: CsvWidths, own: CsvWidths): CsvWidths {
	return { rows: Math.min(widths.rows, own.rows), cols: Math.min(widths.cols, own.cols), short: new Map([...widths.short, ...own.short]) };
}

/** Which rows are shorter than the rest once columns are inserted or deleted; a deleted column can take a row's mark with it. */
export function shiftShort(short: Map<number, number>, { at, count }: Shift): Map<number, number> {
	return new Map([...short].map(([row, len]) => [row, count > 0 ? (at <= len ? len + count : len) : len - Math.max(0, Math.min(len, at - count - 1) - at + 1)]));
}

export async function csvWidths(workbook: Uint8Array, parseXml: ParseXml): Promise<CsvWidths> {
	const out: CsvWidths = { rows: 0, cols: 0, short: new Map() };
	const sheetXml = await (await JSZip.loadAsync(workbook)).file("xl/worksheets/sheet1.xml")?.async("string");
	for (const c of sheetXml ? Array.from(parseXml(sheetXml).getElementsByTagNameNS("*", "c")) : []) {
		const p = parseA1(c.getAttribute("r") ?? "");
		const s = Number(c.getAttribute("s") ?? 0);
		if (!p || c.firstChild) continue;
		if (s === CSV_BLANK || s === CSV_END) out.rows = Math.max(out.rows, p.row);
		if (s === CSV_BLANK) out.cols = Math.max(out.cols, p.col);
		else if (s === CSV_END) out.short.set(p.row, p.col - 1);
	}
	return out;
}

/** Each formula's calculated value, by cell reference. */
export type FormulaValues = Map<string, { value: CellValue; isError: boolean }>;

/** The cells of a CSV text that hold formulas, for calculating them before the workbook is built. */
export function csvFormulas(rows: string[][]): { ref: string; input: string }[] {
	const out: { ref: string; input: string }[] = [];
	rows.forEach((row, r) => row.forEach((field, c) => {
		if (csvCell(field)?.kind === "formula") out.push({ ref: `${indexToCol(c + 1)}${r + 1}`, input: field });
	}));
	return out;
}

/** A one-sheet .xlsx workbook holding a CSV file's rows. `marks` keeps how wide each row is, for saving it as CSV again. */
export async function csvToXlsx(rows: string[][], sheetName: string, values: FormulaValues = new Map(), marks = true): Promise<Uint8Array> {
	const width = rows.reduce((w, r) => Math.max(w, r.length), 0);
	const parts: string[] = [];
	let maxCol = 0;
	rows.forEach((row, r) => {
		const cells: string[] = [];
		row.forEach((field, c) => {
			const cell = csvCell(field);
			const ref = `${indexToCol(c + 1)}${r + 1}`;
			if (!cell) {
				if (marks) cells.push(`<c r="${ref}" s="${CSV_BLANK}"/>`);
				return;
			}
			maxCol = Math.max(maxCol, c + 1);
			if (cell.kind === "text") cells.push(`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(cell.text)}</t></is></c>`);
			else if (cell.kind === "number") {
				const s = cell.decimals ? ` s="${csvStyle(cell.decimals)}"` : "";
				cells.push(`<c r="${ref}"${s}><v>${cell.value}</v></c>`);
			} else {
				const v = values.get(ref);
				const f = `<f>${escFormula(toFileFormula(cell.formula))}</f>`;
				if (!v || v.value === null) cells.push(`<c r="${ref}">${f}</c>`);
				else if (v.isError) cells.push(`<c r="${ref}" t="e">${f}<v>${esc(String(v.value))}</v></c>`);
				else if (typeof v.value === "number") cells.push(`<c r="${ref}">${f}<v>${v.value}</v></c>`);
				else if (typeof v.value === "boolean") cells.push(`<c r="${ref}" t="b">${f}<v>${v.value ? 1 : 0}</v></c>`);
				else cells.push(`<c r="${ref}" t="str">${f}<v>${esc(v.value)}</v></c>`);
			}
		});
		if (marks && row.length < width) cells.push(`<c r="${indexToCol(row.length + 1)}${r + 1}" s="${CSV_END}"/>`);
		if (cells.length) parts.push(`<row r="${r + 1}">${cells.join("")}</row>`);
	});
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
	const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
	const decimals = Array.from({ length: MAX_DECIMALS }, (_, i) => i + 1);
	const plain = `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`;
	const numFmts = decimals.map((d) => `<numFmt numFmtId="${163 + d}" formatCode="0.${"0".repeat(d)}"/>`).join("");
	// In the order CSV_BLANK, CSV_END and csvStyle number them.
	const xfs = plain + plain + decimals.map((d) => `<xf numFmtId="${163 + d}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join("");
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="${esc(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${main}"><numFmts count="${decimals.length}">${numFmts}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${decimals.length + 3}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xfs}</cellXfs></styleSheet>`);
	const dim = parts.length ? `<dimension ref="A1:${indexToCol(Math.max(1, maxCol))}${rows.length}"/>` : "";
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${main}">${dim}<sheetData>${parts.join("")}</sheetData></worksheet>`);
	return zip.generateAsync({ type: "uint8array", compression: "STORE" });
}

/** The first sheet of a workbook as CSV text in the given style. */
export function workbookToCsv(wb: Workbook, d: Dialect, widths: CsvWidths = { rows: 0, cols: 0, short: new Map() }, special = d.delimiter, raw?: ReturnType<typeof rawFields>): string {
	const sheet = wb.sheets[0];
	const lines: string[] = [];
	if (sheet) {
		const width = Math.max(sheet.cols, widths.cols);
		const rows = Math.max(sheet.rows, widths.rows);
		for (let r = 1; r <= rows; r++) {
			const fields: string[] = [];
			for (let c = 1; c <= width; c++) {
				const cell = sheet.cells.get(`${indexToCol(c)}${r}`);
				let text = "";
				if (cell?.formula) text = `=${fromFileFormula(cell.formula)}`;
				else if (cell && typeof cell.value === "number") {
					const fmt = cell.style !== undefined ? wb.styles?.[cell.style]?.fmt ?? "General" : "General";
					text = fmt === "General" ? String(cell.value) : cell.value.toFixed(fmt.split(".")[1]?.length ?? 0);
				} else if (cell && typeof cell.value === "boolean") text = cell.value ? "TRUE" : "FALSE";
				else if (cell?.value !== null && cell?.value !== undefined) text = String(cell.value);
				fields.push(raw?.(r, c, text) ?? quote(text, special));
			}
			// A row that was shorter than the others still is.
			const short = widths.short.get(r);
			if (short !== undefined) while (fields.length > short && /^(?:"")?$/.test(fields[fields.length - 1]!)) fields.pop();
			lines.push(fields.join(d.delimiter));
		}
	}
	return (d.bom ? "﻿" : "") + lines.join(d.newline) + (d.trailingNewline && lines.length ? d.newline : "");
}

/** The same, changed where it would be read back with another delimiter (one column left of a file with ";", holding "x,y"; a first row too short to show the delimiter). */
export function saveCsv(wb: Workbook, d: Dialect, extension: string, widths?: CsvWidths, was?: string): string {
	const fits = (text: string) => sniff(text, extension).delimiter === d.delimiter;
	for (const raw of was === undefined ? [undefined] : [rawFields(was, d.delimiter), undefined]) {
		const text = workbookToCsv(wb, d, widths, undefined, raw);
		if (fits(text)) return text;
	}
	const quoted = workbookToCsv(wb, d, widths, DELIMITERS.join(""));
	return fits(quoted) ? quoted : workbookToCsv(wb, d, widths && { ...widths, short: new Map() }, DELIMITERS.join(""));
}

/** Quotes a field that holds any of the `special` characters, a quote or a line break. */
function quote(field: string, special: string): string {
	return [...special, "\"", "\n", "\r"].some((ch) => field.includes(ch)) ? `"${field.replace(/"/g, "\"\"")}"` : field;
}

/** Windows-1252's characters in 0x80–0x9F; the rest of its first 256 are the same as Unicode's. */
const CP1252 = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

/**
 * A CSV file's text, keeping its byte order mark. Most are UTF-8; one that isn't is read as Windows-1252, the usual
 * encoding of CSV files saved by Excel on Windows, and saved the same way.
 */
export type CsvEncoding = "utf-8" | "windows-1252" | "utf-16le" | "utf-16be";

export function decodeCsv(bytes: Uint8Array): { text: string; encoding: CsvEncoding } {
	// Excel's "Unicode Text" and many database tools save UTF-16, always with its byte order mark.
	const utf16 = bytes[0] === 0xff && bytes[1] === 0xfe ? "utf-16le" : bytes[0] === 0xfe && bytes[1] === 0xff ? "utf-16be" : null;
	if (utf16) return { text: new TextDecoder(utf16, { ignoreBOM: true }).decode(bytes), encoding: utf16 };
	try {
		return { text: new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes), encoding: "utf-8" };
	} catch {
		let text = "";
		for (const b of bytes) text += b >= 0x80 && b < 0xa0 ? CP1252[b - 0x80]! : String.fromCharCode(b);
		return { text, encoding: "windows-1252" };
	}
}

export function encodeCsv(text: string, encoding: CsvEncoding): Uint8Array {
	if (encoding === "utf-8") return new TextEncoder().encode(text);
	if (encoding === "utf-16le" || encoding === "utf-16be") {
		const out = new Uint8Array(text.length * 2);
		const view = new DataView(out.buffer);
		for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), encoding === "utf-16le");
		return out;
	}
	const out = new Uint8Array(text.length);
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		const high = CP1252.indexOf(text[i]!);
		if (high >= 0) out[i] = 0x80 + high;
		else if (code < 256) out[i] = code;
		else throw new Error(`"${text[i]}" can't be saved in this file's encoding (Windows-1252).`);
	}
	return out;
}
