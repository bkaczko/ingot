// .csv and .tsv files. Ingot edits a workbook, so a CSV file is read into a one-sheet workbook in memory, and each save
// writes the sheet's values back as CSV in the file's own style: its delimiter, line endings and byte order mark. A
// value nobody changed is written back as the same text it was read from.
import JSZip from "jszip";
import { fromFileFormula, toFileFormula } from "./calc";
import { CellValue, Workbook, indexToCol } from "./xlsx";

export interface Dialect {
	delimiter: string;
	newline: string;
	bom: boolean;
	trailingNewline: boolean;
}

/** How a CSV file is written, worked out from its text. */
export function sniff(text: string, extension: string): Dialect {
	const bom = text.startsWith("﻿");
	const body = bom ? text.slice(1) : text;
	const newline = /\r\n/.test(body) ? "\r\n" : /\r(?!\n)/.test(body) && !body.includes("\n") ? "\r" : "\n";
	const trailingNewline = /[\r\n]$/.test(body) || body === "";
	let delimiter = extension.toLowerCase() === "tsv" ? "\t" : ",";
	if (extension.toLowerCase() !== "tsv") {
		// The delimiter is whichever of these appears the same, non-zero number of times on the most of the first lines.
		const lines = splitRecords(body.slice(0, 64 * 1024)).slice(0, 20).filter((l) => l.length);
		let best = 0;
		for (const d of [",", ";", "\t", "|"]) {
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
	if (field !== "" || row.length) {
		row.push(field);
		rows.push(row);
	}
	return rows;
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

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
	// Control characters XML can't hold, written as Excel does: _x0001_.
	.replace(/[^\t\n\r\u0020-\uFFFF]/gu, (c) => (c.length > 1 ? c : `_x${c.charCodeAt(0).toString(16).padStart(4, "0").toUpperCase()}_`));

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

/** A one-sheet .xlsx workbook holding a CSV file's rows. */
export async function csvToXlsx(rows: string[][], sheetName: string, values: FormulaValues = new Map()): Promise<Uint8Array> {
	const decimals = new Map<number, number>();
	const parts: string[] = [];
	let maxCol = 0;
	rows.forEach((row, r) => {
		const cells: string[] = [];
		row.forEach((field, c) => {
			const cell = csvCell(field);
			if (!cell) return;
			const ref = `${indexToCol(c + 1)}${r + 1}`;
			maxCol = Math.max(maxCol, c + 1);
			if (cell.kind === "text") cells.push(`<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(cell.text)}</t></is></c>`);
			else if (cell.kind === "number") {
				let s = "";
				if (cell.decimals) {
					if (!decimals.has(cell.decimals)) decimals.set(cell.decimals, decimals.size + 1);
					s = ` s="${decimals.get(cell.decimals)}"`;
				}
				cells.push(`<c r="${ref}"${s}><v>${cell.value}</v></c>`);
			} else {
				const v = values.get(ref);
				const f = `<f>${esc(toFileFormula(cell.formula))}</f>`;
				if (!v || v.value === null) cells.push(`<c r="${ref}">${f}</c>`);
				else if (v.isError) cells.push(`<c r="${ref}" t="e">${f}<v>${esc(String(v.value))}</v></c>`);
				else if (typeof v.value === "number") cells.push(`<c r="${ref}">${f}<v>${v.value}</v></c>`);
				else if (typeof v.value === "boolean") cells.push(`<c r="${ref}" t="b">${f}<v>${v.value ? 1 : 0}</v></c>`);
				else cells.push(`<c r="${ref}" t="str">${f}<v>${esc(v.value)}</v></c>`);
			}
		});
		if (cells.length) parts.push(`<row r="${r + 1}">${cells.join("")}</row>`);
	});
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const pkg = "http://schemas.openxmlformats.org/package/2006/relationships";
	const ct = "application/vnd.openxmlformats-officedocument.spreadsheetml";
	const numFmts = [...decimals].map(([d, i]) => `<numFmt numFmtId="${163 + i}" formatCode="0.${"0".repeat(d)}"/>`).join("");
	const xfs = [...decimals].map(([, i]) => `<xf numFmtId="${163 + i}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`).join("");
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${ct}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${ct}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${ct}.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="${esc(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${pkg}"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${main}">${numFmts ? `<numFmts count="${decimals.size}">${numFmts}</numFmts>` : ""}<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${decimals.size + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xfs}</cellXfs></styleSheet>`);
	const dim = parts.length ? `<dimension ref="A1:${indexToCol(Math.max(1, maxCol))}${rows.length}"/>` : "";
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${main}">${dim}<sheetData>${parts.join("")}</sheetData></worksheet>`);
	return zip.generateAsync({ type: "uint8array", compression: "STORE" });
}

/** The first sheet of a workbook as CSV text in the given style. */
export function workbookToCsv(wb: Workbook, d: Dialect): string {
	const sheet = wb.sheets[0];
	const lines: string[] = [];
	if (sheet) {
		for (let r = 1; r <= sheet.rows; r++) {
			const fields: string[] = [];
			for (let c = 1; c <= sheet.cols; c++) {
				const cell = sheet.cells.get(`${indexToCol(c)}${r}`);
				let text = "";
				if (cell?.formula) text = `=${fromFileFormula(cell.formula)}`;
				else if (cell && typeof cell.value === "number") {
					const fmt = cell.style !== undefined ? wb.styles?.[cell.style]?.fmt ?? "General" : "General";
					text = fmt === "General" ? String(cell.value) : cell.text;
				} else if (cell && typeof cell.value === "boolean") text = cell.value ? "TRUE" : "FALSE";
				else if (cell?.value !== null && cell?.value !== undefined) text = String(cell.value);
				fields.push(quote(text, d.delimiter));
			}
			lines.push(fields.join(d.delimiter));
		}
	}
	return (d.bom ? "﻿" : "") + lines.join(d.newline) + (d.trailingNewline && lines.length ? d.newline : "");
}

function quote(field: string, delimiter: string): string {
	return field.includes(delimiter) || field.includes("\"") || field.includes("\n") || field.includes("\r") ? `"${field.replace(/"/g, "\"\"")}"` : field;
}

/** Windows-1252's characters in 0x80–0x9F; the rest of its first 256 are the same as Unicode's. */
const CP1252 = "\u20AC\u0081\u201A\u0192\u201E\u2026\u2020\u2021\u02C6\u2030\u0160\u2039\u0152\u008D\u017D\u008F\u0090\u2018\u2019\u201C\u201D\u2022\u2013\u2014\u02DC\u2122\u0161\u203A\u0153\u009D\u017E\u0178";

/**
 * A CSV file's text, keeping its byte order mark. Most are UTF-8; one that isn't is read as Windows-1252, the usual
 * encoding of CSV files saved by Excel on Windows, and saved the same way.
 */
export function decodeCsv(bytes: Uint8Array): { text: string; encoding: "utf-8" | "windows-1252" } {
	try {
		return { text: new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes), encoding: "utf-8" };
	} catch {
		let text = "";
		for (const b of bytes) text += b >= 0x80 && b < 0xa0 ? CP1252[b - 0x80]! : String.fromCharCode(b);
		return { text, encoding: "windows-1252" };
	}
}

export function encodeCsv(text: string, encoding: "utf-8" | "windows-1252"): Uint8Array {
	if (encoding === "utf-8") return new TextEncoder().encode(text);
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
