// Recalculates a workbook after an edit, using IronCalc (MIT/Apache-2.0) compiled to WebAssembly. IronCalc's browser
// build can't open .xlsx files, so the workbook Ingot already read is copied into it cell by cell.
import { Model, initSync } from "@ironcalc/wasm";
import wasm from "@ironcalc/wasm/wasm_bg.wasm";
import { CellValue, Workbook, parseA1 } from "./xlsx";
import type { CellEdit } from "./xlsx-write";

let ready = false;

function init(): void {
	if (ready) return;
	initSync({ module: wasm });
	ready = true;
}

/** Shows numbers with 17 significant digits so they can be read back without rounding. */
const EXACT = "0.0000000000000000E+00";

/** Functions Excel added after 2007 are stored with this prefix in files, which IronCalc doesn't expect. */
const FUTURE_PREFIX = /_xlfn\.(?:_xlws\.)?|_xlws\./gi;

const FUTURE_FUNCTIONS = [
	"AGGREGATE", "BITAND", "BITOR", "BITXOR", "CEILING.MATH", "CONCAT", "DAYS", "FILTER", "FLOOR.MATH", "FORECAST.LINEAR",
	"IFNA", "IFS", "ISOWEEKNUM", "LET", "MAXIFS", "MINIFS", "RANDARRAY", "SEQUENCE", "SHEET", "SHEETS", "SORT", "SORTBY",
	"STDEV.P", "STDEV.S", "SWITCH", "TEXTJOIN", "UNIQUE", "VAR.P", "VAR.S", "XLOOKUP", "XMATCH", "XOR", "LAMBDA",
	"TEXTBEFORE", "TEXTAFTER", "TEXTSPLIT", "VSTACK", "HSTACK", "TOCOL", "TOROW", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS",
];
// The first group stands in for a lookbehind, which iOS before 16.4 can't parse.
const NEEDS_PREFIX = new RegExp(`(^|[^A-Za-z0-9_.])(${FUTURE_FUNCTIONS.map((f) => f.replace(".", "\\.")).join("|")})\\(`, "gi");

/** Formula text as stored in a file: newer functions need Excel's "_xlfn." prefix or Excel shows #NAME?. */
export function toFileFormula(formula: string): string {
	return formula.split('"').map((part, i) => i % 2 ? part : part.replace(NEEDS_PREFIX, (m, before: string, name: string) => `${before}_xlfn.${name.toUpperCase()}(`)).join('"');
}

export function fromFileFormula(formula: string): string {
	return formula.split('"').map((part, i) => i % 2 ? part : part.replace(FUTURE_PREFIX, "")).join('"');
}

export interface Recalculated {
	sheet: string;
	ref: string;
	value: CellValue;
	/** IronCalc agreed with the file's saved result before the edit, so its new result can be trusted too. */
	trusted: boolean;
}

export class Calculator {
	private model: Model;
	private index = new Map<string, number>();
	/** IronCalc's latest result for each formula cell, to tell which ones an edit changed. */
	private last = new Map<string, CellValue>();
	/** Formula cells where IronCalc disagreed with the saved result on load (unsupported features, engine differences). */
	private untrusted = new Set<string>();

	constructor(private wb: Workbook) {
		init();
		this.model = new Model("ingot", "en", "UTC", "en");
		wb.sheets.forEach((s, i) => {
			if (i > 0) this.model.newSheet();
			this.model.renameSheet(i, s.name);
			this.index.set(s.name.toLowerCase(), i);
		});
		for (const n of wb.names) {
			try {
				this.model.newDefinedName(n.name, n.scope ?? null, fromFileFormula(n.formula));
			} catch {
				// Names IronCalc rejects only matter to formulas that use them, which then show #NAME?.
			}
		}
		wb.sheets.forEach((s, i) => {
			for (const [ref, c] of s.cells) {
				const p = parseA1(ref);
				if (!p) continue;
				const input = c.formula ? `=${fromFileFormula(c.formula)}` : inputFor(c.value);
				if (input !== null) this.model.setUserInput(i, p.row, p.col, input);
			}
		});
		this.model.evaluate();
		for (const s of wb.sheets) {
			for (const [ref, c] of s.cells) {
				if (!c.formula) continue;
				const key = `${s.name}!${ref}`;
				// A formula saved without a result (files written by scripts) counts as changed, so the first edit fills it in.
				if (c.value === null) { this.last.set(key, null); continue; }
				const v = this.value(s.name, ref);
				this.last.set(key, v);
				if (!sameValue(v, c.value)) this.untrusted.add(key);
			}
		}
	}

	/** Sets a cell as if typed: "12", "hello", "=A1*2". */
	set(sheet: string, ref: string, input: string): void {
		this.setMany(sheet, [{ ref, input }]);
	}

	/** Sets several cells, then recalculates once. An empty input clears the cell. */
	setMany(sheet: string, inputs: { ref: string; input: string }[]): void {
		const i = this.sheet(sheet);
		for (const { ref, input } of inputs) {
			const p = parseA1(ref);
			if (!p) throw new Error(`"${ref}" isn't a cell reference.`);
			if (input === "") this.model.setUserInput(i, p.row, p.col, "");
			else this.model.setUserInput(i, p.row, p.col, input.startsWith("=") ? `=${fromFileFormula(input.slice(1))}` : input);
		}
		this.model.evaluate();
	}

	value(sheet: string, ref: string): CellValue {
		const i = this.sheet(sheet);
		const p = parseA1(ref);
		if (!p) return null;
		const type = this.model.getCellType(i, p.row, p.col);
		if (type === 1) {
			// IronCalc only exposes values as formatted text. "General" gives the clean form (4300, not 4299.99999999999)
			// but rounds long fractions, so fall back to 17 digits when the two disagree.
			const area = { sheet: i, row: p.row, column: p.col, width: 1, height: 1 };
			this.model.updateRangeStyle(area, "num_fmt", "General");
			const general = Number(this.model.getFormattedCellValue(i, p.row, p.col));
			this.model.updateRangeStyle(area, "num_fmt", EXACT);
			const exact = Number(this.model.getFormattedCellValue(i, p.row, p.col));
			return Number.isFinite(general) && sameValue(general, exact) ? general : exact;
		}
		const text = this.model.getFormattedCellValue(i, p.row, p.col);
		if (type === 4) return text.toUpperCase() === "TRUE";
		if (text === "" && this.model.getCellContent(i, p.row, p.col) === "") return null;
		return text;
	}

	/** Cells whose value is an error (type 16 in IronCalc, as in Excel). */
	isError(sheet: string, ref: string): boolean {
		const p = parseA1(ref);
		return !!p && this.model.getCellType(this.sheet(sheet), p.row, p.col) === 16;
	}

	/** The workbook's formula cells whose result changed since the last call (or since loading). */
	changedFormulaCells(): Recalculated[] {
		const out: Recalculated[] = [];
		for (const s of this.wb.sheets) {
			for (const [ref, c] of s.cells) {
				if (!c.formula) continue;
				const key = `${s.name}!${ref}`;
				const v = this.value(s.name, ref);
				if (sameValue(v, this.last.get(key) ?? null)) continue;
				this.last.set(key, v);
				out.push({ sheet: s.name, ref, value: v, trusted: !this.untrusted.has(key) });
			}
		}
		return out;
	}

	free(): void {
		this.model.free();
	}

	private sheet(name: string): number {
		const i = this.index.get(name.toLowerCase());
		if (i === undefined) throw new Error(`No sheet named "${name}".`);
		return i;
	}
}

function inputFor(v: CellValue): string | null {
	if (v === null) return null;
	if (typeof v === "number") return String(v);
	if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
	// A leading apostrophe stores text as typed, so "1/2" or "=x" don't turn into dates or formulas.
	return v.startsWith("#") && /^#[A-Z/0!?]+[!?A]?$/.test(v) ? v : `'${v}`;
}

/**
 * Errors that mean "IronCalc can't do this" (an unsupported function, table reference, link to another workbook or
 * spill) rather than a problem in the spreadsheet. A result like that never replaces the value Excel saved.
 */
const ENGINE_GAPS = new Set(["#NAME?", "#ERROR!", "#N/IMPL!", "#CALC!", "#SPILL!"]);

/**
 * Saves for the formula results an edit changed. A result is only written when IronCalc can be trusted with that cell;
 * otherwise the saved result stays and `stale` asks the spreadsheet app to recalculate the file when it opens it.
 */
export function resultEdits(changed: Recalculated[], wb: Workbook, skip: (sheet: string, ref: string) => boolean): { edits: CellEdit[]; stale: boolean } {
	const edits: CellEdit[] = [];
	let stale = false;
	for (const c of changed) {
		if (skip(c.sheet, c.ref)) continue;
		const saved = wb.sheets.find((s) => s.name === c.sheet)?.cells.get(c.ref)?.value ?? null;
		if (!c.trusted || isEngineGap(c.value, saved)) { stale = true; continue; }
		edits.push({ sheet: c.sheet, ref: c.ref, value: c.value, resultOnly: true });
	}
	return { edits, stale };
}

export function isEngineGap(result: CellValue, saved: CellValue): boolean {
	return typeof result === "string" && ENGINE_GAPS.has(result) && result !== saved;
}

export function sameValue(a: CellValue, b: CellValue): boolean {
	if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(b));
	return a === b;
}

