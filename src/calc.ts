// Recalculates a workbook after an edit, using IronCalc (MIT/Apache-2.0) compiled to WebAssembly. IronCalc's browser
// build can't open .xlsx files, so the workbook Ingot already read is copied into it cell by cell.
import { Model, initSync } from "@ironcalc/wasm";
import wasm from "@ironcalc/wasm/wasm_bg.wasm";
import { CellValue, Workbook, indexToCol, parseA1 } from "./xlsx";
import type { CellEdit } from "./xlsx-write";

let ready = false;

function init(): void {
	if (ready) return;
	initSync({ module: wasm });
	ready = true;
}

/** Most recalculations a workbook's data tables may take, and how long, each time they're worked out. */
const MAX_TABLE_RUNS = 400;
const TABLE_MS = 5000;

class TooSlow extends Error {}
/** A result no cell has, so a data table marked stale is reported as changed (and not to be trusted). */
const STALE = "\u0000stale";

/** Shows numbers with 17 significant digits so they can be read back without rounding. */
const EXACT = "0.0000000000000000E+00";

import { engineFormula, fromFileFormula } from "./file-formula";
export { completeFormula, fromFileFormula, toFileFormula, withTable } from "./file-formula";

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
				this.model.newDefinedName(n.name, n.scope ?? null, engineFormula(fromFileFormula(n.formula)));
			} catch {
				// Names IronCalc rejects only matter to formulas that use them, which then show #NAME?.
			}
		}
		// Hidden rows, which SUBTOTAL(101-111) and AGGREGATE's options that skip them leave out.
		wb.sheets.forEach((s, i) => {
			const rows = [...s.hiddenRows ?? []].sort((a, b) => a - b);
			for (let k = 0; k < rows.length;) {
				let end = k;
				while (end + 1 < rows.length && rows[end + 1] === rows[end]! + 1) end++;
				try {
					this.model.setRowsHidden(i, rows[k]!, rows[end]!, true);
				} catch {
					// Past IronCalc's last row.
				}
				k = end + 1;
			}
		});
		wb.sheets.forEach((s, i) => {
			for (const [ref, c] of s.cells) {
				const p = parseA1(ref);
				if (!p) continue;
				const input = c.formula ? `=${engineFormula(fromFileFormula(c.formula))}` : inputFor(c.value);
				if (input !== null) this.model.setUserInput(i, p.row, p.col, input);
			}
		});
		this.timedEvaluate();
		this.fillTables();
		for (const s of wb.sheets) {
			for (const ref of this.tableCells(s)) {
				const key = `${s.name}!${ref}`;
				const v = this.value(s.name, ref);
				this.last.set(key, v);
				if (!sameValue(v, s.cells.get(ref)?.value ?? null)) this.untrusted.add(key);
			}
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

	/** Sets several cells, then recalculates once. An empty input clears the cell. Formulas set are followed from then on. */
	setMany(sheet: string, inputs: { ref: string; input: string }[]): void {
		const i = this.sheet(sheet);
		for (const { ref, input } of inputs) {
			const p = parseA1(ref);
			if (!p) throw new Error(`"${ref}" isn't a cell reference.`);
			if (input === "") this.model.setUserInput(i, p.row, p.col, "");
			else this.model.setUserInput(i, p.row, p.col, input.startsWith("=") ? `=${engineFormula(fromFileFormula(input.slice(1)))}` : input);
		}
		this.timedEvaluate();
		this.fillTables();
		const own = this.wb.sheets[i]!;
		for (const { ref, input } of inputs) {
			const p = parseA1(ref)!;
			const at = `${indexToCol(p.col)}${p.row}`, key = `${own.name}!${at}`;
			this.untrusted.delete(key);
			if (input.startsWith("=")) {
				own.cells.set(at, { value: null, text: "", formula: input.slice(1) });
				this.last.set(key, this.value(own.name, at));
			} else {
				own.cells.delete(at);
				this.last.delete(key);
			}
		}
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

	private scratch = -1;

	/**
	 * Works out formulas without changing the workbook, as conditional formatting does: each on a sheet of its own, so
	 * every reference in them must name its sheet. One recalculation for all of them.
	 */
	evaluate(formulas: string[]): CellValue[] {
		if (this.scratch < 0) {
			this.model.newSheet();
			this.scratch = this.wb.sheets.length;
		}
		const rows = formulas.map((f, k) => {
			try {
				this.model.setUserInput(this.scratch, k + 1, 1, `=${engineFormula(fromFileFormula(f))}`);
				return true;
			} catch {
				return false;
			}
		});
		this.model.evaluate();
		const out = formulas.map((_, k) => {
			if (!rows[k] || this.model.getCellType(this.scratch, k + 1, 1) === 16) return null;
			const text = this.model.getFormattedCellValue(this.scratch, k + 1, 1);
			const type = this.model.getCellType(this.scratch, k + 1, 1);
			return type === 4 ? text.toUpperCase() === "TRUE" : type === 1 ? Number(text) : text;
		});
		for (let k = 0; k < formulas.length; k++) if (rows[k]) this.model.setUserInput(this.scratch, k + 1, 1, "");
		return out;
	}

	/** Cells whose value is an error (type 16 in IronCalc, as in Excel). */
	isError(sheet: string, ref: string): boolean {
		const p = parseA1(ref);
		return !!p && this.model.getCellType(this.sheet(sheet), p.row, p.col) === 16;
	}

	/** How long the last full recalculation took. */
	private evaluateMs = 0;

	private timedEvaluate(): void {
		const t = Date.now();
		this.model.evaluate();
		this.evaluateMs = Date.now() - t;
	}

	/** The cells of a sheet's data tables. */
	private *tableCells(s: Workbook["sheets"][number]): Generator<string> {
		for (const t of s.dataTables ?? []) for (let r = t.r1; r <= t.r2; r++) for (let c = t.c1; c <= t.c2; c++) yield `${indexToCol(c)}${r}`;
	}

	/**
	 * Works out the workbook's what-if data tables as Excel does: each result is its formula's, with the table's inputs put
	 * into the input cells. That takes a recalculation per row, column or cell, so a workbook with more than MAX_TABLE_RUNS
	 * of them, or that takes too long, keeps the results it had.
	 */
	private fillTables(): void {
		const tables = this.wb.sheets.flatMap((s, i) => (s.dataTables ?? []).map((t) => ({ s, i, t })));
		if (!tables.length) return;
		const runs = tables.reduce((n, { t }) => n + (t.twoD ? (t.r2 - t.r1 + 1) * (t.c2 - t.c1 + 1) : t.row ? t.c2 - t.c1 + 1 : t.r2 - t.r1 + 1), 0);
		// Each run is a recalculation, so a workbook that takes long to recalculate can't run many.
		if (runs > MAX_TABLE_RUNS || runs * this.evaluateMs > TABLE_MS) return this.tablesStale(tables.map((x) => x.s));
		const started = Date.now();
		const run = () => {
			if (Date.now() - started > TABLE_MS) throw new TooSlow();
			this.model.evaluate();
		};
		const results: { i: number; row: number; col: number; value: CellValue }[] = [];
		const at = (ref: string) => parseA1(ref)!;
		try {
			for (const { s, i, t } of tables) {
				const name = s.name;
				const in1 = at(t.input1), in2 = t.input2 ? at(t.input2) : null;
				const saved1 = this.model.getCellContent(i, in1.row, in1.col), saved2 = in2 ? this.model.getCellContent(i, in2.row, in2.col) : "";
				const put = (p: { row: number; col: number }, v: CellValue) => this.model.setUserInput(i, p.row, p.col, inputFor(v) ?? "");
				const cell = (row: number, col: number) => this.value(name, `${indexToCol(col)}${row}`);
				// The inputs first, all of them, since putting one in can change the others (when they're formulas).
				const rowInputs = Array.from({ length: t.c2 - t.c1 + 1 }, (_, k) => cell(t.r1 - 1, t.c1 + k));
				const colInputs = Array.from({ length: t.r2 - t.r1 + 1 }, (_, k) => cell(t.r1 + k, t.c1 - 1));
				try {
					if (t.twoD && in2) {
						for (let r = t.r1; r <= t.r2; r++) {
							for (let c = t.c1; c <= t.c2; c++) {
								put(in1, rowInputs[c - t.c1]!);
								put(in2, colInputs[r - t.r1]!);
								run();
								results.push({ i, row: r, col: c, value: cell(t.r1 - 1, t.c1 - 1) });
							}
						}
					} else if (t.row) {
						for (let c = t.c1; c <= t.c2; c++) {
							put(in1, rowInputs[c - t.c1]!);
							run();
							for (let r = t.r1; r <= t.r2; r++) results.push({ i, row: r, col: c, value: cell(r, t.c1 - 1) });
						}
					} else {
						for (let r = t.r1; r <= t.r2; r++) {
							put(in1, colInputs[r - t.r1]!);
							run();
							for (let c = t.c1; c <= t.c2; c++) results.push({ i, row: r, col: c, value: cell(t.r1 - 1, c) });
						}
					}
				} finally {
					this.model.setUserInput(i, in1.row, in1.col, saved1);
					if (in2) this.model.setUserInput(i, in2.row, in2.col, saved2);
				}
			}
			for (const r of results) this.model.setUserInput(r.i, r.row, r.col, inputFor(r.value) ?? "");
		} catch (e) {
			if (!(e instanceof TooSlow)) throw e;
			this.tablesStale(tables.map((x) => x.s));
		} finally {
			this.model.evaluate();
		}
	}

	/** Data tables too slow to work out keep their results, and saving asks Excel to work them out when it opens the file. */
	private tablesStale(sheets: Workbook["sheets"]): void {
		for (const s of new Set(sheets)) {
			for (const ref of this.tableCells(s)) {
				const key = `${s.name}!${ref}`;
				this.untrusted.add(key);
				this.last.set(key, STALE);
			}
		}
	}

	/** The workbook's formula cells whose result changed since the last call (or since loading). */
	changedFormulaCells(): Recalculated[] {
		const out: Recalculated[] = [];
		for (const s of this.wb.sheets) {
			for (const ref of this.tableCells(s)) {
				const key = `${s.name}!${ref}`;
				const v = this.value(s.name, ref);
				if (sameValue(v, this.last.get(key) ?? null)) continue;
				this.last.set(key, v);
				out.push({ sheet: s.name, ref, value: v, trusted: !this.untrusted.has(key) });
			}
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

/** A value as IronCalc takes it, so that it's kept as that value and not read as if typed. */
export function inputFor(v: CellValue): string | null {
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
		const cell = wb.sheets.find((s) => s.name === c.sheet)?.cells.get(c.ref);
		const saved = cell?.value ?? null;
		if (!c.trusted || isEngineGap(c.value, saved)) { stale = true; continue; }
		if (roundsDifferently(cell?.formula)) stale = true;
		edits.push({ sheet: c.sheet, ref: c.ref, value: c.value, resultOnly: true });
	}
	return { edits, stale };
}

/** Formulas Excel has the last word on: IronCalc's TEXT rounds halves to the even digit (TEXT(2.5,"0") is 2, where Excel
 *  has 3), and AGGREGATE can't always do what its options ask (see engineFormula). */
export const roundsDifferently = (formula: string | null | undefined): boolean => /\b(?:TEXT|AGGREGATE)\s*\(/i.test(formula ?? "");

export function isEngineGap(result: CellValue, saved: CellValue): boolean {
	return typeof result === "string" && ENGINE_GAPS.has(result) && result !== saved;
}

export function sameValue(a: CellValue, b: CellValue): boolean {
	if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= 1e-12 * Math.max(1, Math.abs(b));
	return a === b;
}

