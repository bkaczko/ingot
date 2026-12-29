// Recalculates a workbook after an edit, using IronCalc (MIT/Apache-2.0) compiled to WebAssembly. IronCalc's browser
// build can't open .xlsx files, so the workbook Ingot already read is copied into it cell by cell.
import { Model, initSync } from "@ironcalc/wasm";
import wasm from "@ironcalc/wasm/wasm_bg.wasm";
import { CellValue, Workbook, indexToCol, parseA1, parseTarget } from "./xlsx";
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

import { dates1904, engineFormula, expandSheetRuns, filteredSubtotals, fromFileFormula, inlineNames, legacyIntersect, placeCalls, relink, rewritePivotCalls, tableRefs, toFileFormula, trimRefsForEngine } from "./file-formula";
import type { TablePlace } from "./file-formula";
import type { PivotData } from "./pivot-data";
import { groupBy, groupCall, groupFunction, pivotBy } from "./groupby";
import { MAX_COL, MAX_ROW, mapRefs, parseRefBody, rebase, relative } from "./refs";
import { OWN, isOwn, ownCall, systemLanguage } from "./own-functions";
import type { OwnCell } from "./own-functions";
export { completeFormula, fromFileFormula, toFileFormula, withTable } from "./file-formula";

/** The results of a formula that fills several cells, from its own cell on, when it fills others than the file says. */
export interface ArrayResult { sheet: string; ref: string; values: CellValue[][]; trusted: boolean; /** It fills more cells than Ingot saves; `values` is left empty. */ big?: boolean }

/** An argument of a function Ingot works out: a value written out, cells, or a formula on Ingot's own sheet; with what it last held. */
type OwnArg = { at: { fixed: OwnCell[] } | { sheet: number; name: string; ref: string } | { col: number }; cells: OwnCell[]; seen: string; version: number };
/** A call to one: its arguments' keys (null for one left out), where its answers go, and what they were worked out from. */
interface OwnCall { fn: string; args: (string | null)[]; row: number; rows: number; cols: number; from: string; shown: string[]; /** It has had an answer. */ had: boolean; gap: boolean }

/** How many functions Ingot works out itself can feed each other in turn before it gives up. */
const OWN_ROUNDS = 60;
/** The most cells one of their arguments is read from. */
const OWN_CELLS = 200_000;
/** A lost reference that still names its sheet or sheets; text in quotes and other sheets' names stay as they are. */
const LOST_ON_SHEET = /("(?:[^"]|"")*"|'(?:[^']|'')*'(?!'|!#REF!))|(?:'(?:[^']|'')*'|(?:\[\d+\])?[\p{L}\p{N}_.\\?]+(?::[\p{L}\p{N}_.\\?]+)?)!#REF!/gu;

/** The most cells one formula's results are saved to; Excel fills in larger ones as it opens the file. */
const MOST_FILLED = 20_000;

export interface Recalculated {
	sheet: string;
	ref: string;
	value: CellValue;
	/** IronCalc agreed with the file's saved result before the edit, so its new result can be trusted too. */
	trusted: boolean;
}

/** A formula Excel works out again whenever it opens the file, as of today or now. */
export const VOLATILE = /\b(?:TODAY|NOW)\s*\(\s*\)/i;

/** A formula that draws new random numbers whenever Excel works it out (RANDARRAY spills, so it isn't one of these). */
export const RANDOM = /\b(?:RAND|RANDBETWEEN)\s*\(/i;

/** A formula with TODAY() and NOW() replaced by a moment (a date serial), outside its text in quotes. */
export function freezeTime(formula: string, now: number): string {
	if (!VOLATILE.test(formula)) return formula;
	return formula.split('"').map((part, i) => (i % 2 ? part : part.replace(/\bTODAY\s*\(\s*\)/gi, String(Math.floor(now))).replace(/\bNOW\s*\(\s*\)/gi, String(now)))).join('"');
}

export class Calculator {
	private model: Model;
	/** While set, the moment TODAY() and NOW() in cells stand for: when the file was last calculated. */
	private frozen: number | null;
	/** RAND and RANDBETWEEN cells held at the numbers Excel saved until thawed ("Sheet!A1"). */
	private randoms = new Set<string>();
	private index = new Map<string, number>();
	/** IronCalc's latest result for each formula cell, to tell which ones an edit changed. */
	private last = new Map<string, CellValue>();
	/** Formula cells where IronCalc disagreed with the saved result on load (unsupported features, engine differences). */
	private untrusted = new Set<string>();
	/** A linked workbook's sheets ("1|sheet1" for [1]Sheet1) and names ("1|rate" for [1]!Rate), as IronCalc has them. */
	private linkSheets = new Map<string, string>();
	private linkNames = new Map<string, string>();
	/**
	 * Names Ingot writes out in the formulas that use them, by "sheet!name" in lower case ("!name" for the workbook's):
	 * IronCalc mixes up names kept on a sheet, and takes only names that are references.
	 */
	private ownNames = new Map<string, { formula: string; sheet?: string; relative?: boolean }>();
	/** Sheets IronCalc has past the workbook's own (linked workbooks', pivot tables' answers). */
	private extra = 0;
	/** Sheets (lowercase) whose hidden rows were all hidden by a filter, so SUBTOTAL(1-11) skips them as SUBTOTAL(101-111) does. */
	private filtered = new Set<string>();
	/** On the other sheets, the rows a filter hides, in order. */
	private filteredRows = new Map<string, number[]>();
	/** The workbook's tables, for formulas that name them (Table1[Sales]). */
	private tables: TablePlace[] = [];
	/** By sheet: cells an array formula's results fill, other than its own. */
	private filled = new Map<string, Set<string>>();
	/** How many rows and columns each array formula's results fill, as the file has it, by "Sheet!A1". */
	private extents = new Map<string, [number, number]>();
	/** Those that IronCalc has filling another number of cells than Excel saved: Excel has the last word on them. */
	private odd = new Set<string>();
	/**
	 * Old array formulas (Ctrl+Shift+Enter), held at the range they were entered in, by "Sheet!A1": one result, row or
	 * column repeats over the range, and what's past a longer one is #N/A. With the formula as IronCalc has it.
	 */
	private fixed = new Map<string, { sheet: number; row: number; col: number; rows: number; cols: number; input: string; blocked?: boolean }>();
	/** Those whose results run into merged cells or a table, which Excel leaves unfilled (#SPILL!). */
	private stuck = new Set<string>();
	/** Those whose results are too many to save, once said. */
	private big = new Set<string>();
	/**
	 * GROUPBY and PIVOTBY cells, which IronCalc doesn't have: worked out here after each recalculation, their results put
	 * into IronCalc as values. With the area their last results filled, and Excel's saved results to use when they can't.
	 */
	/**
	 * GROUPBY and PIVOTBY cells Ingot works out: where, the call, the area its results fill, what Excel saved there, and
	 * cells in that area typed over since (which block the results, as Excel's #SPILL!).
	 */
	/** Groups whose first cell was typed over: the cells their results filled are reported once more. */
	private gone: typeof this.groups = [];
	private groups: { sheet: number; name: string; row: number; col: number; kind: "GROUPBY" | "PIVOTBY"; args: string[]; filled: [number, number]; seen?: [number, number]; saved: { row: number; col: number; value: CellValue }[]; typed: Set<string> }[] = [];
	/** The sheet GROUPBY's and PIVOTBY's arguments are worked out on. */
	private groupSheet = -1;
	/**
	 * Calls to functions IronCalc doesn't have that Ingot works out (EUROCONVERT…), anywhere in a formula: the formula
	 * reads the answer from a sheet of Ingot's own, filled in after each recalculation. By the call as written.
	 */
	private own = new Map<string, OwnCall>();
	private ownArgs = new Map<string, OwnArg>();
	private ownSheet = -1;
	private ownName = "";
	private ownRow = 1;
	/** The last row and column typed in since the file was read, by sheet. */
	private typedTo = new Map<number, [row: number, col: number]>();
	private ownCol = 101;
	/** Cells whose results wait to be saved until a call they follow from has an answer again ("Sheet!A1"). */
	private held = new Set<string>();
	/** Array formulas shown at a size that isn't saved, for the same reason. */
	private heldArrays = new Set<string>();
	/** Each pivot table GETPIVOTDATA can read, with the sheet holding its answers in IronCalc. */
	private pivots: { data: PivotData; sheet: string; rows: number; r1: number; c1: number; r2: number; c2: number }[] = [];

	constructor(private wb: Workbook, frozen?: number, timeZone = "UTC", private language = systemLanguage()) {
		init();
		this.frozen = frozen ?? null;
		try {
			this.model = new Model("ingot", "en", timeZone, "en");
		} catch {
			this.model = new Model("ingot", "en", "UTC", "en");
		}
		// IronCalc otherwise works the whole workbook out again on every cell put in; Ingot asks once the cells are in.
		this.model.pauseEvaluation();
		wb.sheets.forEach((s, i) => {
			if (i > 0) this.model.newSheet();
			this.model.renameSheet(i, s.name);
			this.index.set(s.name.toLowerCase(), i);
		});
		for (const t of wb.tables ?? []) {
			const [a, b] = t.ref.split("$").join("").split(":");
			const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
			if (p && q) this.tables.push({ ...t, r1: p.row, c1: p.col, r2: q.row, c2: q.col });
		}
		this.addLinks(wb);
		this.addPivots(wb);
		for (const s of wb.sheets) {
			const hidden = [...s.hiddenRows ?? []], out = hidden.filter((r) => s.filters?.some(([a, b]) => r > a && r <= b));
			if (out.length === hidden.length) this.filtered.add(s.name.toLowerCase());
			else if (out.length) this.filteredRows.set(s.name.toLowerCase(), out.sort((a, b) => a - b));
		}
		for (const n of wb.names) {
			const at = n.scope === undefined || n.scope === null ? undefined : wb.sheets[n.scope]?.name;
			// One with a relative reference ("the cell to the left") means another cell from each that uses it.
			if (at !== undefined || relative(n.formula)) this.ownNames.set(`${at?.toLowerCase() ?? ""}!${n.name.toLowerCase()}`, { formula: n.formula, sheet: at, relative: relative(n.formula) });
		}
		for (const n of wb.names) {
			const at = n.scope === undefined || n.scope === null ? undefined : wb.sheets[n.scope]?.name;
			if (relative(n.formula)) continue;
			// Kept on a sheet, it's written out where it's used, but a range between two (Start:End) still needs IronCalc's.
			try {
				this.model.newDefinedName(n.name, n.scope ?? null, this.engine(n.formula, undefined, undefined, at));
			} catch {
				// A number, text or sum (Rate = 0.07) rather than a reference; one kept on a sheet is already written out.
				if (at === undefined) this.ownNames.set(`!${n.name.toLowerCase()}`, { formula: n.formula });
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
		const blocked: [sheet: number, row: number, col: number][] = [];
		wb.sheets.forEach((s, i) => {
			// Cells an array formula's results fill: the formula fills them again, and a value saved there would block it.
			const filled = new Set<string>();
			this.filled.set(s.name, filled);
			for (const [ref, c] of s.cells) {
				if (!c.spill || !c.formula) continue;
				const [a, b] = c.spill.split(":");
				const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
				if (!p || !q || (q.row - p.row + 1) * (q.col - p.col + 1) > 100000) continue;
				for (let r = p.row; r <= q.row; r++) {
					for (let col = p.col; col <= q.col; col++) {
						const at = `${indexToCol(col)}${r}`;
						if (at !== ref && !s.cells.get(at)?.formula) filled.add(at);
					}
				}
			}
			for (const [ref, c] of s.cells) {
				const call = c.formula ? groupCall(c.formula) : null;
				const p = parseA1(ref);
				if (!call || !p) continue;
				// What Excel saved there, for when it can't be worked out here.
				const saved = [{ row: p.row, col: p.col, value: c.value }];
				let rows = 1, cols = 1;
				if (c.spill) {
					const [, b] = c.spill.split(":");
					const q = parseA1(b ?? "");
					if (q) {
						rows = q.row - p.row + 1;
						cols = q.col - p.col + 1;
						for (let r = p.row; r <= q.row; r++) for (let k = p.col; k <= q.col; k++) if (r !== p.row || k !== p.col) saved.push({ row: r, col: k, value: s.cells.get(`${indexToCol(k)}${r}`)?.value ?? null });
					}
				}
				this.groups.push({ sheet: i, name: s.name, row: p.row, col: p.col, kind: call.kind, args: call.args, filled: [rows, cols], saved, typed: new Set() });
			}
			const grouped = new Set(this.groups.filter((g) => g.sheet === i).map((g) => `${indexToCol(g.col)}${g.row}`));
			for (const [ref, c] of s.cells) {
				const p = parseA1(ref);
				if (!p || filled.has(ref) || grouped.has(ref)) continue;
				// An old formula's ranges as Excel reads them (an array formula takes them whole).
				const f = c.formula ? tableRefs(c.formula, this.tables, p.row) : null;
				// While held at the file's moment, a random number is the one Excel saved; thawing draws a new one.
				const held = this.frozen !== null && !!c.formula && !c.spill && RANDOM.test(c.formula) && c.value !== null;
				if (held) this.randoms.add(`${s.name}!${ref}`);
				const input = f !== null && !held ? `=${this.engine(c.spill ? f : legacyIntersect(f), s.name, p.row, undefined, p.col)}` : inputFor(c.value);
				if (input !== null) this.model.setUserInput(i, p.row, p.col, input);
				if (c.formula && c.value === "#SPILL!") blocked.push([i, p.row, p.col]);
			}
		});
		this.timedEvaluate();
		// Of two array formulas in each other's way, IronCalc may fill the cells of the one Excel has as blocked: that one stays so.
		const freed = blocked.filter(([i, row, col]) => {
			const s = wb.sheets[i]!, ref = `${indexToCol(col)}${row}`, size = this.extentOf(s.name, ref);
			return this.value(s.name, ref) !== "#SPILL!" && !this.inTheWay(s.name, ref, size) && this.overlapsAnother(i, row, col, size);
		});
		for (const [i, row, col] of freed) this.model.setUserInput(i, row, col, "#SPILL!");
		if (freed.length) this.timedEvaluate();
		this.fixArrays();
		this.fillGroups();
		this.fillTables();
		for (const s of wb.sheets) {
			for (const ref of this.tableCells(s)) {
				const key = `${s.name}!${ref}`;
				const v = this.value(s.name, ref);
				this.last.set(key, v);
				if (!sameValue(v, s.cells.get(ref)?.value ?? null, true)) this.untrusted.add(key);
			}
			for (const [ref, c] of s.cells) {
				if (!c.formula) continue;
				const key = `${s.name}!${ref}`;
				if (c.spill) {
					const p = parseRefBody(c.spill);
					const has: [number, number] = p ? [p.r2! - p.r1! + 1, p.c2! - p.c1! + 1] : [1, 1];
					this.extents.set(key, has);
					const now = this.extentOf(s.name, ref);
					if (has[0] * has[1] > 1 && now && (now[0] !== has[0] || now[1] !== has[1])) this.odd.add(key);
				}
				// A formula saved without a result (files written by scripts) counts as changed, so the first edit fills it in.
				if (c.value === null) { this.last.set(key, null); continue; }
				const v = this.value(s.name, ref);
				this.last.set(key, v);
				if (c.value === "#SPILL!" && c.spill && this.inTheWay(s.name, ref, this.extentOf(s.name, ref))) this.stuck.add(key);
				else if (!sameValue(v, c.value, true)) this.untrusted.add(key);
			}
		}
	}

	/**
	 * Has IronCalc fill the whole range of each old array formula (and each of an .ods file's), whatever size its result
	 * is or becomes. Where that isn't what the file has, the formula takes the room it needs.
	 */
	private fixArrays(): void {
		const tried: { key: string; cells: Workbook["sheets"][number]["cells"]; was: CellValue[][] | null }[] = [];
		this.wb.sheets.forEach((s, i) => {
			for (const [ref, c] of s.cells) {
				const p = parseA1(ref), at = c.spill && c.formula && c.value !== null && c.value !== "#SPILL!" ? parseRefBody(c.spill) : null;
				if (!p || !at || at.r1 !== p.row || at.c1 !== p.col || c.dynamic || groupCall(c.formula!)) continue;
				const rows = at.r2! - at.r1 + 1, cols = at.c2! - at.c1 + 1, own = this.extentOf(s.name, ref) ?? [1, 1];
				const same = own[0] === rows && own[1] === cols;
				if (rows * cols > 100000) continue;
				const key = `${s.name}!${ref}`, input = this.model.getCellContent(i, p.row, p.col);
				if (!input.startsWith("=")) continue;
				tried.push({ key, cells: s.cells, was: same ? this.valuesIn(i, p.row, p.col, rows, cols) : null });
				this.fixed.set(key, { sheet: i, row: p.row, col: p.col, rows, cols, input });
			}
		});
		if (!tried.length) return;
		for (const { key } of tried) this.setFixed(key);
		this.timedEvaluate();
		let undone = false;
		for (const { key, cells, was } of tried) {
			const f = this.fixed.get(key);
			if (!f) continue;
			const now = this.valuesIn(f.sheet, f.row, f.col, f.rows, f.cols);
			const shows = (at: (r: number, k: number) => CellValue) => now.every((line, r) => line.every((v, k) => sameValue(v, at(r, k), true)));
			if (shows((r, k) => cells.get(`${indexToCol(f.col + k)}${f.row + r}`)?.value ?? null)) continue;
			// Holding one of its result's size changes nothing; a cell IronCalc has otherwise than the file keeps what's saved.
			if (was && shows((r, k) => was[r]![k]!)) continue;
			this.unfix(key, true);
			undone = true;
		}
		if (undone) this.timedEvaluate();
	}

	/** Has IronCalc fill the range of the old array formula `key`: against a block of that size, its result repeats as Excel's does. */
	private setFixed(key: string): void {
		const f = this.fixed.get(key)!;
		try {
			this.model.rangeClearContents(f.sheet, f.row, f.col, f.row + f.rows - 1, f.col + f.cols - 1);
			this.model.setUserArrayFormula(f.sheet, f.row, f.col, f.cols, f.rows, f.rows * f.cols === 1 ? f.input : `=IF(SEQUENCE(${f.rows},${f.cols}),${f.input.slice(1)})`);
		} catch {
			// Its range runs into something: it stays a formula that takes the room it needs.
			this.unfix(key, true);
		}
	}

	/** Takes an old array formula off its range, and with `keep` leaves the formula in its own cell. */
	private unfix(key: string, keep: boolean): void {
		const f = this.fixed.get(key)!;
		this.fixed.delete(key);
		this.model.rangeClearContents(f.sheet, f.row, f.col, f.row + f.rows - 1, f.col + f.cols - 1);
		if (keep) this.model.setUserInput(f.sheet, f.row, f.col, f.input);
	}

	/**
	 * Keeps the GROUPBY and PIVOTBY cells in step with an edit: one typed over its first cell is gone (its results with
	 * it), a cell typed in its results' area blocks them, and a new call typed in is worked out from now on.
	 */
	private groupEdited(i: number, row: number, col: number, input: string): void {
		const ref = `${indexToCol(col)}${row}`;
		for (const g of [...this.groups]) {
			if (g.sheet !== i) continue;
			if (g.row === row && g.col === col) {
				for (let r = 0; r < g.filled[0]; r++) {
					for (let k = 0; k < g.filled[1]; k++) {
						const at = `${indexToCol(g.col + k)}${g.row + r}`;
						if ((r || k) && !g.typed.has(at)) this.model.setUserInput(g.sheet, g.row + r, g.col + k, "");
					}
				}
				this.groups.splice(this.groups.indexOf(g), 1);
				// Its cells, emptied now, are still saved as changed.
				this.gone.push(g);
			} else if (input === "") g.typed.delete(ref);
			else if (row >= g.row && row < g.row + g.filled[0] && col >= g.col && col < g.col + g.filled[1]) g.typed.add(ref);
		}
		// As the file has it (A2:.A100 as _TRO_TRAILING), as groups loaded from the file are.
		const call = input.startsWith("=") ? groupCall(toFileFormula(input.slice(1))) : null;
		if (call) this.groups.push({ sheet: i, name: this.wb.sheets[i]!.name, row, col, kind: call.kind, args: call.args, filled: [1, 1], saved: [{ row, col, value: "#NAME?" }], typed: new Set() });
	}

	/** A block of cells' values, read with one change of number format each way (see valueAt). */
	private valuesIn(i: number, row: number, col: number, rows: number, cols: number): CellValue[][] {
		const area = { sheet: i, row, column: col, width: cols, height: rows };
		const types = Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, k) => this.model.getCellType(i, row + r, col + k)));
		this.model.updateRangeStyle(area, "num_fmt", "General");
		const general = types.map((line, r) => line.map((t, k) => (t === 1 ? Number(this.model.getFormattedCellValue(i, row + r, col + k)) : NaN)));
		this.model.updateRangeStyle(area, "num_fmt", EXACT);
		return types.map((line, r) => line.map((t, k) => {
			if (t === 1) {
				const exact = Number(this.model.getFormattedCellValue(i, row + r, col + k)), g = general[r]![k]!;
				return Number.isFinite(g) && sameValue(g, exact) ? g : exact;
			}
			const text = this.model.getFormattedCellValue(i, row + r, col + k);
			if (t === 4) return text.toUpperCase() === "TRUE";
			if (text === "" && this.model.getCellContent(i, row + r, col + k) === "") return null;
			return text;
		}));
	}

	/** A formula from the file, as IronCalc takes it. */
	private engine(formula: string, sheet?: string, row?: number, scope?: string, col?: number): string {
		if (this.ownNames.size) formula = this.writeNames(formula, sheet ?? scope, 0, row !== undefined && col !== undefined ? { row, col } : undefined);
		if (this.wb.date1904) formula = dates1904(formula);
		// The results of a formula that's gone.
		if (formula.includes("#REF!")) formula = formula.replace(/(?:_xlfn\.)?ANCHORARRAY\(\s*(?:(?:'(?:[^']|'')*'|[\p{L}\p{N}_.]+)!)?#REF!\s*\)/giu, "#REF!");
		// IronCalc can't read a lost reference with its sheet kept (Data!#REF!), and an answer it can't work out keeps the old one.
		if (formula.includes("!#REF!")) formula = formula.replace(LOST_ON_SHEET, (m: string, text?: string) => text ?? "#REF!");
		let f = fromFileFormula(trimRefsForEngine(tableRefs(formula, this.tables, row)));
		if (this.frozen !== null && sheet !== undefined) f = freezeTime(f, this.frozen);
		if (f.includes(":")) f = expandSheetRuns(f, this.wb.sheets.map((s) => s.name));
		// [0]!Rate is this workbook's own name, as Excel saves one after the sheet it was kept on is deleted.
		if (this.linkSheets.size || f.includes("[0]")) f = relink(f, (b, s) => this.linkSheets.get(`${b}|${s.toLowerCase()}`) ?? null, (b, n, at) => (b === 0 && !at ? n : this.linkNames.get(`${b}|${at ? `${at.toLowerCase()}!` : ""}${n.toLowerCase()}`) ?? null));
		if (this.pivots.length && sheet !== undefined) f = rewritePivotCalls(f, (a) => this.pivotLookup(a, sheet));
		if (sheet !== undefined && /SUBTOTAL/i.test(f)) f = filteredSubtotals(f, (x) => this.filtered.has(x || sheet.toLowerCase()), (x) => this.filteredRows.get(x || sheet.toLowerCase()) ?? [], this.filteredRows.size > 0);
		if (sheet !== undefined && OWN.test(f)) f = placeCalls(f, isOwn, (fn, args) => this.placeOwn(fn, args, sheet));
		return engineFormula(f, sheet === undefined ? undefined : (ref, nested, hidden) => this.keepCells(ref, sheet, nested, hidden));
	}

	/** The last row (or column) of a sheet with anything in it. */
	private usedTo(sheet: number, rows: boolean): number {
		const s = this.wb.sheets[sheet];
		let last = this.typedTo.get(sheet)?.[rows ? 0 : 1] ?? 1;
		for (const ref of s?.cells.keys() ?? []) {
			const p = parseA1(ref);
			if (p) last = Math.max(last, rows ? p.row : p.col);
		}
		return last;
	}

	/** Where the answers of a call to a function Ingot works out will be, for the formula to read; null to leave it as it is. */
	private placeOwn(fn: string, args: string[], sheet: string): string | null {
		// Only Chinese, Japanese and Korean Excel's DBCS changes anything.
		if ((fn === "DBCS" || fn === "JIS") && args.length === 1 && args[0] && !/^(?:ja|zh|ko)\b/i.test(this.language)) return `((${args[0]})&"")`;
		if (this.ownSheet < 0) {
			this.ownName = "ingot.own";
			while (this.wb.sheets.some((s) => s.name.toLowerCase() === this.ownName)) this.ownName += "_";
			this.model.newSheet();
			this.ownSheet = this.wb.sheets.length + this.extra++;
			this.model.renameSheet(this.ownSheet, this.ownName);
		}
		const keys: (string | null)[] = [];
		let rows = 1, cols = 1;
		for (const [n, a] of args.entries()) {
			const put = a === "" ? null : this.placeArg(a, sheet);
			if (a !== "" && !put) return null;
			keys.push(put?.key ?? null);
			// One answer for each cell of the first argument, for those that take several.
			if (n === 0 && put && fn !== "EUROCONVERT") [rows, cols] = put.size;
		}
		if (cols > 100 || rows * cols > MOST_FILLED) return null;
		const key = `${fn}(${keys.join("\u0001")})`;
		let call = this.own.get(key);
		if (!call) {
			call = { fn, args: keys, row: this.ownRow, rows, cols, from: "", shown: [], had: false, gap: false };
			this.ownRow += rows;
			this.own.set(key, call);
		}
		return `'${this.ownName}'!$A$${call.row}${rows * cols > 1 ? `:$${indexToCol(cols)}$${call.row + rows - 1}` : ""}`;
	}

	/** Notes an argument to be read after each recalculation: its key, and how many rows and columns it has. */
	private placeArg(text: string, sheet: string): { key: string; size: [number, number] } | null {
		const add = (key: string, at: () => OwnArg["at"]): string => {
			if (!this.ownArgs.has(key)) this.ownArgs.set(key, { at: at(), cells: [], seen: "", version: 0 });
			return key;
		};
		const literal = (t: string): OwnCell | null => {
			t = t.trim();
			if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/i.test(t)) return { kind: "number", value: Number(t) };
			if (/^"(?:[^"]|"")*"$/.test(t)) return { kind: "text", value: t.slice(1, -1).split('""').join('"') };
			return /^(?:TRUE|FALSE)$/i.test(t) ? { kind: "bool", value: t.toUpperCase() === "TRUE" } : null;
		};
		const one = literal(text);
		if (one) return { key: add(`=${text}`, () => ({ fixed: [one] })), size: [1, 1] };
		if (/^\{[^"{}]*\}$/.test(text)) {
			const lines = text.slice(1, -1).split(";").map((l) => l.split(",").map(literal));
			const flat = lines.flat().filter((c): c is OwnCell => c !== null);
			if (flat.length === lines.length * lines[0]!.length) return { key: add(`=${text}`, () => ({ fixed: flat })), size: [lines.length, lines[0]!.length] };
		}
		// Cells, on their own or as a range.
		let refs = 0, only: { sheet?: string; body: string } | null = null;
		const quoted = `'${sheet.split("'").join("''")}'!`;
		const rest = mapRefs(text, (t) => { refs++; only = { sheet: t.sheet, body: t.body }; return ""; });
		if (refs === 1 && rest.trim() === "" && only) {
			const { sheet: on = sheet, body } = only as { sheet?: string; body: string }, i = this.sheetAt(on), p = parseRefBody(body);
			if (i !== null && p) {
				const size: [number, number] = p.r1 === undefined || p.c1 === undefined ? [1, MAX_COL] : [(p.r2 ?? p.r1) - p.r1 + 1, (p.c2 ?? p.c1) - p.c1 + 1];
				const ref = body.split("$").join("").toUpperCase();
				return { key: add(`${i}!${ref}`, () => ({ sheet: i, name: on, ref })), size };
			}
		}
		// Anything else is worked out on Ingot's sheet, which has no row or column of the cell's own to go by.
		if (/\b(?:ROW|COLUMN|CELL|SHEET)\s*\(\s*\)|@|\bINDIRECT\s*\(/i.test(text)) return null;
		let formula = mapRefs(text, (t) => (t.sheet === undefined && parseRefBody(t.body) ? quoted + t.body : t.prefix + t.body));
		formula = engineFormula(formula, (ref, nested, hidden) => this.keepCells(ref, sheet, nested, hidden));
		if (this.ownCol + 2 > MAX_COL) return null;
		const key = add(`=${formula}`, () => {
			const col = this.ownCol;
			this.ownCol += 2;
			this.model.setUserInput(this.ownSheet, 1, col, `=ROWS(${formula})*COLUMNS(${formula})`);
			this.model.setUserInput(this.ownSheet, 2, col, `=TOCOL(${formula})`);
			// Which of them are empty, as TOCOL gives 0 for those.
			this.model.setUserInput(this.ownSheet, 2, col + 1, `=TOCOL(${formula})=""`);
			return { col };
		});
		return { key, size: [1, 1] };
	}

	/** A sheet's number in IronCalc, a linked workbook's too. */
	private sheetAt(name: string): number | null {
		const own = this.index.get(name.toLowerCase());
		if (own !== undefined) return own;
		const at = this.model.getWorksheetsProperties().findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
		return at < 0 ? null : at;
	}

	/** An argument's cells as they now are; its version goes up when they change. */
	private readArg(a: OwnArg): OwnArg {
		if ("fixed" in a.at) {
			a.cells = a.at.fixed;
			return a;
		}
		let i = this.ownSheet, r1 = 2, r2 = 2, c1 = 1, c2 = 1;
		if ("col" in a.at) {
			const n = this.valueAt(i, 1, a.at.col);
			c1 = c2 = a.at.col;
			// An argument that's an error has no size.
			r2 = typeof n === "number" && n >= 1 && n <= OWN_CELLS ? n + 1 : 2;
		} else {
			const p = parseRefBody(a.at.ref)!;
			i = a.at.sheet;
			r1 = p.r1 ?? 1;
			c1 = p.c1 ?? 1;
			// A whole column or row runs as far as the sheet is used.
			r2 = p.r1 === undefined ? this.usedTo(i, true) : p.r2 ?? r1;
			c2 = p.c1 === undefined ? this.usedTo(i, false) : p.c2 ?? c1;
		}
		if ((r2 - r1 + 1) * (c2 - c1 + 1) > OWN_CELLS) {
			a.cells = [];
			return a;
		}
		const values = this.valuesIn(i, r1, c1, r2 - r1 + 1, c2 - c1 + 1), blank = "col" in a.at ? this.valuesIn(i, r1, c1 + 1, r2 - r1 + 1, 1) : null;
		a.cells = values.flatMap((line, r) => line.map((v, k): OwnCell => {
			const at = [i, r1 + r, c1 + k] as const;
			if (v === null || (v === 0 && (blank ? blank[r]?.[0] === true : ["", "'"].includes(this.model.getCellContent(...at))))) return { kind: "blank" };
			if (typeof v === "number") return { kind: "number", value: v };
			if (typeof v === "boolean") return { kind: "bool", value: v };
			return this.model.getCellType(...at) === 16 ? { kind: "error", error: v } : { kind: "text", value: v };
		}));
		const seen = JSON.stringify(a.cells);
		if (seen !== a.seen) {
			a.seen = seen;
			a.version++;
		}
		return a;
	}

	/** Works out the calls whose arguments changed; whether any answer did. */
	private fillOwn(last: boolean): boolean {
		const read = new Map<string, OwnArg>();
		const arg = (key: string) => {
			let a = read.get(key);
			if (!a) read.set(key, a = this.readArg(this.ownArgs.get(key)!));
			return a;
		};
		let changed = false;
		for (const c of this.own.values()) {
			const args = c.args.map((k) => (k === null ? null : arg(k)));
			const from = args.map((a) => a?.version ?? "").join();
			if (c.shown.length && from === c.from) continue;
			c.from = from;
			let out = ownCall(c.fn, args.map((a) => a?.cells), this.language);
			if (last || out.length !== c.rows * c.cols) out = new Array<null>(c.rows * c.cols).fill(null);
			c.gap = out.includes(null);
			c.had ||= !c.gap;
			// What Ingot can't tell reads as IronCalc's own gaps do, so the value Excel saved stays.
			const shown = out.map((v) => inputFor(v ?? "#N/IMPL!")!);
			shown.forEach((v, k) => {
				if (v === c.shown[k]) return;
				this.model.setUserInput(this.ownSheet, c.row + Math.floor(k / c.cols), (k % c.cols) + 1, v);
				changed = true;
			});
			c.shown = shown;
		}
		return changed;
	}

	/** Recalculates, with the functions Ingot works out itself: one can read another's answer, so until none changes. */
	private settle(): void {
		this.model.evaluate();
		if (!this.own.size) return;
		for (let round = 0; round <= OWN_ROUNDS; round++) {
			if (!this.fillOwn(round === OWN_ROUNDS)) return;
			this.model.evaluate();
		}
	}

	/**
	 * The cells that follow from a call that had an answer and now has none Ingot is sure of (IFERROR can hide that), whose
	 * results aren't to be saved; null when there are none. A formula whose cells can't be told from its text counts.
	 */
	private ownLost(): ((sheet: string, ref: string) => boolean) | null {
		const calls = new Set([...this.own.values()].filter((c) => c.gap && c.had));
		if (!calls.size) return null;
		type Area = [sheet: number, r1: number, c1: number, r2: number, c2: number];
		interface Reader { areas: Area[]; calls: OwnCall[]; any: boolean; found: () => void }
		// The rows lost, by sheet and column.
		const cells = new Map<number, Map<number, Set<number>>>(), byRow = new Map([...this.own.values()].map((c) => [c.row, c]));
		const names = new Set(this.wb.names.map((n) => n.name.toLowerCase()));
		const reads = (text: string, on: number): Omit<Reader, "found"> => {
			const out: Omit<Reader, "found"> = { areas: [], calls: [], any: /\b(?:INDIRECT|OFFSET)\s*\(|\[/i.test(text.replace(/"[^"]*"/g, "")) };
			const rest = mapRefs(text, (t) => {
				const p = parseRefBody(t.body), i = t.sheet === undefined ? on : this.sheetAt(t.sheet);
				if (!p || i === null) out.any = true;
				else if (i === this.ownSheet) {
					const call = byRow.get(p.r1 ?? 0);
					if (call) out.calls.push(call);
				} else out.areas.push([i, p.r1 ?? 1, p.c1 ?? 1, p.r1 === undefined ? MAX_ROW : p.r2 ?? p.r1, p.c1 === undefined ? MAX_COL : p.c2 ?? p.c1]);
				return " ";
			});
			if (names.size) out.any ||= (rest.match(/[\p{L}_\\][\p{L}\p{N}_.\\?]*/gu) ?? []).some((w) => names.has(w.toLowerCase()));
			return out;
		};
		const lose = (i: number, row: number, col: number, rows = 1, cols = 1) => {
			const on = cells.get(i) ?? new Map<number, Set<number>>();
			cells.set(i, on);
			for (let c = col; c < col + cols; c++) {
				const down = on.get(c) ?? new Set<number>();
				on.set(c, down);
				for (let r = row; r < row + rows; r++) down.add(r);
			}
		};
		let left: Reader[] = [];
		for (const c of this.own.values()) {
			if (calls.has(c)) continue;
			const args = c.args.flatMap((k) => (k === null ? [] : [this.ownArgs.get(k)!.at])).map((at) => ("fixed" in at ? "" : "col" in at ? this.model.getCellContent(this.ownSheet, 1, at.col) : `'${at.name.split("'").join("''")}'!${at.ref}`));
			left.push({ ...reads(args.join(" "), this.ownSheet), found: () => { calls.add(c); } });
		}
		this.wb.sheets.forEach((s, i) => {
			for (const [ref, cell] of s.cells) {
				const p = cell.formula ? parseA1(ref) : null;
				if (!p) continue;
				const input = this.model.getCellContent(i, p.row, p.col);
				left.push({ ...reads(input.startsWith("=") ? input : cell.formula!, i), found: () => {
					// The cells its results filled count too, when it fills fewer now.
					const had = this.extents.get(`${s.name}!${ref}`) ?? [1, 1], now = this.extentOf(s.name, ref) ?? [1, 1];
					lose(i, p.row, p.col, Math.max(had[0], now[0]), Math.max(had[1], now[1]));
				} });
			}
			// A data table's cells go by formulas elsewhere.
			for (const ref of this.tableCells(s)) { const p = parseA1(ref); if (p) lose(i, p.row, p.col); }
		});
		const hit = (r: Reader) => r.any || r.calls.some((c) => calls.has(c)) || r.areas.some(([i, r1, c1, r2, c2]) => {
			for (const [c, down] of cells.get(i) ?? []) {
				if (c < c1 || c > c2) continue;
				if (r2 - r1 < down.size) { for (let r = r1; r <= r2; r++) if (down.has(r)) return true; } else for (const r of down) if (r >= r1 && r <= r2) return true;
			}
			return false;
		});
		// One can follow from another, so until no more do.
		for (let round = 0, more = true; more && left.length; round++) {
			more = false;
			left = left.filter((r) => {
				if (round < OWN_ROUNDS && !hit(r)) return true;
				r.found();
				more = true;
				return false;
			});
			// A chain can run up a sheet as well as down it.
			left.reverse();
		}
		return (sheet, ref) => { const p = parseA1(ref); return !!p && !!cells.get(this.sheet(sheet))?.get(p.col)?.has(p.row); };
	}

	/** A formula with the names IronCalc can't work out written out in it. */
	private writeNames(formula: string, sheet: string | undefined, depth: number, at?: { row: number; col: number }): string {
		return inlineNames(formula, sheet, (s, n, qualified) => {
			const key = n.toLowerCase();
			const named = (s !== undefined ? this.ownNames.get(`${s.toLowerCase()}!${key}`) : undefined) ?? (qualified ? undefined : this.ownNames.get(`!${key}`));
			if (!named) return null;
			// Past 20 deep, the names go round in a circle.
			if (depth > 20 || (named.relative && !at)) return "#NAME?";
			return this.writeNames(named.relative && at ? rebase(named.formula, at.row - 1, at.col - 1) : named.formula, named.sheet, depth + 1, at);
		});
	}

	/**
	 * Which cells of a reference AGGREGATE uses, as an array of TRUE and FALSE the reference's shape, when it leaves some
	 * out: cells holding SUBTOTAL or AGGREGATE (`nested`), and hidden rows (`hidden`); null when it uses them all. With
	 * the cells it keeps, one by one. Null for a reference it can't read.
	 */
	private keepCells(ref: string, sheet: string, nested: boolean, hidden: boolean): { mask: string | null; cells: string[] } | null {
		// A name's cells, by themselves or as they were written out for it, in brackets.
		ref = ref.trim();
		for (let depth = 0; depth < 5; depth++) {
			while (/^\([^()]*\)$/.test(ref)) ref = ref.slice(1, -1).trim();
			const named = /^(?:(?:'((?:[^']|'')+)'|([^'!:(),\s]+))!)?([^'!:(),\s]+)$/.exec(ref);
			if (!named) break;
			const on = named[1]?.split("''").join("'") ?? named[2], scope = this.wb.sheets.findIndex((x) => x.name.toLowerCase() === (on ?? sheet).toLowerCase());
			const hits = this.wb.names.filter((n) => n.name.toLowerCase() === named[3]!.toLowerCase());
			const n = hits.find((h) => typeof h.scope === "number" && h.scope === scope) ?? hits.find((h) => typeof h.scope !== "number");
			if (!n || relative(n.formula)) break;
			ref = n.formula.trim();
		}
		const m = /^(?:'((?:[^']|'')+)'!|([^'!:(),\s]+)!)?\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref);
		if (!m) return null;
		const name = m[1]?.split("''").join("'") ?? m[2] ?? sheet;
		const s = this.wb.sheets.find((x) => x.name.toLowerCase() === name.toLowerCase());
		const a = parseA1(`${m[3]}${m[4]}`), b = parseA1(`${m[5] ?? m[3]}${m[6] ?? m[4]}`);
		if (!s || !a || !b) return null;
		const [r1, r2] = [Math.min(a.row, b.row), Math.max(a.row, b.row)], [c1, c2] = [Math.min(a.col, b.col), Math.max(a.col, b.col)];
		if ((r2 - r1 + 1) * (c2 - c1 + 1) > 10000) return null;
		const rows: string[] = [], cells: string[] = [];
		const prefix = m[1] !== undefined || m[2] !== undefined ? `${ref.slice(0, ref.lastIndexOf("!"))}!` : "";
		let any = false;
		for (let r = r1; r <= r2; r++) {
			const row: string[] = [];
			for (let c = c1; c <= c2; c++) {
				const f = s.cells.get(`${indexToCol(c)}${r}`)?.formula;
				const out = (hidden && s.hiddenRows?.has(r)) || (nested && !!f && /\b(?:_xlfn\.)?(?:SUBTOTAL|AGGREGATE)\s*\(/i.test(f));
				any ||= out;
				row.push(out ? "FALSE" : "TRUE");
				if (!out) cells.push(`${prefix}${indexToCol(c)}${r}`);
			}
			rows.push(row.join(","));
		}
		return { mask: any ? `{${rows.join(";")}}` : null, cells };
	}

	/**
	 * The pivot tables' answers to GETPIVOTDATA, on sheets of their own: each answer's key, and a formula showing the
	 * pivot table's cell that holds it.
	 */
	private addPivots(wb: Workbook): void {
		const taken = new Set(wb.sheets.map((s) => s.name.toLowerCase()));
		for (const [k, data] of (wb.pivots ?? []).entries()) {
			const own = wb.sheets.find((s) => s.name === data.sheet);
			const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i.exec(data.ref.split("$").join(""));
			if (!own || !m || !data.cells.length) continue;
			let name = `ingot.pivot${k + 1}`;
			while (taken.has(name)) name += "_";
			taken.add(name);
			const at = wb.sheets.length + this.extra++;
			this.model.newSheet();
			this.model.renameSheet(at, name);
			const quoted = `'${data.sheet.split("'").join("''")}'`;
			data.cells.forEach(([key, ref], r) => {
				this.model.setUserInput(at, r + 1, 1, `'${key}`);
				this.model.setUserInput(at, r + 1, 2, `=${quoted}!${ref}`);
			});
			const a = parseA1(`${m[1]}${m[2]}`)!, b = parseA1(`${m[3] ?? m[1]}${m[4] ?? m[2]}`)!;
			this.pivots.push({ data, sheet: name, rows: data.cells.length, r1: a.row, c1: a.col, r2: b.row, c2: b.col });
		}
	}

	/** GETPIVOTDATA(value, pivot table, field, item…) as a lookup in its pivot table's answers, when its value, pivot
	 *  table and fields are written out; otherwise null, and the cell keeps the value Excel saved. */
	private pivotLookup(args: string[], sheet: string): string | null {
		const text = (a: string | undefined) => (a && /^"(?:[^"]|"")*"$/.test(a) ? a.slice(1, -1).split('""').join('"') : null);
		const value = text(args[0]);
		const where = args[1] ? parseTarget(args[1].split("$").join("")) : null;
		if (value === null || !where || args.length % 2) return null;
		let on = where.sheet ?? sheet;
		if (on.startsWith("'") && on.endsWith("'")) on = on.slice(1, -1).split("''").join("'");
		on = on.toLowerCase();
		const p = this.pivots.find((x) => x.data.sheet.toLowerCase() === on && where.start.row >= x.r1 && where.start.row <= x.r2 && where.start.col >= x.c1 && where.start.col <= x.c2);
		if (!p || !p.data.values.some(([v]) => v === value.toLowerCase())) return null;
		const pairs: [string, string][] = [];
		for (let i = 2; i < args.length; i += 2) {
			const field = text(args[i]);
			// No item (Excel's way to ask for blanks) isn't one Ingot can look up.
			if (field === null || !args[i + 1]?.trim() || !p.data.fields.includes(field.toLowerCase())) return null;
			pairs.push([field.toLowerCase(), args[i + 1]!]);
		}
		pairs.sort((x, y) => (x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : 0));
		const esc = (t: string) => t.split('"').join('""');
		const key = [`"${esc(value.toLowerCase())}"`, ...pairs.map(([f, item]) => `"|${esc(f)}="&(${item})`)].join("&");
		const range = (col: string) => `'${p.sheet}'!$${col}$1:$${col}$${p.rows}`;
		return `XLOOKUP(${key},${range("A")},${range("B")},#REF!)`;
	}

	/**
	 * The cells of linked workbooks that Excel kept, on sheets of their own after the workbook's, so formulas that link to
	 * them calculate as in Excel, which uses those values until it opens the other workbook.
	 */
	private addLinks(wb: Workbook): void {
		const taken = new Set(wb.sheets.map((s) => s.name.toLowerCase()));
		(wb.links ?? []).forEach((book, b) => {
			if (!book) return;
			const own = new Map<string, string>();
			book.sheets.forEach((sheet, k) => {
				let name = `ingot.link${b + 1}.${k + 1}`;
				while (taken.has(name)) name += "_";
				taken.add(name);
				const at = wb.sheets.length + this.extra++;
				this.model.newSheet();
				this.model.renameSheet(at, name);
				for (const [ref, v] of sheet.cells) {
					const p = parseA1(ref), input = inputFor(v);
					if (p && input !== null) this.model.setUserInput(at, p.row, p.col, input);
				}
				own.set(sheet.name.toLowerCase(), `'${name}'`);
				this.linkSheets.set(`${b + 1}|${sheet.name.toLowerCase()}`, `'${name}'`);
			});
			// Its names, in its own terms ("Sheet1!$A$1"), point at those sheets too.
			for (const n of book.names) {
				if (/#REF!/i.test(n.refersTo)) continue;
				const scope = n.sheet === undefined ? "" : book.sheets[n.sheet]?.name.toLowerCase();
				if (scope === undefined) continue;
				let known = true;
				const to = n.refersTo.replace(/'((?:[^']|'')+)'!|([^\s!'[\](),;:+\-*/^&=<>"{}]+)!/g, (_m, q: string, u: string) => {
					const s = own.get((q ? q.replace(/''/g, "'") : u).toLowerCase());
					if (!s) known = false;
					return `${s}!`;
				});
				if (known) this.linkNames.set(`${b + 1}|${scope ? `${scope}!` : ""}${n.name.toLowerCase()}`, `(${to})`);
			}
		});
	}

	/** Sets a cell as if typed: "12", "hello", "=A1*2". */
	set(sheet: string, ref: string, input: string): void {
		this.setMany(sheet, [{ ref, input }]);
	}

	/** How many rows and columns a formula's results fill now; null for one that gives a single value. */
	private extentOf(sheet: string, ref: string): [number, number] | null {
		const i = this.sheet(sheet), p = parseA1(ref);
		if (!p) return null;
		const group = this.groups.find((g) => g.sheet === i && g.row === p.row && g.col === p.col);
		if (group) return group.filled;
		const at = this.model.getCellArrayStructure(i, p.row, p.col);
		if (typeof at === "string") return null;
		const size = "DynamicAnchor" in at ? at.DynamicAnchor : "ArrayAnchor" in at ? at.ArrayAnchor : null;
		return size && [size[1], size[0]];
	}

	/** Whether results of this size from this cell would run into merged cells or a table, which IronCalc doesn't look at. */
	private inTheWay(sheet: string, ref: string, size: [number, number] | null): boolean {
		const p = parseA1(ref), s = this.wb.sheets[this.sheet(sheet)];
		if (!p || !s || !size || size[0] * size[1] < 2) return false;
		const over = (r: { r1: number; c1: number; r2: number; c2: number }) => r.r1 < p.row + size[0] && r.r2 >= p.row && r.c1 < p.col + size[1] && r.c2 >= p.col;
		return !!s.merges?.some(over) || this.tables.some((t) => t.sheet === s.name && over(t));
	}

	/** Whether results of this size from this cell run into cells the file has another array formula filling. */
	private overlapsAnother(sheet: number, row: number, col: number, size: [number, number] | null): boolean {
		if (!size || size[0] * size[1] < 2) return false;
		for (const [ref, c] of this.wb.sheets[sheet]!.cells) {
			const p = c.spill && c.formula && ref !== `${indexToCol(col)}${row}` ? parseRefBody(c.spill) : null;
			if (p && p.r1! < row + size[0] && p.r2! >= row && p.c1! < col + size[1] && p.c2! >= col) return true;
		}
		return false;
	}

	/** The array formulas that fill other cells than the file says (or than when this was last asked), with their results. */
	arrays(): ArrayResult[] {
		const out: ArrayResult[] = [], lost = this.extents.size ? this.ownLost() : null;
		for (const [key, had] of this.extents) {
			const cut = key.lastIndexOf("!"), sheet = key.slice(0, cut), ref = key.slice(cut + 1);
			const now = this.extentOf(sheet, ref), p = parseA1(ref);
			if (!now || !p) continue;
			const was = this.stuck.has(key), stuck = this.inTheWay(sheet, ref, now);
			// One that follows from a call with no answer is shown, not saved, and shown again once it has one.
			if (lost?.(sheet, ref)) {
				if (stuck || (now[0] === had[0] && now[1] === had[1] && !this.heldArrays.has(key)) || now[0] * now[1] > MOST_FILLED) continue;
				this.heldArrays.add(key);
				out.push({ sheet, ref, values: this.valuesIn(this.sheet(sheet), p.row, p.col, now[0], now[1]), trusted: false });
				continue;
			}
			const again = this.heldArrays.delete(key);
			if (stuck && was) continue;
			if (!again && !stuck && !was && now[0] === had[0] && now[1] === had[1]) continue;
			if (!stuck && now[0] * now[1] > MOST_FILLED) {
				if (!this.big.has(key)) out.push({ sheet, ref, values: [], trusted: false, big: true });
				this.big.add(key);
				continue;
			}
			if (stuck) this.stuck.add(key);
			else this.stuck.delete(key);
			if (stuck) now.splice(0, 2, 1, 1);
			const values = stuck ? [["#SPILL!"]] : this.valuesIn(this.sheet(sheet), p.row, p.col, now[0], now[1]);
			const first = values[0]?.[0] ?? null, formula = this.wb.sheets[this.sheet(sheet)]?.cells.get(ref)?.formula ?? "";
			const trusted = !this.untrusted.has(key) && !this.odd.has(key) && (stuck || !isEngineGap(first, null) || isOwnError(formula, first));
			out.push({ sheet, ref, values, trusted });
			if (!trusted) continue;
			this.extents.set(key, now);
			const name = this.wb.sheets[this.sheet(sheet)]!.name, filled = this.filled.get(name) ?? new Set<string>();
			this.filled.set(name, filled);
			const each = ([rows, cols]: [number, number], f: (at: string, r: number, c: number) => void) => {
				for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) if (r || c) f(`${indexToCol(p.col + c)}${p.row + r}`, r, c);
			};
			each(had, (at) => { filled.delete(at); this.last.delete(`${name}!${at}`); });
			if (!this.groups.some((g) => g.name === name && g.row === p.row && g.col === p.col)) each(now, (at, r, c) => { filled.add(at); this.untrusted.delete(`${name}!${at}`); this.last.set(`${name}!${at}`, values[r]![c]!); });
		}
		return out;
	}

	/** Sets several cells, then recalculates once. An empty input clears the cell. Formulas set are followed from then on. */
	setMany(sheet: string, inputs: { ref: string; input: string }[]): void {
		const i = this.sheet(sheet);
		inputs: for (const { ref, input } of inputs) {
			const p = parseA1(ref);
			if (!p) throw new Error(`"${ref}" isn't a cell reference.`);
			this.groupEdited(i, p.row, p.col, input);
			const far = this.typedTo.get(i) ?? [1, 1];
			this.typedTo.set(i, [Math.max(far[0], p.row), Math.max(far[1], p.col)]);
			for (const [key, f] of this.fixed) {
				if (f.sheet !== i || p.row < f.row || p.row >= f.row + f.rows || p.col < f.col || p.col >= f.col + f.cols) continue;
				if (p.row === f.row && p.col === f.col) this.unfix(key, false);
				else if (input !== "" && !f.blocked) {
					// Something typed in its range blocks it, as it does a dynamic one, until it's cleared.
					this.model.rangeClearContents(i, f.row, f.col, f.row + f.rows - 1, f.col + f.cols - 1);
					this.model.setUserInput(i, f.row, f.col, "#SPILL!");
					f.blocked = true;
					// The file's array is its own cell from then on, so filling the range again is a change to save.
					this.extents.set(key, [1, 1]);
					for (let r = 0; r < f.rows; r++) for (let k = 0; k < f.cols; k++) if (r || k) this.filled.get(this.wb.sheets[i]!.name)?.delete(`${indexToCol(f.col + k)}${f.row + r}`);
				} else if (input === "" && !f.blocked) continue inputs;
			}
			if (input === "") this.model.setUserInput(i, p.row, p.col, "");
			else this.model.setUserInput(i, p.row, p.col, input.startsWith("=") ? `=${this.engine(input.slice(1), this.wb.sheets[i]!.name, p.row, undefined, p.col)}` : input);
		}
		for (const [key, f] of this.fixed) {
			if (!f.blocked || f.sheet !== i) continue;
			let free = true;
			for (let r = 0; r < f.rows; r++) for (let k = 0; k < f.cols; k++) if ((r || k) && this.model.getCellContent(i, f.row + r, f.col + k) !== "") free = false;
			if (!free) continue;
			f.blocked = false;
			this.setFixed(key);
		}
		this.timedEvaluate();
		this.fillGroups();
		this.fillTables();
		const own = this.wb.sheets[i]!;
		for (const { ref, input } of inputs) {
			const p = parseA1(ref)!;
			const at = `${indexToCol(p.col)}${p.row}`, key = `${own.name}!${at}`;
			this.untrusted.delete(key);
			this.odd.delete(key);
			this.stuck.delete(key);
			this.big.delete(key);
			const had = this.extents.get(key);
			if (had) for (let r = 0; r < had[0]; r++) for (let c = 0; c < had[1]; c++) if (r || c) this.filled.get(own.name)?.delete(`${indexToCol(p.col + c)}${p.row + r}`);
			this.extents.delete(key);
			if (input.startsWith("=") && this.extentOf(own.name, at)) this.extents.set(key, [1, 1]);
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
		// A cell emptied (GROUPBY results that shrank) can read as the number 0.
		if (["", "'"].includes(this.model.getCellContent(i, p.row, p.col))) return null;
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
		// FORMULATEXT of an old array formula: its own formula, in braces, rather than the one that holds its range.
		if (text.startsWith("=IF(SEQUENCE(")) for (const f of this.fixed.values()) if (text === this.model.getCellContent(f.sheet, f.row, f.col)) return `{${f.input}}`;
		return text;
	}

	private scratch = -1;

	/**
	 * Works out formulas without changing the workbook, as conditional formatting does: each on a sheet of its own, so
	 * every reference in them must name its sheet. One recalculation for all of them.
	 */
	/** Works out formulas (conditional formatting's) away from the sheets; `sheet` is the one their names belong to. */
	evaluate(formulas: string[], sheet?: string): CellValue[] {
		if (this.scratch < 0) {
			this.model.newSheet();
			this.scratch = this.wb.sheets.length + this.extra++;
		}
		const rows = formulas.map((f, k) => {
			try {
				let g = f;
				if (this.ownNames.size) g = this.writeNames(g, sheet, 0);
				if (this.wb.date1904) g = dates1904(g);
				this.model.setUserInput(this.scratch, k + 1, 1, `=${engineFormula(fromFileFormula(g))}`);
				return true;
			} catch {
				return false;
			}
		});
		this.model.evaluate();
		const out = formulas.map((_, k) => {
			if (!rows[k] || this.model.getCellType(this.scratch, k + 1, 1) === 16) return null;
			const type = this.model.getCellType(this.scratch, k + 1, 1);
			// Numbers as value() reads them: 61, not 60.9999999999999.
			if (type === 1) return this.valueAt(this.scratch, k + 1, 1);
			const text = this.model.getFormattedCellValue(this.scratch, k + 1, 1);
			return type === 4 ? text.toUpperCase() === "TRUE" : text;
		});
		for (let k = 0; k < formulas.length; k++) if (rows[k]) this.model.setUserInput(this.scratch, k + 1, 1, "");
		return out;
	}

	/** A value on any of IronCalc's sheets, by number. */
	private valueAt(i: number, row: number, col: number): CellValue {
		const type = this.model.getCellType(i, row, col);
		if (["", "'"].includes(this.model.getCellContent(i, row, col))) return null;
		if (type === 1) {
			const area = { sheet: i, row, column: col, width: 1, height: 1 };
			this.model.updateRangeStyle(area, "num_fmt", "General");
			const general = Number(this.model.getFormattedCellValue(i, row, col));
			this.model.updateRangeStyle(area, "num_fmt", EXACT);
			const exact = Number(this.model.getFormattedCellValue(i, row, col));
			return Number.isFinite(general) && sameValue(general, exact) ? general : exact;
		}
		const text = this.model.getFormattedCellValue(i, row, col);
		if (type === 4) return text.toUpperCase() === "TRUE";
		if (text === "" && this.model.getCellContent(i, row, col) === "") return null;
		return text;
	}

	/**
	 * Works out the GROUPBY and PIVOTBY cells and puts their results into IronCalc as values, then recalculates what
	 * depends on them. Each argument is worked out on a sheet of Ingot's own, spilling there. A call Ingot can't work out
	 * (a LAMBDA, a range too big) gets the results Excel saved.
	 */
	/**
	 * The groups in the order to work them out: one reading cells another's results fill comes after it, so it reads
	 * them as they now are. (One that reads them through another cell's formula isn't seen, and stays as listed.)
	 */
	private groupOrder(): typeof this.groups {
		const reads = (g: (typeof this.groups)[number]) => {
			const out: { sheet: string; r1: number; c1: number; r2: number; c2: number }[] = [];
			for (const a of g.args) mapRefs(a, (t) => {
				const p = parseRefBody(t.body);
				// A whole column (D:D) or row (2:2) has no end of its own.
				if (p) out.push({ sheet: (t.sheet ?? g.name).toLowerCase(), r1: p.r1 ?? 1, c1: p.c1 ?? 1, r2: p.r2 ?? MAX_ROW, c2: p.c2 ?? MAX_COL });
				return t.prefix + t.body;
			});
			return out;
		};
		// Results run down from the first cell and across as wide as they last were.
		const feeds = (a: (typeof this.groups)[number], b: (typeof this.groups)[number]) => a !== b && reads(b).some((r) =>
			r.sheet === a.name.toLowerCase() && r.r2 >= a.row && r.c1 <= a.col + Math.max(1, a.filled[1]) - 1 && r.c2 >= a.col);
		const left = [...this.groups], out: typeof this.groups = [];
		while (left.length) {
			const k = left.findIndex((g) => !left.some((o) => feeds(o, g)));
			// Groups reading each other's results go in the order listed.
			out.push(...left.splice(k < 0 ? 0 : k, 1));
		}
		return out;
	}

	private fillGroups(): void {
		if (!this.groups.length) return;
		if (this.groupSheet < 0) {
			this.model.newSheet();
			this.groupSheet = this.wb.sheets.length + this.extra++;
		}
		const at = this.groupSheet;
		// PIVOTBY takes 11 arguments; the blank checks go past them all.
		const WIDE = 64, BLANKS = 11;
		for (const g of this.groupOrder()) {
			// Last results out of the way first, so they don't block anything spilling.
			for (let r = 0; r < g.filled[0]; r++) {
				for (let k = 0; k < g.filled[1]; k++) {
					if ((r || k) && g.typed.has(`${indexToCol(g.col + k)}${g.row + r}`)) continue;
					this.model.setUserInput(g.sheet, g.row + r, g.col + k, "");
				}
			}
			const fn = groupFunction(g.args[g.kind === "GROUPBY" ? 2 : 3] ?? "");
			let grid: CellValue[][] | string | null = null;
			if (fn) {
				// Worked out on another sheet, so each reference names the cell's own.
				const own = `'${g.name.split("'").join("''")}'!`;
				// A whole column (A:A) or row runs to the last row or column the sheet uses, not a million cells: the cells
				// past them are empty and add nothing.
				const used = (name: string | undefined, rows: boolean) => {
					const at = name === undefined ? g.sheet : this.wb.sheets.findIndex((x) => x.name.toLowerCase() === name.toLowerCase());
					const groups = this.groups.filter((x) => x.sheet === at);
					return Math.max(1, this.usedTo(at, rows), ...groups.map((x) => rows ? x.row + (x.seen ?? x.filled)[0] + 64 : x.col + (x.seen ?? x.filled)[1] + 8));
				};
				const whole = (t: { sheet?: string; body: string }) => {
					const p = parseRefBody(t.body);
					if (!p || (p.r1 !== undefined && p.c1 !== undefined)) return t.body;
					return p.r1 === undefined ? `${indexToCol(p.c1!)}1:${indexToCol(p.c2!)}${used(t.sheet, true)}` : `A${p.r1}:${indexToCol(used(t.sheet, false))}${p.r2!}`;
				};
				const named = (a: string) => mapRefs(a, (t) => (t.sheet === undefined && parseRefBody(t.body) ? own + whole(t) : parseRefBody(t.body) ? t.prefix + whole(t) : t.prefix + t.body));
				const args = g.args.map((a, n) => (a === "" || n === (g.kind === "GROUPBY" ? 2 : 3) ? null : this.engine(named(a), g.name, g.row, undefined, g.col)));
				args.forEach((a, n) => {
					if (a === null) return;
					this.model.setUserInput(at, 1, n * WIDE + 1, `=ROWS(${a})`);
					this.model.setUserInput(at, 1, n * WIDE + 2, `=COLUMNS(${a})`);
					this.model.setUserInput(at, 2, n * WIDE + 1, `=${a}`);
					// Which of its cells are empty: "=A1:A5" shows an empty cell as 0, and GROUPBY leaves them out. (IronCalc's
					// ISBLANK takes one cell, but = "" goes cell by cell: true for an empty cell, which reads 0, or for "".)
					this.model.setUserInput(at, 2, (n + BLANKS) * WIDE + 1, `=(${a})=""`);
				});
				this.settle();
				const values = args.map((a, n): CellValue[][] | undefined => {
					if (a === null) return undefined;
					const rows = this.valueAt(at, 1, n * WIDE + 1), cols = this.valueAt(at, 1, n * WIDE + 2);
					if (typeof rows !== "number" || typeof cols !== "number" || cols > WIDE || rows * cols > 200_000) return undefined;
					if (!rows || !cols) return [];
					const got = this.valuesIn(at, 2, n * WIDE + 1, rows, cols), blank = this.valuesIn(at, 2, (n + BLANKS) * WIDE + 1, rows, cols);
					return got.map((line, r) => line.map((v, k) => (blank[r]?.[k] === true && v === 0 ? null : v)));
				});
				args.forEach((a, n) => {
					if (a === null) return;
					this.model.setUserInput(at, 1, n * WIDE + 1, "");
					this.model.setUserInput(at, 1, n * WIDE + 2, "");
					this.model.setUserInput(at, 2, n * WIDE + 1, "");
					this.model.setUserInput(at, 2, (n + BLANKS) * WIDE + 1, "");
				});
				const num = (k: number) => { const v = values[k]?.[0]?.[0]; return typeof v === "number" ? v : undefined; };
				const list = (k: number) => values[k]?.flat().filter((v): v is number => typeof v === "number");
				const flat = (k: number) => values[k]?.flat();
				const needed = g.kind === "GROUPBY" ? [0, 1] : [0, 1, 2];
				if (needed.every((k) => values[k]) && !g.args.some((a, n) => a !== "" && n !== (g.kind === "GROUPBY" ? 2 : 3) && !values[n])) {
					grid = g.kind === "GROUPBY"
						? groupBy(values[0]!, values[1]!, fn, { headers: num(3), totalDepth: num(4), sort: list(5), filter: flat(6), relationship: num(7) })
						: pivotBy(values[0]!, values[1]!, values[2]!, fn, { headers: num(4), rowTotalDepth: num(5), rowSort: list(6), colTotalDepth: num(7), colSort: list(8), filter: flat(9) });
				}
			}
			if (grid === null) {
				// The results Excel saved, unless a cell they fill has been typed in since: then #SPILL!, as in Excel.
				const typed = (c: { row: number; col: number }) => g.typed.has(`${indexToCol(c.col)}${c.row}`);
				if (g.saved.some((c) => (c.row !== g.row || c.col !== g.col) && typed(c))) {
					g.filled = [1, 1];
					this.model.setUserInput(g.sheet, g.row, g.col, "#SPILL!");
				} else for (const c of g.saved) this.model.setUserInput(g.sheet, c.row, c.col, inputFor(c.value) ?? "");
				continue;
			}
			let out = typeof grid === "string" ? [[grid]] : grid;
			// Results that would cover a cell holding something show #SPILL! instead, as in Excel.
			// (A cleared cell can keep IronCalc's text mark, "'", and is still empty.)
			const holds = (r: number, k: number) => !["", "'"].includes(this.model.getCellContent(g.sheet, g.row + r, g.col + k));
			const blocked = out.some((line, r) => line.some((_, k) => (r || k) && holds(r, k)));
			if (blocked) out = [["#SPILL!"]];
			g.filled = [Math.max(1, out.length), out.reduce((m, r) => Math.max(m, r.length), 1)];
		g.seen = [Math.max(g.seen?.[0] ?? 1, g.filled[0]), Math.max(g.seen?.[1] ?? 1, g.filled[1])];
			out.forEach((line, r) => line.forEach((v, k) => this.model.setUserInput(g.sheet, g.row + r, g.col + k, inputFor(v) ?? "")));
		}
		this.settle();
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
		this.settle();
		this.evaluateMs = Date.now() - t;
	}

	/** The cells of a sheet's data tables, and those its array formulas fill past their own cell. */
	private *tableCells(s: Workbook["sheets"][number]): Generator<string> {
		for (const t of s.dataTables ?? []) for (let r = t.r1; r <= t.r2; r++) for (let c = t.c1; c <= t.c2; c++) yield `${indexToCol(c)}${r}`;
		yield* this.filled.get(s.name) ?? [];
	}

	/**
	 * Works out the workbook's what-if data tables as Excel does: each result is its formula's, with the table's inputs put
	 * into the input cells. That takes a recalculation per row, column or cell, so a workbook with more than MAX_TABLE_RUNS
	 * of them, or that takes too long, keeps the results it had.
	 */
	private fillTables(): void {
		const tables = this.wb.sheets.flatMap((s, i) => (s.dataTables ?? []).map((t) => ({ s, i, t })));
		if (!tables.length) return;
		const runs = tables.reduce((n, { t }) => n + (t.lost ? 0 : t.twoD ? (t.r2 - t.r1 + 1) * (t.c2 - t.c1 + 1) : t.row ? t.c2 - t.c1 + 1 : t.r2 - t.r1 + 1), 0);
		// Each run is a recalculation, so a workbook that takes long to recalculate can't run many.
		if (runs > MAX_TABLE_RUNS || runs * this.evaluateMs > TABLE_MS) return this.tablesStale(tables.map((x) => x.s));
		const started = Date.now();
		const run = () => {
			if (Date.now() - started > TABLE_MS) throw new TooSlow();
			this.settle();
		};
		const results: { i: number; row: number; col: number; value: CellValue }[] = [];
		const at = (ref: string) => parseA1(ref)!;
		try {
			for (const { s, i, t } of tables) {
				if (t.lost) {
					for (let r = t.r1; r <= t.r2; r++) for (let c = t.c1; c <= t.c2; c++) results.push({ i, row: r, col: c, value: "#REF!" });
					continue;
				}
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
					// The next table reads its inputs as the sheet stands again.
					this.settle();
				}
			}
			for (const r of results) this.model.setUserInput(r.i, r.row, r.col, inputFor(r.value) ?? "");
		} catch (e) {
			if (!(e instanceof TooSlow)) throw e;
			this.tablesStale(tables.map((x) => x.s));
		} finally {
			this.settle();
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

	/**
	 * Lets TODAY() and NOW() go from the moment they were held at, as Excel does when it opens a file: the formula cells
	 * whose result that changes.
	 */
	thaw(): Recalculated[] {
		if (this.frozen === null) return [];
		this.frozen = null;
		const randoms = this.randoms;
		this.randoms = new Set();
		this.wb.sheets.forEach((s, i) => {
			const filled = this.filled.get(s.name);
			for (const [ref, c] of s.cells) {
				const p = parseA1(ref);
				if (!p || !c.formula || !(VOLATILE.test(c.formula) || randoms.has(`${s.name}!${ref}`)) || filled?.has(ref)) continue;
				const f = tableRefs(c.formula, this.tables, p.row);
				const input = `=${this.engine(c.spill ? f : legacyIntersect(f), s.name, p.row, undefined, p.col)}`, key = `${s.name}!${ref}`, block = this.fixed.get(key);
				if (block) {
					block.input = input;
					if (!block.blocked) this.setFixed(key);
				} else this.model.setUserInput(i, p.row, p.col, input);
			}
		});
		this.timedEvaluate();
		this.fillGroups();
		this.fillTables();
		return this.changedFormulaCells();
	}

	/** Each cell a formula gives a result (a data table's and an array formula's too), with what the file has for one a GROUPBY fills. */
	private *resultCells(): Generator<[sheet: string, ref: string, saved: CellValue]> {
		for (const s of this.wb.sheets) {
			for (const ref of this.tableCells(s)) yield [s.name, ref, null];
			// Every cell a GROUPBY's results fill or filled, a new one's or one that grew too: they're saved with it.
			const own = this.wb.sheets.indexOf(s);
			for (const g of [...this.groups, ...this.gone]) {
				if (g.sheet !== own) continue;
				const [rows, cols] = g.seen ?? g.filled;
				for (let r = 0; r < rows; r++) {
					for (let k = 0; k < cols; k++) {
						const ref = `${indexToCol(g.col + k)}${g.row + r}`;
						if ((!r && !k) || g.typed.has(ref) || s.cells.get(ref)?.formula) continue;
						yield [s.name, ref, s.cells.get(ref)?.value ?? null];
					}
				}
			}
			for (const [ref, c] of s.cells) if (c.formula) yield [s.name, ref, null];
		}
	}

	/** The workbook's formula cells whose result changed since the last call (or since loading). */
	changedFormulaCells(): Recalculated[] {
		const out: Recalculated[] = [], lost = this.ownLost();
		for (const [sheet, ref, saved] of this.resultCells()) {
			const key = `${sheet}!${ref}`;
			const v = this.value(sheet, ref);
			const same = sameValue(v, this.last.get(key) ?? saved);
			if (lost?.(sheet, ref)) {
				// Not saved now, so it's still to be once its call has an answer again.
				if (same && !this.held.has(key)) continue;
				this.held.add(key);
				out.push({ sheet, ref, value: v, trusted: false });
				continue;
			}
			if (!this.held.delete(key) && same) continue;
			this.last.set(key, v);
			out.push({ sheet, ref, value: v, trusted: !this.untrusted.has(key) && !this.stuck.has(key) });
		}
		return out;
	}

	/** Every formula cell's result as it stands (left out without `values`), and whether IronCalc agreed with the file on it. */
	results(values = true): Recalculated[] {
		const lost = this.ownLost();
		return [...this.resultCells()].map(([sheet, ref]) => {
			const key = `${sheet}!${ref}`;
			return { sheet, ref, value: values ? this.value(sheet, ref) : null, trusted: !lost?.(sheet, ref) && !this.untrusted.has(key) && !this.odd.has(key) && !this.stuck.has(key) };
		});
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
 * spill) rather than a problem in the spreadsheet. A result like that never replaces the value Excel saved. So with a
 * circular reference (#CIRC!): Excel shows its last value, or works it out when the file turns on iterative calculation.
 */
const ENGINE_GAPS = new Set(["#NAME?", "#ERROR!", "#N/IMPL!", "#CALC!", "#SPILL!", "#CIRC!"]);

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
		if (!c.trusted || (isEngineGap(c.value, saved) && !isOwnError(cell?.formula ?? "", c.value))) { stale = true; continue; }
		if (roundsDifferently(cell?.formula)) stale = true;
		// A cell another's results fill (GROUPBY's, FILTER's): its value is saved, and Excel lays the results out again.
		if (!cell?.formula) stale = true;
		edits.push({ sheet: c.sheet, ref: c.ref, value: c.value, resultOnly: true });
	}
	return { edits, stale };
}

/**
 * The results to save after a change made to the whole file (rows moved, a sheet deleted, rows hidden). `before` and
 * `after` are every formula's result on either side of it, and `from` says where a cell was before, or null for a new
 * one. A formula IronCalc agreed with the file on before gets its new result; any other keeps what's saved.
 */
export function movedEdits(before: Recalculated[], after: Recalculated[], wb: Workbook, from: (sheet: string, ref: string) => string | null): CellEdit[] {
	const trusted = new Map(before.map((c) => [`${c.sheet}!${c.ref}`, c.trusted]));
	const sheets = new Map(wb.sheets.map((s) => [s.name, s]));
	return after.flatMap((c): CellEdit[] => {
		const was = from(c.sheet, c.ref), cell = sheets.get(c.sheet)?.cells.get(c.ref), saved = cell?.value ?? null;
		if ((was !== null && trusted.get(was) === false) || sameValue(c.value, saved, true) || (isEngineGap(c.value, saved) && !isOwnError(cell?.formula ?? "", c.value))) return [];
		return [{ sheet: c.sheet, ref: c.ref, value: c.value, resultOnly: true }];
	});
}

/** Formulas Excel has the last word on: IronCalc's TEXT rounds halves to the even digit (TEXT(2.5,"0") is 2, where Excel
 *  has 3), and AGGREGATE can't always do what its options ask (see engineFormula). */
export const roundsDifferently = (formula: string | null | undefined): boolean => /\b(?:TEXT|AGGREGATE)\s*\(/i.test(formula ?? "");

/** Whether an error is what Excel gives too for a formula typed: results with no room, or a FILTER that finds nothing. */
export const isOwnError = (formula: string, result: CellValue): boolean => result === "#SPILL!" || (result === "#CALC!" && /\bFILTER\s*\(/i.test(formula));

export function isEngineGap(result: CellValue, saved: CellValue): boolean {
	return typeof result === "string" && ENGINE_GAPS.has(result) && result !== saved;
}

/**
 * Whether two results are the same but for the last digits, however small they are (2E-15 isn't 1E-15). Against what a
 * file has `saved`, so are the traces two apps leave where the answer is 0 (=0.1+0.2-0.3, =SIN(PI())).
 */
export function sameValue(a: CellValue, b: CellValue, saved = false): boolean {
	if (typeof a === "number" && typeof b === "number") {
		const off = Math.abs(a - b);
		return off <= 1e-12 * Math.max(Math.abs(a), Math.abs(b)) || (saved && off <= (a && b ? 1e-15 : 1e-12));
	}
	return a === b;
}

