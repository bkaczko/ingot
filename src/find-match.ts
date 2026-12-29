// Find and replace in a workbook: matches what cells show and the formulas behind them, on every sheet, in reading
// order (sheet by sheet, row by row).
import type { Cell, Sheet, Workbook } from "./xlsx";
import { blockFinder } from "./blocks";
import { parseRefBody } from "./refs";
import { parseA1 } from "./xlsx";

export interface Match {
	sheet: number;
	ref: string;
	row: number;
	col: number;
}

/** Excel's Find options. */
export interface FindOptions {
	/** Match case: "Total" doesn't find "total". */
	matchCase?: boolean;
	/** Match entire cell contents: the whole of what's shown, or of the formula, is the match. */
	wholeCell?: boolean;
	/** Within the sheet on screen, not the whole workbook: its number. */
	sheet?: number;
	/** A formula as it's shown to edit, "=" first, when that isn't as it's kept (in German, say). */
	shown?: (formula: string) => string;
}

/**
 * The query as a pattern, with Excel's wildcards: * any run of characters, ? any one, and ~ before either (or itself)
 * for the character itself.
 */
export function findPattern(query: string, o: FindOptions = {}, global = false): RegExp | null {
	if (!query) return null;
	let body = "";
	for (let i = 0; i < query.length; i++) {
		const ch = query[i]!;
		if (ch === "~" && i + 1 < query.length && "*?~".includes(query[i + 1]!)) body += `\\${query[++i]!}`;
		else if (ch === "*") body += "[\\s\\S]*";
		else if (ch === "?") body += "[\\s\\S]";
		else body += ch.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");
	}
	// A leading or trailing * finds nothing more than the rest does, but would make each match run to the text's end.
	if (!o.wholeCell && !global) body = body.replace(/^(\[\\s\\S\]\*)+|(\[\\s\\S\]\*)+$/g, "") || "[\\s\\S]*";
	return new RegExp(o.wholeCell ? `^(?:${body})$` : body, `${o.matchCase ? "" : "i"}${global ? "g" : ""}`);
}

/** Whether a cell holds a picture, which the file keeps as #VALUE! with the picture behind it. */
export const inPicture = (cell: Cell | undefined): boolean => !!cell?.vm && !cell.formula && cell.value === "#VALUE!";

/**
 * Says which cells Replace leaves alone: those an array formula's or data table's results fill, which aren't typed there,
 * and the formulas of old (Ctrl+Shift+Enter) arrays too, which would lose their range. One in a single cell has none to lose,
 * but with `old` it's left as well: an Excel file has no way to change it.
 */
export function heldCells(sheet: Sheet, old: boolean): (ref: string) => boolean {
	const blocks: { r1: number; c1: number; r2: number; c2: number; own?: string }[] = [...(sheet.dataTables ?? [])];
	for (const [ref, c] of sheet.cells) {
		const b = c.spill && c.formula ? parseRefBody(c.spill) : null;
		if (!b?.r1 || !b.c1) continue;
		const r2 = b.r2 ?? b.r1, c2 = b.c2 ?? b.c1, own = c.dynamic || (!old && r2 === b.r1 && c2 === b.c1);
		if (!own || r2 > b.r1 || c2 > b.c1) blocks.push({ r1: b.r1, c1: b.c1, r2, c2, ...(own ? { own: ref } : {}) });
	}
	const at = blockFinder(blocks, (b) => b);
	return (ref) => {
		const p = parseA1(ref);
		return !!p && !!at(p.row, p.col, (b) => b.own !== ref);
	};
}

/** Cells whose shown text or formula has `query` in it (or is it, with `wholeCell`). */
export function findAll(wb: Workbook, query: string, o: FindOptions = {}): Match[] {
	const pattern = findPattern(query, o);
	if (!pattern) return [];
	const out: Match[] = [];
	wb.sheets.forEach((s, i) => {
		if (o.sheet !== undefined && o.sheet !== i) return;
		const here: Match[] = [];
		for (const [ref, cell] of s.cells) {
			if (inPicture(cell)) continue;
			const f = cell.formula ? o.shown?.(cell.formula) ?? `=${cell.formula}` : "";
			const hit = pattern.test(cell.text) || (!!f && pattern.test(f)) || (!!f && !o.wholeCell && pattern.test(f.slice(1))) || (typeof cell.value === "string" && pattern.test(cell.value));
			if (!hit) continue;
			const p = parseA1(ref);
			if (p) here.push({ sheet: i, ref, row: p.row, col: p.col });
		}
		here.sort((a, b) => a.row - b.row || a.col - b.col);
		for (const m of here) out.push(m);
	});
	return out;
}

/** `text` with every match of `query` swapped for `replacement` (taken as it is: no $1 and the like). */
export function replaceAll(text: string, query: string, replacement: string, o: FindOptions = {}): string {
	const pattern = findPattern(query, o, true);
	if (!pattern) return text;
	return text.replace(pattern, (m) => (m === "" ? m : replacement));
}

/**
 * Rich text's runs with every match swapped, as Excel's Replace does: each replacement takes the look of the character
 * its match began at, and the rest of the text keeps its own.
 */
export function replaceRuns<R extends { text: string }>(runs: R[], query: string, replacement: string, o: FindOptions = {}): R[] {
	const pattern = findPattern(query, o, true);
	const text = runs.map((r) => r.text).join("");
	if (!pattern) return runs;
	// The run each character of the text is in.
	const owner: number[] = [];
	runs.forEach((r, k) => { for (let i = 0; i < r.text.length; i++) owner.push(k); });
	const out: R[] = [];
	const push = (k: number, s: string) => {
		if (!s) return;
		const last = out[out.length - 1];
		if (last && (last as unknown as { _k: number })._k === k) last.text += s;
		else out.push(Object.assign({ ...runs[k]!, text: s }, { _k: k }));
	};
	const keep = (from: number, to: number) => { for (let i = from; i < to; i++) push(owner[i]!, text[i]!); };
	let at = 0;
	for (let m = pattern.exec(text); m; m = pattern.exec(text)) {
		if (m[0] === "") {
			pattern.lastIndex++;
			continue;
		}
		keep(at, m.index);
		push(owner[m.index]!, replacement);
		at = m.index + m[0].length;
	}
	keep(at, text.length);
	return out.map((r) => {
		const { _k, ...rest } = r as unknown as { _k: number } & R;
		void _k;
		return rest as unknown as R;
	});
}
