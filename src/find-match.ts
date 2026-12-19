// Find and replace in a workbook: matches what cells show and the formulas behind them, on every sheet, in reading
// order (sheet by sheet, row by row).
import type { Workbook } from "./xlsx";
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

/** Cells whose shown text or formula has `query` in it (or is it, with `wholeCell`). */
export function findAll(wb: Workbook, query: string, o: FindOptions = {}): Match[] {
	const pattern = findPattern(query, o);
	if (!pattern) return [];
	const out: Match[] = [];
	wb.sheets.forEach((s, i) => {
		if (o.sheet !== undefined && o.sheet !== i) return;
		const here: Match[] = [];
		for (const [ref, cell] of s.cells) {
			const hit = pattern.test(cell.text) || (!!cell.formula && pattern.test(`=${cell.formula}`)) || (!!cell.formula && !o.wholeCell && pattern.test(cell.formula)) || (typeof cell.value === "string" && pattern.test(cell.value));
			if (!hit) continue;
			const p = parseA1(ref);
			if (p) here.push({ sheet: i, ref, row: p.row, col: p.col });
		}
		here.sort((a, b) => a.row - b.row || a.col - b.col);
		out.push(...here);
	});
	return out;
}

/** `text` with every match of `query` swapped for `replacement` (taken as it is: no $1 and the like). */
export function replaceAll(text: string, query: string, replacement: string, o: FindOptions = {}): string {
	const pattern = findPattern(query, o, true);
	if (!pattern) return text;
	return text.replace(pattern, (m) => (m === "" ? m : replacement));
}
