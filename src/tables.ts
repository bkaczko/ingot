// Excel tables: a column's name is the text in its heading, and formulas read the column by that name (Sales[Qty]).
import type { CellEdit } from "./xlsx-write";
import { escapeText, unescapeText } from "./xlsx";
import { parseRefBody } from "./refs";

export interface ColumnRename {
	/** The table's names, lowercase. */
	tables: string[];
	from: string;
	to: string;
}

const children = (el: Element, name: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);

/** A column's name as Excel writes it in an attribute: a line break as _x000a_, a tab as _x0009_. */
export const columnAttr = (name: string): string => escapeText(name).replace(/[\n\t]/g, (c) => `_x000${c === "\n" ? "a" : "9"}_`);

/** A column's name, from its <tableColumn>. */
export const columnName = (el: Element): string => unescapeText(el.getAttribute("name") ?? "");

/**
 * Renames a table's columns for edits to its headings. A heading is always text, and unlike the others: the edits
 * returned are the ones given, with headings made so as Excel does (an emptied one becomes "Column1").
 */
export function nameColumns(doc: Document, edits: CellEdit[]): { edits: CellEdit[]; renamed: ColumnRename[] } {
	const none = { edits, renamed: [] };
	const table = doc.documentElement;
	const p = parseRefBody(table.getAttribute("ref") ?? "");
	if (!p || p.r1 === undefined || p.c1 === undefined || table.getAttribute("headerRowCount") === "0") return none;
	const list = children(table, "tableColumns")[0];
	const cols = list ? children(list, "tableColumn") : [];
	if (cols.length !== p.c2! - p.c1 + 1) return none;
	const names = cols.map(columnName);
	const before = [...names];
	const tables = [table.getAttribute("name"), table.getAttribute("displayName")].filter((n): n is string => !!n).map((n) => n.toLowerCase());
	const column = (e: CellEdit): number => {
		const at = parseRefBody(e.ref);
		return e.resultOnly || !at || at.r1 !== p.r1 || at.c1 === undefined || at.c1 < p.c1! || at.c1 > p.c2! ? -1 : at.c1 - p.c1!;
	};
	// Names about to change are free, so two headings can swap (and Undo puts back what was there).
	const waiting = new Set(edits.map(column));
	const out = edits.map((e): CellEdit => {
		const i = column(e);
		if (i < 0) return e;
		waiting.delete(i);
		const taken = new Set(names.filter((_, j) => j !== i && !waiting.has(j)).map((n) => n.toLowerCase()));
		const base = typeof e.value === "boolean" ? String(e.value).toUpperCase() : String(e.value ?? "");
		let name = base;
		for (let n = base ? 2 : 1; !name || taken.has(name.toLowerCase()); n++) name = `${base || "Column"}${n}`;
		if (name !== names[i]) {
			names[i] = name;
			cols[i]!.setAttribute("name", columnAttr(name));
		}
		return { sheet: e.sheet, ref: e.ref, value: name, ...(e.style !== undefined ? { style: e.style } : {}) };
	});
	const renamed = names.flatMap((to, i) => (to === before[i] ? [] : [{ tables, from: before[i]!, to }]));
	return { edits: out, renamed };
}

/** A formula with the table columns it reads by name renamed. */
export function renameColumns(formula: string, renamed: ColumnRename[]): string {
	if (!formula.includes("[")) return formula;
	// Text and quoted sheet names; or a name and the brackets straight after it, in which ' marks the next character.
	return formula.replace(/"(?:[^"]|"")*"|'(?:[^']|'')*'(?=!)|([\p{L}_\\][\p{L}\p{N}._\\]*)\[((?:'.|[^'[\]]|\[(?:'.|[^'[\]])*\])*)\]/gsu, (all: string, table: string | undefined, inside: string | undefined) => {
		if (table === undefined || inside === undefined) return all;
		const mine = renamed.filter((r) => r.tables.includes(table.toLowerCase()));
		if (!mine.length) return all;
		const now = (name: string): string | null => {
			const cur = name.replace(/'(.)/gs, "$1").toLowerCase();
			return mine.find((r) => r.from.toLowerCase() === cur)?.to.replace(/['[\]#@]/g, "'$&") ?? null;
		};
		if (inside.includes("[")) return `${table}[${inside.replace(/\[((?:'.|[^'[\]])*)\]/gs, (b: string, n: string) => { const to = now(n); return to === null ? b : `[${to}]`; })}]`;
		const row = inside.startsWith("@") ? "@" : "";
		const to = now(inside.slice(row.length));
		if (to === null) return all;
		return /^[\p{L}\p{N} _.]*$/u.test(to) && !row ? `${table}[${to}]` : `${table}[${row}[${to}]]`;
	});
}
