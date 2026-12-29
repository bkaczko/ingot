// The formula graph: which parts of a workbook feed which. Cells filled with the same formula (a column filled down, a
// row filled across) collapse into one block, and the plain values that formulas read group into runs of inputs, so a
// model with thousands of formulas draws as tens of nodes, not a hairball of cells.
import { Sheet, TableDef, Workbook, cellLabels, colToIndex, indexToCol, parseTarget } from "./xlsx";

export type NodeKind = "block" | "input" | "constant" | "external" | "sheet";

export interface GraphNode {
	id: string;
	kind: NodeKind;
	/** The sheet it's on; "" for constants and other workbooks. */
	sheet: string;
	/** "B2:B40" for cells; the value for a constant; the name for a named constant. */
	range: string;
	cells: number;
	/** What it is, guessed from nearby text: "Groceries · Avg/mo". May be "". */
	label: string;
	/** The formula of a block's first cell. */
	formula?: string;
	/** Reads cells it names only at run time (INDIRECT, OFFSET, table columns), so some of what feeds it isn't drawn. */
	dynamic?: boolean;
	/** Numbers typed into the formula rather than read from a cell, e.g. 0.0725. */
	hardcoded?: string[];
}

/** `from` feeds `to`: `to`'s formula reads `from`. */
export interface GraphEdge {
	from: string;
	to: string;
}

export interface FormulaGraph {
	nodes: GraphNode[];
	edges: GraphEdge[];
}

interface Rect {
	r1: number;
	c1: number;
	r2: number;
	c2: number;
}

/** A reference as written in a block's first cell; `abs` marks the parts with a $ that don't move when filled. */
interface Ref {
	/** Sheet name, or undefined for the formula's own sheet. */
	sheet?: string;
	external?: string;
	rect: Rect;
	abs: { r1: boolean; c1: boolean; r2: boolean; c2: boolean };
	/** Whole columns (A:C) or whole rows (2:4). */
	whole?: "cols" | "rows";
}

interface Parsed {
	/** The formula with every reference written relative to its cell, so filled-down copies share it. */
	key: string;
	refs: Ref[];
	names: string[];
	/** Names written with the sheet they belong to (Data!Rate). */
	scoped: { sheet: string; name: string }[];
	numbers: string[];
	dynamic: boolean;
}

const MAX_ROW = 1048576;
const MAX_COL = 16384;

const SHEET = String.raw`(?:'((?:[^']|'')+)'|(\[\d+\][^\s!'"(),;=<>+\-*/^&]*|[\p{L}_][\p{L}\p{N}_.]*(?::[\p{L}_][\p{L}\p{N}_.]*)?))!`;
const CELL = String.raw`\$?[A-Z]{1,3}\$?\d+`;
// One token at a time, left to right: a string, a reference (with or without its sheet), a name or function, a number.
const TOKEN = new RegExp(
	String.raw`("(?:[^"]|"")*")` +
		String.raw`|(?:${SHEET})?(${CELL}(?::${CELL})?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![\p{L}\p{N}_(.!\[])` +
		String.raw`|(?:${SHEET})?([\p{L}_\\][\p{L}\p{N}_.]*)(\s*[(\[])?` +
		String.raw`|(\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\.\d+)`,
	"giu",
);

const DYNAMIC_FUNCTIONS = new Set(["INDIRECT", "OFFSET"]);

function part(s: string): { abs: boolean; col?: number; row?: number } {
	const abs = s.startsWith("$");
	const t = s.replace(/\$/g, "");
	return /^\d+$/.test(t) ? { abs, row: Number(t) } : { abs, col: colToIndex(t) };
}

function parseRef(body: string): Omit<Ref, "sheet" | "external"> | null {
	const [a, b = a] = body.split(":") as [string, string?];
	const cell = /^(\$?)([A-Z]{1,3})(\$?)(\d+)$/;
	const ma = cell.exec(a);
	const mb = cell.exec(b);
	if (ma && mb) {
		const rect = { r1: Number(ma[4]), c1: colToIndex(ma[2]!), r2: Number(mb[4]), c2: colToIndex(mb[2]!) };
		return { rect, abs: { r1: !!ma[3], c1: !!ma[1], r2: !!mb[3], c2: !!mb[1] } };
	}
	const pa = part(a);
	const pb = part(b);
	if (pa.col !== undefined && pb.col !== undefined) {
		return { rect: { r1: 1, c1: pa.col, r2: MAX_ROW, c2: pb.col }, abs: { r1: true, c1: pa.abs, r2: true, c2: pb.abs }, whole: "cols" };
	}
	if (pa.row !== undefined && pb.row !== undefined) {
		return { rect: { r1: pa.row, c1: 1, r2: pb.row, c2: MAX_COL }, abs: { r1: pa.abs, c1: true, r2: pb.abs, c2: true }, whole: "rows" };
	}
	return null;
}

/** What a formula needs to know about its workbook to resolve table names, spilled ranges and 3D references. */
export interface FormulaContext {
	/** The sheet the formula is on. */
	sheet: string;
	/** Every sheet, in tab order (a 3D reference spans the tabs between two sheets). */
	sheets: string[];
	tables: TableDef[];
	/** Array formulas' result ranges, by lower-case sheet name, then anchor cell: "A1" → "A1:A10". */
	spills: Map<string, Map<string, string>>;
}

export function formulaContext(wb: Workbook, sheet: string, spills = spillRanges(wb)): FormulaContext {
	return { sheet, sheets: wb.sheets.map((s) => s.name), tables: wb.tables ?? [], spills };
}

export function spillRanges(wb: Workbook): Map<string, Map<string, string>> {
	const out = new Map<string, Map<string, string>>();
	for (const sheet of wb.sheets) {
		const m = new Map<string, string>();
		for (const [ref, cell] of sheet.cells) if (cell.spill) m.set(ref, cell.spill);
		if (m.size) out.set(sheet.name.toLowerCase(), m);
	}
	return out;
}

const quote = (sheet: string) => `'${sheet.replace(/'/g, "''")}'`;
const unquote = (s: string) => s.replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
const absolute = (range: string) => range.replace(/\$?([A-Z]{1,3})\$?(\d+)/g, (_m, c: string, r: string) => `$${c}$${r}`);

const THREE_D = /(^|[^\p{L}\p{N}_.'\]])(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_.]*:[\p{L}_][\p{L}\p{N}_.]*))!(\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)/gu;
const SPILL = /(^|[^\p{L}\p{N}_.$'])((?:'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*)!)?\$?([A-Z]{1,3})\$?(\d+)#/gu;

/**
 * Rewrites what the tokenizer can't follow into plain references: Sales[Amount] and [@Amount] become the cells of that
 * table column, A1# becomes the range A1's array formula fills, and Jan:Mar!B4 becomes B4 on every sheet from Jan to
 * Mar. Anything it can't resolve is left as written, and the formula is then marked as partly untraceable.
 */
export function expandReferences(formula: string, row: number, col: number, ctx: FormulaContext): string {
	// INDIRECT of fixed text, INDIRECT("'Cash flow'!F8"), always means the same cells.
	formula = formula.replace(/(?:_xlfn\.)?INDIRECT\(\s*"((?:[^"]|"")*)"\s*\)/gi, (m, text: string) => {
		const ref = text.replace(/""/g, '"');
		return parseTarget(ref) ? ref : m;
	});
	if (!/[[#:]/.test(formula)) return formula;
	const lower = ctx.sheets.map((x) => x.toLowerCase());
	return expandTables(formula, row, col, ctx).split('"').map((part, i) => i % 2 ? part : part
		.replace(THREE_D, (m, before: string, quoted: string | undefined, bare: string | undefined, ref: string) => {
			const span = (quoted !== undefined ? quoted.replace(/''/g, "'") : bare!).split(":");
			if (span.length !== 2) return m;
			const a = lower.indexOf(span[0]!.toLowerCase()), b = lower.indexOf(span[1]!.toLowerCase());
			if (a < 0 || b < 0) return m;
			return before + ctx.sheets.slice(Math.min(a, b), Math.max(a, b) + 1).map((x) => `${quote(x)}!${ref}`).join(",");
		})
		.replace(SPILL, (_m, before: string, prefix: string | undefined, c: string, r: string) => {
			const sheet = prefix ? unquote(prefix.slice(0, -1)) : ctx.sheet;
			const range = ctx.spills.get(sheet.toLowerCase())?.get(`${c}${r}`);
			return `${before}${prefix ?? ""}${absolute(range ?? `${c}${r}`)}`;
		}),
	).join('"');
}

/** Table[Column], Table[[#Headers],[A]:[B]], Table[@Column] and, inside a table, [@Column], as cell ranges. */
function expandTables(formula: string, row: number, col: number, ctx: FormulaContext): string {
	if (!ctx.tables.length || !formula.includes("[")) return formula;
	const byName = new Map(ctx.tables.map((t) => [t.name.toLowerCase(), t]));
	// The table this formula sits in, for references that leave the table name out.
	const own = ctx.tables.find((t) => {
		const r = t.sheet === ctx.sheet ? parseTarget(t.ref) : null;
		return !!r && row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col;
	});
	let out = "";
	let inString = false;
	for (let i = 0; i < formula.length; i++) {
		const ch = formula[i]!;
		if (ch === '"') inString = !inString;
		// [1]Sheet!A1 points at another workbook, not a table.
		if (inString || ch !== "[" || /^\[\d+\]/.test(formula.slice(i))) {
			out += ch;
			continue;
		}
		// Table names can be in any language: Tablo_kaynağından[...].
		const name = /([\p{L}_\\][\p{L}\p{N}_.]*)$/u.exec(out)?.[1];
		const table = name ? byName.get(name.toLowerCase()) : /[\p{L}\p{N}_.\]]$/u.test(out) ? undefined : own;
		const end = closingBracket(formula, i);
		const range = table && end > i ? tableRange(table, formula.slice(i + 1, end), row) : null;
		if (!table || !range) {
			out += ch;
			continue;
		}
		out = (name ? out.slice(0, -name.length) : out) + `${quote(table.sheet)}!${range}`;
		i = end;
	}
	return out;
}

/** Where the bracket opened at `open` closes; a ' escapes the character after it, as in column names. */
function closingBracket(s: string, open: number): number {
	let depth = 0;
	for (let i = open; i < s.length; i++) {
		const ch = s[i];
		if (ch === "'") i++;
		else if (ch === "[") depth++;
		else if (ch === "]" && --depth === 0) return i;
	}
	return -1;
}

/** The cells a table reference means, given what's between its outer brackets; null if it names no known column. */
function tableRange(t: TableDef, inner: string, row: number): string | null {
	const box = parseTarget(t.ref);
	if (!box) return null;
	const items: string[] = [];
	if (!inner.trim()) items.push("#Data");
	else if (!inner.includes("[")) items.push(inner.trim());
	else {
		// [#Headers],[A]:[B] → "#Headers", "A:B"; @[Col] → "@Col".
		for (const raw of inner.split(/,(?![^[]*\])/)) {
			const item = raw.trim();
			if (item.startsWith("@")) items.push(`@${item.slice(1).replace(/^\[|\]$/g, "")}`);
			else items.push(item.replace(/\]\s*:\s*\[/, ":").replace(/^\[|\]$/g, ""));
		}
	}
	const dataTop = box.start.row + t.headerRows, dataBottom = box.end.row - t.totalsRows;
	let r1 = Infinity, r2 = -Infinity, thisRow = false;
	let cols: [number, number] | null = null;
	const useRows = (a: number, b: number) => {
		r1 = Math.min(r1, a);
		r2 = Math.max(r2, b);
	};
	const colIndex = (name: string) => {
		const want = name.replace(/'(.)/gs, "$1").toLowerCase();
		const exact = t.columns.findIndex((c) => c.toLowerCase() === want);
		return exact >= 0 ? exact : t.columns.findIndex((c) => c.trim().toLowerCase() === want.trim());
	};
	for (let item of items) {
		if (item.startsWith("@")) {
			thisRow = true;
			item = item.slice(1);
			if (!item) continue;
		}
		const special = item.toLowerCase();
		if (special === "#all") useRows(box.start.row, box.end.row);
		else if (special === "#data") useRows(dataTop, dataBottom);
		else if (special === "#headers") useRows(box.start.row, dataTop - 1);
		else if (special === "#totals") useRows(dataBottom + 1, box.end.row);
		else if (special === "#this row") thisRow = true;
		else {
			const [a, b = a] = item.split(":") as [string, string?];
			const ia = colIndex(a), ib = colIndex(b);
			if (ia < 0 || ib < 0) return null;
			cols = [box.start.col + Math.min(ia, ib), box.start.col + Math.max(ia, ib)];
		}
	}
	const [c1, c2] = cols ?? [box.start.col, box.end.col];
	if (thisRow) return `$${indexToCol(c1)}${row}:$${indexToCol(c2)}${row}`;
	if (r1 === Infinity) useRows(dataTop, dataBottom);
	if (r1 > r2) return null;
	return `$${indexToCol(c1)}$${r1}:$${indexToCol(c2)}$${r2}`;
}

/** Splits a formula (without its "=") into what it reads. `row`/`col` place it, for the fill-independent key. */
export function parseFormula(raw: string, row: number, col: number, ctx?: FormulaContext): Parsed {
	const formula = ctx ? expandReferences(raw, row, col, ctx) : raw;
	const out: Parsed = { key: "", refs: [], names: [], scoped: [], numbers: [], dynamic: false };
	let key = "";
	let last = 0;
	for (const m of formula.matchAll(TOKEN)) {
		const [whole, str, quoted, bare, ref, ofQuoted, ofBare, ident, call, num] = m;
		key += formula.slice(last, m.index);
		last = m.index + whole.length;
		if (str !== undefined) {
			key += str;
		} else if (ref !== undefined) {
			const p = parseRef(ref.toUpperCase());
			const sheetName = quoted !== undefined ? quoted.replace(/''/g, "'") : bare;
			const ext = sheetName ? /^\[(\d+)\]/.exec(sheetName) : null;
			if (!p || sheetName?.includes(":")) {
				// 3D references (Sheet1:Sheet3!A1) span sheets by position; not drawn.
				out.dynamic = true;
				key += whole;
				continue;
			}
			out.refs.push({ ...p, sheet: ext ? undefined : sheetName, external: ext ? ext[1] : undefined });
			const rel = (n: number, base: number, abs: boolean, what: "R" | "C") => (abs ? `${what}${n}` : `${what}[${n - base}]`);
			const { rect, abs } = p;
			key += `${sheetName === undefined ? "" : `'${sheetName}'!`}${p.whole === "cols" ? "" : rel(rect.r1, row, abs.r1, "R")}${p.whole === "rows" ? "" : rel(rect.c1, col, abs.c1, "C")}:${p.whole === "cols" ? "" : rel(rect.r2, row, abs.r2, "R")}${p.whole === "rows" ? "" : rel(rect.c2, col, abs.c2, "C")}`;
		} else if (ident !== undefined) {
			key += whole;
			const of = ofQuoted !== undefined ? ofQuoted.replace(/''/g, "'") : ofBare, book = of === undefined ? null : /^\[(\d+)\]/.exec(of);
			if (book?.[1] === "0" && !call?.trim()) {
				// [0] is the workbook itself.
				const sheet = of!.slice(3);
				if (sheet) out.scoped.push({ sheet, name: ident });
				else out.names.push(ident);
				continue;
			}
			if (book) {
				out.refs.push({ rect: { r1: 1, c1: 1, r2: 1, c2: 1 }, abs: { r1: true, c1: true, r2: true, c2: true }, external: book[1] });
				continue;
			}
			if (of !== undefined && !call?.trim()) {
				out.scoped.push({ sheet: of, name: ident });
				continue;
			}
			const name = ident.toUpperCase().replace(/^_XLFN\.|^_XLWS\./, "");
			if (call?.trim() === "(") {
				if (DYNAMIC_FUNCTIONS.has(name)) out.dynamic = true;
			} else if (call?.trim() === "[") {
				out.dynamic = true; // Table1[Amount]: a table column
			} else if (name !== "TRUE" && name !== "FALSE") {
				out.names.push(ident);
			}
		} else if (num !== undefined) {
			key += whole;
			// Small whole numbers are usually arguments (ROUND(x, 2), a VLOOKUP column), not values someone typed in.
			if (num.includes(".") || /[eE]/.test(num) || Number(num) >= 10) out.numbers.push(String(Number(num)));
		} else {
			key += whole;
		}
	}
	out.key = key + formula.slice(last);
	return out;
}

const intersects = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

const rangeText = (r: Rect) => {
	const a = `${indexToCol(r.c1)}${r.r1}`;
	const b = `${indexToCol(r.c2)}${r.r2}`;
	return a === b ? a : `${a}:${b}`;
};

const cellRef = (row: number, col: number) => `${indexToCol(col)}${row}`;

function splitRef(ref: string): { row: number; col: number } {
	const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
	return { col: colToIndex(m[1]!), row: Number(m[2]) };
}

/** Groups cells into rectangles: runs down each column, then side-by-side runs with the same rows joined. */
function rectangles(cells: { row: number; col: number }[]): Rect[] {
	cells.sort((a, b) => a.col - b.col || a.row - b.row);
	const runs: Rect[] = [];
	for (const c of cells) {
		const prev = runs[runs.length - 1];
		if (prev && prev.c1 === c.col && prev.r2 === c.row - 1) prev.r2 = c.row;
		else runs.push({ r1: c.row, c1: c.col, r2: c.row, c2: c.col });
	}
	const byRows = new Map<string, Rect[]>();
	for (const r of runs) {
		const k = `${r.r1}:${r.r2}`;
		const list = byRows.get(k) ?? [];
		const prev = list[list.length - 1];
		if (prev && prev.c2 === r.c1 - 1) prev.c2 = r.c1;
		else list.push(r);
		byRows.set(k, list);
	}
	return [...byRows.values()].flat();
}

function label(sheet: Sheet, rect: Rect): string {
	const l = cellLabels(sheet, cellRef(rect.r1, rect.c1));
	// A column of values is named by its header, a row by its row label.
	if (rect.r2 > rect.r1 && rect.c2 === rect.c1) return l.col ?? l.row ?? "";
	if (rect.c2 > rect.c1 && rect.r2 === rect.r1) return l.row ?? l.col ?? "";
	// One cell in a list (a label, then its value: "Tax rate  0.25") is named by its row alone. In a table, with values
	// beside it, both are needed: "Rent · Year 1".
	if (rect.r1 === rect.r2 && rect.c1 === rect.c2) {
		const isValue = (col: number) => {
			const c = sheet.cells.get(cellRef(rect.r1, col));
			return !!c && (!!c.formula || typeof c.value === "number");
		};
		if (!isValue(rect.c1 - 1) && !isValue(rect.c1 + 1)) return l.row ?? l.col ?? "";
	}
	return [l.row, l.col].filter(Boolean).join(" · ");
}

interface Placed {
	id: string;
	rect: Rect;
}

/** Builds the graph of a workbook. Formulas in a block share their shape, so only each block's first cell is read for references. */
export function buildGraph(wb: Workbook): FormulaGraph {
	const nodes: GraphNode[] = [];
	const edges = new Map<string, GraphEdge>();
	const sheetByName = new Map(wb.sheets.map((s) => [s.name.toLowerCase(), s]));
	const placed = new Map<string, Placed[]>(); // sheet name → blocks and inputs on it
	const spills = spillRanges(wb);
	const contexts = new Map(wb.sheets.map((s) => [s, formulaContext(wb, s.name, spills)]));
	const add = (from: string, to: string) => {
		if (from !== to) edges.set(`${from}\u0000${to}`, { from, to });
	};

	// Blocks: formula cells grouped by shape, then by position.
	interface Block { node: GraphNode; sheet: Sheet; rect: Rect; parsed: Parsed }
	const blocks: Block[] = [];
	const blockAt = new Map<string, Block>(); // "Sheet!A1" → the block that cell belongs to
	for (const sheet of wb.sheets) {
		const byKey = new Map<string, { cells: { row: number; col: number }[]; first: Parsed }>();
		for (const [ref, cell] of sheet.cells) {
			if (!cell.formula) continue;
			const at = splitRef(ref);
			const p = parseFormula(cell.formula, at.row, at.col, contexts.get(sheet));
			const group = byKey.get(p.key);
			if (group) group.cells.push(at);
			else byKey.set(p.key, { cells: [at], first: p });
		}
		const list: Placed[] = [];
		for (const { cells } of byKey.values()) {
			for (const rect of rectangles(cells)) {
				const firstRef = cellRef(rect.r1, rect.c1);
				const formula = sheet.cells.get(firstRef)!.formula!;
				const parsed = parseFormula(formula, rect.r1, rect.c1, contexts.get(sheet));
				const id = `${sheet.name}!${rangeText(rect)}`;
				const node: GraphNode = {
					id, kind: "block", sheet: sheet.name, range: rangeText(rect),
					cells: (rect.r2 - rect.r1 + 1) * (rect.c2 - rect.c1 + 1),
					label: label(sheet, rect), formula,
					dynamic: parsed.dynamic || undefined,
					hardcoded: parsed.numbers.length ? [...new Set(parsed.numbers)] : undefined,
				};
				const block = { node, sheet, rect, parsed };
				blocks.push(block);
				for (let r = rect.r1; r <= rect.r2; r++) for (let c = rect.c1; c <= rect.c2; c++) blockAt.set(`${sheet.name}!${cellRef(r, c)}`, block);
				list.push({ id, rect });
				nodes.push(node);
			}
		}
		placed.set(sheet.name, list);
	}

	// An array formula's results fill cells that hold no formula of their own; they belong to the formula's block, not
	// to the inputs.
	const spilled = new Map<string, Set<string>>();
	for (const sheet of wb.sheets) {
		const anchors = spills.get(sheet.name.toLowerCase());
		if (!anchors) continue;
		const set = new Set<string>();
		for (const [anchor, range] of anchors) {
			const t = parseTarget(range);
			const owner = blockAt.get(`${sheet.name}!${anchor}`);
			if (!t || !owner) continue;
			const rect = { r1: t.start.row, c1: t.start.col, r2: t.end.row, c2: t.end.col };
			placed.get(sheet.name)!.push({ id: owner.node.id, rect });
			for (let r = rect.r1; r <= rect.r2; r++) for (let c = rect.c1; c <= rect.c2; c++) set.add(cellRef(r, c));
		}
		spilled.set(sheet.name, set);
	}

	// What each block reads: every reference swept across the block (a relative reference moves as the formula is filled).
	interface Read { sheet: Sheet; rect: Rect; block: Block }
	const reads: Read[] = [];
	const externals = new Map<string, GraphNode>();
	const namedConstants = new Map<string, GraphNode>();
	const readRef = (b: Block, ref: Ref, fixed: boolean) => {
		if (ref.external !== undefined) {
			let n = externals.get(ref.external);
			if (!n) {
				n = { id: `external:${ref.external}`, kind: "external", sheet: "", range: `[${ref.external}]`, cells: 0, label: "Another workbook" };
				externals.set(ref.external, n);
				nodes.push(n);
			}
			add(n.id, b.node.id);
			return;
		}
		const sheet = ref.sheet === undefined ? b.sheet : sheetByName.get(ref.sheet.toLowerCase());
		if (!sheet) return;
		const h = fixed ? 0 : b.rect.r2 - b.rect.r1;
		const w = fixed ? 0 : b.rect.c2 - b.rect.c1;
		const r = ref.rect;
		const rect = {
			r1: Math.min(r.r1, r.r2), c1: Math.min(r.c1, r.c2),
			r2: Math.max(r.r1 + (ref.abs.r1 ? 0 : h), r.r2 + (ref.abs.r2 ? 0 : h)),
			c2: Math.max(r.c1 + (ref.abs.c1 ? 0 : w), r.c2 + (ref.abs.c2 ? 0 : w)),
		};
		rect.r2 = Math.min(rect.r2, Math.max(sheet.rows, 1));
		rect.c2 = Math.min(rect.c2, Math.max(sheet.cols, 1));
		if (rect.r1 > rect.r2 || rect.c1 > rect.c2) return;
		reads.push({ sheet, rect, block: b });
	};
	// A name's cells, through the names it's made of; one for a typed-in value (TaxRate = 0.0725) is a node of its own.
	const readName = (b: Block, ident: string, sheet: Sheet, met: Set<string>) => {
		const name = definedName(wb, ident, sheet);
		if (!name || met.has(`${name.scope ?? ""}!${name.name}`)) return;
		met.add(`${name.scope ?? ""}!${name.name}`);
		const p = parseFormula(name.formula.replace(/^=/, ""), 1, 1, contexts.get(b.sheet));
		for (const ref of p.refs) readRef(b, ref, true);
		const inner = [...p.names.map((n) => ({ name: n, sheet })), ...p.scoped.flatMap((n) => { const s = sheetByName.get(n.sheet.toLowerCase()); return s ? [{ name: n.name, sheet: s }] : []; })].filter((n) => definedName(wb, n.name, n.sheet));
		for (const n of inner) readName(b, n.name, n.sheet, met);
		if (p.refs.length || inner.length) return;
		let n = namedConstants.get(name.name);
		if (!n) {
			n = { id: `name:${name.name}`, kind: "constant", sheet: "", range: name.name, cells: 0, label: name.formula.replace(/^=/, "") };
			namedConstants.set(name.name, n);
			nodes.push(n);
		}
		add(n.id, b.node.id);
	};
	for (const b of blocks) {
		for (const ref of b.parsed.refs) readRef(b, ref, false);
		const met = new Set<string>();
		for (const ident of b.parsed.names) readName(b, ident, b.sheet, met);
		for (const n of b.parsed.scoped) {
			const sheet = sheetByName.get(n.sheet.toLowerCase());
			if (sheet) readName(b, n.name, sheet, met);
		}
	}

	// Inputs: the plain cells formulas read. Cells read by exactly the same formulas group together (a column of data
	// summed as a whole is one node), while cells read one by one stay apart (each assumption in a list of assumptions).
	const inputCells = new Map<string, Map<string, { row: number; col: number; by: number[] }>>();
	const seen = new Map<string, number>();
	// Each sheet's cells by column, rows sorted, built once: a big range then costs its own cells, not the whole sheet.
	const columns = new Map<Sheet, Map<number, { row: number; ref: string }[]>>();
	const columnsOf = (sheet: Sheet) => {
		let byCol = columns.get(sheet);
		if (byCol) return byCol;
		byCol = new Map();
		for (const ref of sheet.cells.keys()) {
			const at = splitRef(ref);
			const list = byCol.get(at.col);
			if (list) list.push({ row: at.row, ref });
			else byCol.set(at.col, [{ row: at.row, ref }]);
		}
		for (const list of byCol.values()) list.sort((a, b) => a.row - b.row);
		columns.set(sheet, byCol);
		return byCol;
	};
	for (const { sheet, rect } of reads) {
		const k = `${sheet.name}!${rect.r1},${rect.c1},${rect.r2},${rect.c2}`;
		if (seen.has(k)) continue;
		const index = seen.size;
		seen.set(k, index);
		const cells = inputCells.get(sheet.name) ?? new Map<string, { row: number; col: number; by: number[] }>();
		inputCells.set(sheet.name, cells);
		const take = (ref: string, row: number, col: number) => {
			const c = sheet.cells.get(ref);
			if (!c || c.formula || c.value === null || c.value === "" || spilled.get(sheet.name)?.has(ref)) return;
			const cell = cells.get(ref);
			if (cell) cell.by.push(index);
			else cells.set(ref, { row, col, by: [index] });
		};
		const area = (rect.r2 - rect.r1 + 1) * (rect.c2 - rect.c1 + 1);
		if (area <= sheet.cells.size) {
			for (let r = rect.r1; r <= rect.r2; r++) for (let c = rect.c1; c <= rect.c2; c++) take(cellRef(r, c), r, c);
		} else {
			const byCol = columnsOf(sheet);
			const visit = (col: number, list: { row: number; ref: string }[]) => {
				let lo = 0, hi = list.length;
				while (lo < hi) {
					const mid = (lo + hi) >> 1;
					if (list[mid]!.row < rect.r1) lo = mid + 1;
					else hi = mid;
				}
				for (let i = lo; i < list.length && list[i]!.row <= rect.r2; i++) take(list[i]!.ref, list[i]!.row, col);
			};
			if (rect.c2 - rect.c1 + 1 <= byCol.size) {
				for (let c = rect.c1; c <= rect.c2; c++) {
					const list = byCol.get(c);
					if (list) visit(c, list);
				}
			} else {
				for (const [c, list] of byCol) if (c >= rect.c1 && c <= rect.c2) visit(c, list);
			}
		}
	}
	for (const [sheetName, cells] of inputCells) {
		const sheet = sheetByName.get(sheetName.toLowerCase())!;
		const list = placed.get(sheetName)!;
		const groups = new Map<string, { row: number; col: number }[]>();
		for (const c of cells.values()) {
			const key = c.by.join(",");
			const group = groups.get(key);
			if (group) group.push(c);
			else groups.set(key, [c]);
		}
		for (const group of groups.values()) {
			for (const rect of rectangles(group)) {
				const id = `${sheetName}!${rangeText(rect)}`;
				nodes.push({ id, kind: "input", sheet: sheetName, range: rangeText(rect), cells: (rect.r2 - rect.r1 + 1) * (rect.c2 - rect.c1 + 1), label: label(sheet, rect) });
				list.push({ id, rect });
			}
		}
	}

	// Edges from whatever each read range overlaps.
	for (const { sheet, rect, block } of reads) {
		for (const p of placed.get(sheet.name) ?? []) if (intersects(p.rect, rect)) add(p.id, block.node.id);
	}

	// The same number typed into two or more blocks: probably a value that belongs in one cell.
	const usedBy = new Map<string, Block[]>();
	for (const b of blocks) {
		for (const n of b.node.hardcoded ?? []) {
			const users = usedBy.get(n);
			if (users) users.push(b);
			else usedBy.set(n, [b]);
		}
	}
	for (const [n, users] of usedBy) {
		if (users.length < 2) continue;
		const node: GraphNode = { id: `constant:${n}`, kind: "constant", sheet: "", range: n, cells: 0, label: `Typed into ${users.length} formulas` };
		nodes.push(node);
		for (const b of users) add(node.id, b.node.id);
	}

	return { nodes, edges: [...edges.values()] };
}

/** The defined name a formula means: one scoped to its sheet wins over a workbook-wide one. */
function definedName(wb: Workbook, ident: string, sheet: Sheet) {
	const lower = ident.toLowerCase();
	const index = wb.sheets.indexOf(sheet);
	return wb.names.find((n) => n.name.toLowerCase() === lower && n.scope === index) ?? wb.names.find((n) => n.name.toLowerCase() === lower && n.scope === undefined);
}

/**
 * What feeds `id` (up to `depth` steps back) and what it feeds (up to `depth` steps on). Siblings, other things fed by
 * the same input, are left out: they say nothing about this node.
 */
export function traced(g: FormulaGraph, id: string, depth: number): Set<string> {
	const keep = new Set([id]);
	for (const forward of [false, true]) {
		let frontier = new Set([id]);
		for (let d = 0; d < depth && frontier.size; d++) {
			const next = new Set<string>();
			for (const e of g.edges) {
				const [a, b] = forward ? [e.from, e.to] : [e.to, e.from];
				if (frontier.has(a) && !keep.has(b)) {
					keep.add(b);
					next.add(b);
				}
			}
			frontier = next;
		}
	}
	return keep;
}

/** The block or input holding a cell, for "trace this cell". */
export function nodeAt(g: FormulaGraph, sheet: string, ref: string): GraphNode | undefined {
	const at = splitRef(ref);
	return g.nodes.find((n) => {
		if (n.sheet !== sheet || (n.kind !== "block" && n.kind !== "input")) return false;
		const [a, b = a] = n.range.split(":") as [string, string?];
		const p = splitRef(a);
		const q = splitRef(b);
		return at.row >= p.row && at.row <= q.row && at.col >= p.col && at.col <= q.col;
	});
}

/**
 * How far along the flow each node is: 0 for what nothing feeds (typed values, constants), then one more than the
 * furthest thing that feeds it. Used to lay the graph out left to right, inputs first. Nodes in a loop of references
 * (a circular reference) get the level they had reached when the loop was found.
 */
export function levels(nodes: string[], edges: GraphEdge[]): Map<string, number> {
	const level = new Map(nodes.map((id) => [id, 0]));
	const incoming = new Map(nodes.map((id) => [id, 0]));
	const out = new Map<string, string[]>();
	for (const e of edges) {
		if (!level.has(e.from) || !level.has(e.to)) continue;
		incoming.set(e.to, incoming.get(e.to)! + 1);
		const list = out.get(e.from);
		if (list) list.push(e.to);
		else out.set(e.from, [e.to]);
	}
	const queue = nodes.filter((id) => incoming.get(id) === 0);
	for (let i = 0; i < queue.length; i++) {
		const id = queue[i]!;
		for (const to of out.get(id) ?? []) {
			level.set(to, Math.max(level.get(to)!, level.get(id)! + 1));
			const left = incoming.get(to)! - 1;
			incoming.set(to, left);
			if (left === 0) queue.push(to);
		}
	}
	return level;
}

/**
 * The workbook at its widest zoom: one node per sheet (sized by its formulas), joined where formulas on one sheet read
 * another. Big workbooks open at this level. Other workbooks stay as nodes; repeated numbers are left to the detail.
 */
export function sheetGraph(g: FormulaGraph): FormulaGraph {
	const sheetOf = new Map(g.nodes.map((n) => [n.id, n.kind === "external" ? n.id : n.sheet ? `sheet:${n.sheet}` : null]));
	const nodes = new Map<string, GraphNode>();
	for (const n of g.nodes) {
		if (n.kind === "external") nodes.set(n.id, n);
		if (!n.sheet) continue;
		const id = `sheet:${n.sheet}`;
		const s = nodes.get(id) ?? { id, kind: "sheet", sheet: n.sheet, range: n.sheet, cells: 0, label: n.sheet };
		if (n.kind === "block") s.cells += n.cells;
		if (n.dynamic) s.dynamic = true;
		nodes.set(id, s);
	}
	const edges = new Map<string, GraphEdge>();
	for (const e of g.edges) {
		const from = sheetOf.get(e.from), to = sheetOf.get(e.to);
		if (from && to && from !== to) edges.set(`${from}\u0000${to}`, { from, to });
	}
	return { nodes: [...nodes.values()], edges: [...edges.values()] };
}

/** One sheet's blocks and inputs, plus whatever on other sheets feeds them or reads them directly. */
export function sheetDetail(g: FormulaGraph, sheet: string): FormulaGraph {
	const own = new Set(g.nodes.filter((n) => n.sheet === sheet).map((n) => n.id));
	const keep = new Set(own);
	for (const e of g.edges) {
		if (own.has(e.to)) keep.add(e.from);
		if (own.has(e.from)) keep.add(e.to);
	}
	return { nodes: g.nodes.filter((n) => keep.has(n.id)), edges: g.edges.filter((e) => keep.has(e.from) && keep.has(e.to)) };
}
