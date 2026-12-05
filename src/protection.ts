// A protected sheet (Excel: Review › Protect Sheet): what it lets people change, as Excel decides it.

/** Changes a protected sheet can allow. */
export type Allowance = "formatCells" | "formatColumns" | "formatRows" | "insertColumns" | "insertRows" | "deleteColumns" | "deleteRows" | "objects";

export interface Protection {
	/** The changes this sheet allows. */
	allowed: Set<Allowance>;
	/** Column formats (<col style>), as [first, last, format]. */
	cols: [number, number, number][];
	/** Row formats (<row s customFormat="1">), by row number. */
	rows: Map<number, number>;
}

// In <sheetProtection>, an attribute that's true protects that thing. Most are protected unless the file says otherwise;
// objects (comments, pictures) is the exception, though Excel always writes it.
const PROTECTED_BY_DEFAULT: Allowance[] = ["formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "deleteColumns", "deleteRows"];

const attr = (src: string, n: string) => new RegExp(`\\b${n}\\s*=\\s*["']([^"']*)["']`).exec(src)?.[1];
const truthy = (v: string | undefined) => v === "1" || v === "true";

/** The sheet's protection, or undefined when it isn't protected. */
export function readProtection(xml: string): Protection | undefined {
	const el = /<(?:\w+:)?sheetProtection\b([^>]*)>/.exec(xml)?.[1];
	if (el === undefined || !truthy(attr(el, "sheet"))) return undefined;
	const allowed = new Set<Allowance>();
	for (const a of PROTECTED_BY_DEFAULT) {
		const v = attr(el, a);
		if (v !== undefined && !truthy(v)) allowed.add(a);
	}
	if (!truthy(attr(el, "objects"))) allowed.add("objects");
	const cols: [number, number, number][] = [];
	const data = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	for (const m of (data < 0 ? xml : xml.slice(0, data)).matchAll(/<(?:\w+:)?col\b([^>]*)>/g)) {
		const min = Number(attr(m[1]!, "min")), max = Number(attr(m[1]!, "max")), style = attr(m[1]!, "style");
		if (min && max && style !== undefined) cols.push([min, max, Number(style)]);
	}
	const rows = new Map<number, number>();
	for (const m of xml.matchAll(/<(?:\w+:)?row\b([^>]*)>/g)) {
		const r = Number(attr(m[1]!, "r")), s = attr(m[1]!, "s");
		if (r && s !== undefined && truthy(attr(m[1]!, "customFormat"))) rows.set(r, Number(s));
	}
	return { allowed, cols, rows };
}

/** The format an empty cell takes: its row's, else its column's, else the default. */
export function emptyCellStyle(p: Protection, row: number, col: number): number {
	const r = p.rows.get(row);
	if (r !== undefined) return r;
	for (const [min, max, style] of p.cols) if (col >= min && col <= max) return style;
	return 0;
}

/** Whether every cell of a whole row (or column) is unlocked, which Excel needs before deleting it from a protected sheet.
 *  `cells` are the formats of the cells the file lists in it. */
export function wholeLineUnlocked(p: Protection, axis: "row" | "col", n: number, cells: number[], unlocked: (style: number) => boolean): boolean {
	if (!cells.every(unlocked)) return false;
	if (axis === "row") {
		const r = p.rows.get(n);
		if (r !== undefined) return unlocked(r);
		// Each column's empty cells take the column's format; columns with none take the default.
		let next = 1;
		for (const [min, max, style] of [...p.cols].sort((a, b) => a[0] - b[0])) {
			if (min > next && !unlocked(0)) return false;
			if (!unlocked(style)) return false;
			next = Math.max(next, max + 1);
		}
		return next > 16384 || unlocked(0);
	}
	const c = emptyCellStyle({ ...p, rows: new Map() }, 1, n);
	if (!unlocked(c)) return false;
	// Rows with their own format override the column's.
	return [...p.rows.values()].every(unlocked);
}
