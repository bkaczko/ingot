// Sorting a block of rows by one column, as Excel's Sort A to Z and Sort Z to A do. The rows move whole: their values,
// formulas (which change as if each row were copied to its new place, as in Excel) and formats.
import JSZip from "jszip";
import type { Cell, Sheet, TableDef } from "./xlsx";
import { indexToCol, parseA1, relsPath, resolveTarget } from "./xlsx";
import { standardVmlPrefixes } from "./xml";

export interface Rect { r1: number; c1: number; r2: number; c2: number }

export class SortError extends Error {}

/**
 * Excel's order: numbers, then text (ignoring case), then FALSE before TRUE, then errors; empty cells always go last,
 * whichever way the sort goes. Equal values keep their order.
 */
export function sortOrder(keys: (Cell | undefined)[], descending: boolean): number[] {
	return sortOrderBy(keys.map((k) => [k]), [descending]);
}

/**
 * Excel's Sort with levels: rows ordered by their first key, rows equal there by the second, and so on, each level its
 * own way. `keys[i]` holds row i's cell for each level.
 */
export function sortOrderBy(keys: (Cell | undefined)[][], descending: boolean[]): number[] {
	const rank = (c: Cell | undefined) => {
		// A formula that gives "" is text, before any other, as in Excel; only a cell with nothing in it is empty.
		if (!c || (!c.formula && (c.value === null || c.value === ""))) return 4;
		if (c.error) return 3;
		return typeof c.value === "number" ? 0 : typeof c.value === "string" ? 1 : typeof c.value === "boolean" ? 2 : 4;
	};
	const cmp = (a: Cell | undefined, b: Cell | undefined, down: boolean) => {
		const ra = rank(a), rb = rank(b);
		if (ra === 4 || rb === 4) return ra === rb ? 0 : ra === 4 ? 1 : -1; // empty last either way
		const sign = down ? -1 : 1;
		if (ra !== rb) return sign * (ra - rb);
		if (ra === 1) return sign * String(a!.value).localeCompare(String(b!.value), undefined, { sensitivity: "base", numeric: false });
		if (ra === 3) return 0;
		return sign * (Number(a!.value) - Number(b!.value));
	};
	const all = (a: (Cell | undefined)[], b: (Cell | undefined)[]) => {
		for (let l = 0; l < descending.length; l++) {
			const d = cmp(a[l], b[l], descending[l]!);
			if (d) return d;
		}
		return 0;
	};
	return keys.map((k, i) => ({ k, i })).sort((a, b) => all(a.k, b.k) || a.i - b.i).map((x) => x.i);
}

/**
 * The block to sort when only one cell is selected: the cells around it up to the first empty row and column, as Excel
 * finds it; null when there's nothing to sort.
 */
export function currentRegion(sheet: Sheet, row: number, col: number): Rect | null {
	const filled = (r: number, c: number) => {
		const cell = sheet.cells.get(`${indexToCol(c)}${r}`);
		return !!cell && (cell.value !== null || !!cell.formula) && cell.value !== "";
	};
	const r: Rect = { r1: row, c1: col, r2: row, c2: col };
	const rowHas = (rr: number) => { for (let c = Math.max(1, r.c1 - 1); c <= r.c2 + 1; c++) if (filled(rr, c)) return true; return false; };
	const colHas = (cc: number) => { for (let rr = Math.max(1, r.r1 - 1); rr <= r.r2 + 1; rr++) if (filled(rr, cc)) return true; return false; };
	for (let grew = true; grew;) {
		grew = false;
		if (r.r1 > 1 && rowHas(r.r1 - 1)) { r.r1--; grew = true; }
		if (r.r2 < sheet.rows && rowHas(r.r2 + 1)) { r.r2++; grew = true; }
		if (r.c1 > 1 && colHas(r.c1 - 1)) { r.c1--; grew = true; }
		if (r.c2 < sheet.cols && colHas(r.c2 + 1)) { r.c2++; grew = true; }
	}
	return r.r2 > r.r1 || filled(row, col) ? r : null;
}

/**
 * Whether the block's first row looks like headings, as Excel guesses: every cell in it is text, and the column being
 * sorted has something other than text below it, or the headings are bold where the row below isn't.
 */
export function hasHeader(sheet: Sheet, r: Rect, keyCol: number, bold: (cell: Cell | undefined) => boolean): boolean {
	if (r.r2 <= r.r1) return false;
	const at = (row: number, col: number) => sheet.cells.get(`${indexToCol(col)}${row}`);
	for (let c = r.c1; c <= r.c2; c++) {
		const h = at(r.r1, c);
		if (h && (typeof h.value !== "string" || h.formula)) return false;
	}
	const head = at(r.r1, keyCol);
	if (!head || typeof head.value !== "string") return false;
	for (let row = r.r1 + 1; row <= r.r2; row++) {
		const v = at(row, keyCol)?.value;
		if (v !== undefined && v !== null && typeof v !== "string") return true;
	}
	let boldHead = false, boldBelow = false;
	for (let c = r.c1; c <= r.c2; c++) {
		boldHead ||= bold(at(r.r1, c));
		boldBelow ||= bold(at(r.r1 + 1, c));
	}
	return boldHead && !boldBelow;
}

/**
 * The rows a sort works on when the selection is in a table, headings included: all its data, without the totals row, as
 * Excel sorts a table wherever in it the selection is. Null outside tables; `mixed` when cells beside the table are
 * selected with it.
 */
export function tableBlock(tables: TableDef[], sheet: Sheet, sel: Rect): { block: Rect; header: boolean; table: string } | { mixed: string } | null {
	for (const t of tables) {
		if (t.sheet !== sheet.name) continue;
		const [a, b] = t.ref.split("$").join("").split(":");
		const p = parseA1(a ?? ""), q = parseA1(b ?? a ?? "");
		if (!p || !q || p.row > sel.r2 || sel.r1 > q.row || p.col > sel.c2 || sel.c1 > q.col) continue;
		// A whole column picked takes in empty cells around the table; only ones with something in them count.
		if (sel.r1 < p.row || sel.r2 > q.row || sel.c1 < p.col || sel.c2 > q.col) for (const [ref, c] of sheet.cells) {
			const at = parseA1(ref);
			if (!at || at.row < sel.r1 || at.row > sel.r2 || at.col < sel.c1 || at.col > sel.c2) continue;
			if ((at.row < p.row || at.row > q.row || at.col < p.col || at.col > q.col) && (c.formula || (c.value !== null && c.value !== ""))) return { mixed: t.name };
		}
		return { block: { r1: p.row, c1: p.col, r2: q.row - t.totalsRows, c2: q.col }, header: t.headerRows > 0, table: t.name };
	}
	return null;
}

/** Why the block can't be sorted, as in Excel, or null. */
export function cantSort(sheet: Sheet, r: Rect): string | null {
	const meets = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
	if ((sheet.merges ?? []).some((m) => meets(m, r))) return "Cells that are merged can't be sorted, as in Excel. Unmerge them first.";
	for (const [ref, c] of sheet.cells) {
		if (!c.spill || !c.formula) continue;
		const [a, b] = c.spill.split(":");
		const m = /^([A-Z]+)(\d+)$/.exec(a ?? ref), n = /^([A-Z]+)(\d+)$/.exec(b ?? a ?? ref);
		if (!m || !n) continue;
		const col = (s: string) => [...s].reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0);
		const s: Rect = { r1: +m[2]!, c1: col(m[1]!), r2: +n[2]!, c2: col(n[1]!) };
		if (meets(s, r) && (s.r2 > s.r1 || s.c2 > s.c1)) return `Part of the array formula in ${ref} is in the way. Sort the cells around it instead.`;
	}
	return null;
}

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;

/**
 * Moves the notes, threaded comments and links of sorted cells to the rows their cells went to (`rows`: old row → new
 * row, for columns c1 to c2), as Excel does when it sorts.
 */
export async function moveRowExtras(data: Uint8Array, sheetName: string, rows: Map<number, number>, c1: number, c2: number, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name, entry) => entry.dir || names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
	const read = async (path: string) => {
		const name = names.get(path.toLowerCase());
		return name ? (await zip.file(name)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	const write = (path: string, text: string) => zip.file(names.get(path.toLowerCase()) ?? path, text);
	const relsOf = async (part: string) => {
		const xml = await read(relsPath(part));
		return xml ? Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship")).map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) })) : [];
	};
	const wbPath = (await relsOf("")).find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wbXml = await read(wbPath);
	if (!wbXml) return data;
	const sheetEl = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "sheet")).find((el) => (el.getAttribute("name") ?? "").toLowerCase() === sheetName.toLowerCase());
	const rid = sheetEl?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id") ?? sheetEl?.getAttribute("r:id");
	const path = (await relsOf(wbPath)).find((r) => r.id === rid)?.target;
	if (!path) return data;
	const moved = (ref: string): string | null => {
		// A link over several cells of a row goes with it.
		const ends = ref.split(":");
		if (ends.length === 2) {
			const [a, b] = ends.map(parseA1), at = a && b && a.row === b.row && b.col >= c1 && b.col <= c2 ? moved(ends[0]!) : null;
			return at && `${at}:${indexToCol(b!.col)}${parseA1(at)!.row}`;
		}
		const p = parseA1(ref);
		if (!p || p.col < c1 || p.col > c2) return null;
		const to = rows.get(p.row);
		return to === undefined || to === p.row ? null : `${indexToCol(p.col)}${to}`;
	};
	let changed = false;
	const fixRefs = async (part: string, tag: string) => {
		const xml = await read(part);
		if (!xml) return;
		const doc = parseXml(xml);
		let any = false;
		for (const el of Array.from(doc.getElementsByTagNameNS("*", tag))) {
			const to = moved(el.getAttribute("ref") ?? "");
			if (to) { el.setAttribute("ref", to); any = true; }
		}
		if (any) { write(part, serialize(doc)); changed = true; }
	};
	await fixRefs(path, "hyperlink");
	const rels = await relsOf(path);
	for (const r of rels) {
		if (r.type.endsWith("/comments")) await fixRefs(r.target, "comment");
		else if (r.type.endsWith("/threadedComment")) await fixRefs(r.target, "threadedComment");
		else if (r.type.endsWith("/vmlDrawing")) {
			const raw = await read(r.target);
			if (!raw) continue;
			const xml = standardVmlPrefixes(raw);
			// A note's box records its cell 0-based (x:Row, x:Column) and its corners' rows in x:Anchor.
			const out = xml.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (shape) => {
				const row = /<x:Row>(\d+)<\/x:Row>/.exec(shape), col = /<x:Column>(\d+)<\/x:Column>/.exec(shape);
				if (!row || !col) return shape;
				const to = moved(`${indexToCol(Number(col[1]) + 1)}${Number(row[1]) + 1}`);
				if (!to) return shape;
				const delta = Number(/\d+$/.exec(to)![0]) - 1 - Number(row[1]);
				return shape.replace(/<x:Row>\d+<\/x:Row>/, `<x:Row>${Number(row[1]) + delta}</x:Row>`).replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (m, body: string) => {
					const n = body.split(",").map((x) => Number(x.trim()));
					if (n.length !== 8 || n.some(Number.isNaN)) return m;
					n[2] = Math.max(0, n[2]! + delta);
					n[6] = Math.max(0, n[6]! + delta);
					return `<x:Anchor>${n.join(", ")}</x:Anchor>`;
				});
			});
			if (out !== xml) { write(r.target, out); changed = true; }
		}
	}
	return changed ? zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }) : data;
}
