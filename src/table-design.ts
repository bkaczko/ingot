// Excel's Table Design tab for an .xlsx table: Resize Table, the Header Row, Total Row and Filter Button checkboxes,
// banded rows and columns, first and last column, and the table's style. The table part is written as Excel writes it;
// the cells that change with it (new headings, the totals row) are written as cells.
import { RuleError, listTables, rectText } from "./rules";
import { MAX_COL, MAX_ROW, mapRefs, moveFormula, parseRefBody, refBodyText } from "./refs";
import { openPackage, save } from "./styles";
import { dropColumnRefs, firstRow } from "./structure";
import type { Rect } from "./styles";
import { applyEdits } from "./xlsx-write";
import type { CellEdit, SerializeXml } from "./xlsx-write";
import { indexToCol, newElement, parseA1, readWorkbook, styleIndex } from "./xlsx";
import { columnAttr, columnName } from "./tables";
import type { Cell, ParseXml, Workbook } from "./xlsx";

/** What a table's style can show (Table Design › Table Style Options). */
export type TableOption = "header" | "totals" | "filter" | "rowStripes" | "columnStripes" | "firstColumn" | "lastColumn";

export type TableChange = { resize: Rect } | { option: TableOption; on: boolean } | { style: string | null };

/** Excel's built-in table styles, by group: TableStyleLight1 to 21, Medium1 to 28, Dark1 to 11. */
export const TABLE_STYLES: { group: "Light" | "Medium" | "Dark"; names: string[] }[] = ([["Light", 21], ["Medium", 28], ["Dark", 11]] as const).map(([group, n]) => ({
	group, names: Array.from({ length: n }, (_, i) => `TableStyle${group}${i + 1}`),
}));

/** Office's theme colours a built-in style is drawn in: dark text, then accents 1 to 6. */
const OFFICE = ["#000000", "#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
const mix = (hex: string, tint: number) => `#${[1, 3, 5].map((i) => {
	const c = parseInt(hex.slice(i, i + 2), 16);
	return Math.round(tint < 0 ? c * (1 + tint) : c + (255 - c) * tint).toString(16).padStart(2, "0");
}).join("")}`;

/** A built-in style's look in brief, to draw its swatch: the header row's fill and text, and the two bands' fills. */
export function styleSwatch(name: string, theme: string[] = OFFICE): { header: string; headerText: string; band1: string; band2: string } {
	const m = /^TableStyle(Light|Medium|Dark)(\d+)$/.exec(name);
	if (!m) return { header: "#ffffff", headerText: "#000000", band1: "#ffffff", band2: "#ffffff" };
	const n = Number(m[2]);
	const accent = (k: number) => theme[k] ?? OFFICE[k]!;
	const k = (n - 1) % 7, c = k ? accent(k) : "#000000", soft = k ? c : "#808080";
	if (m[1] === "Light") {
		if (n <= 7) return { header: "#ffffff", headerText: k ? mix(c, -0.25) : "#000000", band1: mix(soft, 0.8), band2: "#ffffff" };
		if (n <= 14) return { header: c, headerText: "#ffffff", band1: "#ffffff", band2: "#ffffff" };
		return { header: "#ffffff", headerText: "#000000", band1: mix(soft, 0.8), band2: "#ffffff" };
	}
	if (m[1] === "Medium") {
		if (n <= 7) return { header: c, headerText: "#ffffff", band1: mix(soft, 0.6), band2: mix(soft, 0.8) };
		if (n <= 14) return { header: c, headerText: "#ffffff", band1: mix(soft, 0.6), band2: mix(soft, 0.8) };
		if (n <= 21) return { header: "#000000", headerText: "#ffffff", band1: mix(soft, 0.8), band2: "#ffffff" };
		return { header: mix(soft, 0.6), headerText: "#000000", band1: mix(soft, 0.6), band2: mix(soft, 0.8) };
	}
	if (n <= 7) return { header: "#000000", headerText: "#ffffff", band1: k ? mix(c, -0.25) : "#404040", band2: k ? c : "#595959" };
	const pair = [["#000000", "#808080"], [accent(1), accent(2)], [accent(3), accent(4)], [accent(5), accent(6)]][n - 8]!;
	return { header: pair[0]!, headerText: "#ffffff", band1: mix(pair[1]!, 0.6), band2: mix(pair[1]!, 0.8) };
}

const SUBTOTAL: Record<string, number> = { average: 101, count: 103, countNums: 102, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 };
const kids = (el: Element, name?: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
/** A column's name in a structured reference: brackets, #, @ and ' escaped with '. */
const colRef = (name: string) => name.replace(/['#[\]@]/g, "'$&");
const overlaps = (a: Rect, b: Rect) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;

/** What a totals-row function gives for a column's values (SUBTOTAL's, with hidden rows counted). */
function total(fn: string, values: unknown[]): number {
	const nums = values.filter((v): v is number => typeof v === "number");
	const sum = nums.reduce((a, b) => a + b, 0), mean = nums.length ? sum / nums.length : 0;
	const varS = nums.length > 1 ? nums.reduce((a, b) => a + (b - mean) ** 2, 0) / (nums.length - 1) : 0;
	switch (fn) {
		case "sum": return sum;
		case "average": return mean;
		case "count": return values.filter((v) => v !== null && v !== undefined && v !== "").length;
		case "countNums": return nums.length;
		case "max": return nums.length ? Math.max(...nums) : 0;
		case "min": return nums.length ? Math.min(...nums) : 0;
		case "stdDev": return Math.sqrt(varS);
		case "var": return varS;
		default: return 0;
	}
}

/** Changes the table called `name`, as Excel's Table Design tab does. `growing`: `growTable` fills the new rows itself. */
export async function changeTable(data: ArrayBuffer | Uint8Array, name: string, change: TableChange, parseXml: ParseXml, serialize: SerializeXml, growing = false): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const wbXml = await pkg.read(pkg.wbPath);
	if (!wbXml) throw new RuleError("Not a valid .xlsx file: the workbook part is missing.");
	const tables = await listTables(pkg, parseXml(wbXml), parseXml);
	const t = tables.find((x) => x.name.toLowerCase() === name.toLowerCase());
	if (!t) throw new RuleError(`There's no table "${name}".`);
	const doc = t.doc, root = doc.documentElement;
	const header = Number(root.getAttribute("headerRowCount") ?? 1);
	const totals = Number(root.getAttribute("totalsRowCount") ?? 0);
	const cols = kids(kids(root, "tableColumns")[0] ?? root, "tableColumn");
	const book = await readWorkbook(data, parseXml);
	const sheet = book.sheets.find((s) => s.name === t.sheet);
	if (!sheet) throw new RuleError(`${t.name} isn't on a worksheet.`);
	const edits: CellEdit[] = [];
	const ref = (r: number, c: number) => `${indexToCol(c)}${r}`;
	const filter = kids(root, "autoFilter")[0];
	/** Whether the table's filter hides anything: criteria, not just hidden buttons. */
	const filtering = () => !!filter && (kids(filter, "filterColumn").some((f) => kids(f).length > 0) || kids(filter, "sortState").length > 0);
	const others = tables.filter((x) => x !== t && x.sheet === t.sheet);
	/** Refuses cells that aren't free for the table to grow into. */
	const free = (r: Rect, what: string) => {
		for (let row = r.r1; row <= r.r2; row++) for (let col = r.c1; col <= r.c2; col++) {
			const c = sheet.cells.get(ref(row, col));
			if (c && (c.formula || (c.value !== null && c.value !== undefined && c.value !== ""))) throw new RuleError(`${what} isn't empty (${ref(row, col)}). Clear it or move it first.`);
		}
		const o = others.find((x) => overlaps(x.rect, r));
		if (o) throw new RuleError(`${what} is in the table ${o.name}.`);
	};
	const style = () => {
		let info = kids(root, "tableStyleInfo")[0];
		if (!info) {
			info = newElement(doc, "tableStyleInfo");
			for (const [k, v] of [["showFirstColumn", "0"], ["showLastColumn", "0"], ["showRowStripes", "1"], ["showColumnStripes", "0"]]) info.setAttribute(k!, v!);
			root.insertBefore(info, kids(root, "extLst")[0] ?? null);
		}
		return info;
	};
	const setRef = (r: Rect) => root.setAttribute("ref", rectText(r));
	/** The autoFilter's ref: the header row and the data, not the totals. */
	const filterRef = (r: Rect, totalsRows: number) => rectText({ ...r, r2: r.r2 - totalsRows });
	const values = (c: number, r: Rect, h: number, tr: number) => {
		const out: unknown[] = [];
		for (let row = r.r1 + h; row <= r.r2 - tr; row++) out.push(sheet.cells.get(ref(row, c))?.value ?? null);
		return out;
	};
	/** The totals row's cells, written from what each column's totals attributes say. */
	const writeTotals = (r: Rect) => {
		const row = r.r2;
		cols.forEach((col, i) => {
			const c = r.c1 + i, at = ref(row, c), cname = columnName(col);
			const fn = col.getAttribute("totalsRowFunction"), label = col.getAttribute("totalsRowLabel");
			if (fn === "custom") {
				const f = kids(col, "totalsRowFormula")[0]?.textContent;
				if (f) edits.push({ sheet: t.sheet, ref: at, value: 0, formula: f });
			} else if (fn && fn !== "none" && SUBTOTAL[fn]) {
				edits.push({ sheet: t.sheet, ref: at, value: total(fn, values(c, r, header, 1)), formula: `SUBTOTAL(${SUBTOTAL[fn]},${t.name}[${colRef(cname)}])` });
			} else if (label) edits.push({ sheet: t.sheet, ref: at, value: label });
		});
	};

	if ("style" in change) {
		if (change.style === null) style().removeAttribute("name");
		else {
			if (!/^TableStyle(?:Light|Medium|Dark)\d+$/.test(change.style)) throw new RuleError(`${change.style} isn't one of Excel's table styles.`);
			style().setAttribute("name", change.style);
		}
	} else if ("option" in change) {
		const on = change.on;
		const STYLE_ATTR: Partial<Record<TableOption, string>> = { rowStripes: "showRowStripes", columnStripes: "showColumnStripes", firstColumn: "showFirstColumn", lastColumn: "showLastColumn" };
		const attr = STYLE_ATTR[change.option];
		if (attr) style().setAttribute(attr, on ? "1" : "0");
		else if (change.option === "filter") {
			if (on && filter) return new Uint8Array(data);
			if (!on && !filter) return new Uint8Array(data);
			if (on && !header) throw new RuleError(`${t.name} has no header row for the filter buttons. Turn on its header row first.`);
			if (!on && filtering()) throw new RuleError(`${t.name} is filtered or sorted. Clear its filter first, then turn off the buttons.`);
			if (on) {
				const af = newElement(doc, "autoFilter");
				af.setAttribute("ref", filterRef(t.rect, totals));
				root.insertBefore(af, kids(root).find((k) => ["sortState", "tableColumns", "tableStyleInfo", "extLst"].includes(k.localName)) ?? null);
			} else root.removeChild(filter!);
		} else if (change.option === "totals") {
			if (on === !!totals) return new Uint8Array(data);
			if (on) {
				const row: Rect = { r1: t.rect.r2 + 1, c1: t.rect.c1, r2: t.rect.r2 + 1, c2: t.rect.c2 };
				if (row.r1 > MAX_ROW) throw new RuleError(`${t.name} ends at the sheet's last row, so there's no room for a totals row.`);
				free(row, "The row under the table");
				// As Excel: the functions and labels it had before, or "Total" first and the last column summed (counted, if
				// it isn't numbers).
				if (!cols.some((c) => c.hasAttribute("totalsRowFunction") || c.hasAttribute("totalsRowLabel"))) {
					const last = cols[cols.length - 1]!;
					const vals = values(t.rect.c2, t.rect, header, 0).filter((v) => v !== null && v !== "");
					last.setAttribute("totalsRowFunction", vals.length && vals.every((v) => typeof v === "number") ? "sum" : "count");
					if (cols.length > 1) cols[0]!.setAttribute("totalsRowLabel", "Total");
				}
				const r = { ...t.rect, r2: t.rect.r2 + 1 };
				setRef(r);
				root.setAttribute("totalsRowCount", "1");
				root.removeAttribute("totalsRowShown");
				writeTotals(r);
			} else {
				for (let c = t.rect.c1; c <= t.rect.c2; c++) if (sheet.cells.get(ref(t.rect.r2, c))) edits.push({ sheet: t.sheet, ref: ref(t.rect.r2, c), value: null });
				setRef({ ...t.rect, r2: t.rect.r2 - 1 });
				root.removeAttribute("totalsRowCount");
			}
			if (filter) filter.setAttribute("ref", rectText({ ...t.rect, r2: on ? t.rect.r2 : t.rect.r2 - 1 }));
		} else {
			// The header row: its cells hold the columns' names; without it, the table starts a row lower.
			if (on === !!header) return new Uint8Array(data);
			if (on) {
				if (t.rect.r1 === 1) throw new RuleError(`${t.name} starts in row 1, so there's no room for a header row above it.`);
				const row: Rect = { r1: t.rect.r1 - 1, c1: t.rect.c1, r2: t.rect.r1 - 1, c2: t.rect.c2 };
				free(row, "The row above the table");
				cols.forEach((col, i) => edits.push({ sheet: t.sheet, ref: ref(row.r1, t.rect.c1 + i), value: columnName(col) }));
				const r = { ...t.rect, r1: t.rect.r1 - 1 };
				setRef(r);
				root.removeAttribute("headerRowCount");
				const af = newElement(doc, "autoFilter");
				af.setAttribute("ref", filterRef(r, totals));
				root.insertBefore(af, kids(root).find((k) => ["sortState", "tableColumns", "tableStyleInfo", "extLst"].includes(k.localName)) ?? null);
			} else {
				if (filtering()) throw new RuleError(`${t.name} is filtered or sorted. Clear its filter first, then turn off the header row.`);
				if (t.rect.r2 - t.rect.r1 + 1 - totals < 2) throw new RuleError(`${t.name} needs a row of data under its header row.`);
				for (let c = t.rect.c1; c <= t.rect.c2; c++) if (sheet.cells.get(ref(t.rect.r1, c))) edits.push({ sheet: t.sheet, ref: ref(t.rect.r1, c), value: null });
				setRef({ ...t.rect, r1: t.rect.r1 + 1 });
				root.setAttribute("headerRowCount", "0");
				if (filter) root.removeChild(filter);
			}
		}
	} else {
		await readElsewhere(t, change.resize);
		resize(t, change.resize);
		if (!growing) fillDown(t, change.resize);
	}

	/** Refuses to take out a column that a slicer filters, or that a name, a rule, a chart or a table reads by name. */
	async function readElsewhere(tb: NonNullable<typeof t>, to: Rect): Promise<void> {
		const gone = cols.filter((_, i) => tb.rect.c1 + i < to.c1 || tb.rect.c1 + i > to.c2);
		if (!gone.length) return;
		const refuse = (what: string, g: Element) => new RuleError(`${what} the column ${columnName(g)}. Change that before taking the column out of the table.`);
		const tableNames = [root.getAttribute("name"), root.getAttribute("displayName")].filter((n): n is string => !!n).map((n) => n.toLowerCase());
		const read = (formula: string) => gone.find((g) => {
			try {
				return dropColumnRefs(formula, [{ name: tb.name, tables: tableNames, cols: [columnName(g).toLowerCase()] }]) !== formula;
			} catch {
				return true; // a span of columns that ends on it
			}
		});
		for (const el of Array.from(parseXml(wbXml!).getElementsByTagNameNS("*", "definedName"))) {
			const g = read(el.textContent ?? "");
			if (g) throw refuse(`The name ${el.getAttribute("name") ?? ""} reads`, g);
		}
		for (const name of Object.keys(pkg.zip.files)) {
			const kind = /^\/?xl[\\/](slicercaches|worksheets|tables|charts)[\\/][^\\/]*\.xml$/i.exec(name)?.[1]!.toLowerCase();
			if (!kind || pkg.zip.files[name]!.dir) continue;
			const xml = await pkg.zip.file(name)!.async("string");
			if (kind === "slicercaches" ? !xml.includes("tableSlicerCache") : !xml.includes("[")) continue;
			const part = parseXml(xml.replace(/^\uFEFF/, ""));
			if (kind === "slicercaches") {
				for (const s of Array.from(part.getElementsByTagNameNS("*", "tableSlicerCache"))) {
					const g = s.getAttribute("tableId") === root.getAttribute("id") ? gone.find((x) => x.getAttribute("id") === s.getAttribute("column")) : undefined;
					if (g) throw refuse("A slicer filters", g);
				}
				continue;
			}
			for (const n of ["f", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula"]) for (const el of Array.from(part.getElementsByTagNameNS("*", n))) {
				// Cells are looked at below, which says which one; the columns taken out go with their own formulas.
				if (kids(el).length || (el.parentNode as Element | null)?.localName === "c") continue;
				if (kind === "tables" && part.documentElement.getAttribute("id") === root.getAttribute("id") && gone.some((g) => g.getAttribute("id") === (el.parentNode as Element | null)?.getAttribute("id"))) continue;
				const g = read(el.textContent ?? "");
				if (g) throw refuse(kind === "charts" ? "A chart reads" : kind === "tables" ? `A column formula of the table ${part.documentElement.getAttribute("displayName") ?? ""} reads` : "A formatting rule or validation reads", g);
			}
		}
	}

	/** The rows a longer table takes in get its column formulas, where there's nothing yet, as in Excel. */
	function fillDown(tb: NonNullable<typeof t>, to: Rect): void {
		const from = tb.rect;
		// Not into hundreds of thousands of cells, which would freeze Obsidian.
		const filled = cols.slice(Math.max(0, to.c1 - from.c1), to.c2 - from.c1 + 1).filter((c) => kids(c, "calculatedColumnFormula").length).length;
		if (Math.max(1, filled) * (to.r2 - from.r2) > 200_000) return;
		for (let col = Math.max(from.c1, to.c1); col <= Math.min(from.c2, to.c2); col++) {
			const like = to.r2 > from.r2 ? columnFormula(cols[col - from.c1]!, sheet!.cells, col, from.r1 + header, from.r2) : null;
			for (let row = from.r2 + 1; like && row <= to.r2; row++) {
				const at = ref(row, col), c = sheet!.cells.get(at);
				if (c && (c.formula || (c.value !== null && c.value !== ""))) continue;
				const style = sheet!.cells.get(ref(from.r2, col))?.style;
				edits.push({ sheet: tb.sheet, ref: at, value: null, formula: moveFormula(like.formula, row - like.row, 0), ...(style && !styleIndex(sheet!, at) ? { style } : {}) });
			}
		}
	}

	function resize(tb: NonNullable<typeof t>, to: Rect): void {
		const from = tb.rect;
		if (to.r1 !== from.r1) throw new RuleError(`The headers must stay in row ${from.r1}, and the new range must overlap the table's.`);
		if (!overlaps(from, to)) throw new RuleError("The new range must overlap the table's.");
		if (to.r2 > MAX_ROW || to.c2 > MAX_COL) throw new RuleError("That range runs off the sheet.");
		if (to.r2 - to.r1 + 1 - header - totals < 1) throw new RuleError("A table needs at least one row of data.");
		if (totals && to.r2 !== from.r2) throw new RuleError(`Turn off ${tb.name}'s totals row first, resize the table, then turn it on again.`);
		const o = others.find((x) => overlaps(x.rect, to));
		if (o) throw new RuleError(`The new range overlaps the table ${o.name}. A table can't overlap another.`);
		for (const m of sheet!.merges ?? []) if (overlaps(m, to)) throw new RuleError(`${rectText(m)} is merged. A table can't hold merged cells; unmerge them first.`);
		// Columns are kept by position: those outside the new range go, new ones get the heading in their cell (or
		// Column1, Column2…), unique as Excel makes them.
		const gone = cols.filter((_, i) => from.c1 + i < to.c1 || from.c1 + i > to.c2);
		for (const g of gone) {
			const cname = columnName(g);
			const pattern = new RegExp(`\\[(?:@|\\[?#this row\\],)?\\[?${colRef(cname).replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\]`, "i");
			for (const s of book.sheets) for (const [at, c] of s.cells) {
				if (c.formula && c.formula.toLowerCase().includes(tb.name.toLowerCase()) && pattern.test(c.formula)) throw new RuleError(`${s.name}!${at} reads the column ${cname}. Change that formula before taking the column out of the table.`);
			}
		}
		const list = kids(root, "tableColumns")[0]!;
		for (const g of gone) list.removeChild(g);
		const kept = kids(list, "tableColumn");
		const taken = new Set(kept.map((c) => columnName(c).toLowerCase()));
		let id = Math.max(0, ...cols.map((c) => Number(c.getAttribute("id")) || 0));
		const heading = (c: number) => {
			const cell = header ? sheet!.cells.get(ref(to.r1, c)) : undefined;
			const raw = cell?.text || (cell?.value === null || cell?.value === undefined ? "" : String(cell.value));
			let base = raw.replace(/\r\n?/g, "\n").trim().slice(0, 255);
			for (let n = 1; !base; n++) if (!taken.has(`column${n}`)) base = `Column${n}`;
			let out = base;
			for (let n = 2; taken.has(out.toLowerCase()); n++) out = `${base}${n}`;
			taken.add(out.toLowerCase());
			// Headings are text, as Excel keeps them: a number or date heading becomes the text it shows.
			if (header && cell && (cell.formula || out !== raw || typeof cell.value !== "string")) edits.push({ sheet: tb.sheet, ref: ref(to.r1, c), value: out });
			else if (header && !cell) edits.push({ sheet: tb.sheet, ref: ref(to.r1, c), value: out });
			return out;
		};
		const before: Element[] = [], after: Element[] = [];
		for (let c = to.c1; c < Math.max(to.c1, from.c1); c++) before.push(column(heading(c)));
		for (let c = Math.min(to.c2, from.c2) + 1; c <= to.c2; c++) after.push(column(heading(c)));
		function column(n: string): Element {
			const el = newElement(doc, "tableColumn");
			el.setAttribute("id", String(++id));
			el.setAttribute("name", columnAttr(n));
			return el;
		}
		for (const el of before) list.insertBefore(el, kept[0] ?? null);
		for (const el of after) list.appendChild(el);
		list.setAttribute("count", String(kids(list, "tableColumn").length));
		setRef(to);
		if (filter) {
			filter.setAttribute("ref", filterRef(to, totals));
			// A filter's columns are counted from the table's left edge.
			const shift = from.c1 - to.c1;
			for (const f of kids(filter, "filterColumn")) {
				const k = Number(f.getAttribute("colId")) + shift;
				if (k < 0 || k > to.c2 - to.c1) filter.removeChild(f);
				else f.setAttribute("colId", String(k));
			}
			for (const s of kids(filter, "sortState")) s.setAttribute("ref", rectText({ ...to, r1: to.r1 + header, r2: to.r2 - totals }));
		}
		for (const s of kids(root, "sortState")) s.setAttribute("ref", rectText({ ...to, r1: to.r1 + header, r2: to.r2 - totals }));
	}

	pkg.zip.file(t.path, serialize(doc));
	const bytes = await save(pkg.zip);
	return edits.length ? applyEdits(bytes, edits, parseXml, serialize) : bytes;
}

/**
 * A calculated column's formula, as it reads in one of its rows. The table doesn't say which row its relative references
 * are written for: a cell that has it does. `grown`: how formulas read once the table is longer.
 */
function columnFormula(column: Element, cells: ReadonlyMap<string, Cell>, col: number, top: number, last: number, grown = (f: string) => f): { row: number; formula: string } | null {
	const calc = kids(column, "calculatedColumnFormula")[0], text = calc?.textContent ?? "";
	if (!text || calc!.getAttribute("array") === "1") return null;
	const fixed = moveFormula(text, 1, 0) === text;
	for (let row = last; row >= top; row--) {
		const f = grown(cells.get(`${indexToCol(col)}${row}`)?.formula ?? "");
		if (f && (fixed ? f === text : moveFormula(text, firstRow(f) - firstRow(text), 0) === f)) return { row, formula: f };
	}
	return fixed ? { row: last, formula: text } : null;
}

/** The table that cells just filled in, right under it or right beside it, join, and its range with them; null when none does. */
export function tableToGrow(wb: Workbook, sheetName: string, block: Rect): { name: string; from: Rect; to: Rect } | null {
	const sheet = wb.sheets.find((s) => s.name === sheetName);
	if (!sheet) return null;
	const tables = (wb.tables ?? []).filter((t) => t.sheet === sheetName).flatMap((t) => { const r = typedRange(t.ref); return r ? [{ ...t, rect: r }] : []; });
	for (const t of tables) {
		const r = t.rect;
		const under = block.r1 === r.r2 + 1 && block.c1 >= r.c1 && block.c2 <= r.c2 && !t.totalsRows;
		const right = block.c1 === r.c2 + 1 && block.r1 >= r.r1 && block.r2 <= r.r2;
		if (!under && !right) continue;
		const to = under ? { ...r, r2: block.r2 } : { ...r, c2: block.c2 };
		if (to.r2 > MAX_ROW || to.c2 > MAX_COL) return null;
		// As in Excel, not when something's there already beside what was typed.
		const added = under ? { ...to, r1: r.r2 + 1 } : { ...to, c1: r.c2 + 1 };
		for (let row = added.r1; row <= added.r2; row++) for (let col = added.c1; col <= added.c2; col++) {
			if (row >= block.r1 && row <= block.r2 && col >= block.c1 && col <= block.c2) continue;
			const c = sheet.cells.get(`${indexToCol(col)}${row}`);
			if (c && (c.formula || (c.value !== null && c.value !== ""))) return null;
		}
		if (tables.some((x) => x !== t && overlaps(x.rect, added)) || (sheet.merges ?? []).some((m) => overlaps(m, added))) return null;
		return { name: t.name, from: r, to };
	}
	return null;
}

/**
 * Takes the cells of `block`, just filled in under or beside a table, into it, as Excel does as they're typed. New rows
 * get the formats of the one above, the table's column formulas, and its checks and conditional formats; whatever reads
 * the whole of a column (a formula, a name, a chart) reads the new rows too. The same bytes when no table grows.
 */
export async function growTable(data: Uint8Array, sheetName: string, block: Rect, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const wb = await readWorkbook(data, parseXml);
	const grow = tableToGrow(wb, sheetName, block);
	const cells = wb.sheets.find((s) => s.name === sheetName)?.cells;
	const has = (row: number, col: number) => { const c = cells?.get(`${indexToCol(col)}${row}`); return !!c && (!!c.formula || (c.value !== null && c.value !== "")); };
	if (!grow || !cells) return data;
	let any = false;
	for (let r = block.r1; r <= block.r2 && !any; r++) for (let c = block.c1; c <= block.c2 && !any; c++) any = has(r, c);
	if (!any) return data;
	const { from, to } = grow;
	const out = await changeTable(data, grow.name, { resize: to }, parseXml, serialize, true);
	if (to.r2 === from.r2) return out;

	const pkg = await openPackage(out, parseXml);
	const book = parseXml((await pkg.read(pkg.wbPath))!);
	const tables = await listTables(pkg, book, parseXml), t = tables.find((x) => x.name === grow.name)!;
	const top = from.r1 + Number(t.doc.documentElement.getAttribute("headerRowCount") ?? 1);
	const longer = (r: Rect) => r.r2 === from.r2 && (r.r1 === top || r.r1 === from.r1) && r.c1 >= from.c1 && r.c2 <= from.c2;
	/** `home`: the sheet the formula's on. `fixed`: only references that mean the same cells wherever it's used, or, for "rows", in every row. */
	const grown = (formula: string, home: string, fixed: boolean | "rows" = false) => mapRefs(formula, (x) => {
		const p = parseRefBody(x.body);
		const r = p?.r1 !== undefined && p.r2 !== undefined && p.c1 !== undefined && p.c2 !== undefined && x.body.includes(":") ? { r1: p.r1, c1: p.c1, r2: p.r2, c2: p.c2 } : null;
		const hit = r && (x.sheet ?? home).toLowerCase() === sheetName.toLowerCase() && longer(r) && (!fixed || (p!.abs.r1 && p!.abs.r2 && (fixed === "rows" || (p!.abs.c1 && p!.abs.c2))));
		return x.prefix + (hit ? refBodyText({ ...p!, r2: to.r2 }) : x.body);
	});
	const all = (d: Document | Element, n: string) => Array.from(d.getElementsByTagNameNS("*", n));
	let changed = false;
	const set = (el: Element, now: string) => {
		if (now === el.textContent) return;
		el.textContent = now;
		changed = true;
	};
	const put = (path: string, d: Document) => {
		if (changed) pkg.zip.file(pkg.find(path) ?? path, serialize(d));
		changed = false;
	};
	for (const s of wb.sheets) {
		const path = await pkg.sheetPath(s.name).catch(() => null), xml = path && await pkg.read(path);
		if (!path || !xml) continue;
		const d = parseXml(xml), here = s.name === sheetName;
		// Formulas saved as one with offsets are each written out where one of them changes.
		const shared = new Map<string, { text: string; row: number; col: number; all: { el: Element; now: string; was: string }[] }>();
		for (const f of all(d, "f")) {
			const cell = f.parentNode as Element, at = cell.localName === "c" ? parseA1(cell.getAttribute("r") ?? "") : null;
			if (!at) {
				if (!kids(f).length) set(f, grown(f.textContent ?? "", s.name, (cell.localName !== "sparkline")));
				continue;
			}
			// The table's own formulas read the new row where they read the whole column from every row (B2/SUM(B$2:B$9)), as in Excel.
			const own = here && at.row >= from.r1 && at.row <= to.r2 && at.col >= from.c1 && at.col <= from.c2;
			if (f.getAttribute("t") === "shared") {
				const si = f.getAttribute("si") ?? "";
				if (f.textContent) shared.set(si, { text: f.textContent, row: at.row, col: at.col, all: [] });
				const g = shared.get(si);
				if (!g) continue;
				const was = moveFormula(g.text, at.row - g.row, at.col - g.col);
				g.all.push({ el: f, was, now: grown(was, s.name, own && "rows") });
			} else set(f, grown(f.textContent ?? "", s.name, own && "rows"));
		}
		for (const g of shared.values()) if (g.all.some((x) => x.now !== x.was)) for (const x of g.all) {
			for (const a of ["t", "si", "ref"]) x.el.removeAttribute(a);
			x.el.textContent = x.now;
			changed = true;
		}
		for (const n of ["formula", "formula1", "formula2"]) for (const el of all(d, n)) if (!kids(el).length) set(el, grown(el.textContent ?? "", s.name, true));
		if (here) for (const kind of ["conditionalFormatting", "dataValidation"]) for (const el of all(d, kind)) {
			const inner = kids(el, "sqref")[0], was = el.getAttribute("sqref") ?? inner?.textContent ?? "";
			const now = was.split(/\s+/).map((ref) => { const r = typedRange(ref); return r && longer(r) ? rectText({ ...r, r2: to.r2 }) : ref; }).join(" ");
			if (now === was) continue;
			if (el.getAttribute("sqref") !== null) el.setAttribute("sqref", now);
			else inner!.textContent = now;
			changed = true;
		}
		put(path, d);
	}
	for (const el of all(book, "definedName")) if (!(el.getAttribute("name") ?? "").startsWith("_xlnm.")) set(el, grown(el.textContent ?? "", "\u0000", true));
	put(pkg.wbPath, book);
	for (const name of Object.keys(pkg.zip.files)) {
		if (!/^\/?xl[\\/]charts[\\/]chart[^\\/]*\.xml$/i.test(name)) continue;
		const d = parseXml((await pkg.read(name)) ?? "<a/>");
		for (const f of all(d, "f")) set(f, grown(f.textContent ?? "", "\u0000"));
		put(name, d);
	}

	// Other tables' column formulas that read the whole column, as their cells above.
	for (const x of tables) if (x !== t) {
		for (const f of all(x.doc, "calculatedColumnFormula")) set(f, grown(f.textContent ?? "", x.sheet, "rows"));
		put(x.path, x.doc);
	}

	const grid = wb.sheets.find((s) => s.name === sheetName);
	const styleOf = (ref: string) => (grid ? styleIndex(grid, ref) : cells.get(ref)?.style ?? 0);
	// A cell whose only format is the one typing gave it (a date's, a percentage's) takes the column's, as in Excel.
	const looks = (style: number) => JSON.stringify({ ...wb.styles?.[style], fmt: "" });
	const onlyTyped = (style: number) => looks(style) === looks(0);
	const edits: CellEdit[] = [];
	const columns = kids(kids(t.doc.documentElement, "tableColumns")[0]!, "tableColumn");
	for (let col = from.c1; col <= from.c2; col++) {
		const above = styleOf(`${indexToCol(col)}${from.r2}`);
		const calc = kids(columns[col - from.c1]!, "calculatedColumnFormula")[0];
		if (calc) set(calc, grown(calc.textContent ?? "", sheetName, "rows"));
		const like = columnFormula(columns[col - from.c1]!, cells, col, top, from.r2, (f) => grown(f, sheetName, "rows"));
		for (let row = from.r2 + 1; row <= to.r2; row++) {
			const ref = `${indexToCol(col)}${row}`, now = cells.get(ref);
			const style = above && (!styleOf(ref) || (onlyTyped(styleOf(ref)) && wb.styles?.[above]?.fmt !== "General")) ? { style: above } : {};
			if (has(row, col)) {
				if (style.style && !now!.formula) edits.push({ sheet: sheetName, ref, value: now!.value, ...style, ...(now!.rich ? { rich: now!.rich } : {}), ...(now!.error ? { error: true } : {}), ...(now!.vm ? { vm: now!.vm } : {}) });
			} else if (like) edits.push({ sheet: sheetName, ref, value: null, formula: moveFormula(like.formula, row - like.row, 0), ...style });
			else if (style.style) edits.push({ sheet: sheetName, ref, value: null, ...style });
		}
	}
	put(t.path, t.doc);
	const bytes = await save(pkg.zip);
	return edits.length ? applyEdits(bytes, edits, parseXml, serialize) : bytes;
}

/** A table's range as typed in Resize Table ("=$A$1:$D$20", "A1:D20"), or null when it isn't one block of cells. */
export function typedRange(typed: string): Rect | null {
	const s = typed.trim().replace(/^=/, "").replace(/^(?:'(?:[^']|'')+'|[^!]+)!/, "").replace(/\$/g, "");
	const p = parseRefBody(s);
	if (!p || p.r1 === undefined || p.c1 === undefined) return null;
	return { r1: p.r1, c1: p.c1, r2: p.r2 ?? p.r1, c2: p.c2 ?? p.c1 };
}
