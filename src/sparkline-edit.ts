// Insert › Sparklines: new sparklines of a block of cells, one for each of its rows or columns, and changes to the ones a
// sheet has: their data, place, kind and look, or taking them away. Written as Excel writes them, in the sheet's
// x14:sparklineGroups; sparklines.ts reads and draws them.
import { SHEET_ORDER } from "./comments";
import { sheetPrefix } from "./sheets";
import type { SparklineGroup } from "./sparklines";
import { transitionally } from "./strict";
import { insertInOrder, openPackage, save } from "./styles";
import type { Rect } from "./styles";
import { indexToCol, newElement, parseA1, parseTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const NS_XM = "http://schemas.microsoft.com/office/excel/2006/main";
const NS_XMLNS = "http://www.w3.org/2000/xmlns/";
const SPARKLINES_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

export class SparklineError extends Error {}

export type SparklineKind = SparklineGroup["type"];
export type SparklineColor = keyof SparklineGroup["colors"];
export type SparklineShow = keyof SparklineGroup["show"];
export type SparklineLook = Omit<SparklineGroup, "lines">;

/** Excel's names for the kinds. */
export const SPARKLINE_KINDS: { kind: SparklineKind; label: string }[] = [{ kind: "line", label: "Line" }, { kind: "column", label: "Column" }, { kind: "stacked", label: "Win/Loss" }];

/** What a change asks for: only what's given changes. `data` and `at` go together. */
export interface SparklineChange {
	data?: string;
	at?: string;
	type?: SparklineKind;
	colors?: Partial<SparklineGroup["colors"]>;
	show?: Partial<SparklineGroup["show"]>;
	weight?: number;
	empty?: SparklineGroup["empty"];
	min?: SparklineGroup["min"];
	max?: SparklineGroup["max"];
	rightToLeft?: boolean;
}

/** A number typed in the sparkline window, NaN when it isn't one: "1,000" is a thousand, "1,5" and "0,125" are decimals. */
export function typedNumber(text: string): number {
	const t = text.trim();
	return t ? Number(/^[-+]?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d*)?$/.test(t) ? t.replace(/,/g, "") : t.replace(",", ".")) : NaN;
}

/** The look Excel gives new sparklines. */
export const newLook = (): SparklineLook => ({
	type: "line",
	colors: { series: "#376092", negative: "#d00000", axis: "#000000", markers: "#d00000", first: "#d00000", last: "#d00000", high: "#d00000", low: "#d00000" },
	show: { markers: false, high: false, low: false, first: false, last: false, negative: false, axis: false },
	weight: 0.75, empty: "gap", min: { type: "individual" }, max: { type: "individual" }, rightToLeft: false,
});

const kids = (el: Element, name?: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const refText = (r: Rect) => `${indexToCol(r.c1)}${r.r1}${r.r1 === r.r2 && r.c1 === r.c2 ? "" : `:${indexToCol(r.c2)}${r.r2}`}`;

/** A typed range ("Sheet1!B2:G6") as its sheet, when it names one, and its cells. */
function rangeOf(text: string): { sheet?: string; rect: Rect } | null {
	const t = parseTarget(withoutDollars(text));
	if (!t || t.end.row > 1048576 || t.end.col > 16384 || t.start.row < 1) return null;
	return { ...(t.sheet !== undefined ? { sheet: t.sheet } : {}), rect: { r1: t.start.row, c1: t.start.col, r2: t.end.row, c2: t.end.col } };
}

/** The range without its $ signs, which a sheet's own name may hold. */
function withoutDollars(text: string): string {
	const s = text.trim().replace(/^=/, ""), bang = s.lastIndexOf("!");
	return `${s.slice(0, bang + 1)}${s.slice(bang + 1).replace(/\$/g, "")}`;
}

/**
 * The sparklines a block of cells makes in a row or column of cells: one for each row of the data when there are as many,
 * else one for each column. When both fit, a column of cells takes the rows and a row takes the columns. Throws as
 * Excel refuses them.
 */
export function sparklineLines(data: string, at: string, sheet: string, sheets: { name: string; merges?: Rect[] }[]): SparklineGroup["lines"] {
	const from = rangeOf(data), to = rangeOf(at);
	if (!from) throw new SparklineError("Type the cells to draw, like B2:G6.");
	if (!to) throw new SparklineError("Type the cells the sparklines go in, like H2:H6.");
	const find = (name: string) => sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
	const source = find(from.sheet ?? sheet), here = find(sheet);
	if (!source) throw new SparklineError(`There's no sheet named "${from.sheet}".`);
	if (to.sheet !== undefined && to.sheet.toLowerCase() !== sheet.toLowerCase()) throw new SparklineError("Sparklines go on the sheet that's open. Pick cells on it.");
	const { rect: d } = from, { rect: l } = to;
	const down = l.c1 === l.c2;
	if (!down && l.r1 !== l.r2) throw new SparklineError("The sparklines' cells must all be in one row or one column.");
	const count = down ? l.r2 - l.r1 + 1 : l.c2 - l.c1 + 1;
	const rows = d.r2 - d.r1 + 1, cols = d.c2 - d.c1 + 1;
	const fits = { rows: count === rows, cols: count === cols };
	if (!fits.rows && !fits.cols) {
		throw new SparklineError(`The sparklines need a cell for each row or each column of the data: ${rows === cols ? rows : `${rows} or ${cols}`}, not ${count}.`);
	}
	// One cell takes a whole row or column of data, whichever way it runs.
	const byRow = count === 1 ? rows === 1 : fits.rows && (down || !fits.cols);
	const prefix = sheetPrefix(source.name);
	return Array.from({ length: count }, (_, i) => {
		const cell = { row: l.r1 + (down ? i : 0), col: l.c1 + (down ? 0 : i) };
		const merge = here?.merges?.find((m) => cell.row >= m.r1 && cell.row <= m.r2 && cell.col >= m.c1 && cell.col <= m.c2);
		if (merge && (merge.r1 !== cell.row || merge.c1 !== cell.col)) throw new SparklineError("A sparkline can't go in the middle of merged cells. Pick other cells, or unmerge them.");
		const part: Rect = byRow ? { ...d, r1: d.r1 + i, r2: d.r1 + i } : { ...d, c1: d.c1 + i, c2: d.c1 + i };
		return { cell: `${indexToCol(cell.col)}${cell.row}`, data: `${prefix}${refText(part)}` };
	});
}

/** The block of cells a group draws and the cells it's in, as its window shows them; empty when they aren't one block. */
export function sparklineBlock(group: SparklineGroup, sheet: string, sheets: { name: string }[]): { data: string; at: string } {
	const none = { data: "", at: "" };
	const from = group.lines.map((x) => rangeOf(x.data)), to = group.lines.map((x) => rangeOf(x.cell));
	if (!from.length || from.some((r) => !r) || to.some((r) => !r)) return none;
	const over = (rects: Rect[]): Rect => rects.reduce((a, b) => ({ r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2) }));
	const home = from[0]!.sheet ?? sheet;
	const block = { data: `${sheetPrefix(home)}${refText(over(from.map((r) => r!.rect)))}`, at: refText(over(to.map((r) => r!.rect))) };
	try {
		const same = (x: SparklineGroup["lines"]) => x.map((l) => `${l.cell} ${withoutDollars(l.data).toLowerCase()}`).sort().join("|");
		const named = group.lines.map((l) => ({ cell: withoutDollars(l.cell), data: l.data.includes("!") ? l.data : `${sheetPrefix(sheet)}${l.data}` }));
		return same(sparklineLines(block.data, block.at, sheet, sheets)) === same(named) ? block : none;
	} catch {
		return none;
	}
}

/** Whether a change's numbers and colours can be saved; throws saying what's wanted. */
function check(c: SparklineChange): void {
	if (c.weight !== undefined && !(c.weight > 0 && c.weight <= 1584)) throw new SparklineError("The line's width must be a number of points above 0, like 0.75.");
	for (const [key, name] of [["min", "lowest"], ["max", "highest"]] as const) {
		if (c[key]?.type === "custom" && !Number.isFinite(c[key].value)) throw new SparklineError(`Type a number for the axis's ${name} value.`);
	}
	if (Object.values(c.colors ?? {}).some((v) => !/^#[0-9a-f]{6}$/i.test(v))) throw new SparklineError("Pick a colour.");
}

/** A group's settings in the order the schema lists them, which Excel keeps to. */
const ATTRS = ["manualMax", "manualMin", "lineWeight", "type", "dateAxis", "displayEmptyCellsAs", "markers", "high", "low", "first", "last", "negative", "displayXAxis", "displayHidden", "minAxisType", "maxAxisType", "rightToLeft"];
const COLORS: SparklineColor[] = ["series", "negative", "axis", "markers", "first", "last", "high", "low"];
const colorTag = (c: SparklineColor) => `color${c[0]!.toUpperCase()}${c.slice(1)}`;

/** Sets what a change gives on a group; Excel leaves out a setting at its default. */
function applyLook(group: Element, c: SparklineChange): void {
	const set = (name: string, v: string | null) => { if (v === null) group.removeAttribute(name); else group.setAttribute(name, v); };
	if (c.type) set("type", c.type === "line" ? null : c.type);
	if (c.weight !== undefined) set("lineWeight", c.weight === 0.75 ? null : String(c.weight));
	if (c.empty) set("displayEmptyCellsAs", c.empty === "zero" ? null : c.empty);
	for (const [k, v] of Object.entries(c.show ?? {})) set(k === "axis" ? "displayXAxis" : k, v ? "1" : null);
	for (const [key, own] of [["min", "manualMin"], ["max", "manualMax"]] as const) {
		const a = c[key];
		if (!a) continue;
		set(`${key}AxisType`, a.type === "individual" ? null : a.type);
		set(own, a.type === "custom" ? String(a.value) : null);
	}
	if (c.rightToLeft !== undefined) set("rightToLeft", c.rightToLeft ? "1" : null);
	const attrs = ATTRS.flatMap((name) => { const v = group.getAttribute(name); return v === null || !group.hasAttribute(name) ? [] : [[name, v] as const]; });
	for (const [name] of attrs) group.removeAttribute(name);
	for (const [name, v] of attrs) group.setAttribute(name, v);
	for (const key of COLORS) {
		const css = c.colors?.[key];
		if (!css) continue;
		let el = kids(group, colorTag(key))[0];
		if (!el) {
			el = make(group.ownerDocument, colorTag(key));
			const later = new Set([...COLORS.slice(COLORS.indexOf(key) + 1).map(colorTag), "f", "sparklines"]);
			group.insertBefore(el, kids(group).find((k) => later.has(k.localName)) ?? null);
		}
		for (const a of ["theme", "tint", "indexed", "auto"]) el.removeAttribute(a);
		el.setAttribute("rgb", `FF${css.slice(1).toUpperCase()}`);
	}
}

const make = (doc: Document, name: string): Element => doc.createElementNS(NS_X14, `x14:${name}`);

/** Puts a group's sparklines in it, in place of those it had. */
function setLines(group: Element, lines: SparklineGroup["lines"]): void {
	const doc = group.ownerDocument;
	for (const old of kids(group, "sparklines")) group.removeChild(old);
	const list = make(doc, "sparklines");
	for (const l of lines) {
		const s = make(doc, "sparkline");
		for (const [tag, text] of [["f", l.data], ["sqref", l.cell]] as const) {
			const el = doc.createElementNS(NS_XM, `xm:${tag}`);
			el.textContent = text;
			s.appendChild(el);
		}
		list.appendChild(s);
	}
	group.appendChild(list);
}

/** Takes out the sparklines in cells `gone` says, and the groups, list and extension left with none. */
function dropLines(doc: Document, gone: (cell: { row: number; col: number }) => boolean, but?: Element): number {
	let count = 0;
	for (const group of all(doc, "sparklineGroup")) {
		if (group === but) continue;
		for (const s of all(group, "sparkline")) {
			const at = parseA1((kids(s, "sqref")[0]?.textContent ?? "").trim().replace(/\$/g, "").split(/[:\s]/)[0]!);
			if (!at || !gone(at)) continue;
			s.parentNode!.removeChild(s);
			count++;
		}
		if (!all(group, "sparkline").length) group.parentNode!.removeChild(group);
	}
	tidy(doc);
	return count;
}

/** Removes what held sparklines once it's empty. */
function tidy(doc: Document): void {
	for (const list of all(doc, "sparklineGroups")) {
		let el = list;
		while (["sparklineGroups", "ext", "extLst"].includes(el.localName) && !kids(el).length) {
			const up = el.parentNode as Element;
			up.removeChild(el);
			el = up;
		}
	}
}

/** The sheet's list of groups, made where Excel keeps it when the sheet has none. */
function groupList(doc: Document): Element {
	const had = all(doc, "sparklineGroups")[0];
	if (had) return had;
	const root = doc.documentElement;
	let exts = kids(root, "extLst")[0];
	if (!exts) insertInOrder(root, exts = newElement(doc, "extLst"), SHEET_ORDER);
	const ext = newElement(doc, "ext");
	ext.setAttribute("uri", SPARKLINES_URI);
	ext.setAttributeNS(NS_XMLNS, "xmlns:x14", NS_X14);
	const list = make(doc, "sparklineGroups");
	list.setAttributeNS(NS_XMLNS, "xmlns:xm", NS_XM);
	ext.appendChild(list);
	// Excel reads a sheet's extensions in any order.
	exts.appendChild(ext);
	return list;
}

/** Runs a change on a sheet's XML and saves it, a Strict file staying Strict. */
async function onSheet(data: Uint8Array, sheet: string, parseXml: ParseXml, serialize: SerializeXml, run: (doc: Document) => void): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) return transitionally(data, (plain) => onSheet(plain, sheet, parseXml, serialize, run));
	const path = await pkg.sheetPath(sheet);
	const doc = parseXml((await pkg.read(path))!);
	run(doc);
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

const cellsOf = (lines: SparklineGroup["lines"]) => { const at = new Set(lines.map((l) => l.cell)); return (c: { row: number; col: number }) => at.has(`${indexToCol(c.col)}${c.row}`); };
type Sheets = { name: string; merges?: Rect[] }[];

/** New sparklines on `sheet`, a group of their own; any already in those cells are replaced, as in Excel. */
export async function insertSparklines(data: Uint8Array, sheet: string, change: SparklineChange & { data: string; at: string }, sheets: Sheets, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	check(change);
	const lines = sparklineLines(change.data, change.at, sheet, sheets);
	return onSheet(data, sheet, parseXml, serialize, (doc) => {
		dropLines(doc, cellsOf(lines));
		const group = make(doc, "sparklineGroup"), base = newLook();
		applyLook(group, { ...base, ...change, colors: { ...base.colors, ...change.colors }, show: { ...base.show, ...change.show } });
		setLines(group, lines);
		groupList(doc).appendChild(group);
	});
}

/** The group whose sparkline is in `cell` changed: its data and place, its kind, or its look. */
export async function changeSparklines(data: Uint8Array, sheet: string, cell: string, change: SparklineChange, sheets: Sheets, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	check(change);
	const moved = change.data !== undefined || change.at !== undefined;
	const lines = moved ? sparklineLines(change.data ?? "", change.at ?? "", sheet, sheets) : null;
	return onSheet(data, sheet, parseXml, serialize, (doc) => {
		const group = all(doc, "sparklineGroup").find((g) => all(g, "sqref").some((s) => (s.textContent ?? "").trim().replace(/\$/g, "").toUpperCase() === cell.toUpperCase()));
		if (!group) throw new SparklineError("The sparkline changed since it was shown. Try again.");
		if (lines) {
			dropLines(doc, cellsOf(lines), group);
			setLines(group, lines);
		}
		applyLook(group, change);
	});
}

/** The sparklines in `rect` cleared, or with `groups`, every one of the groups they're in. */
export async function clearSparklines(data: Uint8Array, sheet: string, rect: Rect, groups: boolean, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const inRect = (c: { row: number; col: number }) => c.row >= rect.r1 && c.row <= rect.r2 && c.col >= rect.c1 && c.col <= rect.c2;
	return onSheet(data, sheet, parseXml, serialize, (doc) => {
		if (!groups) {
			dropLines(doc, inRect);
			return;
		}
		for (const g of all(doc, "sparklineGroup")) {
			if (all(g, "sqref").some((s) => { const at = parseA1((s.textContent ?? "").trim().replace(/\$/g, "")); return !!at && inRect(at); })) g.parentNode!.removeChild(g);
		}
		tidy(doc);
	});
}

/** The groups with a sparkline in `rect`, the one in its first cell first. */
export function sparklinesIn(groups: SparklineGroup[] | undefined, rect: Rect): { group: SparklineGroup; cell: string }[] {
	return (groups ?? []).flatMap((group) => {
		const hit = group.lines.find((l) => { const at = parseA1(l.cell.replace(/\$/g, "")); return !!at && at.row >= rect.r1 && at.row <= rect.r2 && at.col >= rect.c1 && at.col <= rect.c2; });
		return hit ? [{ group, cell: hit.cell.replace(/\$/g, "") }] : [];
	});
}

/** Where new sparklines of a block go when nothing else is said: the column of cells beside it, a cell for each row. */
export const beside = (rect: Rect): string => refText({ r1: rect.r1, r2: rect.r2, c1: rect.c2 + 1, c2: rect.c2 + 1 });
