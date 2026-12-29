// Cutting cells and pasting them elsewhere, as Excel moves them: every reference to a cell that was cut follows it (in
// formulas on any sheet, names, checks, conditional formats, charts and what pivot tables read), and its note or comments,
// links, sparkline, checks, conditional formats and merged cells go with it. A reference to only part of what was cut stays as it is.
import { MAX_COL, MAX_ROW, type RefParts, mapAttrRefs, mapRefs, mapVmlRefs, moveFormula, parseRefBody, refBodyText } from "./refs";
import { originOf } from "./cond";
import { SHEET_ORDER, addRel, addThread, setComment } from "./comments";
import { rectMinus, rectText } from "./rules";
import { firstRow, setError } from "./structure";
import { sheetPrefix } from "./sheets";
import { type Pkg, type Rect, openPackage, save } from "./styles";
import { type ParseXml, indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import { type CellEdit, type SerializeXml, WORKBOOK_ORDER, applyEdits, insertInOrder, nameCells } from "./xlsx-write";
import { standardVmlPrefixes } from "./xml";

export interface CellMove {
	sheet: string;
	/** What was cut. Whole columns or rows reach to the sheet's last row or column. */
	from: Rect;
	toSheet: string;
	/** Where its top-left cell goes. */
	row: number;
	col: number;
}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
/** Where a sheet keeps Excel 2010's own kinds of rules and checks. */
const EXT_URI: Record<string, string> = { conditionalFormattings: "{78C0D931-6437-407d-A8EE-F0AAD7539E65}", dataValidations: "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" };

const SPARKLINES_URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

const kids = (el: Element, name?: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
const inside = (a: Rect, b: Rect) => a.r1 >= b.r1 && a.r2 <= b.r2 && a.c1 >= b.c1 && a.c2 <= b.c2;
const overlaps = (a: Rect, b: Rect) => !!common(a, b);
const common = (a: Rect, b: Rect): Rect | null => {
	const r = { r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) };
	return r.r1 <= r.r2 && r.c1 <= r.c2 ? r : null;
};
const rectOf = (ref: string): Rect | null => {
	const p = parseRefBody(ref.replace(/\$/g, ""));
	return p && { r1: p.r1 ?? 1, c1: p.c1 ?? 1, r2: p.r2 ?? MAX_ROW, c2: p.c2 ?? MAX_COL };
};
const rectsOf = (sqref: string) => sqref.trim().split(/\s+/).map(rectOf).filter((r): r is Rect => !!r);
const relId = (el: Element) => el.getAttributeNS(NS_REL, "id") || el.getAttribute("r:id") || "";

/** The move worked out: how far, and where everything lands. */
class Mover {
	readonly dRow: number;
	readonly dCol: number;
	readonly to: Rect;
	readonly across: boolean;
	/** The parts of the tables that were cut, whose formulas were written on the sheet they left. */
	readonly tables = new Set<string>();

	constructor(readonly m: CellMove) {
		this.dRow = m.row - m.from.r1;
		this.dCol = m.col - m.from.c1;
		this.to = this.shifted(m.from);
		this.across = !same(m.sheet, m.toSheet);
	}

	shifted(r: Rect): Rect {
		return { r1: r.r1 + this.dRow, c1: r.c1 + this.dCol, r2: r.r2 + this.dRow, c2: r.c2 + this.dCol };
	}

	/**
	 * A formula after the move. `own` is the sheet its references without one meant, `home` the sheet it's on now.
	 * `over`: a rule's or check's cells, whose relative references stand for a cell further on for each of them; they
	 * follow only if every one of those was cut. `lost`: a reference to just cells that were pasted over becomes #REF!, as
	 * in Excel; one that reaches further ends where Excel has it end (see left). "kept": a chart's, which reads what's
	 * there now instead of breaking.
	 */
	formula(text: string, own: string, home = own, over?: Rect[], lost: boolean | "kept" = false): string {
		const at = over?.length ? originOf(over) : null;
		const reach = at ? { row: Math.max(...over!.map((r) => r.r2)) - at.row, col: Math.max(...over!.map((r) => r.c2)) - at.col } : { row: 0, col: 0 };
		return mapRefs(text, (t) => {
			const was = t.prefix + t.body, on = t.sheet ?? own, p = t.prefix.startsWith("[") ? null : parseRefBody(t.body);
			if (lost && p && same(on, this.m.toSheet)) {
				const area = { r1: Math.min(p.r1 ?? 1, p.r2 ?? MAX_ROW), r2: Math.max(p.r1 ?? 1, p.r2 ?? MAX_ROW), c1: Math.min(p.c1 ?? 1, p.c2 ?? MAX_COL), c2: Math.max(p.c1 ?? 1, p.c2 ?? MAX_COL) };
				const all = same(on, this.m.sheet) && inside(area, this.m.from), fixed = !reach.row && !reach.col || (!!p.abs.r1 && !!p.abs.r2 && !!p.abs.c1 && !!p.abs.c2);
				const left = all ? area : fixed ? this.left(area, same(on, this.m.sheet)) : inside(area, this.to) ? null : area;
				const prefix = t.sheet === undefined && !same(own, home) ? sheetPrefix(on) : t.prefix;
				if (!left) return lost === "kept" ? was : prefix + "#REF!";
				// Whole columns stay whole, and corners written the other way round (B2:A1) as they are.
				const by = p.r1 !== undefined && p.r1 <= p.r2! && (left.r1 !== area.r1 || left.r2 !== area.r2), bc = p.c1 !== undefined && p.c1 <= p.c2! && (left.c1 !== area.c1 || left.c2 !== area.c2);
				if (by || bc) return prefix + refBodyText({ ...p, ...(by ? { r1: left.r1, r2: left.r2 } : {}), ...(bc ? { c1: left.c1, c2: left.c2 } : {}) });
			}
			if (!same(on, this.m.sheet)) return was;
			if (p) {
				const span = {
					r1: p.r1 ?? 1, r2: p.r2 === undefined ? MAX_ROW : p.r2 + (p.abs.r2 ? 0 : reach.row),
					c1: p.c1 ?? 1, c2: p.c2 === undefined ? MAX_COL : p.c2 + (p.abs.c2 ? 0 : reach.col),
				};
				// Corners can be written either way round (B2:A1).
				const area = { r1: Math.min(span.r1, p.r2 ?? MAX_ROW), r2: Math.max(span.r2, p.r1 ?? 1), c1: Math.min(span.c1, p.c2 ?? MAX_COL), c2: Math.max(span.c2, p.c1 ?? 1) };
				if (inside(area, this.m.from)) {
					const by = (n: number | undefined, d: number) => (n === undefined ? n : n + d);
					const q: RefParts = { ...p, r1: by(p.r1, this.dRow), r2: by(p.r2, this.dRow), c1: by(p.c1, this.dCol), c2: by(p.c2, this.dCol) };
					const prefix = this.across ? (t.sheet === undefined && same(home, this.m.toSheet) ? "" : sheetPrefix(this.m.toSheet)) : t.prefix;
					return prefix + refBodyText(q);
				}
			}
			// What stayed behind is on another sheet now.
			return t.sheet === undefined && !same(own, home) ? sheetPrefix(this.m.sheet) + t.body : was;
		});
	}

	/**
	 * What a range on the sheet the cells went to is after the move, when it wasn't cut whole; null when none of it is
	 * left. As in Excel (checked there), one whose end was cut and moved along it follows that end, unless it went past
	 * the other end, and one whose end was pasted over loses those cells. `from`: the cells came from that sheet too.
	 */
	private left(area: Rect, from: boolean): Rect | null {
		interface Span { a: number; b: number }
		const rows = (r: Rect): Span => ({ a: r.r1, b: r.r2 }), cols = (r: Rect): Span => ({ a: r.c1, b: r.c2 });
		const has = (x: Span, y: Span) => x.a <= y.a && x.b >= y.b;
		for (const [along, across, d, aside] of [[rows, cols, this.dRow, this.dCol], [cols, rows, this.dCol, this.dRow]] as const) {
			if (!has(across(this.to), across(area))) continue;
			const r = along(area), f = along(this.m.from), t = along(this.to);
			// Written out in full (A1:A1048576), it's whole columns or rows, which stay whole.
			if (r.a === 1 && r.b === (along === rows ? MAX_ROW : MAX_COL)) continue;
			const put = (s: Span): Rect => (along === rows ? { ...area, r1: s.a, r2: s.b } : { ...area, c1: s.a, c2: s.b });
			const first = f.a <= r.a && f.b >= r.a, last = f.a <= r.b && f.b >= r.b;
			if (from && !aside && first !== last) {
				if (first ? t.a > r.b : t.b < r.a) return area;
				if (has(r, t) && !has(r, f)) return put(first ? { a: r.a + d, b: r.b } : { a: r.a, b: r.b + d });
				// The cells of it that moved, and those that neither moved nor were pasted over.
				let a = Math.max(r.a, f.a) + d, b = Math.min(r.b, f.b) + d;
				for (const s of [first ? { a: f.b + 1, b: r.b } : { a: r.a, b: f.a - 1 }]) {
					for (const k of [{ a: s.a, b: Math.min(s.b, t.a - 1) }, { a: Math.max(s.a, t.b + 1), b: s.b }]) if (k.a <= k.b) [a, b] = [Math.min(a, k.a), Math.max(b, k.b)];
				}
				return put({ a, b });
			}
			if (has(t, r)) return null;
			if (t.a <= r.a && t.b >= r.a && t.a < r.a) return put({ a: t.b + 1, b: r.b });
			if (t.b >= r.b && t.a <= r.b && t.b > r.b) return put({ a: r.a, b: t.a - 1 });
		}
		return area;
	}

	/** Where a cell of the sheet the cells went to was before ("Sheet!A1"), or null for one emptied by the move. */
	source(sheet: string, ref: string): string | null {
		const p = parseA1(ref);
		if (!p) return `${sheet}!${ref}`;
		const cell = { r1: p.row, c1: p.col, r2: p.row, c2: p.col };
		if (same(sheet, this.m.toSheet) && inside(cell, this.to)) return `${this.m.sheet}!${indexToCol(p.col - this.dCol)}${p.row - this.dRow}`;
		return same(sheet, this.m.sheet) && inside(cell, this.m.from) ? null : `${sheet}!${ref}`;
	}
}

/** The formulas of a rule or check: Excel 2010's kinds keep theirs in an <xm:f>, some inside another element. */
export function formulasOf(el: Element): Element[] {
	return ["formula", "formula1", "formula2", "f"].flatMap((n) => all(el, n)).filter((f) => !kids(f).length);
}

/** Has rules from another sheet come after the ones there, in the order they had, before addRule puts them in. */
export function ranked(doc: Document, blocks: Element[]): void {
	const rank = (r: Element) => Number(r.getAttribute("priority")) || 0;
	let last = all(doc, "cfRule").reduce((n, r) => Math.max(n, rank(r)), 0);
	for (const rule of blocks.flatMap((b) => all(b, "cfRule")).filter((r) => r.getAttribute("priority")).sort((a, b) => rank(a) - rank(b))) rule.setAttribute("priority", String(++last));
}

/** Puts a rule or check moved from another sheet among this one's. */
export function addRule(doc: Document, el: Element, kind: "conditionalFormatting" | "dataValidation", x14: boolean): void {
	const ws = doc.documentElement;
	const plural = `${kind}s`;
	if (!x14) {
		if (kind === "conditionalFormatting") {
			insertInOrder(ws, el, SHEET_ORDER);
			return;
		}
		let list = kids(ws, plural)[0];
		if (!list) {
			list = newElement(doc, plural);
			insertInOrder(ws, list, SHEET_ORDER);
		}
		list.appendChild(el);
		list.setAttribute("count", String(kids(list).length));
		return;
	}
	let list = all(doc, plural).find((l) => l.namespaceURI === NS_X14);
	if (!list) {
		let exts = kids(ws, "extLst")[0];
		if (!exts) {
			exts = newElement(doc, "extLst");
			insertInOrder(ws, exts, SHEET_ORDER);
		}
		const ext = newElement(doc, "ext");
		ext.setAttribute("uri", EXT_URI[plural]!);
		ext.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:x14", NS_X14);
		list = doc.createElementNS(NS_X14, `x14:${plural}`);
		ext.appendChild(list);
		// Excel wants conditional formats before checks here.
		exts.insertBefore(ext, plural === "conditionalFormattings" ? exts.firstChild : kids(exts).find((e) => e.getAttribute("uri") !== EXT_URI.conditionalFormattings) ?? null);
	}
	list.appendChild(el);
	if (kind === "dataValidation") list.setAttribute("count", String(kids(list).length));
}

/** Takes a rule or check away, and what held it once that's empty. */
export function dropRule(el: Element): void {
	let gone: Element = el, parent = el.parentNode as Element;
	parent.removeChild(gone);
	while (["dataValidations", "conditionalFormattings", "ext", "extLst"].includes(parent.localName) && !kids(parent).length) {
		gone = parent;
		parent = gone.parentNode as Element;
		parent.removeChild(gone);
	}
}

/** Where a cell was before `move`, for working out results again (WorkbookEditor.reworked). */
export function movedFrom(move: CellMove): (sheet: string, ref: string) => string | null {
	const m = new Mover(move);
	return (sheet, ref) => m.source(sheet, ref);
}

/**
 * Moves cells: `cells` are what was cut, by where they were, with their formulas and values. `rules`: whether checks and
 * conditional formats move too, and so for `links` and `notes`. `under`: cells there already that whole columns
 * or rows land on where they had nothing, which go.
 */
export async function moveCells(data: Uint8Array, move: CellMove, cells: CellEdit[], parseXml: ParseXml, serialize: SerializeXml, { rules = true, links = true, notes = true, under = [] as string[] } = {}): Promise<Uint8Array> {
	const m = new Mover(move);
	if (!m.across && !m.dRow && !m.dCol) return data;
	if (m.to.r2 > MAX_ROW || m.to.c2 > MAX_COL) throw new Error("There isn't room there for what was cut.");
	const spills = await spillsIn(data, move, parseXml), whatIfs = await dataTablesIn(data, move, parseXml);
	data = await moveTables(data, m, parseXml, serialize);
	const landing: CellEdit[] = under.map((ref) => ({ sheet: move.toSheet, ref, value: null, style: 0 })), left: CellEdit[] = [];
	for (const c of cells) {
		const p = parseA1(c.ref)!;
		landing.push({ ...c, sheet: move.toSheet, ref: `${indexToCol(p.col + m.dCol)}${p.row + m.dRow}` });
		if (m.across || !inside({ r1: p.row, c1: p.col, r2: p.row, c2: p.col }, m.to)) left.push({ sheet: move.sheet, ref: c.ref, value: null, style: 0 });
	}
	// Emptying a formula that spills clears where it spilled, so that's done before anything lands there. What it had
	// spilled goes in before the formula itself, which would otherwise find its way blocked.
	landing.sort((a, b) => Number(!!a.formula) - Number(!!b.formula));
	const emptied = spills.length ? await applyEdits(data, cells.map((c) => ({ sheet: move.sheet, ref: c.ref, value: null, style: 0 })), parseXml, serialize) : data;
	const placed = await applyEdits(emptied, spills.length ? landing : [...left, ...landing], parseXml, serialize);
	return new Follow(await openPackage(placed, parseXml), m, parseXml, serialize).run(spills, { rules, links, notes }, whatIfs);
}

/** The formulas of the what-if data tables whose results were all cut. The cells land with just the results. */
async function dataTablesIn(data: Uint8Array, move: CellMove, parseXml: ParseXml): Promise<Element[]> {
	const pkg = await openPackage(data, parseXml);
	const xml = await pkg.read(await pkg.sheetPath(move.sheet));
	if (!xml || !/\bt="dataTable"/.test(xml)) return [];
	return all(parseXml(xml), "f").filter((f) => { const r = f.getAttribute("t") === "dataTable" ? rectOf(f.getAttribute("ref") ?? "") : null; return !!r && inside(r, move.from); });
}

/** The ranges of the formulas that spill inside what was cut. */
async function spillsIn(data: Uint8Array, move: CellMove, parseXml: ParseXml): Promise<Rect[]> {
	const pkg = await openPackage(data, parseXml);
	const xml = await pkg.read(await pkg.sheetPath(move.sheet));
	if (!xml || !/\bt="array"/.test(xml)) return [];
	return all(parseXml(xml), "f").filter((f) => f.getAttribute("t") === "array").map((f) => rectOf(f.getAttribute("ref") ?? "")).filter((r): r is Rect => !!r && inside(r, move.from));
}

/**
 * Tables cut whole go with their cells, as in Excel, keeping their names and columns. It's done before the cells move, so
 * that emptying their headings doesn't rename their columns.
 */
async function moveTables(data: Uint8Array, m: Mover, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const source = await pkg.sheetPath(m.m.sheet), target = await pkg.sheetPath(m.m.toSheet);
	const on = async (sheet: string) => {
		const xml = await pkg.read(relsPath(sheet)), rels = xml ? parseXml(xml) : null;
		const out: { rel: Element; rels: Document; path: string; doc: Document; rect: Rect }[] = [];
		for (const rel of rels ? all(rels, "Relationship") : []) {
			if (!(rel.getAttribute("Type") ?? "").endsWith("/table")) continue;
			const path = resolveTarget(sheet, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")), text = await pkg.read(path);
			const doc = text ? parseXml(text) : null, rect = rectOf(doc?.documentElement.getAttribute("ref") ?? "");
			if (doc && rect) out.push({ rel, rels: rels!, path, doc, rect });
		}
		return out;
	};
	const here = await on(source), cut = here.filter((t) => inside(t.rect, m.m.from));
	if (!cut.length) return data;
	const others = m.across ? await on(target) : here.filter((t) => !cut.includes(t));
	const put = (path: string, doc: Document) => pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	for (const t of cut) {
		const name = t.doc.documentElement.getAttribute("displayName") ?? "The table";
		if (all(t.doc, "filterColumn").length) throw new Error(`${name} is filtered. Clear its filter first, then move it.`);
		if (others.some((o) => overlaps(o.rect, m.shifted(t.rect)))) throw new Error("A table can't be put over part of another table.");
		for (const el of [t.doc.documentElement, ...["autoFilter", "sortState", "sortCondition"].flatMap((n) => all(t.doc, n))]) {
			const r = rectOf(el.getAttribute("ref") ?? "");
			if (r) el.setAttribute("ref", rectText(m.shifted(r)));
		}
		put(t.path, t.doc);
		m.tables.add(t.path.toLowerCase());
	}
	if (m.across) {
		const from = parseXml((await pkg.read(source))!), to = parseXml((await pkg.read(target))!);
		const relsXml = await pkg.read(relsPath(target));
		const rels = parseXml(relsXml ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
		let parts = kids(to.documentElement, "tableParts")[0];
		if (!parts) {
			parts = newElement(to, "tableParts");
			insertInOrder(to.documentElement, parts, SHEET_ORDER);
		}
		for (const t of cut) {
			const id = t.rel.getAttribute("Id");
			t.rel.parentNode!.removeChild(t.rel);
			for (const el of all(from, "tablePart")) if (relId(el) === id) el.parentNode!.removeChild(el);
			const part = newElement(to, "tablePart");
			part.setAttributeNS(NS_REL, "r:id", addRel(rels, `${NS_REL}/table`, `/${t.path}`));
			parts.appendChild(part);
		}
		parts.setAttribute("count", String(kids(parts, "tablePart").length));
		for (const list of all(from, "tableParts")) {
			if (kids(list).length) list.setAttribute("count", String(kids(list).length));
			else list.parentNode!.removeChild(list);
		}
		// All of a sheet's come from the one document.
		put(relsPath(source), cut[0]!.rels);
		put(relsPath(target), rels);
		put(source, from);
		put(target, to);
	}
	return save(pkg.zip);
}

/** A note on a cell that went to another sheet, and the threaded comment it's the copy of, if it is one. */
interface CutNote { ref: string; body: string; plain: string; author: string; thread?: Element[] }

/** Everything that follows the cells once they've been moved. */
class Follow {
	/** Parts read so far, by path in lower case, with the path as it's written. */
	private docs = new Map<string, Document>();
	/** The sheet's filter went with what was cut. */
	private filterMoved = false;
	private paths = new Map<string, string>();

	constructor(private pkg: Pkg, private m: Mover, private parseXml: ParseXml, private serialize: SerializeXml) {}

	async run(spills: Rect[], { rules, links, notes: withNotes }: { rules: boolean; links: boolean; notes: boolean }, whatIfs: Element[] = []): Promise<Uint8Array> {
		const { pkg, m } = this;
		const wb = (await this.load(pkg.wbPath))!;
		const sheets: { name: string; path: string }[] = [];
		const wbRels = await this.rels(pkg.wbPath);
		for (const el of all(wb, "sheet")) {
			const rel = wbRels.find((r) => r.id === relId(el));
			if (rel?.type.endsWith("/worksheet")) sheets.push({ name: el.getAttribute("name") ?? "", path: rel.target });
		}
		const source = sheets.find((s) => same(s.name, m.m.sheet)), target = sheets.find((s) => same(s.name, m.m.toSheet));
		if (!source || !target) throw new Error("The sheet isn't there any more.");
		const from = (await this.load(source.path))!, to = (await this.load(target.path))!;
		const notes = m.across ? await this.notesCut(source.path) : [];
		const drawn = m.across ? this.sparklinesCut(from) : [];
		await this.merges(from, to, target.path);
		// A filter on what was cut goes with it on the same sheet, as in Excel, unless it hides some of the rows.
		const filter = m.across ? undefined : kids(from.documentElement, "autoFilter")[0], filtered = rectOf(filter?.getAttribute("ref") ?? "");
		if (filter && filtered && inside(filtered, m.m.from) && !kids(filter, "filterColumn").length) {
			for (const el of [filter, ...all(filter, "sortState"), ...all(filter, "sortCondition")]) {
				const r = rectOf(el.getAttribute("ref") ?? "");
				if (r) el.setAttribute("ref", rectText(m.shifted(r)));
			}
			this.filterMoved = true;
		}

		for (const s of sheets) {
			const doc = await this.load(s.path);
			if (!doc) continue;
			this.cellFormulas(doc, s.name, spills, whatIfs);
			this.outside(doc, s.name);
			mapAttrRefs(doc, (f) => m.formula(f, s.name));
			for (const r of await this.rels(s.path)) {
				if (r.type.endsWith("/drawing") || r.type.endsWith("/ctrlProp")) {
					const part = await this.load(r.target);
					if (part) mapAttrRefs(part, (f) => m.formula(f, s.name));
				} else if (r.type.endsWith("/vmlDrawing")) {
					const xml = await pkg.read(r.target), moved = xml && mapVmlRefs(xml, (f) => m.formula(f, s.name));
					if (moved && moved !== xml) pkg.zip.file(pkg.find(r.target) ?? r.target, moved);
				} else if (r.type.endsWith("/table")) {
					const t = await this.load(r.target);
					if (t && same(s.name, m.m.sheet) && !m.tables.has(r.target.toLowerCase())) this.stayingRow(t);
					for (const n of ["calculatedColumnFormula", "totalsRowFormula"]) for (const el of t ? all(t, n) : []) this.follow(el, m.tables.has(r.target.toLowerCase()) ? m.m.sheet : s.name, s.name);
				}
			}
		}
		if (drawn.length) this.addSparklines(to, drawn);
		// The sheet the cells left comes last: what it hands over has to stay on the cells that landed on the other.
		if (rules) for (const s of [...sheets.filter((x) => x !== source), source]) {
			const doc = await this.load(s.path);
			if (doc) this.rules(doc, s.name, s === source ? to : null);
		}
		this.names(wb, sheets.length === 1 && all(wb, "sheet").length === 1 ? sheets[0]!.name : "\u0000");
		await this.elsewhere();
		if (links) await this.links(from, to, source.path, target.path);
		if (withNotes) await this.moveNotes(target.path);
		await this.recalc(wb, wbRels);
		for (const [key, doc] of this.docs) pkg.zip.file(pkg.find(key) ?? this.paths.get(key) ?? key, this.serialize(doc));
		let out = await save(pkg.zip);
		for (const n of notes) out = await this.noteAcross(out, n);
		return out;
	}

	private async load(path: string): Promise<Document | null> {
		const key = path.toLowerCase(), had = this.docs.get(key);
		if (had) return had;
		const xml = await this.pkg.read(path);
		if (xml === null) return null;
		const doc = this.parseXml(xml);
		this.docs.set(key, doc);
		return doc;
	}

	/** A part's relationships inside the workbook. */
	private async rels(part: string): Promise<{ id: string; type: string; target: string; el: Element }[]> {
		const doc = await this.load(relsPath(part));
		return (doc ? all(doc, "Relationship") : []).filter((r) => r.getAttribute("TargetMode") !== "External").map((el) => ({
			el, id: el.getAttribute("Id") ?? "", type: el.getAttribute("Type") ?? "", target: resolveTarget(part, (el.getAttribute("Target") ?? "").replace(/\\/g, "/")),
		}));
	}

	/** Before cells of a table's rows go: a column formula that reads them from its own row, or one near it, is written for a row where it reads none of them. */
	private stayingRow(table: Document): void {
		const root = table.documentElement, p = parseRefBody(root.getAttribute("ref") ?? ""), { from, sheet } = this.m.m;
		const spots = same(sheet, this.m.m.toSheet) ? [from, this.m.to] : [from];
		if (p?.r1 === undefined || p.r2 === undefined) return;
		const top = p.r1 + Number(root.getAttribute("headerRowCount") ?? 1), bottom = p.r2 - Number(root.getAttribute("totalsRowCount") ?? 0);
		/** Whether something that's different for each row of the formula is among the cells that go or are pasted over. */
		const reads = (f: string) => {
			let hit = false;
			mapRefs(f, (t) => {
				const q = parseRefBody(t.body);
				if (q?.r1 !== undefined && q.r2 !== undefined && !(q.abs.r1 && q.abs.r2) && !t.prefix.startsWith("[") && (t.sheet === undefined || same(t.sheet, sheet))) {
					const [r1, r2] = [Math.min(q.r1, q.r2), Math.max(q.r1, q.r2)], [c1, c2] = [Math.min(q.c1 ?? 1, q.c2 ?? MAX_COL), Math.max(q.c1 ?? 1, q.c2 ?? MAX_COL)];
					hit ||= spots.some((x) => x.r1 <= r2 && x.r2 >= r1 && x.c1 <= c2 && x.c2 >= c1);
				}
				return t.prefix + t.body;
			});
			return hit;
		};
		for (const el of all(table, "calculatedColumnFormula")) {
			const text = el.textContent ?? "", at = text && firstRow(text);
			if (!at || !reads(text)) continue;
			for (let row = top; row <= bottom; row++) {
				if (spots.some((x) => row >= x.r1 && row <= x.r2)) continue;
				const now = moveFormula(text, row - at, 0);
				if (now.split("#REF!").length !== text.split("#REF!").length || reads(now)) continue;
				el.textContent = now;
				break;
			}
		}
	}

	private follow(el: Element, own: string, home = own, over?: Rect[], lost: boolean | "kept" = !over): void {
		const was = el.textContent ?? "";
		const now = was && this.m.formula(was, own, home, over, lost);
		if (now !== was) el.textContent = now;
	}

	/** Formulas in cells. One that was cut still means the sheet it was on by a reference without a sheet. */
	private cellFormulas(doc: Document, sheet: string, spills: Rect[], whatIfs: Element[]): void {
		const { m } = this;
		const landed = same(sheet, m.m.toSheet);
		const shared = new Map<string, { text: string; row: number; col: number }>();
		for (const data of all(doc, "sheetData")) nameCells(data);
		if (landed) this.putTables(doc, whatIfs);
		for (const f of all(doc, "f")) {
			const cell = f.parentNode as Element;
			if (cell.localName !== "c") continue;
			const p = parseA1(cell.getAttribute("r") ?? "");
			const moved = landed && !!p && inside({ r1: p.row, c1: p.col, r2: p.row, c2: p.col }, m.to);
			// Formulas saved as one with offsets are each written out, as only some may change.
			if (f.getAttribute("t") === "shared" && p) {
				const si = f.getAttribute("si") ?? "";
				if (f.textContent) shared.set(si, { text: f.textContent, row: p.row, col: p.col });
				const first = shared.get(si);
				if (!first) continue;
				f.textContent = moveFormula(first.text, p.row - first.row, p.col - first.col);
				for (const a of ["t", "si", "ref"]) f.removeAttribute(a);
			}
			const own = moved ? m.m.sheet : sheet;
			this.follow(f, own, sheet);
			if (f.getAttribute("t") === "dataTable") this.inputs(f, doc, own, sheet);
			// What it had spilled moved with it.
			const spill = moved && f.getAttribute("t") === "array" ? spills.find((r) => r.r1 + m.dRow === p.row && r.c1 + m.dCol === p.col) : undefined;
			if (spill) f.setAttribute("ref", rectText(m.shifted(spill)));
		}
	}

	/** A data table's input cells follow a cut on their sheet, where the table has to be too. One cut to another sheet, or
	 *  pasted over, is gone: the table's results are #REF!, as in Excel. `own`: the sheet the table was on. */
	private inputs(f: Element, doc: Document, own: string, home: string): void {
		const { m } = this;
		for (const a of ["r1", "r2"]) {
			const at = parseA1(f.getAttribute(a) ?? ""), cell = at && { r1: at.row, c1: at.col, r2: at.row, c2: at.col }, gone = a === "r1" ? "del1" : "del2";
			if (!cell || /^(1|true)$/.test(f.getAttribute(gone) ?? "")) continue;
			const went = same(own, m.m.sheet) && inside(cell, m.m.from);
			if (same(went ? m.m.toSheet : own, home) && (went || !same(own, m.m.toSheet) || !inside(cell, m.to))) {
				if (went) f.setAttribute(a, rectText(m.shifted(cell)));
				continue;
			}
			f.setAttribute(gone, "1");
			const filled = rectOf(f.getAttribute("ref") ?? "");
			for (const c of filled ? all(doc, "c") : []) {
				const p = parseA1(c.getAttribute("r") ?? "");
				if (p && inside({ r1: p.row, c1: p.col, r2: p.row, c2: p.col }, filled!)) setError(c, "#REF!");
			}
		}
	}

	/** Puts the formulas of data tables that were cut whole back over their results, where those are now. */
	private putTables(doc: Document, whatIfs: Element[]): void {
		const cells = whatIfs.length ? new Map(all(doc, "c").map((c) => [c.getAttribute("r") ?? "", c])) : null;
		for (const was of whatIfs) {
			const ref = this.m.shifted(rectOf(was.getAttribute("ref")!)!), c = cells!.get(`${indexToCol(ref.c1)}${ref.r1}`);
			if (!c) continue;
			const f = newElement(doc, "f");
			for (const a of Array.from(was.attributes)) if (a.name !== "xmlns") f.setAttribute(a.name, a.value);
			f.setAttribute("ref", rectText(ref));
			c.insertBefore(f, c.firstChild);
		}
	}

	/** Formulas on a sheet that aren't in its cells, its rules or its checks: what sparklines draw, and where they are. */
	private outside(doc: Document, sheet: string): void {
		for (const line of all(doc, "sparkline")) {
			for (const f of kids(line, "f")) this.follow(f, sheet, sheet, undefined, false);
			const at = kids(line, "sqref")[0], rect = rectOf(at?.textContent ?? "");
			if (!at || !rect) continue;
			if (!this.m.across && same(sheet, this.m.m.sheet) && inside(rect, this.m.m.from)) at.textContent = rectText(this.m.shifted(rect));
			else if (same(sheet, this.m.m.toSheet) && inside(rect, this.m.to)) line.parentNode!.removeChild(line);
		}
		for (const list of all(doc, "sparklines")) {
			if (!kids(list).length) this.dropGroup(list.parentNode as Element);
		}
	}

	/** The sparklines in cells that went to another sheet, taken off this one: each in a group of its own look. */
	private sparklinesCut(doc: Document): Element[] {
		const out: Element[] = [];
		for (const group of all(doc, "sparklineGroup")) {
			const cut = all(group, "sparkline").filter((line) => {
				const r = rectOf(kids(line, "sqref")[0]?.textContent ?? "");
				return r && inside(r, this.m.m.from);
			});
			if (!cut.length) continue;
			const copy = group.cloneNode(true) as Element;
			const list = kids(copy, "sparklines")[0]!;
			for (const line of kids(list)) list.removeChild(line);
			for (const line of cut) {
				const at = kids(line, "sqref")[0]!;
				at.textContent = rectText(this.m.shifted(rectOf(at.textContent ?? "")!));
				list.appendChild(line);
			}
			// The date axis it goes by, and what it draws, are read from the sheet it was on.
			for (const f of all(copy, "f")) this.follow(f, this.m.m.sheet, this.m.m.toSheet, undefined, false);
			for (const a of Array.from(copy.attributes)) if (a.localName === "uid" || a.name.endsWith(":uid")) copy.setAttribute(a.name, `{${crypto.randomUUID().toUpperCase()}}`);
			out.push(copy);
			if (all(group, "sparkline").length) continue;
			this.dropGroup(group);
		}
		return out;
	}

	/** Takes out a group of sparklines left with none, and what held it if that's empty too. */
	private dropGroup(group: Element): void {
		let gone = group, parent = group.parentNode as Element;
		parent.removeChild(gone);
		while (["sparklineGroups", "ext", "extLst"].includes(parent.localName) && !kids(parent).length) {
			gone = parent;
			parent = gone.parentNode as Element;
			parent.removeChild(gone);
		}
	}

	/** Puts groups of sparklines on the sheet the cells went to. */
	private addSparklines(doc: Document, groups: Element[]): void {
		let list = all(doc, "sparklineGroups")[0];
		if (!list) {
			const ws = doc.documentElement;
			let exts = kids(ws, "extLst")[0];
			if (!exts) {
				exts = newElement(doc, "extLst");
				insertInOrder(ws, exts, SHEET_ORDER);
			}
			const ext = newElement(doc, "ext");
			ext.setAttribute("uri", SPARKLINES_URI);
			ext.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:x14", NS_X14);
			list = doc.createElementNS(NS_X14, "x14:sparklineGroups");
			ext.appendChild(list);
			exts.appendChild(ext);
		}
		for (const g of groups) list.appendChild(doc.importNode(g, true));
	}

	/** Merged cells that were cut go with them, and any they land on, even in part, come apart, as in Excel. */
	private async merges(from: Document, to: Document, toPath: string): Promise<void> {
		const { m } = this;
		const cells = (doc: Document) => kids(doc.documentElement, "mergeCells").flatMap((l) => kids(l, "mergeCell")).map((el) => ({ el, rect: rectOf(el.getAttribute("ref") ?? "") }));
		const cut = cells(from).filter((x) => x.rect && inside(x.rect, m.m.from));
		for (const x of cut) x.el.parentNode!.removeChild(x.el);
		for (const x of cells(to)) if (x.rect && overlaps(x.rect, m.to)) x.el.parentNode!.removeChild(x.el);
		if (cut.length) {
			for (const r of (await this.rels(toPath)).filter((x) => x.type.endsWith("/table"))) {
				const t = rectOf((await this.load(r.target))?.documentElement.getAttribute("ref") ?? "");
				if (t && cut.some((x) => overlaps(t, m.shifted(x.rect!)))) throw new Error("A table can't hold merged cells. Unmerge them first.");
			}
			let list = kids(to.documentElement, "mergeCells")[0];
			if (!list) {
				list = newElement(to, "mergeCells");
				insertInOrder(to.documentElement, list, SHEET_ORDER);
			}
			for (const x of cut) {
				const el = newElement(to, "mergeCell");
				el.setAttribute("ref", rectText(m.shifted(x.rect!)));
				list.appendChild(el);
			}
		}
		for (const doc of new Set([from, to])) for (const list of kids(doc.documentElement, "mergeCells")) {
			if (kids(list).length) list.setAttribute("count", String(kids(list).length));
			else list.parentNode!.removeChild(list);
		}
	}

	/**
	 * A sheet's conditional formats and checks: the cells cut take theirs along (to `other`, the sheet they went to, when
	 * this is the one they were cut from), and the cells they land on lose their own.
	 */
	private rules(doc: Document, sheet: string, other: Document | null): void {
		const { m } = this;
		const isSource = same(sheet, m.m.sheet), isTarget = same(sheet, m.m.toSheet);
		for (const kind of ["conditionalFormatting", "dataValidation"] as const) {
			const came: Element[] = [];
			for (const el of all(doc, kind)) {
				const sqrefEl = el.getAttribute("sqref") === null ? kids(el, "sqref")[0] : undefined;
				const sqref = el.getAttribute("sqref") ?? sqrefEl?.textContent ?? "";
				const cells = rectsOf(sqref);
				// A pivot table's own rules go by its fields.
				if (!cells.length || el.getAttribute("pivot") === "1") continue;
				const cut = isSource ? cells.map((r) => common(r, m.m.from)).filter((r): r is Rect => !!r) : [];
				let stay = cells;
				if (cut.length) stay = stay.flatMap((r) => rectMinus(r, m.m.from));
				if (isTarget) stay = stay.flatMap((r) => rectMinus(r, m.to));
				const texts = formulasOf(el);
				if (!cut.length && stay.length === cells.length && stay.every((r, i) => rectText(r) === rectText(cells[i]!))) {
					for (const f of texts) this.follow(f, sheet, sheet, cells);
					continue;
				}
				const was = originOf(cells);
				const setCells = (e: Element, rects: Rect[]) => {
					const text = rects.map(rectText).join(" ");
					const inner = kids(e, "sqref")[0];
					if (e.getAttribute("sqref") !== null) e.setAttribute("sqref", text);
					else if (inner) inner.textContent = text;
				};
				// Each formula is written for the top-left cell, so it's rewritten for the one that is now.
				const rewrite = (e: Element, rects: Rect[], home: string) => {
					const at = originOf(rects);
					for (const f of formulasOf(e)) f.textContent = m.formula(moveFormula(f.textContent ?? "", at.row - was.row, at.col - was.col, true), sheet, home, rects);
				};
				const landed = cut.map((r) => m.shifted(r));
				const goes = m.across && cut.length ? other : null;
				if (goes) {
					const copy = goes.importNode(el, true);
					rewrite(copy, cut, m.m.toSheet);
					setCells(copy, landed);
					came.push(copy);
				} else if (cut.length && stay.length && texts.some((f) => relative(f.textContent ?? ""))) {
					// Part went and part stayed, and what each cell compares with depends on where it is: two of them now.
					const copy = el.cloneNode(true) as Element;
					rewrite(copy, cut, sheet);
					setCells(copy, landed);
					this.renumber(doc, copy);
					el.parentNode!.insertBefore(copy, el.nextSibling);
				} else if (cut.length) {
					rewrite(el, stay.length ? cells : cut, sheet);
					setCells(el, [...stay, ...landed]);
					continue;
				}
				if (stay.length) {
					rewrite(el, stay, sheet);
					setCells(el, stay);
				} else dropRule(el);
			}
			if (other) {
				ranked(other, came);
				for (const el of came) addRule(other, el, kind, el.namespaceURI === NS_X14);
			}
			for (const list of all(doc, "dataValidations")) if (list.getAttribute("count") !== null) list.setAttribute("count", String(kids(list).length));
		}
	}

	/** Gives a copied block of rules priorities of its own, just after the ones it was copied from. */
	private renumber(doc: Document, copy: Element): void {
		for (const rule of all(copy, "cfRule")) {
			const at = Number(rule.getAttribute("priority"));
			if (at) {
				for (const other of all(doc, "cfRule")) {
					const n = Number(other.getAttribute("priority"));
					if (n > at) other.setAttribute("priority", String(n + 1));
				}
				for (const own of all(copy, "cfRule")) if (own !== rule && Number(own.getAttribute("priority")) > at) own.setAttribute("priority", String(Number(own.getAttribute("priority")) + 1));
				rule.setAttribute("priority", String(at + 1));
			}
			if (rule.getAttribute("id")) rule.setAttribute("id", `{${crypto.randomUUID().toUpperCase()}}`);
			// The one it was copied from keeps its part in the sheet's extension.
			for (const ext of kids(rule, "extLst")) rule.removeChild(ext);
		}
	}

	private names(wb: Document, only: string): void {
		for (const el of all(wb, "definedName")) {
			const name = el.getAttribute("name") ?? "";
			// A sheet's filter and print settings are that sheet's.
			if ((name === "_xlnm._FilterDatabase" && !this.filterMoved) || (this.m.across && name.startsWith("_xlnm."))) continue;
			// A name with a relative reference means another cell from each cell that uses it.
			if (!relative(el.textContent ?? "")) this.follow(el, only, only, undefined, !name.startsWith("_xlnm."));
		}
	}

	/** Charts, and the cells pivot tables read. */
	private async elsewhere(): Promise<void> {
		const { m, pkg } = this;
		const paths: string[] = [];
		pkg.zip.forEach((name, entry) => { if (!entry.dir) paths.push(name.replace(/\\/g, "/").replace(/^\//, "")); });
		for (const path of paths) {
			if (/^xl\/(?:charts\/chart|chartsheets\/)[^/]*\.xml$/i.test(path)) {
				const doc = await this.load(path);
				for (const n of ["f", "sqref"]) for (const f of doc ? all(doc, n) : []) this.follow(f, "\u0000", "\u0000", undefined, "kept");
			} else if (/^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i.test(path)) {
				const doc = await this.load(path);
				for (const src of doc ? all(doc, "worksheetSource") : []) {
					const rect = rectOf(src.getAttribute("ref") ?? "");
					// One with a relationship reads another workbook.
					if (!rect || relId(src) || !same(src.getAttribute("sheet") ?? "", m.m.sheet) || !inside(rect, m.m.from)) continue;
					src.setAttribute("ref", rectText(m.shifted(rect)));
					src.setAttribute("sheet", m.m.toSheet);
				}
			}
		}
	}

	/** Links on cells, and links to the cells that moved. */
	private async links(from: Document, to: Document, fromPath: string, toPath: string): Promise<void> {
		const { m } = this;
		for (const doc of this.docs.values()) for (const h of all(doc, "hyperlink")) {
			const place = h.getAttribute("location");
			// One with a relationship is to a place in another file.
			if (place && !relId(h)) h.setAttribute("location", m.formula(place, "\u0000"));
		}
		const cut = all(from, "hyperlink").filter((h) => { const r = rectOf(h.getAttribute("ref") ?? ""); return r && inside(r, m.m.from); });
		for (const h of all(to, "hyperlink")) {
			const r = rectOf(h.getAttribute("ref") ?? "");
			if (r && inside(r, m.to) && !cut.includes(h)) this.dropLink(h);
		}
		for (const h of cut) {
			const ref = rectText(m.shifted(rectOf(h.getAttribute("ref")!)!));
			if (!m.across) {
				h.setAttribute("ref", ref);
				continue;
			}
			const copy = to.importNode(h, true);
			copy.setAttribute("ref", ref);
			const id = relId(h);
			if (id) {
				const rel = all((await this.load(relsPath(fromPath)))!, "Relationship").find((r) => r.getAttribute("Id") === id);
				let rels = await this.load(relsPath(toPath));
				if (!rels) {
					const path = relsPath(toPath);
					rels = this.parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
					this.docs.set(path.toLowerCase(), rels);
					this.paths.set(path.toLowerCase(), path);
				}
				if (!rel) continue;
				const now = addRel(rels, rel.getAttribute("Type") ?? `${NS_REL}/hyperlink`, rel.getAttribute("Target") ?? "");
				const mode = rel.getAttribute("TargetMode");
				if (mode) all(rels, "Relationship").find((r) => r.getAttribute("Id") === now)!.setAttribute("TargetMode", mode);
				const attr = Array.from(copy.attributes).find((a) => a.localName === "id" || a.name === "r:id")!;
				attr.value = now;
			}
			let list = kids(to.documentElement, "hyperlinks")[0];
			if (!list) {
				list = newElement(to, "hyperlinks");
				insertInOrder(to.documentElement, list, SHEET_ORDER);
			}
			list.appendChild(copy);
			this.dropLink(h);
		}
	}

	private dropLink(h: Element): void {
		const list = h.parentNode as Element;
		list.removeChild(h);
		if (!kids(list).length) list.parentNode?.removeChild(list);
	}

	/** Where a note's cell goes on its own sheet: elsewhere, nowhere (null: something landed on it), or as it was. */
	private noteTo(ref: string): string | null {
		const r = rectOf(ref);
		if (!r) return ref;
		if (!this.m.across && inside(r, this.m.m.from)) return rectText(this.m.shifted(r));
		return inside(r, this.m.to) ? null : ref;
	}

	/** Notes, threaded comments and their boxes on the sheet the cells went to: those that moved within it, and those landed on. */
	private async moveNotes(path: string): Promise<void> {
		for (const r of await this.rels(path)) {
			const tag = r.type.endsWith("/comments") ? "comment" : r.type.endsWith("/threadedComment") ? "threadedComment" : null;
			if (tag) {
				const doc = await this.load(r.target);
				for (const c of doc ? all(doc, tag) : []) {
					const to = this.noteTo(c.getAttribute("ref") ?? "");
					if (to) c.setAttribute("ref", to);
					else c.parentNode!.removeChild(c);
				}
			} else if (r.type.endsWith("/vmlDrawing")) {
				const raw = await this.pkg.read(r.target);
				if (!raw || !/<x:Row>|:Row>/.test(raw)) continue;
				const out = standardVmlPrefixes(raw).replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (shape) => {
					// A note's box has its cell, counted from 0, and which cells its corners are in.
					const row = /<x:Row>\s*(\d+)\s*<\/x:Row>/.exec(shape), col = /<x:Column>\s*(\d+)\s*<\/x:Column>/.exec(shape);
					if (!row || !col || !/ObjectType="Note"/.test(shape)) return shape;
					const was = `${indexToCol(Number(col[1]) + 1)}${Number(row[1]) + 1}`, to = this.noteTo(was);
					if (to === was) return shape;
					if (!to) return "";
					const p = parseA1(to)!, dRow = p.row - 1 - Number(row[1]), dCol = p.col - 1 - Number(col[1]);
					return shape.replace(row[0], `<x:Row>${p.row - 1}</x:Row>`).replace(col[0], `<x:Column>${p.col - 1}</x:Column>`).replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (all: string, body: string) => {
						const n = body.split(",").map((x) => Number(x.trim()));
						if (n.length !== 8 || n.some(Number.isNaN)) return all;
						for (const [i, d] of [[0, dCol], [2, dRow], [4, dCol], [6, dRow]] as const) n[i] = Math.max(0, n[i]! + d);
						return `<x:Anchor>${n.join(", ")}</x:Anchor>`;
					});
				});
				this.pkg.zip.file(this.pkg.find(r.target) ?? r.target, out);
			}
		}
	}

	/** The notes on cells that went to another sheet, with their text as the file has it; threaded comments, taken off this sheet, go with the note that's their copy. */
	private async notesCut(path: string): Promise<CutNote[]> {
		const rels = await this.rels(path);
		const doc = await this.load(rels.find((r) => r.type.endsWith("/comments"))?.target ?? "");
		if (!doc) return [];
		// One without a note, which isn't how Excel saves them, stays where it is rather than getting lost.
		const noted = new Set(all(doc, "comment").map((c) => (c.getAttribute("ref") ?? "").toUpperCase()));
		const threads = new Map<string, Element[]>();
		for (const r of rels.filter((x) => x.type.endsWith("/threadedComment"))) {
			const part = await this.load(r.target);
			for (const c of part ? all(part, "threadedComment") : []) {
				const ref = (c.getAttribute("ref") ?? "").toUpperCase(), at = rectOf(ref);
				if (!at || !inside(at, this.m.m.from) || !noted.has(ref)) continue;
				threads.set(ref, [...(threads.get(ref) ?? []), c]);
				c.parentNode!.removeChild(c);
			}
		}
		const authors = all(doc, "author").map((a) => a.textContent ?? "");
		return all(doc, "comment").filter((c) => { const r = rectOf(c.getAttribute("ref") ?? ""); return r && inside(r, this.m.m.from); }).map((c) => {
			const text = kids(c, "text")[0];
			const holder = this.parseXml(`<text xmlns="${doc.documentElement.namespaceURI ?? ""}"/>`);
			for (const n of text ? Array.from(text.childNodes) : []) holder.documentElement.appendChild(holder.importNode(n, true));
			return { ref: c.getAttribute("ref")!, body: this.serialize(holder), plain: text ? all(text, "t").map((t) => t.textContent ?? "").join("") : "", author: authors[Number(c.getAttribute("authorId") ?? 0)] ?? "", thread: threads.get((c.getAttribute("ref") ?? "").toUpperCase()) };
		});
	}

	/** Moves one note to the other sheet, keeping how its text looks and who wrote it. */
	private async noteAcross(data: Uint8Array, n: CutNote): Promise<Uint8Array> {
		const { m, parseXml, serialize } = this;
		const to = rectText(m.shifted(rectOf(n.ref)!));
		const placed = await setComment(await setComment(data, m.m.sheet, n.ref, null, parseXml, serialize), m.m.toSheet, to, n.plain, parseXml, serialize);
		const pkg = await openPackage(placed, parseXml);
		const path = (await new Follow(pkg, m, parseXml, serialize).rels(await pkg.sheetPath(m.m.toSheet))).find((r) => r.type.endsWith("/comments"))?.target;
		const doc = path ? parseXml((await pkg.read(path))!) : null;
		const comment = doc && all(doc, "comment").find((c) => same(c.getAttribute("ref") ?? "", to));
		if (!path || !doc || !comment) return placed;
		comment.replaceChild(doc.importNode(parseXml(n.body).documentElement, true), kids(comment, "text")[0]!);
		const authors = all(doc, "authors")[0];
		if (authors) {
			let i = kids(authors, "author").findIndex((a) => a.textContent === n.author);
			if (i < 0) {
				const a = doc.createElementNS(doc.documentElement.namespaceURI, "author");
				a.textContent = n.author;
				authors.appendChild(a);
				i = kids(authors, "author").length - 1;
			}
			comment.setAttribute("authorId", String(i));
		}
		if (n.thread) comment.setAttribute("shapeId", "0");
		pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
		const out = await save(pkg.zip);
		return n.thread ? addThread(out, m.m.toSheet, to, n.thread, parseXml, serialize) : out;
	}

	/** Excel lists formula cells in a chain, which it makes again when it's gone, and works everything out on opening. */
	private async recalc(wb: Document, wbRels: { type: string; target: string; el: Element }[]): Promise<void> {
		for (const r of wbRels.filter((x) => x.type.endsWith("/calcChain"))) {
			const name = this.pkg.find(r.target);
			if (name) this.pkg.zip.remove(name);
			r.el.parentNode?.removeChild(r.el);
			const types = await this.load("[Content_Types].xml");
			for (const o of types ? all(types, "Override") : []) if (same((o.getAttribute("PartName") ?? "").replace(/^\//, ""), r.target)) o.parentNode?.removeChild(o);
		}
		let calc = all(wb, "calcPr")[0];
		if (!calc) {
			calc = newElement(wb, "calcPr");
			insertInOrder(wb.documentElement, calc, WORKBOOK_ORDER);
		}
		calc.setAttribute("fullCalcOnLoad", "1");
	}
}

/** Whether a formula has a reference that isn't wholly fixed with $ signs. */
function relative(formula: string): boolean {
	let any = false;
	mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		if (p && ((p.r1 !== undefined && !(p.abs.r1 && p.abs.r2)) || (p.c1 !== undefined && !(p.abs.c1 && p.abs.c2)))) any = true;
		return t.prefix + t.body;
	});
	return any;
}
