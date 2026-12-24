// Cutting cells and pasting them elsewhere, as Excel moves them: every reference to a cell that was cut follows it (in
// formulas on any sheet, names, checks, conditional formats, charts and what pivot tables read), and its note, links, checks and
// conditional formats go with it. A reference to only part of what was cut stays as it is.
import { MAX_COL, MAX_ROW, type RefParts, mapAttrRefs, mapRefs, mapVmlRefs, moveFormula, parseRefBody, refBodyText } from "./refs";
import { originOf } from "./cond";
import { SHEET_ORDER, addRel, setComment } from "./comments";
import { rectMinus, rectText } from "./rules";
import { sheetPrefix } from "./sheets";
import { type Pkg, type Rect, openPackage, save } from "./styles";
import { type ParseXml, indexToCol, newElement, parseA1, relsPath, resolveTarget } from "./xlsx";
import { type CellEdit, type SerializeXml, WORKBOOK_ORDER, applyEdits, insertInOrder } from "./xlsx-write";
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

const kids = (el: Element, name?: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!name || (n as Element).localName === name));
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
const inside = (a: Rect, b: Rect) => a.r1 >= b.r1 && a.r2 <= b.r2 && a.c1 >= b.c1 && a.c2 <= b.c2;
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
	 * follow only if every one of those was cut.
	 */
	formula(text: string, own: string, home = own, over?: Rect[]): string {
		const at = over?.length ? originOf(over) : null;
		const reach = at ? { row: Math.max(...over!.map((r) => r.r2)) - at.row, col: Math.max(...over!.map((r) => r.c2)) - at.col } : { row: 0, col: 0 };
		return mapRefs(text, (t) => {
			const was = t.prefix + t.body;
			if (!same(t.sheet ?? own, this.m.sheet)) return was;
			const p = parseRefBody(t.body);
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

	/** Where a cell of the sheet the cells went to was before ("Sheet!A1"), or null for one emptied by the move. */
	source(sheet: string, ref: string): string | null {
		const p = parseA1(ref);
		if (!p) return `${sheet}!${ref}`;
		const cell = { r1: p.row, c1: p.col, r2: p.row, c2: p.col };
		if (same(sheet, this.m.toSheet) && inside(cell, this.to)) return `${this.m.sheet}!${indexToCol(p.col - this.dCol)}${p.row - this.dRow}`;
		return same(sheet, this.m.sheet) && inside(cell, this.m.from) ? null : `${sheet}!${ref}`;
	}
}

/** Where a cell was before `move`, for working out results again (WorkbookEditor.reworked). */
export function movedFrom(move: CellMove): (sheet: string, ref: string) => string | null {
	const m = new Mover(move);
	return (sheet, ref) => m.source(sheet, ref);
}

/**
 * Moves cells: `cells` are what was cut, by where they were, with their formulas and values. `rules`: whether checks and
 * conditional formats move too (an .ods file can't have those changed).
 */
export async function moveCells(data: Uint8Array, move: CellMove, cells: CellEdit[], parseXml: ParseXml, serialize: SerializeXml, { rules = true } = {}): Promise<Uint8Array> {
	const m = new Mover(move);
	if (!m.across && !m.dRow && !m.dCol) return data;
	if (m.to.r2 > MAX_ROW || m.to.c2 > MAX_COL) throw new Error("There isn't room there for what was cut.");
	const spills = await spillsIn(data, move, parseXml);
	const landing: CellEdit[] = [], left: CellEdit[] = [];
	for (const c of cells) {
		const p = parseA1(c.ref)!;
		landing.push({ ...c, sheet: move.toSheet, ref: `${indexToCol(p.col + m.dCol)}${p.row + m.dRow}` });
		if (m.across || !inside({ r1: p.row, c1: p.col, r2: p.row, c2: p.col }, m.to)) left.push({ sheet: move.sheet, ref: c.ref, value: null });
	}
	// Emptying a formula that spills clears where it spilled, so that's done before anything lands there. What it had
	// spilled goes in before the formula itself, which would otherwise find its way blocked.
	landing.sort((a, b) => Number(!!a.formula) - Number(!!b.formula));
	const emptied = spills.length ? await applyEdits(data, cells.map((c) => ({ sheet: move.sheet, ref: c.ref, value: null })), parseXml, serialize) : data;
	const placed = await applyEdits(emptied, spills.length ? landing : [...left, ...landing], parseXml, serialize);
	return new Follow(await openPackage(placed, parseXml), m, parseXml, serialize).run(spills, rules);
}

/** The ranges of the formulas that spill inside what was cut. */
async function spillsIn(data: Uint8Array, move: CellMove, parseXml: ParseXml): Promise<Rect[]> {
	const pkg = await openPackage(data, parseXml);
	const xml = await pkg.read(await pkg.sheetPath(move.sheet));
	if (!xml || !/\bt="array"/.test(xml)) return [];
	return all(parseXml(xml), "f").filter((f) => f.getAttribute("t") === "array").map((f) => rectOf(f.getAttribute("ref") ?? "")).filter((r): r is Rect => !!r && inside(r, move.from));
}

/** Everything that follows the cells once they've been moved. */
class Follow {
	/** Parts read so far, by path in lower case, with the path as it's written. */
	private docs = new Map<string, Document>();
	private paths = new Map<string, string>();

	constructor(private pkg: Pkg, private m: Mover, private parseXml: ParseXml, private serialize: SerializeXml) {}

	async run(spills: Rect[], rules: boolean): Promise<Uint8Array> {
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

		for (const s of sheets) {
			const doc = await this.load(s.path);
			if (!doc) continue;
			this.cellFormulas(doc, s.name, spills);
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
					for (const n of ["calculatedColumnFormula", "totalsRowFormula"]) for (const el of t ? all(t, n) : []) this.follow(el, s.name);
				}
			}
		}
		// The sheet the cells left comes last: what it hands over has to stay on the cells that landed on the other.
		if (rules) for (const s of [...sheets.filter((x) => x !== source), source]) {
			const doc = await this.load(s.path);
			if (doc) this.rules(doc, s.name, s === source ? to : null);
		}
		this.names(wb, sheets.length === 1 && all(wb, "sheet").length === 1 ? sheets[0]!.name : "\u0000");
		await this.elsewhere();
		await this.links(from, to, source.path, target.path);
		await this.moveNotes(target.path);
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

	private follow(el: Element, own: string, home = own, over?: Rect[]): void {
		const was = el.textContent ?? "";
		const now = was && this.m.formula(was, own, home, over);
		if (now !== was) el.textContent = now;
	}

	/** Formulas in cells. One that was cut still means the sheet it was on by a reference without a sheet. */
	private cellFormulas(doc: Document, sheet: string, spills: Rect[]): void {
		const { m } = this;
		const landed = same(sheet, m.m.toSheet);
		const shared = new Map<string, { text: string; row: number; col: number }>();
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
			if (f.getAttribute("t") === "dataTable" && !m.across && same(sheet, m.m.sheet)) {
				for (const a of ["r1", "r2"]) {
					const was = f.getAttribute(a);
					if (was) f.setAttribute(a, m.formula(was, sheet));
				}
			}
			// What it had spilled moved with it.
			const spill = moved && f.getAttribute("t") === "array" ? spills.find((r) => r.r1 + m.dRow === p.row && r.c1 + m.dCol === p.col) : undefined;
			if (spill) f.setAttribute("ref", rectText(m.shifted(spill)));
		}
	}

	/** Formulas on a sheet that aren't in its cells, its rules or its checks: what sparklines draw, and where they are. */
	private outside(doc: Document, sheet: string): void {
		for (const line of all(doc, "sparkline")) {
			for (const f of kids(line, "f")) this.follow(f, sheet);
			const at = kids(line, "sqref")[0], rect = rectOf(at?.textContent ?? "");
			if (!at || !rect) continue;
			if (!this.m.across && same(sheet, this.m.m.sheet) && inside(rect, this.m.m.from)) at.textContent = rectText(this.m.shifted(rect));
			else if (same(sheet, this.m.m.toSheet) && inside(rect, this.m.to)) line.parentNode!.removeChild(line);
		}
		for (const list of all(doc, "sparklines")) {
			const group = list.parentNode as Element;
			if (!kids(list).length && kids(group.parentNode as Element, "sparklineGroup").length > 1) group.parentNode!.removeChild(group);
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
				const texts = this.formulasOf(el);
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
					for (const f of this.formulasOf(e)) f.textContent = m.formula(moveFormula(f.textContent ?? "", at.row - was.row, at.col - was.col), sheet, home, rects);
				};
				const landed = cut.map((r) => m.shifted(r));
				const goes = m.across && cut.length ? other : null;
				if (goes) {
					const copy = goes.importNode(el, true);
					rewrite(copy, cut, m.m.toSheet);
					setCells(copy, landed);
					this.addRule(goes, copy, kind, el.namespaceURI === NS_X14);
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
				} else this.dropRule(el);
			}
			for (const list of all(doc, "dataValidations")) if (list.getAttribute("count") !== null) list.setAttribute("count", String(kids(list).length));
		}
	}

	/** The formulas of a rule or check: Excel 2010's kinds keep theirs in an <xm:f>, some inside another element. */
	private formulasOf(el: Element): Element[] {
		return ["formula", "formula1", "formula2", "f"].flatMap((n) => all(el, n)).filter((f) => !kids(f).length);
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

	/** Puts a rule or check moved from another sheet among this one's. */
	private addRule(doc: Document, el: Element, kind: "conditionalFormatting" | "dataValidation", x14: boolean): void {
		const ws = doc.documentElement;
		// Its rules come after the ones there, in the order they had.
		let last = Math.max(0, ...all(doc, "cfRule").map((r) => Number(r.getAttribute("priority")) || 0));
		for (const rule of all(el, "cfRule").sort((a, b) => Number(a.getAttribute("priority")) - Number(b.getAttribute("priority")))) if (rule.getAttribute("priority")) rule.setAttribute("priority", String(++last));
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
	private dropRule(el: Element): void {
		let gone: Element = el, parent = el.parentNode as Element;
		parent.removeChild(gone);
		while (["dataValidations", "conditionalFormattings", "ext", "extLst"].includes(parent.localName) && !kids(parent).length) {
			gone = parent;
			parent = gone.parentNode as Element;
			parent.removeChild(gone);
		}
	}

	private names(wb: Document, only: string): void {
		for (const el of all(wb, "definedName")) {
			const name = el.getAttribute("name") ?? "";
			// A sheet's filter and print settings are that sheet's.
			if (name === "_xlnm._FilterDatabase" || (this.m.across && name.startsWith("_xlnm."))) continue;
			// A name with a relative reference means another cell from each cell that uses it.
			if (!relative(el.textContent ?? "")) this.follow(el, only);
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
				for (const n of ["f", "sqref"]) for (const f of doc ? all(doc, n) : []) this.follow(f, "\u0000");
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
			if (place) h.setAttribute("location", m.formula(place, "\u0000"));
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

	/** The notes on cells that went to another sheet, with their text as the file has it. Threaded comments stay behind. */
	private async notesCut(path: string): Promise<{ ref: string; body: string; plain: string; author: string }[]> {
		const rels = await this.rels(path);
		const threads = new Set<string>();
		for (const r of rels.filter((x) => x.type.endsWith("/threadedComment"))) for (const c of all((await this.load(r.target)) ?? this.parseXml("<a/>"), "threadedComment")) threads.add((c.getAttribute("ref") ?? "").toUpperCase());
		const doc = await this.load(rels.find((r) => r.type.endsWith("/comments"))?.target ?? "");
		if (!doc) return [];
		const authors = all(doc, "author").map((a) => a.textContent ?? "");
		return all(doc, "comment").filter((c) => { const r = rectOf(c.getAttribute("ref") ?? ""); return r && inside(r, this.m.m.from) && !threads.has((c.getAttribute("ref") ?? "").toUpperCase()); }).map((c) => {
			const text = kids(c, "text")[0];
			const holder = this.parseXml(`<text xmlns="${doc.documentElement.namespaceURI ?? ""}"/>`);
			for (const n of text ? Array.from(text.childNodes) : []) holder.documentElement.appendChild(holder.importNode(n, true));
			return { ref: c.getAttribute("ref")!, body: this.serialize(holder), plain: text ? all(text, "t").map((t) => t.textContent ?? "").join("") : "", author: authors[Number(c.getAttribute("authorId") ?? 0)] ?? "" };
		});
	}

	/** Moves one note to the other sheet, keeping how its text looks and who wrote it. */
	private async noteAcross(data: Uint8Array, n: { ref: string; body: string; plain: string; author: string }): Promise<Uint8Array> {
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
		pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
		return save(pkg.zip);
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
