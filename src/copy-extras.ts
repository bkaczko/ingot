// What copied and filled cells take along besides what's in them, as in Excel: conditional formats, checks, links and
// notes. The cells they land on lose their own.
import { type NoteLike, SHEET_ORDER, addRel, notesOn, setComments } from "./comments";
import { originOf } from "./cond";
import { addRule, dropRule, formulasOf, ranked } from "./move-cells";
import { moveFormula, parseRefBody } from "./refs";
import { rectMinus, rectText } from "./rules";
import { type Rect, openPackage, save } from "./styles";
import { type ParseXml, type Sheet, indexToCol, newElement, parseA1, readWorkbook, relsPath } from "./xlsx";
import { type SerializeXml, applyEdits, insertInOrder } from "./xlsx-write";

/** Cells copied, and the top-left cell of where they went. */
export interface Copied { from: Rect; row: number; col: number }

export interface CopyExtras {
	sheet: string;
	toSheet: string;
	parts: Copied[];
	/** "formats": just the conditional formats (Paste special › Formats). "fill": everything but notes, as Excel's fill. */
	what: "all" | "fill" | "formats";
}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

const kids = (el: Element, name: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);
const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const common = (a: Rect, b: Rect): Rect | null => {
	const r = { r1: Math.max(a.r1, b.r1), c1: Math.max(a.c1, b.c1), r2: Math.min(a.r2, b.r2), c2: Math.min(a.c2, b.c2) };
	return r.r1 <= r.r2 && r.c1 <= r.c2 ? r : null;
};
const landing = (p: Copied, r = p.from): Rect => {
	const dRow = p.row - p.from.r1, dCol = p.col - p.from.c1;
	return { r1: r.r1 + dRow, c1: r.c1 + dCol, r2: r.r2 + dRow, c2: r.c2 + dCol };
};
const relId = (el: Element) => el.getAttributeNS(NS_REL, "id") || el.getAttribute("r:id") || "";
const rectsOf = (sqref: string): Rect[] => sqref.trim().split(/\s+/).flatMap((ref) => {
	const p = parseRefBody(ref.replace(/\$/g, ""));
	return p ? [{ r1: p.r1 ?? 1, c1: p.c1 ?? 1, r2: p.r2 ?? 1048576, c2: p.c2 ?? 16384 }] : [];
});

/** The same cells in fewer ranges: those side by side, or one under the other, become one. */
export function joined(rects: Rect[]): Rect[] {
	let out = rects;
	for (let before = Infinity; out.length < before;) {
		before = out.length;
		for (const down of [false, true]) {
			const next: Rect[] = [];
			for (const r of [...out].sort(down ? (a, b) => a.c1 - b.c1 || a.c2 - b.c2 || a.r1 - b.r1 : (a, b) => a.r1 - b.r1 || a.r2 - b.r2 || a.c1 - b.c1)) {
				const last = next.at(-1);
				if (last && down && last.c1 === r.c1 && last.c2 === r.c2 && r.r1 <= last.r2 + 1) last.r2 = Math.max(last.r2, r.r2);
				else if (last && !down && last.r1 === r.r1 && last.r2 === r.r2 && r.c1 <= last.c2 + 1) last.c2 = Math.max(last.c2, r.c2);
				else next.push({ ...r });
			}
			out = next;
		}
	}
	return out;
}

/** The parts left after taking `cut` out of `rects`. */
const without = (rects: Rect[], cut: Rect[]): Rect[] => {
	const sorted = [...cut].sort((a, b) => a.r1 - b.r1);
	return rects.flatMap((r) => {
		// Each cut only meets what's left near it: rows above the cuts still to come are done with.
		const done: Rect[] = [];
		let open = [r];
		for (const c of sorted) {
			if (!common(r, c)) continue;
			const still: Rect[] = [];
			for (const o of open) (o.r2 < c.r1 ? done : still).push(o);
			open = still.flatMap((o) => (common(o, c) ? rectMinus(o, c) : [o]));
		}
		return [...done, ...open];
	});
};

/** Whether copying these cells would carry anything along, or take anything away where they land. */
export function hasExtras(from: Sheet, to: Sheet, parts: Copied[], what: CopyExtras["what"]): boolean {
	const sources = joined(parts.map((p) => p.from)), targets = joined(parts.map((p) => landing(p)));
	const any = (s: Sheet, rects: Rect[]) => {
		const hit = (r: Rect) => rects.some((x) => common(r, x));
		const at = (refs: Iterable<string> | undefined) => [...refs ?? []].some((ref) => { const p = parseA1(ref); return !!p && hit({ r1: p.row, c1: p.col, r2: p.row, c2: p.col }); });
		if (s.conditions?.some((b) => b.ranges.some(hit))) return true;
		if (what === "formats") return false;
		return !!s.validations?.some((v) => v.ranges.some(hit)) || at(s.hyperlinks?.keys()) || (what === "all" && at(s.comments?.keys()));
	};
	return any(from, sources) || any(to, targets);
}

/** Gives the cells just pasted or filled the conditional formats, checks, links and notes of the ones they came from. */
export async function copyExtras(data: Uint8Array, copy: CopyExtras, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const { parts, what } = copy, across = copy.sheet.toLowerCase() !== copy.toSheet.toLowerCase();
	const pkg = await openPackage(data, parseXml);
	const fromPath = await pkg.sheetPath(copy.sheet), toPath = await pkg.sheetPath(copy.toSheet);
	const to = parseXml((await pkg.read(toPath))!), from = across ? parseXml((await pkg.read(fromPath))!) : to;
	// One cell pasted on a merged one is pasted on all of it.
	const landings = joined(parts.map((p) => landing(p))), covers = all(to, "mergeCell").flatMap((m) => rectsOf(m.getAttribute("ref") ?? "")).filter((m) => landings.some((t) => common({ ...m, r2: m.r1, c2: m.c1 }, t)));
	const targets = covers.length ? joined([...without(landings, covers), ...covers]) : landings;
	// Filling and pasting over many cells comes from the same few.
	const byFrom = new Map<string, { from: Rect; parts: Copied[] }>();
	for (const p of parts) {
		const key = rectText(p.from), had = byFrom.get(key);
		if (had) had.parts.push(p);
		else byFrom.set(key, { from: p.from, parts: [p] });
	}
	const landed = (cells: Rect[]) => joined([...byFrom.values()].flatMap((g) => cells.flatMap((r) => { const hit = common(r, g.from); return hit ? g.parts.map((p) => landing(p, hit)) : []; })));
	let changed = false;

	const sqrefOf = (el: Element) => el.getAttribute("sqref") ?? kids(el, "sqref")[0]?.textContent ?? "";
	const setCells = (el: Element, rects: Rect[]) => {
		const text = rects.map(rectText).join(" "), inner = kids(el, "sqref")[0];
		if (el.getAttribute("sqref") !== null) el.setAttribute("sqref", text);
		else if (inner) inner.textContent = text;
		changed = true;
	};
	/** Its formulas are written for its cells' top-left one: when that's another cell now, they're written for it. */
	const rewrite = (el: Element, was: Rect[], now: Rect[]) => {
		const a = originOf(was), b = originOf(now);
		if (a.row !== b.row || a.col !== b.col) for (const f of formulasOf(el)) f.textContent = moveFormula(f.textContent ?? "", b.row - a.row, b.col - a.col, true);
	};
	/** Whether a formula of it can't be written for the top-left of `now`. */
	const breaks = (el: Element, was: Rect[], now: Rect[]) => {
		const a = originOf(was), b = originOf(now), lost = (f: string) => f.split("#REF!").length;
		return formulasOf(el).some((f) => { const t = f.textContent ?? ""; return lost(moveFormula(t, b.row - a.row, b.col - a.col, true)) > lost(t); });
	};
	/** A copied rule's ids are its own; one in two parts (a data bar) is joined by the id both have. */
	const ids = new Map<string, string>();
	const alone = (el: Element) => {
		const fresh = (id: string) => ids.get(id) ?? ids.set(id, `{${crypto.randomUUID().toUpperCase()}}`).get(id)!;
		for (const e of [el, ...Array.from(el.getElementsByTagNameNS("*", "*"))]) {
			if (e.namespaceURI === NS_X14 && e.localName === "id" && e.textContent) e.textContent = fresh(e.textContent);
			else if (e.namespaceURI === NS_X14 && e.localName === "cfRule" && e.getAttribute("id")) e.setAttribute("id", fresh(e.getAttribute("id")!));
			for (const a of Array.from(e.attributes)) if (a.localName === "uid" || /^xr\d*:uid$/.test(a.name)) e.removeAttributeNode(a);
		}
	};
	const size = (rects: Rect[]) => rects.reduce((n, r) => n + (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1), 0);
	for (const kind of what === "formats" ? ["conditionalFormatting"] as const : ["conditionalFormatting", "dataValidation"] as const) {
		// A pivot table's own rules go by its fields.
		const own = all(to, kind).filter((el) => el.getAttribute("pivot") !== "1").map((el) => ({ el, cells: rectsOf(sqrefOf(el)) })).filter((x) => x.cells.length);
		const comes = across ? all(from, kind).filter((el) => el.getAttribute("pivot") !== "1").flatMap((el) => { const cells = rectsOf(sqrefOf(el)), l = landed(cells); return l.length ? [{ el, cells, landed: l }] : []; }) : [];
		for (const { el, cells } of own) {
			const stay = without(cells, targets), l = across ? [] : landed(cells);
			let now = joined([...stay, ...l]);
			if (stay.length && l.length && breaks(el, cells, now)) {
				// Two of them: the cells it was on keep theirs, whatever the copy's comes to.
				const twin = el.cloneNode(true) as Element;
				rewrite(twin, cells, l);
				setCells(twin, l);
				alone(twin);
				ranked(to, [twin]);
				el.parentNode!.insertBefore(twin, el.nextSibling);
				now = stay;
			}
			if (!now.length) {
				dropRule(el);
				changed = true;
			} else if (size(now) !== size(cells) || without(now, cells).length) {
				rewrite(el, cells, now);
				setCells(el, now);
			}
		}
		const twins = comes.map(({ el, cells, landed: l }) => {
			const twin = to.importNode(el, true);
			rewrite(twin, cells, l);
			setCells(twin, l);
			alone(twin);
			return twin;
		});
		ranked(to, twins);
		for (const twin of twins) addRule(to, twin, kind, twin.namespaceURI === NS_X14);
		for (const list of all(to, "dataValidations")) if (list.getAttribute("count") !== null) list.setAttribute("count", String(kids(list, "dataValidation").length));
	}

	if (what !== "formats") {
		const placeOf = (h: Element) => rectsOf(h.getAttribute("ref") ?? "")[0];
		const come = all(from, "hyperlink").flatMap((h) => {
			const r = placeOf(h);
			return r ? [...byFrom.values()].flatMap((g) => { const hit = common(r, g.from); return hit ? g.parts.map((p) => ({ h, at: landing(p, hit) })) : []; }) : [];
		});
		const go = all(to, "hyperlink").filter((h) => { const r = placeOf(h); return !!r && targets.some((t) => common(r, t)); });
		// One over several cells stays on those nothing went in.
		const left = go.flatMap((h) => without([placeOf(h)!], targets).map((r) => { const link = h.cloneNode(true) as Element; link.setAttribute("ref", rectText(r)); return link; }));
		if (come.length || go.length) {
			changed = true;
			const relsName = relsPath(toPath), blank = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`;
			const rels = parseXml((await pkg.read(relsName)) ?? blank);
			const theirs = across ? parseXml((await pkg.read(relsPath(fromPath))) ?? blank) : rels;
			const relIds = new Map<string, string>();
			const added = come.map(({ h, at }) => {
				const link = to.importNode(h, true), id = relId(h);
				link.setAttribute("ref", rectText(at));
				if (id && across) {
					let now = relIds.get(id);
					const rel = all(theirs, "Relationship").find((r) => r.getAttribute("Id") === id);
					if (!now && rel) {
						now = addRel(rels, rel.getAttribute("Type") ?? `${NS_REL}/hyperlink`, rel.getAttribute("Target") ?? "");
						const mode = rel.getAttribute("TargetMode");
						if (mode) all(rels, "Relationship").find((r) => r.getAttribute("Id") === now)!.setAttribute("TargetMode", mode);
						relIds.set(id, now);
					}
					const attr = Array.from(link.attributes).find((a) => a.localName === "id" || a.name === "r:id");
					if (attr && now) attr.value = now;
				}
				return link;
			});
			let list = kids(to.documentElement, "hyperlinks")[0];
			for (const h of go) h.parentNode!.removeChild(h);
			if (!list?.parentNode && added.length + left.length) {
				list = newElement(to, "hyperlinks");
				insertInOrder(to.documentElement, list, SHEET_ORDER);
			}
			for (const link of [...left, ...added]) list!.appendChild(link);
			if (list && !kids(list, "hyperlink").length) list.parentNode!.removeChild(list);
			// A web address no link has any more goes too.
			const used = new Set(all(to, "hyperlink").map(relId));
			for (const id of new Set(go.map(relId))) if (id && !used.has(id)) for (const r of all(rels, "Relationship")) if (r.getAttribute("Id") === id && r.getAttribute("TargetMode") === "External") r.parentNode!.removeChild(r);
			pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
		}
	}
	let out = data;
	if (changed) {
		pkg.zip.file(toPath, serialize(to));
		out = await save(pkg.zip);
	}
	return what === "all" ? copyNotes(out, copy, targets, parseXml, serialize) : out;
}

/**
 * Array formulas of the old kind (Ctrl+Shift+Enter) over part of what one filled, as Excel pastes part of such a block:
 * `formula`, written for `at`'s top-left cell, fills `at`.
 */
export async function putBlocks(data: Uint8Array, sheet: string, blocks: { at: Rect; formula: string }[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const top = (r: Rect) => `${indexToCol(r.c1)}${r.r1}`;
	const pkg = await openPackage(await applyEdits(data, blocks.map((b) => ({ sheet, ref: top(b.at), value: 0, formula: b.formula, legacy: true })), parseXml, serialize), parseXml);
	const path = await pkg.sheetPath(sheet), doc = parseXml((await pkg.read(path))!), by = new Map(blocks.map((b) => [top(b.at), b.at]));
	for (const c of all(doc, "c")) {
		const at = by.get(c.getAttribute("r") ?? ""), f = at && kids(c, "f")[0];
		if (!f) continue;
		f.setAttribute("t", "array");
		f.setAttribute("ref", rectText(at));
	}
	pkg.zip.file(path, serialize(doc));
	return save(pkg.zip);
}

/** Copies the notes on the cells, and takes away those on the cells they land on. Threads stay where they are. */
async function copyNotes(data: Uint8Array, copy: CopyExtras, targets: Rect[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const wb = await readWorkbook(data, parseXml), sheet = (name: string) => wb.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
	const from = sheet(copy.sheet)?.comments, to = sheet(copy.toSheet)?.comments;
	const cell = (ref: string) => { const p = parseA1(ref); return p && { r1: p.row, c1: p.col, r2: p.row, c2: p.col }; };
	const written = from?.size ? await notesOn(data, copy.sheet, parseXml) : null;
	const notes = new Map<string, { ref: string; text: string | null; like?: NoteLike }>();
	for (const [ref, c] of to ?? []) { const r = cell(ref); if (r && !c.thread && targets.some((t) => common(r, t))) notes.set(ref, { ref, text: null }); }
	for (const [ref, c] of from ?? []) {
		const r = c.thread ? null : cell(ref), like = written?.get(ref.toUpperCase());
		if (r) for (const p of copy.parts) if (common(r, p.from)) {
			const at = landing(p, r), dest = `${indexToCol(at.c1)}${at.r1}`;
			if (!to?.get(dest)?.thread) notes.set(dest, { ref: dest, text: c.text, ...(like ? { like } : {}) });
		}
	}
	return notes.size ? setComments(data, copy.toSheet, [...notes.values()], parseXml, serialize) : data;
}
