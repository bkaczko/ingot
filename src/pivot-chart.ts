// Pivot charts follow their pivot table: after a refresh, a slicer's pick or a change of fields, a chart whose
// c:pivotSource names the pivot table gets a series for each of its columns now and a label for each of its rows, as
// Excel redraws it. Only a chart that is just what its pivot table gave before is changed; any other is left alone.
import JSZip from "jszip";
import type { ParseXml, Sheet, Workbook } from "./xlsx";
import { colToIndex, indexToCol, readWorkbook, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { quoteSheet } from "./chart-edit";
import { NO_ITEM, carried } from "./pivot-layout";
import { narrowed, rectOf } from "./pivot-relay";

type El = Element;
const elements = (el: El | null | undefined): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1) : []);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const all = (el: El | Document, name: string): El[] => Array.from(el.getElementsByTagNameNS("*", name));
const num = (v: string | null | undefined, d = 0) => (v === null || v === undefined || v === "" ? d : Number(v));
const off = (v: string | null | undefined) => v === "0" || v === "false";
const drop = (el: El | undefined) => { el?.parentNode?.removeChild(el); };

const VALUES = -2;
/** A row or column a chart shows: its label at each level, and the item (or value) each level names. */
interface Line { at: number; labels: string[]; refs: [number, number][] }
/** What a pivot table gives a chart: its columns as series, its rows as labels, without its totals. */
interface Shown {
	top: number; heads: number; bottom: number; left: number; labelCols: number;
	series: Line[]; cats: Line[]; depth: number;
	values: (number | null)[][];
	formats: string[];
}

/** An axis's lines, each with its item at every level (the values' own level too). */
function linesOf(root: El, list: string, fields: number[]): { path: number[]; data: boolean }[] {
	const prev: number[] = [];
	return kids(kid(root, list), "i").map((i, n) => {
		const t = i.getAttribute("t") ?? "data";
		const now = [...carried(prev, num(i.getAttribute("r"))), ...kids(i, "x").map((x) => num(x.getAttribute("v")))];
		if (t === "grand" || t === "blank") return { path: [], data: false };
		prev.splice(0, prev.length, ...now);
		return { path: fields.length === 1 && fields[0] === VALUES && !now.length ? [n] : now, data: t === "data" };
	});
}

/** What a pivot table gives its chart, from its definition and its cells, or null when that can't be told. */
function shownBy(root: El, sheet: Sheet, wb: Workbook): Shown | null {
	const loc = kid(root, "location"), m = /^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i.exec(loc?.getAttribute("ref") ?? "");
	if (!loc || !m) return null;
	const top = Number(m[2]), left = colToIndex(m[1]!), bottom = Number(m[4]), right = colToIndex(m[3]!);
	const heads = num(loc.getAttribute("firstDataRow")), labelCols = num(loc.getAttribute("firstDataCol")), headRow = top + num(loc.getAttribute("firstHeaderRow"));
	const cell = (r: number, c: number) => sheet.cells.get(`${indexToCol(c)}${r}`);
	const fieldsOf = (name: string) => kids(kid(root, name), "field").map((f) => num(f.getAttribute("x")));
	const rowFields = fieldsOf("rowFields"), colFields = fieldsOf("colFields");
	const pf = kids(kid(root, "pivotFields"), "pivotField");
	// Fields in compact form share a column with the one inside them.
	const colOf: number[] = [];
	let next = left;
	for (const f of rowFields) {
		colOf.push(next);
		if (off(f === VALUES ? root.getAttribute("compact") : pf[f]?.getAttribute("compact")) || off(f === VALUES ? root.getAttribute("outline") : pf[f]?.getAttribute("outline"))) next++;
	}
	const axis = (list: string, fields: number[], labelAt: (line: number, level: number) => string | undefined): Line[] | null => {
		const lines = linesOf(root, list, fields), first = new Map<string, number>();
		lines.forEach((l, n) => l.path.forEach((_, k) => { const key = l.path.slice(0, k + 1).join(","); if (!first.has(key)) first.set(key, n); }));
		const out: Line[] = [];
		for (const [n, l] of lines.entries()) {
			// An outer item's own line in outline or compact form isn't a point of its own.
			const within = lines[n + 1];
			if (!l.data || (within && within.path.length > l.path.length && l.path.every((x, k) => within.path[k] === x))) continue;
			// (A collapsed column has none of the fields inside it, only which value it is.)
			const its = l.path.flatMap((x, k) => (x === NO_ITEM ? [] : [k]));
			const labels = its.map((k) => labelAt(first.get(l.path.slice(0, k + 1).join(","))!, k));
			if (labels.some((x) => !x) || (fields.length && !l.path.length)) return null;
			out.push({ at: n, labels: labels as string[], refs: its.map((k): [number, number] => [fields[k]!, l.path[k]!]) });
		}
		return out;
	};
	const cats = axis("rowItems", rowFields, (n, k) => cell(top + heads + n, colOf[k]!)?.text);
	const series = axis("colItems", colFields, (n, k) => cell(headRow + k, left + labelCols + n)?.text);
	// With no row field and several values there are no labels beside the cells.
	if (!cats || !series || labelCols < 1) return null;
	if (!cats.length && !rowFields.length) cats.push({ at: 0, labels: [], refs: [] });
	if (!series.length && !colFields.length) series.push({ at: 0, labels: [], refs: [] });
	const depths = new Set(cats.map((c) => c.labels.length));
	if (!cats.length || !series.length || series.length > 255 || depths.size !== 1) return null;
	if (series.some((s) => left + labelCols + s.at > right) || cats.some((c) => top + heads + c.at > bottom)) return null;
	const value = (s: Line, c: Line) => { const v = cell(top + heads + c.at, left + labelCols + s.at)?.value; return typeof v === "number" ? v : null; };
	return {
		top, heads, bottom, left, labelCols, series, cats, depth: [...depths][0]!,
		values: series.map((s) => cats.map((c) => value(s, c))),
		formats: series.map((s) => wb.styles?.[cell(top + heads + cats[0]!.at, left + labelCols + s.at)?.style ?? 0]?.fmt ?? "General"),
	};
}

const span = (c1: number, r1: number, c2: number, r2: number) => { const a = `$${indexToCol(c1)}$${r1}`, b = `$${indexToCol(c2)}$${r2}`; return a === b ? a : `${a}:${b}`; };
/** The cells a series names, as Excel writes them: its headings, all the rows' labels and its whole column. */
const refsOf = (s: Shown, k: number) => {
	const c = s.left + s.labelCols + s.series[k]!.at;
	return { tx: span(c, s.top, c, s.top + s.heads - 1), cat: span(s.left, s.top + s.heads, s.left + s.labelCols - 1, s.bottom), val: span(c, s.top + s.heads, c, s.bottom) };
};
const keyOf = (l: Line) => l.labels.join("\u0001").toLowerCase();

const refIn = (ser: El, part: string) => { const f = all(kid(ser, part) ?? ser, "f")[0]; return kid(ser, part) ? f?.textContent ?? null : null; };
const cellsIn = (ref: string | null) => ref?.slice(ref.lastIndexOf("!") + 1).toUpperCase() ?? null;
const sheetIn = (ref: string | null) => (ref && ref.includes("!") ? ref.slice(0, ref.lastIndexOf("!")).replace(/^'|'$/g, "").replace(/''/g, "'") : null);
const seriesIn = (doc: Document) => all(doc, "ser").sort((a, b) => num(kid(a, "order")?.getAttribute("val")) - num(kid(b, "order")?.getAttribute("val")));

/** Whether a chart's series are just the ones its pivot table gives. */
function matches(doc: Document, s: Shown): boolean {
	const sers = seriesIn(doc);
	if (sers.length !== s.series.length) return false;
	return sers.every((ser, k) => {
		const want = refsOf(s, k), cat = kid(ser, "cat");
		if (kid(ser, "xVal") || kid(ser, "yVal") || !kid(ser, "tx") || cellsIn(refIn(ser, "tx")) !== want.tx || cellsIn(refIn(ser, "val")) !== want.val) return false;
		// Nothing else in it may read cells (labels from cells, error bars of its own).
		if (all(ser, "f").some((f) => !["tx", "cat", "val"].includes((f.parentNode?.parentNode as El | null)?.localName ?? ""))) return false;
		if (!s.depth) return !cat;
		return !!cat && !!kid(cat, s.depth > 1 ? "multiLvlStrRef" : "strRef") && cellsIn(refIn(ser, "cat")) === want.cat;
	});
}

/** What a chart showed of a pivot table that its filters have left nothing since: its series and points by the names in it.
 *  Null when they aren't in cells the table would have them in. */
function drawnBefore(doc: Document, now: Shown): Shown | null {
	const texts = (el: El | undefined) => { const out: string[] = []; for (const pt of all(el ?? doc.createElement("none"), "pt")) out[num(pt.getAttribute("idx"))] = all(pt, "v")[0]?.textContent ?? ""; return out; };
	const sers = seriesIn(doc), cells = (s: El, part: string) => rectOf((cellsIn(refIn(s, part)) ?? "").replace(/\$/g, ""));
	const at = sers.map((s) => ({ tx: cells(s, "tx"), cat: cells(s, "cat"), val: cells(s, "val") }));
	const one = at[0];
	if (!one?.tx || !one.val || one.tx.r1 !== now.top || (now.depth > 0) !== !!one.cat) return null;
	const heads = one.tx.r2 - one.tx.r1 + 1, labelCols = one.cat ? one.cat.c2 - one.cat.c1 + 1 : now.labelCols;
	const line = (label: string[], of: Line[], n: number): Line => { const same = of.find((l) => l.labels.join(" - ") === label.join(" - ")); return { at: n, labels: same?.labels ?? label, refs: same?.refs ?? (of[0]?.refs ?? []).map(([f]): [number, number] => [f, -1]) }; };
	const cat = kid(sers[0], "cat"), levels = kids(kid(kid(cat, "multiLvlStrRef"), "multiLvlStrCache"), "lvl").reverse().map((l) => texts(l));
	const count = one.val.r2 - one.val.r1 + 1, first = texts(kid(cat, "strRef"));
	const cats = Array.from({ length: count }, (_, i): string[] => {
		if (!levels.length) return first[i] === undefined ? [] : [first[i]];
		return levels.map((l) => { let k = i; while (k > 0 && l[k] === undefined) k--; return l[k] ?? ""; });
	}).flatMap((l, i) => (l.length || !now.depth ? [line(l, now.cats, i)] : []));
	const named = sers.map((s) => texts(kid(s, "tx"))[0]);
	if (named.some((x) => x === undefined)) return null;
	const was: Shown = {
		...now, heads, bottom: one.val.r2, labelCols, cats,
		series: named.map((x, k) => (sers.length === 1 && now.series.length === 1 && !now.series[0]!.labels.length ? { ...now.series[0]! } : line([x!], now.series, 0))).map((l, k) => ({ ...l, at: (at[k]!.val?.c1 ?? 0) - now.left - labelCols })),
		values: [], formats: [],
	};
	return was.series.every((s) => s.at >= 0) && matches(doc, was) ? was : null;
}

/** The accent colours in a look, and the look with them changed for another. */
const accentsIn = (el: El) => all(el, "schemeClr").filter((c) => /^accent\d$/.test(c.getAttribute("val") ?? ""));
function paint(el: El, accent: number): void {
	for (const c of accentsIn(el)) c.setAttribute("val", `accent${accent}`);
}
const SER_START = ["idx", "order", "tx"];
const AFTER_LOOK = ["marker", "invertIfNegative", "pictureOptions", "explosion", "dPt", "dLbls", "trendline", "errBars", "cat", "val", "smooth", "shape", "bubble3D", "extLst"];
const putBefore = (parent: El, el: El, names: string[]) => { parent.insertBefore(el, elements(parent).find((x) => names.includes(x.localName)) ?? null); };

/** The chart's series made again from what its pivot table shows now. False when that would lose something. */
function redraw(doc: Document, root: El, was: Shown, now: Shown): boolean {
	const ns = doc.documentElement.namespaceURI, strict = /purl\.oclc\.org/.test(ns ?? ""), prefix = doc.documentElement.prefix ? `${doc.documentElement.prefix}:` : "";
	const make = (name: string, attrs: Record<string, string> = {}, ...children: (El | string)[]): El => {
		const el = doc.createElementNS(ns, prefix + name);
		for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
		for (const c of children) el.appendChild(typeof c === "string" ? doc.createTextNode(c) : c);
		return el;
	};
	const points = (texts: (string | number | null)[]) => texts.flatMap((v, i) => (v === null || v === "" ? [] : [make("pt", { idx: String(i) }, make("v", {}, String(v)))]));
	const old = seriesIn(doc), groups = new Set(old.map((s) => s.parentNode as El));
	const oldKeys = was.series.map(keyOf), sameFields = was.series.some((s) => s.refs.length === now.series[0]!.refs.length && s.refs.every(([f], k) => f === now.series[0]!.refs[k]![0]));
	// Each series keeps the look of the one for the same items; when its fields changed, of the one in its place.
	const from = now.series.map((s, k) => { const at = oldKeys.indexOf(keyOf(s)); return at >= 0 ? at : !sameFields && k < old.length ? k : -1; });
	if (new Set(from.filter((x) => x >= 0)).size !== from.filter((x) => x >= 0).length) return false;
	const catsSame = was.cats.length === now.cats.length && was.cats.every((c, i) => keyOf(c) === keyOf(now.cats[i]!));
	const seriesSame = from.length === old.length && from.every((x, i) => x === i);
	// Entries taken out of the legend are told by their place in it.
	if (all(doc, "legendEntry").length && (!seriesSame || !catsSame)) return false;

	// Looks Excel keeps for items by name, for those that come back.
	const chartId = kid(kid(doc.documentElement, "pivotSource"), "fmtId")?.getAttribute("val") ?? "0";
	const kept = new Map(all(doc, "pivotFmt").map((f) => [kid(f, "idx")?.getAttribute("val") ?? "", f]));
	const formats = kids(kid(root, "chartFormats"), "chartFormat").filter((f) => (f.getAttribute("chart") ?? "0") === chartId);
	const keptFor = (refs: [number, number][], series: boolean): El | undefined => {
		const want = new Map(refs.map(([f, x]) => [f === VALUES ? "4294967294" : String(f), String(x)]));
		if (!want.has("4294967294")) want.set("4294967294", "0");
		const hit = formats.find((f) => {
			if (/^(1|true)$/.test(f.getAttribute("series") ?? "") !== series) return false;
			const has = all(f, "reference");
			return has.length === want.size && has.every((r) => { const xs = kids(r, "x"); return xs.length === 1 && (xs[0]!.getAttribute("v") ?? "0") === want.get(r.getAttribute("field") ?? ""); });
		});
		return hit && kept.get(hit.getAttribute("format") ?? "");
	};

	const used = new Set(from.flatMap((x) => { const look = x >= 0 ? kid(old[x], "spPr") : undefined; return look ? accentsIn(look).map((c) => c.getAttribute("val")) : []; }));
	const freeAccent = (k: number) => { for (let i = 0; i < 6; i++) { const a = ((k + i) % 6) + 1; if (!used.has(`accent${a}`)) { used.add(`accent${a}`); return a; } } return (k % 6) + 1; };
	const valueIn = (l: Line) => l.refs.find(([f]) => f === VALUES)?.[1];
	const parents: El[] = [];
	const sers = now.series.map((s, k): El => {
		if (from[k]! >= 0) {
			const ser = old[from[k]!]!;
			parents.push(ser.parentNode as El);
			// For other items than before, it takes the look kept for them, unless that's just a colour Excel picked.
			const its = oldKeys[from[k]!] === keyOf(s) ? undefined : keptFor(s.refs, true), look = kid(its, "spPr");
			if (look && !accentsIn(look).some((c) => c.getAttribute("val") === "accent1")) {
				drop(kid(ser, "spPr"));
				putBefore(ser, look.cloneNode(true) as El, AFTER_LOOK);
				if (kid(its, "marker") && kid(ser, "marker")) ser.replaceChild(kid(its, "marker")!.cloneNode(true), kid(ser, "marker")!);
			}
			return ser;
		}
		// A new one is like the last for the same value, in a colour of its own.
		const like = old[Math.max(0, was.series.map(valueIn).lastIndexOf(valueIn(s)))]!, ser = like.cloneNode(true) as El;
		parents.push(like.parentNode as El);
		for (const name of ["dPt", "extLst"]) for (const x of kids(ser, name)) drop(x);
		for (const x of kids(kid(ser, "dLbls"), "dLbl")) drop(x);
		const accent = freeAccent(k), keptLook = keptFor(s.refs, true), look = kid(keptLook, "spPr"), marker = kid(keptLook, "marker");
		if (look) {
			drop(kid(ser, "spPr"));
			const own = look.cloneNode(true) as El;
			// Excel notes a colour it picks itself as the first accent.
			if (accentsIn(own).every((c) => c.getAttribute("val") === "accent1")) paint(own, accent);
			putBefore(ser, own, AFTER_LOOK);
			if (marker && kid(ser, "marker")) {
				const mark = marker.cloneNode(true) as El;
				if (accentsIn(mark).every((c) => c.getAttribute("val") === "accent1")) paint(mark, accent);
				ser.replaceChild(mark, kid(ser, "marker")!);
			}
			return ser;
		}
		for (const part of [kid(ser, "spPr"), kid(kid(ser, "marker"), "spPr"), ...kids(ser, "trendline").map((t) => kid(t, "spPr"))]) {
			if (!part) continue;
			if (accentsIn(part).length) paint(part, accent);
			else if (all(part, "srgbClr").length) drop(part);
		}
		return ser;
	});
	// A kind of a combined chart with nothing left to draw.
	if ([...groups].some((g) => !parents.includes(g))) return false;

	// Points with a look or a label of their own follow their row.
	const place = new Map(now.cats.map((c, i) => [keyOf(c), i]));
	const colour = (el: El) => { const fill = kid(kid(el, "spPr"), "solidFill"); return kid(fill, "schemeClr")?.getAttribute("val") ?? null; };
	const plain = (el: El) => elements(kid(kid(kid(el, "spPr"), "solidFill"), "schemeClr"));
	const fitPoints = (ser: El, k: number) => {
		const own = kids(ser, "dPt"), at = (el: El) => num(kid(el, "idx")?.getAttribute("val"));
		const setAt = (el: El, i: number) => kid(el, "idx")!.setAttribute("val", String(i));
		const auto = own.length > 0 && own.every((p) => colour(p) === `accent${(at(p) % 6) + 1}`) && was.cats.every((_, i) => own.some((p) => at(p) === i) || i >= own.length);
		if (auto) {
			// Each in the next colour of the theme, in whatever order they are now.
			for (const p of own) if (at(p) >= now.cats.length) drop(p);
			const last = own.length >= was.cats.length ? now.cats.length : 0;
			for (let i = own.length; i < last; i++) {
				const p = own[i % Math.min(6, own.length)]!.cloneNode(true) as El;
				drop(kid(p, "extLst"));
				setAt(p, i);
				const c = kid(kid(kid(p, "spPr"), "solidFill"), "schemeClr")!;
				for (const x of plain(p)) drop(x);
				c.setAttribute("val", `accent${(i % 6) + 1}`);
				const shade = [[], [["lumMod", "60000"]], [["lumMod", "80000"], ["lumOff", "20000"]]][Math.floor(i / 6) % 3]!;
				for (const [name, v] of shade) { const x = doc.createElementNS(c.namespaceURI, `${c.prefix ? `${c.prefix}:` : ""}${name!}`); x.setAttribute("val", strict ? `${Number(v) / 1000}%` : v!); c.appendChild(x); }
				putBefore(ser, p, ["dLbls", "trendline", "errBars", "cat", "val", "smooth", "shape", "extLst"]);
			}
		}
		const follow = [...(auto ? [] : own), ...kids(kid(ser, "dLbls"), "dLbl")];
		const moved = follow.map((p) => ({ p, i: was.cats[at(p)] ? place.get(keyOf(was.cats[at(p)]!)) : undefined, parent: p.parentNode as El, before: p.nextSibling }));
		for (const { p, i } of moved) if (i === undefined) drop(p); else setAt(p, i);
		for (const name of ["dPt", "dLbl"]) {
			const mine = moved.filter((x) => x.p.localName === name && x.i !== undefined).sort((a, b) => a.i! - b.i!);
			if (!mine.length) continue;
			const parent = mine[0]!.parent;
			for (const x of mine) drop(x.p);
			for (const x of mine) putBefore(parent, x.p, name === "dPt" ? ["dLbls", "trendline", "errBars", "cat", "val", "smooth", "shape", "extLst"] : elements(parent).map((e) => e.localName).filter((e) => e !== "dLbl"));
		}
		if (auto) return;
		const had = new Set(was.cats.map(keyOf));
		now.cats.forEach((c, i) => {
			if (had.has(keyOf(c)) && from[k]! >= 0) return;
			const look = kid(keptFor([...c.refs, ...now.series[k]!.refs], false), "spPr");
			if (!look || accentsIn(look).some((x) => x.getAttribute("val") === "accent1") || (!all(look, "srgbClr").length && !accentsIn(look).length)) return;
			const p = make("dPt", {}, make("idx", { val: String(i) }), make("bubble3D", { val: "0" }), look.cloneNode(true) as El);
			ser.insertBefore(p, kids(ser, "dPt").find((x) => at(x) > i) ?? elements(ser).find((x) => ["dLbls", "trendline", "errBars", "cat", "val", "smooth", "shape", "extLst"].includes(x.localName)) ?? null);
		});
	};

	const refSheet = refIn(old[0]!, "val")!, sheet = refSheet.includes("!") ? refSheet.slice(0, refSheet.lastIndexOf("!") + 1) : "";
	const setRef = (ser: El, name: "tx" | "cat" | "val", ref: El) => {
		const had = kid(ser, name), el = make(name, {}, ref);
		if (had) ser.replaceChild(el, had);
		else putBefore(ser, el, name === "tx" ? elements(ser).map((e) => e.localName).filter((x) => !SER_START.includes(x)) : name === "cat" ? ["val", "smooth", "shape", "bubble3D", "extLst"] : ["smooth", "shape", "extLst"]);
	};
	sers.forEach((ser, k) => {
		const refs = refsOf(now, k), line = now.series[k]!, same = from[k]! >= 0 && oldKeys[from[k]!] === keyOf(line);
		fitPoints(ser, k);
		const said = all(kid(ser, "tx")!, "v")[0]?.textContent;
		const name = same && said ? said : line.labels.length ? line.labels.join(" - ") : "Total";
		setRef(ser, "tx", make("strRef", {}, make("f", {}, sheet + refs.tx), make("strCache", {}, make("ptCount", { val: "1" }), ...points([name]))));
		const count = make("ptCount", { val: String(now.cats.length) });
		if (!now.depth) drop(kid(ser, "cat"));
		else if (now.depth === 1) setRef(ser, "cat", make("strRef", {}, make("f", {}, sheet + refs.cat), make("strCache", {}, count.cloneNode(true) as El, ...points(now.cats.map((c) => c.labels[0]!)))));
		else {
			// The innermost level first; an outer item only where it begins.
			const levels = Array.from({ length: now.depth }, (_, i) => now.depth - 1 - i).map((L) => now.cats.map((c, i) => {
				const before = now.cats[i - 1];
				return L < now.depth - 1 && before && c.refs.slice(0, L + 1).every(([, x], j) => before.refs[j]![1] === x) ? null : c.labels[L]!;
			}));
			setRef(ser, "cat", make("multiLvlStrRef", {}, make("f", {}, sheet + refs.cat), make("multiLvlStrCache", {}, count.cloneNode(true) as El, ...levels.map((l) => make("lvl", {}, ...points(l))))));
		}
		const code = same ? all(kid(ser, "val")!, "formatCode")[0]?.textContent : null;
		setRef(ser, "val", make("numRef", {}, make("f", {}, sheet + refs.val), make("numCache", {}, make("formatCode", {}, code ?? now.formats[k]!), count, ...points(now.values[k]!))));
		kid(ser, "idx")?.setAttribute("val", String(k));
		kid(ser, "order")?.setAttribute("val", String(k));
	});
	// Back in their places, in order.
	const spots = new Map([...groups].map((g) => { const mine = kids(g, "ser"); return [g, mine.at(-1)!.nextSibling]; }));
	for (const s of old) drop(s);
	sers.forEach((ser, k) => parents[k]!.insertBefore(ser, spots.get(parents[k]!) ?? null));
	return true;
}

/** A workbook's pivot tables, each with its definition and sheet. */
async function pivotsOf(zip: JSZip, wb: Workbook, parseXml: ParseXml): Promise<{ name: string; sheet: Sheet; root: El }[]> {
	const read = async (path: string) => {
		const f = Object.keys(zip.files).find((n) => n.toLowerCase() === path.toLowerCase());
		return f ? parseXml((await zip.file(f)!.async("string")).replace(/^\uFEFF/, "")) : null;
	};
	const relsOf = async (part: string) => all((await read(relsPath(part))) ?? parseXml("<Relationships/>"), "Relationship")
		.map((r) => ({ id: r.getAttribute("Id") ?? "", type: r.getAttribute("Type") ?? "", target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")) }));
	const book = await read("xl/workbook.xml"), rels = book ? await relsOf("xl/workbook.xml") : [];
	const out: { name: string; sheet: Sheet; root: El }[] = [];
	for (const s of book ? all(book, "sheet") : []) {
		const rid = Array.from(s.attributes).find((a) => a.localName === "id" && a.name.includes(":"))?.value;
		const part = rels.find((r) => r.id === rid)?.target, sheet = wb.sheets.find((x) => x.name === s.getAttribute("name"));
		if (!part || !sheet) continue;
		for (const r of (await relsOf(part)).filter((x) => x.type.endsWith("/pivotTable"))) {
			const root = (await read(r.target))?.documentElement;
			if (root) out.push({ name: unescapeText(root.getAttribute("name") ?? ""), sheet, root });
		}
	}
	return out;
}

/**
 * The workbook `after` with the charts of the pivot tables that changed since `before` drawn from them again, and the
 * names of the pivot tables whose chart had to be left as it was.
 */
export async function followPivots(before: Uint8Array, after: Uint8Array, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; left: string[] }> {
	const left: string[] = [];
	if (before === after) return { bytes: after, left };
	const zip = await JSZip.loadAsync(after);
	const charts: { path: string; xml: string }[] = [];
	for (const path of Object.keys(zip.files).filter((n) => /(^|\/)charts\/chart[^/]*\.xml$/i.test(n))) {
		const xml = (await zip.file(path)!.async("string")).replace(/^\uFEFF/, "");
		if (/<(?:\w+:)?pivotSource[\s>]/.test(xml)) charts.push({ path, xml });
	}
	if (!charts.length) return { bytes: after, left };
	const zip0 = await JSZip.loadAsync(before), wb0 = await readWorkbook(before, parseXml), wb1 = await readWorkbook(after, parseXml);
	const pivots0 = await pivotsOf(zip0, wb0, parseXml), pivots1 = await pivotsOf(zip, wb1, parseXml);
	let changed = false;
	for (const { path, xml } of charts) {
		const own = await zip0.file(path)?.async("string"), doc = parseXml(xml);
		if (!own) continue;
		const doc0 = parseXml(own.replace(/^\uFEFF/, "")), source = unescapeText(kid(kid(doc.documentElement, "pivotSource"), "name")?.textContent ?? "");
		const on = sheetIn(seriesIn(doc0).map((s) => refIn(s, "val")).find((f) => f) ?? null);
		// "[Book.xlsx]Sheet!PivotTable1": the sheet's name is in quotes when it needs them, or not.
		const mine = (p: { name: string; sheet: Sheet }) => source.toLowerCase().endsWith(`!${p.name}`.toLowerCase()) && (on !== null ? p.sheet.name.toLowerCase() === on.toLowerCase() : [`]${p.sheet.name}!`, `]${p.sheet.name}'!`, `]${quoteSheet(p.sheet.name)}!`].some((x) => source.toLowerCase().includes(x.toLowerCase())));
		const p0 = pivots0.find(mine), p1 = pivots1.find(mine);
		if (!p0 || !p1) continue;
		const now = shownBy(p1.root, p1.sheet, wb1);
		// Filled again after its filters left it nothing: the chart still has what it showed before that.
		const was = shownBy(p0.root, p0.sheet, wb0) ?? (now && isEmptied(p0.root) ? drawnBefore(doc0, now) : null);
		if (was && now ? JSON.stringify(was) === JSON.stringify(now) : unchanged(p0, p1)) continue;
		if (!was || !now || !matches(doc0, was) || !matches(doc, was) || !redraw(doc, p1.root, was, now)) {
			if (!left.includes(p1.name)) left.push(p1.name);
			continue;
		}
		zip.file(path, serialize(doc));
		changed = true;
	}
	return { bytes: changed ? await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }) : after, left };
}

/** Whether a pivot table's filters leave it no rows, or no columns. */
const isEmptied = (root: El) => narrowed(root) && [["rowFields", "rowItems"], ["colFields", "colItems"]].some(([fields, items]) => kids(kid(root, fields!), "field").some((f) => num(f.getAttribute("x")) >= 0) && !kids(kid(root, items!), "i").some((i) => (i.getAttribute("t") ?? "data") === "data"));

/** Whether a pivot table Ingot can't read as a chart's shows just what it did. */
function unchanged(a: { sheet: Sheet; root: El }, b: { sheet: Sheet; root: El }): boolean {
	const ref = (r: El) => kid(r, "location")?.getAttribute("ref") ?? "", m = /^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/i.exec(ref(a.root));
	if (!m || ref(a.root) !== ref(b.root)) return false;
	for (let r = Number(m[2]); r <= Number(m[4]); r++) for (let c = colToIndex(m[1]!); c <= colToIndex(m[3]!); c++) {
		const at = `${indexToCol(c)}${r}`;
		if ((a.sheet.cells.get(at)?.value ?? null) !== (b.sheet.cells.get(at)?.value ?? null)) return false;
	}
	return true;
}
