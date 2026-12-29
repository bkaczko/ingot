// The formats a pivot table keeps with it (Excel's "Preserve cell formatting on update"): each covers an area of it,
// named by fields and items rather than by cells, so it follows them when the table is laid out again. What the areas
// cover isn't all written down, so Ingot goes by them only where they give just the formats Excel left in the cells.
import type { CellFormat, FormatChange, CellStyle, Side } from "./styles";
import type { Layout, PivotLine } from "./pivot-layout";

import type { Workbook } from "./xlsx";

type El = Element;
const elements = (el: El | null | undefined): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1) : []);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const on = (v: string | null) => v === "1" || v === "true";
const off = (v: string | null) => v === "0" || v === "false";
/** The field number an area has for the values. */
const VALUES = 4294967294;

export interface FormatArea {
	dxf: number;
	el: El;
	refs: { field: number; xs: number[]; total: boolean }[];
}

/** A pivot table as laid out. `valuesAt`: the values' place among the row fields, when they're listed along the rows. */
export interface PivotShape { layout: Layout; rowOrder: number[]; colOrder: number[]; compact: boolean; colCompact: boolean; valuesAt?: number; /** Its filters leave it no rows, or no columns. */ emptied?: boolean }
/** What a format sets on a cell. */
export type Look = Partial<CellStyle>;

/** What a dxf sets, or null when it sets something Ingot doesn't put on a cell here. */
export function dxfLook(dxf: El | undefined, read: Look | undefined): Look | null {
	if (!dxf || !read) return null;
	const look: Look = { ...read }, set = (k: keyof CellStyle, v: unknown) => { (look as Record<string, unknown>)[k] = v; };
	delete look.solidFill;
	for (const part of elements(dxf)) {
		if (part.localName === "alignment") {
			for (const a of Array.from(part.attributes)) {
				if (a.name === "horizontal" && /^(left|center|right)$/.test(a.value)) look.align = a.value as "left";
				else if (a.name === "horizontal" && a.value === "general") set("align", undefined);
				else if (a.name === "wrapText") set("wrap", on(a.value) || undefined);
				else if (a.name === "vertical" && /^(top|center|bottom)$/.test(a.value)) set("valign", a.value === "bottom" ? undefined : a.value);
				else if (a.name === "textRotation" && Number(a.value) <= 255) set("rotate", Number(a.value) === 0 ? undefined : Number(a.value) === 255 ? 255 : Number(a.value) <= 90 ? Number(a.value) : 90 - Number(a.value));
				else if (a.name === "indent") set("indent", Number(a.value) || undefined);
				else if (a.name !== "readingOrder" && !(["shrinkToFit", "justifyLastLine", "relativeIndent"].includes(a.name) && off(a.value))) return null;
			}
		} else if (part.localName === "font") {
			for (const e of elements(part)) {
				const v = e.getAttribute("val");
				if (e.localName === "b") set("bold", read.bold || undefined);
				else if (e.localName === "i") set("italic", read.italic || undefined);
				else if (e.localName === "u") { if (v !== null && !/^(single|none)$/.test(v)) return null; set("underline", read.underline); }
				else if (e.localName === "strike") set("strike", read.strike);
				else if (e.localName === "color") { if (!read.color && !on(e.getAttribute("auto"))) return null; set("color", read.color); }
				else if (e.localName === "sz" && Number(v) > 0) set("size", Number(v));
				else if (e.localName === "name" && v) set("font", v);
				else if (!["family", "scheme", "charset"].includes(e.localName) && !(["condense", "extend", "outline", "shadow"].includes(e.localName) && off(v))) return null;
			}
		} else if (part.localName === "fill") {
			if (!read.fill && kid(part, "patternFill")?.getAttribute("patternType") !== "none") return null;
			set("fill", read.fill);
		} else if (part.localName === "border") {
			if (!read.border && !read.inner) return null;
			if (read.inner || kid(part, "vertical") || kid(part, "horizontal")) look.inner = read.inner ?? {};
		} else if (part.localName === "protection") {
			if (on(part.getAttribute("hidden"))) return null;
			if (part.getAttribute("locked") !== null) set("unlocked", off(part.getAttribute("locked")) || undefined);
		} else if (part.localName !== "numFmt") return null;
	}
	return look;
}

/** What each area's format sets, or null when one sets something Ingot doesn't put on a cell here. */
export function looksFor(areas: FormatArea[], dxfs: El[], read: Workbook["dxfs"]): Look[] | null {
	const out = areas.map((a) => dxfLook(dxfs[a.dxf], read?.[a.dxf]));
	return out.every((l): l is Look => l !== null) ? out : null;
}

/** The fields and items an area names, or null when it names them in a way Ingot doesn't know. */
export function refsIn(el: El): FormatArea["refs"] | null {
	const refs: FormatArea["refs"] = [];
	for (const r of kids(kid(el, "references"), "reference")) {
		if (Array.from(r.attributes).some((a) => (/Subtotal$/.test(a.name) && a.name !== "defaultSubtotal" && on(a.value)) || (["byPosition", "relative"].includes(a.name) && on(a.value)))) return null;
		refs.push({ field: Number(r.getAttribute("field")), xs: kids(r, "x").map((x) => Number(x.getAttribute("v") ?? 0)), total: on(r.getAttribute("defaultSubtotal")) });
	}
	return refs;
}

/** The formats a pivot table keeps for its charts' series and points, or null when one is of a kind Ingot doesn't know. */
export interface ChartFormat { el: El; area: Omit<FormatArea, "dxf"> }
export function chartFormats(root: El): ChartFormat[] | null {
	const out: ChartFormat[] = [];
	for (const f of kids(kid(root, "chartFormats"), "chartFormat")) {
		const el = kid(f, "pivotArea"), refs = el && refsIn(el);
		if (!el || !refs || (el.getAttribute("type") ?? "normal") !== "data") return null;
		out.push({ el: f, area: { el, refs } });
	}
	return out;
}

/** The part of its area a format is for: rows and columns counted from the area's first, 256 (IV) being the last. */
function offsetOf(el: El): { r1: number; c1: number; r2: number; c2: number } | null {
	const m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(el.getAttribute("offset") ?? "");
	if (!m) return null;
	const col = (s: string) => { const c = [...s].reduce((a, x) => a * 26 + x.charCodeAt(0) - 64, 0); return c >= 256 ? Infinity : c; }, row = (s: string) => (Number(s) >= 256 ? Infinity : Number(s));
	return { r1: row(m[2]!), c1: col(m[1]!), r2: row(m[4] ?? m[2]!), c2: col(m[3] ?? m[1]!) };
}

/** The formats kept with a pivot table, in the order they apply, or null when one is of a kind Ingot doesn't know. */
export function formatAreas(root: El): FormatArea[] | null {
	const out: FormatArea[] = [];
	for (const f of kids(kid(root, "formats"), "format")) {
		const el = kid(f, "pivotArea"), action = f.getAttribute("action") ?? "formatting";
		if (action === "blank") continue;
		if (!el || action !== "formatting" || f.getAttribute("dxfId") === null) return null;
		if (Array.from(el.attributes).some((a) => a.name === "cacheIndex" && !off(a.value))) return null;
		if (el.getAttribute("offset") !== null && !offsetOf(el)) return null;
		if (!["normal", "data", "all", "button", "origin", "topRight"].includes(el.getAttribute("type") ?? "normal")) return null;
		const refs = refsIn(el);
		if (!refs) return null;
		out.push({ dxf: Number(f.getAttribute("dxfId")), el, refs });
	}
	return out;
}

/** Whether an area covers the cell at (r, c), counted from the pivot table's top left (1, 1). */
function covers(a: FormatArea, s: PivotShape): (r: number, c: number) => boolean {
	const part = offsetOf(a.el), has = coversAll(a, s, !!part);
	if (!part) return has;
	const box = { r1: Infinity, c1: Infinity, r2: 0, c2: 0 };
	for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) if (has(r, c)) { box.r1 = Math.min(box.r1, r); box.c1 = Math.min(box.c1, c); box.r2 = Math.max(box.r2, r); box.c2 = Math.max(box.c2, c); }
	const at = (n: number, from: number, to: number) => (n === Infinity ? to : from + n - 1);
	const r1 = at(part.r1, box.r1, box.r2), r2 = at(part.r2, box.r1, box.r2), c1 = at(part.c1, box.c1, box.c2), c2 = at(part.c2, box.c1, box.c2);
	return (r, c) => r >= r1 && r <= r2 && c >= c1 && c <= c2 && has(r, c);
}
/** The cells of a rule's area, by their places ("r,c"): a row field it names has only its own
 *  lines, and a column field those inside it too, as in Excel. */
export function areaCells(a: Omit<FormatArea, "dxf">, s: PivotShape): string[] {
	const has = coversAll({ ...a, dxf: -1 }, s, false, true), out: string[] = [];
	for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) if (has(r, c)) out.push(`${r},${c}`);
	return out;
}
/** `whole`: a total's label with the empty cells beside it, which the parts of an area count too. */
function coversAll(a: FormatArea, s: PivotShape, whole = false, rule = false): (r: number, c: number) => boolean {
	const { layout: l } = s, get = (k: string) => a.el.getAttribute(k), type = get("type") ?? "normal", data0 = !on(get("labelOnly"));
	if (type === "all" && !a.refs.length && !on(get("labelOnly"))) return off(get("dataOnly")) ? () => true : (r, c) => r > l.heads && c > l.labelCols;
	// The corner over the row fields' headings, and what's right of the column fields' on the first row.
	if (type === "origin") return (r, c) => r < l.heads && c <= l.labelCols;
	if (type === "topRight") return (r, c) => r === 1 && l.heads > 1 && c > l.labelCols + (s.colCompact ? Math.min(1, s.colOrder.length) : s.colOrder.length);
	if (type === "button") {
		const at = Number(get("fieldPosition") ?? 0), row = get("axis") === "axisRow", col = get("axis") === "axisCol";
		return (r, c) => (row ? r === l.heads && c === (l.labelAt[at] ?? 1 + at) : col && r === 1 && c === l.labelCols + 1 + (s.colCompact ? 0 : at));
	}
	const levels = (order: number[]) => a.refs.filter((x) => x.field !== VALUES).flatMap((x) => { const L = order.indexOf(x.field); return L < 0 ? [] : [{ ...x, L }]; });
	const rows = levels(s.rowOrder), cols = levels(s.colOrder), values = a.refs.find((x) => x.field === VALUES);
	// A field it names that isn't along the rows or columns covers nothing.
	if (rows.length + cols.length + (values ? 1 : 0) < a.refs.length) return () => false;
	const sums = on(get("collapsedLevelsAreSubtotals")), group = get("field") !== null && data0;
	const along = (refs: typeof rows, grand: boolean, lines: PivotLine[], ownOnly = false) => {
		const deep = Math.max(-1, ...refs.map((x) => x.L)), total = refs.some((x) => x.total);
		const names = (line: PivotLine) => refs.every((x) => x.L < line.path.length && (!x.xs.length || x.xs.includes(line.path[x.L]!)));
		// Named by a field's own area, a total has the lines it adds up with it.
		const own = (line: PivotLine) => line.path.length === deep + 1 && (ownOnly && !total ? line.t === "data" || line.t === "default" : (line.t === "default") === total);
		const has = new Set(lines.filter((x) => own(x) && names(x)).map((x) => x.path.join(",")));
		return (line: PivotLine) => {
			if (line.t === "grand") return grand || !refs.length;
			if (grand) return false;
			if (!refs.length) return true;
			if (!names(line)) return false;
			return own(line) || (total && group && line.t === "data") || (!total && !ownOnly && (sums || !has.has(line.path.slice(0, deep + 1).join(","))));
		};
	};
	const onRow = along(rows, on(get("grandRow")), l.rows, rule), onCol = along(cols, on(get("grandCol")), l.cols);
	const spot = s.valuesAt ?? -1, colOf = (L: number) => { const x = L + (spot >= 0 && spot <= L ? 1 : 0); return l.labelAt[x] ?? x + 1; };
	const value = (line: PivotLine | undefined) => !values || !values.xs.length || (!!line && values.xs.includes(line.d));
	const labels = off(get("dataOnly")), data = data0;
	const rowDeep = Math.max(-1, ...rows.map((x) => x.L)), colDeep = Math.max(-1, ...cols.map((x) => x.L));
	return (r, c) => {
		const row = l.rows[r - l.heads - 1], col = l.cols[c - l.labelCols - 1];
		if (row && col) return data && onRow(row) && onCol(col) && value(row.v ? row : col);
		if (!labels) return false;
		// A row's label, one of its axis only.
		if (row) {
			if (cols.length || on(get("grandCol")) || (!rows.length && !on(get("grandRow")) && !data && !values) || !onRow(row)) return false;
			// The name of a value listed along the rows; a total's label has the columns after it too.
			if (values) return spot >= 0 && !!row.v && value(row) && (s.compact || (row.t === "data" ? row.at.length === spot + 1 && c === spot + 1 : row.t === "grand" || c >= colOf(rowDeep)));
			return s.compact || row.t === "grand" || rowDeep < 0 || (whole && row.t === "default" ? c >= colOf(rowDeep) : c === colOf(rowDeep));
		}
		if (col) {
			if (rows.length || on(get("grandRow"))) return false;
			if (cols.length || on(get("grandCol"))) return onCol(col) && value(col) && (values ? r === l.heads : col.t === "grand" ? r > 1 : whole && col.t === "default" ? r >= 2 + colDeep : r === 2 + colDeep);
			return values ? spot < 0 && r === l.heads && value(col) : data;
		}
		return data && !a.refs.length;
	};
}

const KEYS = ["fmt", "bold", "italic", "underline", "strike", "color", "fill", "align", "valign", "wrap", "rotate", "indent", "size", "font", "unlocked"] as const;

/** The format each cell gets from the areas, later ones over earlier. */
function looksOf(areas: FormatArea[], looks: Look[], s: PivotShape): Map<string, Partial<CellStyle>> {
	const out = new Map<string, Partial<CellStyle>>();
	areas.forEach((a, i) => {
		const has = covers(a, s);
		for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) if (has(r, c)) {
			const was = out.get(`${r},${c}`) ?? {}, { inner, ...look } = looks[i]!;
			let border = look.border;
			if (inner) {
				border = {};
				for (const [side, dr, dc] of [["top", -1, 0], ["bottom", 1, 0], ["left", 0, -1], ["right", 0, 1]] as [Side, number, number][]) {
					const beside = r + dr >= 1 && c + dc >= 1 && r + dr <= s.layout.height && c + dc <= s.layout.width && has(r + dr, c + dc);
					const line = beside ? (dc ? inner.vertical : inner.horizontal) : look.border?.[side];
					if (line) border[side] = line;
				}
			}
			out.set(`${r},${c}`, { ...was, ...look, ...(border ? { border: { ...was.border, ...border } } : {}) });
		}
	});
	return out;
}

/** Which areas cover each cell, by its place ("r,c"). */
export function coverage(areas: FormatArea[], s: PivotShape): Map<string, string> {
	const out = new Map<string, string>();
	areas.forEach((a, i) => {
		const has = covers(a, s);
		for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) if (has(r, c)) out.set(`${r},${c}`, `${out.get(`${r},${c}`) ?? ""}${i} `);
	});
	return out;
}

/** Whether the areas, as Ingot reads them, give just the formats the cells have. */
export function formatsFit(areas: FormatArea[], looks: Look[], s: PivotShape, styleAt: (r: number, c: number) => CellStyle | undefined): boolean {
	const marks = new Set(looks.flatMap((l) => [...(l.fill ? [`fill ${l.fill}`] : []), ...(l.color ? [`color ${l.color}`] : [])]));
	const want = looksOf(areas, looks, s);
	for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) {
		const look = want.get(`${r},${c}`), has = styleAt(r, c);
		for (const k of KEYS) {
			if (look && k in look) { if ((look[k] || undefined) !== ((k === "size" ? has?.size ?? has?.baseSize : k === "font" ? has?.font ?? has?.baseFont : has?.[k]) || undefined)) return false; }
			// A colour of theirs on a cell none of them covers: they cover more than Ingot thinks.
			else if ((k === "fill" || k === "color") && has?.[k] && marks.has(`${k} ${has[k]}`)) return false;
		}
		for (const [side, line] of Object.entries(look?.border ?? {})) if (has?.border?.[side as "top"]?.style !== line.style) return false;
	}
	return true;
}

/** The changes that give a pivot table's cells the formats kept with it. */
export function formatChanges(areas: FormatArea[], looks: Look[], s: PivotShape): Map<string, CellFormat> {
	const out = new Map<string, CellFormat>();
	for (const [at, l] of looksOf(areas, looks, s)) {
		const { border, fmt, bold, italic, underline, strike, color, fill, align, valign, wrap, rotate, indent, size, font, unlocked } = l;
		out.set(at, { change: { ...(fmt !== undefined ? { numFmt: fmt } : {}), ...("bold" in l ? { bold: !!bold } : {}), ...("italic" in l ? { italic: !!italic } : {}), ...("underline" in l ? { underline: !!underline } : {}), ...("strike" in l ? { strike: !!strike } : {}), ...("color" in l ? { color: color ?? null } : {}), ...("fill" in l ? { fill: fill ?? null } : {}), ...("align" in l ? { align: align ?? null } : {}), ...("valign" in l ? { valign: valign ?? null } : {}), ...("wrap" in l ? { wrap: !!wrap } : {}), ...("rotate" in l ? { rotate: rotate ?? null } : {}), ...("indent" in l ? { indent: indent ?? null } : {}), ...(size ? { size } : {}), ...(font ? { font } : {}), ...("unlocked" in l ? { locked: !unlocked } : {}) }, ...(border ? { sides: border } : {}) });
	}
	return out;
}

/** What takes a format kept with a pivot table off a cell again, by the areas that covered it (see coverage), but for what
 *  `now` gives it. */
export function withoutFormats(looks: Look[], cover: string, now: string): FormatChange {
	const of = (c: string) => new Set(c.split(" ").filter(Boolean).flatMap((i) => Object.keys(looks[Number(i)] ?? {}))), had = of(cover), has = of(now);
	const gone = (k: string) => had.has(k) && !has.has(k);
	return {
		...(gone("color") ? { color: null } : {}), ...(gone("fill") ? { fill: null } : {}),
		...(gone("bold") ? { bold: false } : {}), ...(gone("italic") ? { italic: false } : {}), ...(gone("underline") ? { underline: false } : {}), ...(gone("strike") ? { strike: false } : {}),
	};
}

export type FieldTo = (f: number) => { field: number; item: (k: number) => number | null } | null;
export type ValueTo = (d: number) => number | null;

/** An area's fields, items and values by their new places, as XML, or null when one it needs is gone. */
export function carryRefs(a: Omit<FormatArea, "dxf">, field: FieldTo, value: ValueTo): string | null {
	const refs: string[] = [];
	for (const [i, el] of kids(kid(a.el, "references"), "reference").entries()) {
		const ref = a.refs[i]!, to = ref.field === VALUES ? { field: VALUES, item: value } : field(ref.field);
		const xs = ref.xs.map((x) => to?.item(x) ?? null).filter((x): x is number => x !== null);
		if (!to || (ref.xs.length && !xs.length)) return null;
		const more = Array.from(el.attributes).filter((x) => ["selected", "defaultSubtotal"].includes(x.name)).map((x) => ` ${x.name}="${on(x.value) ? 1 : 0}"`).join("");
		refs.push(`<reference field="${to.field}" count="${xs.length}"${more}${xs.length ? `>${xs.map((x) => `<x v="${x}"/>`).join("")}</reference>` : "/>"}`);
	}
	return refs.length ? `<references count="${refs.length}">${refs.join("")}</references>` : "";
}

/** The formats kept for its charts as XML for it laid out again. As in Excel, one for a series the chart hasn't now
 *  stays, for when it has it again; one for a field or value that's gone goes with it. */
export function carryChartFormats(formats: ChartFormat[], field: FieldTo, value: ValueTo): string {
	const attrs = (el: El, names: string[]) => names.flatMap((n) => { const v = el.getAttribute(n); return v === null ? [] : [` ${n}="${v}"`]; }).join("");
	const out = formats.flatMap(({ el, area }) => {
		const refs = carryRefs(area, field, value);
		return refs === null ? [] : [`<chartFormat${attrs(el, ["chart", "format", "series"])}><pivotArea${attrs(area.el, ["type", "dataOnly", "labelOnly", "grandRow", "grandCol", "outline", "collapsedLevelsAreSubtotals", "fieldPosition"])}${refs ? `>${refs}</pivotArea>` : "/>"}</chartFormat>`];
	});
	return out.length ? `<chartFormats count="${out.length}">${out.join("")}</chartFormats>` : "";
}

/** The formats kept with a pivot table as XML for it laid out again: its fields' and items' new places by their old
 *  ones (null when gone, and the format with them), and its values' likewise. `heading`: where a field's own heading is
 *  now, by the field's old place and how far along its axis it was. */
export function carryFormats(areas: FormatArea[], field: FieldTo, value: ValueTo, heading: (f: number, axis: string, at: number) => { field: number; axis: string; at: number } | null): string {
	const out: string[] = [];
	for (const a of areas) {
		const refs = carryRefs(a, field, value);
		const button = a.el.getAttribute("field"), named = button !== null && Number(button) >= 0 && Number(button) !== VALUES;
		const its = named ? heading(Number(button), a.el.getAttribute("axis") ?? "", Number(a.el.getAttribute("fieldPosition") ?? 0)) : null;
		if (refs === null || (named && !its)) continue;
		const now: Record<string, string> = its ? { field: String(its.field), ...(its.axis ? { axis: its.axis, fieldPosition: String(its.at) } : {}) } : {};
		const attrs = Array.from(a.el.attributes).filter((x) => /^(type|dataOnly|labelOnly|grandRow|grandCol|outline|collapsedLevelsAreSubtotals|offset|axis|fieldPosition|field)$/.test(x.name) && !(x.name in now)).map((x) => ` ${x.name}="${x.value}"`).join("") + Object.entries(now).map(([k, v]) => ` ${k}="${v}"`).join("");
		out.push(`<format dxfId="${a.dxf}"><pivotArea${attrs}${refs ? `>${refs}</pivotArea>` : "/>"}</format>`);
	}
	return out.length ? `<formats count="${out.length}">${out.join("")}</formats>` : "";
}
