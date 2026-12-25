// The formats a pivot table keeps with it (Excel's "Preserve cell formatting on update"): each covers an area of it,
// named by fields and items rather than by cells, so it follows them when the table is laid out again. What the areas
// cover isn't all written down, so Ingot goes by them only where they give just the formats Excel left in the cells.
import type { CellFormat, CellStyle } from "./styles";
import type { Layout, PivotLine } from "./pivot-layout";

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

export interface PivotShape { layout: Layout; rowOrder: number[]; colOrder: number[]; compact: boolean }

/** What a dxf sets, or null when it sets something Ingot doesn't put on a cell here. */
export function dxfLook(dxf: El | undefined, read: Partial<CellStyle> | undefined): Partial<CellStyle> | null {
	if (!dxf || !read) return null;
	const look: Partial<CellStyle> = { ...read };
	delete look.solidFill;
	for (const part of elements(dxf)) {
		if (part.localName === "alignment") {
			for (const a of Array.from(part.attributes)) {
				if (a.name === "horizontal" && /^(left|center|right)$/.test(a.value)) look.align = a.value as "left";
				else if (a.name === "wrapText" && on(a.value)) look.wrap = true;
				else if (a.name === "vertical" && /^(top|center)$/.test(a.value)) look.valign = a.value as "top";
				else if (!["readingOrder", "horizontal"].includes(a.name) || (a.name === "horizontal" && a.value !== "general")) return null;
			}
		} else if (part.localName === "font") {
			if (elements(part).some((e) => !["b", "i", "u", "strike", "color"].includes(e.localName) || (e.localName === "color" && !read.color))) return null;
		} else if (part.localName === "fill") {
			if (!read.fill) return null;
		} else if (part.localName === "border") {
			if (!read.border || kid(part, "vertical") || kid(part, "horizontal")) return null;
		} else if (part.localName !== "numFmt") return null;
	}
	return look;
}

/** The formats kept with a pivot table, in the order they apply, or null when one is of a kind Ingot doesn't know. */
export function formatAreas(root: El): FormatArea[] | null {
	const out: FormatArea[] = [];
	for (const f of kids(kid(root, "formats"), "format")) {
		const el = kid(f, "pivotArea"), action = f.getAttribute("action") ?? "formatting";
		if (action === "blank") continue;
		if (!el || action !== "formatting" || f.getAttribute("dxfId") === null) return null;
		if (Array.from(el.attributes).some((a) => ["offset", "cacheIndex"].includes(a.name) && !off(a.value))) return null;
		if (!["normal", "data", "all", "button"].includes(el.getAttribute("type") ?? "normal")) return null;
		const refs: FormatArea["refs"] = [];
		for (const r of kids(kid(el, "references"), "reference")) {
			if (Array.from(r.attributes).some((a) => (/Subtotal$/.test(a.name) && a.name !== "defaultSubtotal" && on(a.value)) || (["byPosition", "relative"].includes(a.name) && on(a.value)))) return null;
			refs.push({ field: Number(r.getAttribute("field")), xs: kids(r, "x").map((x) => Number(x.getAttribute("v") ?? 0)), total: on(r.getAttribute("defaultSubtotal")) });
		}
		out.push({ dxf: Number(f.getAttribute("dxfId")), el, refs });
	}
	return out;
}

/** Whether an area covers the cell at (r, c), counted from the pivot table's top left (1, 1). */
function covers(a: FormatArea, s: PivotShape): (r: number, c: number) => boolean {
	const { layout: l } = s, get = (k: string) => a.el.getAttribute(k), type = get("type") ?? "normal";
	if (type === "all" && !a.refs.length && !on(get("labelOnly"))) return off(get("dataOnly")) ? () => true : (r, c) => r > l.heads && c > l.labelCols;
	if (type === "button") {
		const at = Number(get("fieldPosition") ?? 0), row = get("axis") === "axisRow", col = get("axis") === "axisCol";
		return (r, c) => (row ? r === l.heads && c === (s.compact ? 1 : 1 + at) : col && r === 1 && c === l.labelCols + 1 + (s.compact ? 0 : at));
	}
	const levels = (order: number[]) => a.refs.filter((x) => x.field !== VALUES).flatMap((x) => { const L = order.indexOf(x.field); return L < 0 ? [] : [{ ...x, L }]; });
	const rows = levels(s.rowOrder), cols = levels(s.colOrder), values = a.refs.find((x) => x.field === VALUES);
	// A field it names that isn't along the rows or columns covers nothing.
	if (rows.length + cols.length + (values ? 1 : 0) < a.refs.length) return () => false;
	const sums = on(get("collapsedLevelsAreSubtotals"));
	const along = (refs: typeof rows, grand: boolean, lines: PivotLine[]) => {
		const deep = Math.max(-1, ...refs.map((x) => x.L)), total = refs.some((x) => x.total);
		const names = (line: PivotLine) => refs.every((x) => x.L < line.path.length && (!x.xs.length || x.xs.includes(line.path[x.L]!)));
		const own = (line: PivotLine) => line.path.length === deep + 1 && (line.t === "default") === total;
		const has = new Set(lines.filter((x) => own(x) && names(x)).map((x) => x.path.join(",")));
		return (line: PivotLine) => {
			if (line.t === "grand") return grand || !refs.length;
			if (grand) return false;
			if (!refs.length) return true;
			if (!names(line)) return false;
			return own(line) || (!total && (sums || !has.has(line.path.slice(0, deep + 1).join(","))));
		};
	};
	const onRow = along(rows, on(get("grandRow")), l.rows), onCol = along(cols, on(get("grandCol")), l.cols);
	const value = (line: PivotLine | undefined) => !values || !values.xs.length || (!!line && values.xs.includes(line.d));
	const labels = off(get("dataOnly")), data = !on(get("labelOnly"));
	const rowDeep = Math.max(-1, ...rows.map((x) => x.L)), colDeep = Math.max(-1, ...cols.map((x) => x.L));
	return (r, c) => {
		const row = l.rows[r - l.heads - 1], col = l.cols[c - l.labelCols - 1];
		if (row && col) return data && onRow(row) && onCol(col) && value(col);
		if (!labels) return false;
		// A row's label, one of its axis only.
		if (row) return !cols.length && !on(get("grandCol")) && !values && (rows.length > 0 || on(get("grandRow")) || data) && onRow(row) && (s.compact || row.t === "grand" || rowDeep < 0 || c === rowDeep + 1);
		if (col) {
			if (rows.length || on(get("grandRow"))) return false;
			if (cols.length || on(get("grandCol"))) return onCol(col) && value(col) && (values ? r === l.heads : col.t === "grand" ? r > 1 : r === 2 + colDeep);
			return values ? r === l.heads && value(col) : data;
		}
		return data && !a.refs.length;
	};
}

const KEYS = ["fmt", "bold", "italic", "underline", "strike", "color", "fill", "align", "valign", "wrap"] as const;

/** The format each cell gets from the areas, later ones over earlier. */
function looksOf(areas: FormatArea[], looks: Partial<CellStyle>[], s: PivotShape): Map<string, Partial<CellStyle>> {
	const out = new Map<string, Partial<CellStyle>>();
	areas.forEach((a, i) => {
		const has = covers(a, s);
		for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) if (has(r, c)) {
			const was = out.get(`${r},${c}`) ?? {}, look = looks[i]!;
			out.set(`${r},${c}`, { ...was, ...look, ...(look.border ? { border: { ...was.border, ...look.border } } : {}) });
		}
	});
	return out;
}

/** Whether the areas, as Ingot reads them, give just the formats the cells have. */
export function formatsFit(areas: FormatArea[], looks: Partial<CellStyle>[], s: PivotShape, styleAt: (r: number, c: number) => CellStyle | undefined): boolean {
	const marks = new Set(looks.flatMap((l) => [...(l.fill ? [`fill ${l.fill}`] : []), ...(l.color ? [`color ${l.color}`] : [])]));
	const want = looksOf(areas, looks, s);
	for (let r = 1; r <= s.layout.height; r++) for (let c = 1; c <= s.layout.width; c++) {
		const look = want.get(`${r},${c}`), has = styleAt(r, c);
		for (const k of KEYS) {
			if (look && k in look) { if ((look[k] || undefined) !== (has?.[k] || undefined)) return false; }
			// A colour of theirs on a cell none of them covers: they cover more than Ingot thinks.
			else if ((k === "fill" || k === "color") && has?.[k] && marks.has(`${k} ${has[k]}`)) return false;
		}
		for (const [side, line] of Object.entries(look?.border ?? {})) if (has?.border?.[side as "top"]?.style !== line.style) return false;
	}
	return true;
}

/** The changes that give a pivot table's cells the formats kept with it. */
export function formatChanges(areas: FormatArea[], looks: Partial<CellStyle>[], s: PivotShape): Map<string, CellFormat> {
	const out = new Map<string, CellFormat>();
	for (const [at, l] of looksOf(areas, looks, s)) {
		const { border, fmt, bold, italic, underline, strike, color, fill, align, valign, wrap } = l;
		out.set(at, { change: { ...(fmt !== undefined ? { numFmt: fmt } : {}), ...("bold" in l ? { bold: !!bold } : {}), ...("italic" in l ? { italic: !!italic } : {}), ...(underline ? { underline } : {}), ...(strike ? { strike } : {}), ...(color ? { color } : {}), ...(fill ? { fill } : {}), ...(align ? { align } : {}), ...(valign ? { valign } : {}), ...(wrap ? { wrap } : {}) }, ...(border ? { sides: border } : {}) });
	}
	return out;
}

/** The formats kept with a pivot table as XML for it laid out again: its fields' and items' new places by their old
 *  ones (null when gone, and the format with them), and its values' likewise. `heading`: where a field's own heading is
 *  now, by the field's old place and how far along its axis it was. */
export function carryFormats(areas: FormatArea[], field: (f: number) => { field: number; item: (k: number) => number | null } | null, value: (d: number) => number | null, heading: (f: number, axis: string, at: number) => { field: number; axis: string; at: number } | null): string {
	const out: string[] = [];
	for (const a of areas) {
		const refs: string[] = [];
		let gone = false;
		for (const [i, el] of kids(kid(a.el, "references"), "reference").entries()) {
			const ref = a.refs[i]!, to = ref.field === VALUES ? { field: VALUES, item: value } : field(ref.field);
			const xs = ref.xs.map((x) => to?.item(x) ?? null).filter((x): x is number => x !== null);
			if (!to || (ref.xs.length && !xs.length)) { gone = true; break; }
			const more = Array.from(el.attributes).filter((x) => ["selected", "defaultSubtotal"].includes(x.name)).map((x) => ` ${x.name}="${on(x.value) ? 1 : 0}"`).join("");
			refs.push(`<reference field="${to.field}" count="${xs.length}"${more}${xs.length ? `>${xs.map((x) => (x ? `<x v="${x}"/>` : "<x v=\"0\"/>")).join("")}</reference>` : "/>"}`);
		}
		const button = a.el.getAttribute("field"), named = button !== null && Number(button) >= 0 && Number(button) !== VALUES;
		const its = named ? heading(Number(button), a.el.getAttribute("axis") ?? "", Number(a.el.getAttribute("fieldPosition") ?? 0)) : null;
		if (gone || (named && !its)) continue;
		const now: Record<string, string> = its ? { field: String(its.field), ...(its.axis ? { axis: its.axis, fieldPosition: String(its.at) } : {}) } : {};
		const attrs = Array.from(a.el.attributes).filter((x) => /^(type|dataOnly|labelOnly|grandRow|grandCol|outline|collapsedLevelsAreSubtotals|axis|fieldPosition|field)$/.test(x.name) && !(x.name in now)).map((x) => ` ${x.name}="${x.value}"`).join("") + Object.entries(now).map(([k, v]) => ` ${k}="${v}"`).join("");
		out.push(`<format dxfId="${a.dxf}"><pivotArea${attrs}${refs.length ? `><references count="${refs.length}">${refs.join("")}</references></pivotArea>` : "/>"}</format>`);
	}
	return out.length ? `<formats count="${out.length}">${out.join("")}</formats>` : "";
}
