// A sheet's filter in an .ods file (LibreOffice's Data › AutoFilter): a database range with filter buttons, its
// conditions saved with it. Read as Excel's <autoFilter>, and a change made in Ingot saved back.
import type { AutoFilter, ColumnFilter, DateGroupItem, FilterOp } from "./filter";
import { dateParts, inGroup } from "./filter";
import type { Cell, Sheet } from "./xlsx";
import { indexToCol } from "./xlsx";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const LOEXT = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
const kids = (el: Element, local?: string): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (!local || (n as Element).localName === local));
const attr = (el: Element, name: string): string | null => el.getAttributeNS(TABLE, name) || null;
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

export interface Rect { r1: number; c1: number; r2: number; c2: number }

/** "Sheet1.A1:Sheet1.C10" (or with quotes and $) as its sheet and rectangle. */
export function odsRange(text: string): { sheet: string; rect: Rect } | null {
	const m = /^\$?('(?:[^']|'')+'|[^.']+)\.\$?([A-Za-z]{1,3})\$?(\d+):(?:\$?(?:'(?:[^']|'')+'|[^.']+))?\.\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(text.trim());
	if (!m) return null;
	const col = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
	const sheet = m[1]!.startsWith("'") ? m[1]!.slice(1, -1).replace(/''/g, "'") : m[1]!;
	return { sheet, rect: { r1: Math.min(+m[3]!, +m[5]!), c1: Math.min(col(m[2]!), col(m[4]!)), r2: Math.max(+m[3]!, +m[5]!), c2: Math.max(col(m[2]!), col(m[4]!)) } };
}

const quoteSheet = (s: string) => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(s) ? s : `'${s.replace(/'/g, "''")}'`);

/** Text as itself in Excel's condition, where * and ? are wildcards; and back. */
const literal = (v: string) => v.replace(/[*?~]/g, "~$&");
const plain = (v: string) => v.replace(/~([*?~])/g, "$1");

/** The conditions LibreOffice saves, and Excel's for each. Text ones become wildcards, as Excel saves them. */
const TO_EXCEL: Record<string, (v: string) => [FilterOp, string]> = {
	"=": (v) => ["equal", literal(v)], "!=": (v) => ["notEqual", literal(v)], "<": (v) => ["lessThan", v], ">": (v) => ["greaterThan", v],
	"<=": (v) => ["lessThanOrEqual", v], ">=": (v) => ["greaterThanOrEqual", v],
	contains: (v) => ["equal", `*${literal(v)}*`], "does-not-contain": (v) => ["notEqual", `*${literal(v)}*`],
	"begins-with": (v) => ["equal", `${literal(v)}*`], "does-not-begin-with": (v) => ["notEqual", `${literal(v)}*`],
	"ends-with": (v) => ["equal", `*${literal(v)}`], "does-not-end-with": (v) => ["notEqual", `*${literal(v)}`],
	empty: () => ["equal", " "], "!empty": () => ["notEqual", " "],
};
/** Words Ingot wrote up to 0.3.9, which LibreOffice doesn't know. */
const OLD_WORDS: Record<string, string> = { "!contains": "does-not-contain", begins: "begins-with", "!begins": "does-not-begin-with", ends: "ends-with", "!ends": "does-not-end-with" };

/** Text without a wildcard in it (~* is itself), after, before or between Excel's own *. */
const [INNER, START, END, PLAIN] = ["^\\*(T)\\*$", "^(T)\\*$", "^\\*(T)$", "^(T)$"].map((p) => new RegExp(p.replace("T", "(?:[^*?~]|~[*?~]|~(?![*?~]))+"))) as [RegExp, RegExp, RegExp, RegExp];

/** A condition of Excel's custom filter as LibreOffice's operator and value. */
function toOds(op: FilterOp, val: string): [string, string] {
	const inner = INNER.exec(val), start = START.exec(val), end = END.exec(val);
	const not = op === "notEqual";
	if (op === "equal" || not) {
		if (!val.trim()) return [not ? "!empty" : "empty", ""];
		if (inner) return [not ? "does-not-contain" : "contains", plain(inner[1]!)];
		if (start) return [not ? "does-not-begin-with" : "begins-with", plain(start[1]!)];
		if (end) return [not ? "does-not-end-with" : "ends-with", plain(end[1]!)];
		return [not ? "!=" : "=", plain(val)];
	}
	return [({ lessThan: "<", greaterThan: ">", lessThanOrEqual: "<=", greaterThanOrEqual: ">=" } as const)[op], val];
}

interface Cond { field: number; op: string; value: string; set: string[]; numeric: boolean; color?: string }

/** A day as LibreOffice saves one it filters by ("2024-01-15"), which it compares with dates' values. */
const ISO_DAY = /^(\d{4})-(\d{2})-(\d{2})$/;

/** A column's filter from its conditions; null when Ingot can't follow them (they're kept as they are). */
function columnFilter(conds: Cond[], or: boolean): ColumnFilter | null {
	// A cell or font colour (LibreOffice 7.2's Filter by Color), one per column as in Excel. LibreOffice's "transparent"
	// is no fill and "window-font-color" its automatic font colour.
	if (conds.some((c) => c.color)) {
		const c = conds[0]!;
		if (conds.length > 1 || c.op !== "=" || (c.color !== "background-color" && c.color !== "text-color")) return null;
		const css = /^#[0-9a-f]{6}$/i.test(c.value) ? c.value.toLowerCase() : c.value === "transparent" || c.value === "window-font-color" ? null : undefined;
		return css === undefined ? null : { color: { cell: c.color === "background-color", css } };
	}
	// Ticked values: one "=" condition with its set of items (LibreOffice 7), or "=" conditions joined by OR. A day
	// LibreOffice saves as "2024-01-15" is that day's date group, as Excel keeps one.
	if (conds.every((c) => c.op === "=") && (or || conds.length === 1)) {
		const values = conds.flatMap((c) => (c.set.length ? c.set : [c.value]));
		const dates: DateGroupItem[] = values.map((v) => ISO_DAY.exec(v)).filter((m): m is RegExpExecArray => !!m)
			.map((m) => ({ grouping: "day", year: Number(m[1]), month: Number(m[2]), day: Number(m[3]) }));
		// Kept as a value too: a text cell can read "2024-01-15" (an id, a date typed as text).
		return { values: values.filter((v) => v !== ""), blank: values.includes(""), ...dates.length ? { dates } : {} };
	}
	if (conds.length === 1 && conds[0]!.op === "empty") return { values: [], blank: true };
	// Top or bottom: the N largest or smallest values, or N percent of them.
	const top = conds.length === 1 ? /^(top|bottom) (values|percent)$/.exec(conds[0]!.op) : null;
	if (top) {
		const val = Math.floor(Number(conds[0]!.value));
		return Number.isFinite(val) && val >= 1 ? { top10: { top: top[1] === "top", percent: top[2] === "percent", val } } : null;
	}
	if (conds.length > 2 || conds.some((c) => !TO_EXCEL[c.op])) return null;
	return { custom: conds.map((c) => { const [op, val] = TO_EXCEL[c.op]!(c.value); return { op, val }; }), and: !or };
}

/** The sheets' filters (by sheet name) from the file's database ranges: each with buttons that covers one sheet. */
export function readOdsFilters(spreadsheet: Element): Map<string, AutoFilter> {
	const out = new Map<string, AutoFilter>();
	for (const ranges of kids(spreadsheet, "database-ranges")) {
		for (const db of kids(ranges, "database-range")) {
			if (attr(db, "display-filter-buttons") !== "true") continue;
			const place = odsRange(attr(db, "target-range-address") ?? "");
			if (!place || out.has(place.sheet)) continue;
			const af: AutoFilter = { range: place.rect, columns: new Map() };
			const filter = kids(db, "filter")[0];
			const byField = new Map<number, { conds: Cond[]; or: boolean }>();
			let followed = true;
			const walk = (el: Element, or: boolean) => {
				for (const k of kids(el)) {
					if (k.localName === "filter-and") walk(k, false);
					else if (k.localName === "filter-or") {
						// OR between columns (LibreOffice's Standard Filter) isn't a filter of each column.
						if (new Set(Array.from(k.getElementsByTagNameNS(TABLE, "filter-condition")).map((c) => attr(c, "field-number"))).size > 1) followed = false;
						walk(k, true);
					}
					else if (k.localName === "filter-condition") {
						const field = Number(attr(k, "field-number") ?? 0);
						const g = byField.get(field) ?? { conds: [], or };
						g.or = or;
						const color = k.getAttributeNS(LOEXT, "data-type") || undefined;
						g.conds.push({ field, op: OLD_WORDS[attr(k, "operator") ?? ""] ?? attr(k, "operator") ?? "=", value: attr(k, "value") ?? "", set: kids(k, "filter-set-item").map((s) => attr(s, "value") ?? ""), numeric: attr(k, "data-type") === "number", ...color ? { color } : {} });
						byField.set(field, g);
					}
				}
			};
			if (filter) walk(filter, false);
			for (const [field, g] of byField) {
				const f = followed ? columnFilter(g.conds, g.or || g.conds.length === 1) : null;
				if (f) af.columns.set(place.rect.c1 + field, f);
				else followed = false;
			}
			// A filter Ingot can't follow is shown with its buttons; its columns are left as LibreOffice has them.
			if (!followed) for (const [field] of byField) if (!af.columns.has(place.rect.c1 + field)) af.columns.set(place.rect.c1 + field, { other: true });
			out.set(place.sheet, af);
		}
	}
	return out;
}

/** An AutoFilter as Excel's <autoFilter> element, for the .xlsx copy Ingot edits. */
export function autoFilterXml(af: AutoFilter): string {
	const ref = `${indexToCol(af.range.c1)}${af.range.r1}:${indexToCol(af.range.c2)}${af.range.r2}`;
	const cols = [...af.columns].sort(([a], [b]) => a - b).map(([c, f]) => {
		const id = c - af.range.c1;
		if ("values" in f) {
			const days = (f.dates ?? []).map((d) => `<dateGroupItem year="${d.year}"${d.month ? ` month="${d.month}"` : ""}${d.day ? ` day="${d.day}"` : ""} dateTimeGrouping="${d.grouping}"/>`).join("");
			return `<filterColumn colId="${id}"><filters${f.blank ? ' blank="1"' : ""}>${f.values.map((v) => `<filter val="${esc(v)}"/>`).join("")}${days}</filters></filterColumn>`;
		}
		// A colour, by the format the copy's styles have for it (odsFilterDxf).
		if ("color" in f && f.color.dxf !== undefined) return `<filterColumn colId="${id}"><colorFilter dxfId="${f.color.dxf}"${f.color.cell ? "" : ' cellColor="0"'}/></filterColumn>`;
		if ("top10" in f) return `<filterColumn colId="${id}"><top10${f.top10.top ? "" : ' top="0"'}${f.top10.percent ? ' percent="1"' : ""} val="${f.top10.val}"/></filterColumn>`;
		if ("custom" in f) return `<filterColumn colId="${id}"><customFilters${f.and ? ' and="1"' : ""}>${f.custom.map((c) => `<customFilter${c.op === "equal" ? "" : ` operator="${c.op}"`} val="${esc(c.val)}"/>`).join("")}</customFilters></filterColumn>`;
		// Kept as LibreOffice has it; Excel's colour filter stands in, which Ingot leaves alone.
		return `<filterColumn colId="${id}"><dynamicFilter type="null"/></filterColumn>`;
	});
	return `<autoFilter ref="${ref}">${cols.join("")}</autoFilter>`;
}

/** A filter by colour's format, as Excel saves one (a solid fill, or a font colour) and Ingot reads it: its <dxf>. */
export function odsFilterDxf(css: string | null, cell: boolean): string {
	const color = (name: string) => (css ? `<${name} rgb="FF${css.replace(/^#/, "").toUpperCase()}"/>` : `<${name} auto="1"/>`);
	return `<dxf><fill>${css || !cell ? `<patternFill patternType="solid">${color("fgColor")}${color("bgColor")}</patternFill>` : "<patternFill/>"}</fill></dxf>`;
}

/** Why a filter can't be saved in an .ods file, or null. OpenDocument has no form for these. */
export function odsFilterProblem(af: AutoFilter): string | null {
	for (const f of af.columns.values()) {
		if ("dynamic" in f) return "an above or below average filter";
		if ("period" in f) return "a filter by date period";
		if ("icon" in f) return "a filter by icon";
		// LibreOffice reads * and ? in a condition as themselves.
		if ("custom" in f && f.custom.some((c) => (c.op === "equal" || c.op === "notEqual") && c.val.trim() && ![INNER, START, END, PLAIN].some((p) => p.test(c.val)))) return "a filter with * or ? standing for other characters";
	}
	return null;
}

/** What writeOdsFilter needs for filters by colour and by date. */
export interface OdsFilterContext {
	/** The colour (or null for none) a filter by colour's format in the copy's styles stands for. */
	color: (dxf: number, cell: boolean) => string | null;
	/** The sheet's cells, to save ticked dates and date groups as the days LibreOffice compares with. */
	sheet?: Sheet;
	date1904?: boolean;
	isDate?: (c: Cell) => boolean;
}

/** A whole day's date as LibreOffice saves one it filters by. */
const isoDay = (parts: number[]) => `${String(parts[0]).padStart(4, "0")}-${String(parts[1]).padStart(2, "0")}-${String(parts[2]).padStart(2, "0")}`;

/**
 * The items a values filter saves: the values ticked, except that dates (ticked as shown, or in a date group) are saved
 * as their days ("2024-01-15"), which LibreOffice compares with the cells' dates; it doesn't match a date by how it shows.
 */
function valueItems(f: { values: string[]; blank: boolean; dates?: DateGroupItem[] }, col: number, af: AutoFilter, ctx?: OdsFilterContext): string[] {
	const out = [...f.values];
	const sheet = ctx?.sheet;
	if (sheet) {
		const want = new Set(f.values.map((v) => v.toLowerCase()));
		const days = new Set<string>();
		// Each value shown, and whether every cell showing it is a whole day's date.
		const onlyDays = new Map<string, boolean>();
		for (let row = af.range.r1 + 1; row <= af.range.r2; row++) {
			const c = sheet.cells.get(`${indexToCol(col)}${row}`);
			const text = (c?.text ?? "").trim().toLowerCase();
			if (!c || !text) continue;
			const day = typeof c.value === "number" && !c.error && Number.isInteger(c.value) && c.value >= 1 && (ctx.isDate ?? (() => false))(c);
			onlyDays.set(text, (onlyDays.get(text) ?? true) && day);
			if (!day) continue;
			const parts = dateParts(c.value as number, !!ctx.date1904);
			if (want.has(text) || f.dates?.some((g) => inGroup(parts, g))) days.add(isoDay(parts));
		}
		out.splice(0, out.length, ...f.values.filter((v) => !onlyDays.get(v.toLowerCase())), ...days);
	}
	const seen = new Set<string>();
	return [...out.filter((v) => !seen.has(v.toLowerCase()) && !!seen.add(v.toLowerCase())), ...(f.blank ? [""] : [])];
}

/**
 * Puts the sheet's filter into the file: its database range with buttons replaced, or removed with `af` null.
 * `other` columns (kinds Ingot doesn't follow) keep the file's own conditions.
 */
export function writeOdsFilter(doc: Document, spreadsheet: Element, sheet: string, index: number, af: AutoFilter | null, ctx?: OdsFilterContext): void {
	const ns = TABLE;
	const make = (local: string) => doc.createElementNS(ns, `table:${local}`);
	let ranges = kids(spreadsheet, "database-ranges")[0];
	const onSheet = (db: Element) => odsRange(attr(db, "target-range-address") ?? "")?.sheet === sheet;
	// The sheet's own range (LibreOffice makes one for a sort too) is reused, so its name stays unique.
	const old = ranges ? kids(ranges, "database-range").find((db) => attr(db, "display-filter-buttons") === "true" && onSheet(db))
		?? kids(ranges, "database-range").find((db) => /^__Anonymous_Sheet_DB__/.test(attr(db, "name") ?? "") && onSheet(db)) : undefined;
	const kept = new Map<number, Element[]>();
	if (old) {
		const place = odsRange(attr(old, "target-range-address") ?? "")!;
		for (const c of Array.from(old.getElementsByTagNameNS(ns, "filter-condition"))) {
			const col = place.rect.c1 + Number(attr(c, "field-number") ?? 0);
			kept.set(col, [...(kept.get(col) ?? []), c]);
		}
	}
	if (!af) {
		if (old) {
			// A named database range keeps its cells, only losing its buttons and filter; the sheet's own one goes.
			if (/^__Anonymous_Sheet_DB__/.test(attr(old, "name") ?? "")) old.parentNode!.removeChild(old);
			else {
				old.removeAttributeNS(ns, "display-filter-buttons");
				for (const f of kids(old, "filter")) old.removeChild(f);
			}
			if (ranges && !kids(ranges).length) spreadsheet.removeChild(ranges);
		}
		return;
	}
	if (!ranges) {
		ranges = make("database-ranges");
		// After the sheets and their names, before pivot tables and the rest.
		const after = kids(spreadsheet).filter((k) => k.namespaceURI === ns && (k.localName === "table" || k.localName === "named-expressions")).pop();
		spreadsheet.insertBefore(ranges, after ? after.nextSibling : null);
	}
	const db = old ?? make("database-range");
	if (!old) {
		// Named by its sheet's number, or the next one free when a moved or copied sheet's has that.
		const taken = new Set(kids(ranges, "database-range").map((d) => attr(d, "name")));
		let n = index;
		while (taken.has(`__Anonymous_Sheet_DB__${n}`)) n++;
		db.setAttributeNS(ns, "table:name", `__Anonymous_Sheet_DB__${n}`);
		ranges.appendChild(db);
	}
	const q = quoteSheet(sheet);
	db.setAttributeNS(ns, "table:target-range-address", `${q}.${indexToCol(af.range.c1)}${af.range.r1}:${q}.${indexToCol(af.range.c2)}${af.range.r2}`);
	db.setAttributeNS(ns, "table:display-filter-buttons", "true");
	// Conditions Ingot doesn't follow at all (an OR across columns, say) are kept exactly as LibreOffice wrote them.
	if (old && af.columns.size && [...af.columns.values()].every((f) => "other" in f) && kids(db, "filter").length) return;
	for (const f of kids(db, "filter")) db.removeChild(f);
	const columns: Element[] = [];
	for (const [col, f] of [...af.columns].sort(([a], [b]) => a - b)) {
		const field = String(col - af.range.c1);
		const cond = (op: string, value: string) => {
			const c = make("filter-condition");
			c.setAttributeNS(ns, "table:field-number", field);
			c.setAttributeNS(ns, "table:value", value);
			c.setAttributeNS(ns, "table:operator", op);
			// A number compared as one; LibreOffice compares text otherwise.
			if (/^[<>=!]+$/.test(op) && value.trim() !== "" && Number.isFinite(Number(value))) c.setAttributeNS(ns, "table:data-type", "number");
			return c;
		};
		if ("other" in f) {
			const own = kept.get(col);
			if (!own?.length) continue;
			// The file's own conditions for this column, as they were.
			if (own.length === 1) columns.push(own[0]!.cloneNode(true) as Element);
			else {
				const group = make((own[0]!.parentNode as Element).localName === "filter-or" ? "filter-or" : "filter-and");
				for (const c of own) group.appendChild(c.cloneNode(true));
				columns.push(group);
			}
		} else if ("color" in f) {
			const css = f.color.dxf !== undefined && ctx ? ctx.color(f.color.dxf, f.color.cell) : f.color.css ?? null;
			// LibreOffice's own form: the colour, or "transparent" (no fill) or "window-font-color" (automatic).
			const c = cond("=", css ?? (f.color.cell ? "transparent" : "window-font-color"));
			const prefix = doc.documentElement.lookupPrefix(LOEXT) ?? "loext";
			c.setAttributeNS(LOEXT, `${prefix}:data-type`, f.color.cell ? "background-color" : "text-color");
			columns.push(c);
		} else if ("values" in f) {
			const all = valueItems(f, col, af, ctx);
			if (!all.length) continue;
			// LibreOffice 7's form: one condition with each ticked value as an item.
			const c = cond(all.length === 1 && !all[0] ? "empty" : "=", all[0]!);
			for (const v of all.some((v) => v) ? all : []) {
				const item = make("filter-set-item");
				item.setAttributeNS(ns, "table:value", v);
				c.appendChild(item);
			}
			columns.push(c);
		} else if ("top10" in f) {
			const c = cond(`${f.top10.top ? "top" : "bottom"} ${f.top10.percent ? "percent" : "values"}`, String(f.top10.val));
			c.setAttributeNS(ns, "table:data-type", "number");
			columns.push(c);
		} else if ("custom" in f) {
			const conds = f.custom.map((x) => cond(...toOds(x.op, x.val)));
			if (conds.length === 1) columns.push(conds[0]!);
			else {
				const group = make(f.and ? "filter-and" : "filter-or");
				for (const c of conds) group.appendChild(c);
				columns.push(group);
			}
		}
	}
	if (!columns.length) return;
	const filter = make("filter");
	if (columns.length === 1) filter.appendChild(columns[0]!);
	else {
		const and = make("filter-and");
		for (const c of columns) and.appendChild(c);
		filter.appendChild(and);
	}
	// Before any sort or subtotals the range keeps, as the format orders them.
	db.insertBefore(filter, Array.from(db.childNodes).find((k) => (k as Element).localName === "sort" || (k as Element).localName === "subtotal-rules") ?? null);
}
