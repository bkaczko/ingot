// Slicers (Insert › Slicer): a box of buttons, one per value of a pivot table's or table's column, the picked ones
// shaded. Drawn in the colours of Excel's own slicer styles (a custom one as the default) from the slicer's cache: a pivot slicer's values come from the pivot
// cache, a table slicer's from the table's column and its filter. Clicking a table slicer's button filters the table;
// clicking a pivot table's keeps its picked items and refreshes it.
import type JSZip from "jszip";
import { columnValues, hiddenBy } from "./filter";
import { isDateFormat } from "./format";
import { unescapeText } from "./xlsx";
import type { ParseXml, Workbook } from "./xlsx";

const EMU_PER_PX = 9525;
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const els = (root: Document | Element, name: string): Element[] => Array.from(root.getElementsByTagNameNS("*", name));

/** A slicer's button; `x` is a pivot slicer's item in its pivot cache. */
export interface SlicerItem { text: string; picked: boolean; noData: boolean; x?: number }
export interface SlicerData {
	caption: string;
	columns: number;
	rowHeight: number;
	items: SlicerItem[];
	showCaption: boolean;
	/** The name of its style: its own, or the workbook's for new slicers. */
	style: string;
	/** A table's slicer: the table, the sheet it's on and the sheet column the slicer filters, so a click can filter it. */
	table?: { name: string; sheet: string; col: number };
	/** A pivot table's slicer: its slicer cache's name, so a click can filter the pivot tables it's connected to. */
	pivot?: string;
}

/** Excel's own slicer styles, as the file names them and as its gallery does. */
export const SLICER_STYLES: { name: string; label: string }[] = [
	...[1, 2, 3, 4, 5, 6].map((n) => ({ name: `SlicerStyleLight${n}`, label: `Light ${n}` })),
	...[1, 2].map((n) => ({ name: `SlicerStyleOther${n}`, label: `Other ${n}` })),
	...[1, 2, 3, 4, 5, 6].map((n) => ({ name: `SlicerStyleDark${n}`, label: `Dark ${n}` })),
];

/** The style a slicer has when it names none: the workbook's, or Excel's first. */
export const usualSlicerStyle = (stylesXml: string | null | undefined): string => /<(?:\w+:)?slicerStyles\b[^>]*\bdefaultSlicerStyle\s*=\s*"([^"]+)"/.exec(stylesXml ?? "")?.[1] ?? "SlicerStyleLight1";

async function partsUnder(zip: JSZip, folder: RegExp, parseXml: ParseXml): Promise<Document[]> {
	const out: Document[] = [];
	for (const name of Object.keys(zip.files).filter((n) => folder.test(n))) {
		const xml = await zip.file(name)?.async("string");
		if (xml) out.push(parseXml(xml));
	}
	return out;
}

/** What a slicer named `name` shows; null when its parts can't be found. */
export async function readSlicer(zip: JSZip, name: string, parseXml: ParseXml, workbook?: Workbook): Promise<SlicerData | null> {
	const slicer = (await partsUnder(zip, /^xl\/slicers\/[^/]+\.xml$/i, parseXml)).flatMap((d) => els(d, "slicer")).find((s) => s.getAttribute("name") === name);
	if (!slicer) return null;
	const cacheName = slicer.getAttribute("cache");
	const cache = (await partsUnder(zip, /^xl\/slicerCaches\/[^/]+\.xml$/i, parseXml)).map((d) => d.documentElement).find((c) => c.getAttribute("name") === cacheName);
	if (!cache) return null;
	const source = cache.getAttribute("sourceName") ?? "";
	const hideNoData = els(cache, "slicerCacheHideItemsWithNoData").length > 0;
	let items: SlicerItem[] = [];
	let target: SlicerData["table"];
	const tabular = els(cache, "tabular")[0];
	const tableCache = els(cache, "tableSlicerCache")[0];
	if (tabular) {
		// Values from the pivot cache whose own id the slicer names.
		const id = tabular.getAttribute("pivotCacheId");
		const defs = await partsUnder(zip, /^xl\/pivotCache\/pivotCacheDefinition[^/]*\.xml$/i, parseXml);
		const def = defs.find((d) => els(d, "pivotCacheDefinition").some((p) => p !== d.documentElement && p.getAttribute("pivotCacheId") === id)) ?? (defs.length === 1 ? defs[0] : undefined);
		const field = def ? els(def, "cacheField").find((f) => unescapeText(f.getAttribute("name") ?? "") === unescapeText(source)) : undefined;
		// A grouped field's buttons are its groups (Jan, Feb), not the values under them.
		const itemsOf = (tag: string) => (field ? Array.from(els(field, tag)[0]?.childNodes ?? []).filter((n): n is Element => n.nodeType === 1) : []);
		const groups = itemsOf("groupItems"), shared = groups.length ? groups : itemsOf("sharedItems");
		const text = (el: Element | undefined) => (!el ? "" : el.localName === "m" ? "(blank)" : el.localName === "b" ? (el.getAttribute("v") === "1" ? "TRUE" : "FALSE") : el.localName === "d" ? (el.getAttribute("v") ?? "").slice(0, 10) : unescapeText(el.getAttribute("v") ?? ""));
		items = els(tabular, "i").map((i) => ({ text: text(shared[Number(i.getAttribute("x"))]), picked: i.getAttribute("s") === "1", noData: i.getAttribute("nd") === "1", x: Number(i.getAttribute("x")) }));
		// Items with no data go last, as Excel shows them.
		items = [...items.filter((i) => !i.noData), ...items.filter((i) => i.noData && !hideNoData)];
		if (tabular.getAttribute("sortOrder") === "descending") items.reverse();
	} else if (tableCache && workbook) {
		// Values from the table's column, picked by the table's filter.
		const tableId = tableCache.getAttribute("tableId"), id = tableCache.getAttribute("column") ?? "";
		const part = (await partsUnder(zip, /^xl\/tables\/[^/]+\.xml$/i, parseXml)).map((d) => d.documentElement).find((t) => t.getAttribute("id") === tableId);
		const table = workbook.tables?.find((t) => t.name === part?.getAttribute("name"));
		const sheet = table && workbook.sheets.find((s) => s.name === table.sheet);
		// It names its column by the column's id, which stays its own as others are added, removed or moved.
		const col = part ? els(part, "tableColumn").findIndex((c) => c.getAttribute("id") === id) + 1 : 0;
		if (!table || !sheet || !col) return null;
		const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(table.ref.replace(/\$/g, ""));
		if (!m) return null;
		const colNum = (s: string) => [...s].reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0);
		const letters = (n: number) => { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
		const abs = colNum(m[1]!) + col - 1;
		target = { name: table.name, sheet: sheet.name, col: abs };
		const own = sheet.autoFilters?.find((f) => f.table === table.name), filter = own?.columns.get(abs);
		const range = { r1: +m[2]! + table.headerRows - 1, c1: colNum(m[1]!), r2: +m[4]! - table.totalsRows, c2: colNum(m[3]!) };
		// The rows some of the table's filters hide. When that can't be worked out here (a filter by colour or icon, or one
		// Ingot doesn't know), whichever are hidden.
		const hiddenFor = (keep: (c: number) => boolean): Set<number> => {
			try {
				return new Set(own ? hiddenBy(sheet, { ...own, range, columns: new Map([...own.columns].filter(([c]) => keep(c))) }, workbook.date1904, (c) => isDateFormat(workbook.styles?.[c.style ?? 0]?.fmt ?? "")).hide : []);
			} catch {
				return sheet.hiddenRows ?? new Set();
			}
		};
		const others = own ? hiddenFor((c) => c !== abs) : sheet.hiddenRows, mine = filter ? hiddenFor((c) => c === abs) : new Set<number>();
		// A value is shown with data when a row holding it isn't hidden by another filter, and picked when this one keeps it.
		const withData = new Set<string>(), kept = new Set<string>();
		for (let r = range.r1 + 1; r <= range.r2; r++) {
			const key = (sheet.cells.get(`${letters(abs)}${r}`)?.text ?? "").trim().toLowerCase();
			if (!others?.has(r)) withData.add(key);
			if (!mine.has(r)) kept.add(key);
		}
		const key = (v: string) => (v === "(blank)" ? "" : v.toLowerCase());
		// In the order of the values themselves, as the filter's own list has them.
		const listed = columnValues(sheet, { range, columns: new Map() }, abs), sorted = [...listed.values, ...(listed.blank ? ["(blank)"] : [])];
		if (tableCache.getAttribute("sortOrder") === "descending") sorted.reverse();
		// Values with no data go last, unless the slicer keeps them in their place or doesn't tell them apart.
		const cross = tableCache.getAttribute("crossFilter") ?? "showItemsWithDataAtTop";
		items = sorted.map((text) => ({ text, picked: kept.has(key(text)), noData: cross !== "none" && !withData.has(key(text)) }));
		if (cross === "showItemsWithDataAtTop") items = [...items.filter((i) => !i.noData), ...items.filter((i) => i.noData)];
	} else return null;
	// No item picked means none is filtered out.
	if (!items.some((i) => i.picked)) items = items.map((i) => ({ ...i, picked: true }));
	return {
		caption: unescapeText(slicer.getAttribute("caption") ?? name),
		style: slicer.getAttribute("style") || usualSlicerStyle(await zip.file("xl/styles.xml")?.async("string")),
		showCaption: slicer.getAttribute("showCaption") !== "0",
		columns: Math.max(1, Number(slicer.getAttribute("columnCount") ?? 1)),
		rowHeight: Math.max(14, Number(slicer.getAttribute("rowHeight") ?? 241300) / EMU_PER_PX),
		items,
		...(target ? { table: target } : {}),
		...(tabular && cacheName ? { pivot: cacheName } : {}),
	};
}

/** Where a slicer drawn w by h puts each of its buttons; those that don't fit aren't drawn. */
export function slicerLayout(s: SlicerData, w: number, h: number): { item: SlicerItem; x: number; y: number; w: number; h: number }[] {
	const pad = 8, gap = 4;
	const top = pad + (s.showCaption ? 26 : 0);
	const bw = Math.max(1, (w - 2 * pad - (s.columns - 1) * gap) / s.columns), bh = s.rowHeight;
	const out: { item: SlicerItem; x: number; y: number; w: number; h: number }[] = [];
	s.items.forEach((item, i) => {
		const x = pad + (i % s.columns) * (bw + gap), y = top + Math.floor(i / s.columns) * (bh + gap);
		if (y + bh <= h - 2 && x + bw <= w) out.push({ item, x, y, w: bw, h: bh });
	});
	return out;
}

/** Office's own accents, for a workbook without a theme. */
const ACCENTS = ["4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

/** How a slicer's style looks, as Excel for the web shows it: its outline, and each button's fill (two colours from top
 *  to bottom, or one), outline and text, picked or not. A custom style, which Ingot doesn't read, shows as Light 1. */
function styleLook(style: string, theme: Record<string, string>): { line: string; picked: [string[], string, string]; rest: [string[], string, string] } {
	const m = /^SlicerStyle(Light|Dark|Other)([1-6])$/.exec(style), n = Number(m?.[2] ?? 1);
	const light: [string[], string, string] = [["#ffffff"], "#cccccc", "#000000"];
	if (m?.[1] === "Other") return n === 1 ? { line: "#808080", picked: [["#c0c0c0"], "#999999", "#000000"], rest: light } : { line: "#4f81bd", picked: [["#a2b9e0", "#cadcf7"], "#999999", "#000000"], rest: [["#e9eaeb", "#f9f9fb"], "#cccccc", "#000000"] };
	const accent = theme[`accent${n}`] ?? ACCENTS[n - 1]!, tint = `#${[0, 2, 4].map((i) => { const v = parseInt(accent.slice(i, i + 2), 16); return Math.round(v + (255 - v) * 0.6).toString(16).padStart(2, "0"); }).join("")}`;
	return m?.[1] === "Dark" ? { line: `#${accent}`, picked: [[`#${accent}`], "none", "#ffffff"], rest: [["#c0c0c0"], "none", "#000000"] } : { line: `#${accent}`, picked: [[tint], "#999999", "#000000"], rest: light };
}

/** A slicer drawn w by h in its style's colours. */
export function slicerSvg(s: SlicerData, w: number, h: number, theme: Record<string, string> = {}): string {
	const look = styleLook(s.style, theme), pad = 8, defs: string[] = [];
	const out: string[] = [`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#ffffff" stroke="${look.line}"/>`];
	if (s.showCaption) out.push(`<text x="${pad}" y="${pad + 11}" font-family="Calibri, sans-serif" font-size="14.67" font-weight="bold" fill="#000000">${esc(s.caption)}</text><line x1="0" y1="26.5" x2="${w}" y2="26.5" stroke="${look.line}"/>`);
	const fillOf = (name: string, colors: string[]) => {
		if (colors.length < 2) return colors[0]!;
		defs.push(`<linearGradient id="${name}" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${colors[0]!}"/><stop offset="1" stop-color="${colors[1]!}"/></linearGradient>`);
		return `url(#${name})`;
	};
	const picked = fillOf("p", look.picked[0]), rest = fillOf("r", look.rest[0]);
	const r = (n: number) => Math.round(n * 100) / 100;
	for (const { item, x, y: top, w: bw, h: bh } of slicerLayout(s, w, h)) {
		const [, line, text] = item.picked ? look.picked : look.rest;
		const fill = item.picked ? (item.noData ? "#e0e0e0" : picked) : rest;
		out.push(`<rect x="${r(x)}" y="${r(top)}" width="${r(bw)}" height="${r(bh)}" fill="${fill}" stroke="${item.noData && item.picked ? "#c0c0c0" : line}"/>`);
		out.push(`<text x="${r(x + 7)}" y="${r(top + bh / 2 + 5)}" font-family="Calibri, sans-serif" font-size="14.67" fill="${item.noData ? (item.picked || look.rest[0][0] !== "#c0c0c0" ? "#a6a6a6" : "#808080") : text}">${esc(item.text)}</text>`);
	}
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><defs>${defs.join("")}<clipPath id="c"><rect width="${w}" height="${h}"/></clipPath></defs><g clip-path="url(#c)">${out.join("")}</g></svg>`;
}

// ---------- timelines (Insert › Timeline): a strip of years, quarters, months or days, the picked span shaded ----------

export interface TimelineData {
	caption: string;
	/** 0 years, 1 quarters, 2 months, 3 days: the periods the strip shows. */
	level: number;
	/** The dates the strip runs over, and the span picked (none: all periods). */
	bounds: { start: Date; end: Date };
	picked: { start: Date; end: Date } | null;
	showHeader: boolean;
	showSelectionLabel: boolean;
	showTimeLevel: boolean;
	/** The date the file has it scrolled to. */
	scroll?: Date;
	/** The timeline cache's name, so a click can filter its pivot tables. */
	cache?: string;
}

const LEVELS = ["YEARS", "QUARTERS", "MONTHS", "DAYS"];
const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const MONTHS_UP = MONTHS.map((m) => m.toUpperCase());

/** "2024-03-01T00:00:00" as a date in UTC (Excel's dates have no time zone). */
function isoDate(s: string | null): Date | null {
	const m = s ? /^(\d{4})-(\d{2})-(\d{2})/.exec(s) : null;
	return m ? new Date(Date.UTC(+m[1]!, +m[2]! - 1, +m[3]!)) : null;
}

/** What a timeline named `name` shows; null when its parts can't be found. */
export async function readTimeline(zip: JSZip, name: string, parseXml: ParseXml): Promise<TimelineData | null> {
	const all = (await partsUnder(zip, /^xl\/timelines\/[^/]+\.xml$/i, parseXml)).flatMap((d) => els(d, "timeline")), timeline = all.find((t) => t.getAttribute("name") === name);
	if (!timeline) return null;
	const cacheName = timeline.getAttribute("cache");
	const cache = (await partsUnder(zip, /^xl\/timelineCaches\/[^/]+\.xml$/i, parseXml)).map((d) => d.documentElement).find((c) => c.getAttribute("name") === cacheName);
	const state = cache ? els(cache, "state")[0] : undefined;
	// The strip's end is the day after its last. A pick's end is its last day itself, but Ingot 0.3.1 and before saved the
	// day after, a first of the month where every pick of whole months ends on a last. A timeline of days can pick any day,
	// for the others of its dates too.
	const days = all.some((t) => t.getAttribute("cache") === cacheName && t.getAttribute("level") === "3");
	const range = (el: Element | undefined, pick = false) => {
		const start = isoDate(el?.getAttribute("startDate") ?? null), end = isoDate(el?.getAttribute("endDate") ?? null);
		return start && end ? { start, end: end > start && (!pick || (!days && start.getUTCDate() === 1 && end.getUTCDate() === 1)) ? new Date(end.getTime() - 86_400_000) : end } : null;
	};
	const bounds = range(state ? els(state, "bounds")[0] : undefined);
	if (!bounds) return null;
	const flag = (n: string) => timeline.getAttribute(n) !== "0" && timeline.getAttribute(n) !== "false";
	return {
		caption: timeline.getAttribute("caption") ?? name,
		level: Math.min(3, Math.max(0, Number(timeline.getAttribute("level") ?? 2))),
		bounds,
		// A span is picked when the cache's filter is set (an unfiltered timeline may still keep its last selection).
		picked: state && (state.getAttribute("filterType") ?? "unknown") !== "unknown" ? range(els(state, "selection")[0], true) : null,
		showHeader: flag("showHeader"), showSelectionLabel: flag("showSelectionLabel"), showTimeLevel: flag("showTimeLevel"),
		...(isoDate(timeline.getAttribute("scrollPosition")) ? { scroll: isoDate(timeline.getAttribute("scrollPosition"))! } : {}),
		...(cacheName ? { cache: cacheName } : {}),
	};
}

const DAY = 86_400_000;

/** A period of a timeline's strip: its first and last day, its label, and the group (a year, or a day's month) it's under. */
export interface Period { start: Date; end: Date; label: string; group: string }

/** The month a timeline's first quarter or month starts in. */
const firstMonth = (t: TimelineData) => t.bounds.start.getUTCMonth() - (t.level === 1 ? t.bounds.start.getUTCMonth() % 3 : 0);

/** Which of a timeline's periods a date is in, counted from 0 (below it before the strip starts). */
function periodOf(t: TimelineData, d: Date): number {
	if (t.level === 3) return Math.floor((d.getTime() - t.bounds.start.getTime()) / DAY);
	const years = d.getUTCFullYear() - t.bounds.start.getUTCFullYear();
	return t.level === 0 ? years : Math.floor((years * 12 + d.getUTCMonth() - firstMonth(t)) / (t.level === 1 ? 3 : 1));
}

/** How many periods a timeline runs over. Years of days are thousands, so only those in view are ever made. */
export const periodCount = (t: TimelineData): number => Math.max(0, periodOf(t, t.bounds.end) + 1);

/** A timeline's periods from the `first`, `count` of them: all of them unless told. */
export function timelinePeriods(t: TimelineData, first = 0, count = Infinity): Period[] {
	const out: Period[] = [], y0 = t.bounds.start.getUTCFullYear(), end = Math.min(periodCount(t), first + count);
	for (let i = first; i < end; i++) {
		if (t.level === 3) {
			const d = new Date(t.bounds.start.getTime() + i * DAY);
			out.push({ start: d, end: d, label: String(d.getUTCDate()), group: `${MONTHS_UP[d.getUTCMonth()]} ${d.getUTCFullYear()}` });
			continue;
		}
		const step = [12, 3, 1][t.level]!, m = (t.level === 0 ? 0 : firstMonth(t)) + i * step;
		const d = new Date(Date.UTC(y0, m, 1)), last = new Date(Date.UTC(y0, m + step, 1) - DAY), year = String(d.getUTCFullYear());
		out.push(t.level === 0 ? { start: d, end: last, label: year, group: "" } : { start: d, end: last, label: t.level === 1 ? `Q${d.getUTCMonth() / 3 + 1}` : MONTHS_UP[d.getUTCMonth()]!, group: year });
	}
	return out;
}

/** How much of a timeline w wide is in view: how many periods there are, how many fit and how wide each is, and the
 *  first shown: `first` when given, else where the file scrolled it to, or the picked dates when that wouldn't show them. */
export function timelineWindow(t: TimelineData, w: number, first?: number): { count: number; fit: number; cell: number; first: number } {
	const room = w - 16, count = periodCount(t), cell = Math.max(28, Math.min(60, room / Math.max(1, count)));
	const fit = Math.max(1, Math.floor((room + 0.5) / cell)), clamp = (n: number) => Math.max(0, Math.min(n, count - fit));
	let at = clamp(first ?? (t.scroll ? periodOf(t, t.scroll) : 0));
	if (first === undefined && t.picked && (periodOf(t, t.picked.start) >= at + fit || periodOf(t, t.picked.end) < at)) at = clamp(periodOf(t, t.picked.start));
	return { count, fit, cell, first: at };
}

/** How far down a timeline its strip of bars starts. */
const stripTop = (t: TimelineData) => 8 + (t.showHeader ? 22 : 0) + (t.showSelectionLabel || t.showTimeLevel ? 22 : 0) + 16;

/** Where a timeline w wide puts the bar (with its label below) of each period in view. */
export function timelineLayout(t: TimelineData, w: number, first?: number): { period: Period; x: number; y: number; w: number; h: number }[] {
	const v = timelineWindow(t, w, first);
	return timelinePeriods(t, v.first, v.fit).map((period, i) => ({ period, x: 8 + i * v.cell, y: stripTop(t), w: v.cell, h: 14 + 20 }));
}

/** A timeline drawn w by h: its image, its periods in view as buttons (a click picks that period), and when more of them
 *  than fit, where the bar that scrolls it goes: under the strip, if there's room. */
export function timelineView(t: TimelineData, w: number, h: number, accent?: string, first?: number): { svg: string; buttons: { text: string; picked: boolean; x: number; y: number; w: number; h: number; start: string; end: string }[]; bar: { y: number; h: number; first: number; last: number; page: number } | null } {
	const day = (d: Date) => d.toISOString().slice(0, 10), v = timelineWindow(t, w, first), y = stripTop(t) + 36;
	const buttons = timelineLayout(t, w, v.first).map(({ period: p, ...at }) => ({ text: t.level === 3 ? timelineLabel({ ...t, picked: p }) : p.label, picked: !t.picked || (p.end >= t.picked.start && p.start <= t.picked.end), ...at, start: day(p.start), end: day(p.end) }));
	return { svg: timelineSvg(t, w, h, accent, v.first), buttons, bar: v.count > v.fit && h - y >= 22 ? { y, h: Math.min(34, h - y - 2), first: v.first, last: v.count - v.fit, page: v.fit } : null };
}

/** "Mar 2024 - Jun 2024", or "All Periods", as the timeline's heading says what's picked. */
export function timelineLabel(t: TimelineData): string {
	if (!t.picked) return "All Periods";
	const { start, end } = t.picked;
	const f = (d: Date) => (t.level === 0 ? String(d.getUTCFullYear()) : t.level === 1 ? `Q${Math.floor(d.getUTCMonth() / 3) + 1} ${d.getUTCFullYear()}` : t.level === 2 ? `${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}` : `${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`);
	return f(start) === f(end) ? f(start) : `${f(start)} - ${f(end)}`;
}

/** A timeline drawn w by h in Excel's default style, from the period `first`. */
export function timelineSvg(t: TimelineData, w: number, h: number, accent = "4472C4", first?: number): string {
	const out: string[] = [`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#ffffff" stroke="#d9d9d9"/>`];
	const pad = 8, r = (n: number) => Math.round(n * 100) / 100;
	const text = (x: number, y: number, s: string, size: number, color: string, anchor = "start", weight = "normal") =>
		`<text x="${r(x)}" y="${r(y)}" text-anchor="${anchor}" font-family="Calibri, sans-serif" font-size="${size}" font-weight="${weight}" fill="${color}">${esc(s)}</text>`;
	let y = pad;
	if (t.showHeader) { out.push(text(pad, y + 13, t.caption, 14.67, "#000000")); y += 22; }
	if (t.showSelectionLabel || t.showTimeLevel) {
		if (t.showSelectionLabel) out.push(text(pad, y + 12, timelineLabel(t), 12, "#404040"));
		if (t.showTimeLevel) out.push(text(w - pad, y + 12, `${LEVELS[t.level]} ▾`, 10.67, `#${accent}`, "end"));
		y += 22;
	}
	const groupY = y + 10, barY = y + 16, barH = 14, labelY = barY + barH + 14;
	let lastGroup = "";
	timelineLayout(t, w, first).forEach(({ period: p, x, w: cellW }, i, bars) => {
		if (p.group && p.group !== lastGroup) {
			// Left out where the next one starts before it would end.
			const next = bars.slice(i).find((b) => b.period.group !== p.group);
			if (!next || next.x - x >= p.group.length * 6.5) out.push(text(x + 2, groupY, p.group, 10.67, "#595959"));
			lastGroup = p.group;
		}
		const on = !t.picked || (p.end >= t.picked.start && p.start <= t.picked.end);
		out.push(`<rect x="${r(x + 1)}" y="${r(barY)}" width="${r(cellW - 2)}" height="${barH}" fill="${on ? `#${accent}` : "#d9d9d9"}"/>`);
		out.push(text(x + cellW / 2, labelY, p.label, 10.67, "#595959", "middle"));
	});
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><defs><clipPath id="c"><rect width="${w}" height="${h}"/></clipPath></defs><g clip-path="url(#c)">${out.join("")}</g></svg>`;
}
