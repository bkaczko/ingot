// Slicers (Insert › Slicer): a box of buttons, one per value of a pivot table's or table's column, the picked ones
// shaded. Drawn as Excel's default slicer style from the slicer's cache: a pivot slicer's values come from the pivot
// cache, a table slicer's from the table's column and its filter. Clicking a table slicer's button filters the table;
// clicking a pivot table's keeps its picked items and refreshes it.
import type JSZip from "jszip";
import { hiddenBy } from "./filter";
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
	/** A table's slicer: the table, the sheet it's on and the sheet column the slicer filters, so a click can filter it. */
	table?: { name: string; sheet: string; col: number };
	/** A pivot table's slicer: its slicer cache's name, so a click can filter the pivot tables it's connected to. */
	pivot?: string;
}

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
		const seen = new Map<string, boolean>();
		const own = sheet.autoFilters?.find((f) => f.table === table.name), filter = own?.columns.get(abs);
		// Rows the table's other columns filter out; when that can't be worked out here, whichever are hidden.
		let hidden = sheet.hiddenRows;
		try {
			if (own) hidden = new Set(hiddenBy(sheet, { ...own, columns: new Map([...own.columns].filter(([c]) => c !== abs)) }, workbook.date1904).hide);
		} catch {
			// a filter by colour or icon, or one Ingot doesn't know
		}
		for (let r = +m[2]! + table.headerRows; r <= +m[4]! - table.totalsRows; r++) {
			const cell = sheet.cells.get(`${letters(abs)}${r}`);
			const text = cell?.text ?? "";
			const key = text === "" ? "(blank)" : text;
			// A value is shown with data when a row holding it isn't hidden by another filter.
			seen.set(key, (seen.get(key) ?? false) || !hidden?.has(r));
		}
		const picked = (v: string) => !filter || (!("values" in filter) ? true : v === "(blank)" ? filter.blank : filter.values.some((x) => x.toLowerCase() === v.toLowerCase()));
		const sorted = [...seen.keys()].sort((a, b) => (a === "(blank)" ? 1 : b === "(blank)" ? -1 : Number(a) - Number(b) || a.localeCompare(b)));
		if (tableCache.getAttribute("sortOrder") === "descending") sorted.reverse();
		// Values with no data go last, unless the slicer keeps them in their place or doesn't tell them apart.
		const cross = tableCache.getAttribute("crossFilter") ?? "showItemsWithDataAtTop";
		items = sorted.map((text) => ({ text, picked: picked(text), noData: cross !== "none" && !seen.get(text) }));
		if (cross === "showItemsWithDataAtTop") items = [...items.filter((i) => !i.noData), ...items.filter((i) => i.noData)];
	} else return null;
	// No item picked means none is filtered out.
	if (!items.some((i) => i.picked)) items = items.map((i) => ({ ...i, picked: true }));
	return {
		caption: slicer.getAttribute("caption") ?? name,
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
	const bw = (w - 2 * pad - (s.columns - 1) * gap) / s.columns, bh = s.rowHeight;
	const out: { item: SlicerItem; x: number; y: number; w: number; h: number }[] = [];
	s.items.forEach((item, i) => {
		const x = pad + (i % s.columns) * (bw + gap), y = top + Math.floor(i / s.columns) * (bh + gap);
		if (y + bh <= h - 2) out.push({ item, x, y, w: bw, h: bh });
	});
	return out;
}

/** A slicer drawn w by h in Excel's default style, with the theme's accent for picked buttons. */
export function slicerSvg(s: SlicerData, w: number, h: number, accent = "4472C4"): string {
	const out: string[] = [`<rect x="0.5" y="0.5" width="${w - 1}" height="${h - 1}" fill="#ffffff" stroke="#d9d9d9"/>`];
	const pad = 8;
	if (s.showCaption) out.push(`<text x="${pad}" y="${pad + 13}" font-family="Calibri, sans-serif" font-size="14.67" fill="#000000">${esc(s.caption)}</text>`);
	const tint = (hex: string, t: number) => `#${[0, 2, 4].map((i) => Math.round(parseInt(hex.slice(i, i + 2), 16) + (255 - parseInt(hex.slice(i, i + 2), 16)) * t).toString(16).padStart(2, "0")).join("")}`;
	const pickedFill = tint(accent, 0.6), pickedLine = tint(accent, 0.4);
	const r = (n: number) => Math.round(n * 100) / 100;
	for (const { item, x, y: top, w: bw, h: bh } of slicerLayout(s, w, h)) {
		const fill = item.picked ? (item.noData ? "#e0e0e0" : pickedFill) : "#ffffff";
		const stroke = item.picked ? (item.noData ? "#c0c0c0" : pickedLine) : "#d9d9d9";
		const color = item.noData ? "#a6a6a6" : item.picked ? "#000000" : "#595959";
		out.push(`<rect x="${r(x)}" y="${r(top)}" width="${r(bw)}" height="${r(bh)}" rx="2" fill="${fill}" stroke="${stroke}"/>`);
		out.push(`<text x="${r(x + bw / 2)}" y="${r(top + bh / 2 + 5)}" text-anchor="middle" font-family="Calibri, sans-serif" font-size="14.67" fill="${color}">${esc(item.text)}</text>`);
	}
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><defs><clipPath id="c"><rect width="${w}" height="${h}"/></clipPath></defs><g clip-path="url(#c)">${out.join("")}</g></svg>`;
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
	const timeline = (await partsUnder(zip, /^xl\/timelines\/[^/]+\.xml$/i, parseXml)).flatMap((d) => els(d, "timeline")).find((t) => t.getAttribute("name") === name);
	if (!timeline) return null;
	const cacheName = timeline.getAttribute("cache");
	const cache = (await partsUnder(zip, /^xl\/timelineCaches\/[^/]+\.xml$/i, parseXml)).map((d) => d.documentElement).find((c) => c.getAttribute("name") === cacheName);
	const state = cache ? els(cache, "state")[0] : undefined;
	// The strip's end is the day after its last. A pick's end is its last day itself, but Ingot 0.3.1 and before saved the
	// day after, a first of the month where every pick of whole months ends on a last.
	const range = (el: Element | undefined, pick = false) => {
		const start = isoDate(el?.getAttribute("startDate") ?? null), end = isoDate(el?.getAttribute("endDate") ?? null);
		return start && end ? { start, end: end > start && (!pick || (timeline.getAttribute("level") !== "3" && end.getUTCDate() === 1)) ? new Date(end.getTime() - 86_400_000) : end } : null;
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
		...(cacheName ? { cache: cacheName } : {}),
	};
}

/** Where a timeline drawn w by h puts each period's bar (with its label below); those that don't fit aren't drawn. */
export function timelineLayout(t: TimelineData, w: number, _h: number): { period: ReturnType<typeof timelinePeriods>[number]; x: number; y: number; w: number; h: number }[] {
	const pad = 8;
	const y = pad + (t.showHeader ? 22 : 0) + (t.showSelectionLabel || t.showTimeLevel ? 22 : 0);
	const periods = timelinePeriods(t);
	const cellW = Math.max(28, Math.min(60, (w - 2 * pad) / Math.max(1, periods.length)));
	return periods.map((period, i) => ({ period, x: pad + i * cellW, y: y + 16, w: cellW, h: 14 + 20 })).filter((b) => b.x + b.w <= w - pad + 0.5);
}

/** The periods a timeline's strip shows: each one's first day, its label, and the group (a year) it's under. */
export function timelinePeriods(t: TimelineData): { start: Date; end: Date; label: string; group: string }[] {
	const out: { start: Date; end: Date; label: string; group: string }[] = [];
	const y0 = t.bounds.start.getUTCFullYear(), y1 = t.bounds.end.getUTCFullYear();
	const day = 86_400_000;
	if (t.level === 0) for (let y = y0; y <= y1; y++) out.push({ start: new Date(Date.UTC(y, 0, 1)), end: new Date(Date.UTC(y + 1, 0, 1) - day), label: String(y), group: "" });
	else if (t.level === 1 || t.level === 2) {
		const step = t.level === 1 ? 3 : 1;
		const m0 = t.level === 1 ? t.bounds.start.getUTCMonth() - (t.bounds.start.getUTCMonth() % 3) : t.bounds.start.getUTCMonth();
		for (let d = new Date(Date.UTC(y0, m0, 1)); d <= t.bounds.end; d = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + step, 1))) {
			const end = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + step, 1) - day);
			out.push({ start: d, end, label: t.level === 1 ? `Q${d.getUTCMonth() / 3 + 1}` : MONTHS_UP[d.getUTCMonth()]!, group: String(d.getUTCFullYear()) });
		}
	} else {
		for (let d = new Date(t.bounds.start); d <= t.bounds.end && out.length < 400; d = new Date(d.getTime() + day)) {
			out.push({ start: d, end: d, label: String(d.getUTCDate()), group: `${MONTHS_UP[d.getUTCMonth()]} ${d.getUTCFullYear()}` });
		}
	}
	return out;
}

/** "Mar 2024 - Jun 2024", or "All Periods", as the timeline's heading says what's picked. */
export function timelineLabel(t: TimelineData): string {
	if (!t.picked) return "All Periods";
	const { start, end } = t.picked;
	const f = (d: Date) => (t.level === 0 ? String(d.getUTCFullYear()) : t.level === 1 ? `Q${Math.floor(d.getUTCMonth() / 3) + 1} ${d.getUTCFullYear()}` : t.level === 2 ? `${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}` : `${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]} ${d.getUTCFullYear()}`);
	return f(start) === f(end) ? f(start) : `${f(start)} - ${f(end)}`;
}

/** A timeline drawn w by h in Excel's default style. */
export function timelineSvg(t: TimelineData, w: number, h: number, accent = "4472C4"): string {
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
	timelineLayout(t, w, h).forEach(({ period: p, x, w: cellW }) => {
		if (p.group && p.group !== lastGroup) { out.push(text(x + 2, groupY, p.group, 10.67, "#595959")); lastGroup = p.group; }
		const on = !t.picked || (p.end >= t.picked.start && p.start <= t.picked.end);
		out.push(`<rect x="${r(x + 1)}" y="${r(barY)}" width="${r(cellW - 2)}" height="${barH}" fill="${on ? `#${accent}` : "#d9d9d9"}"/>`);
		out.push(text(x + cellW / 2, labelY, p.label, 10.67, "#595959", "middle"));
	});
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><defs><clipPath id="c"><rect width="${w}" height="${h}"/></clipPath></defs><g clip-path="url(#c)">${out.join("")}</g></svg>`;
}
