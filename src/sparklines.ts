// Sparklines (Insert › Sparklines): the little line, column and win/loss charts Excel draws inside a cell, read from
// the sheet's x14:sparklineGroups and drawn as SVG from the cells they show, as those change.
import type { ParseXml, Sheet } from "./xlsx";
import { argbCss, fragment, sections } from "./cond";

export interface SparklineGroup {
	type: "line" | "column" | "stacked";
	colors: { series: string; negative: string; markers: string; first: string; last: string; high: string; low: string; axis: string };
	show: { markers: boolean; first: boolean; last: boolean; high: boolean; low: boolean; negative: boolean; axis: boolean };
	/** Line width in points. */
	weight: number;
	/** How gaps show: as gaps, as zero, or joined across. */
	empty: "gap" | "zero" | "span";
	min: { type: "individual" | "group" | "custom"; value?: number };
	max: { type: "individual" | "group" | "custom"; value?: number };
	rightToLeft: boolean;
	/** Draws what's in hidden rows and columns too, which Excel leaves out unless told. */
	showHidden?: boolean;
	/** Each sparkline: the cell it's drawn in, and the cells it shows ("Sheet1!B2:G2"). */
	lines: { cell: string; data: string }[];
}

const truthy = (v: string | null) => v === "1" || v === "true";

/** The sparkline groups in a sheet's XML. */
export function readSparklines(xml: string, parseXml: ParseXml, theme: string[]): SparklineGroup[] {
	if (!/sparklineGroup\b/.test(xml)) return [];
	const out: SparklineGroup[] = [];
	for (const block of sections(xml, "sparklineGroups")) {
		const root = fragment(parseXml, block, "sparklineGroups");
		if (!root) continue;
		for (const g of Array.from(root.getElementsByTagNameNS("*", "sparklineGroup"))) {
			const color = (name: string, def: string) => {
				const el = Array.from(g.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === name);
				return el ? argbCss(el, theme) : def;
			};
			const series = color("colorSeries", "#376092");
			const type = g.getAttribute("type");
			const minType = g.getAttribute("minAxisType") ?? "individual", maxType = g.getAttribute("maxAxisType") ?? "individual";
			const lines = Array.from(g.getElementsByTagNameNS("*", "sparkline")).map((s) => ({
				data: Array.from(s.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "f")?.textContent?.trim() ?? "",
				cell: Array.from(s.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "sqref")?.textContent?.trim() ?? "",
			})).filter((l) => l.data && l.cell);
			if (!lines.length) continue;
			out.push({
				type: type === "column" ? "column" : type === "stacked" ? "stacked" : "line",
				colors: {
					series, negative: color("colorNegative", "#d00000"), markers: color("colorMarkers", series), first: color("colorFirst", series),
					last: color("colorLast", series), high: color("colorHigh", series), low: color("colorLow", series), axis: color("colorAxis", "#000000"),
				},
				show: {
					markers: truthy(g.getAttribute("markers")), first: truthy(g.getAttribute("first")), last: truthy(g.getAttribute("last")),
					high: truthy(g.getAttribute("high")), low: truthy(g.getAttribute("low")), negative: truthy(g.getAttribute("negative")), axis: truthy(g.getAttribute("displayXAxis")),
				},
				weight: Number(g.getAttribute("lineWeight") ?? 0.75),
				// Excel leaves the setting out for zero, and writes "gap" when it's gaps.
				empty: g.getAttribute("displayEmptyCellsAs") === "gap" ? "gap" : g.getAttribute("displayEmptyCellsAs") === "span" ? "span" : "zero",
				min: { type: minType === "custom" ? "custom" : minType === "group" ? "group" : "individual", ...(g.getAttribute("manualMin") ? { value: Number(g.getAttribute("manualMin")) } : {}) },
				max: { type: maxType === "custom" ? "custom" : maxType === "group" ? "group" : "individual", ...(g.getAttribute("manualMax") ? { value: Number(g.getAttribute("manualMax")) } : {}) },
				rightToLeft: truthy(g.getAttribute("rightToLeft")),
				...(truthy(g.getAttribute("displayHidden")) ? { showHidden: true } : {}),
				lines,
			});
		}
	}
	return out;
}

/** The numbers a sparkline shows, in order (null for an empty or non-number cell), from its range in the workbook. Those
 *  in hidden rows and columns are left out, as in Excel, unless `showHidden`. */
export function sparklineValues(data: string, sheets: Sheet[], here: Sheet, showHidden = false): (number | null)[] {
	const bang = data.lastIndexOf("!");
	const name = bang >= 0 ? data.slice(0, bang).replace(/^'(.*)'$/, "$1").replace(/''/g, "'") : here.name;
	const sheet = sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
	const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(bang >= 0 ? data.slice(bang + 1) : data);
	if (!sheet || !m) return [];
	const col = (s: string) => [...s.toUpperCase()].reduce((x, ch) => x * 26 + ch.charCodeAt(0) - 64, 0);
	const letters = (n: number) => { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
	const r1 = +m[2]!, c1 = col(m[1]!), r2 = m[3] ? +m[4]! : r1, c2 = m[3] ? col(m[3]) : c1;
	const out: (number | null)[] = [];
	// A row of cells, or a column.
	for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
		if (!showHidden && sheet.hiddenRows?.has(r)) continue;
		for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++) {
			if (!showHidden && sheet.hiddenCols?.has(c)) continue;
			const v = sheet.cells.get(`${letters(c)}${r}`)?.value;
			out.push(typeof v === "number" ? v : null);
		}
	}
	return out;
}

/** A sparkline as an SVG picture w by h: `scale` is the low and high the group's axis settings give, if any. */
export function sparklineSvg(g: SparklineGroup, values: (number | null)[], w: number, h: number, scale?: { min?: number; max?: number }): string {
	const vals = g.rightToLeft ? [...values].reverse() : values;
	const nums = vals.map((v) => (v === null && g.empty === "zero" ? 0 : v));
	const present = nums.filter((v): v is number => v !== null);
	const pad = 2;
	const box = `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}">`;
	if (!present.length) return `${box}</svg>`;
	let lo = scale?.min ?? present.reduce((a, b) => Math.min(a, b), Infinity), hi = scale?.max ?? present.reduce((a, b) => Math.max(a, b), -Infinity);
	if (g.type === "column") { lo = Math.min(lo, 0); hi = Math.max(hi, 0); }
	if (g.type === "stacked") { lo = -1; hi = 1; }
	if (hi === lo) { hi += 1; lo -= 1; }
	const n = nums.length;
	const y = (v: number) => pad + (h - 2 * pad) * (1 - (v - lo) / (hi - lo));
	const r = (v: number) => Math.round(v * 100) / 100;
	const parts: string[] = [];
	const hiV = present.reduce((a, b) => Math.max(a, b), -Infinity), loV = present.reduce((a, b) => Math.min(a, b), Infinity);
	const leftI = nums.findIndex((v) => v !== null), rightI = n - 1 - [...nums].reverse().findIndex((v) => v !== null);
	const [firstI, lastI] = g.rightToLeft ? [rightI, leftI] : [leftI, rightI];
	const special = (v: number, i: number, normal: string) =>
		g.show.high && v === hiV ? g.colors.high : g.show.low && v === loV ? g.colors.low : g.show.first && i === firstI ? g.colors.first : g.show.last && i === lastI ? g.colors.last : g.show.negative && v < 0 ? g.colors.negative : normal;
	if (g.type === "line") {
		const x = (i: number) => (n === 1 ? w / 2 : pad + ((w - 2 * pad) * i) / (n - 1));
		let d = "";
		let pen = false;
		nums.forEach((v, i) => {
			if (v === null) { if (g.empty === "gap") pen = false; return; }
			d += `${pen ? "L" : "M"}${r(x(i))},${r(y(v))}`;
			pen = true;
		});
		if (g.show.axis && lo < 0 && hi > 0) parts.push(`<line x1="0" x2="${w}" y1="${r(y(0))}" y2="${r(y(0))}" stroke="${g.colors.axis}" stroke-width="0.75"/>`);
		parts.push(`<path d="${d}" fill="none" stroke="${g.colors.series}" stroke-width="${r(Math.max(0.5, g.weight * 4 / 3))}" stroke-linejoin="round" stroke-linecap="round"/>`);
		nums.forEach((v, i) => {
			if (v === null) return;
			const c = special(v, i, g.show.markers ? g.colors.markers : "");
			if (c) parts.push(`<circle cx="${r(x(i))}" cy="${r(y(v))}" r="${r(Math.max(1.5, g.weight * 1.6))}" fill="${c}"/>`);
		});
	} else {
		const slot = (w - 2 * pad) / n, bw = Math.max(1, slot * 0.8);
		const base = g.type === "stacked" ? h / 2 : y(Math.min(Math.max(0, lo), hi));
		nums.forEach((v, i) => {
			if (v === null || (g.type === "stacked" && v === 0)) return;
			const top = g.type === "stacked" ? (v > 0 ? pad : h / 2) : Math.min(y(v), base);
			const height = g.type === "stacked" ? h / 2 - pad : Math.max(1, Math.abs(y(v) - base));
			const c = special(v, i, v < 0 && (g.type === "stacked" || g.show.negative) ? g.colors.negative : g.colors.series);
			parts.push(`<rect x="${r(pad + slot * i + (slot - bw) / 2)}" y="${r(top)}" width="${r(bw)}" height="${r(height)}" fill="${c}"/>`);
		});
		if (g.show.axis) parts.push(`<line x1="0" x2="${w}" y1="${r(base)}" y2="${r(base)}" stroke="${g.colors.axis}" stroke-width="0.75"/>`);
	}
	return `${box}${parts.join("")}</svg>`;
}

/** The low and high a group's axis settings fix for every sparkline in it ("group" or "custom"), if they do. */
export function groupScale(g: SparklineGroup, all: (number | null)[][]): { min?: number; max?: number } {
	const nums = all.flat().filter((v): v is number => v !== null);
	const out: { min?: number; max?: number } = {};
	if (g.min.type === "custom" && g.min.value !== undefined) out.min = g.min.value;
	else if (g.min.type === "group" && nums.length) out.min = nums.reduce((a, b) => Math.min(a, b));
	if (g.max.type === "custom" && g.max.value !== undefined) out.max = g.max.value;
	else if (g.max.type === "group" && nums.length) out.max = nums.reduce((a, b) => Math.max(a, b));
	return out;
}
