// A sheet's headers and footers, from Excel's codes (`&L`, `&P`, `&"Arial,Bold"`, …), drawn on each printed page.
import type { HeaderFooter } from "./xlsx";

/** What a header or footer's codes stand for: &A the sheet, &F the file, &Z its folder, &D and &T now. */
export interface PrintNames {
	sheet: string;
	file: string;
	folder: string;
	date: string;
	time: string;
}

/** How a run of a header's text looks: each code changes it from there on, as in Excel. */
export interface HeaderStyle {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	size?: number;
	font?: string;
	color?: string;
}

/** Text, the page number (&P, &P+1), the number of pages (&N) or the part's picture (&G), each with its look. */
export type HeaderRun =
	| { text: string; style: HeaderStyle }
	| { field: "page" | "pages"; offset: number; style: HeaderStyle }
	| { picture: true; style: HeaderStyle };

export interface HeaderPart {
	runs: HeaderRun[];
}

export type HeaderParts = { left?: HeaderPart; center?: HeaderPart; right?: HeaderPart };

/** One header or footer's text split into its left, centre and right parts. */
export function headerParts(code: string, names: PrintNames): HeaderParts {
	const parts: Record<"left" | "center" | "right", HeaderPart> = { left: { runs: [] }, center: { runs: [] }, right: { runs: [] } };
	let at: HeaderPart = parts.center;
	// Each section starts plain.
	let style: HeaderStyle = {};
	let text = "";
	const flush = () => {
		if (text) at.runs.push({ text, style: { ...style } });
		text = "";
	};
	const restyle = (change: HeaderStyle) => {
		flush();
		style = { ...style, ...change };
	};
	for (let i = 0; i < code.length; i++) {
		const ch = code[i]!;
		if (ch !== "&") {
			text += ch;
			continue;
		}
		const next = code[i + 1] ?? "";
		i++;
		if (next === "&") text += "&";
		else if (next === "L" || next === "C" || next === "R") {
			flush();
			at = next === "L" ? parts.left : next === "C" ? parts.center : parts.right;
			style = {};
		} else if (next === "P" || next === "N") {
			flush();
			// &P+2 or &P-1: the page number moved on or back.
			const shift = next === "P" ? /^[+-]\d+/.exec(code.slice(i + 1)) : null;
			if (shift) i += shift[0].length;
			at.runs.push({ field: next === "P" ? "page" : "pages", offset: shift ? Number(shift[0]) : 0, style: { ...style } });
		} else if (next === "G") {
			flush();
			at.runs.push({ picture: true, style: { ...style } });
		} else if (next === "A") text += names.sheet;
		else if (next === "F") text += names.file;
		else if (next === "Z") text += names.folder;
		else if (next === "D") text += names.date;
		else if (next === "T") text += names.time;
		else if (next === "B") restyle({ bold: !style.bold });
		else if (next === "I") restyle({ italic: !style.italic });
		else if (next === "U" || next === "E") restyle({ underline: !style.underline });
		else if (next === "S") restyle({ strike: !style.strike });
		else if (next === '"') {
			const end = code.indexOf('"', i + 1);
			const spec = code.slice(i + 1, end < 0 ? code.length : end);
			i = end < 0 ? code.length : end;
			const [font, kind = ""] = spec.split(",");
			const change: HeaderStyle = {};
			if (font && font !== "-") change.font = font;
			if (/bold/i.test(kind)) change.bold = true;
			if (/italic|oblique/i.test(kind)) change.italic = true;
			if (/regular/i.test(kind)) change.bold = change.italic = false;
			restyle(change);
		} else if (/\d/.test(next)) {
			const m = /^\d+/.exec(code.slice(i))!;
			restyle({ size: Number(m[0]) });
			i += m[0].length - 1;
		} else if (next === "K") {
			// &KRRGGBB, or a theme colour (&K01+033), which prints in the text's usual colour.
			const rgb = /^[0-9A-Fa-f]{6}/.exec(code.slice(i + 1));
			const theme = /^\d\d[+-]\d{3}/.exec(code.slice(i + 1));
			if (rgb) restyle({ color: `#${rgb[0]}` });
			else if (theme) restyle({ color: undefined });
			i += rgb || theme ? 6 : 0;
		}
		// &X, &Y, &O, &H and anything else change nothing that prints.
	}
	flush();
	const out: HeaderParts = {};
	for (const k of ["left", "center", "right"] as const) if (parts[k].runs.length) out[k] = parts[k];
	return out;
}

/**
 * The header and footer for a page (counted from 1): the first page's or the even pages' own when the sheet has them,
 * otherwise the odd pages', with the key its pictures are kept under (`CH`, `LFFIRST`, …). Odd and even go by the
 * number printed on the page.
 */
export function headerFor(hf: HeaderFooter, page: number, number = page): { header?: string; footer?: string; suffix: string } {
	if (page === 1 && hf.first) return { ...hf.first, suffix: "FIRST" };
	if (number % 2 === 0 && hf.even) return { ...hf.even, suffix: "EVEN" };
	return { ...hf.odd, suffix: "" };
}

/** A header or footer part's runs, with the page number and count filled in: text, or where its picture goes. */
export function partRuns(part: HeaderPart, page: number, pages: number): ({ text: string; style: HeaderStyle } | { picture: true; style: HeaderStyle })[] {
	const out: ({ text: string; style: HeaderStyle } | { picture: true; style: HeaderStyle })[] = [];
	for (const r of part.runs) {
		if ("picture" in r) {
			out.push(r);
			continue;
		}
		const text = "text" in r ? r.text : String((r.field === "page" ? page : pages) + r.offset);
		const last = out.at(-1);
		if (last && "text" in last && JSON.stringify(last.style) === JSON.stringify(r.style)) last.text += text;
		else out.push({ text, style: r.style });
	}
	return out;
}

/** Paper as Excel numbers its sizes, in inches; Letter for one that isn't here. */
export function paperSize(paper: number | undefined, landscape: boolean | undefined): [width: number, height: number] {
	const PAPER: Record<number, [number, number]> = {
		1: [8.5, 11], 2: [8.5, 11], 3: [11, 17], 4: [17, 11], 5: [8.5, 14], 6: [5.5, 8.5], 7: [7.25, 10.5], 8: [11.69, 16.54], 9: [8.27, 11.69], 10: [8.27, 11.69],
		11: [5.83, 8.27], 12: [10.12, 14.33], 13: [7.17, 10.12], 14: [8.5, 13], 15: [8.46, 10.83], 16: [10, 14], 17: [11, 17], 18: [8.5, 11], 19: [3.88, 8.88], 20: [4.13, 9.5],
		27: [4.33, 8.66], 28: [6.38, 9.02], 34: [6.93, 9.84], 37: [3.88, 7.5], 41: [8.5, 13], 66: [16.54, 23.39], 70: [4.13, 5.83],
	};
	const [w, h] = PAPER[paper ?? 1] ?? PAPER[1]!;
	return landscape ? [h, w] : [w, h];
}

/**
 * What prints of a number `need` pixels wide in `room`: never part of it, which would read as another number. One
 * without a format (`general`) loses decimals first, then goes scientific, as Excel's does; the rest is ####.
 * `narrower` is how much narrower the workbook's own font is than the one there is to print with: a number that would
 * have fitted in that is made smaller (`size`) instead.
 */
export function fitNumber(text: string, need: number, room: number, value?: number, general = false, narrower = 1): { text: string; size?: number } {
	const each = need / Math.max(1, text.length);
	const fit = (t: string, w: number) => (w <= room ? { text: t } : w * narrower <= room ? { text: t, size: room / w } : null);
	const whole = fit(text, need);
	if (whole) return whole;
	if (general && value !== undefined) {
		const shown = (t: string) => fit(text.includes(",") ? t.replace(".", ",") : t, t.length * each);
		const decimals = /[.,](\d+)$/.exec(text)?.[1]?.length ?? 0;
		for (let d = decimals - 1; d >= 0; d--) {
			const t = value.toFixed(d);
			const ok = Number(t) !== 0 && shown(t);
			if (ok) return ok;
		}
		for (let d = 5; d >= 0; d--) {
			const ok = shown(value.toExponential(d).toUpperCase().replace(/E([+-])(\d)$/, "E$10$2"));
			if (ok) return ok;
		}
	}
	return { text: "#".repeat(Math.max(1, Math.floor(room / Math.max(1, each)))) };
}

/**
 * How far text `need` pixels wide runs out of a cell with `room` for it, over the empty cells beside it (`before` and
 * `after`, in pixels): the pixels to each side, and where in all that the text starts. Null when it fits, or can't.
 */
export function spill(need: number, room: number, align: "left" | "center" | "right" | undefined, before: number, after: number): { left: number; right: number; start: number } | null {
	const over = need - room;
	if (over <= 0) return null;
	const wants = align === "right" ? [over, 0] : align === "center" ? [over / 2, over / 2] : [0, over];
	const left = Math.min(wants[0]!, before), right = Math.min(wants[1]!, after);
	return left || right ? { left, right, start: left - wants[0]! } : null;
}

/**
 * The parts of text that print on one page: `from` to `to` is where it runs across the sheet, in pixels, `lefts` where
 * a column starts and `cols` the page's columns. Columns side by side on the page make one part, drawn in the first of
 * them it reaches (`home`, its own column, where that's on the page), from `x` pixels past where that column starts and
 * `skip` pixels into the text's run.
 */
export function pieces(from: number, to: number, home: number, cols: number[], left: (c: number) => number, width: (c: number) => number): { col: number; x: number; width: number; skip: number }[] {
	const out: { col: number; x: number; width: number; skip: number }[] = [];
	for (let i = 0; i < cols.length;) {
		let j = i + 1;
		// The next column on the sheet, past any hidden ones, starts where this one ends.
		while (j < cols.length && cols[j]! > cols[j - 1]! && left(cols[j]!) === left(cols[j - 1]!) + width(cols[j - 1]!)) j++;
		const run = cols.slice(i, j);
		const a = Math.max(from, left(run[0]!)), b = Math.min(to, left(run.at(-1)!) + width(run.at(-1)!));
		const col = run.includes(home) ? home : run.find((c) => left(c) + width(c) > a);
		if (b > a && col !== undefined) out.push({ col, x: a - left(col), width: b - a, skip: a - from });
		i = j;
	}
	return out;
}
