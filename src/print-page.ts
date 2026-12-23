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
