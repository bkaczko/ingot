// What typing something into a cell means: "12" is a number, "2026-03-31" a date, "+1 555 123 4567" text. And the other
// way round, what to put in the text box when a cell is edited, so that leaving it as it is means the same value.
import { csvCell } from "./csv";
import { fromFileFormula } from "./file-formula";
import { formatNumberPlain, isDateFormat } from "./format";
import type { Cell, CellValue } from "./xlsx";

export interface TypedContext {
	/** In a .csv file, which holds only text: what's typed is saved exactly as typed. */
	csv?: boolean;
	/** The cell is formatted as Text. */
	text?: boolean;
	/** The cell is formatted as a fraction: "1/2" is a half there, not a date. */
	fraction?: boolean;
	/** The cell is formatted as a percentage: "50" is 50% there. */
	percent?: boolean;
	/** The workbook counts days from 1904. */
	date1904?: boolean;
	/** Today, for a date typed without its year ("Jan 5"); the clock's when not given. */
	today?: Date;
}

export interface Typed {
	value: CellValue;
	/** The number to calculate with, when the value is saved as the text it was typed as ("1.50" in a .csv file). */
	calc?: CellValue;
	/** `value` is an error value, like #N/A. */
	error?: boolean;
	/** The number format that shows it as typed, for a cell that has none yet. */
	numFmt?: string;
}

/** Days from 1900's day 0 to 1904's. */
const DAYS_1904 = 1462;

/** A value as typed. Formulas ("=...") aren't handled here. */
export function typedValue(input: string, ctx: TypedContext = {}): Typed {
	const s = input.trim();
	if (s === "") return { value: null };
	if (ctx.csv) {
		const c = csvCell(s);
		if (c?.kind !== "number") return { value: input };
		return c.decimals ? { value: s, calc: c.value } : { value: c.value };
	}
	// A leading apostrophe means "keep this as text", as in Excel.
	if (s.startsWith("'")) return { value: input.trimStart().slice(1) };
	if (ctx.text) return { value: input };
	if (/^(true|false)$/i.test(s)) return { value: s.toLowerCase() === "true" };
	if (/^#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)$/i.test(s)) return { value: s.toUpperCase(), error: true };
	const n = number(s) ?? negative(s);
	// As Excel has it: 50 is 50% and 0.5 is too, so only what's 1 or more is taken for the number before the sign.
	if (n && ctx.percent && !/[%$€£¥]/.test(s) && typeof n.value === "number" && Math.abs(n.value) >= 1) return { value: Number((n.value / 100).toPrecision(15)) };
	return n ?? fraction(s) ?? (ctx.fraction ? division(s) : null) ?? date(s, !!ctx.date1904) ?? worded(s, !!ctx.date1904, (ctx.today ?? new Date()).getFullYear()) ?? { value: input };
}

function number(s: string): Typed | null {
	const m = /^([+-]?)((?:[$€£¥]\s?)?)([+-]?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)([eE][+-]?\d+)?(\s?%|\s?€|)$/.exec(s);
	if (!m || (m[1] && m[3]) || (m[2] && m[6])) return null;
	const digits = m[4]!.replace(/,/g, "");
	// Spreadsheet numbers keep 15 digits: a longer whole number (a card or account number) would lose the rest.
	if (/^\d{16,}$/.test(digits) && !Number.isSafeInteger(Number(digits))) return null;
	let n = Number(digits + (m[5] ?? ""));
	if (!Number.isFinite(n)) return null;
	if (m[1] === "-" || m[3] === "-") n = -n;
	if (m[6]!.trim() !== "%") return { value: n };
	return { value: Number((n / 100).toPrecision(15)), numFmt: digits.includes(".") ? "0.00%" : "0%" };
}

/** A number in brackets is negative, as in accounts: "(100)", "($1,000)", "$(100)", "-(100)". */
function negative(s: string): Typed | null {
	const m = /^(-?)(\$?)\(\s*([^()]*?)\s*\)$/.exec(s);
	if (!m || (m[1] && m[2]) || /^[+-]/.test(m[3]!)) return null;
	const n = number(m[2] + m[3]!);
	return n && typeof n.value === "number" ? { ...n, value: -n.value } : null;
}

/** A whole number and a fraction, "1 1/2" or "0 3/16", as Excel takes them; "1/2" on its own is a date. */
function fraction(s: string): Typed | null {
	const m = /^([+-]?)(\d+) (\d+)\/(\d{1,2})$/.exec(s);
	if (!m || Number(m[4]) === 0) return null;
	const n = Number(m[2]) + Number(m[3]) / Number(m[4]);
	return { value: m[1] === "-" ? -n : n, numFmt: m[4]!.length > 1 ? "# ??/??" : "# ?/?" };
}

/** "1/2" where fractions are shown, as Excel reads it in a cell formatted as one. */
function division(s: string): Typed | null {
	const m = /^([+-]?)(\d+)\/(\d+)$/.exec(s);
	if (!m || Number(m[3]) === 0) return null;
	const n = Number(m[2]) / Number(m[3]);
	return { value: m[1] === "-" ? -n : n };
}

/** Whether a number format shows fractions ("# ?/?", "# ??/16"). */
export const isFractionFormat = (fmt = "General"): boolean => !isDateFormat(fmt) && /[#?0]\s*\/\s*[?#\d]/.test(fmt.replace(/"[^"]*"|\\./g, ""));

/** Whether a number format shows percentages. */
export const isPercentFormat = (fmt = "General"): boolean => !isDateFormat(fmt) && fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "").includes("%");

const MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];

/** A month by its name or the first three letters or more of it ("Jan", "Sept"), as Excel reads them; 0 if it isn't one. */
function month(w: string): number {
	const l = w.toLowerCase();
	return l.length < 3 ? 0 : MONTHS.findIndex((m) => m.startsWith(l)) + 1;
}

/** Excel's day number for a date, or null if there's no such day or it's before the workbook's calendar starts. */
function serialOf(y: number, mo: number, d: number, date1904: boolean): number | null {
	const ms = Date.UTC(y, mo - 1, d);
	const back = new Date(ms);
	if (y < 1900 || y > 9999 || back.getUTCFullYear() !== y || back.getUTCMonth() !== mo - 1 || back.getUTCDate() !== d) return null;
	let serial = (ms - Date.UTC(1899, 11, 30)) / 86400000;
	if (serial < 61) serial -= 1; // Excel's calendar has a 29 February 1900
	if (date1904) serial -= DAYS_1904;
	return serial < (date1904 ? 0 : 1) ? null : serial;
}

/** A year as typed: two digits are 2000-2029 or 1930-1999, as in Excel. */
const fullYear = (t: string) => (t.length <= 2 ? Number(t) + (Number(t) < 30 ? 2000 : 1900) : Number(t));

/**
 * A month and a number as Excel reads them ("Jan 5", "1/2", "Jan 2026", "2/30"): a day of this year when there's such a
 * day, otherwise the first of the month in that year.
 */
function monthAnd(mo: number, n: string, date1904: boolean, year: number): Typed | null {
	if (n.length === 3 || n.length > 4) return null;
	const day = n.length <= 2 ? serialOf(year, mo, Number(n), date1904) : null;
	if (day !== null) return { value: day, numFmt: "d-mmm" };
	const first = serialOf(fullYear(n), mo, 1, date1904);
	return first === null ? null : { value: first, numFmt: "mmm-yy" };
}

const WORD_DATE = new RegExp(String.raw`^(?:([A-Za-z]+)([ /-])(\d{1,4})|(\d{1,2})([ /-])([A-Za-z]+)|([A-Za-z]+) (\d{1,2}), (\d{4}|\d{2})|(\d{1,2})([ /-])([A-Za-z]+)\11(\d{4}|\d{2})|(\d{1,2})[/-](\d{1,4}))(?: (\d{1,4}):(\d{2})(?::(\d{2}(?:\.\d+)?))?(?:\s*([AaPp])[Mm])?)?$`);

/** Dates Excel reads that name the month ("Jan 5", "5-Jan-26", "January 5, 2026") or leave out the year ("1/2"). */
function worded(s: string, date1904: boolean, year: number): Typed | null {
	const m = WORD_DATE.exec(s);
	if (!m) return null;
	let d: Typed | null = null;
	if (m[1] !== undefined) d = month(m[1]) ? monthAnd(month(m[1]), m[3]!, date1904, year) : null;
	else if (m[4] !== undefined) d = month(m[6]!) ? withFmt(serialOf(year, month(m[6]!), Number(m[4]), date1904), "d-mmm") : null;
	else if (m[7] !== undefined) d = month(m[7]) ? withFmt(serialOf(fullYear(m[9]!), month(m[7]), Number(m[8]), date1904), "d-mmm-yy") : null;
	else if (m[10] !== undefined) d = month(m[12]!) ? withFmt(serialOf(fullYear(m[13]!), month(m[12]!), Number(m[10]), date1904), "d-mmm-yy") : null;
	else {
		const mo = Number(m[14]);
		d = mo >= 1 && mo <= 12 ? monthAnd(mo, m[15]!, date1904, year) : null;
	}
	if (!d || m[16] === undefined) return d;
	const t = time(m.slice(16, 20), true);
	return t === null ? null : { value: (d.value as number) + t, numFmt: m[18] ? "m/d/yyyy h:mm:ss" : "m/d/yyyy h:mm" };
}

const withFmt = (v: number | null, numFmt: string): Typed | null => (v === null ? null : { value: v, numFmt });

const TIME = String.raw`(\d{1,4}):(\d{2})(?::(\d{2}(?:\.\d+)?))?(?:\s*([AaPp])[Mm])?`;
const DATE_TIME = new RegExp(String.raw`^(?:(\d{4})([-/])(\d{1,2})\2(\d{1,2})|(\d{1,2})/(\d{1,2})/(\d{4}|\d{1,2})|(\d{1,2})-(\d{1,2})-(\d{4}))(?:[ T]${TIME})?$`);
const ONLY_TIME = new RegExp(`^${TIME}$`);

function date(s: string, date1904: boolean): Typed | null {
	const only = ONLY_TIME.exec(s);
	if (only) {
		const t = time(only.slice(1, 5), false);
		return t === null ? null : { value: t, numFmt: t >= 1 ? "[h]:mm:ss" : `${only[3] ? "h:mm:ss" : "h:mm"}${only[4] ? " AM/PM" : ""}` };
	}
	// "5 PM", but not "5PM", which Excel keeps as text.
	const hour = /^(\d{1,2}) +([ap])m?$/i.exec(s), at = hour && time([hour[1], "0", undefined, hour[2]], true);
	if (at !== null) return { value: at, numFmt: "h:mm AM/PM" };
	const m = DATE_TIME.exec(s);
	if (!m) return null;
	let [y, mo, d] = m[1] ? [Number(m[1]), Number(m[3]), Number(m[4])] : m[7] ? [Number(m[7]), Number(m[5]), Number(m[6])] : [Number(m[10]), Number(m[8]), Number(m[9])];
	if (m[7] !== undefined && m[7].length <= 2) y += y < 30 ? 2000 : 1900;
	const ms = Date.UTC(y, mo - 1, d);
	const back = new Date(ms);
	if (back.getUTCFullYear() !== y || back.getUTCMonth() !== mo - 1 || back.getUTCDate() !== d) return null;
	let serial = (ms - Date.UTC(1899, 11, 30)) / 86400000;
	if (serial < 61) serial -= 1; // Excel's calendar has a 29 February 1900
	if (date1904) serial -= DAYS_1904;
	if (serial < (date1904 ? 0 : 1)) return null;
	if (m[11] === undefined) return { value: serial, numFmt: "yyyy-mm-dd" };
	const t = time(m.slice(11, 15), true);
	return t === null ? null : { value: serial + t, numFmt: m[13] ? "yyyy-mm-dd h:mm:ss" : "yyyy-mm-dd h:mm" };
}

/** A time as a fraction of a day; on its own it can run past 24 hours ("36:00"). */
function time([hh, mm, ss, half]: (string | undefined)[], ofDay: boolean): number | null {
	let h = Number(hh);
	const m = Number(mm), s = Number(ss ?? 0);
	if (m > 59 || s >= 60) return null;
	if (half) {
		if (h < 1 || h > 12) return null;
		h = (h % 12) + (half.toLowerCase() === "p" ? 12 : 0);
	} else if (ofDay && h > 23) return null;
	return (h * 3600 + m * 60 + s) / 86400;
}

/** What goes in the text box when a cell is edited: its formula, or its value in a form that reads back as the same value. */
export function editText(cell: Cell | undefined, fmt = "General", ctx: TypedContext = {}): string {
	if (!cell) return "";
	if (cell.formula) return `=${fromFileFormula(cell.formula)}`;
	const v = cell.value;
	if (v === null) return "";
	if (typeof v === "boolean") return v ? "TRUE" : "FALSE";
	if (typeof v === "number") {
		if (ctx.csv) return fmt === "General" ? String(v) : formatNumberPlain(v, fmt, !!ctx.date1904);
		const shown = isDateFormat(fmt) ? dateText(v, fmt, !!ctx.date1904) : null;
		// Dates and times are numbers underneath; editing "2026-03-31" is friendlier than 46112.
		if (shown !== null) return shown;
		const percent = Number((v * 100).toPrecision(15)), size = Math.abs(percent);
		// Too small or large to write out with a % after it.
		return isPercentFormat(fmt) && (size === 0 || (size >= 1e-6 && size < 1e21)) ? `${percent}%` : String(v);
	}
	if (ctx.csv || cell.error) return v;
	// Text that would turn into something else when typed ("007", "=x") shows the apostrophe that keeps it text.
	return v.trim().startsWith("=") || typedValue(v, ctx).value !== v ? `'${v}` : v;
}

function dateText(v: number, fmt: string, date1904: boolean): string | null {
	if (v < 0) return null;
	const pad = (n: number) => String(n).padStart(2, "0");
	const bare = fmt.replace(/"[^"]*"/g, "").replace(/\\./g, "");
	const hours = /\[[hms]+\]/i.test(bare) || (v < 1 && !/[yd]/i.test(bare.replace(/\[[^\]]*\]/g, "")));
	let secs = Math.round(v * 86400);
	let out = "";
	if (!hours) {
		const days = Math.floor(secs / 86400);
		secs -= days * 86400;
		let day = days + (date1904 ? DAYS_1904 : 0);
		if (day < 61) day += 1;
		const d = new Date(Date.UTC(1899, 11, 30) + day * 86400000);
		out = `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`;
	}
	if (hours || secs) {
		const s = secs % 60;
		out += `${out ? " " : ""}${out ? pad(Math.floor(secs / 3600)) : Math.floor(secs / 3600)}:${pad(Math.floor(secs / 60) % 60)}${s ? `:${pad(s)}` : ""}`;
	}
	// Only when nothing is lost: a date outside the calendar, or a fraction of a second, is edited as its number.
	const back = typedValue(out, { date1904 }).value;
	return typeof back === "number" && Math.abs(back - v) < 1e-7 ? out : null;
}
