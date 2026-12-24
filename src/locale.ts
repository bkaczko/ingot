// Formulas, numbers and dates the way another country's Excel has them: =SUMME(1,5;2) for =SUM(1.5,2), 25.12.2026 for
// 12/25/2026. Ingot keeps everything in English underneath, as Excel's files do; only what's typed and what's shown
// changes.

import { LOCALE_NAMES } from "./locale-names";
import { MORE_NAMES } from "./locale-more";
import { typedValue } from "./typed";

export type LocaleId = "en-US" | "en-GB" | "de" | "fr" | "it" | "es";

export interface Locale {
	id: LocaleId;
	/** Language of function names, TRUE and FALSE, and error values. */
	lang: "en" | "de" | "fr" | "it" | "es";
	decimal: "." | ",";
	/** Between a function's arguments. */
	sep: "," | ";";
	/** Between thousands. */
	group: string;
	/** Dates are typed day first (25/12/2026), with this between the parts. */
	dayFirst: boolean;
	dateSep: "/" | ".";
}

export const LOCALES: Record<LocaleId, Locale> = {
	"en-US": { id: "en-US", lang: "en", decimal: ".", sep: ",", group: ",", dayFirst: false, dateSep: "/" },
	"en-GB": { id: "en-GB", lang: "en", decimal: ".", sep: ",", group: ",", dayFirst: true, dateSep: "/" },
	de: { id: "de", lang: "de", decimal: ",", sep: ";", group: ".", dayFirst: true, dateSep: "." },
	fr: { id: "fr", lang: "fr", decimal: ",", sep: ";", group: "\u00a0", dayFirst: true, dateSep: "/" },
	it: { id: "it", lang: "it", decimal: ",", sep: ";", group: ".", dayFirst: true, dateSep: "/" },
	es: { id: "es", lang: "es", decimal: ",", sep: ";", group: ".", dayFirst: true, dateSep: "/" },
};

/** The choices, as the setting lists them. */
export const LOCALE_LABELS: [LocaleId, string][] = [
	["en-US", "English (US): =SUM(1.5,2), 12/25/2026"],
	["en-GB", "English (UK): =SUM(1.5,2), 25/12/2026"],
	["de", "Deutsch: =SUMME(1,5;2), 25.12.2026"],
	["fr", "Français: =SOMME(1,5;2), 25/12/2026"],
	["it", "Italiano: =SOMMA(1,5;2), 25/12/2026"],
	["es", "Español: =SUMA(1,5;2), 25/12/2026"],
];

export const isLocaleId = (s: unknown): s is LocaleId => typeof s === "string" && s in LOCALES;

/** Whether a locale reads and writes everything as Ingot keeps it. */
export const isPlain = (loc: Locale): boolean => loc.id === "en-US";

const tables = new Map<string, { toLocal: Map<string, string>; toEnglish: Map<string, string>; words: Map<string, string>; wordsBack: Map<string, string> }>();

function table(lang: string) {
	let t = tables.get(lang);
	if (!t) {
		const names = LOCALE_NAMES[lang] ?? { fns: {}, words: {} };
		const fns = Object.entries({ ...names.fns, ...MORE_NAMES[lang] }), words = Object.entries(names.words);
		t = {
			toLocal: new Map(fns),
			toEnglish: new Map(fns.map(([en, local]) => [local.toUpperCase(), en])),
			words: new Map(words),
			wordsBack: new Map(words.map(([en, local]) => [local.toUpperCase(), en])),
		};
		tables.set(lang, t);
	}
	return t;
}

const NAME_CHAR = /[\p{L}\p{N}_.\\$]/u;

/**
 * A formula (without its "=") from one way of writing to the other: function names, TRUE and FALSE, error values, the
 * decimal point and the separator between arguments. Text in quotes, sheet names in quotes, table columns in brackets
 * and array constants in braces are left as they are. `names`, in lower case, are the workbook's own: one spelled like the
 * language's TRUE or FALSE (Vero in Italian) is the name, and TRUE stays TRUE.
 */
function translate(f: string, loc: Locale, toLocal: boolean, names?: ReadonlySet<string>): string {
	const t = table(loc.lang);
	const fns = toLocal ? t.toLocal : t.toEnglish, words = toLocal ? t.words : t.wordsBack;
	const [fromDec, toDec] = toLocal ? [".", loc.decimal] : [loc.decimal, "."];
	const [fromSep, toSep] = toLocal ? [",", loc.sep] : [loc.sep, ","];
	let out = "";
	let i = 0;
	const copyQuoted = (q: string) => {
		let j = i + 1;
		while (j < f.length) {
			if (f[j] === q) {
				if (f[j + 1] === q) j += 2;
				else break;
			} else j++;
		}
		out += f.slice(i, j + 1);
		i = j + 1;
	};
	const copyNested = (open: string, close: string) => {
		let depth = 0, j = i;
		for (; j < f.length; j++) {
			if (f[j] === open) depth++;
			else if (f[j] === close && --depth === 0) break;
		}
		out += f.slice(i, j + 1);
		i = j + 1;
	};
	while (i < f.length) {
		const ch = f[i]!;
		const prev = out[out.length - 1] ?? "";
		if (ch === "\"" || ch === "'") copyQuoted(ch);
		else if (ch === "[") copyNested("[", "]");
		else if (ch === "{") copyNested("{", "}");
		else if (ch === "#") {
			const rest = f.slice(i).toUpperCase();
			let hit = "";
			for (const w of words.keys()) if (w.startsWith("#") && rest.startsWith(w.toUpperCase()) && w.length > hit.length) hit = w;
			if (hit) {
				out += words.get(hit)!;
				i += hit.length;
			} else {
				out += ch;
				i++;
			}
		} else if (/\d/.test(ch) || (ch === fromDec && /\d/.test(f[i + 1] ?? "") && !NAME_CHAR.test(prev))) {
			if (NAME_CHAR.test(prev) && !/[$]/.test(prev)) {
				// Digits inside a name (A1, Q3): part of it.
				out += ch;
				i++;
				continue;
			}
			const m = new RegExp(`^\\d*(?:${fromDec === "." ? "\\." : ","}\\d+)?(?:[eE][+-]?\\d+)?`).exec(f.slice(i))![0] || ch;
			out += m.replace(fromDec, toDec);
			i += m.length;
		} else if (/[\p{L}_\\]/u.test(ch)) {
			let j = i;
			while (j < f.length && NAME_CHAR.test(f[j]!)) j++;
			const name = f.slice(i, j), up = name.toUpperCase();
			const next = f[j] ?? "";
			if (next === "(" && fns.has(up)) out += fns.get(up)!;
			else if (next !== "(" && next !== "!" && next !== "[" && words.has(up) && !names?.has((toLocal ? words.get(up)! : up).toLowerCase())) out += words.get(up)!;
			else out += name;
			i = j;
		} else if (ch === fromSep && fromSep !== toSep) {
			out += toSep;
			i++;
		} else {
			out += ch;
			i++;
		}
	}
	return out;
}

/** A formula as Ingot keeps it (=SUM(1.5,2)), as typed in the locale (=SUMME(1,5;2)). */
export function localFormula(formula: string, loc: Locale, names?: ReadonlySet<string>): string {
	return isPlain(loc) || loc.lang === "en" && loc.decimal === "." ? formula : translate(formula, loc, true, names);
}

/** A formula typed in the locale, as Ingot keeps it. */
export function englishFormula(formula: string, loc: Locale, names?: ReadonlySet<string>): string {
	return isPlain(loc) || loc.lang === "en" && loc.decimal === "." ? formula : translate(formula, loc, false, names);
}

/** What a cell's editor holds, as Ingot makes it ("=SUM(1.5,2)", "1.5", "2026-03-31"), in the locale. */
export function localInput(text: string, loc: Locale, names?: ReadonlySet<string>): string {
	if (isPlain(loc)) return text;
	if (text.startsWith("=")) return `=${localFormula(text.slice(1), loc, names)}`;
	if (loc.decimal !== "." && /^-?\d+\.\d+(?:E[+-]?\d+)?%?$/i.test(text)) return text.replace(".", loc.decimal);
	if (loc.lang !== "en" && /^(TRUE|FALSE)$/.test(text)) return table(loc.lang).words.get(text) ?? text;
	return text;
}

/** What's typed in a cell in the locale, as Ingot reads typing ("1,5" is 1.5 in German; "25.12.2026" is a date). */
export function englishInput(text: string, loc: Locale, names?: ReadonlySet<string>): string {
	if (isPlain(loc)) return text;
	const s = text.trim();
	if (s.startsWith("=") && s.length > 1) return `=${englishFormula(s.slice(1), loc, names)}`;
	if (s.startsWith("'")) return text;
	if (loc.lang !== "en") {
		const word = table(loc.lang).wordsBack.get(s.toUpperCase());
		if (word === "TRUE" || word === "FALSE") return word;
	}
	const read = (loc.decimal === "." ? null : amount(s, loc)) ?? dayFirst(s, loc) ?? wordDate(s, loc);
	if (read !== null) return read;
	// What this locale can't read as a number or date, but US English could (1/13/2026 in the UK, 12.50 in Germany), stays
	// text. A year first, a month's name, a time and a fraction ("1 1/2") mean the same everywhere.
	if (/^\d{4}[-/]|\p{L}{3}|^\d+:|^[+-]?\d+ \d+\/\d+$/u.test(s)) return text;
	const us = typedValue(text);
	return typeof us.value === "number" && (loc.decimal !== "." || (us.numFmt && /[dy]/.test(us.numFmt))) ? `'${s}` : text;
}

/** A number in the locale, with the sign, brackets, currency or % it's typed with ("1.500,00 €", "(1,5)", "12,5 %"); null if it isn't one. */
function amount(s: string, loc: Locale): string | null {
	const m = /^([^\d,]*)([\d,][\d.,\s]*?(?:[eE][+-]?\d+)?)([^\d.,]*)$/.exec(s);
	if (!m) return null;
	const group = loc.group === "\u00a0" ? "[\\u00a0\\u202f ]" : `\\${loc.group}`;
	const n = new RegExp(`^(\\d{1,3}(?:${group}\\d{3})+|\\d+)?(?:,(\\d+))?([eE][+-]?\\d+)?$`).exec(m[2]!);
	if (!n || (!n[1] && !n[2])) return null;
	const out = `${m[1]}${(n[1] ?? "0").replace(new RegExp(group, "g"), "")}${n[2] ? `.${n[2]}` : ""}${n[3] ?? ""}${m[3]}`;
	// Anything else in front or after ("1,5 kg") makes it text, kept as typed.
	return typeof typedValue(out).value === "number" ? out : null;
}

const TIME = String.raw`(\s+\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d+)?)?(?:\s*[AaPp][Mm])?)?`;

/** A year as typed: two digits are 2000-2029 or 1930-1999, as in Excel; this year when there's none. */
const fullYear = (y: string | undefined) => (!y ? new Date().getFullYear() : y.length > 2 ? Number(y) : Number(y) + (Number(y) < 30 ? 2000 : 1900));

/** The date as 2026-12-25, with its time; null when there's no such day. */
function isoDate(y: number, mo: number, d: number, time = ""): string | null {
	const at = new Date(Date.UTC(y, mo - 1, d));
	return at.getUTCMonth() === mo - 1 && at.getUTCDate() === d ? `${y}-${String(mo).padStart(2, "0")}-${String(d).padStart(2, "0")}${time.replace(",", ".")}` : null;
}

/** A date typed day first: 25.12.2026, 25/12/26, 25-12 or 12/2026, with a time after if there is one; null for anything else. */
function dayFirst(s: string, loc: Locale): string | null {
	if (!loc.dayFirst) return null;
	// 5.12 is a number in the UK, and a date only where dates are written with dots.
	const sep = loc.dateSep === "." ? "[-/.]" : "[-/]";
	const m = new RegExp(`^(\\d{1,2})(${sep})(\\d{1,2})(?:\\2(\\d{2}|\\d{4}))?${loc.dateSep === "." ? "\\.?" : ""}${TIME}$`).exec(s);
	if (m) {
		const [, d = "", , mo = "", y, time] = m;
		const iso = isoDate(fullYear(y), Number(mo), Number(d), time);
		// Without a year it keeps the short look Excel gives it ("25-Dec").
		return iso && !y && !time ? `${mo}/${d}` : iso;
	}
	const my = new RegExp(`^(\\d{1,2})${sep}(\\d{4})$`).exec(s);
	return my && Number(my[1]) >= 1 && Number(my[1]) <= 12 ? `${my[1]}/${my[2]}` : null;
}

const EN_MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december"];
const months = new Map<string, string[]>();
const bare = (w: string) => w.normalize("NFD").replace(/\p{M}|\./gu, "").toLowerCase();

/** A month by its name in the locale or in English, or three letters or more of it that no other month starts with; 0 if it isn't one. */
function monthOf(word: string, loc: Locale): number {
	const w = bare(word);
	if (w.length < 3) return 0;
	let own = months.get(loc.id);
	if (!own) months.set(loc.id, (own = monthNames(loc.id, "long").map(bare)));
	for (const list of [own, EN_MONTHS]) {
		const hits = list.flatMap((n, i) => (n.startsWith(w) ? [i + 1] : []));
		if (hits.length === 1) return hits[0]!;
	}
	return 0;
}

/** A date with its month's name in the locale ("5. Dez 2026", "5 déc", "Mai 2026"), or in English with a time after; null for anything else. */
function wordDate(s: string, loc: Locale): string | null {
	const m = new RegExp(`^(?:(\\d{1,2})(?:\\. ?|[ /-])(\\p{L}+)\\.?(?:[ /-](\\d{4}|\\d{2}))?|(\\p{L}+)\\.?[ /-](\\d{1,2})(?:, (\\d{4}|\\d{2}))?|(\\p{L}+)\\.?[ /-](\\d{4}))${TIME}$`, "u").exec(s);
	const mo = m ? monthOf((m[2] ?? m[4] ?? m[7])!, loc) : 0;
	if (!m || !mo) return null;
	const en = EN_MONTHS[mo - 1]!.slice(0, 3), time = m[9];
	if (m[7]) return time ? null : `${en} ${m[8]}`;
	const d = m[1] ?? m[5]!, y = m[3] ?? m[6];
	const iso = isoDate(fullYear(y), mo, Number(d), time);
	// A time makes it a whole date, shown year first, as English (US)'s month-first look would mislead here.
	return iso && !time ? `${d}-${en}${y ? `-${y}` : ""}` : iso;
}

const monthNames = (tag: string, style: "long" | "short") => Array.from({ length: 12 }, (_, m) => new Intl.DateTimeFormat(tag, { month: style, timeZone: "UTC" }).format(Date.UTC(2021, m, 15)));

/** How numbers and dates look in the locale, for number formats. */
export function numberStyle(loc: Locale): { decimal: string; group: string; months: string[]; shortMonths: string[]; days: string[]; shortDays: string[]; words: Record<string, string> } | null {
	if (isPlain(loc) || loc.lang === "en") return null;
	const tag = loc.id;
	// 3 January 2021 was a Sunday.
	const day = (style: "long" | "short") => Array.from({ length: 7 }, (_, d) => new Intl.DateTimeFormat(tag, { weekday: style, timeZone: "UTC" }).format(Date.UTC(2021, 0, 3 + d)));
	return { decimal: loc.decimal, group: loc.group, months: monthNames(tag, "long"), shortMonths: monthNames(tag, "short"), days: day("long"), shortDays: day("short"), words: LOCALE_NAMES[loc.lang]?.words ?? {} };
}
