// How a number looks in a cell, from its Excel number format: digits and literal text, thousands, percent, fractions,
// scientific, conditions and sections, dates and times. "General" for the rest.

/** How numbers, dates and TRUE and FALSE look in the locale chosen in Ingot's settings; null for English (US). */
export interface NumberStyle {
	decimal: string;
	group: string;
	months: string[];
	shortMonths: string[];
	days: string[];
	shortDays: string[];
	/** TRUE, FALSE and error values in the locale's language. */
	words: Record<string, string>;
}

let style: NumberStyle | null = null;

export function setNumberStyle(s: NumberStyle | null): void {
	style = s;
}

/** As formatNumber, the US English way whatever the locale: for a CSV file's cells, which are edited as the file has them. */
export function formatNumberPlain(n: number, code: string, date1904 = false): string {
	const was = style;
	style = null;
	try {
		return formatNumber(n, code, date1904);
	} finally {
		style = was;
	}
}

/** TRUE or FALSE, as a cell shows it. */
export function boolText(v: boolean): string {
	const en = v ? "TRUE" : "FALSE";
	return style?.words[en] ?? en;
}

export function formatNumber(n: number, code: string, date1904 = false): string {
	if (!code || /^general$/i.test(code) || code === "@") return general(n);
	const chosen = chooseSection(splitSections(code), n);
	if (!chosen) return "########"; // as Excel, when no section covers the value
	const section = clean(chosen.section);
	const value = chosen.signed ? n : Math.abs(n);
	if (isDateFormat(section)) {
		// Excel's dates run to the end of 9999, and only a workbook counting from 1904 has negative ones.
		if (Math.abs(value) >= 2958466 || (value < 0 && !date1904)) return "########";
		return (value < 0 ? "-" : "") + formatDate(Math.abs(value), section, date1904);
	}
	return formatPlain(value, section);
}

/** What's wrong with a number format code, as Excel would refuse it, or null. */
export function formatCodeError(code: string): string | null {
	if (!code.trim()) return "Type a format, like #,##0.00 or 0.0%.";
	if (code.length > 255) return "A format can be at most 255 characters long.";
	let quoted = false, bracket = false, sections = 1;
	for (let i = 0; i < code.length; i++) {
		const ch = code[i]!;
		if (ch === "\\" && !quoted) { i++; continue; }
		if (ch === "\"") quoted = !quoted;
		else if (quoted) continue;
		else if (ch === "[") { if (bracket) return "A [ is opened twice."; bracket = true; }
		else if (ch === "]") { if (!bracket) return "There's a ] with no [ before it."; bracket = false; }
		else if (ch === ";" && !bracket) sections++;
	}
	if (quoted) return "A quotation mark isn't closed.";
	if (bracket) return "A [ isn't closed.";
	if (sections > 4) return "A format has at most four parts, split by ;.";
	try {
		formatNumber(1234.5, code);
		formatNumber(-1234.5, code);
		formatNumber(0, code);
	} catch {
		return "Ingot can't read that format.";
	}
	return null;
}

function general(n: number): string {
	if (Number.isInteger(n) && Math.abs(n) < 1e21) return String(n);
	const s = Number(n.toPrecision(11)).toString();
	const out = s.length > 11 && Math.abs(n) >= 1e11 ? n.toExponential(5).toUpperCase() : s;
	return style ? out.replace(".", style.decimal) : out;
}

function splitSections(code: string): string[] {
	const out: string[] = [];
	let cur = "";
	let quoted = false;
	for (let i = 0; i < code.length; i++) {
		const ch = code[i];
		if (ch === "\"") quoted = !quoted;
		if (ch === "\\" && !quoted && i + 1 < code.length) { cur += ch + code[++i]; continue; }
		if (ch === ";" && !quoted) { out.push(cur); cur = ""; continue; }
		cur += ch;
	}
	out.push(cur);
	return out;
}

const CONDITION = /\[(<=|>=|<>|<|>|=)\s*(-?[\d.]+(?:E[+-]?\d+)?)\]/i;

/** The section of a format that a number uses, and whether the number keeps its minus sign there. Null when none does. */
function chooseSection(all: string[], n: number): { section: string; signed: boolean } | null {
	// The fourth section, or a last one with an @, is for text.
	const sections = all.slice(0, 3);
	if (sections.length > 1 && stripLiterals(sections[sections.length - 1]!).includes("@")) sections.pop();
	const conditions = sections.map((s) => CONDITION.exec(s));
	if (conditions.some(Boolean)) {
		for (const [i, section] of sections.entries()) {
			const c = conditions[i];
			if (!c) {
				// The section for negative numbers, when it's the first that has no condition of its own.
				if (i === 1 && sections.length > 2 && n >= 0) continue;
				return { section, signed: true };
			}
			const to = Number(c[2]);
			const holds = { "<": n < to, ">": n > to, "<=": n <= to, ">=": n >= to, "=": n === to, "<>": n !== to }[c[1] as "<"];
			// A section only negative numbers reach shows its own sign, as "(5)" does.
			if (holds) return { section, signed: !(c[1]!.startsWith("<") && c[1] !== "<>" && to <= 0) };
		}
		return null;
	}
	if (n < 0 && sections.length > 1) return { section: sections[1]!, signed: false };
	if (n === 0 && sections.length > 2) return { section: sections[2]!, signed: true };
	return { section: sections[0] ?? "General", signed: true };
}

/** A section without its colour and condition, and with "[$$-409]" as the "$" it stands for. */
function clean(section: string): string {
	return section
		.replace(/\[(Red|Black|Blue|Green|White|Yellow|Cyan|Magenta|Color\s*\d+|DBNum\d)\]/gi, "")
		.replace(CONDITION, "")
		.replace(/\[\$([^\]-]*)(-[^\]]*)?\]/g, (_, symbol: string) => (symbol ? `"${symbol}"` : ""));
}

function stripLiterals(s: string): string {
	return s.replace(/"[^"]*"/g, "").replace(/\\./g, "").replace(/[_*]./g, "");
}

/**
 * Whether TEXT with this format shows a date (or time) of its number, so that in a workbook counting days from 1904 the
 * number is a date four years on from 1900's: "date"; a plain number, or a time that runs on past a day ([h]:mm), which
 * read the number as it is: "number"; null when its sections mix the two.
 */
export function formatReads(code: string): "date" | "number" | null {
	if (!code || /^general$/i.test(code) || code === "@") return "number";
	// A section with @ is for text; one of only words ("zero") or nothing doesn't show the number.
	const kinds = new Set(splitSections(code).map(clean).filter((s) => { const bare = stripLiterals(s); return !bare.includes("@") && bare.replace(/\[[^\]]*\]/g, "").trim() !== ""; })
		.map((s) => (!isDateFormat(s) || /\[(h+|m+|s+)\]/i.test(stripLiterals(s)) ? "number" : "date")));
	return kinds.size === 1 ? [...kinds][0]! : kinds.size === 0 ? "number" : null;
}

export function isDateFormat(s: string): boolean {
	const bare = stripLiterals(s);
	if (/\[(h+|m+|s+)\]/i.test(bare)) return true;
	return /[dmyhs]/i.test(bare.replace(/\[[^\]]*\]/g, "").replace(/E[+-]/gi, "").replace(/general/gi, ""));
}

/** `n` (not negative) with `dp` decimals, as Excel shows it: rounded going by the first 15 digits, halves up. */
function fixed(n: number, dp: number): string {
	const [mantissa, exp] = n.toExponential(14).split("e") as [string, string];
	const digits = mantissa.replace(".", "");
	// How many of the 15 digits are shown; the rest round the last one.
	const kept = Number(exp) + 1 + dp;
	let shown = kept >= digits.length ? digits.padEnd(kept, "0") : kept < 0 ? "0" : String(BigInt(digits.slice(0, kept) || "0") + (digits[kept]! >= "5" ? 1n : 0n));
	shown = shown.replace(/^0+(?=\d)/, "").padStart(dp + 1, "0");
	return dp ? `${shown.slice(0, -dp)}.${shown.slice(-dp)}` : shown;
}

/** A piece of a format: text to show as it is, a placeholder for a digit (0, # or ?), or a character that means something. */
type Token = { kind: "text" | "digit" | "mark"; text: string };

function tokens(section: string): Token[] {
	const out: Token[] = [];
	for (let i = 0; i < section.length; i++) {
		const ch = section[i]!;
		if (ch === "\"") {
			const end = section.indexOf("\"", i + 1);
			out.push({ kind: "text", text: section.slice(i + 1, end < 0 ? undefined : end) });
			i = end < 0 ? section.length : end;
		} else if (ch === "\\") out.push({ kind: "text", text: section[++i] ?? "" });
		else if (ch === "_") { i++; out.push({ kind: "text", text: " " }); } // room for a character's width
		else if (ch === "*") i++; // fills the cell with a character
		else if (ch === "[") { const end = section.indexOf("]", i); i = end < 0 ? section.length : end; }
		else if (ch === "@") out.push({ kind: "mark", text: "General" }); // a number where the format only expects text
		else if ("0#?".includes(ch)) out.push({ kind: "digit", text: ch });
		else if (/^general/i.test(section.slice(i))) { out.push({ kind: "mark", text: "General" }); i += 6; }
		else if (/^E[+-]/i.test(section.slice(i))) { out.push({ kind: "mark", text: "E" + section[++i]! }); }
		else if (".,%/".includes(ch)) out.push({ kind: "mark", text: ch });
		else if ("123456789$-+():! &'^~{}<>=".includes(ch) || ch.charCodeAt(0) > 127) out.push({ kind: "text", text: ch });
	}
	return out;
}

const isMark = (t: Token | undefined, text: string) => t?.kind === "mark" && t.text === text;
const digitCount = (ts: Token[]) => ts.filter((t) => t.kind === "digit").length;

function formatPlain(n: number, section: string): string {
	const ts = tokens(section);
	let value = Math.abs(n);
	if (ts.some((t) => isMark(t, "General"))) return sign(n) + ts.map((t) => (t.kind === "mark" ? (t.text === "General" ? general(value) : t.text) : t.text)).join("").trim();
	for (const t of ts) if (isMark(t, "%")) value = Number((value * 100).toPrecision(15));
	const exponent = ts.findIndex((t) => t.kind === "mark" && /^E/.test(t.text));
	const slash = ts.findIndex((t, i) => isMark(t, "/") && digitCount(ts.slice(0, i)) > 0);
	let out: string, shown: boolean;
	if (exponent >= 0) [out, shown] = scientific(value, ts, exponent);
	else if (slash >= 0) [out, shown] = fraction(value, ts, slash);
	else [out, shown] = decimals(value, ts);
	return (shown ? sign(n) : "") + out.trim();
}

const sign = (n: number) => (n < 0 ? "-" : "");

/** Digits put into a format's placeholders, from the right: those left over go in front, and a placeholder without one shows 0, a space or nothing. */
function place(ts: Token[], digits: string, thousands: boolean): string {
	const out: string[] = [];
	let left = digits === "0" ? "" : digits;
	let placed = 0;
	const first = ts.findIndex((t) => t.kind === "digit");
	const comma = () => (thousands && placed && placed % 3 === 0 ? style?.group ?? "," : "");
	for (let i = ts.length - 1; i >= 0; i--) {
		const t = ts[i]!;
		if (t.kind === "text") out.unshift(t.text);
		else if (t.kind === "mark" && t.text !== ",") out.unshift(t.text);
		if (t.kind !== "digit") continue;
		do {
			const d = left ? left[left.length - 1]! : t.text === "0" ? "0" : "";
			if (d) out.unshift(d + comma());
			else if (t.text === "?") out.unshift(" ");
			if (d || t.text === "?") placed++;
			left = left.slice(0, -1);
		} while (i === first && left);
	}
	return out.join("");
}

/** The formatted digits, and whether they came to anything (a minus sign doesn't go in front of 0). */
function decimals(value: number, ts: Token[]): [string, boolean] {
	const point = ts.findIndex((t) => isMark(t, "."));
	const whole = point < 0 ? ts : ts.slice(0, point);
	const frac = point < 0 ? [] : ts.slice(point + 1);
	const lastDigit = whole.map((t) => t.kind).lastIndexOf("digit");
	// A comma between digits is a thousands separator; those after the last one each divide by 1,000.
	const marks = ts.filter((t) => t.kind !== "text");
	for (let i = marks.map((t) => t.kind).lastIndexOf("digit") + 1; i > 0 && isMark(marks[i], ","); i++) value /= 1000;
	if (point >= 0) for (let i = lastDigit + 1; lastDigit >= 0 && isMark(whole[i], ","); i++) value /= 1000;
	const firstDigit = whole.findIndex((t) => t.kind === "digit");
	const thousands = whole.some((t, i) => i > firstDigit && i < lastDigit && isMark(t, ","));
	const dp = digitCount(frac);
	if (!digitCount(whole) && !dp) return [ts.filter((t) => t.kind === "text" || isMark(t, "%")).map((t) => t.text).join(""), true];
	const [int = "0", decimalsText = ""] = fixed(value, dp).split(".");
	let out: string;
	if (digitCount(whole)) out = place(whole, int, thousands);
	else out = whole.map((t) => t.text).join("") + (int === "0" ? "" : int);
	if (point >= 0) {
		out += style?.decimal ?? ".";
		let at = 0;
		const keep = decimalsText.replace(/0+$/, "").length;
		for (const t of frac) {
			if (t.kind === "digit") {
				if (at < keep || t.text === "0") out += decimalsText[at] ?? "";
				else if (t.text === "?") out += " ";
				at++;
			} else if (!isMark(t, ",")) out += t.text;
		}
	}
	return [out, /[1-9]/.test(int + decimalsText)];
}

function scientific(value: number, ts: Token[], at: number): [string, boolean] {
	const mantissa = ts.slice(0, at);
	const point = mantissa.findIndex((t) => isMark(t, "."));
	const wide = Math.max(1, digitCount(point < 0 ? mantissa : mantissa.slice(0, point)));
	const dp = point < 0 ? 0 : digitCount(mantissa.slice(point));
	let exp = 0;
	if (value) {
		exp = Math.floor(Number(value.toExponential(14).split("e")[1]) / wide) * wide;
		// Rounding can carry into another digit: 9.96 as "0.0E+0" is 1.0E+1.
		if (Number(fixed(scale(value, exp), dp)) >= 10 ** wide) exp += wide;
	}
	const [m] = decimals(scale(value, exp), mantissa);
	const after = ts.slice(at + 1);
	const plus = ts[at]!.text[1] === "+" ? "+" : "";
	return [`${m}E${exp < 0 ? "-" : plus}${place(after, String(Math.abs(exp)), false)}`, value > 0];
}

const scale = (value: number, exp: number) => Number(`${value.toExponential(14).split("e")[0]}e${Number(value.toExponential(14).split("e")[1]) - exp}`);

function fraction(value: number, ts: Token[], slash: number): [string, boolean] {
	// The numerator is the run of digits just before the slash; digits before that, apart from it, hold the whole number.
	let start = slash - 1;
	while (start >= 0 && ts[start]!.kind !== "digit") start--;
	while (start > 0 && ts[start - 1]!.kind === "digit") start--;
	const whole = ts.slice(0, start);
	const mixed = digitCount(whole) > 0;
	// After it, placeholders for the denominator, or the denominator itself ("# ?/8").
	let end = slash + 1;
	while (end < ts.length && ts[end]!.kind === "digit") end++;
	const width = Math.max(1, end - slash - 1);
	let given = "";
	for (let i = slash + 1; /^[1-9]$/.test(ts[i]?.text ?? "") || (given && ts[i]?.text === "0"); i++) {
		given += ts[i]!.text;
		end = i + 1;
	}
	const int = mixed ? Math.floor(value) : 0;
	const [top, bottom] = given ? [Math.floor(Number(((value - int) * Number(given)).toPrecision(15)) + 0.5), Number(given)] : nearest(value - int, 10 ** Math.min(width, 7) - 1);
	const carry = mixed && top === bottom ? 1 : 0;
	const rest = ts.slice(end).map((t) => t.text).join("");
	const hidden = mixed && (top === 0 || carry);
	const num = hidden ? "" : place(ts.slice(start, slash), String(top), false).trim() || "0";
	const den = hidden ? "" : `/${bottom}`;
	const front = mixed ? place(whole, String(int + carry), false) : whole.map((t) => t.text).join("");
	const lead = mixed && int + carry === 0 && hidden && !/\d/.test(front) ? `${front.trimEnd()}0` : front;
	return [lead + num + den + rest, value > 0 && (int + carry > 0 || top > 0)];
}

/** The fraction closest to `x` with a denominator up to `max`. */
function nearest(x: number, max: number): [number, number] {
	let best: [number, number] = [Math.round(x), 1];
	if (max <= 999) {
		for (let d = 1; d <= max; d++) {
			const n = Math.round(x * d);
			if (Math.abs(x - n / d) < Math.abs(x - best[0] / best[1]) - 1e-12) best = [n, d];
		}
		return best;
	}
	// Continued fractions, for the long ones.
	let [a, b, c, d] = [1, 0, Math.floor(x), 1];
	let y = x;
	best = [c, d];
	for (let i = 0; i < 40; i++) {
		const rest = y - Math.floor(y);
		if (rest < 1e-10) break;
		y = 1 / rest;
		const q = Math.floor(y);
		[a, b, c, d] = [c, d, q * c + a, q * d + b];
		if (d > max) break;
		best = [c, d];
	}
	return best;
}

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
const DAY_MS = 86400000;

function formatDate(serial: number, section: string, date1904: boolean): string {
	const parts = section.match(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|AM\/PM|A\/P|y+|e+|g+|m+|d+|h+|s+|\.0+|./gi) ?? [];
	// Seconds are rounded to what's shown; without them, the time is cut off at the minute.
	const fractions = parts.find((t) => /^\.0/.test(t))?.length ?? 0;
	const unit = !parts.some((t) => /^\[?s/i.test(t)) ? 1 : fractions ? 1000 / 10 ** Math.min(3, fractions - 1) : 1000;
	const ms = Math.round(Math.round(serial * DAY_MS) / unit) * unit;
	// Excel counts a fake 29 Feb 1900, so 1900-system serials before it are a day further from the usual epoch.
	const fake = !date1904 && Math.floor(ms / DAY_MS) === 60;
	const epoch = date1904 ? Date.UTC(1904, 0, 1) : ms < 60 * DAY_MS ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
	const d = new Date(epoch + ms - (fake ? DAY_MS : 0));
	const day = fake ? 29 : !date1904 && ms < DAY_MS ? 0 : d.getUTCDate();
	const month = !date1904 && ms < DAY_MS ? 0 : d.getUTCMonth();
	const year = !date1904 && ms < DAY_MS ? 1900 : d.getUTCFullYear();
	// Excel's weekdays before 1 March 1900 are off by one too, for the day that wasn't.
	const weekday = date1904 ? d.getUTCDay() : (Math.floor(ms / DAY_MS) + 6) % 7;
	const pad = (n: number, w: number) => String(n).padStart(w, "0");
	const ampm = /AM\/PM|A\/P/i.test(stripLiterals(section));
	const field = (t: string | undefined) => /^\[?([ymdhs])/i.exec(t ?? "")?.[1]?.toLowerCase() ?? "";
	let out = "";
	parts.forEach((tok, i) => {
		const t = tok.toLowerCase();
		if (tok.startsWith("\"")) out += tok.replace(/^"|"$/g, "");
		else if (tok.length > 1 && tok.startsWith("\\")) out += tok.slice(1);
		else if (tok.length > 1 && tok.startsWith("_")) out += " ";
		else if (/^(\*.|g+)$/.test(t)) return; // (g is a Japanese era)
		else if (t === "am/pm") out += d.getUTCHours() < 12 ? "AM" : "PM";
		else if (t === "a/p") out += d.getUTCHours() < 12 ? "A" : "P";
		else if (tok.startsWith("[")) {
			// Hours, minutes or seconds in all: 36 hours is "36:00", not "12:00".
			const per = { h: 3600000, m: 60000, s: 1000 }[field(tok) as "h"];
			if (per) out += pad(Math.floor(ms / per), tok.length - 2);
		} else if (t.startsWith("y") || t.startsWith("e")) out += t.startsWith("y") && t.length <= 2 ? pad(year % 100, 2) : String(year);
		else if (t.startsWith("m")) {
			const before = field(parts.slice(0, i).reverse().find(field)), after = field(parts.slice(i + 1).find(field));
			if (t.length <= 2 && (before === "h" || after === "s")) out += pad(d.getUTCMinutes(), t.length);
			else if (t.length <= 2) out += pad(month + 1, t.length);
			else if (t.length === 3) out += style ? style.shortMonths[month] : MONTHS[month]!.slice(0, 3);
			else out += t.length === 5 ? (style?.months ?? MONTHS)[month]![0] : (style?.months ?? MONTHS)[month];
		} else if (t.startsWith("d")) out += t.length <= 2 ? pad(day, t.length) : t.length === 3 ? (style ? style.shortDays[weekday] : DAYS[weekday]!.slice(0, 3)) : (style?.days ?? DAYS)[weekday];
		else if (t.startsWith("h")) out += pad(ampm ? d.getUTCHours() % 12 || 12 : d.getUTCHours(), Math.min(2, t.length));
		else if (t.startsWith("s")) out += pad(d.getUTCSeconds(), Math.min(2, t.length));
		else if (/^\.0/.test(tok)) out += `${style?.decimal ?? "."}${pad(d.getUTCMilliseconds(), 3).slice(0, tok.length - 1)}`;
		else out += tok;
	});
	return out.trim();
}
