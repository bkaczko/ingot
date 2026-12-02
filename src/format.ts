// A small subset of Excel number formats: decimals, thousands separators, percent, currency/literal text,
// negative sections, scientific and dates. Anything else falls back to Excel's "General" style.

export function formatNumber(n: number, code: string, date1904 = false): string {
	if (!code || code === "General" || code === "@") return general(n);
	const sections = splitSections(code);
	let section = sections[0] ?? "General";
	let value = n;
	if (n < 0 && sections.length > 1) { section = sections[1] ?? section; value = -n; }
	else if (n === 0 && sections.length > 2) section = sections[2] ?? section;

	section = section.replace(/\[(Red|Black|Blue|Green|White|Yellow|Cyan|Magenta|Color\d+)\]/gi, "");
	const cleaned = section.replace(/\[\$([^\]-]*)(-[^\]]*)?\]/g, "\"$1\""); // [$$-409] -> "$"
	if (isDateFormat(cleaned)) return formatDate(value, cleaned, date1904);
	if (/E[+-]/i.test(cleaned)) return value.toExponential(decimals(cleaned)).toUpperCase().replace(/E\+?(-?)(\d)$/, "E+$10$2");
	return formatPlain(value, cleaned);
}

function general(n: number): string {
	if (Number.isInteger(n)) return String(n);
	const s = Number(n.toPrecision(11)).toString();
	return s.length > 11 && Math.abs(n) >= 1e11 ? n.toExponential(5).toUpperCase() : s;
}

function splitSections(code: string): string[] {
	const out: string[] = [];
	let cur = "";
	let quoted = false;
	for (let i = 0; i < code.length; i++) {
		const ch = code[i];
		if (ch === "\"") quoted = !quoted;
		if (ch === "\\" && i + 1 < code.length) { cur += ch + code[++i]; continue; }
		if (ch === ";" && !quoted) { out.push(cur); cur = ""; continue; }
		cur += ch;
	}
	out.push(cur);
	return out;
}

function stripLiterals(s: string): string {
	return s.replace(/"[^"]*"/g, "").replace(/\\./g, "");
}

function isDateFormat(s: string): boolean {
	return /[dmyhs]/i.test(stripLiterals(s).replace(/\[[^\]]*\]/g, "").replace(/E[+-]/gi, ""));
}

function decimals(s: string): number {
	const m = /\.([0#?]+)/.exec(stripLiterals(s));
	return m && m[1] ? m[1].length : 0;
}

function formatPlain(value: number, section: string): string {
	const core = stripLiterals(section);
	const percent = core.includes("%");
	if (percent) value *= 100;
	// Trailing commas after the digits scale by 1,000 each.
	const scale = /[0#?](,+)(?![0#?])/.exec(core);
	if (scale && scale[1]) value /= 1000 ** scale[1].length;
	const dp = decimals(section);
	const thousands = /[0#?],[0#?]/.test(core);
	let digits = Math.abs(value).toFixed(dp);
	if (thousands) {
		const [int, frac] = digits.split(".");
		digits = (int ?? "").replace(/\B(?=(\d{3})+(?!\d))/g, ",") + (frac !== undefined ? "." + frac : "");
	}
	// Without a section of its own, a negative number gets its minus sign in front of everything: "-$1,240.33".
	const negative = value < 0 && Number(digits.replace(/,/g, "")) !== 0;

	// Rebuild: literal text before and after the digit block, with the number in the middle.
	let out = "";
	let placed = false;
	for (let i = 0; i < section.length; i++) {
		const ch = section[i] ?? "";
		if (ch === "\"") { const j = section.indexOf("\"", i + 1); out += section.slice(i + 1, j < 0 ? undefined : j); i = j < 0 ? section.length : j; continue; }
		if (ch === "\\") { out += section[++i] ?? ""; continue; }
		if (ch === "_") { i++; out += " "; continue; } // padding
		if (ch === "*") { i++; continue; } // fill
		if ("0#?.,".includes(ch)) { if (!placed) { out += digits; placed = true; } continue; }
		if (ch === "%") { out += "%"; continue; }
		if ("$-+/():! ".includes(ch) || ch.charCodeAt(0) > 127) { out += ch; continue; }
	}
	if (!placed) out += digits;
	return (negative ? "-" : "") + out.trim();
}

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

function serialToDate(serial: number, date1904: boolean): Date {
	// Excel counts a fake 29 Feb 1900, so 1900-system serials before it are a day further from the usual epoch.
	const epoch = date1904 ? Date.UTC(1904, 0, 1) : serial < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
	return new Date(epoch + Math.round(serial * 86400000));
}

function formatDate(serial: number, section: string, date1904: boolean): string {
	const d = serialToDate(serial, date1904);
	const pad = (n: number, w = 2) => String(n).padStart(w, "0");
	const ampm = /AM\/PM|A\/P/i.test(section);
	const tokens = section.match(/"[^"]*"|\\.|\[[^\]]*\]|AM\/PM|A\/P|y+|m+|d+|h+|s+|\.0+|./gi) ?? [];
	let out = "";
	tokens.forEach((tok, i) => {
		const lower = tok.toLowerCase();
		const prev = tokens.slice(0, i).reverse().find((t) => /^[a-z]/i.test(t))?.toLowerCase() ?? "";
		const next = tokens.slice(i + 1).find((t) => /^[a-z]/i.test(t))?.toLowerCase() ?? "";
		if (tok.startsWith("\"")) out += tok.slice(1, -1);
		else if (tok.startsWith("\\")) out += tok.slice(1);
		else if (tok.startsWith("[")) out += lower === "[h]" ? String(Math.floor(serial * 24)) : "";
		else if (lower.startsWith("y")) out += lower.length <= 2 ? pad(d.getUTCFullYear() % 100) : String(d.getUTCFullYear());
		else if (lower.startsWith("m")) {
			const minutes = prev.startsWith("h") || next.startsWith("s");
			if (minutes) out += lower.length === 1 ? String(d.getUTCMinutes()) : pad(d.getUTCMinutes());
			else if (lower.length === 1) out += String(d.getUTCMonth() + 1);
			else if (lower.length === 2) out += pad(d.getUTCMonth() + 1);
			else if (lower.length === 3) out += (MONTHS[d.getUTCMonth()] ?? "").slice(0, 3);
			else out += MONTHS[d.getUTCMonth()] ?? "";
		} else if (lower.startsWith("d")) {
			if (lower.length === 1) out += String(d.getUTCDate());
			else if (lower.length === 2) out += pad(d.getUTCDate());
			else if (lower.length === 3) out += (DAYS[d.getUTCDay()] ?? "").slice(0, 3);
			else out += DAYS[d.getUTCDay()] ?? "";
		} else if (lower.startsWith("h")) {
			let h = d.getUTCHours();
			if (ampm) h = h % 12 || 12;
			out += lower.length === 1 ? String(h) : pad(h);
		} else if (lower.startsWith("s")) out += lower.length === 1 ? String(d.getUTCSeconds()) : pad(d.getUTCSeconds());
		else if (lower === "am/pm") out += d.getUTCHours() < 12 ? "AM" : "PM";
		else if (lower === "a/p") out += d.getUTCHours() < 12 ? "A" : "P";
		else if (tok.startsWith(".0")) out += "." + pad(d.getUTCMilliseconds(), 3).slice(0, tok.length - 1);
		else out += tok;
	});
	return out;
}
