// Functions IronCalc doesn't have that Ingot works out itself, from the values of their arguments (see Calculator).

/** A cell as these functions read it. */
export type OwnCell = { kind: "number"; value: number } | { kind: "text"; value: string } | { kind: "bool"; value: boolean } | { kind: "blank" } | { kind: "error"; error: string };
/** An answer: a number, text or an error, or null when Ingot can't tell what Excel would say. */
export type OwnResult = number | string | null;

/** The functions, as a formula may name them. JIS is DBCS's name in Japanese. */
export const OWN = /(?:EUROCONVERT|DBCS|JIS)\s*\(/i;
const NAMES = new Set(["EUROCONVERT", "DBCS", "JIS"]);
export const isOwn = (name: string): boolean => NAMES.has(name.toUpperCase());

/** Each currency's fixed rate to the euro, and the decimals Excel's Euro Currency Tools rounds an amount in it to. */
const EURO = new Map<string, [rate: number, decimals: number]>(Object.entries({
	EUR: [1, 2], BEF: [40.3399, 0], LUF: [40.3399, 0], DEM: [1.95583, 2], ESP: [166.386, 0], FRF: [6.55957, 2], IEP: [0.787564, 2], ITL: [1936.27, 0],
	NLG: [2.20371, 2], ATS: [13.7603, 2], PTE: [200.482, 0], FIM: [5.94573, 2], GRD: [340.75, 0], SIT: [239.64, 2], MTL: [0.4293, 2], CYP: [0.585274, 2],
	SKK: [30.126, 2], EEK: [15.6466, 2],
}));

/** An argument as a number: an empty one is `missing`, text that isn't a number #VALUE!, and null for text Excel may or may not read ("1/2/24"). */
function numberOf(c: OwnCell | undefined, missing: number): OwnResult {
	if (!c || c.kind === "blank") return missing;
	if (c.kind === "error") return c.error;
	if (c.kind === "bool") return Number(c.value);
	if (c.kind === "number") return c.value;
	if (/^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?\s*$/i.test(c.value)) return Number(c.value);
	return /\d/.test(c.value) ? null : "#VALUE!";
}

/** A number rounded to some decimals, halves away from zero, as its first 15 digits read; 0 for one past the largest. */
function rounded(v: number, decimals: number): number {
	if (!Number.isFinite(v)) return 0;
	const [digits, exp] = Math.abs(v).toExponential(14).split("e") as [string, string];
	const whole = digits.replace(".", ""), keep = Number(exp) + 1 + decimals;
	if (keep >= 15) return Math.sign(v) * Number(`${digits}e${exp}`);
	if (keep < 0) return 0;
	const up = whole.charCodeAt(keep) >= 53 ? 1 : 0;
	return Math.sign(v) * Number(`${Number(whole.slice(0, keep)) + up}e${-decimals}`);
}

/** EUROCONVERT(number, source, target, full_precision, triangulation_precision), as Excel's Euro Currency Tools has it. */
export function euroConvert(args: (OwnCell | undefined)[]): OwnResult {
	const VALUE = "#VALUE!", [number, from, to, precise, between] = args;
	if (args.length < 3 || args.length > 5 || args.some((c) => c?.kind === "error")) return VALUE;
	let full = false, digits: number | null = null;
	if (precise?.kind === "text") {
		// Excel reads numbers in text here by the system's settings, which Ingot doesn't know.
		if (!/^(?:TRUE|FALSE)$/i.test(precise.value)) return /\d/.test(precise.value) ? null : VALUE;
		full = precise.value.toUpperCase() === "TRUE";
	} else if (precise && precise.kind !== "blank") full = !!numberOf(precise, 0);
	if (between) {
		if (between.kind === "text") return /\d/.test(between.value) ? null : VALUE;
		if (between.kind !== "number") return VALUE;
		digits = Math.floor(between.value);
		const part = between.value - digits;
		if (part > 0.5 || (part === 0.5 && digits % 2)) digits++;
		if (digits > 32767 || digits < -32768) return "#NUM!";
		if (digits < 3) return VALUE;
	}
	const code = (c: OwnCell | undefined) => (c?.kind === "text" ? c.value.toUpperCase() : ""), source = code(from), target = code(to);
	const had = EURO.get(source), wanted = EURO.get(target);
	if (!had || !wanted) return VALUE;
	if (number?.kind === "text") return /\d/.test(number.value) ? null : VALUE;
	// TRUE is -1 to the add-in, which is written in Visual Basic.
	const amount = number?.kind === "bool" ? (number.value ? -1 : 0) : numberOf(number, 0) as number;
	if (source === target) return amount;
	let euro = amount;
	if (source !== "EUR") {
		euro = rounded(amount / had[0], 19);
		if (digits !== null) euro = rounded(euro, digits);
	}
	const out = target === "EUR" ? euro : euro * wanted[0];
	if (full) return Number.isFinite(out) ? out : "#NUM!";
	return rounded(out, wanted[1]);
}

const HALF = "｡｢｣､･ｦｧｨｩｪｫｬｭｮｯｰｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜﾝﾞﾟ";
const FULL = "。「」、・ヲァィゥェォャュョッーアイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワン゛゜";

/**
 * DBCS (JIS in Japanese): letters, digits and, in Japanese, kana at full width. What it does goes by the language Excel
 * is in: only the Chinese, Japanese and Korean ones change anything. Null for the few signs whose full-width form Ingot
 * has no answer from Excel for.
 */
export function wide(text: string, language: string): string | null {
	const lang = /^(ja|zh|ko)\b/i.exec(language)?.[1]?.toLowerCase();
	if (!lang) return text;
	if (/["'\\`~]/.test(text)) return null;
	let out = "";
	for (let i = 0; i < text.length; i++) {
		const ch = text[i]!, code = ch.charCodeAt(0), next = text[i + 1];
		if (code === 0x20) out += "\u3000";
		else if (code > 0x20 && code < 0x7f) out += String.fromCharCode(code + 0xfee0);
		else if (lang === "ja" && HALF.includes(ch)) {
			// A mark after a letter that takes it makes one letter of the two.
			const voiced = next === "ﾞ" && /[ｳｶ-ﾄﾊ-ﾎ]/.test(ch), half = next === "ﾟ" && /[ﾊ-ﾎ]/.test(ch), full = FULL[HALF.indexOf(ch)]!;
			out += voiced ? (ch === "ｳ" ? "ヴ" : `${full}\u3099`.normalize("NFC")) : half ? `${full}\u309a`.normalize("NFC") : full;
			if (voiced || half) i++;
		} else out += ch;
	}
	return out;
}

/** One call's answers, one for each cell of its first argument where that can be several; null where Ingot can't tell. */
export function ownCall(fn: string, args: (OwnCell[] | undefined)[], language: string): OwnResult[] {
	if (fn === "EUROCONVERT") return [args.some((a) => a && a.length !== 1) ? "#VALUE!" : euroConvert(args.map((a) => a?.[0]))];
	if (args.length !== 1 || !args[0]?.length) return [null];
	return args[0].map((c) => {
		if (c.kind === "error") return c.error;
		return c.kind === "blank" ? "" : wide(c.kind === "bool" ? String(c.value).toUpperCase() : String(c.value), language);
	});
}

/** The language Excel is taken to be in: the computer's. */
export const systemLanguage = (): string => (typeof navigator === "undefined" ? "en" : navigator.language || "en");
