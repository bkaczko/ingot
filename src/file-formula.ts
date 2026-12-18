// Converts formulas between how Excel stores them in a file and how people type them.
//
// Excel stores functions added after 2007 with a "_xlfn." prefix (FILTER and SORT with "_xlfn._xlws."), the names a
// LET or LAMBDA defines with "_xlpm.", "@A1:A3" as "_xlfn.SINGLE(A1:A3)" and "A1#" as "_xlfn.ANCHORARRAY(A1)". A file
// formula missing a prefix shows #NAME? in Excel, so typed formulas get them back when saved.

/** Functions stored with "_xlfn.": IronCalc's list plus the few it doesn't calculate, checked against files Excel saved (which store
 *  ISO.CEILING, NETWORKDAYS.INTL and WORKDAY.INTL without it, despite IronCalc). */
const FUTURE = new Set([
	"ACOT", "ACOTH", "AGGREGATE", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.DIST.RANGE",
	"BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR", "BYCOL", "BYROW", "CEILING.MATH", "CEILING.PRECISE",
	"CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT",
	"CONFIDENCE.NORM", "CONFIDENCE.T", "COT", "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP",
	"ECMA.CEILING", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV",
	"F.INV.RT", "F.TEST", "FIELDVALUE", "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT",
	"FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAUSS",
	"GAMMALN.PRECISE", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH",
	"IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST",
	"LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "MUNIT", "NEGBINOM.DIST", "NORM.DIST",
	"NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTOF",
	"PERCENTRANK.EXC", "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "PIVOTBY", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC",
	"RANDARRAY", "RANK.AVG", "RANK.EQ", "REDUCE", "REGEXEXTRACT", "REGEXREPLACE", "REGEXTEST", "RRI", "SCAN", "SEC", "SECH",
	"SEQUENCE", "SHEET", "SHEETS", "SKEW.P", "SORTBY", "STDEV.P", "STDEV.S", "STOCKHISTORY", "SWITCH", "T.DIST", "T.DIST.2T",
	"T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE", "TRANSLATE", "DETECTLANGUAGE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW",
	"TRIMRANGE", "UNICHAR", "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST",
	"WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
]);
/** Stored with "_xlfn._xlws.". */
const WORKSHEET = new Set(["FILTER", "SORT"]);

type Kind = "str" | "num" | "name" | "sheet" | "err" | "bracket" | "ws" | "(" | ")" | "," | "@" | "#" | "!" | ":" | "other";
interface Tok { k: Kind; v: string }

const LEX: [Kind, RegExp][] = [
	["str", /"(?:[^"]|"")*"?/y],
	["sheet", /'(?:[^']|'')*'?(?=!)/y],
	["num", /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y],
	["name", /[\p{L}_\\$][\p{L}\p{M}\p{N}_.$]*/uy],
	["ws", /\s+/y],
];

const END: Tok = { k: "other", v: "" };
const at = (t: Tok[], i: number): Tok => t[i] ?? END;

function lex(formula: string): Tok[] {
	const out: Tok[] = [];
	let i = 0;
	outer: while (i < formula.length) {
		const ch = formula.charAt(i);
		// A structured reference: Table1[[#This Row],[Col]], with ' escaping brackets inside a column name.
		if (ch === "[") {
			let depth = 0;
			let j = i;
			for (; j < formula.length; j++) {
				const c = formula.charAt(j);
				if (c === "'") j++;
				else if (c === "[") depth++;
				else if (c === "]" && --depth === 0) break;
			}
			out.push({ k: "bracket", v: formula.slice(i, j + 1) });
			i = j + 1;
			continue;
		}
		// "#" right after a reference or name is a spill (A1#); anywhere else it starts an error value (#N/A, #REF!).
		if (ch === "#") {
			const prev = out.at(-1);
			if (prev && (prev.k === "name" || prev.k === "bracket" || prev.k === ")")) {
				out.push({ k: "#", v: "#" });
				i++;
				continue;
			}
			const m = /#[A-Za-z0-9_/]+[!?]?/y;
			m.lastIndex = i;
			const e = m.exec(formula);
			if (e) {
				out.push({ k: "err", v: e[0] });
				i += e[0].length;
				continue;
			}
		}
		for (const [k, re] of LEX) {
			re.lastIndex = i;
			const m = re.exec(formula);
			if (m && m[0]) {
				out.push({ k, v: m[0] });
				i += m[0].length;
				continue outer;
			}
		}
		const k = "(),@!:".includes(ch) ? (ch as Kind) : "other";
		out.push({ k, v: ch });
		i++;
	}
	return out;
}

/** The index of the ")" closing the "(" at `open`, or the last token if it's never closed. */
function closing(t: Tok[], open: number): number {
	let depth = 0;
	for (let i = open; i < t.length; i++) {
		if (at(t, i).k === "(") depth++;
		else if (at(t, i).k === ")" && --depth === 0) return i;
	}
	return t.length - 1;
}

const next = (t: Tok[], i: number): number => {
	while (i < t.length && at(t, i).k === "ws") i++;
	return i;
};

/** The end (exclusive) of the operand starting at `i`: a reference or range (with its sheet), a name, a table
 *  reference or a function call. */
function operandEnd(t: Tok[], i: number): number {
	const part = (j: number): number => {
		if ((at(t, j).k === "sheet" || at(t, j).k === "name") && at(t, j + 1).k === "!") j += 2;
		if (at(t, j).k === "bracket") return j + 1;
		if (at(t, j).k !== "name") return j;
		j++;
		if (at(t, j).k === "(") return closing(t, j) + 1;
		while (at(t, j).k === "bracket") j++;
		return j;
	};
	let j = part(i);
	while (at(t, j).k === ":" && j > i) {
		const k = part(j + 1);
		if (k === j + 1) break;
		j = k;
	}
	return j;
}

/** The arguments of the call whose "(" is at `open`: each as [first, end) token indices. */
function args(t: Tok[], open: number): [number, number][] {
	const close = closing(t, open);
	const out: [number, number][] = [];
	let depth = 0;
	let start = open + 1;
	for (let i = open + 1; i < close; i++) {
		if (at(t, i).k === "(") depth++;
		else if (at(t, i).k === ")") depth--;
		else if (at(t, i).k === "," && depth === 0) {
			out.push([start, i]);
			start = i + 1;
		}
	}
	out.push([start, close]);
	return out;
}

/** The lone name an argument holds, as the index of its token, or -1. */
function loneName(t: Tok[], [a, b]: [number, number]): number {
	const i = next(t, a);
	return at(t, i).k === "name" && next(t, i + 1) === b ? i : -1;
}

/** A formula as stored in a file, from one as typed. */
export function toFileFormula(formula: string): string {
	const t = lex(formula);
	const isCall = (i: number) => at(t, i + 1).k === "(";
	const isName = (i: number) => at(t, i).k === "name" && at(t, i - 1).k !== "!" && at(t, i + 1).k !== "!" && !/^\$?[A-Za-z]{1,3}\$?\d+$/.test(at(t, i).v);
	// A table's cell in this row, "Sales[@Qty]", is stored as Sales[[#This Row],[Qty]].
	t.forEach((tok, i) => {
		const m = tok.k === "bracket" && at(t, i - 1).k === "name" ? /^\[@(.*)\]$/s.exec(tok.v) : null;
		if (m) tok.v = !m[1] ? "[#This Row]" : `[[#This Row],${m[1].startsWith("[") ? m[1] : `[${m[1]}]`}]`;
	});
	// The names each LET and LAMBDA defines, prefixed wherever they're used inside it.
	const param = new Set<number>();
	for (let i = 0; i < t.length; i++) {
		const fn = at(t, i).k === "name" && isCall(i) ? at(t, i).v.toUpperCase().replace(/^_XLFN\./, "") : "";
		if (fn !== "LET" && fn !== "LAMBDA") continue;
		const a = args(t, i + 1);
		const names = new Set<string>();
		a.slice(0, -1).forEach((arg, n) => {
			const j = loneName(t, arg);
			if (j >= 0 && (fn === "LAMBDA" || n % 2 === 0)) names.add(at(t, j).v.replace(/^_xlpm\./i, "").toUpperCase());
		});
		const end = closing(t, i + 1);
		for (let j = i + 2; j < end; j++) if (at(t, j).k === "name" && isName(j) && names.has(at(t, j).v.replace(/^_xlpm\./i, "").toUpperCase())) param.add(j);
	}
	for (let i = 0; i < t.length; i++) {
		if (at(t, i).k !== "name") continue;
		if (param.has(i)) {
			if (!/^_xlpm\./i.test(at(t, i).v)) at(t, i).v = `_xlpm.${at(t, i).v}`;
		} else if (isCall(i) && !at(t, i).v.startsWith("_")) {
			const up = at(t, i).v.toUpperCase();
			if (WORKSHEET.has(up)) at(t, i).v = `_xlfn._xlws.${up}`;
			else if (FUTURE.has(up)) at(t, i).v = `_xlfn.${up}`;
		}
	}
	// "@x" is stored as _xlfn.SINGLE(x) and "x#" as _xlfn.ANCHORARRAY(x).
	// `whole` is an operand already found to end in "#", so it isn't wrapped again.
	const write = (a: number, b: number, whole = -1): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			if (at(t, i).k === "@") {
				const end = operandEnd(t, i + 1);
				if (end > i + 1) {
					out += `_xlfn.SINGLE(${write(i + 1, end)})`;
					i = end - 1;
					continue;
				}
			}
			const end = i === whole ? i : operandEnd(t, i);
			if (end > i && end < b && at(t, end).k === "#") {
				out += `_xlfn.ANCHORARRAY(${write(i, end, i)})`;
				i = end;
				continue;
			}
			out += at(t, i).v;
		}
		return out;
	};
	return write(0, t.length);
}

/** A formula as people type it (and IronCalc reads it), from one stored in a file. */
export function fromFileFormula(formula: string): string {
	const t = lex(formula);
	const write = (a: number, b: number): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			const tok = at(t, i);
			if (tok.k === "name" && at(t, i + 1).k === "(") {
				const fn = tok.v.toUpperCase();
				if (fn === "_XLFN.SINGLE" || fn === "_XLFN.ANCHORARRAY") {
					const close = closing(t, i + 1);
					const inner = next(t, i + 2);
					// Only a single reference, name or call can take "@" or "#"; anything else keeps the stored form.
					if (inner < close && operandEnd(t, inner) === close) {
						out += fn === "_XLFN.SINGLE" ? `@${write(inner, close)}` : `${write(inner, close)}#`;
						i = close;
						continue;
					}
					out += tok.v;
					continue;
				}
			}
			// A function this list doesn't know keeps its prefix, so it's still saved with it after an edit.
			const bare = tok.v.replace(/^(?:_xlfn\.)?(?:_xlws\.)?(?:_xlpm\.)?/i, "");
			const known = !/^_xlfn\./i.test(tok.v) || at(t, i + 1).k !== "(" || FUTURE.has(bare.toUpperCase()) || WORKSHEET.has(bare.toUpperCase());
			out += tok.k === "name" && known ? bare : tok.v;
		}
		return out;
	};
	return write(0, t.length);
}

/**
 * A typed formula as one Excel can read: itself, or with the brackets left open at its end closed, as Excel does. Null when
 * it isn't a formula ("== Totals =="): Excel won't let one be typed, and takes a file holding one for damaged.
 */
export function completeFormula(formula: string): string | null {
	// Phones put curly quotes and long dashes in as you type.
	const straight = formula.replace(/[“”„]/g, '"').replace(/[‘’]/g, "'").replace(/—/g, "--").replace(/[–−]/g, "-");
	for (const f of [formula, straight]) {
		const missing = readable(f);
		if (missing !== null) return f + ")".repeat(missing);
	}
	return null;
}

/** Common functions Excel won't take with nothing in their brackets, at the end of some text. */
const NEEDS_ARGS = /(?:^|[^\w.])(?:SUMIFS?|SUM|AVERAGEIFS?|AVERAGE|COUNTIFS?|COUNTA?|COUNTBLANK|MINIFS|MIN|MAXIFS|MAX|IFS?|IFERROR|IFNA|AND|OR|NOT|ROUND(?:UP|DOWN)?|[VHX]?LOOKUP|INDEX|X?MATCH|CONCAT|CONCATENATE|TEXT|TEXTJOIN|LEN|LEFT|RIGHT|MID|TRIM|UPPER|LOWER|VALUE|DATE|YEAR|MONTH|DAY|ABS|INT|MOD|SQRT|MEDIAN|SUMPRODUCT|FILTER|SORT|UNIQUE)$/i;

/** A formula with the columns it names on their own, as you can inside a table ("[@Qty]"), given their table's name. Null if there's no table. */
export function withTable(formula: string, table: string | undefined): string | null {
	if (!formula.includes("[")) return formula;
	const t = lex(formula);
	let alone = false;
	const out = t.map((tok, i) => {
		const after = at(t, i + 1);
		if (tok.k !== "bracket" || ["name", "bracket"].includes(at(t, i - 1).k) || after.k === "name" || after.k === "!") return tok.v;
		alone = true;
		return (table ?? "") + tok.v;
	}).join("");
	return alone && !table ? null : out;
}

/** Whether a word can be a cell, a name or a function. `ranged`: there's a ":" beside it, as in "A:A" and "$1:$3". */
function plainName(word: string, ranged: boolean): boolean {
	if (/[“”„‘’«»×÷–—−≤≥≠…?]/.test(word.replace(/(?!^)\?/g, ""))) return false;
	const ref = word.replace(/^\.|\.$/g, ""); // "A1.:.B5" leaves out empty edges
	if (word.includes("$")) return /^\$?[A-Za-z]{1,3}\$?\d+$/.test(ref) || (ranged && /^\$?(?:[A-Za-z]{1,3}|\d+)$/.test(ref));
	return !/^\d/.test(word);
}

/** How many closing brackets a formula still needs at its end, or null when it can't be read as one. */
function readable(f: string): number | null {
	const PARTS: [string, RegExp][] = [
		["ws", /\s+/y],
		["str", /"(?:[^"]|"")*"/y],
		["sheet", /'(?:[^']|'')*'(?::'(?:[^']|'')*')?!/y],
		["array", /\{(?:"(?:[^"]|"")*"|[^"{}])+\}/y],
		["bracket", /\[(?:'.|[^'[\]]|\[(?:'.|[^'[\]])*\])*\]/y],
		["err", /#(?:NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|GETTING_DATA|SPILL!|CALC!|FIELD!|BLOCKED!|UNKNOWN!|CONNECT!|BUSY!|PYTHON!|EXTERNAL!)/iy],
		["number", /(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?(?![\p{L}\p{N}_.$\\!])/iuy],
		["word", /[^\s"'()[\]{},;:!@#%^&*+\-/=<>]+!?/y],
		["op", /<>|<=|>=|[+\-*/^&=<>:]/y],
		["other", /./sy],
	];
	// For each bracket open: whether it's a function call's.
	const open: boolean[] = [];
	// What came before: nothing to work on yet, a value, or something a reference can be joined to with a space.
	let value = false, joins = false, spaced = false, last = "", fn = "";
	for (let i = 0; i < f.length;) {
		let kind = "", text = "";
		for (const [k, re] of PARTS) {
			re.lastIndex = i;
			const m = re.exec(f);
			if (m?.[0]) { kind = k; text = m[0]; break; }
		}
		i += text.length;
		if (kind === "ws") { spaced = true; continue; }
		const sheet = kind === "sheet" || (kind === "word" && text.endsWith("!"));
		if (kind === "bracket" && value && !spaced && last === "word") {
			// Sales[Qty]
		} else if (kind === "bracket" && !value) {
			// Another workbook's number, [1]Sheet1!A1, or a column of the table the cell is in, [@Qty].
			if (f[i] === "!") i++;
			else if (!/^[^\s()[\],;]+!/.test(f.slice(i))) value = joins = true;
		} else if (kind === "str" || kind === "number" || kind === "array") {
			if (value) return null;
			value = true;
			joins = false;
		} else if (kind === "word" || kind === "err" || kind === "sheet") {
			if (value && (!spaced || !joins)) return null;
			if (kind === "word" && !sheet && !plainName(text, f[i] === ":" || last === ":")) return null;
			value = !sheet;
			joins = true;
		} else if (text === "(") {
			const call = value && (last === "word" || (last === ")" && !spaced));
			if (value && !call && !(spaced && joins)) return null;
			fn = call ? f.slice(0, i - 1).trimEnd() : "";
			open.push(call);
			value = false;
		} else if (text === ")") {
			const call = open.pop();
			if (call === undefined || (!value && !call) || (!value && last !== "(" && last !== ",") || (last === "(" && NEEDS_ARGS.test(fn))) return null;
			value = true;
			joins = true;
		} else if (text === ",") {
			if (!value && !(open.at(-1) && (last === "(" || last === ","))) return null;
			value = false;
		} else if (kind === "op") {
			if (!value && text !== "+" && text !== "-") return null;
			value = false;
		} else if (text === "@") {
			if (value) return null;
		} else if (text === "%" || text === "#") {
			if (!value) return null;
			if (text === "%") joins = false;
		} else return null;
		spaced = false;
		last = kind === "op" || kind === "other" ? text : kind;
	}
	if (!value) return null;
	return open.length;
}

/** AGGREGATE's functions by number: 1-13 take references, 14-19 an array and k. */
const AGGREGATE_FNS = ["", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV.S", "STDEV.P", "SUM", "VAR.S", "VAR.P",
	"MEDIAN", "MODE.SNGL", "LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC", "PERCENTILE.EXC", "QUARTILE.EXC"];

/**
 * A typed formula as IronCalc calculates it. IronCalc has no AGGREGATE, so one with a plain function number and options
 * becomes the function it names, skipping errors when the options ask: AGGREGATE(9,6,A1:A9) as SUM(IFERROR(A1:A9,"")).
 * Hidden rows are skipped through SUBTOTAL (options 1 and 5); hidden rows with errors, and nested subtotals, can't be; a result that differs from the one Excel saved isn't trusted (see
 * Calculator), and a file with AGGREGATE asks Excel to recalculate when it next opens it.
 */
export function engineFormula(formula: string): string {
	if (!/AGGREGATE\s*\(/i.test(formula)) return formula;
	const t = lex(formula);
	const write = (a: number, b: number): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			const tok = at(t, i);
			if (tok.k === "name" && tok.v.toUpperCase() === "AGGREGATE" && at(t, i + 1).k === "(") {
				const close = closing(t, i + 1);
				const parts = args(t, i + 1).map(([x, y]) => write(x, y).trim());
				const rewritten = aggregate(parts);
				if (rewritten && at(t, close).k === ")") {
					out += rewritten;
					i = close;
					continue;
				}
			}
			out += tok.v;
		}
		return out;
	};
	return write(0, t.length);
}

function aggregate(parts: string[]): string | null {
	const [fnText, optText, ...refs] = parts;
	if (!fnText || !optText || !refs.length || refs.some((r) => !r)) return null;
	const literal = (x: string) => /^\d+$/.test(x);
	// Skipping errors in a whole column or row (IFERROR over a million cells), or writing out every choice for one, takes
	// IronCalc seconds a time; such a cell keeps the value Excel saved, as before.
	const whole = refs.some((r) => /^(?:.*!)?\$?(?:[A-Z]{1,3}:\$?[A-Z]{1,3}|\d+:\$?\d+)$/i.test(r));
	// With the function or options in a cell, every choice is written out and the cell picks one.
	if (!literal(fnText) || !literal(optText)) {
		if (whole) return null;
		const skipping = literal(optText) ? String([2, 3, 6, 7].includes(Number(optText))) : `OR(${optText}=2,${optText}=3,${optText}=6,${optText}=7)`;
		const each = (skip: boolean) => `CHOOSE(${fnText},${AGGREGATE_FNS.slice(1).map((_, i) => aggregateCall(i + 1, skip, refs) ?? "NA()").join(",")})`;
		return `IF(${skipping},${each(true)},${each(false)})`;
	}
	const fn = Number(fnText), opt = Number(optText);
	if (opt > 7) return null;
	// Skipping hidden rows (options 1 and 5): SUBTOTAL's 101-111, the same functions in the same order, skip them too.
	if ((opt === 1 || opt === 5) && fn >= 1 && fn <= 11) return `SUBTOTAL(${100 + fn},${refs.join(",")})`;
	const skip = opt === 2 || opt === 3 || opt === 6 || opt === 7;
	if (skip && whole) return null;
	return aggregateCall(fn, skip, refs);
}

function aggregateCall(fn: number, skipErrors: boolean, refs: string[]): string | null {
	const name = AGGREGATE_FNS[fn];
	if (!name) return null;
	const wrap = (r: string) => (skipErrors ? `IFERROR(${r},"")` : r);
	if (fn >= 14) return refs.length === 2 ? `${name}(${wrap(refs[0]!)},${refs[1]})` : null;
	if (fn === 2) return `COUNT(${refs.join(",")})`; // COUNT skips errors anyway
	if (fn === 3 && skipErrors) return `(${refs.map((r) => `COUNT(${r})+COUNTIF(${r},"*")+COUNTIF(${r},TRUE)+COUNTIF(${r},FALSE)`).join("+")})`;
	// IronCalc's PRODUCT doesn't take an array, so it can't skip errors: an error among the cells comes through.
	if (fn === 6) return `PRODUCT(${refs.join(",")})`;
	return `${name}(${refs.map(wrap).join(",")})`;
}
