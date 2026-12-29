// Converts formulas between how Excel stores them in a file and how people type them.
//
// Excel stores functions added after 2007 with a "_xlfn." prefix (FILTER and SORT with "_xlfn._xlws."), the names a
// LET or LAMBDA defines with "_xlpm.", "@A1:A3" as "_xlfn.SINGLE(A1:A3)" and "A1#" as "_xlfn.ANCHORARRAY(A1)". A file
// formula missing a prefix shows #NAME? in Excel, so typed formulas get them back when saved.

import { formatReads } from "./format";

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
/** Functions GROUPBY and PIVOTBY take by name. */
const ETA = new Set(["SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "MEDIAN", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "ARRAYTOTEXT", "CONCAT", "PERCENTOF", "MODE.SNGL"]);
/** Functions of one value that BYROW, MAP and the rest take by name too (=MAP(A1:A5,ABS)). */
const ETA_ONE = new Set(["ABS", "SQRT", "LEN", "UPPER", "LOWER", "TRIM", "PROPER", "INT", "EXP", "LN", "LOG10", "SIGN", "ISNUMBER", "ISTEXT", "ISBLANK", "ISERROR", "NOT", "VALUE", "N", "T", "EVEN", "ODD", "FACT"]);
/** Which argument of each LAMBDA helper is a function, from the end when negative. */
const HELPER_FN: Record<string, number> = { BYROW: 1, BYCOL: 1, MAP: -1, SCAN: 2, REDUCE: 2, MAKEARRAY: 2 };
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
		if (at(t, i).k === "(" || at(t, i).v === "{") depth++;
		else if (at(t, i).k === ")" || at(t, i).v === "}") depth--;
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
	// A function given by name to GROUPBY or PIVOTBY (SUM, not SUM()) is stored as "_xleta.SUM".
	const eta = new Set<number>();
	for (let i = 0; i < t.length; i++) {
		const fn = at(t, i).k === "name" && isCall(i) ? at(t, i).v.toUpperCase().replace(/^_XLFN\./, "") : "";
		const all = fn ? args(t, i + 1) : [];
		const helper = HELPER_FN[fn];
		const n = fn === "GROUPBY" ? 2 : fn === "PIVOTBY" ? 3 : helper !== undefined ? (helper < 0 ? all.length + helper : helper) : -1;
		const arg = n >= 0 ? all[n] : undefined;
		const j = arg ? loneName(t, arg) : -1;
		const name = j >= 0 ? at(t, j).v.toUpperCase() : "";
		if (j >= 0 && !param.has(j) && (ETA.has(name) || (helper !== undefined && ETA_ONE.has(name)))) eta.add(j);
	}
	for (let i = 0; i < t.length; i++) {
		if (at(t, i).k !== "name") continue;
		if (eta.has(i)) {
			at(t, i).v = `_xleta.${at(t, i).v.toUpperCase()}`;
		} else if (param.has(i)) {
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
	return dotsToTrim(write(0, t.length));
}

/** Runs `fn` on the parts of a formula outside its "text" literals. */
function outsideText(formula: string, fn: (part: string) => string): string {
	return formula.split(/("(?:[^"]|"")*")/).map((p, i) => (i % 2 ? p : fn(p))).join("");
}

const TRIM_KIND = { ALL: [".", "."], LEADING: [".", ""], TRAILING: ["", "."] } as const;
const SHEET_PREFIX = String.raw`(?:'(?:[^']|'')+'!|[\p{L}_][\p{L}\p{N}_.]*!)`;
const CELL = String.raw`${SHEET_PREFIX}?\$?[A-Za-z]{1,3}\$?\d+|${SHEET_PREFIX}?\$?[A-Za-z]{1,3}|${SHEET_PREFIX}?\$?\d+`;
const TRIM_END = String.raw`\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+`;

/**
 * Excel's trim references (A1:.A50 trims empty rows after, A1.:A50 before, A1.:.A50 both) as it stores them:
 * _xlfn._TRO_TRAILING(A1:A50) and the like.
 */
function dotsToTrim(formula: string): string {
	if (!/\.:|:\./.test(formula)) return formula;
	const re = new RegExp(String.raw`(^|[^\p{L}\p{N}_.$'!])(${CELL})(\.?):(\.?)(${TRIM_END})(?![\p{L}\p{N}_(!])`, "gu");
	return outsideText(formula, (p) => p.replace(re, (all, lead: string, a: string, before: string, after: string, b: string) => {
		if (!before && !after) return all;
		const kind = before && after ? "ALL" : before ? "LEADING" : "TRAILING";
		return `${lead}_xlfn._TRO_${kind}(${a}:${b})`;
	}));
}

/** Stored trim references as people type them: _xlfn._TRO_TRAILING(A1:A50) as A1:.A50. */
function trimToDots(formula: string): string {
	if (!/_TRO_/i.test(formula)) return formula;
	return outsideText(formula, (p) => p.replace(new RegExp(String.raw`(?:_xlfn\.)?_TRO_(ALL|LEADING|TRAILING)\((${CELL}):(${TRIM_END})\)`, "giu"), (_, kind: string, a: string, b: string) => {
		const [x, y] = TRIM_KIND[kind.toUpperCase() as keyof typeof TRIM_KIND];
		return `${a}${x}:${y}${b}`;
	}));
}

/** Trim references, stored or typed, as TRIMRANGE calls, which IronCalc works out. */
export function trimRefsForEngine(formula: string): string {
	if (!/_TRO_|\.:|:\./i.test(formula)) return formula;
	const stored = dotsToTrim(formula);
	return outsideText(stored, (p) => p.replace(new RegExp(String.raw`(?:_xlfn\.)?_TRO_(ALL|LEADING|TRAILING)\(((?:'(?:[^']|'')*'|[^()'])*)\)`, "gi"), (_, kind: string, inner: string) => {
		const n = { ALL: 3, LEADING: 1, TRAILING: 2 }[kind.toUpperCase() as "ALL"];
		return `_xlfn.TRIMRANGE(${inner},${n},${n})`;
	}));
}

/** A formula as people type it (and IronCalc reads it), from one stored in a file. */
export function fromFileFormula(formula: string): string {
	return trimToDots(fromFileFormula1(formula));
}

function fromFileFormula1(formula: string): string {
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
			const bare = tok.v.replace(/^(?:_xleta\.)?(?:_xlfn\.)?(?:_xlws\.)?(?:_xlpm\.)?/i, "");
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

/** Whether an array in braces is one Excel takes: numbers, text, TRUE, FALSE and errors, with as many in each row. */
function plainArray(text: string): boolean {
	const item = String.raw`\s*(?:"(?:[^"]|"")*"|[+-]?\s*(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?|TRUE|FALSE|#[A-Z0-9_/]+[!?]?)\s*`;
	if (!new RegExp(`^\\{${item}(?:[,;]${item})*\\}$`, "i").test(text)) return false;
	const rows = text.replace(/"(?:[^"]|"")*"/g, "").split(";").map((r) => r.split(",").length);
	return rows.every((n) => n === rows[0]);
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
			if (value || (kind === "array" && !plainArray(text))) return null;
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
 * Hidden rows are skipped through SUBTOTAL (options 1 and 5). `keep`, where given, says which cells of a reference to use
 * (an array like {TRUE;FALSE}), or null for all of them: options 0-3 skip cells that hold SUBTOTAL or AGGREGATE themselves,
 * and options 1, 3, 5 and 7 hidden rows. A result that differs from the one Excel saved isn't trusted (see Calculator),
 * and a file with AGGREGATE asks Excel to recalculate when it next opens it.
 */
/** `mask` is null when every cell is kept; `cells` lists the kept ones. Null for a reference it can't read. */
export type KeepCells = (ref: string, nested: boolean, hidden: boolean) => { mask: string | null; cells: string[] } | null;
export function engineFormula(formula: string, keep?: KeepCells): string {
	formula = libreOfficeAddIns(formula);
	if (!/(?:AGGREGATE|BAHTTEXT|XNPV)\s*\(/i.test(formula)) return formula;
	const t = lex(formula);
	const write = (a: number, b: number): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			const tok = at(t, i);
			const fn = tok.k === "name" && at(t, i + 1).k === "(" ? tok.v.toUpperCase() : "";
			if (fn === "AGGREGATE" || fn === "BAHTTEXT" || fn === "XNPV") {
				const close = closing(t, i + 1);
				const parts = args(t, i + 1).map(([x, y]) => write(x, y).trim());
				// Two arguments for XNPV (Excel takes three only) stop IronCalc altogether; one is an error like any other.
				const rewritten = fn === "XNPV" ? (parts.length === 2 ? "XNPV(1)" : null) : fn === "BAHTTEXT" ? (parts.length === 1 && parts[0] ? bahtText(parts[0]) : null) : aggregate(parts, keep);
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

/**
 * LibreOffice's names for Excel's Analysis ToolPak functions, which it sometimes saves in an .xlsx file
 * ("com.sun.star.sheet.addin.Analysis.getEomonth"), as Excel's own (EOMONTH). Only for working them out: the file keeps
 * what it says, which LibreOffice reads and Excel shows as #NAME?.
 */
export function libreOfficeAddIns(formula: string): string {
	if (!/com\.sun\.star\.sheet\.addin\.analysis\.get/i.test(formula)) return formula;
	const t = lex(formula);
	return t.map((tok, i) => {
		const m = tok.k === "name" && at(t, i + 1).k === "(" ? /^com\.sun\.star\.sheet\.addin\.analysis\.get([a-z][a-z0-9.]*)$/i.exec(tok.v) : null;
		return m ? m[1]!.toUpperCase() : tok.v;
	}).join("");
}

/**
 * A formula with each call to a function Ingot works out itself (`own`) replaced by what `place` gives for it: where in
 * IronCalc its answer will be. `place` gets the arguments as written ("" for one left out), or null to leave the call as
 * it is. A formula that names things of its own (LET, LAMBDA) is left alone, as its arguments mean nothing outside it.
 */
export function placeCalls(formula: string, own: (fn: string) => boolean, place: (fn: string, args: string[]) => string | null): string {
	const t = lex(formula);
	const named = (i: number) => (at(t, i).k === "name" && at(t, i + 1).k === "(" ? at(t, i).v.replace(/^_xlfn\./i, "").toUpperCase() : "");
	if (t.some((_, i) => ["LET", "LAMBDA"].includes(named(i)))) return formula;
	const write = (a: number, b: number): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			// [1]!EUROCONVERT( is Excel's Euro Currency Tools', an add-in the file links to.
			if (at(t, i).k === "bracket" && /^\[\d+\]$/.test(at(t, i).v) && at(t, i + 1).k === "!" && named(i + 2) === "EUROCONVERT") i += 2;
			const fn = named(i), euro = fn === "EUROCONVERT", close = fn && own(fn) && (euro || at(t, i - 1).k !== "!") ? closing(t, i + 1) : -1;
			if (close > 0 && at(t, close).k === ")") {
				const put = place(fn, args(t, i + 1).map(([x, y]) => write(x, y).trim()));
				if (put !== null) {
					out += put;
					i = close;
					continue;
				}
			}
			out += at(t, i).v;
		}
		return out;
	};
	return write(0, t.length);
}

/** BAHTTEXT, an amount in Thai words, by functions IronCalc has: each six digits read out in turn, "ล้าน" (million) between them. */
function bahtText(value: string): string {
	const digits = '"หนึ่ง","สอง","สาม","สี่","ห้า","หก","เจ็ด","แปด","เก้า"', places = ["แสน", "หมื่น", "พัน", "ร้อย", "สิบ", ""];
	// `more`: something was said before these digits, so a 1 at their end is "เอ็ด".
	const read = (text: string, more: string) => places.map((place, i) => {
		const d = `VALUE(MID(${text},${i + 1},1))`, word = `CHOOSE(${d},${digits})`;
		return `IF(${d}=0,"",${i === 4 ? `IF(${d}<3,IF(${d}=2,"ยี่",""),${word})` : i === 5 ? `IF(AND(${d}=1,OR(${more},VALUE(LEFT(${text},5))>0)),"เอ็ด",${word})` : word}&"${place}")`;
	}).join("&");
	return `LET(ing_v,ROUND(${value},2),ing_a,ABS(ing_v),ing_b,INT(ing_a),ing_s,ROUND((ing_a-ing_b)*100,0),ing_t,TEXT(ing_b,"000000000000000000"),ing_x,LEFT(ing_t,6),ing_y,MID(ing_t,7,6),ing_z,RIGHT(ing_t,6),ing_c,"0000"&TEXT(ing_s,"00"),`
		+ `IF(ing_v<0,"ลบ","")&IF(ing_a>=1E+18,BAHTTEXT(ing_v),IF(ing_a=0,"ศูนย์บาทถ้วน",IF(ing_b=0,"",${read("ing_x", "FALSE")}&IF(VALUE(ing_x)>0,"ล้าน","")&${read("ing_y", "VALUE(ing_x)>0")}&IF(ing_b>=1000000,"ล้าน","")&${read("ing_z", "ing_b>=1000000")}&"บาท")&IF(ing_s=0,"ถ้วน",${read("ing_c", "FALSE")}&"สตางค์"))))`;
}

function aggregate(parts: string[], keep?: KeepCells): string | null {
	const [fnText, optText, ...refs] = parts;
	if (!fnText || !optText || !refs.length || refs.some((r) => !r)) return null;
	const literal = (x: string) => /^\d+$/.test(x);
	// Cells some option would leave out: each option's call is written out with its own cells.
	const masks = (opt: number) => refs.map((r) => keep?.(r, opt <= 3, [1, 3, 5, 7].includes(opt)) ?? null);
	const masked = Array.from({ length: 8 }, (_, o) => masks(o)).some((m) => m.some((x) => x?.mask));
	// PRODUCT skipping errors goes cell by cell too.
	const product = keep && (!literal(fnText) || fnText === "6") && (!literal(optText) || [2, 3, 6, 7].includes(Number(optText))) && masks(6).every((x) => x);
	if (masked || product) {
		const forFn = (fn: number, opt: number) => {
			const m = masks(opt);
			const skip = [2, 3, 6, 7].includes(opt);
			if (!(fn === 6 && skip && m.every((x) => x)) && m.every((x) => !x?.mask)) return (opt === 1 || opt === 5) && fn <= 11 ? `SUBTOTAL(${100 + fn},${refs.join(",")})` : aggregateCall(fn, skip, refs);
			return maskedCall(fn, skip, refs, m);
		};
		const forOpt = (opt: number) => literal(fnText) ? forFn(Number(fnText), opt) ?? "NA()" : `CHOOSE(${fnText},${AGGREGATE_FNS.slice(1).map((_, i) => forFn(i + 1, opt) ?? "NA()").join(",")})`;
		if (literal(optText)) return Number(optText) > 7 ? null : literal(fnText) ? forFn(Number(fnText), Number(optText)) : forOpt(Number(optText));
		return `CHOOSE(${optText}+1,${Array.from({ length: 8 }, (_, o) => forOpt(o)).join(",")})`;
	}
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

/**
 * An AGGREGATE call over only the cells `keep` keeps: through an array the shape of each reference (TRUE to use a cell),
 * or cell by cell for COUNT, COUNTA and PRODUCT, which in IronCalc don't take an array.
 */
function maskedCall(fn: number, skipErrors: boolean, refs: string[], keep: ({ mask: string | null; cells: string[] } | null)[]): string | null {
	const name = AGGREGATE_FNS[fn];
	if (!name) return null;
	if (fn === 2 || fn === 3 || fn === 6) {
		const cells = refs.flatMap((r, i) => keep[i]?.cells ?? [r]);
		if (!cells.length) return "0";
		if (cells.length > 255) return null;
		if (fn === 2) return `COUNT(${cells.join(",")})`;
		if (fn === 3) return skipErrors ? `(COUNTA(${cells.join(",")})-(${cells.map((c) => `ISERROR(${c})`).join("+")}))` : `COUNTA(${cells.join(",")})`;
		return `PRODUCT(${cells.map((c) => (skipErrors ? `IFERROR(${c},1)` : c)).join(",")})`;
	}
	const cells = (r: string, i: number) => {
		const v = skipErrors ? `IFERROR(${r},"")` : r;
		return keep[i]?.mask ? `IF(${keep[i].mask},${v},"")` : v;
	};
	if (fn >= 14) return refs.length === 2 ? `${name}(${cells(refs[0]!, 0)},${refs[1]})` : null;
	return `${name}(${refs.map(cells).join(",")})`;
}

/**
 * A formula with each name in it (Rate, Data!Rate, 'My Sheet'!Twice(3)) put in as `find` gives it, in brackets, where it
 * gives one. `sheet` is the sheet the formula is on, if any; `qualified` is whether the name came with its sheet.
 */
export function inlineNames(formula: string, sheet: string | undefined, find: (sheet: string | undefined, name: string, qualified: boolean) => string | null): string {
	const t = lex(formula);
	const prev = (i: number) => { let j = i - 1; while (at(t, j).k === "ws") j--; return j; };
	const next = (i: number) => { let j = i + 1; while (at(t, j).k === "ws") j++; return j; };
	// What a LET or LAMBDA in it names (LET(Rate,5,Rate*2) as typed, without "_xlpm.") isn't the workbook's name.
	const bound = new Set<string>();
	for (let i = 0; i < t.length; i++) {
		const fn = at(t, i).k === "name" ? at(t, i).v.replace(/^_xlfn\./i, "").toUpperCase() : "";
		if ((fn !== "LET" && fn !== "LAMBDA") || at(t, next(i)).k !== "(") continue;
		const parts = args(t, next(i));
		parts.slice(0, -1).forEach(([a, b], n) => {
			const words = t.slice(a, b).filter((x) => x.k !== "ws");
			if ((fn === "LAMBDA" || n % 2 === 0) && words.length === 1 && words[0]!.k === "name") bound.add(words[0]!.v.toLowerCase());
		});
	}
	let out = "";
	let changed = false;
	for (let i = 0; i < t.length; i++) {
		const tok = at(t, i);
		if (tok.k !== "name" || bound.has(tok.v.toLowerCase())) { out += tok.v; continue; }
		const after = at(t, next(i));
		// A cell or range (Data!A1, A:C), a table (Tbl[Col]) or a sheet's name before its "!".
		if (after.k === "!" || after.k === "bracket") { out += tok.v; continue; }
		const bang = prev(i);
		// One end of a range (Total:B6): a name that's just a cell or range is written as that, without brackets.
		const end = after.k === ":" || at(t, bang).k === ":" || (at(t, bang).k === "!" && at(t, prev(prev(bang))).k === ":");
		const other = at(t, after.k === ":" ? next(next(i)) : prev(bang)).v, column = /^\$?[A-Z]{1,3}$/i;
		if (end && column.test(tok.v) && column.test(other)) { out += tok.v; continue; }
		let to: string | null = null;
		const cell = (x: string | null) => (end && x !== null && !/^(?:(?:'(?:[^']|'')+'|[^'!:(),\s]+)!)?\$?[A-Z]{1,3}\$?\d+$/i.test(x.trim()) ? null : x);
		if (at(t, bang).k === "!") {
			const s = at(t, prev(bang));
			// Not another workbook's ([1]Data!Rate, '[1]Data'!Rate).
			if ((s.k === "sheet" && !s.v.includes("[")) || (s.k === "name" && at(t, prev(prev(bang))).k !== "bracket")) {
				to = cell(find(s.k === "sheet" ? s.v.slice(1, -1).replace(/''/g, "'") : s.v, tok.v, true));
			}
			// This workbook's own name, [0]!Rate.
			else if (s.k === "bracket" && s.v === "[0]") to = cell(find(undefined, tok.v, false));
			// Drop the sheet and "!" already written.
			if (to !== null) out = out.slice(0, out.length - t.slice(prev(bang), i).map((x) => x.v).join("").length);
		} else to = cell(find(sheet, tok.v, false));
		if (to === null) { out += tok.v; continue; }
		if (end) {
			// The second end goes without its sheet, which the first one gives.
			const second = at(t, bang).k === ":" || (at(t, bang).k === "!" && at(t, prev(prev(bang))).k === ":");
			const a1 = /^\$?[A-Z]{1,3}\$?\d+$/i;
			if (second) out += /(?:^|[!(,;+\-*/^&=<>\s])\$?[A-Z]{1,3}\$?\d+\s*:\s*$/i.test(out) ? to.trim().slice(to.trim().lastIndexOf("!") + 1) : to.trim();
			else {
				// Before a name IronCalc works out itself, a cell needs brackets.
				const k = next(next(i)), on = at(t, next(k)).k === "!", name = on ? at(t, next(next(k))).v : at(t, k).v;
				const from = on ? (at(t, k).k === "sheet" ? at(t, k).v.slice(1, -1).replace(/''/g, "'") : at(t, k).v) : sheet;
				out += at(t, k).k !== "name" && !on || a1.test(name) || cell(find(from, name, on)) !== null ? to.trim() : `(${to.trim()})`;
			}
			changed = true;
			continue;
		}
		// IronCalc calls LAMBDA(x,x*2)(3) but not (LAMBDA(x,x*2))(3), so one function call goes in as it is.
		const u = lex(to.trim());
		out += u[0]?.k === "name" && u[1]?.k === "(" && closing(u, 1) === u.length - 1 && u.at(-1)?.k === ")" ? to.trim() : `(${to})`;
		changed = true;
	}
	return changed ? out : formula;
}

/**
 * A formula with its links to other workbooks ([1]Sheet1!A1, '[1]My sheet'!A1:B2, [1]!Rate) pointed elsewhere: `sheet`
 * gives what to write for a linked workbook's sheet and `name` for one of its names, or null to leave a link as it is.
 */
export function relink(formula: string, sheet: (book: number, name: string) => string | null, name: (book: number, name: string, sheet?: string) => string | null): string {
	if (!formula.includes("[")) return formula;
	// Text in quotes is left alone.
	return formula.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part : part.replace(
		// What comes before a link can't be part of a name or a table's column (Sales[Qty]).
		/(^|[^\w\].])(?:'\[(\d+)\]((?:[^']|'')+)'!|\[(\d+)\]([^\s!'[\](),;:+\-*/^&=<>"{}]+)!|\[(\d+)\]!([A-Za-z_\\][\w.\\?]*))([A-Za-z_\\][\w.\\?]*(?![\w(]))?/g,
		(m: string, before: string, qb: string, qs: string, ub: string, us: string, nb: string, nn: string, after: string | undefined) => {
			after ??= "";
			if (nb) { const to = name(Number(nb), nn); return to === null ? m : before + to + after; }
			const book = Number(qb ?? ub), sheetName = qs ? qs.replace(/''/g, "'") : us;
			// A name of that sheet, [1]Sheet1!Rate, rather than its cells (A1, $B:$B, R1C1 aren't names).
			if (after && !/^\$?[A-Za-z]{1,3}\$?\d*$|^R\d*C\d*$/i.test(after)) {
				const to = name(book, after, sheetName);
				return to === null ? m : before + to;
			}
			const to = sheet(book, sheetName);
			return to === null ? m : `${before}${to}!${after}`;
		})).join("");
}

/** A formula with each GETPIVOTDATA call replaced by what `rewrite` makes of its arguments' text, where it makes one. */
export function rewritePivotCalls(formula: string, rewrite: (args: string[]) => string | null): string {
	if (!/GETPIVOTDATA\s*\(/i.test(formula)) return formula;
	const t = lex(formula);
	const write = (a: number, b: number): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			const tok = at(t, i);
			if (tok.k === "name" && /^(?:_xlfn\.)?GETPIVOTDATA$/i.test(tok.v) && at(t, i + 1).k === "(") {
				const close = closing(t, i + 1);
				const parts = args(t, i + 1).map(([x, y]) => write(x, y).trim());
				const done = at(t, close).k === ")" ? rewrite(parts) : null;
				if (done !== null) {
					out += done;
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

const RANGE_END = /^\$?(?:[A-Za-z]{1,3}\$?\d*|\d+)$/;

/** Functions whose every argument is one value: an old formula's range there gives the cell in its own row or column. */
const ONE_VALUE = new Set(("ABS SIGN SQRT EXP LN LOG LOG10 INT ROUND ROUNDUP ROUNDDOWN TRUNC MOD POWER CEILING FLOOR SIN COS TAN ASIN ACOS ATAN ATAN2 DEGREES RADIANS FACT EVEN ODD "
	+ "LEFT RIGHT MID LEN TRIM UPPER LOWER PROPER CLEAN VALUE TEXT FIND SEARCH SUBSTITUTE REPLACE REPT CHAR CODE EXACT CONCATENATE DOLLAR FIXED DATE YEAR MONTH DAY HOUR MINUTE SECOND TIME WEEKDAY "
	+ "DATEVALUE TIMEVALUE ISBLANK ISNUMBER ISTEXT ISNONTEXT ISERROR ISERR ISNA ISLOGICAL NOT IF IFERROR IFNA CHOOSE HYPERLINK").split(" "));
/** Those with only some such arguments, counted from 0. */
const ONE_VALUE_AT: Record<string, (k: number) => boolean> = {
	VLOOKUP: (k) => k !== 1, HLOOKUP: (k) => k !== 1, MATCH: (k) => k !== 1, LOOKUP: (k) => k === 0, INDEX: (k) => k > 0, OFFSET: (k) => k > 0,
	COUNTIF: (k) => k === 1, SUMIF: (k) => k === 1, AVERAGEIF: (k) => k === 1, COUNTIFS: (k) => k % 2 === 1, SUMIFS: (k) => k > 0 && k % 2 === 0, AVERAGEIFS: (k) => k > 0 && k % 2 === 0,
	LARGE: (k) => k === 1, SMALL: (k) => k === 1, RANK: (k) => k !== 1,
};

/**
 * An old formula (not an array formula) as Excel reads it: a range used where one value goes (=B:B, =A1:A9*2,
 * =VLOOKUP(A:A,…), =IF(A:A>1,…)) takes the cell in the formula's own row or column, as "@" asks. Ranges in other
 * functions' arguments are left as they are. A formula with a union (A1:A2,B1:B2) is left too.
 */
export function legacyIntersect(formula: string): string {
	const t = lex(formula);
	const at0 = (i: number) => at(t, i);
	// Each open "(" : the call it belongs to (null for a grouping), which argument it's at, and whether one value goes there.
	const stack: { fn: string | null; arg: number; outer: boolean; one: boolean }[] = [];
	const takes = (fn: string, arg: number) => ONE_VALUE.has(fn) || !!ONE_VALUE_AT[fn]?.(arg);
	let out = "", changed = false, spaced = false, expectOperand = true, braces = 0;
	for (let i = 0; i < t.length; i++) {
		const tok = at0(i);
		const one = !braces && (stack.at(-1)?.one ?? true);
		if (one && expectOperand && (tok.k === "name" || tok.k === "num" || tok.k === "sheet")) {
			let end = operandEnd(t, i);
			// Rows (3:5, Sheet1!3:5), which a reference's parts don't cover.
			const first = tok.k === "num" ? i : at0(i + 1).k === "!" && at0(i + 2).k === "num" ? i + 2 : -1;
			if (first >= 0 && at0(first + 1).k === ":" && at0(first + 2).k === "num") end = first + 3;
			const text = t.slice(i, end).map((x) => x.v).join("");
			const ref = text.replace(/^(?:'(?:[^']|'')*'|[^'!]+)!/, "");
			const parts = ref.split(":");
			if (parts.length === 2 && parts.every((p) => RANGE_END.test(p)) && at0(end).k !== "(" && at0(end).k !== "#") {
				// Both ends rows, or both columns, or both cells: a real range, not a name like A:B that isn't one.
				const kind = (p: string) => (/^\$?\d+$/.test(p) ? "row" : /\d/.test(p) ? "cell" : "col");
				const [a, b] = parts.map(kind);
				if (a === b) {
					out += `@${text}`;
					changed = true;
					i = end - 1;
					expectOperand = false;
					continue;
				}
			}
		}
		const top = stack.at(-1);
		if (tok.k === "(") {
			const before = at0(i - 1), fn = i > 0 && before.k === "name" ? before.v.replace(/^(?:_xlfn\.|_xlws\.)+/i, "").toUpperCase() : null;
			stack.push({ fn, arg: 0, outer: one, one: one && (fn === null || takes(fn, 0)) });
			expectOperand = true;
		} else if (tok.k === ")") {
			stack.pop();
			expectOperand = false;
		} else if (tok.v === "{" || tok.v === "}") {
			braces += tok.v === "{" ? 1 : -1;
			expectOperand = false;
		} else if (tok.k === ",") {
			if (!braces) {
				if (!top || (top.fn === null && top.one)) return formula;
				if (top.fn !== null) top.one = top.outer && takes(top.fn, ++top.arg);
			}
			expectOperand = true;
		} else if (tok.k === "@") {
			// Already intersected: what follows is left as it is.
			expectOperand = false;
		} else if (tok.k === "other") {
			expectOperand = tok.v !== "%";
		} else if (tok.k === "ws") {
			// A space between references intersects them; left as it is. Around operators it means nothing.
			if (one && !expectOperand && (["name", "num", "sheet", "("].includes(at0(i + 1).k))) spaced = true;
		} else {
			expectOperand = false;
		}
		out += tok.v;
	}
	return changed && !spaced ? out : formula;
}

/**
 * SUBTOTAL(1-11, …) as SUBTOTAL(101-111, …): the same when every hidden row of the sheets it reads was hidden by a
 * filter, which both skip. `filteredOnly` says that of a sheet (lowercase; "" for the formula's own). On a sheet that has
 * rows hidden by hand too, which 1-11 count, its ranges leave out the rows the filter hid: `filteredOut` gives those.
 */
export function filteredSubtotals(formula: string, filteredOnly: (sheet: string) => boolean, filteredOut: (sheet: string) => number[] = () => [], unsure = false): string {
	const t = lex(formula);
	let changed = false;
	// Cells Ingot can't tell the rows of, where some rows are filtered out and others hidden by hand: the saved result stays.
	const unknown = `INGOT.UNKNOWN(${formula})`;
	for (let i = 0; i < t.length; i++) {
		const tok = at(t, i);
		if (tok.k !== "name" || !/^(?:_xlfn\.)?SUBTOTAL$/i.test(tok.v) || at(t, i + 1).k !== "(") continue;
		const n = next(t, i + 2);
		const num = at(t, n);
		// The sheets its other arguments read: a reference without one reads the formula's own.
		const close = closing(t, i + 1);
		const sheets = new Set<string>();
		let own = false;
		for (let j = next(t, n + 1) + 1; j < close; j++) {
			const x = at(t, j);
			if ((x.k === "sheet" || x.k === "name") && at(t, j + 1).k === "!") {
				sheets.add(x.v.replace(/^'(.*)'$/, "$1").split("''").join("'").toLowerCase());
				// The rest of the reference (B2:B8) is on that sheet too.
				j = Math.max(j + 1, operandEnd(t, j) - 1);
			} else if (x.k === "name" && at(t, j + 1).k !== "(") own = true;
		}
		if (own) sheets.add("");
		if (num.k === "num" && /^(?:[1-9]|1[01])$/.test(num.v) && at(t, next(t, n + 1)).k === "," && [...sheets].every(filteredOnly)) {
			t[n] = { k: "num", v: String(Number(num.v) + 100) };
			changed = true;
		} else if (num.k === "num" && /^(?:[1-9]|1[01])$/.test(num.v)) {
			for (let j = next(t, n + 1) + 1; j < close; j++) {
				const x = at(t, j), named = (x.k === "sheet" || x.k === "name") && at(t, j + 1).k === "!";
				if (unsure && x.k === "name" && at(t, j + 1).k === "(") return unknown;
				if (!named && (x.k !== "name" || at(t, j + 1).k === "(")) continue;
				const end = operandEnd(t, j), start = named ? j + 2 : j;
				const sheet = named ? x.v.replace(/^'(.*)'$/, "$1").split("''").join("'").toLowerCase() : "";
				const out = shownParts(t.slice(start, end).map((y) => y.v).join(""), filteredOut(sheet), unsure);
				if (out === undefined) return unknown;
				if (out) {
					t[j] = { k: "name", v: out.map((r) => `${named ? `${x.v}!` : ""}${r}`).join(",") };
					for (let k = j + 1; k < end; k++) t[k] = { k: "ws", v: "" };
					changed = true;
				}
				j = Math.max(j, end - 1);
			}
		}
	}
	return changed ? t.map((x) => x.v).join("") : formula;
}

/**
 * A range without the rows in `out` (in order), as the ranges between them; null when it has none of them. Undefined
 * when it isn't cells it can read (a name) and `unsure`, or comes to more parts than a formula takes.
 */
function shownParts(range: string, out: number[], unsure: boolean): string[] | null | undefined {
	const m = /^(\$?[A-Za-z]{1,3})(\$?)(\d+)(?::(\$?[A-Za-z]{1,3})(\$?)(\d+))?$/.exec(range), whole = /^(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})$/.exec(range);
	const rows = /^(\$?)(\d+):(\$?)(\d+)$/.exec(range);
	if (!m && !whole && !rows) return unsure ? undefined : null;
	const a = m ? Number(m[3]) : rows ? Number(rows[2]) : 1, b = m ? Number(m[6] ?? m[3]) : rows ? Number(rows[4]) : 1048576;
	const top = Math.min(a, b), bottom = Math.max(a, b);
	const hidden = out.filter((row) => row >= top && row <= bottom);
	if (!hidden.length) return null;
	const left = m ? m[1]! + m[2]! : whole ? whole[1]! : "", right = m?.[4] ? m[4] + m[5]! : whole ? whole[2]! : left;
	const parts: string[] = [];
	let from = top;
	for (const row of hidden) {
		if (row > from) parts.push(`${left}${from}:${right}${row - 1}`);
		from = row + 1;
	}
	if (from <= bottom) parts.push(`${left}${from}:${right}${bottom}`);
	// With every row filtered out, an empty cell stands for the range: the sheet's last.
	if (!parts.length) return ["XFD1048576"];
	return parts.length <= 250 ? parts : undefined;
}

/** A table, where it sits: what a reference to it (Table1[Sales]) needs to become cells. */
export interface TablePlace { name: string; sheet: string; r1: number; c1: number; r2: number; c2: number; columns: string[]; headerRows: number; totalsRows: number }

/** One [name] of a table reference starting at `i`, with ' escaping the next character: its text and where it ends. */
function tableItem(s: string, i: number): [string, number] | null {
	if (s[i] !== "[") return null;
	let j = i + 1, text = "";
	for (; j < s.length && s[j] !== "]"; j++) {
		if (s[j] === "'") j++;
		text += s[j] ?? "";
	}
	return j < s.length ? [text, j + 1] : null;
}

/** The parts of a table a reference can name besides its columns. */
const SPECIALS = new Set(["#all", "#data", "#headers", "#totals", "#this row"]);

/** The items of a reference's brackets: "[#Headers],[Qty]:[Price]" → ["#Headers", ["Qty", "Price"]]; null if unreadable. */
function tableItems(inner: string): (string | [string, string])[] | null {
	const unescape = (x: string) => x.replace(/'(.)/g, "$1");
	const s = inner.trim();
	if (!s.startsWith("[")) {
		// Table1[Qty], Table1[#All], Table1[@Qty], Table1[@[Unit price]], Table1[@]
		if (s.startsWith("@")) {
			const rest = s.slice(1).trim();
			const col = rest.startsWith("[") ? tableItem(rest, 0) : null;
			if (col) return ["#This Row", [col[0], col[0]]];
			return rest ? ["#This Row", [unescape(rest), unescape(rest)]] : ["#This Row"];
		}
		if (SPECIALS.has(s.toLowerCase())) return [s];
		return s ? [[unescape(s), unescape(s)]] : [];
	}
	const out: (string | [string, string])[] = [];
	let i = 0;
	while (i < s.length) {
		while (s[i] === " " || s[i] === ",") i++;
		if (i >= s.length) break;
		const a = tableItem(s, i);
		if (!a) return null;
		i = a[1];
		while (s[i] === " ") i++;
		if (SPECIALS.has(a[0].toLowerCase()) && s[i - a[0].length - 1] !== "'") {
			out.push(a[0]);
			continue;
		}
		if (s[i] === ":") {
			i++;
			while (s[i] === " ") i++;
			const b = tableItem(s, i);
			if (!b) return null;
			i = b[1];
			out.push([a[0], b[0]]);
		} else out.push([a[0], a[0]]);
	}
	return out;
}

/**
 * Table references (Table1[Sales], Table1[[#This Row],[Qty]], Table1[[#Headers],[A]:[C]]) as the cells they stand for,
 * for a formula in `row`. A table the list doesn't have is left as it is.
 */
export function tableRefs(formula: string, tables: TablePlace[], row: number | undefined): string {
	if (!tables.length) return formula;
	const t = lex(formula);
	let out = "", changed = false;
	for (let i = 0; i < t.length; i++) {
		const tok = at(t, i), b = at(t, i + 1);
		// A table's name on its own (ROWS(Table1)) is its data.
		const alone = b.k !== "bracket" && b.k !== "(" && b.k !== "!";
		const table = tok.k === "name" && at(t, i - 1).k !== "!" ? tables.find((x) => x.name.toLowerCase() === tok.v.toLowerCase()) : undefined;
		const items = !table ? null : alone ? [] : b.k === "bracket" ? tableItems(b.v.slice(1, -1)) : null;
		if (!table || !items) {
			out += tok.v;
			continue;
		}
		const dataFrom = table.r1 + table.headerRows, dataTo = table.r2 - table.totalsRows;
		const specials = items.filter((x): x is string => typeof x === "string").map((x) => x.toLowerCase());
		const cols = items.filter((x): x is [string, string] => typeof x !== "string");
		let r1 = dataFrom, r2 = dataTo, bad = false;
		if (specials.length) {
			const parts: [number, number][] = [];
			for (const sp of specials) {
				if (sp === "#all") parts.push([table.r1, table.r2]);
				else if (sp === "#data") parts.push([dataFrom, dataTo]);
				else if (sp === "#headers" && table.headerRows) parts.push([table.r1, dataFrom - 1]);
				else if (sp === "#totals" && table.totalsRows) parts.push([dataTo + 1, table.r2]);
				else if (sp === "#this row" && row !== undefined && row >= dataFrom && row <= dataTo) parts.push([row, row]);
				else bad = true;
			}
			if (!bad) {
				r1 = Math.min(...parts.map((p) => p[0]));
				r2 = Math.max(...parts.map((p) => p[1]));
			}
		}
		let c1 = table.c1, c2 = table.c2;
		if (cols.length) {
			const idx = (n: string) => table.columns.findIndex((c) => c.toLowerCase() === n.toLowerCase());
			const found = cols.flatMap(([a, z]) => [idx(a), idx(z)]);
			if (found.some((x) => x < 0)) bad = true;
			else {
				c1 = table.c1 + Math.min(...found);
				c2 = table.c1 + Math.max(...found);
			}
		}
		if (r1 > r2) bad = true;
		const cell = (r: number, c: number) => `$${columnName(c)}$${r}`;
		out += bad ? "#REF!" : `'${table.sheet.split("'").join("''")}'!${cell(r1, c1)}${r1 === r2 && c1 === c2 ? "" : `:${cell(r2, c2)}`}`;
		changed = true;
		if (!alone) i++;
	}
	return changed ? out : formula;
}

function columnName(n: number): string {
	let s = "";
	for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
	return s;
}

/**
 * A formula with its 3-D references (SUM(Jan:Dec!B5), the same cells on a run of sheets) written out sheet by sheet:
 * SUM(Jan!B5,Feb!B5,…). Excel takes them only in functions like SUM, AVERAGE, COUNT, MAX and MIN, where that's the same.
 * `sheets` is the workbook's sheets in order; a reference naming a sheet it doesn't have is left as it is.
 */
export function expandSheetRuns(formula: string, sheets: string[]): string {
	if (!formula.includes(":") || !formula.includes("!")) return formula;
	const lower = sheets.map((s) => s.toLowerCase());
	const quote = (s: string) => (/^[A-Za-z_][\w.]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) ? s : `'${s.split("'").join("''")}'`);
	return formula.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part : part.replace(
		/(^|[(,;\s])(?:'((?:[^']|'')+):((?:[^']|'')+)'|([A-Za-z_][\w.]*):([A-Za-z_][\w.]*))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)(?![\w(])/g,
		(m: string, before: string, qa: string, qb: string, ua: string, ub: string, cells: string) => {
			const a = lower.indexOf((qa ?? ua).split("''").join("'").toLowerCase()), b = lower.indexOf((qb ?? ub).split("''").join("'").toLowerCase());
			if (a < 0 || b < 0) return m;
			const run = sheets.slice(Math.min(a, b), Math.max(a, b) + 1);
			return before + run.map((s) => `${quote(s)}!${cells}`).join(",");
		})).join("");
}

/**
 * Renames defined names or tables in a formula: `rename` gets each name and the sheet it's qualified with (Sheet1!Name),
 * or null when it's on its own, and gives the new name or null to leave it.
 */
export function renameNames(formula: string, rename: (name: string, sheet: string | null) => string | null): string {
	const t = lex(formula);
	let changed = false;
	t.forEach((tok, i) => {
		if (tok.k !== "name" || at(t, i + 1).k === "!" || /^_xl(?:pm|fn|ws|eta)\./i.test(tok.v)) return;
		const qualified = at(t, i - 1).k === "!";
		const q = qualified ? at(t, i - 2) : null;
		const sheet = !q ? null : q.k === "sheet" ? q.v.slice(1, -1).replace(/''/g, "'") : q.v;
		const to = rename(tok.v, sheet);
		if (to !== null && to !== tok.v) {
			tok.v = to;
			changed = true;
		}
	});
	return changed ? t.map((x) => x.v).join("") : formula;
}

/** Days from 1900's count to 1904's: 1 January 1904 is day 1462 counting from 1900, and day 0 counting from 1904. */
const SHIFT_1904 = 1462;

/** Which arguments (from 1) of each function are dates, and whether it gives a date. */
const DATE_ARGS: Record<string, { reads: number[]; gives?: boolean }> = {
	DATE: { reads: [], gives: true }, DATEVALUE: { reads: [], gives: true }, TODAY: { reads: [], gives: true }, NOW: { reads: [], gives: true },
	DAY: { reads: [1] }, MONTH: { reads: [1] }, YEAR: { reads: [1] }, WEEKDAY: { reads: [1] }, WEEKNUM: { reads: [1] }, ISOWEEKNUM: { reads: [1] },
	DAYS: { reads: [1, 2] }, DAYS360: { reads: [1, 2] }, DATEDIF: { reads: [1, 2] }, YEARFRAC: { reads: [1, 2] },
	EDATE: { reads: [1], gives: true }, EOMONTH: { reads: [1], gives: true },
	WORKDAY: { reads: [1, 3], gives: true }, "WORKDAY.INTL": { reads: [1, 4], gives: true },
	NETWORKDAYS: { reads: [1, 2, 3] }, "NETWORKDAYS.INTL": { reads: [1, 2, 4] },
	XNPV: { reads: [3] }, XIRR: { reads: [2] },
	ACCRINT: { reads: [1, 2, 3] }, ACCRINTM: { reads: [1, 2] }, AMORDEGRC: { reads: [2, 3] }, AMORLINC: { reads: [2, 3] },
	COUPDAYBS: { reads: [1, 2] }, COUPDAYS: { reads: [1, 2] }, COUPDAYSNC: { reads: [1, 2] }, COUPNUM: { reads: [1, 2] },
	COUPNCD: { reads: [1, 2], gives: true }, COUPPCD: { reads: [1, 2], gives: true },
	DISC: { reads: [1, 2] }, DURATION: { reads: [1, 2] }, INTRATE: { reads: [1, 2] }, MDURATION: { reads: [1, 2] },
	PRICE: { reads: [1, 2] }, PRICEDISC: { reads: [1, 2] }, RECEIVED: { reads: [1, 2] }, TBILLEQ: { reads: [1, 2] },
	TBILLPRICE: { reads: [1, 2] }, TBILLYIELD: { reads: [1, 2] }, YIELD: { reads: [1, 2] }, YIELDDISC: { reads: [1, 2] },
	PRICEMAT: { reads: [1, 2, 3] }, YIELDMAT: { reads: [1, 2, 3] },
	ODDFPRICE: { reads: [1, 2, 3, 4] }, ODDFYIELD: { reads: [1, 2, 3, 4] }, ODDLPRICE: { reads: [1, 2, 3] }, ODDLYIELD: { reads: [1, 2, 3] },
};

/** Which arguments (from 1) are criteria (">=1/1/2024"). */
const CRITERIA: Record<string, (n: number) => boolean> = {
	COUNTIF: (n) => n === 2, SUMIF: (n) => n === 2, AVERAGEIF: (n) => n === 2,
	COUNTIFS: (n) => n % 2 === 0,
	SUMIFS: (n) => n >= 3 && n % 2 === 1, AVERAGEIFS: (n) => n >= 3 && n % 2 === 1, MAXIFS: (n) => n >= 3 && n % 2 === 1, MINIFS: (n) => n >= 3 && n % 2 === 1,
};

/** A date counted from 1904 as IronCalc, which counts from 1900, takes it; text of a date it reads itself, and text of a
 *  number ("43831") is a number counted from 1904. */
const read1904 = (x: string) => `_xlfn.LET(_xlpm.ingot_d,${x},IF(ISTEXT(_xlpm.ingot_d)*ISNUMBER(DATEVALUE(_xlpm.ingot_d)),_xlpm.ingot_d,IF(_xlpm.ingot_d<0,#NUM!,_xlpm.ingot_d+${SHIFT_1904})))`;

/** What Ingot gives when it can't tell, so the value Excel saved stays (an error Ingot reads as IronCalc's gap). */
const GIVE_UP = "#NAME?";

/**
 * A formula from a workbook that counts days from 1904 (some made on a Mac), for IronCalc, which counts from 1900:
 * dates going into date functions are moved on to 1900's count, and dates coming out moved back, as are text read as a
 * date (VALUE, criteria like ">=1/1/2024") and TEXT showing a date. Everything else works the same either way.
 */
export function dates1904(formula: string): string {
	if (!/[A-Za-z]\s*\(/.test(formula)) return formula;
	const t = lex(formula);
	const split = (open: number, close: number): [number, number][] => {
		const out: [number, number][] = [];
		let depth = 0, start = open + 1;
		for (let i = open + 1; i < close; i++) {
			const k = at(t, i);
			if (k.k === "(" || k.v === "{") depth++;
			else if (k.k === ")" || k.v === "}") depth--;
			else if (k.k === "," && depth === 0) { out.push([start, i]); start = i + 1; }
		}
		out.push([start, close]);
		return out;
	};
	const write = (a: number, b: number): string => {
		let out = "";
		for (let i = a; i < b; i++) {
			const tok = at(t, i);
			const open = tok.k === "name" ? next(t, i + 1) : -1;
			if (open < 0 || at(t, open).k !== "(" || at(t, i - 1).k === "!") { out += tok.v; continue; }
			const fn = tok.v.replace(/^_xlfn\.(?:_xlws\.)?/i, "").toUpperCase();
			const dates = DATE_ARGS[fn], criteria = CRITERIA[fn];
			if (!dates && !criteria && fn !== "TEXT" && fn !== "VALUE") { out += tok.v; continue; }
			const close = closing(t, open);
			const parts = split(open, close).map(([x, y]) => write(x, y));
			const ins = new Set(dates?.reads ?? []);
			const args = parts.map((p, n) => {
				if (p.trim() === "") return p;
				if (ins.has(n + 1)) return read1904(p);
				// Sums of TRUEs rather than OR, which would make one answer of a list of criteria.
				if (criteria?.(n + 1)) return `_xlfn.LET(_xlpm.ingot_c,${p},IF(ISTEXT(_xlpm.ingot_c),_xlfn.LET(_xlpm.ingot_n,IF((LEFT(_xlpm.ingot_c,2)=">=")+(LEFT(_xlpm.ingot_c,2)="<=")+(LEFT(_xlpm.ingot_c,2)="<>"),2,IF((LEFT(_xlpm.ingot_c,1)=">")+(LEFT(_xlpm.ingot_c,1)="<")+(LEFT(_xlpm.ingot_c,1)="="),1,0)),_xlpm.ingot_r,MID(_xlpm.ingot_c,_xlpm.ingot_n+1,LEN(_xlpm.ingot_c)),IF(ISNUMBER(DATEVALUE(_xlpm.ingot_r)),LEFT(_xlpm.ingot_c,_xlpm.ingot_n)&(VALUE(_xlpm.ingot_r)-${SHIFT_1904}),_xlpm.ingot_c)),_xlpm.ingot_c))`;
				return p;
			});
			let call = `${tok.v}(${args.join(",")})`;
			if (fn === "TEXT" && args.length === 2) {
				const f = lex(args[1]!.trim());
				const literal = f.length === 1 && f[0]!.k === "str" ? formatReads(f[0]!.v.slice(1, -1).replace(/""/g, '"')) : undefined;
				// The format goes in as written: through LET, an empty cell would be 0 rather than "".
				const shifted = `${tok.v}(IF(ISTEXT(_xlpm.ingot_v),_xlpm.ingot_v,_xlpm.ingot_v+${SHIFT_1904}),${args[1]})`;
				if (literal === "number") call = `${tok.v}(${args.join(",")})`;
				else if (literal === "date") call = `_xlfn.LET(_xlpm.ingot_v,${args[0]},${shifted})`;
				else if (literal === null) call = GIVE_UP;
				// A format from a cell: one with no words, colours, sections or padding Ingot can tell apart, or it gives up. FIND,
				// as SEARCH takes * as any text.
				else call = `_xlfn.LET(_xlpm.ingot_v,${args[0]},_xlpm.ingot_f,${args[1]},IF(OR(ISNUMBER(FIND("""",_xlpm.ingot_f)),ISNUMBER(FIND("\\",_xlpm.ingot_f)),ISNUMBER(FIND("[",_xlpm.ingot_f)),ISNUMBER(FIND(";",_xlpm.ingot_f)),ISNUMBER(FIND("*",_xlpm.ingot_f)),ISNUMBER(FIND("_",_xlpm.ingot_f))),${GIVE_UP},IF(OR(LOWER(_xlpm.ingot_f)="general",AND(ISERROR(SEARCH("y",_xlpm.ingot_f)),ISERROR(SEARCH("m",_xlpm.ingot_f)),ISERROR(SEARCH("d",_xlpm.ingot_f)),ISERROR(SEARCH("h",_xlpm.ingot_f)),ISERROR(SEARCH("s",_xlpm.ingot_f)))),${tok.v}(_xlpm.ingot_v,${args[1]}),${shifted})))`;
			} else if (fn === "VALUE" && args.length === 1) {
				call = `_xlfn.LET(_xlpm.ingot_v,${args[0]},IF(AND(ISTEXT(_xlpm.ingot_v),ISNUMBER(DATEVALUE(_xlpm.ingot_v))),${tok.v}(_xlpm.ingot_v)-${SHIFT_1904},${tok.v}(_xlpm.ingot_v)))`;
			} else if (dates?.gives) call = `(${call}-${SHIFT_1904})`;
			out += call;
			i = close;
		}
		return out;
	};
	return write(0, t.length);
}
