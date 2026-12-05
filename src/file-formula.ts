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
	"FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAUSS", "GAMMALN",
	"GAMMALN.PRECISE", "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH",
	"IMSEC", "IMSINH", "IMTAN", "ISFORMULA", "ISOMITTED", "ISOWEEKNUM", "LAMBDA", "LET", "LOGNORM.DIST",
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
	["name", /[A-Za-z_\\$][\w.$]*/y],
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
