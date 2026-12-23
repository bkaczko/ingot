// Makes src/locale-names.ts: Excel's function names, TRUE and FALSE, and error values in the languages IronCalc
// knows, as IronCalc translates them, so formulas typed in those languages read as IronCalc (and Excel) read them.
// Run with: node scripts/locale-names.mjs
import { readFileSync, writeFileSync } from "fs";
import init, { Model } from "@ironcalc/wasm";

await init({ module_or_path: readFileSync("node_modules/@ironcalc/wasm/wasm_bg.wasm") });
const src = ["src/file-formula.ts", "src/xls-rules.ts", "src/ods-write.ts"].map((f) => readFileSync(f, "utf8")).join("\n");
// Excel's functions: those Ingot's other lists name, and the Analysis ToolPak's and others they leave out.
const MORE = [
	"ACCRINT", "ACCRINTM", "AMORDEGRC", "AMORLINC", "ASC", "AVERAGEIF", "AVERAGEIFS", "BESSELI", "BESSELJ", "BESSELK",
	"BESSELY", "BIN2DEC", "BIN2HEX", "BIN2OCT", "COMPLEX", "CONVERT", "COUNTIFS", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC",
	"COUPNCD", "COUPNUM", "COUPPCD", "CUBEMEMBER", "CUBEVALUE", "CUMIPMT", "CUMPRINC", "DBCS", "DEC2BIN", "DEC2HEX",
	"DEC2OCT", "DELTA", "DISC", "DOLLARDE", "DOLLARFR", "DURATION", "EDATE", "EFFECT", "EOMONTH", "ERF", "ERFC",
	"FACTDOUBLE", "FINDB", "GCD", "GESTEP", "GETPIVOTDATA", "HEX2BIN", "HEX2DEC", "HEX2OCT", "IFERROR", "IMABS",
	"IMAGINARY", "IMARGUMENT", "IMCONJUGATE", "IMCOS", "IMDIV", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMPOWER",
	"IMPRODUCT", "IMREAL", "IMSIN", "IMSQRT", "IMSUB", "IMSUM", "INFO", "INTRATE", "ISEVEN", "ISODD", "JIS", "LCM",
	"LEFTB", "LENB", "MDURATION", "MIDB", "MROUND", "MULTINOMIAL", "NETWORKDAYS", "NOMINAL", "OCT2BIN", "OCT2DEC",
	"OCT2HEX", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD", "PHONETIC", "PRICE", "PRICEDISC", "PRICEMAT",
	"QUOTIENT", "RANDBETWEEN", "RECEIVED", "REPLACEB", "RIGHTB", "RTD", "SEARCHB", "SERIESSUM", "SQRTPI", "SUMIFS",
	"TBILLEQ", "TBILLPRICE", "TBILLYIELD", "WEEKNUM", "WORKDAY", "XIRR", "XNPV", "YEARFRAC", "YIELD", "YIELDDISC",
	"YIELDMAT",
];
const names = [...new Set([...[...src.matchAll(/"([A-Z][A-Z0-9]*(?:\.[A-Z0-9]+)*)"/g)].map((m) => m[1]), ...MORE])].sort();
const LANGS = ["de", "fr", "it", "es"];
const ERRORS = ["#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NAME?", "#NULL!", "#SPILL!", "#CALC!"];
// Excel's error values in each language; IronCalc reads most of them but writes them in English, so each is kept only
// once IronCalc reads it as the English one.
const LOCAL_ERRORS = {
	de: ["#NV", "#WERT!", "#BEZUG!", "#DIV/0!", "#ZAHL!", "#NAME?", "#NULL!", "#ÜBERLAUF!", "#BERECHNEN!"],
	fr: ["#N/A", "#VALEUR!", "#REF!", "#DIV/0!", "#NOMBRE!", "#NOM?", "#NUL!", "#PROPAGATION!", "#CALC!"],
	it: ["#N/D", "#VALORE!", "#RIF!", "#DIV/0!", "#NUM!", "#NOME?", "#NULLO!", "#ESPANSIONE!", "#CALC!"],
	es: ["#N/A", "#¡VALOR!", "#¡REF!", "#¡DIV/0!", "#¡NUM!", "#¿NOMBRE?", "#¡NULO!", "#¡DESBORDAMIENTO!", "#¡CALC!"],
};
const out = {};
for (const lang of LANGS) {
	const m = new Model("x", "en", "UTC", "en");
	const all = [...names.map((n) => `=${n}()`), "=TRUE", "=FALSE"];
	all.forEach((f, i) => m.setUserInput(0, i + 1, 1, f));
	m.setLanguage(lang);
	const fns = {}, words = {};
	all.forEach((f, i) => {
		const got = m.getCellContent(0, i + 1, 1).slice(1);
		const en = f.slice(1).replace(/\(\)$/, "");
		const local = got.replace(/\(\)$/, "");
		// IronCalc lowercases a name it doesn't know.
		if (local !== local.toUpperCase() || local === en) return;
		if (f.endsWith("()")) fns[en] = local;
		else words[en] = local;
	});
	// A name IronCalc gives two functions (TAUX.ESCOMPTE.R in French) couldn't be read back, so both keep their English names.
	const count = {};
	for (const local of Object.values(fns)) count[local] = (count[local] ?? 0) + 1;
	for (const [en, local] of Object.entries(fns)) if (count[local] > 1) delete fns[en];
	const back = new Model("x", lang, "UTC", lang);
	LOCAL_ERRORS[lang].forEach((e, i) => back.setUserInput(0, i + 1, 1, `=${e}`));
	back.setLanguage("en");
	back.setLocale("en");
	LOCAL_ERRORS[lang].forEach((e, i) => {
		if (e !== ERRORS[i] && back.getCellContent(0, i + 1, 1) === `=${ERRORS[i]}`) words[ERRORS[i]] = e;
	});
	out[lang] = { fns, words };
}
const body = `// Made by scripts/locale-names.mjs from IronCalc ${JSON.parse(readFileSync("node_modules/@ironcalc/wasm/package.json", "utf8")).version}; don't edit by hand.

/** By language: functions whose names differ from English, and TRUE, FALSE and error values. */
export const LOCALE_NAMES: Record<string, { fns: Record<string, string>; words: Record<string, string> }> = ${JSON.stringify(out, null, "\t")};
`;
writeFileSync("src/locale-names.ts", body);
console.log(LANGS.map((l) => `${l}: ${Object.keys(out[l].fns).length} functions, ${JSON.stringify(out[l].words)}`).join("\n"), "of", names.length);
