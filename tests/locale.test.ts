import { test } from "node:test";
import assert from "node:assert/strict";
import { LOCALES, englishFormula, englishInput, localFormula, localInput, numberStyle } from "../src/locale";
import type { Locale } from "../src/locale";
import { LOCALE_NAMES } from "../src/locale-names";
import { MORE_NAMES } from "../src/locale-more";
import { boolText, formatNumber, setNumberStyle } from "../src/format";
import { typedValue } from "../src/typed";

const { de, fr, es, it } = LOCALES;
const gb = LOCALES["en-GB"], us = LOCALES["en-US"];

test("formulas go into another language and back, as IronCalc reads them", () => {
	const cases: [string, string][] = [
		["SUM(1.5,2)", "SUMME(1,5;2)"],
		["IF(A2>0,\"a,b;c 1.5\",FALSE)", "WENN(A2>0;\"a,b;c 1.5\";FALSCH)"],
		["SUM('Q1, 2.5'!A1:A3,Sheet2!$B$1,$1:$3)", "SUMME('Q1, 2.5'!A1:A3;Sheet2!$B$1;$1:$3)"],
		["VLOOKUP(1,B:C,2,FALSE)+Sales[Amount]", "SVERWEIS(1;B:C;2;FALSCH)+Sales[Amount]"],
		["IFERROR(1/0,#N/A)&TRUE", "WENNFEHLER(1/0;#NV)&WAHR"],
		["Z.TEST(A1:A9,0.5)*1E-3+.25", "G.TEST(A1:A9;0,5)*1E-3+,25"],
		["LOG10(A1)+myName+TRUE!A1", "LOG10(A1)+myName+TRUE!A1"],
		["SUM((A1,B2))", "SUMME((A1;B2))"],
	];
	for (const [en, local] of cases) {
		assert.equal(localFormula(en, de), local, en);
		assert.equal(englishFormula(local, de), en, local);
	}
	assert.equal(localFormula("SUM(1.5,2)", fr), "SOMME(1,5;2)");
	assert.equal(englishFormula("si(vrai;1,5;faux)", fr), "IF(TRUE,1.5,FALSE)");
	assert.equal(englishFormula("SUMA(1,5;2)", es), "SUM(1.5,2)");
	assert.equal(englishFormula("SOMMA(1,5;2)", it), "SUM(1.5,2)");
	// An English name typed in German still works, and English (UK) writes formulas as English (US) does.
	assert.equal(englishFormula("SUM(1;2)", de), "SUM(1,2)");
	assert.equal(localFormula("SUM(1.5,2)", gb), "SUM(1.5,2)");
});

test("what's typed in a cell reads as the locale has it", () => {
	assert.equal(englishInput("1,5", de), "1.5");
	assert.equal(englishInput("-1.234.567,25", de), "-1234567.25");
	assert.equal(englishInput("12,5%", de), "12.5%");
	assert.equal(englishInput("1 234,5", fr), "1234.5");
	assert.equal(englishInput("25.12.2026", de), "2026-12-25");
	assert.equal(englishInput("1.5", de), "5/1");
	assert.equal(englishInput("25/12/26 14:30", gb), "2026-12-25 14:30");
	assert.equal(englishInput("3/4", gb), "4/3");
	assert.equal(englishInput("falsch", de), "FALSE");
	assert.equal(englishInput("1,5 kg", de), "1,5 kg");
	assert.equal(englishInput("'1,5", de), "'1,5");
	assert.equal(englishInput("=summe(1,5;A1)", de), "=SUM(1.5,A1)");
	assert.equal(englishInput("1,5", us), "1,5");
	assert.equal(localInput("1.5", de), "1,5");
	assert.equal(localInput("=SUM(1.5,2)", de), "=SUMME(1,5;2)");
	assert.equal(localInput("2026-12-25", de), "2026-12-25");
	assert.equal(localInput("TRUE", fr), "VRAI");
	// What the editor shows and what's then saved are the same value.
	const day = typedValue(englishInput("25.12.2026", de)).value;
	assert.equal(day, typedValue("12/25/2026").value);
	assert.equal(typedValue(englishInput("1.234,5", de)).value, 1234.5);
});

test("numbers, dates and TRUE show as the locale has them", () => {
	try {
		setNumberStyle(numberStyle(de));
		assert.equal(formatNumber(1234567.891, "#,##0.00"), "1.234.567,89");
		assert.equal(formatNumber(0.125, "General"), "0,125");
		assert.equal(formatNumber(0.125, "0.0%"), "12,5%");
		assert.equal(formatNumber(46016, "dddd, d. mmmm yyyy"), "Donnerstag, 25. Dezember 2025");
		assert.equal(formatNumber(46016.5, "hh:mm:ss.00"), "12:00:00,00");
		assert.equal(boolText(true), "WAHR");
		setNumberStyle(numberStyle(fr));
		assert.equal(formatNumber(1234.5, "#,##0.0"), "1\u00a0234,5");
		assert.equal(formatNumber(46016, "mmmm"), "décembre");
		assert.equal(numberStyle(gb), null);
	} finally {
		setNumberStyle(null);
	}
	assert.equal(formatNumber(1234.5, "#,##0.0"), "1,234.5");
	assert.equal(boolText(false), "FALSE");
});

test("what a locale can't read stays text, and names IronCalc gives two functions stay English", () => {
	assert.equal(englishInput("1/13/2026", gb), "'1/13/2026");
	assert.equal(englishInput("12.50", de), "'12.50");
	assert.equal(englishInput("12.5", de), "5/12");
	assert.equal(englishFormula(localFormula("TBILLEQ(A1,A2,A3)+YIELDDISC(A1,A2,A3,A4)", fr), fr), "TBILLEQ(A1,A2,A3)+YIELDDISC(A1,A2,A3,A4)");
	assert.equal(englishFormula(localFormula("RECEIVED(A1,A2,A3,A4)+XNPV(A1,A2,A3)", es), es), "RECEIVED(A1,A2,A3,A4)+XNPV(A1,A2,A3)");
});

test("money, brackets, spaced percents and other dates are read, or stay text", () => {
	const value = (s: string, loc = de) => typedValue(englishInput(s, loc)).value;
	assert.equal(value("1.500,00 €"), 1500);
	assert.equal(value("1,500 €"), 1.5);
	assert.equal(value("(1,5)"), -1.5);
	assert.equal(value("12,5 %"), 0.125);
	assert.equal(value("1 500 €", fr), 1500);
	assert.equal(value("1,234,567"), "1,234,567");
	const day = typedValue("2026-12-05").value;
	for (const s of ["05-12-2026", "05/12/2026", "5.12.26", "5. Dez 2026", "2026/12/05"]) assert.equal(value(s), day, s);
	for (const s of ["05-12-2026", "5/12/2026", "5 Dec 2026"]) assert.equal(value(s, gb), day, s);
	assert.equal(value("5 déc 2026", fr), day);
	assert.equal(value("31.2."), "31.2.");
	assert.equal(value("1 1/2"), 1.5);
	// A date with a time doesn't show month first where days come first.
	assert.equal(typedValue(englishInput("5 Dec 2026 10:30", gb)).numFmt, "yyyy-mm-dd h:mm");
});

test("functions IronCalc doesn't translate have Excel's names, each its own", () => {
	const cases: [Locale, string, string][] = [
		[de, "RANK(A1,A1:A9)", "RANG(A1;A1:A9)"], [de, "FREQUENCY(A1:A9,B1:B3)", "HÄUFIGKEIT(A1:A9;B1:B3)"], [fr, "XMATCH(1,A1:A9)", "EQUIVX(1;A1:A9)"],
		[it, "LINEST(A1:A9)", "REGR.LIN(A1:A9)"], [es, "PERCENTILE(A1:A9,0.5)", "PERCENTIL(A1:A9;0,5)"],
	];
	for (const [loc, en, local] of cases) {
		assert.equal(localFormula(en, loc), local);
		assert.equal(englishFormula(local, loc), en);
	}
	for (const [lang, more] of Object.entries(MORE_NAMES)) {
		const all = { ...LOCALE_NAMES[lang]!.fns, ...more };
		assert.equal(new Set(Object.values(all)).size, Object.keys(all).length, `${lang} gives a name to two functions`);
		for (const [en, local] of Object.entries(more)) assert.ok(!(local in all) || local === en, `${lang} ${local} is another function's English name`);
	}
});

test("a name spelled like the language's TRUE stays a name", () => {
	const names = new Set(["vero"]);
	assert.equal(englishFormula("Vero+1", it, names), "Vero+1");
	assert.equal(englishFormula("Vero+1", it), "TRUE+1");
	assert.equal(englishInput("=SE(FALSO;Vero;1)", it, names), "=IF(FALSE,Vero,1)");
	assert.equal(localFormula("IF(TRUE,Vero,1)", it, names), "SE(TRUE;Vero;1)");
	assert.equal(englishFormula("SE(TRUE;Vero;1)", it, names), "IF(TRUE,Vero,1)");
});
