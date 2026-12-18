import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { Calculator, fromFileFormula, resultEdits, toFileFormula } from "../src/calc";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const load = (name: string) => readWorkbook(readFileSync(`tests/fixtures/${name}`), parseXml);

test("agrees with the values Excel-compatible apps saved", async () => {
	const calc = new Calculator(await load("ironcalc-budget.xlsx"));
	assert.deepEqual(calc.changedFormulaCells(), []);
	calc.free();
});

test("calculates files saved without values", async () => {
	// openpyxl writes formulas with no results; the fixture's numbers are Rent 1500/1500, Food 420.5/380.25, Fun 200/260.
	const calc = new Calculator(await load("openpyxl-budget.xlsx"));
	const got = new Map(calc.changedFormulaCells().map((c) => [`${c.sheet}!${c.ref}`, c.value]));
	assert.equal(got.get("Budget!D2"), 3000);
	assert.equal(got.get("Budget!D3"), 800.75);
	assert.equal(got.get("Budget!D4"), 460);
	assert.ok(Math.abs((got.get("Budget!E2") as number) - 3000 / 4260.75) < 1e-12);
	assert.equal(got.get("Net Worth!B2"), 4260.75);
	calc.free();
});

test("recalculates dependents after an edit, across sheets", async () => {
	const calc = new Calculator(await load("ironcalc-budget.xlsx"));
	calc.set("Budget", "B2", "2000");
	const changed = new Map(calc.changedFormulaCells().map((c) => [`${c.sheet}!${c.ref}`, c.value]));
	assert.equal(changed.get("Budget!D2"), 3500);
	assert.equal(changed.get("Summary!A1"), 4300);
	calc.set("Budget", "C2", "'text now");
	assert.equal(calc.value("Budget", "C2"), "text now");
	calc.free();
});

test("adds and strips Excel's prefix for newer functions", () => {
	assert.equal(toFileFormula('XLOOKUP(A1,B:B,C:C)&"xlookup("'), '_xlfn.XLOOKUP(A1,B:B,C:C)&"xlookup("');
	assert.equal(toFileFormula("SUM(A1:A3)"), "SUM(A1:A3)");
	assert.equal(fromFileFormula("_xlfn.IFS(A1>0,1)"), "IFS(A1>0,1)");
});

test("follows formulas typed after the workbook was read", () => {
	const wb = { sheets: [{ name: "S", cells: new Map(), rows: 0, cols: 0 }], names: [], date1904: false };
	const calc = new Calculator(wb);
	calc.set("S", "A1", "1");
	calc.set("S", "A2", "=A1*2");
	calc.changedFormulaCells();
	calc.set("S", "A1", "10");
	assert.deepEqual(calc.changedFormulaCells(), [{ sheet: "S", ref: "A2", value: 20, trusted: true }]);
	calc.set("S", "A2", "7");
	calc.set("S", "A1", "11");
	assert.deepEqual(calc.changedFormulaCells(), [], "and stops once it's typed over");
	calc.free();
});

test("AGGREGATE is calculated as the function it names, skipping errors when asked", async () => {
	const { engineFormula } = await import("../src/file-formula");
	assert.equal(engineFormula("AGGREGATE(9,6,A1:A6)"), 'SUM(IFERROR(A1:A6,""))');
	assert.equal(engineFormula("1+aggregate(14, 6, A1:A6, 2)"), '1+LARGE(IFERROR(A1:A6,""),2)');
	// Skipping errors over a whole column or row, or every choice over one, is too slow for IronCalc: left as it is.
	assert.equal(engineFormula("AGGREGATE(9,6,H:H)"), "AGGREGATE(9,6,H:H)");
	assert.equal(engineFormula("AGGREGATE(9,6,Data!$2:$2)"), "AGGREGATE(9,6,Data!$2:$2)");
	assert.equal(engineFormula("AGGREGATE(B1,6,H:H)"), "AGGREGATE(B1,6,H:H)");
	assert.equal(engineFormula("AGGREGATE(9,4,H:H)"), "SUM(H:H)");
	assert.equal(engineFormula("AGGREGATE(4,4,A1:A6,B1)"), "MAX(A1:A6,B1)");
	assert.match(engineFormula("AGGREGATE(B1,6,A1:A6)"), /^IF\(true,CHOOSE\(B1,AVERAGE\(IFERROR/, "a function number from a cell");
	assert.equal(engineFormula("AGGREGATE(6,6,A1:A6)"), "PRODUCT(A1:A6)");
	assert.equal(engineFormula("SUM(AGGREGATE(1,0,A1:A2),2)"), "SUM(AVERAGE(A1:A2),2)");

	const wb = await load("openpyxl-budget.xlsx");
	const calc = new Calculator(wb);
	calc.setMany("Budget", [
		{ ref: "H1", input: "5" }, { ref: "H2", input: "=1/0" }, { ref: "H3", input: "7" }, { ref: "H4", input: "hello" }, { ref: "H6", input: "3" },
		{ ref: "I1", input: "=AGGREGATE(9,6,H1:H6)" }, { ref: "I2", input: "=AGGREGATE(1,7,H1:H6)" }, { ref: "I3", input: "=AGGREGATE(3,6,H1:H6)" },
		{ ref: "I4", input: "=AGGREGATE(14,6,H1:H6,2)" }, { ref: "I5", input: "=AGGREGATE(2,0,H1:H6)" }, { ref: "I6", input: "=AGGREGATE(9,4,H1:H6)" },
		{ ref: "I7", input: "=AGGREGATE(12,6,H1:H6)" }, { ref: "I8", input: "=AGGREGATE(17,6,H1:H6,1)" },
	]);
	assert.equal(calc.value("Budget", "I1"), 15);
	assert.equal(calc.value("Budget", "I2"), 5);
	assert.equal(calc.value("Budget", "I3"), 4);
	assert.equal(calc.value("Budget", "I4"), 5);
	assert.equal(calc.value("Budget", "I5"), 3);
	assert.equal(calc.isError("Budget", "I6"), true, "without skipping errors, the error comes through as in Excel");
	assert.equal(calc.value("Budget", "I7"), 5);
	assert.equal(calc.value("Budget", "I8"), 4);
	calc.free();
});

test("SUBTOTAL(101-111) and AGGREGATE's options 1 and 5 leave hidden rows out, as in Excel", async () => {
	const { engineFormula } = await import("../src/file-formula");
	assert.equal(engineFormula("AGGREGATE(9,5,A1:A6)"), "SUBTOTAL(109,A1:A6)");
	assert.equal(engineFormula("AGGREGATE(4,1,A1:A6,B1:B2)"), "SUBTOTAL(104,A1:A6,B1:B2)");
	const wb = await load("openpyxl-budget.xlsx");
	const sheet = wb.sheets.find((s) => s.name === "Budget")!;
	sheet.hiddenRows = new Set([2, 3]);
	const calc = new Calculator(wb);
	calc.setMany("Budget", [
		{ ref: "H1", input: "5" }, { ref: "H2", input: "100" }, { ref: "H3", input: "7" }, { ref: "H4", input: "1" },
		{ ref: "I1", input: "=AGGREGATE(9,5,H1:H4)" }, { ref: "I2", input: "=SUBTOTAL(109,H1:H4)" }, { ref: "I3", input: "=AGGREGATE(9,4,H1:H4)" },
		{ ref: "I4", input: "=AGGREGATE(2,1,H1:H4)" },
	]);
	assert.deepEqual(["I1", "I2", "I3", "I4"].map((r) => calc.value("Budget", r)), [6, 6, 113, 2]);
});

test("AGGREGATE edge cases: nesting, sheets, prefixes, quotes, odd options", async () => {
	const { engineFormula, fromFileFormula } = await import("../src/file-formula");
	// As stored in a file, with the _xlfn. prefix.
	assert.equal(engineFormula(fromFileFormula("_xlfn.AGGREGATE(9,6,Budget!B2:B4)")), 'SUM(IFERROR(Budget!B2:B4,""))');
	assert.equal(engineFormula("AGGREGATE(9,6,'Net Worth'!B1:B2)"), `SUM(IFERROR('Net Worth'!B1:B2,""))`);
	// Inside another AGGREGATE, and one in a text string left alone.
	assert.equal(engineFormula("AGGREGATE(4,6,A1:A3,AGGREGATE(9,6,B1:B3))"), 'MAX(IFERROR(A1:A3,""),IFERROR(SUM(IFERROR(B1:B3,"")),""))');
	assert.equal(engineFormula('"AGGREGATE(9,6,A1)"&AGGREGATE(9,0,A1)'), '"AGGREGATE(9,6,A1)"&SUM(A1)');
	// Spaces inside, and lower case.
	assert.equal(engineFormula("aggregate( 9 , 6 , A1:A3 )"), 'SUM(IFERROR(A1:A3,""))');
	// Options Excel refuses (8 and up), a missing reference, an unclosed call: left as written.
	for (const f of ["AGGREGATE(9,8,A1:A3)", "AGGREGATE(9,6)", "AGGREGATE(20,6,A1:A3)", "AGGREGATE(0,6,A1:A3)", "AGGREGATE(14,6,A1:A3)", "AGGREGATE(9,6,A1:A3"]) assert.equal(engineFormula(f), f, f);
	// A name and a table work as references; a whole column is left as it is, being too slow to skip errors over.
	assert.equal(engineFormula("AGGREGATE(9,6,Sales)"), 'SUM(IFERROR(Sales,""))');
	assert.equal(engineFormula("AGGREGATE(9,6,Table1[Amount])"), 'SUM(IFERROR(Table1[Amount],""))');
	assert.equal(engineFormula("AGGREGATE(9,6,A:A)"), "AGGREGATE(9,6,A:A)"); // too slow over a whole column: keeps Excel's value
	// Without AGGREGATE, formulas pass through untouched.
	for (const f of ["SUM(A1:A3)", "", "AGGREGATED+1", "A1&\"AGGREGATE\""]) assert.equal(engineFormula(f), f);
});

test("AGGREGATE calculated: every function 1-19, with and without skipping errors, against plain functions", async () => {
	const wb = await load("openpyxl-budget.xlsx");
	const calc = new Calculator(wb);
	const vals = [4, 8, 15, 16, 23, 42, 8];
	calc.setMany("Budget", vals.map((v, i) => ({ ref: `K${i + 1}`, input: String(v) })));
	const plain: Record<number, string> = { 1: "AVERAGE", 2: "COUNT", 3: "COUNTA", 4: "MAX", 5: "MIN", 6: "PRODUCT", 7: "STDEV.S", 8: "STDEV.P", 9: "SUM", 10: "VAR.S", 11: "VAR.P", 12: "MEDIAN", 13: "MODE.SNGL" };
	const inputs: { ref: string; input: string }[] = [];
	for (let fn = 1; fn <= 19; fn++) {
		const k = fn === 16 || fn === 18 ? "0.4" : fn === 17 || fn === 19 ? "1" : "2";
		const args = fn >= 14 ? `K1:K7,${k}` : "K1:K7";
		const expected = fn >= 14 ? `${["LARGE", "SMALL", "PERCENTILE.INC", "QUARTILE.INC", "PERCENTILE.EXC", "QUARTILE.EXC"][fn - 14]}(K1:K7,${k})` : `${plain[fn]}(K1:K7)`;
		inputs.push({ ref: `L${fn}`, input: `=AGGREGATE(${fn},6,${args})` }, { ref: `M${fn}`, input: `=AGGREGATE(${fn},4,${args})` }, { ref: `N${fn}`, input: `=${expected}` });
	}
	calc.setMany("Budget", inputs);
	for (let fn = 1; fn <= 19; fn++) {
		const want = calc.value("Budget", `N${fn}`);
		assert.equal(calc.value("Budget", `L${fn}`), want, `AGGREGATE(${fn},6)`);
		assert.equal(calc.value("Budget", `M${fn}`), want, `AGGREGATE(${fn},4)`);
	}
	calc.free();
});

test("what-if data tables are worked out again when what they depend on changes, as in Excel", async () => {
	const wb = await load("libreoffice-data-table.xlsx");
	assert.equal(wb.sheets[0]!.dataTables?.length, 2);
	const calc = new Calculator(wb);
	const one = wb.sheets[0]!.name;
	assert.deepEqual(calc.changedFormulaCells(), [], "the saved results are what Excel worked out");
	// C2 = A2*B2. B5:B11 puts A5:A11 into A2; E5:I5 puts E4:I4 into B2.
	calc.set(one, "B2", "3");
	const changed = new Map(calc.changedFormulaCells().map((c) => [c.ref, c]));
	assert.deepEqual(["B5", "B6", "B11"].map((r) => changed.get(r)?.value), [3, 6, 21]);
	assert.equal(changed.get("B5")?.trusted, true);
	assert.equal(changed.has("E5"), false, "the row table puts its own values into B2");
	calc.set(one, "A2", "5");
	assert.deepEqual(["E5", "I5"].map((r) => calc.value(one, r)), [50, 250]);
	assert.equal(calc.value(one, "A2"), 5, "and the input cell keeps what was typed");
	// Saved as Excel saves them: the values in the table's cells, the TABLE formula kept on its first.
	const { applyEdits } = await import("../src/xlsx-write");
	const { XMLSerializer } = await import("@xmldom/xmldom");
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const fresh = await load("libreoffice-data-table.xlsx");
	const calc3 = new Calculator(fresh);
	calc3.setMany(one, [{ ref: "B2", input: "3" }, { ref: "A2", input: "5" }]);
	const edits = [{ sheet: one, ref: "B2", value: 3 }, { sheet: one, ref: "A2", value: 5 }, ...resultEdits(calc3.changedFormulaCells(), fresh, () => false).edits];
	calc3.free();
	const after = await readWorkbook(await applyEdits(new Uint8Array(readFileSync("tests/fixtures/libreoffice-data-table.xlsx")), edits, parseXml, serialize), parseXml);
	assert.deepEqual(["B5", "E5", "I5"].map((r) => after.sheets[0]!.cells.get(r)?.value), [3, 50, 250]);
	assert.equal(after.sheets[0]!.dataTables?.length, 2);
	calc.free();

	// Two inputs: the row above's values go into the first input cell (D1), the left column's into the second (E1).
	const wb2 = await load("libreoffice-data-table-2d.xlsx");
	const calc2 = new Calculator(wb2);
	calc2.set(wb2.sheets[0]!.name, "A3", "=D1-10*E1");
	const s = wb2.sheets[0]!.name;
	assert.deepEqual(["B4", "C4", "B5"].map((r) => calc2.value(s, r)), [1 - 10, 2 - 10, 1 - 20]);
	calc2.free();
});
