import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { Calculator, freezeTime, fromFileFormula, movedEdits, resultEdits, sameValue, toFileFormula } from "../src/calc";
import { shiftedFrom } from "../src/refs";
import { changeSheets } from "../src/sheets";
import { saveResults, shiftStructure } from "../src/structure";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "./small-book";
import type { Cell, Workbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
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

test("a data table whose input cell was deleted shows #REF!, as in Excel", async () => {
	const { shiftStructure } = await import("../src/structure"), { smallBook } = await import("./small-book"), { XMLSerializer } = await import("@xmldom/xmldom");
	const book = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="4"><c r="D4"><f>A1*2</f><v>2</v></c></row><row r="5"><c r="C5"><v>5</v></c><c r="D5"><f t="dataTable" ref="D5:D6" dt2D="0" dtr="0" r1="A1"/><v>10</v></c></row><row r="6"><c r="C6"><v>6</v></c><c r="D6"><v>12</v></c></row></sheetData>' });
	const wb = await readWorkbook(await shiftStructure(book, { sheet: "S", axis: "row", at: 1, count: -1 }, parseXml, (d) => new XMLSerializer().serializeToString(d as never)), parseXml);
	const calc = new Calculator(wb);
	assert.deepEqual(["D3", "D4", "D5"].map((r) => calc.value("S", r)), ["#REF!", "#REF!", "#REF!"]);
	assert.deepEqual(["D4", "D5"].map((r) => wb.sheets[0]!.cells.get(r)?.value), ["#REF!", "#REF!"]);
	calc.set("S", "B9", "1");
	assert.equal(calc.value("S", "D5"), "#REF!");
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

test("works out links to other workbooks from the values Excel kept of them", async () => {
	const wb = await load("poi-links.xlsx");
	assert.equal(wb.links?.length, 2);
	const calc = new Calculator(wb);
	const s = wb.sheets[0]!;
	let linked = 0;
	for (const [ref, c] of s.cells) {
		if (!c.formula?.includes("]")) continue;
		linked++;
		assert.equal(calc.value(s.name, ref), c.value, `${ref}: ${c.formula}`);
	}
	assert.equal(linked, 6);
	// A cell, a sheet's name and the workbook's name, in new formulas too.
	calc.set(s.name, "H1", `=[1]Uses!$A$1&" "&[2]Defines!NR_To_A1&" "&([1]!NR_Global_B2+1)`);
	assert.equal(calc.value(s.name, "H1"), "Hello! Test A1 143");
	calc.free();
});

test("points links to other workbooks elsewhere, leaving text and table columns alone", async () => {
	const { relink } = await import("../src/file-formula");
	const sheet = (b: number, n: string) => (b === 1 ? `'L${b}.${n}'` : null);
	const name = (b: number, n: string, s?: string) => (b === 1 ? `(${s ?? "book"}:${n})` : null);
	assert.equal(relink(`[1]Data!A1+'[1]My ''Sheet'''!$B$2:C3`, sheet, name), `'L1.Data'!A1+'L1.My 'Sheet''!$B$2:C3`);
	assert.equal(relink(`[1]!Rate*[1]Data!Rate+[1]Data!R1C1`, sheet, name), `(book:Rate)*(Data:Rate)+'L1.Data'!R1C1`);
	assert.equal(relink(`"[1]Data!A1"&[2]Data!A1&Sales[1]`, sheet, name), `"[1]Data!A1"&[2]Data!A1&Sales[1]`);
	assert.equal(relink(`SUM([1]Data!A:A)`, sheet, name), `SUM('L1.Data'!A:A)`);
});

test("answers GETPIVOTDATA from the values a pivot table shows", async () => {
	const wb = await load("poi-getpivotdata.xlsx");
	const calc = new Calculator(wb);
	const s = wb.sheets[0]!.name;
	assert.equal(calc.value(s, "A14"), 3); // GETPIVOTDATA("Sum of Score",A8, "Category", "Category 1"), as Excel saved it
	const ask = (f: string) => { calc.set(s, "H1", `=${f}`); return calc.value(s, "H1"); };
	assert.equal(ask(`GETPIVOTDATA("Sum of Score",A8,"Category","Category 2")`), 12);
	// The value field by its source field's name, any cell of the pivot table, any case, and items from cells.
	assert.equal(ask(`GETPIVOTDATA("score",$B$10,"CATEGORY","category 1")`), 3);
	assert.equal(ask(`GETPIVOTDATA("Sum of Score",A8,"Category",A10)`), 12);
	assert.equal(ask(`GETPIVOTDATA("Sum of Score",A8)`), 15);
	assert.equal(ask(`GETPIVOTDATA("Sum of Score",A8,"Category","Category 9")`), "#REF!");
	calc.free();
});

test("an old formula's range, outside a function, is the cell in its own row or column, as Excel reads it", async () => {
	const { legacyIntersect } = await import("../src/file-formula");
	assert.equal(legacyIntersect("B:B"), "@B:B");
	assert.equal(legacyIntersect("Data!$B$2:$B$9*2"), "@Data!$B$2:$B$9*2");
	assert.equal(legacyIntersect("'My sheet'!1:1"), "@'My sheet'!1:1");
	assert.equal(legacyIntersect("SUM(A:A)+(B:B)"), "SUM(A:A)+(@B:B)");
	assert.equal(legacyIntersect("IF(A1:A3>0,1,0)"), "IF(@A1:A3>0,1,0)", "one value goes in IF, so the cell in the formula's own row");
	assert.equal(legacyIntersect("VLOOKUP(A:A,D1:E9,2,FALSE)"), "VLOOKUP(@A:A,D1:E9,2,FALSE)");
	assert.equal(legacyIntersect("COUNTIF(A1:A9,A1:A9)"), "COUNTIF(A1:A9,@A1:A9)");
	assert.equal(legacyIntersect("SUMIFS(C:C,A:A,A:A,B:B,B:B)"), "SUMIFS(C:C,A:A,@A:A,B:B,@B:B)");
	assert.equal(legacyIntersect("A1:A9 * 2"), "@A1:A9 * 2");
	for (const kept of ["SUMPRODUCT(A1:A3*B1:B3)", "SUM(IF(A1:A3>0,1,0))", "MATCH(1,A1:A9,0)", "INDEX(A1:A9,2)", "SUM(CHOOSE({1,2},A1:A3,B1:B3))", "SUM(A1:A9)", "A1", "A1:A3 A2:B2", "A1:A2,B1:B2", "Table1[Col]", "A1:B", '"A1:A3"', "@B:B", "A1:A3#"]) assert.equal(legacyIntersect(kept), kept);
	const cell = (value: number | string | null, formula?: string, spill?: string) => ({ value, text: String(value), ...formula ? { formula } : {}, ...spill ? { spill } : {} });
	const wb = {
		sheets: [{ name: "S", rows: 4, cols: 4, cells: new Map<string, ReturnType<typeof cell>>([
			["A1", cell(1)], ["A2", cell(2)], ["A3", cell(3)],
			["B2", cell(2, "A:A")], ["C3", cell(30, "A1:A3*10")], ["D1", cell(6, "SUM(A1:A3)")], ["B4", cell("#VALUE!", "A1:A3")],
			["D2", cell(1, "A1:A3", "D2:D4")],
		]) }],
		names: [], date1904: false,
	};
	const calc = new Calculator(wb as never);
	assert.equal(calc.value("S", "B2"), 2);
	assert.equal(calc.value("S", "C3"), 30);
	assert.equal(calc.value("S", "D1"), 6);
	assert.equal(calc.value("S", "B4"), "#VALUE!"); // no cell of A1:A3 in row 4
	assert.equal(calc.value("S", "D3"), 2, "an array formula takes the range whole");
	calc.set("S", "A2", "5");
	assert.deepEqual(calc.changedFormulaCells().find((c) => c.ref === "B2"), { sheet: "S", ref: "B2", value: 5, trusted: true });
	calc.free();
});

test("table references become the cells they stand for", async () => {
	const { tableRefs } = await import("../src/file-formula");
	// Table1 is A1:C6 on "My data": a header row, rows 2-5, a totals row.
	const t = [{ name: "Table1", sheet: "My data", r1: 1, c1: 1, r2: 6, c2: 4, columns: ["Item", "Unit price", "Qty", "# Athletes"], headerRows: 1, totalsRows: 1 }];
	const at = "'My data'!";
	const cases: [string, string][] = [
		["SUM(Table1[Qty])", `SUM(${at}$C$2:$C$5)`],
		["SUM(table1[QTY])", `SUM(${at}$C$2:$C$5)`],
		["Table1[[#This Row],[Unit price]]*Table1[@Qty]", `${at}$B$3*${at}$C$3`],
		["Table1[@[Unit price]]", `${at}$B$3`],
		["COUNTA(Table1[#All])", `COUNTA(${at}$A$1:$D$6)`],
		["Table1[[#Headers],[Item]:[Qty]]", `${at}$A$1:$C$1`],
		["SUM(Table1[[#Data],[#Totals],[Qty]])", `SUM(${at}$C$2:$C$6)`],
		["ROWS(Table1)", `ROWS(${at}$A$2:$D$5)`],
		["Table1(1)", "Table1(1)"],
		["SUM(Table1[])", `SUM(${at}$A$2:$D$5)`],
		["Table1[Nope]", "#REF!"],
		["Table1[[#This Row],['# Athletes]]", `${at}$C$3`.replace("$C", "$D")],
		["Other[Qty]", "Other[Qty]"],
		['"Table1[Qty]"', '"Table1[Qty]"'],
	];
	for (const [f, want] of cases) assert.equal(tableRefs(f, t, 3), want, f);
	assert.equal(tableRefs("Table1[@Qty]", t, 9), "#REF!", "a row outside the table");
});

test("SUBTOTAL(9) skips rows a filter hid, and counts rows hidden by hand", async () => {
	const { filteredSubtotals } = await import("../src/file-formula");
	const all = () => true;
	assert.equal(filteredSubtotals("SUBTOTAL(9,B2:B8)+SUBTOTAL( 1 ,A1)", all), "SUBTOTAL(109,B2:B8)+SUBTOTAL( 101 ,A1)");
	assert.equal(filteredSubtotals("SUBTOTAL(109,B2:B8)+SUBTOTAL(A1,B2)", all), "SUBTOTAL(109,B2:B8)+SUBTOTAL(A1,B2)");
	// Only where every sheet it reads was hidden by a filter alone.
	const onlyData = (x: string) => x === "my data";
	assert.equal(filteredSubtotals("SUBTOTAL(9,'My data'!B2:B8)+SUBTOTAL(9,B1:B3)", onlyData), "SUBTOTAL(109,'My data'!B2:B8)+SUBTOTAL(9,B1:B3)");
	const cell = (value: number | null, formula?: string) => ({ value, text: String(value), ...formula ? { formula } : {} });
	const book = (filters?: [number, number][]) => ({
		sheets: [{ name: "S", rows: 9, cols: 2, hiddenRows: new Set([3, 5]), ...filters ? { filters } : {}, cells: new Map([
			["B2", cell(1)], ["B3", cell(4)], ["B4", cell(2)], ["B5", cell(5)], ["B6", cell(3)], ["B9", cell(6, "SUBTOTAL(9,B2:B8)")],
		]) }],
		names: [], date1904: false,
	});
	const filtered = new Calculator(book([[1, 7]]) as never);
	assert.equal(filtered.value("S", "B9"), 6);
	filtered.free();
	const byHand = new Calculator(book() as never);
	assert.equal(byHand.value("S", "B9"), 15);
	byHand.free();
});

test("AGGREGATE leaves out the cells its options say: nested totals, hidden rows, errors", async () => {
	const cell = (value: number | string | null, formula?: string) => ({ value, text: String(value), ...formula ? { formula } : {} });
	const book = {
		sheets: [{ name: "S", rows: 20, cols: 3, hiddenRows: new Set([4]), cells: new Map<string, ReturnType<typeof cell>>([
			["A1", cell(10)], ["A2", cell(20)], ["A3", cell(30, "SUBTOTAL(9,A1:A2)")], ["A4", cell(5)], ["A5", cell("#DIV/0!", "1/0")], ["A6", cell(2)],
			["B1", cell(0)], ["B2", cell(3)],
			["C1", cell(null, "_xlfn.AGGREGATE(9,6,A1:A6)")], // errors only: 10+20+30+5+2
			["C2", cell(null, "_xlfn.AGGREGATE(9,2,A1:A6)")], // nested and errors: 10+20+5+2
			["C3", cell(null, "_xlfn.AGGREGATE(9,3,A1:A6)")], // and hidden row 4: 10+20+2
			["C4", cell(null, "_xlfn.AGGREGATE(2,3,A1:A6)")], // COUNT: 3
			["C5", cell(null, "_xlfn.AGGREGATE(3,3,A1:A6)")], // COUNTA without the error: 3
			["C6", cell(null, "_xlfn.AGGREGATE(6,6,A1:A6)")], // PRODUCT skipping the error: 10*20*30*5*2
			["C7", cell(null, "_xlfn.AGGREGATE(B2*3,B1,A1:A4)")], // from cells: SUM, option 0: 10+20+5
			["C8", cell(null, "_xlfn.AGGREGATE(14,3,A1:A6,1)")], // LARGE: 20
		]) }],
		names: [], date1904: false,
	};
	const calc = new Calculator(book as never);
	assert.deepEqual(["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"].map((r) => calc.value("S", r)), [67, 37, 32, 3, 3, 60000, 35, 20]);
	calc.free();
});

test("3-D references (SUM(Jan:Mar!B2)) add up the same cells on each sheet between", async () => {
	const { expandSheetRuns } = await import("../src/file-formula");
	const sheets = ["Jan", "Feb", "My sheet", "Mar", "A1"];
	assert.equal(expandSheetRuns("SUM(Jan:Mar!B2)", sheets), "SUM(Jan!B2,Feb!B2,'My sheet'!B2,Mar!B2)");
	assert.equal(expandSheetRuns("AVERAGE('Feb:My sheet'!$A$1:B3)+1", sheets), "AVERAGE(Feb!$A$1:B3,'My sheet'!$A$1:B3)+1");
	assert.equal(expandSheetRuns("MAX(Mar:A1!C1)", sheets), "MAX(Mar!C1,'A1'!C1)");
	assert.equal(expandSheetRuns("SUM(Jan:Nope!B2)", sheets), "SUM(Jan:Nope!B2)");
	assert.equal(expandSheetRuns('"Jan:Mar!B2"&A1:B2', sheets), '"Jan:Mar!B2"&A1:B2');
	const cell = (value: number | null, formula?: string) => ({ value, text: String(value), ...formula ? { formula } : {} });
	const book = { sheets: ["Jan", "Feb", "Mar", "Sum"].map((name, i) => ({ name, rows: 2, cols: 2, cells: new Map(i < 3 ? [["B2", cell(i + 1)]] : [["A1", cell(null, "SUM(Jan:Mar!B2)")], ["A2", cell(null, "COUNT(Jan:Mar!B2)")]]) })), names: [], date1904: false };
	const calc = new Calculator(book as never);
	assert.deepEqual([calc.value("Sum", "A1"), calc.value("Sum", "A2")], [6, 3]);
	calc.free();
});

test("TODAY() and NOW() start held at when the file was calculated, then move on, as Excel works them out on opening", () => {
	assert.equal(freezeTime('IF(TODAY()>A1,"TODAY()",NOW( ))', 46000.25), 'IF(46000>A1,"TODAY()",46000.25)');
	assert.equal(freezeTime("SUM(A1:A3)", 1), "SUM(A1:A3)");
	const cell = (formula: string, value: Cell["value"]): Cell => ({ value, text: "", formula });
	const wb: Workbook = {
		names: [], date1904: false,
		sheets: [{ name: "S", rows: 1, cols: 4, cells: new Map([["A1", cell("TODAY()", 46000)], ["B1", cell("A1+1", 46001)], ["C1", cell('LEN("TODAY()")', 7)], ["D1", cell("A1*2", 5)]]) }],
	};
	const calc = new Calculator(wb, 46000.5);
	// As saved, so the cells that agree can be trusted; D1 disagreed.
	assert.deepEqual(calc.changedFormulaCells(), []);
	const today = Math.floor(Date.now() / 86400000) + 25569;
	const changed = new Map(calc.thaw().map((c) => [c.ref, c]));
	assert.deepEqual(changed.get("A1"), { sheet: "S", ref: "A1", value: today, trusted: true });
	assert.deepEqual(changed.get("B1"), { sheet: "S", ref: "B1", value: today + 1, trusted: true });
	assert.equal(changed.get("D1")?.trusted, false);
	assert.equal(changed.has("C1"), false);
	assert.deepEqual(calc.thaw(), []);
	calc.free();
});

test("stampSaved sets the file's save time, as Excel does on save", async () => {
	const JSZip = (await import("jszip")).default;
	const { DOMParser, XMLSerializer } = await import("@xmldom/xmldom");
	const { stampSaved } = await import("../src/xlsx-write");
	const zip = new JSZip();
	zip.file("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>');
	zip.file("docProps/core.xml", '<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:modified xsi:type="dcterms:W3CDTF">2023-03-15T12:00:00Z</dcterms:modified></cp:coreProperties>');
	const parse = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
	const ser = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
	const out = await stampSaved(await zip.generateAsync({ type: "uint8array" }), parse, ser, new Date("2026-12-20T05:06:07.890Z"));
	const core = await (await JSZip.loadAsync(out)).file("docProps/core.xml")!.async("string");
	assert.match(core, /<dcterms:modified xsi:type="dcterms:W3CDTF">2026-12-20T05:06:07Z<\/dcterms:modified>/);
});

test("RAND() and RANDBETWEEN() start at the numbers Excel saved, then draw new ones, as Excel does on opening", () => {
	const cell = (formula: string, value: Cell["value"]): Cell => ({ value, text: "", formula });
	const wb: Workbook = {
		names: [], date1904: false,
		sheets: [{ name: "S", rows: 1, cols: 4, cells: new Map([["A1", cell("RAND()", 0.25)], ["B1", cell("A1*4", 1)], ["C1", cell("RANDBETWEEN(10,10)", 3)], ["D1", cell("C1+1", 4)]]) }],
	};
	const calc = new Calculator(wb, 46000.5);
	// Held at the saved numbers, everything agrees with the file, so all of it can be trusted.
	assert.deepEqual(calc.changedFormulaCells(), []);
	const changed = new Map(calc.thaw().map((c) => [c.ref, c]));
	const a1 = changed.get("A1")!;
	assert.equal(a1.trusted, true);
	assert.ok(typeof a1.value === "number" && a1.value >= 0 && a1.value < 1 && a1.value !== 0.25);
	const b1 = changed.get("B1")!;
	assert.equal(b1.trusted, true);
	assert.ok(Math.abs((b1.value as number) - (a1.value as number) * 4) < 1e-9);
	assert.deepEqual(changed.get("C1"), { sheet: "S", ref: "C1", value: 10, trusted: true });
	assert.deepEqual(changed.get("D1"), { sheet: "S", ref: "D1", value: 11, trusted: true });
});

/** What the editor saves after a change to the whole file: each formula's result, from engines on either side of it. */
async function reworked(before: Uint8Array, after: Uint8Array, from: (sheet: string, ref: string) => string | null): Promise<Workbook> {
	const was = new Calculator(await readWorkbook(before, parseXml)), wb = await readWorkbook(after, parseXml), now = new Calculator(wb);
	const edits = movedEdits(was.results(false), now.results(), wb, from);
	was.free();
	now.free();
	return readWorkbook(edits.length ? await saveResults(after, edits, parseXml, serialize) : after, parseXml);
}
const same = (sheet: string, ref: string) => `${sheet}!${ref}`;

test("totals are worked out again after rows are deleted; one Excel had another result for keeps it", async () => {
	const book = await smallBook({ S: rowsXml({ 1: { A: 10 }, 2: { A: 20 }, 3: { A: 30, C: ["A2*2", 40] }, 4: { A: ["SUM(A1:A3)", 60], B: ["SUM(A1:A3)+1", 999] }, 5: { A: ["A4/(A2-20)", 1], B: ["A4*2", 120] } }) });
	const shift = { sheet: "S", axis: "row" as const, at: 2, count: -1 };
	const wb = await reworked(book, await shiftStructure(book, shift, parseXml, serialize), shiftedFrom([shift])), s = wb.sheets[0]!;
	assert.equal(s.cells.get("A3")?.value, 40);
	assert.equal(s.cells.get("B4")?.value, 80, "and what reads it");
	assert.equal(s.cells.get("B3")?.value, 999, "IronCalc and the file disagreed on it before");
	assert.deepEqual([s.cells.get("C2")?.value, s.cells.get("C2")?.error], ["#REF!", true]);
	assert.equal(s.cells.get("A4")?.value, "#REF!");
	// The next edit's results are trusted again.
	const calc = new Calculator(wb);
	calc.set("S", "A1", "1000");
	assert.equal(resultEdits(calc.changedFormulaCells(), wb, () => false).edits.find((e) => e.ref === "A3")?.value, 1030);
	calc.free();
});

test("a run of sheets adds up again when one in it is deleted, and new table rows get their results", async () => {
	const one = (v: number) => rowsXml({ 1: { A: v } });
	const book = await smallBook({ Jan: one(1), Feb: one(10), Mar: one(100), Tot: rowsXml({ 1: { A: ["SUM(Jan:Mar!A1)", 111] } }) });
	const wb = await reworked(book, await changeSheets(book, { kind: "delete", sheet: "Feb" }, parseXml, serialize), same);
	assert.equal(wb.sheets.find((s) => s.name === "Tot")!.cells.get("A1")?.value, 101);
	const f = "Sales[[#This Row],[Qty]]*2+1";
	const table = await smallBook({ S: rowsXml({ 1: { A: "Qty", B: "Dbl" }, 2: { A: 2, B: [f, 5] }, 3: { A: 3, B: [f, 7] } }) + TABLE_PART }, salesTable("A1:B3", ["Qty", "Dbl"], { Dbl: f }));
	const shift = { sheet: "S", axis: "row" as const, at: 3, count: 1 };
	const s = (await reworked(table, await shiftStructure(table, shift, parseXml, serialize), shiftedFrom([shift]))).sheets[0]!;
	assert.deepEqual(["B2", "B3", "B4"].map((r) => s.cells.get(r)?.value), [5, 1, 7]);
});

test("filtering rows out works out what reads a SUBTOTAL again too", async () => {
	const rows = { 1: { A: "Qty" }, 2: { A: 2 }, 3: { A: 3 }, 4: { A: 4 }, 6: { A: ["SUBTOTAL(109,A2:A4)", 9] as [string, number], B: ["A6*2", 18] as [string, number] } };
	const hide = ' hidden="1"';
	const s = (await reworked(await smallBook({ S: rowsXml(rows) }), await smallBook({ S: rowsXml(rows, { 3: hide, 4: hide }) }), same)).sheets[0]!;
	assert.deepEqual([s.cells.get("A6")?.value, s.cells.get("B6")?.value], [2, 4]);
});

test("very small results are told apart, and keep their digits", async () => {
	assert.equal(sameValue(1e-15, 2e-15), false);
	assert.equal(sameValue(0.1 + 0.2, 0.3), true);
	assert.equal(sameValue(0, 1e-14), false);
	assert.equal(sameValue(5.5e-17, 0, true), true, "Excel's 0 for =0.1+0.2-0.3");
	assert.equal(sameValue(6.12323e-17, 6.12574e-17, true), true, "COS(PI()/2) in two apps");
	assert.equal(sameValue(1e-13, 5e-13, true), false);
	const calc = new Calculator(await load("ironcalc-budget.xlsx"));
	calc.set("Budget", "B2", "1.23456789012345E-14");
	calc.set("Budget", "H1", "=B2*2");
	assert.ok(Math.abs((calc.value("Budget", "H1") as number) / 2.4691357802469e-14 - 1) < 1e-12);
	calc.free();
});

test("results are saved as applyEdits saves them, and thousands take no time to find", async () => {
	const rows: Parameters<typeof rowsXml>[0] = {};
	for (let r = 1; r <= 20000; r++) rows[r] = { A: ["ROW()", 0] };
	const book = await smallBook({ S: rowsXml(rows) });
	const start = Date.now();
	const s = (await readWorkbook(await saveResults(book, Object.keys(rows).map((r) => ({ sheet: "S", ref: `A${r}`, value: Number(r), resultOnly: true })), parseXml, serialize), parseXml)).sheets[0]!;
	assert.ok([...s.cells.values()].every((c, i) => c.value === i + 1 && c.formula === "ROW()"));
	assert.ok(Date.now() - start < 10_000);
	const { applyEdits } = await import("../src/xlsx-write");
	const small = await smallBook({ S: rowsXml({ 1: { A: ["B1", 1], B: ["C1", 1], C: ["D1", 1], D: ["E1", 1], E: ["F1", 1], F: 3 } }) });
	const edits = [" a <b>", true, "#DIV/0!", null, 2.5, 9].map((value, i) => ({ sheet: "S", ref: `${"ABCDEF"[i]}1`, value, resultOnly: true }));
	const cells = async (b: Uint8Array) => [...(await readWorkbook(b, parseXml)).sheets[0]!.cells];
	assert.deepEqual(await cells(await saveResults(small, edits, parseXml, serialize)), await cells(await applyEdits(small, edits, parseXml, serialize)));
});

test("an old array formula fills its range with a result smaller than it, and a dynamic one keeps its own size", () => {
	const cell = (value: number | string | null, formula?: string, spill?: string) => ({ value, text: String(value), ...formula ? { formula } : {}, ...spill ? { spill } : {} });
	const book = (cells: [string, ReturnType<typeof cell>][]) => ({ sheets: [{ name: "S", rows: 4, cols: 9, cells: new Map(cells) }], names: [], date1904: false });
	const calc = new Calculator(book([
		["A1", cell(1)], ["A2", cell(2)], ["A3", cell(3)],
		["B1", cell(2, "A1*2", "B1:B3")], ["B2", cell(2)], ["B3", cell(2)],
		["C1", cell(6, "SUM(B1:B3)")],
		["D1", cell(1, "TRANSPOSE(A1:A2)", "D1:E2")], ["E1", cell(2)], ["D2", cell(1)], ["E2", cell(2)],
		["F1", cell(2, "A1:A2+1", "F1:F3")], ["F2", cell(3)], ["F3", cell("#N/A")],
		["G1", cell(1, "A1:A3", "G1:G2")], ["G2", cell(2)],
		["H1", { ...cell(1, "FILTER(A1:A3,A1:A3<3)", "H1:H2"), dynamic: true }], ["H2", cell(2)],
		["I1", cell(1, "A1:A3", "I1:I3")], ["I2", cell(2)], ["I3", cell(3)],
	]) as never);
	assert.deepEqual(calc.changedFormulaCells(), []);
	const at = (...refs: string[]) => refs.map((r) => calc.value("S", r));
	calc.set("S", "A1", "10");
	assert.deepEqual(at("B1", "B2", "B3", "C1"), [20, 20, 20, 60]);
	assert.deepEqual(at("D1", "E1", "D2", "E2"), [10, 2, 10, 2]);
	assert.deepEqual(at("F1", "F2", "F3"), [11, 3, "#N/A"]);
	assert.deepEqual(at("G1", "G2", "G3"), [10, 2, null]);
	assert.deepEqual(at("H1", "H2"), [2, null]);
	assert.deepEqual(at("I1", "I2", "I3"), [10, 2, 3]);
	const changed = new Map(calc.changedFormulaCells().map((c) => [c.ref, [c.value, c.trusted]]));
	assert.deepEqual(changed.get("C1"), [60, true]);
	assert.deepEqual(changed.get("B1"), [20, true]);
	assert.deepEqual(calc.arrays().map((x) => x.ref), ["H1"], "only the dynamic one changes size");
	// Something typed in its range blocks it until it's cleared; then it fills the range again.
	calc.set("S", "B2", "5");
	assert.deepEqual(at("B1", "B2", "B3", "C1"), ["#SPILL!", 5, null, "#SPILL!"]);
	calc.set("S", "B2", "");
	assert.deepEqual(at("B1", "B2", "B3", "C1"), [20, 20, 20, 60]);
	assert.deepEqual(calc.arrays().map((x) => [x.ref, x.values]), [["B1", [[20], [20], [20]]]]);
	// Its formula typed anew is a formula of its own.
	calc.set("S", "B1", "=A1");
	assert.deepEqual(at("B1", "B2", "C1"), [10, null, 10]);
	calc.free();
});

test("a reference lost on another sheet gives #REF!, and what reads it follows", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: 10 } }), T: rowsXml({ 1: { A: ["S!#REF!*3", 30] }, 2: { A: ["A1+1", 31] }, 3: { A: ["IFERROR('S'!#REF!,-1)", 10] }, 4: { A: ["rate*2", 20] }, 5: { A: ['"S!#REF!"&S!A1', "S!#REF!10"] }, 6: { A: ["'5\" p'!A1&\"S!#REF!\"", "7S!#REF!"] }, 7: { A: ["IFERROR('O''B'!#REF!,-2)", 0] } }), '5&quot; p': rowsXml({ 1: { A: 7 } }) }, { wb: "<definedNames><definedName name=\"rate\">S!#REF!</definedName></definedNames>" });
	const calc = new Calculator(await readWorkbook(src, parseXml));
	assert.deepEqual([1, 2, 3, 4, 5, 6, 7].map((r) => calc.value("T", `A${r}`)), ["#REF!", "#REF!", -1, "#REF!", "S!#REF!10", "7S!#REF!", -2]);
	calc.free();
});
