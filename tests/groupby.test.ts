import { test } from "node:test";
import assert from "node:assert/strict";
import { aggregate, groupBy, groupCall, groupFunction, pivotBy } from "../src/groupby";
import { Calculator } from "../src/calc";
import type { Cell, Workbook } from "../src/xlsx";

const col = (...xs: (string | number | null)[]) => xs.map((x) => [x]);

test("finds a GROUPBY or PIVOTBY that is the whole formula, and its arguments", () => {
	assert.deepEqual(groupCall('_xlfn.GROUPBY(A2:A9,Sheet2!C2:C9,_xleta.SUM,,,-2,A2:A9<>"x,y")'), { kind: "GROUPBY", args: ["A2:A9", "Sheet2!C2:C9", "_xleta.SUM", "", "", "-2", 'A2:A9<>"x,y"'] });
	assert.deepEqual(groupCall("PIVOTBY(A2:A9,B2:B9,{1,2},SUM)")?.args, ["A2:A9", "B2:B9", "{1,2}", "SUM"]);
	assert.equal(groupCall("GROUPBY(A2:A9,B2:B9,SUM)+1"), null);
	assert.equal(groupCall("SUM(A1:A3)"), null);
	assert.equal(groupFunction("_xleta.AVERAGE"), "AVERAGE");
	assert.equal(groupFunction("LAMBDA(x,SUM(x))"), null);
});

test("aggregates as Excel's functions do", () => {
	assert.equal(aggregate("SUM", [1, "a", 2, null]), 3);
	assert.equal(aggregate("AVERAGE", ["a"]), "#DIV/0!");
	assert.equal(aggregate("COUNTA", [1, "a", null, ""]), 2);
	assert.equal(aggregate("MEDIAN", [3, 1, 2, 10]), 2.5);
	assert.equal(aggregate("PERCENTOF", [1, 1], [1, 1, 2]), 0.5);
	assert.equal(aggregate("ARRAYTOTEXT", ["a", 1, true]), "a, 1, TRUE");
	assert.equal(aggregate("SUM", [1, "#N/A"]), "#N/A");
});

test("GROUPBY: groups sorted, a grand total, headers, subtotals and sorting by value", () => {
	const keys = col("b", "a", "b", "c"), amounts = col(2, 1, 3, 4);
	assert.deepEqual(groupBy(keys, amounts, "SUM"), [["a", 1], ["b", 5], ["c", 4], ["Total", 10]]);
	assert.deepEqual(groupBy(keys, amounts, "SUM", { totalDepth: 0, sort: [-2] }), [["b", 5], ["c", 4], ["a", 1]]);
	assert.deepEqual(groupBy(keys, amounts, "SUM", { totalDepth: -1 }), [["Total", 10], ["a", 1], ["b", 5], ["c", 4]]);
	assert.deepEqual(groupBy([["Cat"], ...keys], [["Amt"], ...amounts], "SUM", { headers: 3, totalDepth: 0 }), [["Cat", "Amt"], ["a", 1], ["b", 5], ["c", 4]]);
	assert.deepEqual(groupBy(keys, amounts, "SUM", { filter: [true, false, true, true], totalDepth: 0 }), [["b", 5], ["c", 4]]);
	// Two levels: a grand total only unless subtotals are asked for, as in Excel for the web; headings found by
	// themselves aren't shown.
	const two = [["x", "p"], ["x", "q"], ["y", "p"]];
	assert.deepEqual(groupBy(two, col(1, 2, 4), "SUM"), [["x", "p", 1], ["x", "q", 2], ["y", "p", 4], ["Total", null, 7]]);
	assert.deepEqual(groupBy([["Cat", "Sub"], ...two], [["Amt"], [1], [2], [4]], "SUM"), [["x", "p", 1], ["x", "q", 2], ["y", "p", 4], ["Total", null, 7]]);
	assert.deepEqual(groupBy(two, col(1, 2, 4), "SUM", { totalDepth: 2 }), [["x", "p", 1], ["x", "q", 2], ["x", null, 3], ["y", "p", 4], ["y", null, 4], ["Total", null, 7]]);
	assert.deepEqual(groupBy(two, col(1, 2, 4), "SUM", { relationship: 1 }), [["x", "p", 1], ["x", "q", 2], ["y", "p", 4], ["Total", null, 7]]);
	assert.equal(groupBy(keys, col(1), "SUM"), "#VALUE!");
});

test("PIVOTBY: rows down, columns across, with totals", () => {
	const rows = col("x", "y", "x"), cols = col("p", "p", "q"), vals = col(1, 2, 4);
	assert.deepEqual(pivotBy(rows, cols, vals, "SUM"), [[null, "p", "q", "Total"], ["x", 1, 4, 5], ["y", 2, null, 2], ["Total", 3, 4, 7]]);
});

test("a GROUPBY cell is worked out, trusted when it agrees with Excel, and follows an edit", () => {
	const v = (value: Cell["value"]): Cell => ({ value, text: "" });
	const cells = new Map<string, Cell>([
		["A2", v("b")], ["A3", v("a")], ["A4", v("b")], ["B2", v(2)], ["B3", v(1)], ["B4", v(3)],
		["D1", { value: "a", text: "", formula: "_xlfn.GROUPBY(A2:A4,B2:B4,_xleta.SUM)", spill: "D1:E3" }],
		["E1", v(1)], ["D2", v("b")], ["E2", v(5)], ["D3", v("Total")], ["E3", v(6)],
		["G1", { value: 6, text: "", formula: "E3*1" }],
	]);
	const wb: Workbook = { names: [], date1904: false, sheets: [{ name: "Data", rows: 4, cols: 7, cells }] };
	const calc = new Calculator(wb);
	assert.deepEqual(calc.changedFormulaCells(), []);
	calc.set("Data", "B3", "10");
	const changed = new Map(calc.changedFormulaCells().map((c) => [c.ref, c]));
	assert.deepEqual(changed.get("E1"), { sheet: "Data", ref: "E1", value: 10, trusted: true });
	assert.deepEqual(changed.get("E3"), { sheet: "Data", ref: "E3", value: 15, trusted: true });
	assert.deepEqual(changed.get("G1"), { sheet: "Data", ref: "G1", value: 15, trusted: true });
	calc.free();
});

test("a function given by name to GROUPBY is stored as Excel stores it, and shown as typed", async () => {
	const { toFileFormula, fromFileFormula } = await import("../src/calc");
	assert.equal(toFileFormula("GROUPBY(A2:A9,B2:B9,sum,3)"), "_xlfn.GROUPBY(A2:A9,B2:B9,_xleta.SUM,3)");
	assert.equal(toFileFormula("PIVOTBY(A2:A9,B2:B9,C2:C9,AVERAGE)"), "_xlfn.PIVOTBY(A2:A9,B2:B9,C2:C9,_xleta.AVERAGE)");
	assert.equal(toFileFormula("SUM(A1:A3)"), "SUM(A1:A3)");
	assert.equal(fromFileFormula("_xlfn.GROUPBY(A2:A9,B2:B9,_xleta.SUM)"), "GROUPBY(A2:A9,B2:B9,SUM)");
});

test("trim references (A1:.A50) are stored as Excel stores them, shown as typed, and worked out", async () => {
	const { toFileFormula, fromFileFormula } = await import("../src/calc");
	assert.equal(toFileFormula("ROWS(A1:.A50)+SUM(Data!B2.:B9)+COUNT('My Sheet'!A1.:.C3)"), "ROWS(_xlfn._TRO_TRAILING(A1:A50))+SUM(_xlfn._TRO_LEADING(Data!B2:B9))+COUNT(_xlfn._TRO_ALL('My Sheet'!A1:C3))");
	assert.equal(fromFileFormula("ROWS(_xlfn._TRO_TRAILING(A1:A50))+COUNT(_xlfn._TRO_ALL('My Sheet'!A1:C3))"), "ROWS(A1:.A50)+COUNT('My Sheet'!A1.:.C3)");
	assert.equal(toFileFormula('"A1:.A2"&A1'), '"A1:.A2"&A1');
	const v = (value: Cell["value"]): Cell => ({ value, text: "" });
	const cells = new Map<string, Cell>([["A1", v(1)], ["A2", v(2)], ["A3", v(3)], ["C1", { value: 3, text: "", formula: "ROWS(_xlfn._TRO_TRAILING(A1:A50))" }]]);
	const calc = new Calculator({ names: [], date1904: false, sheets: [{ name: "Data", rows: 50, cols: 3, cells }] });
	assert.deepEqual(calc.changedFormulaCells(), []);
	calc.set("Data", "A4", "4");
	assert.equal(calc.value("Data", "C1"), 4);
	calc.set("Data", "D1", "=SUM(A1:.A50)");
	assert.equal(calc.value("Data", "D1"), 10);
	calc.free();
});

test("GROUPBY results follow edits as in Excel: a typed cell blocks them (#SPILL!), data below is never overwritten, a new call works out, an edited first cell drops them", () => {
	const v = (value: Cell["value"]): Cell => ({ value, text: "" });
	const cells = new Map<string, Cell>([
		["A2", v("b")], ["A3", v("a")], ["A4", v("b")], ["B2", v(2)], ["B3", v(1)], ["B4", v(3)],
		["D1", { value: "a", text: "", formula: "_xlfn.GROUPBY(A2:A4,B2:B4,_xleta.SUM)", spill: "D1:E3" }],
		["E1", v(1)], ["D2", v("b")], ["E2", v(5)], ["D3", v("Total")], ["E3", v(6)], ["D4", v(50)],
	]);
	const calc = new Calculator({ names: [], date1904: false, sheets: [{ name: "Data", rows: 4, cols: 9, cells }] });
	// A new key would push the results onto D4: #SPILL!, and D4 keeps 50.
	calc.set("Data", "A2", "c");
	assert.equal(calc.value("Data", "D1"), "#SPILL!");
	assert.equal(calc.value("Data", "D4"), 50);
	calc.set("Data", "A2", "b");
	assert.equal(calc.value("Data", "E3"), 6);
	assert.equal(calc.value("Data", "D4"), 50);
	// Typing in the results' area blocks them; clearing it lets them back.
	calc.set("Data", "E3", "100");
	assert.deepEqual([calc.value("Data", "D1"), calc.value("Data", "E3")], ["#SPILL!", 100]);
	calc.set("Data", "E3", "");
	assert.equal(calc.value("Data", "E3"), 6);
	// A GROUPBY typed now is worked out.
	calc.set("Data", "G1", "=GROUPBY(A2:A4,B2:B4,SUM)");
	assert.deepEqual([calc.value("Data", "G1"), calc.value("Data", "H1"), calc.value("Data", "H3")], ["a", 1, 6]);
	// Typing over the first cell takes its results away.
	calc.set("Data", "D1", "x");
	// (An emptied cell reads as 0 from IronCalc, as a reference to an empty cell does in Excel.)
	assert.deepEqual([calc.value("Data", "D1"), calc.value("Data", "D2"), calc.value("Data", "E3")], ["x", null, null]);
	calc.free();
});

test("a function given by name to BYROW, MAP, SCAN and REDUCE is stored as Excel stores it, a LAMBDA's own name isn't", async () => {
	const { toFileFormula } = await import("../src/calc");
	assert.equal(toFileFormula("BYROW(A1:C5,SUM)"), "_xlfn.BYROW(A1:C5,_xleta.SUM)");
	assert.equal(toFileFormula("MAP(A1:A5,ABS)"), "_xlfn.MAP(A1:A5,_xleta.ABS)");
	assert.equal(toFileFormula("SCAN(0,A1:A5,SUM)"), "_xlfn.SCAN(0,A1:A5,_xleta.SUM)");
	assert.equal(toFileFormula("MAP(A1:A5,B1:B5,MyFn)"), "_xlfn.MAP(A1:A5,B1:B5,MyFn)");
});

test("GROUPBY leaves out empty cells, as Excel does, and one reading another's results works them out after it", () => {
	const v = (value: Cell["value"]): Cell => ({ value, text: "" });
	const cells = new Map<string, Cell>([["A2", v("a")], ["A3", v("a")], ["A4", v("b")], ["A5", v("b")], ["A6", v("b")], ["B2", v(1)], ["B4", v(3)], ["B6", v(5)],
		["G1", { value: 0, text: "", formula: "_xlfn.GROUPBY(D1:D2,E1:E2,_xleta.SUM,0,0)" }]]);
	const calc = new Calculator({ names: [], date1904: false, sheets: [{ name: "S", rows: 6, cols: 9, cells }] });
	calc.set("S", "D1", "=GROUPBY(A2:A6,B2:B6,AVERAGE,0,0)");
	assert.deepEqual(["D1", "E1", "D2", "E2"].map((r) => calc.value("S", r)), ["a", 1, "b", 4]);
	assert.deepEqual(["G1", "H1", "G2", "H2"].map((r) => calc.value("S", r)), ["a", 1, "b", 4]);
	calc.set("S", "B3", "10");
	assert.deepEqual(["G1", "H1", "G2", "H2"].map((r) => calc.value("S", r)), ["a", 5.5, "b", 4]);
	calc.free();
});

test("a formula is saved as a dynamic array when a range is given to anything but a function that sums or looks it up", async () => {
	const { SPILLS } = await import("../src/xlsx-write");
	for (const f of ["_xlfn.ANCHORARRAY(D1)*2", "OFFSET(A1,0,0,5,1)", "A1:A5*2", "XLOOKUP(D1,A1:A5,B1:C5)", "ROUND(A1:A5,0)", "IF(A1>0,B1:B5,C1)", "'My Sheet'!A1:B2"]) assert.ok(SPILLS.test(f), f);
	for (const f of ["SUM(A1:A5)*2", "VLOOKUP(D1,A1:C5,2,0)", 'COUNTIF(A1:A5,"a:b")', "IFERROR(INDEX(B1:B5,MATCH(D1,A1:A5,0)),0)"]) assert.ok(!SPILLS.test(f), f);
});

test("a data table reads its inputs after the one before it put its own input cell back", () => {
	const cell = (value: Cell["value"], formula?: string): Cell => ({ value, text: "", ...(formula ? { formula } : {}) });
	const calc = new Calculator({ names: [], date1904: false, sheets: [{ name: "S", rows: 3, cols: 8,
		dataTables: [{ r1: 2, c1: 5, r2: 3, c2: 5, input1: "A1", twoD: false, row: false }, { r1: 2, c1: 8, r2: 3, c2: 8, input1: "C1", twoD: false, row: false }],
		cells: new Map<string, Cell>([["A1", cell(1)], ["C1", cell(0)], ["D2", cell(2)], ["D3", cell(3)], ["E1", cell(10, "A1*10")], ["G2", cell(101, "A1+100")], ["G3", cell(5)], ["H1", cell(0, "C1*2")]]) }] } as never);
	assert.deepEqual(["E2", "E3", "H2", "H3"].map((r) => calc.value("S", r)), [20, 30, 202, 10]);
	calc.free();
});

test("a GROUPBY typed in, or reading whole columns, is worked out in order, and all its cells are reported to be saved", () => {
	const v = (value: Cell["value"]): Cell => ({ value, text: "" });
	const cells = new Map<string, Cell>([["A2", v("a")], ["A3", v("b")], ["A4", v("a")], ["B2", v(2)], ["B3", v(5)], ["B4", v(3)],
		["G1", { value: 0, text: "", formula: "_xlfn.GROUPBY(D:D,E:E,_xleta.SUM,0,0)" }]]);
	const calc = new Calculator({ names: [], date1904: false, sheets: [{ name: "S", rows: 4, cols: 9, cells }] });
	calc.changedFormulaCells();
	calc.set("S", "D5", "=GROUPBY(A2:A4,B2:B4,SUM,0,0)");
	const changed = new Map(calc.changedFormulaCells().map((c) => [c.ref, c.value]));
	assert.deepEqual(["D6", "E5", "E6"].map((r) => changed.get(r)), ["b", 5, 5]);
	calc.set("S", "B2", "100");
	assert.deepEqual(["G1", "H1", "G2", "H2"].map((r) => calc.value("S", r)), ["a", 103, "b", 5]);
	calc.set("S", "H9", "=PIVOTBY(A2:A4,A2:A4,B2:B4,SUM,0,0,,0,,,0)");
	assert.equal(calc.value("S", "H9"), null);
	calc.free();
});
