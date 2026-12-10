import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { Calculator, fromFileFormula, toFileFormula } from "../src/calc";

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
