import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook, parseTarget, findSheet, colToIndex, indexToCol, cellLabels, labelText, shiftFormula } from "../src/xlsx";
import { formatNumber } from "../src/format";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const load = (name: string) => readWorkbook(readFileSync(`tests/fixtures/${name}`), parseXml);

test("column letters round-trip", () => {
	for (const [s, n] of [["A", 1], ["Z", 26], ["AA", 27], ["AZ", 52], ["XFD", 16384]] as const) {
		assert.equal(colToIndex(s), n);
		assert.equal(indexToCol(n), s);
	}
});

test("parses cell targets", () => {
	assert.deepEqual(parseTarget("Budget!B4"), { sheet: "Budget", start: { row: 4, col: 2 }, end: { row: 4, col: 2 } });
	assert.deepEqual(parseTarget("'Net Worth'!A1:B2")?.sheet, "Net Worth");
	assert.deepEqual(parseTarget("C3:A1")?.start, { row: 1, col: 1 });
	assert.equal(parseTarget("nonsense"), null);
});

test("reads an openpyxl workbook (absolute part paths, no sharedStrings, no cached formula values)", async () => {
	const wb = await load("openpyxl-budget.xlsx");
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Budget", "Net Worth"]);
	const b = findSheet(wb, "budget")!;
	assert.equal(b.cells.get("A1")?.value, "Category");
	assert.equal(b.cells.get("C3")?.text, "$380.25");
	assert.equal(b.cells.get("B6")?.text, "2026-01-31");
	assert.equal(b.cells.get("B7")?.text, "TRUE");
	assert.equal(b.cells.get("D2")?.formula, "SUM(B2:C2)");
	assert.equal(b.cells.get("D2")?.value, null);
	assert.equal(b.rows, 7);
	assert.equal(b.cols, 5);
});

test("reads an IronCalc workbook with cached formula values", async () => {
	const wb = await load("ironcalc-budget.xlsx");
	const b = findSheet(wb, "Budget")!;
	assert.equal(b.cells.get("D2")?.value, 3000);
	assert.equal(findSheet(wb, "Summary")?.cells.get("A1")?.value, 3800);
});

test("number formats", () => {
	assert.equal(formatNumber(1234.5, "#,##0.00"), "1,234.50");
	assert.equal(formatNumber(1234.5, "\"$\"#,##0.00"), "$1,234.50");
	assert.equal(formatNumber(-1234.5, "[$$-409]#,##0.00;[Red]-[$$-409]#,##0.00"), "-$1,234.50");
	assert.equal(formatNumber(-50, "#,##0;(#,##0)"), "(50)");
	assert.equal(formatNumber(0.1234, "0.0%"), "12.3%");
	assert.equal(formatNumber(1500000, "#,##0,\"K\""), "1,500K");
	assert.equal(formatNumber(46053, "yyyy-mm-dd"), "2026-01-31");
	assert.equal(formatNumber(46053.75, "mmm d, yyyy h:mm AM/PM"), "Jan 31, 2026 6:00 PM");
	assert.equal(formatNumber(0.1 + 0.2, "General"), "0.3");
	assert.equal(formatNumber(42, "General"), "42");
});

test("finds wikilinks typed into cells", async () => {
	const { linksInText } = await import("../src/xlsx");
	assert.deepEqual(linksInText("see [[Groceries plan]] and [[Trips/Japan#Budget|Japan]]").map((l) => [l.path, l.subpath, l.alias]), [
		["Groceries plan", undefined, undefined],
		["Trips/Japan", "#Budget", "Japan"],
	]);
	assert.deepEqual(linksInText("no links [here]"), []);
});

test("guesses cell labels from surrounding text", async () => {
	const wb = await load("openpyxl-budget.xlsx");
	const b = findSheet(wb, "Budget")!;
	assert.deepEqual(cellLabels(b, "C3"), { row: "Food", col: "Feb" });
	assert.equal(labelText(cellLabels(b, "E4")), "Fun · Share");
	assert.equal(labelText(cellLabels(b, "A3")), "Category");
	const nw = findSheet(wb, "Net Worth")!;
	// Row 1 holds a number, so "Checking" is a row label, not a column header.
	assert.deepEqual(cellLabels(nw, "B2"), { row: "Budget total" });
});

test("shifts shared formulas like Excel fills them", () => {
	assert.equal(shiftFormula("SUM(B2:D2)", 1, 0), "SUM(B3:D3)");
	assert.equal(shiftFormula("D2/SUM($D$2:$D$4)", 2, 0), "D4/SUM($D$2:$D$4)");
	assert.equal(shiftFormula("B$1*$A2", 1, 1), "C$1*$A3");
	assert.equal(shiftFormula('IF(A1="B2",LOG10(A1),0)', 1, 0), 'IF(A2="B2",LOG10(A2),0)');
	assert.equal(shiftFormula("'Net Worth'!B2+Budget!E10+'AB1'!C3", 1, 0), "'Net Worth'!B3+Budget!E11+'AB1'!C4");
});
