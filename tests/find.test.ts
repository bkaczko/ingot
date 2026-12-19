import { test } from "node:test";
import assert from "node:assert/strict";
import { findAll, replaceAll } from "../src/find-match";
import type { Workbook } from "../src/xlsx";

const book = (cells: Record<string, string | number>[], formulas: Record<string, string> = {}): Workbook => ({
	sheets: cells.map((c, i) => ({
		name: `S${i + 1}`, rows: 9, cols: 9,
		cells: new Map(Object.entries(c).map(([ref, v]) => [ref, { value: v, text: String(v), ...(formulas[ref] && i === 0 ? { formula: formulas[ref] } : {}) }])),
	})),
} as unknown as Workbook);

test("find: Excel's match case, whole cell and wildcards, on one sheet or all", () => {
	const wb = book([{ A1: "Total", A2: "total cost", B1: "subtotal", A3: "a*b", A4: 42 }, { A1: "TOTAL" }], { A4: "SUM(Total)" });
	const refs = (q: string, o = {}) => findAll(wb, q, o).map((m) => `${m.sheet}:${m.ref}`);
	assert.deepEqual(refs("total"), ["0:A1", "0:B1", "0:A2", "0:A4", "1:A1"]);
	assert.deepEqual(refs("Total", { matchCase: true }), ["0:A1", "0:A4"]);
	assert.deepEqual(refs("total", { wholeCell: true }), ["0:A1", "1:A1"]);
	assert.deepEqual(refs("total", { sheet: 1 }), ["1:A1"]);
	assert.deepEqual(refs("t?tal", { wholeCell: true }), ["0:A1", "1:A1"]);
	assert.deepEqual(refs("tot*cost"), ["0:A2"]);
	assert.deepEqual(refs("a~*b"), ["0:A3"]);
	assert.deepEqual(refs("=sum(*)", { wholeCell: true }), ["0:A4"]);
	assert.deepEqual(refs("x.y"), []);
});

test("replace: every match, wildcards greedy as in Excel, replacement taken as typed", () => {
	assert.equal(replaceAll("Total and total", "total", "Sum"), "Sum and Sum");
	assert.equal(replaceAll("Total and total", "total", "Sum", { matchCase: true }), "Total and Sum");
	assert.equal(replaceAll("abc abc", "a*", "x"), "x");
	assert.equal(replaceAll("a1 b2", "?2", "$&"), "a1 $&");
	assert.equal(replaceAll("total", "total", "x", { wholeCell: true }), "x");
	assert.equal(replaceAll("totals", "total", "x", { wholeCell: true }), "totals");
});
