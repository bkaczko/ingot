import { test } from "node:test";
import assert from "node:assert/strict";
import { findAll, heldCells, replaceAll } from "../src/find-match";
import { LOCALES, localInput } from "../src/locale";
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

test("Replace keeps rich text: each replacement takes the look where its match began", async () => {
	const { replaceRuns } = await import("../src/find-match");
	const runs = [{ text: "Total " }, { text: "cost", bold: true as const }, { text: " cost", color: "#ff0000" }];
	assert.deepEqual(replaceRuns(runs, "cost", "price"), [{ text: "Total " }, { text: "price", bold: true }, { text: " price", color: "#ff0000" }]);
	// A match across two runs takes the first one's look.
	assert.deepEqual(replaceRuns(runs, "l c", "L-C"), [{ text: "TotaL-C" }, { text: "ost", bold: true }, { text: " cost", color: "#ff0000" }]);
	assert.deepEqual(replaceRuns(runs, "COST", "x", { matchCase: true }), runs);
	assert.deepEqual(replaceRuns([{ text: "ab" }, { text: "c", italic: true as const }], "*", "z", { wholeCell: true }), [{ text: "z" }]);
});

test("find: formulas are searched as they're shown, in the reader's language", () => {
	const wb = book([{ A1: 3, A2: 5 }], { A1: "SUM(B1,B2)" });
	const shown = (f: string) => localInput(`=${f}`, LOCALES.de);
	assert.deepEqual(findAll(wb, "summe(b1;", { shown }).map((m) => m.ref), ["A1"]);
	assert.deepEqual(findAll(wb, "=SUMME(B1;B2)", { shown, wholeCell: true }).map((m) => m.ref), ["A1"]);
	assert.deepEqual(findAll(wb, "SUM(", { shown }), []);
	assert.deepEqual(findAll(wb, "SUM(").map((m) => m.ref), ["A1"]);
});

test("a picture in a cell isn't found as its #VALUE!, and a sheet can have more matches than a call takes arguments", () => {
	const wb = book([{ A1: "#VALUE!", A2: "#VALUE!" }]);
	wb.sheets[0]!.cells.get("A1")!.vm = "1";
	assert.deepEqual(findAll(wb, "value").map((m) => m.ref), ["A2"]);
	const many = book([Object.fromEntries(Array.from({ length: 300_000 }, (_, i) => [`A${i + 1}`, "x"]))]);
	assert.equal(findAll(many, "x").length, 300_000);
});

test("replace leaves the cells of array formulas and data tables alone", () => {
	const cell = (value: number, more = {}) => ({ value, text: String(value), ...more });
	const sheet = {
		cells: new Map(Object.entries({
			A1: cell(1, { formula: "B1:B2*2", spill: "A1:A2" }), A2: cell(2), A3: cell(3),
			C1: cell(1, { formula: "SEQUENCE(3)", spill: "C1:C3", dynamic: true }), C2: cell(2), C4: cell(4),
			E1: cell(1, { formula: "SUM(B1:B2*2)", spill: "E1" }), H6: cell(6),
		})),
		dataTables: [{ r1: 5, c1: 7, r2: 7, c2: 9, input1: "A1", twoD: true, row: false }],
	} as unknown as Workbook["sheets"][number];
	const held = (old: boolean) => ["A1", "A2", "A3", "C1", "C2", "C4", "E1", "H6", "J6"].filter(heldCells(sheet, old));
	assert.deepEqual(held(true), ["A1", "A2", "C2", "E1", "H6"]);
	assert.deepEqual(held(false), ["A1", "A2", "C2", "H6"]);
});
