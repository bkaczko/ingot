import { test } from "node:test";
import assert from "node:assert/strict";
import { cantSort, currentRegion, hasHeader, sortOrder, sortOrderBy } from "../src/sort";
import type { Cell, Sheet } from "../src/xlsx";

const c = (value: Cell["value"], extra: Partial<Cell> = {}): Cell => ({ value, text: String(value ?? ""), ...extra });
const sheetOf = (rows: (Cell["value"])[][]): Sheet => {
	const cells = new Map<string, Cell>();
	rows.forEach((r, i) => r.forEach((v, j) => { if (v !== null) cells.set(`${String.fromCharCode(65 + j)}${i + 1}`, c(v)); }));
	return { name: "S", cells, rows: rows.length, cols: Math.max(...rows.map((r) => r.length)) } as Sheet;
};

test("sorts as Excel: numbers, text ignoring case, FALSE, TRUE, errors, then empty cells either way", () => {
	const keys = [c("pear"), c(true), undefined, c(3), c("#N/A", { error: true }), c("Apple"), c(false), c(-1), c("apple")];
	assert.deepEqual(sortOrder(keys, false), [7, 3, 5, 8, 0, 6, 1, 4, 2]);
	assert.deepEqual(sortOrder(keys, true), [4, 1, 6, 0, 5, 8, 3, 7, 2]);
});

test("finds the block around a cell and guesses its headings", () => {
	const s = sheetOf([
		["Name", "Score", null, "x"],
		["b", 2, null, null],
		["a", 1, null, null],
		[null, null, null, null],
		["z", 9, null, null],
	]);
	assert.deepEqual(currentRegion(s, 2, 1), { r1: 1, c1: 1, r2: 3, c2: 2 });
	assert.equal(hasHeader(s, { r1: 1, c1: 1, r2: 3, c2: 2 }, 2, () => false), true); // numbers under "Score"
	assert.equal(hasHeader(s, { r1: 1, c1: 1, r2: 3, c2: 2 }, 1, () => false), false); // all text, nothing bold
	assert.equal(hasHeader(s, { r1: 1, c1: 1, r2: 3, c2: 2 }, 1, (cell) => cell?.value === "Name" || cell?.value === "Score"), true);
	assert.equal(currentRegion(sheetOf([[null, null], [null, null]]), 1, 1), null);
});

test("won't sort through merged cells or part of an array formula", () => {
	const s = sheetOf([["a", 1], ["b", 2], ["c", 3]]);
	s.merges = [{ r1: 2, c1: 1, r2: 2, c2: 2 }];
	assert.match(cantSort(s, { r1: 1, c1: 1, r2: 3, c2: 2 }) ?? "", /merged/);
	s.merges = [];
	s.cells.set("D2", c(1, { formula: "SEQUENCE(2)", spill: "D2:D3" }));
	assert.match(cantSort(s, { r1: 1, c1: 1, r2: 3, c2: 4 }) ?? "", /array formula in D2/);
	assert.equal(cantSort(s, { r1: 1, c1: 1, r2: 3, c2: 2 }), null);
});

test("notes and their boxes move with sorted rows", async () => {
	const { readFileSync } = await import("fs");
	const JSZip = (await import("jszip")).default;
	const { DOMParser, XMLSerializer } = await import("@xmldom/xmldom");
	const { moveRowExtras } = await import("../src/sort");
	const { readWorkbook } = await import("../src/xlsx");
	const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const before = new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const after = await moveRowExtras(before, "Budget", new Map([[2, 4], [3, 3], [4, 2]]), 1, 5, parseXml, serialize);
	const wb = await readWorkbook(after, parseXml);
	assert.deepEqual([...wb.sheets[0]!.comments!.keys()], ["A4"]);
	const vml = await (await JSZip.loadAsync(after)).file("xl/drawings/commentsDrawing1.vml")!.async("string");
	assert.match(vml, /<x:Row>3<\/x:Row>/);
	// Outside the sorted columns, nothing moves.
	assert.equal(await moveRowExtras(before, "Budget", new Map([[2, 4]]), 2, 5, parseXml, serialize), before);
});

test("sorting by several levels: ties on the first column go by the next, each level its own way", () => {
	const c = (value: string | number | null) => (value === null ? undefined : { value, text: String(value) });
	const rows = [["East", 5], ["West", 9], ["East", 7], [null, 1], ["west", 2], ["East", 7]].map(([a, b]) => [c(a!), c(b!)]);
	assert.deepEqual(sortOrderBy(rows, [false, true]), [2, 5, 0, 1, 4, 3]);
	assert.deepEqual(sortOrderBy(rows, [true, false]), [4, 1, 0, 2, 5, 3]);
	assert.deepEqual(sortOrderBy(rows.map((r) => [r[0]]), [false]), sortOrder(rows.map((r) => r[0]), false));
});
