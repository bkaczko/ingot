import { test } from "node:test";
import assert from "node:assert/strict";
import { jump } from "../src/jump";

test("Ctrl+arrow goes to the edge of the filled block, or on to the next one, as in Excel", () => {
	// Column A: rows 2-4 filled, 5-6 empty, 7-8 filled.
	const rows = new Set([2, 3, 4, 7, 8]);
	const filled = (r: number, c: number) => c === 1 && rows.has(r);
	const down = (r: number, hidden?: Set<number>) => jump(filled, r, 1, 1, 0, 20, 5, { rows: hidden })[0];
	assert.equal(down(2), 4, "to the block's last cell");
	assert.equal(down(4), 7, "from its last cell, on to the next block");
	assert.equal(down(1), 2, "from an empty cell, to the first filled one");
	assert.equal(down(8), 20, "past the last block, to the sheet's edge");
	assert.equal(jump(filled, 8, 1, -1, 0, 20, 5)[0], 7);
	assert.equal(jump(filled, 7, 1, -1, 0, 20, 5)[0], 4);
	assert.equal(jump(filled, 2, 1, -1, 0, 20, 5)[0], 1);
	assert.equal(down(2, new Set([3])), 4, "hidden rows are passed over");
	assert.equal(down(4, new Set([7])), 8);
	assert.deepEqual(jump(filled, 3, 1, 0, 1, 20, 5), [3, 5], "across, to the last column");
	assert.deepEqual(jump(filled, 20, 1, 1, 0, 20, 5), [20, 1], "at the edge already");
});

test("Double-clicking the fill handle fills down as far as the column beside it goes", async () => {
	const { fillDownTo } = await import("../src/jump");
	// A1:A10 filled; B1 holds the formula to fill; C5 is in the way of a fill in column C.
	const cells = new Set(["1,1", "2,1", "3,1", "4,1", "5,1", "6,1", "7,1", "8,1", "9,1", "10,1", "1,2", "1,3", "5,3", "1,5"]);
	const filled = (r: number, c: number) => cells.has(`${r},${c}`);
	assert.equal(fillDownTo(filled, { r1: 1, c1: 2, r2: 1, c2: 2 }, 100), 10, "to the end of column A");
	assert.equal(fillDownTo(filled, { r1: 1, c1: 2, r2: 1, c2: 3 }, 100), 4, "stops before C5");
	assert.equal(fillDownTo(filled, { r1: 1, c1: 5, r2: 1, c2: 5 }, 100), null, "nothing beside it");
	assert.equal(fillDownTo(filled, { r1: 10, c1: 2, r2: 10, c2: 2 }, 100), null, "already at the end");
});

test("Paste special › Transpose turns references as Excel does", async () => {
	const { transposeFormula } = await import("../src/refs");
	// Excel's own transposes of 79-transpose.xlsx: A1:C1 pasted at E3, and A1:D1 pasted at I3.
	const block3 = { r1: 1, c1: 1, r2: 1, c2: 3 }, block4 = { r1: 1, c1: 1, r2: 1, c2: 4 };
	assert.equal(transposeFormula("A1*2", { row: 1, col: 2 }, { row: 4, col: 5 }, block3, { row: 3, col: 5 }), "E3*2");
	assert.equal(transposeFormula("$A$1+A1+A$1+$A1+F9", { row: 1, col: 3 }, { row: 5, col: 5 }, block3, { row: 3, col: 5 }), "$E$3+E3+$E3+E$3+M8");
	assert.equal(transposeFormula("$F$9+F$9+$F9+SUM(A1:B1)+SUM($G$1:H2)", { row: 1, col: 4 }, { row: 6, col: 9 }, block4, { row: 3, col: 9 }), "$F$9+F$9+$F9+SUM(I3:I4)+SUM($I$9:J10)");
});
