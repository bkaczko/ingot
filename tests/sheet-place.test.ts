import { test } from "node:test";
import assert from "node:assert/strict";
import { sheetAfter } from "../src/sheet-place";

const s = (...names: string[]) => names.map((n) => (n.startsWith("-") ? { name: n.slice(1), hidden: true } : { name: n }));

test("a tab keeps showing its sheet when others are deleted, added or moved", () => {
	assert.deepEqual(sheetAfter(s("A", "B", "C"), s("B", "C"), 1), { index: 0, gone: false });
	assert.deepEqual(sheetAfter(s("B", "C"), s("A", "B", "C"), 0), { index: 1, gone: false });
	assert.deepEqual(sheetAfter(s("A", "B", "C"), s("C", "A", "B"), 2), { index: 0, gone: false });
});

test("a renamed sheet stays; a deleted one gives way to the nearest that isn't hidden", () => {
	assert.deepEqual(sheetAfter(s("A", "B"), s("A", "Costs"), 1), { index: 1, gone: false });
	assert.deepEqual(sheetAfter(s("A", "B", "C"), s("A", "C"), 1), { index: 1, gone: true });
	assert.deepEqual(sheetAfter(s("A", "B", "C"), s("A", "B"), 2), { index: 1, gone: true });
	assert.deepEqual(sheetAfter(s("A", "B", "C"), s("A", "-C"), 1), { index: 0, gone: true });
	// One deleted and another added at once isn't a rename when the sheet there was there before.
	assert.deepEqual(sheetAfter(s("A", "B"), s("X", "A"), 1), { index: 1, gone: true });
});
