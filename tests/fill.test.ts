import { test } from "node:test";
import assert from "node:assert/strict";
import { fillValues } from "../src/fill";

const move = (f: string, steps: number) => `${f}@${steps}`;
const vals = (sources: Parameters<typeof fillValues>[0], n: number) => fillValues(sources, n, move).map((o) => o.input || o.value);

test("numbers: one repeats, two or more continue their trend", () => {
	assert.deepEqual(vals([{ value: 5 }], 3), [5, 5, 5]);
	assert.deepEqual(vals([{ value: 1 }, { value: 3 }], 3), [5, 7, 9]);
	assert.deepEqual(vals([{ value: 1 }, { value: 2 }, { value: 4 }], 2), [5.333333333333, 6.833333333333]);
	assert.deepEqual(vals([{ value: 0.1 }, { value: 0.2 }], 2), [0.3, 0.4]);
});

test("a date steps a day; text with a number counts on; names carry on in the same case", () => {
	assert.deepEqual(vals([{ value: 46000, fmt: "yyyy-mm-dd" }], 2), [46001, 46002]);
	assert.deepEqual(vals([{ value: "Week 9" }], 2), ["Week 10", "Week 11"]);
	assert.deepEqual(vals([{ value: "Q1" }, { value: "Q3" }], 2), ["Q5", "Q7"]);
	assert.deepEqual(vals([{ value: "Item 007" }], 1), ["Item 008"]);
	assert.deepEqual(vals([{ value: "Nov" }], 3), ["Dec", "Jan", "Feb"]);
	assert.deepEqual(vals([{ value: "FRIDAY" }], 3), ["SATURDAY", "SUNDAY", "MONDAY"]);
	assert.deepEqual(vals([{ value: "Mon" }, { value: "Wed" }], 2), ["Fri", "Sun"]);
});

test("formulas move with their cells, text repeats, and the pattern cycles", () => {
	assert.deepEqual(vals([{ value: 3, formula: "A1*2" }], 2), ["=A1*2@1", "=A1*2@2"]);
	assert.deepEqual(vals([{ value: "x", style: 4 }, { value: 7, formula: "B1" }], 3), ["x", "=B1@2", "x"]);
	assert.equal(fillValues([{ value: "x", style: 4 }], 1, move)[0]!.style, 4);
});
