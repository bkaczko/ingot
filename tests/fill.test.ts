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
	assert.deepEqual(vals([{ value: "Q1" }, { value: "Q3" }], 2), ["Q1", "Q3"]);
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

test("filled up or left from one cell, a series counts back", () => {
	const back = (s: Parameters<typeof fillValues>[0], n: number) => fillValues(s, n, move, { back: true }).map((o) => o.value);
	assert.deepEqual(back([{ value: 46091, fmt: "yyyy-mm-dd" }], 2), [46090, 46089]);
	assert.deepEqual(back([{ value: "Item 5" }], 2), ["Item 4", "Item 3"]);
	assert.deepEqual(back([{ value: "Item 1" }], 3), ["Item 0", "Item 1", "Item 2"]);
	assert.deepEqual(back([{ value: "Wed" }], 2), ["Tue", "Mon"]);
	assert.deepEqual(back([{ value: "Q1" }], 2), ["Q4", "Q3"]);
	assert.deepEqual(back([{ value: 5 }], 2), [5, 5]);
	// Two or more give their own direction, their order being the fill's.
	assert.deepEqual(back([{ value: 3 }, { value: 5 }], 2), [7, 9]);
});

test("dates a month or a year apart go on by month, and a time by an hour", () => {
	const day = (s: string) => Date.parse(`${s}T00:00:00Z`) / 86400000 + 25569;
	const fmt = "yyyy-mm-dd", dates = (...d: string[]) => d.map((x) => ({ value: day(x), fmt }));
	assert.deepEqual(vals(dates("2024-01-01", "2024-02-01"), 3), ["2024-03-01", "2024-04-01", "2024-05-01"].map(day));
	assert.deepEqual(vals(dates("2024-01-01", "2025-01-01"), 2), ["2026-01-01", "2027-01-01"].map(day));
	assert.deepEqual(vals(dates("2024-01-31", "2024-02-29"), 3), ["2024-03-31", "2024-04-30", "2024-05-31"].map(day));
	assert.deepEqual(vals(dates("2024-12-30", "2025-01-30"), 2), ["2025-02-28", "2025-03-30"].map(day));
	assert.deepEqual(vals(dates("2024-03-01", "2024-02-01"), 3), ["2024-01-01", "2023-12-01", "2023-11-01"].map(day));
	assert.deepEqual(vals(dates("2024-01-01", "2024-01-08"), 2), ["2024-01-15", "2024-01-22"].map(day));
	assert.deepEqual(vals([{ value: 0.375, fmt: "h:mm" }], 1), [0.416666666667]);
	assert.deepEqual(vals([{ value: 46000.5, fmt: "yyyy-mm-dd h:mm" }], 1), [46001.5]);
	assert.deepEqual(fillValues([{ value: 0, fmt: "[h]:mm" }], 1, move, { back: true }).map((o) => o.value), [0.958333333333]);
});

test("quarters go round, and long numbers keep every digit", () => {
	assert.deepEqual(vals([{ value: "Q4" }], 2), ["Q1", "Q2"]);
	assert.deepEqual(vals([{ value: "Qtr 3" }], 2), ["Qtr 4", "Qtr 1"]);
	assert.deepEqual(vals([{ value: "Q12" }], 1), ["Q13"]);
	assert.deepEqual(vals([{ value: "ID12345678901234567890" }], 1), ["ID12345678901234567891"]);
	assert.deepEqual(vals([{ value: "A1" }, { value: "A2" }, { value: "A4" }], 2), ["A6", "A7"]);
});

test("a formula's move says which source it's from, so rows a filter hides can be left out", () => {
	// Rows 2 and 5 fill 7 and 10: what's between is hidden.
	const rows = [2, 5, 7, 10];
	const out = fillValues([{ value: 1, formula: "A2" }, { value: 1, formula: "A5" }], 2, (f, steps, from) => `${f}+${rows[from + steps]! - rows[from]!}`);
	assert.deepEqual(out.map((o) => o.input), ["=A2+5", "=A5+5"]);
});
