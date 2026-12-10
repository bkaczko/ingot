import { test } from "node:test";
import assert from "node:assert/strict";
import { editText, typedValue } from "../src/typed";
import { formatNumber } from "../src/format";
import type { Cell } from "../src/xlsx";

const value = (s: string, ctx = {}) => typedValue(s, ctx).value;

test("text that starts with + or - stays as typed", () => {
	for (const s of ["+1 555 123 4567", "+1-555-123-4567", "- milk", "-", "+", "--5", "+-5", "1-2", "1/2", "12,34", "1.2.3", "Infinity", "0x10", "1e999", "$5€", "4:3", "2026-02-30", "13/45/2026", "  indented"]) assert.equal(value(s), s);
});

test("numbers, currency and percentages", () => {
	const cases: [string, number | boolean][] = [["5", 5], ["+5", 5], ["-5", -5], [".5", 0.5], ["5.", 5], ["1,234.50", 1234.5], ["$1,234.50", 1234.5], ["-$5", -5], ["$-5", -5], ["5€", 5], ["5 €", 5], ["$ 5", 5], ["5 %", 0.05], ["1e5", 100000], ["007", 7], [" 12 ", 12], ["TRUE", true], ["false", false], ["50%", 0.5], ["7.25%", 0.0725]];
	for (const [s, n] of cases) assert.equal(value(s), n, s);
	assert.equal(typedValue("50%").numFmt, "0%");
	assert.equal(typedValue("5").numFmt, undefined);
	assert.equal(value("4111111111111111111"), "4111111111111111111", "more digits than a number keeps");
});

test("dates and times, in both calendars", () => {
	assert.deepEqual(typedValue("2026-03-31"), { value: 46112, numFmt: "yyyy-mm-dd" });
	assert.equal(value("3/31/2026"), 46112);
	assert.equal(value("3/31/26"), 46112);
	assert.equal(value("3-31-2026"), 46112);
	assert.equal(value("3/31/2026 10:30"), 46112.4375);
	assert.equal(value("1.5.2026"), "1.5.2026");
	assert.equal(value("2026/3/31"), 46112);
	assert.equal(value("2026-03-31", { date1904: true }), 46112 - 1462);
	assert.equal(value("1900-01-01"), 1);
	assert.equal(value("1900-03-01"), 61);
	assert.deepEqual(typedValue("2026-03-31 10:30"), { value: 46112.4375, numFmt: "yyyy-mm-dd h:mm" });
	assert.equal(value("1:30 PM"), 0.5625);
	assert.equal(value("12:00 am"), 0);
	assert.equal(value("36:00"), 1.5);
});

test("text cells, apostrophes and .csv files keep what's typed", () => {
	assert.equal(value("00123", { text: true }), "00123");
	assert.equal(value("'00123"), "00123");
	for (const s of ["02135", "2026-04-01", "50%", "$5", "TRUE", "+1 555", "1e5", "'x", "1,500"]) assert.equal(value(s, { csv: true }), s);
	assert.deepEqual(typedValue("1.50", { csv: true }), { value: "1.50", calc: 1.5 });
	assert.equal(value("12", { csv: true }), 12);
});

test("leaving a cell's text box as it is means the same value", () => {
	const check = (v: string | number | boolean, fmt = "General", ctx = {}) => {
		const cell: Cell = { value: v, text: typeof v === "number" ? formatNumber(v, fmt) : String(v) };
		const t = editText(cell, fmt, ctx);
		const back = value(t, ctx);
		if (typeof v === "number") assert.ok(typeof back === "number" && Math.abs(back - v) < 1e-7, `${v} as ${fmt} edited as ${t} read back as ${back}`);
		else assert.equal(back, v, `edited as ${t}`);
	};
	for (const fmt of ["General", "yyyy-mm-dd", "dd/mm/yyyy", "d-mmm", "mmm-yy", "h:mm", "h:mm:ss AM/PM", "[h]:mm:ss", "mm:ss", "yyyy-mm-dd h:mm", "0 \"kg\"", "0%", "$#,##0.00", "d/m/yy"])
		for (const date1904 of [false, true])
			for (const n of [0, 0.5, 0.4375, 1, 1.5, 59, 60, 61, 1234.56789, 46112, 46112.4375, 46112.123456789, -3, 123456789.123])
				check(n, fmt, { date1904 });
	for (const s of ["007", "5", "=x", "'quoted", "2026-03-31", "TRUE", "plain", " 5 ", "two\nlines", "50%"]) check(s);
	for (const s of ["007", "2026-03-31", "'quoted", "plain", "1.50"]) check(s, "General", { csv: true });
	assert.equal(editText({ value: 46112, text: "31/03/2026" }, "dd/mm/yyyy"), "2026-03-31");
	assert.equal(editText({ value: 5, text: "5 kg" }, "0 \"kg\""), "5");
	assert.equal(editText({ value: 123456.789012345, text: "x" }, "General", { csv: true }), "123456.789012345");
});
