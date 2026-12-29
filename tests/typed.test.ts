import { test } from "node:test";
import assert from "node:assert/strict";
import { editText, isFractionFormat, isPercentFormat, typedValue } from "../src/typed";
import { formatNumber } from "../src/format";
import type { Cell } from "../src/xlsx";

const value = (s: string, ctx = {}) => typedValue(s, ctx).value;

test("text that starts with + or - stays as typed", () => {
	for (const s of ["+1 555 123 4567", "+1-555-123-4567", "- milk", "-", "+", "--5", "+-5", "12,34", "1.2.3", "Infinity", "0x10", "1e999", "$5€", "4:3", "2026-02-30", "13/45/2026", "  indented"]) assert.equal(value(s), s);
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

test("dates with month names or no year, fractions and negatives in brackets read as Excel for the web reads them", () => {
	const today = new Date(2026, 11, 22);
	const cases: [string, number, string | undefined][] = [
		["Jan 5", 46027, "d-mmm"], ["january 5", 46027, "d-mmm"], ["5-Jan", 46027, "d-mmm"], ["5/Jan", 46027, "d-mmm"], ["Sept 5", 46270, "d-mmm"],
		["Janu 5", 46027, "d-mmm"], ["Jan 26", 46048, "d-mmm"], ["Jan 2026", 46023, "mmm-yy"], ["Jan 32", 11689, "mmm-yy"], ["Feb 29", 47150, "mmm-yy"],
		["Jan 0", 36526, "mmm-yy"], ["Jan 1900", 1, "mmm-yy"], ["Jan 5, 2026", 46027, "d-mmm-yy"], ["5-Jan-26", 46027, "d-mmm-yy"], ["5/Jan/2026", 46027, "d-mmm-yy"],
		["Jan 5 10:30", 46027.4375, "m/d/yyyy h:mm"], ["Jan 5, 2026 10:30 AM", 46027.4375, "m/d/yyyy h:mm"], ["1/2", 46024, "d-mmm"], ["1-2", 46024, "d-mmm"],
		["2/30", 10990, "mmm-yy"], ["1/2026", 46023, "mmm-yy"], ["12/99", 36495, "mmm-yy"], ["1/2/3", 37623, "yyyy-mm-dd"],
		["1 1/2", 1.5, "# ?/?"], ["-1 1/2", -1.5, "# ?/?"], ["0 1/2", 0.5, "# ?/?"], ["1 3/16", 1.1875, "# ??/??"], ["1 3/2", 2.5, "# ?/?"],
		["(100)", -100, undefined], ["( 100 )", -100, undefined], ["(1,000.50)", -1000.5, undefined], ["($100)", -100, undefined], ["$(100)", -100, undefined],
		["-(100)", -100, undefined], ["(100%)", -1, "0%"], ["(1e3)", -1000, undefined],
	];
	for (const [s, n, f] of cases) {
		const t = typedValue(s, { today });
		assert.deepEqual([t.value, t.numFmt], [n, f], s);
	}
	for (const s of ["Jan 5 2026", "Jan 5,2026", "Jan-5-2026", "5 January, 2026", "Ja 5", "Monday, January 5, 2026", "Jan. 5", "2026-Jan-05", "Feb 29, 2025", "13/1", "2026/1", "1 1/0", "1  1/2", "(-100)", "100-"]) {
		assert.equal(typedValue(s, { today }).value, s, s);
	}
	assert.equal(typedValue("Jan 5", { today, date1904: true }).value, 46027 - 1462);
	assert.equal(editText({ value: "Jan 5", text: "Jan 5" } as never), "'Jan 5", "text that would read as a date keeps its apostrophe");
});

test("in a cell formatted as a fraction, 1/2 is a half, as in Excel", () => {
	const ctx = { fraction: true, today: new Date(2026, 11, 22) };
	assert.deepEqual([typedValue("1/2", ctx), typedValue("-3/4", ctx), typedValue("10/4", ctx), typedValue("1 1/2", ctx).value], [{ value: 0.5 }, { value: -0.75 }, { value: 2.5 }, 1.5]);
	assert.equal(typedValue("1/2/2026", ctx).value, 46024);
	assert.deepEqual(["# ?/?", "# ??/??", "# ?/16", "?/?", "m/d/yyyy", "d/m", "0.00", "General", undefined, '0 "a/b"'].map((f) => isFractionFormat(f)), [true, true, true, true, false, false, false, false, false, false]);
});

test("an error value typed is one, as in Excel, unless the cell is text", () => {
	assert.deepEqual(typedValue("#n/a"), { value: "#N/A", error: true });
	assert.deepEqual(typedValue("#DIV/0!"), { value: "#DIV/0!", error: true });
	assert.deepEqual(typedValue("#N/A", { text: true }), { value: "#N/A" });
	assert.deepEqual(typedValue("#1"), { value: "#1" });
});

test("numbers typed in a cell that shows percentages are percents, and it's edited as one", () => {
	const percent = { percent: true };
	for (const [s, n] of [["60", 0.6], [".6", 0.6], ["-7.5", -0.075], ["60%", 0.6], ["1", 0.01], ["0", 0]] as const) assert.ok(Math.abs((value(s, percent) as number) - n) < 1e-12, `${s} gave ${String(value(s, percent))}`);
	assert.equal(value("n/a", percent), "n/a");
	assert.equal(value("60"), 60);
	assert.equal(editText({ value: 1.5, text: "150%" }, "0%", percent), "150%");
	assert.equal(value(editText({ value: 0.005, text: "1%" }, "0%", percent), percent), 0.005);
	for (const v of [0, 1e-300, 2.220446049250313e-16, 3e-9, 1e-8, 0.00001, 12345]) assert.equal(value(editText({ value: v, text: "" }, "0%", percent), percent), v, `${v} left as it is`);
	assert.equal(isPercentFormat("0.0%"), true);
	assert.equal(isPercentFormat('0"%"'), false);
});

test("an hour with AM or PM is a time", () => {
	assert.deepEqual(typedValue("5 PM"), { value: 17 / 24, numFmt: "h:mm AM/PM" });
	assert.equal(value("5 p"), 17 / 24);
	assert.equal(value("5PM"), "5PM");
	assert.equal(value("13 PM"), "13 PM");
});
