import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { ColumnFilter, FilterError, columnValues, hiddenBy, meets, readAutoFilter, saveFilter } from "../src/filter";
import type { Sheet } from "../src/xlsx";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const budget = () => new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));

test("reads which values each filtered column shows, and other kinds as other", () => {
	const f = readAutoFilter('<autoFilter ref="B2:D9"><filterColumn colId="0"><filters blank="1"><filter val="a &amp; b"/><filter val="2"/></filters></filterColumn><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="3"/></customFilters></filterColumn></autoFilter>')!;
	assert.deepEqual(f.range, { r1: 2, c1: 2, r2: 9, c2: 4 });
	assert.deepEqual(f.columns.get(2), { values: ["a & b", "2"], blank: true });
	assert.deepEqual(f.columns.get(4), { custom: [{ op: "greaterThan", val: "3" }], and: false });
	assert.equal(readAutoFilter('<autoFilter ref="A1:C3"/>')!.columns.size, 0);
});

test("adds a filter, filters a column, and removes the filter, hiding and showing rows", async () => {
	let wb = await readWorkbook(budget(), parseXml);
	let sheet = wb.sheets[0]!;
	const range = { r1: 1, c1: 1, r2: 4, c2: 5 };
	let bytes = await saveFilter(budget(), sheet, { range, columns: new Map() }, { add: true }, parseXml, serialize);
	let xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(xml, /<autoFilter ref="A1:E4"\/>/);
	assert.match(await (await JSZip.loadAsync(bytes)).file("xl/workbook.xml")!.async("string"), /<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Budget!\$A\$1:\$E\$4<\/definedName>/);
	wb = await readWorkbook(bytes, parseXml);
	sheet = wb.sheets[0]!;
	const f = sheet.autoFilters![0]!;
	assert.deepEqual(columnValues(sheet, f, 1), { values: ["Food", "Fun", "Rent"], blank: false });
	// Show only Rent and Fun.
	bytes = await saveFilter(bytes, sheet, f, { columns: new Map([[1, { values: ["rent", "FUN"], blank: false }]]) }, parseXml, serialize);
	wb = await readWorkbook(bytes, parseXml);
	sheet = wb.sheets[0]!;
	assert.deepEqual([...sheet.hiddenRows!], [3]);
	assert.deepEqual(sheet.filters, [[1, 4]]);
	assert.deepEqual(sheet.autoFilters![0]!.columns.get(1), { values: ["rent", "FUN"], blank: false });
	// Removing it shows the row again, and takes the hidden name away.
	bytes = await saveFilter(bytes, sheet, sheet.autoFilters![0]!, { remove: true }, parseXml, serialize);
	wb = await readWorkbook(bytes, parseXml);
	assert.equal(wb.sheets[0]!.autoFilters, undefined);
	assert.equal(wb.sheets[0]!.hiddenRows?.size ?? 0, 0);
	xml = await (await JSZip.loadAsync(bytes)).file("xl/workbook.xml")!.async("string");
	assert.doesNotMatch(xml, /_FilterDatabase/);
});

test("refuses to work out a filter with a column filtered some other way", async () => {
	const sheet = (await readWorkbook(budget(), parseXml)).sheets[0]!;
	const f = readAutoFilter('<autoFilter ref="A1:E4"><filterColumn colId="3"><colorFilter dxfId="0"/></filterColumn></autoFilter>')!;
	assert.throws(() => hiddenBy(sheet, f), FilterError);
});

const sheetOf = (rows: (string | number | null)[][], fmt?: (v: number) => string): Sheet => {
	const cells = new Map<string, { value: string | number; text: string }>();
	rows.forEach((r, i) => r.forEach((v, j) => {
		if (v !== null) cells.set(`${"ABC"[j]}${i + 1}`, { value: v, text: typeof v === "number" && fmt ? fmt(v) : String(v) });
	}));
	return { name: "S", rows: rows.length, cols: 3, cells } as unknown as Sheet;
};

test("conditions, top 10, average and date groups work out which rows show, as Excel does", () => {
	const sheet = sheetOf([["Name", "Amount"], ["Apple pie", 120], ["apricot", 45], ["Banana", 300], ["Cherry", 80], [null, 10], ["Date", "n/a"]]);
	const shows = (col: number, cf: ColumnFilter) => hiddenBy(sheet, { range: { r1: 1, c1: 1, r2: 7, c2: 2 }, columns: new Map([[col, cf]]) }).show;
	assert.deepEqual(shows(2, { custom: [{ op: "greaterThan", val: "100" }], and: false }), [2, 4]);
	assert.deepEqual(shows(2, { custom: [{ op: "greaterThanOrEqual", val: "45" }, { op: "lessThan", val: "120" }], and: true }), [3, 5]);
	assert.deepEqual(shows(2, { custom: [{ op: "lessThan", val: "20" }, { op: "greaterThan", val: "250" }], and: false }), [4, 6]);
	assert.deepEqual(shows(1, { custom: [{ op: "equal", val: "ap*" }], and: false }), [2, 3]);
	assert.deepEqual(shows(1, { custom: [{ op: "notEqual", val: "*an*" }], and: false }), [2, 3, 5, 6, 7]);
	assert.deepEqual(shows(1, { custom: [{ op: "equal", val: "?herry" }], and: false }), [5]);
	assert.deepEqual(shows(1, { custom: [{ op: "equal", val: "" }], and: false }), [6]);
	assert.deepEqual(shows(1, { custom: [{ op: "greaterThan", val: "b" }], and: false }), [4, 5, 7]);
	assert.deepEqual(shows(2, { top10: { top: true, percent: false, val: 2 } }), [2, 4]);
	assert.deepEqual(shows(2, { top10: { top: false, percent: true, val: 40 } }), [3, 6]);
	assert.deepEqual(shows(2, { dynamic: "aboveAverage" }), [2, 4]);
	assert.deepEqual(shows(2, { dynamic: "belowAverage" }), [3, 5, 6]);
	assert.equal(meets({ value: 5, text: "5" }, { op: "equal", val: "5" }), true);
	// Wildcards match text only, as in Excel: "begins with 1" leaves out 123.
	assert.equal(meets({ value: 123, text: "123" }, { op: "equal", val: "1*" }), false);
	assert.equal(meets({ value: "123", text: "123" }, { op: "equal", val: "1*" }), true);
	assert.equal(meets({ value: 123, text: "123" }, { op: "notEqual", val: "*2*" }), true);
	assert.equal(meets({ value: "5", text: "5" }, { op: "greaterThan", val: "4" }), false);

	// 46023 is 1 January 2026; 46068 is 15 February 2026; 45658 is 1 January 2025.
	const dates = sheetOf([["When"], [46023], [46068], [45658]], (v) => String(v));
	const f = readAutoFilter('<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><dateGroupItem year="2026" month="2" dateTimeGrouping="month"/><dateGroupItem year="2025" dateTimeGrouping="year"/></filters></filterColumn></autoFilter>')!;
	assert.deepEqual(f.columns.get(1), { values: [], blank: false, dates: [{ grouping: "month", year: 2026, month: 2 }, { grouping: "year", year: 2025 }] });
	assert.deepEqual(hiddenBy(dates, f).show, [3, 4]);
	// Only cells shown as dates are in a date group.
	assert.deepEqual(hiddenBy(dates, f, false, (c) => c.value !== 45658).show, [3]);
	// Serial 60 is Excel's 29 February 1900.
	const leap = readAutoFilter('<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><dateGroupItem year="1900" month="2" day="29" dateTimeGrouping="day"/></filters></filterColumn></autoFilter>')!;
	assert.deepEqual(hiddenBy(sheetOf([["When"], [60], [61]]), leap).show, [2]);
});

test("conditions, top 10 and average filters are saved as Excel writes them, and read back", async () => {
	let bytes = budget();
	let sheet = (await readWorkbook(bytes, parseXml)).sheets[0]!;
	const range = { r1: 1, c1: 1, r2: 4, c2: 5 };
	bytes = await saveFilter(bytes, sheet, { range, columns: new Map() }, { add: true }, parseXml, serialize);
	sheet = (await readWorkbook(bytes, parseXml)).sheets[0]!;
	const save = async (cf: ColumnFilter) => {
		const out = await saveFilter(bytes, sheet, sheet.autoFilters![0]!, { columns: new Map([[2, cf]]) }, parseXml, serialize);
		const s = (await readWorkbook(out, parseXml)).sheets[0]!;
		const xml = await (await JSZip.loadAsync(out)).file("xl/worksheets/sheet1.xml")!.async("string");
		return { hidden: [...s.hiddenRows ?? []], back: s.autoFilters![0]!.columns.get(2), xml: /<filterColumn[\s\S]*<\/filterColumn>/.exec(xml)?.[0] };
	};
	let r = await save({ custom: [{ op: "greaterThan", val: "300" }, { op: "lessThan", val: "1000" }], and: true });
	assert.deepEqual(r.hidden, [2, 4]);
	assert.equal(r.xml, '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="300"/><customFilter operator="lessThan" val="1000"/></customFilters></filterColumn>');
	assert.deepEqual(r.back, { custom: [{ op: "greaterThan", val: "300" }, { op: "lessThan", val: "1000" }], and: true });
	r = await save({ top10: { top: false, percent: false, val: 1 } });
	assert.deepEqual(r.hidden, [2, 3]);
	assert.equal(r.xml, '<filterColumn colId="1"><top10 top="0" val="1" filterVal="200"/></filterColumn>');
	r = await save({ dynamic: "aboveAverage" });
	assert.deepEqual(r.hidden, [3, 4]);
	assert.match(r.xml!, /<dynamicFilter type="aboveAverage" val="706.8333/);
	assert.deepEqual(r.back, { dynamic: "aboveAverage" });
});
