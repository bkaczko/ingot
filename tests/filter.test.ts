import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { FilterError, columnValues, hiddenBy, readAutoFilter, saveFilter } from "../src/filter";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const budget = () => new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));

test("reads which values each filtered column shows, and other kinds as other", () => {
	const f = readAutoFilter('<autoFilter ref="B2:D9"><filterColumn colId="0"><filters blank="1"><filter val="a &amp; b"/><filter val="2"/></filters></filterColumn><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="3"/></customFilters></filterColumn></autoFilter>')!;
	assert.deepEqual(f.range, { r1: 2, c1: 2, r2: 9, c2: 4 });
	assert.deepEqual(f.columns.get(2), { values: ["a & b", "2"], blank: true });
	assert.deepEqual(f.columns.get(4), { other: true });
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
	const f = readAutoFilter('<autoFilter ref="A1:E4"><filterColumn colId="3"><top10 val="1"/></filterColumn></autoFilter>')!;
	assert.throws(() => hiddenBy(sheet, f), FilterError);
});
