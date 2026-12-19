import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { addCondition, addTable, badName, changeName, clearConditions, convertTable, listSource, rectMinus, renameTable, RuleError, setValidation, tableHeadings } from "../src/rules";
import { renameNames } from "../src/file-formula";
import { validationAt } from "../src/cond";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => readFileSync(`tests/fixtures/${name}`);
const part = async (data: Uint8Array | Buffer, name: string) => (await (await JSZip.loadAsync(data)).file(name)?.async("string")) ?? "";
const rect = (r1: number, c1: number, r2: number, c2: number) => ({ r1, c1, r2, c2 });

test("names are checked as Excel checks them", () => {
	assert.equal(badName("Rate", []), null);
	assert.equal(badName("_tax.2026", []), null);
	assert.match(badName("A1", []) ?? "", /cell reference/);
	assert.match(badName("R1C1", []) ?? "", /R1C1/);
	assert.match(badName("two words", []) ?? "", /no spaces/);
	assert.match(badName("1st", []) ?? "", /starts with/);
	assert.match(badName("rate", ["Rate"]) ?? "", /already/);
});

test("renaming a name follows it in formulas, not in strings, other sheets' own names or function prefixes", () => {
	const r = (f: string) => renameNames(f, (n, sheet) => (n.toLowerCase() === "rate" && sheet === null ? "Tax" : null));
	assert.equal(r('Rate*2+LEN("Rate")'), 'Tax*2+LEN("Rate")');
	assert.equal(r("Sheet1!Rate+Rates+_xlpm.rate"), "Sheet1!Rate+Rates+_xlpm.rate");
});

test("a name is added, renamed everywhere it's used, given a sheet, and removed", async () => {
	let wb = await changeName(fixture("references.xlsx"), { next: { name: "Rate", formula: "=Sales!$B$2" } }, parseXml, serialize);
	let read = await readWorkbook(wb, parseXml);
	assert.deepEqual(read.names.find((n) => n.name === "Rate"), { name: "Rate", scope: undefined, formula: "Sales!$B$2" });
	await assert.rejects(changeName(wb, { next: { name: "rate", formula: "1" } }, parseXml, serialize), RuleError);
	await assert.rejects(changeName(wb, { next: { name: "Sales", formula: "1" } }, parseXml, serialize), /already/);
	// Used in a cell, then renamed: the cell follows.
	const { applyEdits } = await import("../src/xlsx-write");
	wb = await applyEdits(wb, [{ sheet: "Jan", ref: "C1", formula: "Rate*2", value: 0 }], parseXml, serialize);
	wb = await changeName(wb, { old: { name: "Rate" }, next: { name: "TaxRate", formula: "Sales!$B$3" } }, parseXml, serialize);
	assert.match(await part(wb, "xl/worksheets/sheet2.xml"), /<f>TaxRate\*2<\/f>/);
	read = await readWorkbook(wb, parseXml);
	assert.equal(read.names.find((n) => n.name === "TaxRate")?.formula, "Sales!$B$3");
	wb = await changeName(wb, { old: { name: "TaxRate" }, next: { name: "TaxRate", scope: "Feb", formula: "1" } }, parseXml, serialize);
	assert.match(await part(wb, "xl/workbook.xml"), /<definedName name="TaxRate" localSheetId="2">1<\/definedName>/);
	wb = await changeName(wb, { old: { name: "TaxRate", scope: "Feb" } }, parseXml, serialize);
	assert.doesNotMatch(await part(wb, "xl/workbook.xml"), /TaxRate/);
});

test("a rectangle with a piece taken out", () => {
	assert.deepEqual(rectMinus(rect(1, 1, 5, 5), rect(2, 2, 3, 3)), [rect(1, 1, 1, 5), rect(4, 1, 5, 5), rect(2, 1, 3, 1), rect(2, 4, 3, 5)]);
	assert.deepEqual(rectMinus(rect(1, 1, 2, 2), rect(1, 1, 9, 9)), []);
	assert.deepEqual(rectMinus(rect(1, 1, 2, 2), rect(5, 5, 9, 9)), [rect(1, 1, 2, 2)]);
});

test("data validation: a list on some cells, then part of it taken off", async () => {
	assert.equal(listSource("Yes, No ,Maybe"), '"Yes,No,Maybe"');
	assert.equal(listSource("=$A$1:$A$3"), "$A$1:$A$3");
	let wb = await setValidation(fixture("openpyxl-budget.xlsx"), "Budget", [rect(2, 6, 5, 6)], { type: "list", formula1: listSource("Yes,No"), allowBlank: true, arrow: true, errorStyle: "stop", error: "Pick one" }, parseXml, serialize);
	let sheet = findSheet(await readWorkbook(wb, parseXml), "Budget")!;
	assert.equal(validationAt(sheet, "F3")?.formula1, '"Yes,No"');
	assert.equal(validationAt(sheet, "F3")?.error, "Pick one");
	wb = await setValidation(wb, "Budget", [rect(3, 6, 3, 6)], { type: "whole", operator: "between", formula1: "1", formula2: "10", allowBlank: true, arrow: true, errorStyle: "warning" }, parseXml, serialize);
	sheet = findSheet(await readWorkbook(wb, parseXml), "Budget")!;
	assert.equal(validationAt(sheet, "F2")?.type, "list");
	assert.equal(validationAt(sheet, "F3")?.type, "whole");
	assert.equal(validationAt(sheet, "F3")?.formula2, "10");
	assert.equal(validationAt(sheet, "F4")?.type, "list");
	wb = await setValidation(wb, "Budget", [rect(1, 1, 100, 10)], null, parseXml, serialize);
	assert.doesNotMatch(await part(wb, "xl/worksheets/sheet1.xml"), /dataValidation/);
});

test("conditional formatting: a rule goes first with its own format, and Clear Rules takes cells out", async () => {
	let wb = await addCondition(fixture("cond.xlsx"), "Budget", [rect(1, 1, 10, 1)], { kind: "cellIs", operator: "greaterThan", formulas: ["5"] }, { fill: "#ffc7ce", color: "#9c0006", bold: true }, parseXml, serialize);
	const xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(xml, /<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" operator="greaterThan" dxfId="(\d+)" priority="1"><formula>5<\/formula><\/cfRule>/);
	const dxf = Number(/sqref="A1:A10"><cfRule[^>]*dxfId="(\d+)"/.exec(xml)![1]);
	const read = await readWorkbook(wb, parseXml);
	const sheet = read.sheets[0]!;
	const rule = sheet.conditions!.flatMap((b) => b.rules).find((r) => r.priority === 1)!;
	assert.equal(rule.dxf, dxf);
	assert.ok(sheet.conditions!.flatMap((b) => b.rules).every((r) => r === rule || r.priority > 1));
	wb = await addCondition(wb, "Budget", [rect(1, 2, 5, 2)], { kind: "text", operator: "containsText", text: 'a"b' }, { fill: "#ffeb9c" }, parseXml, serialize);
	assert.match(await part(wb, "xl/worksheets/sheet1.xml"), /<cfRule type="containsText" operator="containsText" text="a&quot;b" dxfId="\d+" priority="1"><formula>NOT\(ISERROR\(SEARCH\("a""b",B1\)\)\)<\/formula>/);
	wb = await addCondition(wb, "Budget", [rect(1, 3, 5, 3)], { kind: "colorScale", colors: ["#f8696b", "#ffeb84", "#63be7b"] }, {}, parseXml, serialize);
	assert.match(await part(wb, "xl/worksheets/sheet1.xml"), /<cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"\/><cfvo type="percentile" val="50"\/><cfvo type="max"\/><color rgb="FFF8696B"\/>/);
	wb = await clearConditions(wb, "Budget", [rect(1, 1, 5, 2)], parseXml, serialize);
	const after = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(after, /sqref="A6:A10"/);
	assert.doesNotMatch(after, /containsText/);
	wb = await clearConditions(wb, "Budget", null, parseXml, serialize);
	assert.doesNotMatch(await part(wb, "xl/worksheets/sheet1.xml"), /conditionalFormatting/);
	assert.equal((await readWorkbook(wb, parseXml)).sheets[0]!.conditions?.length ?? 0, 0);
});

test("Format as Table: headings, a table part Excel reads, refusals, rename and Convert to Range", async () => {
	assert.deepEqual(tableHeadings(["Name", "", "Name", "Total"]), ["Name", "Column2", "Name2", "Total"]);
	const { bytes, name } = await addTable(fixture("references.xlsx"), "Jan", rect(1, 1, 2, 1), ["Amount"], parseXml, serialize);
	assert.equal(name, "Table1");
	const read = await readWorkbook(bytes, parseXml);
	assert.deepEqual(read.tables?.find((t) => t.name === "Table1"), { name: "Table1", sheet: "Jan", ref: "A1:A2", columns: ["Amount"], headerRows: 1, totalsRows: 0 });
	assert.match(await part(bytes, "[Content_Types].xml"), /\/xl\/tables\/table2\.xml/);
	assert.match(await part(bytes, "xl/tables/table2.xml"), /id="2"/);
	await assert.rejects(addTable(bytes, "Sales", rect(2, 2, 6, 3), ["a", "b"], parseXml, serialize), /overlap the table Sales/);
	await assert.rejects(addTable(bytes, "Jan", rect(5, 1, 5, 1), ["a"], parseXml, serialize), /at least one row/);

	let wb = await renameTable(fixture("references.xlsx"), "Sales", "Orders", parseXml, serialize);
	assert.match(await part(wb, "xl/worksheets/sheet1.xml"), /<f>SUM\(Orders\[Total\]\)<\/f>/);
	assert.match(await part(wb, "xl/worksheets/sheet1.xml"), /Orders\[\[#This Row\],\[Qty\]\]/);
	await assert.rejects(renameTable(wb, "Orders", "Jan Total", parseXml, serialize), /no spaces/);
	wb = await convertTable(wb, "Orders", parseXml, serialize);
	const sheet = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(sheet, /<f>SUM\('Sales'!\$D\$2:\$D\$4\)<\/f>/);
	assert.match(sheet, /<f>'Sales'!\$B\$2\*'Sales'!\$C\$2<\/f>/);
	assert.doesNotMatch(sheet, /tablePart/);
	assert.equal((await JSZip.loadAsync(wb)).file("xl/tables/table1.xml"), null);
	assert.equal((await readWorkbook(wb, parseXml)).tables?.length ?? 0, 0);
});

test("a sheet's own names follow a rename as that sheet reads them, and an input message survives editing a check", async () => {
	const { applyEdits } = await import("../src/xlsx-write");
	// Feb has its own Tax; a Feb name using Tax reads Feb's, so renaming the workbook's Tax leaves it.
	let wb = await changeName(fixture("references.xlsx"), { next: { name: "Tax", formula: "1" } }, parseXml, serialize);
	wb = await changeName(wb, { next: { name: "Tax", scope: "Feb", formula: "2" } }, parseXml, serialize);
	wb = await changeName(wb, { next: { name: "Double", scope: "Feb", formula: "Tax*2" } }, parseXml, serialize);
	wb = await changeName(wb, { next: { name: "Half", formula: "Tax/2" } }, parseXml, serialize);
	wb = await changeName(wb, { old: { name: "Tax" }, next: { name: "Levy", formula: "1" } }, parseXml, serialize);
	const names = (await readWorkbook(wb, parseXml)).names;
	assert.equal(names.find((n) => n.name === "Double")?.formula, "Tax*2");
	assert.equal(names.find((n) => n.name === "Half")?.formula, "Levy/2");
	// Renaming Feb's own Tax follows into Feb's names.
	wb = await changeName(wb, { old: { name: "Tax", scope: "Feb" }, next: { name: "FebTax", scope: "Feb", formula: "2" } }, parseXml, serialize);
	assert.equal((await readWorkbook(wb, parseXml)).names.find((n) => n.name === "Double")?.formula, "FebTax*2");
	void applyEdits;
	// A check with an input message, edited: the message stays.
	let v = await setValidation(fixture("openpyxl-budget.xlsx"), "Budget", [rect(2, 6, 3, 6)], { type: "whole", operator: "between", formula1: "1", formula2: "9", allowBlank: true, arrow: true, errorStyle: "stop", promptTitle: "Units", prompt: "1 to 9" }, parseXml, serialize);
	v = await setValidation(v, "Budget", [rect(2, 6, 3, 6)], { type: "whole", operator: "between", formula1: "1", formula2: "5", allowBlank: true, arrow: true, errorStyle: "stop", error: "Too many" }, parseXml, serialize);
	assert.match(await part(v, "xl/worksheets/sheet1.xml"), /promptTitle="Units" prompt="1 to 9"/);
});

test("a pivot table reading a table by name follows it when it's renamed, and reads its cells once it's converted to a range", async () => {
	const JSZip = (await import("jszip")).default;
	const { createPivot } = await import("../src/pivot-create");
	const { applyEdits } = await import("../src/xlsx-write");
	const rows: (string | number)[][] = [["Region", "Amt"], ["East", 5], ["West", 7], ["East", 4]];
	const data = await applyEdits(fixture("openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JK"[j]}${i + 1}`, value }))), parseXml, serialize);
	const rect = { r1: 1, c1: 10, r2: 4, c2: 11 };
	const t = await addTable(data, "Net Worth", rect, ["Region", "Amt"], parseXml, serialize);
	const p = await createPivot(t.bytes, { sheet: "Net Worth", rect, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize);
	const z = await JSZip.loadAsync(p.bytes);
	const cache = Object.keys(z.files).find((f) => /pivotCacheDefinition\d+\.xml$/.test(f))!;
	z.file(cache, (await z.file(cache)!.async("string")).replace(/<worksheetSource [^>]*\/>/, `<worksheetSource name="${t.name}"/>`));
	const named = await z.generateAsync({ type: "uint8array" });
	const source = async (bytes: Uint8Array) => (await (await JSZip.loadAsync(bytes)).file(cache)!.async("string")).match(/<worksheetSource[^>]*>/)![0];
	assert.equal(await source(await renameTable(named, t.name, "Sales", parseXml, serialize)), `<worksheetSource name="Sales"/>`);
	assert.equal(await source(await convertTable(named, t.name, parseXml, serialize)), `<worksheetSource ref="J1:K4" sheet="Net Worth"/>`);
});
