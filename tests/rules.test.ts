import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { addCondition, addTable, badName, changeCondition, changeName, clearConditions, convertTable, limitShown, limitTyped, listSource, onItsSheet, readsTable, rectMinus, renameTable, RuleError, setValidation, tableHeadings, typedFormula, savedStops } from "../src/rules";
import { renameNames } from "../src/file-formula";
import { formulaJobs, validationAt } from "../src/cond";
import { duplicateSheet } from "../src/sheet-copy";
import { strictly, tableSlicerBook } from "./slicer-book";
import { rowsXml, smallBook } from "./small-book";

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
	// In German the items are typed apart by ";", and the file's commas can't be in one.
	assert.equal(listSource("Ja; Nein", ";"), '"Ja,Nein"');
	assert.throws(() => listSource("1,5;2,5", ";"), RuleError);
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
	assert.deepEqual(tableHeadings(["Name", "", "Name", "Total", ""]), ["Name", "Column1", "Name2", "Total", "Column2"]);
	const { bytes, name } = await addTable(fixture("references.xlsx"), "Jan", rect(1, 1, 2, 1), ["Amount"], parseXml, serialize);
	assert.equal(name, "Table1");
	const read = await readWorkbook(bytes, parseXml);
	assert.deepEqual(read.tables?.find((t) => t.name === "Table1"), { name: "Table1", sheet: "Jan", ref: "A1:A2", columns: ["Amount"], headerRows: 1, totalsRows: 0, filterButtons: true, style: { name: "TableStyleMedium2", rowStripes: true, columnStripes: false, firstColumn: false, lastColumn: false } });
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

test("Rules Manager: a single rule edited in its place, given other cells, or deleted, the order kept", async () => {
	const rules = async (wb: Uint8Array) => (await readWorkbook(wb, parseXml)).sheets[0]!.conditions!.flatMap((b) => b.rules.map((r) => ({ p: r.priority, type: r.type, ranges: b.ranges })));
	const src = new Uint8Array(fixture("cond.xlsx"));
	// Edit the 2nd rule (between): it stays 2nd, on B2:B4, beside the rule it shares a block with.
	let wb = await changeCondition(src, "Budget", 2, { spec: { kind: "text", operator: "beginsWith", text: "F" }, look: { fill: "#c6efce", bold: true } }, parseXml, serialize);
	let xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(xml, /<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1000<\/formula><\/cfRule><cfRule type="beginsWith" operator="beginsWith" text="F" dxfId="(\d+)" priority="2"><formula>LEFT\(B2,LEN\("F"\)\)="F"<\/formula><\/cfRule><\/conditionalFormatting>/);
	const dxf = Number(/type="beginsWith"[^>]*dxfId="(\d+)"/.exec(xml)![1]);
	assert.deepEqual((await readWorkbook(wb, parseXml)).dxfs![dxf], { fill: "#c6efce", bold: true });
	// Its cells: a block of its own, after the one it left; its formula follows its new top left.
	wb = await changeCondition(wb, "Budget", 2, { ranges: [rect(5, 5, 9, 5), rect(2, 7, 2, 7)] }, parseXml, serialize);
	xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(xml, /<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs"[^>]*priority="1"[^>]*>[^]*?<\/cfRule><\/conditionalFormatting><conditionalFormatting sqref="E5:E9 G2"><cfRule type="beginsWith"[^>]*priority="2"><formula>LEFT\(E2,LEN\("F"\)\)="F"<\/formula><\/cfRule><\/conditionalFormatting>/);
	// A rule alone in its block just takes the cells.
	wb = await changeCondition(wb, "Budget", 5, { ranges: [rect(2, 3, 9, 3)] }, parseXml, serialize);
	assert.match(await part(wb, "xl/worksheets/sheet1.xml"), /<conditionalFormatting sqref="C2:C9"><cfRule type="dataBar" priority="5">/);
	// Delete the 3rd: the rest are 1 to 8 in the same order, and an emptied block goes.
	const was = await rules(wb);
	wb = await changeCondition(wb, "Budget", 3, { delete: true }, parseXml, serialize);
	const now = await rules(wb);
	assert.deepEqual(now.map((r) => r.p).sort((a, b) => a - b), [1, 2, 3, 4, 5, 6, 7, 8]);
	assert.deepEqual(now.slice().sort((a, b) => a.p - b.p).map((r) => r.type), was.filter((r) => r.p !== 3).sort((a, b) => a.p - b.p).map((r) => r.type));
	wb = await changeCondition(wb, "Budget", 3, { delete: true }, parseXml, serialize);
	assert.doesNotMatch(await part(wb, "xl/worksheets/sheet1.xml"), /sqref="A2:A4"/, "its block had nothing else");
	await assert.rejects(changeCondition(wb, "Budget", 42, { delete: true }, parseXml, serialize), RuleError);
});

test("Rules Manager: a data bar's Excel 2010 half goes and moves with it, and Excel 2010's own rules are edited", async () => {
	const zip = await JSZip.loadAsync(fixture("cond.xlsx"));
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	const id = "{00000000-000E-0000-0000-000001000000}";
	const x14 = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>C2:C4</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="iconSet" priority="10" id="{1}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>E2:E4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`;
	zip.file("xl/worksheets/sheet1.xml", sheet.replace(/<cfRule type="dataBar" priority="5">(<dataBar>.*?<\/dataBar>)<\/cfRule>/, `<cfRule type="dataBar" priority="5">$1<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${id}</x14:id></ext></extLst></cfRule>`).replace("</worksheet>", `${x14}</worksheet>`));
	const src = await zip.generateAsync({ type: "uint8array" });
	let wb = await changeCondition(src, "Budget", 5, { ranges: [rect(2, 3, 6, 3)] }, parseXml, serialize);
	let xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(xml, /<conditionalFormatting sqref="C2:C6"><cfRule type="dataBar"/);
	assert.match(xml, /<xm:sqref>C2:C6<\/xm:sqref>/);
	// Made one of the older kinds, it goes to the sheet's main list, in its place.
	xml = await part(await changeCondition(wb, "Budget", 10, { spec: { kind: "containsBlanks" }, look: { bold: true } }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(xml, /<conditionalFormatting sqref="E2:E4"><cfRule type="containsBlanks" dxfId="\d+" priority="10">/);
	assert.doesNotMatch(xml, /3Stars/);
	wb = await changeCondition(wb, "Budget", 10, { ranges: [rect(2, 5, 9, 5)] }, parseXml, serialize);
	assert.match(await part(wb, "xl/worksheets/sheet1.xml"), /<xm:sqref>E2:E9<\/xm:sqref>/);
	wb = await changeCondition(wb, "Budget", 5, { delete: true }, parseXml, serialize);
	xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.doesNotMatch(xml, /dataBar/);
	assert.match(xml, /3Stars/);
	assert.match(xml, /<x14:cfRule type="iconSet" priority="9"/, "renumbered with the rest");
	wb = await changeCondition(wb, "Budget", 9, { delete: true }, parseXml, serialize);
	assert.doesNotMatch(await part(wb, "xl/worksheets/sheet1.xml"), /extLst/, "the emptied extension goes");
});

test("Rules Manager: an edit keeps what the rule window doesn't show, and a data bar keeps its Excel 2010 half", async () => {
	const zip = await JSZip.loadAsync(fixture("cond.xlsx"));
	// Rule 1's format: red text, a bottom border and a number format.
	const styles = await zip.file("xl/styles.xml")!.async("string");
	zip.file("xl/styles.xml", styles.replace(/<dxfs count="(\d+)"><dxf>[^]*?<\/dxf>/, (_m, n: string) => `<dxfs count="${n}"><dxf><font><u/><color rgb="FFFF0000"/></font><numFmt numFmtId="200" formatCode="0.0"/><border><bottom style="thin"><color rgb="FF000000"/></bottom></border></dxf>`));
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	const id = "{00000000-000E-0000-0000-000001000000}";
	const x14 = `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" gradient="0" border="1"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:fillColor rgb="FF638EC6"/><x14:borderColor rgb="FF638EC6"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>C2:C4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`;
	zip.file("xl/worksheets/sheet1.xml", sheet.replace(/<cfRule type="dataBar" priority="5">(<dataBar>.*?<\/dataBar>)<\/cfRule>/, `<cfRule type="dataBar" priority="5">$1<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:id>${id}</x14:id></ext></extLst></cfRule>`).replace("</worksheet>", `${x14}</worksheet>`));
	const src = await zip.generateAsync({ type: "uint8array" });
	// Rule 1 edited to bold with a fill: underline, number format and border stay; the red goes (the window cleared it).
	let wb = await changeCondition(src, "Budget", 1, { spec: { kind: "cellIs", operator: "greaterThan", formulas: ["2000"] }, look: { bold: true, fill: "#ffeb9c" } }, parseXml, serialize);
	const n = Number(/<cfRule type="cellIs" dxfId="(\d+)" priority="1"|<cfRule type="cellIs"[^>]*dxfId="(\d+)"[^>]*priority="1"/.exec(await part(wb, "xl/worksheets/sheet1.xml"))!.slice(1).find(Boolean));
	const dxf = [...(await part(wb, "xl/styles.xml")).matchAll(/<dxf>[^]*?<\/dxf>/g)][n]![0];
	assert.equal(dxf, `<dxf><font><b/><u/></font><numFmt numFmtId="200" formatCode="0.0"/><fill><patternFill><bgColor rgb="FFFFEB9C"/></patternFill></fill><border><bottom style="thin"><color rgb="FF000000"/></bottom></border></dxf>`);
	// With none of the four, the border alone still makes a format.
	wb = await changeCondition(src, "Budget", 1, { spec: { kind: "cellIs", operator: "greaterThan", formulas: ["2000"] }, look: {} }, parseXml, serialize);
	// The data bar: only its colour changes, in both halves.
	wb = await changeCondition(src, "Budget", 5, { spec: { kind: "dataBar", color: "#ff0000" }, look: {} }, parseXml, serialize);
	const xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(xml, /<x14:id>\{00000000-000E-0000-0000-000001000000\}<\/x14:id>/);
	assert.match(xml, /<x14:dataBar minLength="0" maxLength="100" gradient="0" border="1"><x14:cfvo type="autoMin"\/><x14:cfvo type="autoMax"\/><x14:fillColor rgb="FFFF0000"\/><x14:borderColor rgb="FF638EC6"\/>/);
	assert.match(xml, /<cfRule type="dataBar" priority="5"><dataBar>.*?<color rgb="FFFF0000"\/><\/dataBar>/);
});

test("date periods, icon sets and scales or bars with stops of their own are written as Excel writes them and read back to edit", async () => {
	const { conditionDraft } = await import("../src/rules-draft");
	let wb = await addCondition(fixture("cond.xlsx"), "Budget", [rect(2, 1, 10, 1)], { kind: "timePeriod", period: "lastWeek" }, { fill: "#ffc7ce" }, parseXml, serialize);
	wb = await addCondition(wb, "Budget", [rect(2, 2, 10, 2)], { kind: "iconSet", set: "3Arrows", reverse: true, showValue: false, stops: [{ type: "percent", val: "0" }, { type: "num", val: "5" }, { type: "formula", val: "$C$1" }] }, {}, parseXml, serialize);
	wb = await addCondition(wb, "Budget", [rect(2, 3, 10, 3)], { kind: "colorScale", colors: ["#f8696b", "#63be7b"], stops: [{ type: "num", val: "0" }, { type: "percentile", val: "90" }] }, {}, parseXml, serialize);
	wb = await addCondition(wb, "Budget", [rect(2, 4, 10, 4)], { kind: "dataBar", color: "#638ec6", stops: [{ type: "percent", val: "10" }, { type: "max" }] }, {}, parseXml, serialize);
	const xml = await part(wb, "xl/worksheets/sheet1.xml");
	assert.match(xml, /<cfRule type="timePeriod" timePeriod="lastWeek" dxfId="\d+" priority="4"><formula>AND\(TODAY\(\)-ROUNDDOWN\(A2,0\)&gt;=\(WEEKDAY\(TODAY\(\)\)\),TODAY\(\)-ROUNDDOWN\(A2,0\)&lt;\(WEEKDAY\(TODAY\(\)\)\+7\)\)<\/formula>/);
	assert.match(xml, /<cfRule type="iconSet" priority="3"><iconSet iconSet="3Arrows" showValue="0" reverse="1"><cfvo type="percent" val="0"\/><cfvo type="num" val="5"\/><cfvo type="formula" val="\$C\$1"\/><\/iconSet>/);
	assert.match(xml, /<colorScale><cfvo type="num" val="0"\/><cfvo type="percentile" val="90"\/><color rgb="FFF8696B"\/><color rgb="FF63BE7B"\/><\/colorScale>/);
	assert.match(xml, /<dataBar><cfvo type="percent" val="10"\/><cfvo type="max"\/><color rgb="FF638EC6"\/><\/dataBar>/);
	const rules = (await readWorkbook(wb, parseXml)).sheets[0]!.conditions!.flatMap((b) => b.rules);
	const draft = (p: number) => conditionDraft(rules.find((r) => r.priority === p)!, undefined, (f) => `=${f}`);
	assert.deepEqual(draft(4), { kind: "timePeriod", period: "lastWeek", look: undefined });
	assert.deepEqual(draft(3), { kind: "iconSet", iconSet: "3Arrows", reverse: true, iconOnly: true, stops: [{ type: "percent", val: "0" }, { type: "num", val: "5" }, { type: "formula", val: "=$C$1" }] });
	assert.deepEqual(draft(2)?.stops, [{ type: "num", val: "0" }, { type: "percentile", val: "50" }, { type: "percentile", val: "90" }]);
	assert.deepEqual(draft(1)?.stops, [{ type: "percent", val: "10" }, { type: "max" }]);
});

test("averages by standard deviations, icons compared with >, of any set, and rules that read another sheet", async () => {
	const { conditionDraft } = await import("../src/rules-draft");
	const { conditionalLooks } = await import("../src/cond");
	const name = "xl/worksheets/sheet1.xml", stops = [{ type: "percent", val: "0" }, { type: "num", val: "2", gt: true }, { type: "max" }];
	const add = (wb: Uint8Array, col: number, spec: Parameters<typeof addCondition>[3], look = {}) => addCondition(wb, "Budget", [rect(20, col, 24, col)], spec, look, parseXml, serialize);
	const { applyEdits } = await import("../src/xlsx-write");
	let wb: Uint8Array = await applyEdits(fixture("cond.xlsx"), [1, 2, 3, 4, 5].flatMap((v, i) => ["A", "B", "C", "D", "E"].map((c) => ({ sheet: "Budget", ref: `${c}${20 + i}`, value: v }))), parseXml, serialize);
	wb = await add(wb, 1, { kind: "average", below: false, stdDev: 1 }, { bold: true });
	wb = await add(wb, 2, { kind: "average", below: true, equal: true }, { bold: true });
	wb = await add(wb, 3, { kind: "iconSet", set: "3Arrows", reverse: false, showValue: true, stops }, {});
	wb = await add(wb, 4, { kind: "iconSet", set: "3Arrows", reverse: false, showValue: true, stops, icons: [{ set: "NoIcons", id: 0 }, { set: "3Stars", id: 1 }, { set: "3Flags", id: 2 }] }, {});
	wb = await add(wb, 5, { kind: "cellIs", operator: "greaterThan", formulas: ["Other!$A$1"] }, { fill: "#ffc7ce" });
	const xml = await part(wb, name);
	assert.match(xml, /<cfRule type="aboveAverage" stdDev="1" dxfId="\d+" priority="5"\/>/);
	assert.match(xml, /<cfRule type="aboveAverage" aboveAverage="0" equalAverage="1"/);
	assert.match(xml, /<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"\/><cfvo type="num" val="2" gte="0"\/><cfvo type="max"\/><\/iconSet>/);
	assert.match(xml, /<x14:iconSet iconSet="3Arrows" custom="1"><x14:cfvo type="percent"><xm:f>0<\/xm:f><\/x14:cfvo><x14:cfvo type="num" gte="0"><xm:f>2<\/xm:f><\/x14:cfvo><x14:cfvo type="max"\/><x14:cfIcon iconSet="NoIcons" iconId="0"\/>/);
	assert.match(xml, /<x14:cfRule type="cellIs" operator="greaterThan" priority="1" id="\{[-0-9A-F]+\}"><xm:f>Other!\$A\$1<\/xm:f><x14:dxf><fill>.*?<\/fill><\/x14:dxf><\/x14:cfRule><xm:sqref>E20:E24<\/xm:sqref>/);
	assert.equal([...xml.matchAll(/<ext /g)].length, 1);
	const sheet = (await readWorkbook(wb, parseXml)).sheets[0]!, rules = sheet.conditions!.flatMap((b) => b.rules);
	const draft = (p: number) => conditionDraft(rules.find((r) => r.priority === p)!, undefined, (f) => `=${f}`);
	assert.equal(draft(5)?.edge, "1");
	assert.equal(draft(4)?.edge, "equal");
	assert.deepEqual(draft(3)?.stops, stops);
	assert.deepEqual(draft(2)?.icons, [{ set: "NoIcons", id: 0 }, { set: "3Stars", id: 1 }, { set: "3Flags", id: 2 }]);
	assert.equal(rules.find((r) => r.priority === 1)?.look?.fill, "#ffc7ce");
	const looks = conditionalLooks(sheet, [], false, new Map([20, 21, 22, 23, 24].map((r) => [`${sheet.conditions!.findIndex((b) => b.rules[0]!.look)}.0.0@E${r}`, 3])));
	assert.deepEqual([20, 21, 22, 23, 24].map((r) => looks.get(`D${r}`)?.icon?.set), [undefined, undefined, "3Stars", "3Stars", "3Flags"]);
	assert.deepEqual([22, 23].map((r) => looks.get(`E${r}`)?.fill), [undefined, "#ffc7ce"]);
	// A rule that comes to read another sheet moves to Excel 2010's part with its format, and back.
	const there = await changeCondition(wb, "Budget", 5, { spec: { kind: "expression", formula: "Other!A1>1" }, look: { bold: true } }, parseXml, serialize);
	assert.match(await part(there, name), /<x14:cfRule type="expression" priority="5" id="[^"]+"><xm:f>Other!A1&gt;1<\/xm:f><x14:dxf><font><b\/><\/font><\/x14:dxf>/);
	const back = await part(await changeCondition(there, "Budget", 5, { spec: { kind: "expression", formula: "A1>1" }, look: { italic: true } }, parseXml, serialize), name);
	assert.match(back, /<conditionalFormatting sqref="A20:A24"><cfRule type="expression" dxfId="\d+" priority="5"><formula>A1&gt;1/);
});

test("a formula typed in a window is saved only as Excel can read it", () => {
	assert.equal(typedFormula("=SUM(a1:a3"), "SUM(A1:A3)");
	assert.equal(typedFormula("XLOOKUP(A1,B:B,C:C)>2"), "_xlfn.XLOOKUP(A1,B:B,C:C)>2");
	for (const f of ["A1+", "5 apples", "A1;A2", "SUM()", "", "{1;2,3}", "[@Qty]", "Sales[Qty]"]) assert.equal(typedFormula(f), null, f);
	assert.equal(typedFormula("Sales[Qty]", true), "Sales[Qty]");
	assert.equal(readsTable("SUM(Sales[Qty])"), true);
	for (const f of ["[1]Sheet1!A1", '"a[b]"', "'x[1]'!A1"]) assert.equal(readsTable(f), false, f);
	assert.equal(onItsSheet("$A$1+Rate+Jan!B2+SUM(C:C)", "My sheet"), "'My sheet'!$A$1+Rate+Jan!B2+SUM('My sheet'!C:C)");
});

test("a check's dates and times show only as what reads back the same", () => {
	assert.equal(limitShown("46387", "date", false), "2026-12-31");
	assert.equal(limitShown("1", "date", false), "1900-01-01");
	assert.equal(limitTyped("1900-01-01", "date", false), 1);
	assert.equal(limitShown("46387.5", "date", false), "2026-12-31 12:00");
	assert.equal(limitShown("0.5625", "time", false), "13:30");
	assert.equal(limitShown(String(34215 / 86400), "time", false), "09:30:15");
	assert.equal(limitShown("0.123456789", "time", false), null);
	assert.equal(limitShown("6.9444444444444447E-4", "time", false), "00:01");
	assert.equal(limitShown("1.5", "time", false), null);
	assert.equal(limitTyped("2026-02-30", "date", false), null);
	assert.equal(limitTyped("13:30", "date", false), null);
	assert.equal(limitTyped("2026-12-31", "date", true), 46387 - 1462);
});

test("rules and checks keep reading the same cells when their own top left moves", async () => {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const name = "xl/worksheets/sheet1.xml", xm = "http://schemas.microsoft.com/office/excel/2006/main", x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
	const xml = (await zip.file(name)!.async("string")).replace("</sheetData>", `</sheetData><conditionalFormatting sqref="H1:H5"><cfRule type="expression" priority="50"><formula>$A1="x"</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="custom" sqref="J1:J5"><formula1>K1&gt;0</formula1></dataValidation></dataValidations>`)
		.replace("</worksheet>", `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${x14}"><x14:dataValidations xmlns:xm="${xm}" count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>Other!A1:C1</xm:f></x14:formula1><xm:sqref>L1:L5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>`);
	zip.file(name, xml);
	const book = await zip.generateAsync({ type: "uint8array" });
	const cut = await part(await clearConditions(book, "Budget", [rect(1, 8, 2, 8)], parseXml, serialize), name);
	assert.match(cut, /sqref="H3:H5"><cfRule[^>]*><formula>\$A3="x"/);
	const off = await part(await setValidation(book, "Budget", [rect(1, 10, 1, 12)], null, parseXml, serialize), name);
	assert.match(off, /sqref="J2:J5"[^>]*><formula1>K2&gt;0/);
	assert.match(off, /<xm:f>Other!A2:C2<\/xm:f><\/x14:formula1><xm:sqref>L2:L5</);
	const moved = await part(await changeCondition(book, "Budget", 50, { ranges: [rect(4, 8, 6, 8)] }, parseXml, serialize), name);
	assert.match(moved, /sqref="H4:H6"><cfRule[^>]*><formula>\$A4="x"/);
});

test("editing a data bar keeps the settings the window doesn't show", async () => {
	const zip = await JSZip.loadAsync(fixture("openpyxl-budget.xlsx"));
	const name = "xl/worksheets/sheet1.xml";
	zip.file(name, (await zip.file(name)!.async("string")).replace("</sheetData>", '</sheetData><conditionalFormatting sqref="B2:B4"><cfRule type="dataBar" priority="50"><dataBar showValue="0" minLength="5" maxLength="80"><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>'));
	const out = await part(await changeCondition(await zip.generateAsync({ type: "uint8array" }), "Budget", 50, { spec: { kind: "dataBar", color: "#ff0000" } } as never, parseXml, serialize), name);
	assert.match(out, /<dataBar showValue="0" minLength="5" maxLength="80">/);
	assert.match(out, /<color rgb="FFFF0000"\/>/);
});

test("a scale's stops: 50% is 50 percent, a number is a number, and a fixed cell can give one, as in Excel", () => {
	const number = (t: string) => (/^-?[\d.]+%$/.test(t) ? Number(t.slice(0, -1)) / 100 : /^-?[\d.]+$/.test(t) ? Number(t) : null);
	const stop = (type: string, val: string) => { const got = savedStops([{ type, val }], (f) => f, number); return typeof got === "string" ? got : got[0]!.val; };
	assert.deepEqual([stop("percent", "50%"), stop("percentile", "33.3 %"), stop("percent", "50"), stop("num", "50%"), stop("num", "$A$1"), stop("num", "=S!$A$1"), stop("formula", "=$A$1+1")], ["50", "33.3", "50", "0.5", "$A$1", "S!$A$1", "$A$1+1"]);
	assert.match(stop("percent", "150%")!, /from 0 to 100/);
	assert.match(stop("num", "high")!, /isn't a number/);
});

test("a data bar or colour scale with an end on another sheet goes in Excel 2010's part, and is worked out", async () => {
	for (const spec of [{ kind: "dataBar", color: "#638ec6", stops: [{ type: "num", val: "'Net Worth'!$B$2" }, { type: "max" }] }, { kind: "colorScale", colors: ["#ff0000", "#00ff00"], stops: [{ type: "num", val: "'Net Worth'!$B$2" }, { type: "max" }] }] as const) {
		const b = await addCondition(fixture("cond.xlsx"), "Budget", [rect(1, 1, 10, 1)], spec as never, {}, parseXml, serialize);
		const sheet = (await readWorkbook(b, parseXml)).sheets.find((s) => s.name === "Budget")!;
		const jobs = formulaJobs(sheet).filter((j) => /stop0$/.test(j.key) && j.formula.includes("Net Worth"));
		assert.equal(jobs.length, 1, spec.kind);
		const xml = await (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string");
		assert.match(xml, /<x14:cfvo type="num"><xm:f>'Net Worth'!\$B\$2<\/xm:f>/);
		if (spec.kind === "dataBar") assert.match(xml, /<x14:fillColor rgb="FF638EC6"/);
	}
});

test("a rule can be added to a workbook that has no styles yet", async () => {
	const book = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 5 } }) });
	const out = await addCondition(book, "S", [{ r1: 1, c1: 1, r2: 2, c2: 1 }], { kind: "average", below: false, stdDev: 1 }, { fill: "#ff0000" }, parseXml, serialize);
	const zip = await JSZip.loadAsync(out);
	assert.match(await zip.file("xl/styles.xml")!.async("string"), /<dxfs count="1"><dxf>/);
	assert.match(await zip.file("xl/_rels/workbook.xml.rels")!.async("string"), /Target="styles.xml"/);
	assert.match(await zip.file("[Content_Types].xml")!.async("string"), /styles\+xml/);
	assert.deepEqual((await readWorkbook(out, parseXml)).sheets[0]!.conditions![0]!.rules.map((r) => [r.type, r.stdDev, r.dxf]), [["aboveAverage", 1, 0]]);
});

const changed = async (bytes: Uint8Array, name: string, fn: (xml: string) => string) => {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(name)!.async("string"), out = fn(xml);
	assert.notEqual(out, xml);
	zip.file(name, out);
	return zip.generateAsync({ type: "uint8array" });
};

test("converting a table takes its slicers along, in a Strict workbook too, and shows the rows its filter hid", async () => {
	for (const book of [await tableSlicerBook(), await strictly(await tableSlicerBook())]) {
		const out = await convertTable(book, "T", parseXml, serialize);
		assert.ok(!Object.keys((await JSZip.loadAsync(out)).files).some((n) => /(slicer|table).*\.xml/i.test(n)));
		assert.doesNotMatch(await part(out, "xl/workbook.xml"), /slicer/i);
		assert.doesNotMatch(await part(out, "xl/worksheets/sheet1.xml"), /hidden=/);
		assert.equal(/purl\.oclc/.test(await part(out, "xl/workbook.xml")), /purl\.oclc/.test(await part(book, "xl/workbook.xml")));
	}
	// A row the filter shows was hidden by hand.
	const byHand = await changed(await tableSlicerBook(), "xl/worksheets/sheet1.xml", (x) => x.replace('<row r="4"', '<row r="4" hidden="1"'));
	assert.deepEqual((await part(await convertTable(byHand, "T", parseXml, serialize), "xl/worksheets/sheet1.xml")).match(/<row [^>]*hidden[^>]*>/g), ['<row r="4" hidden="1">']);
});

test("a table isn't converted while a slicer that can't be removed filters it", async () => {
	// No sheet draws this one.
	const undrawn = await changed(await tableSlicerBook(), "xl/drawings/drawing1.xml", (x) => x.replace(/<xdr:twoCellAnchor>.*<\/xdr:twoCellAnchor>/s, ""));
	for (const book of [undrawn, await strictly(undrawn)]) await assert.rejects(convertTable(book, "T", parseXml, serialize), (e: Error) => e instanceof RuleError && /can't remove a slicer that filters T/.test(e.message));
	// One on another sheet, S (2), whose protection covers its objects.
	const { bytes } = await duplicateSheet(await tableSlicerBook(), "S", parseXml, serialize);
	const moved = await changed(bytes, "xl/slicerCaches/slicerCache2.xml", (x) => x.replace('tableId="8"', 'tableId="7"'));
	const guard = (objects: string) => changed(moved, "xl/worksheets/sheet2.xml", (x) => x.replace("</sheetData>", `</sheetData><sheetProtection sheet="1"${objects}/>`));
	await assert.rejects(convertTable(await guard(' objects="1"'), "T", parseXml, serialize), (e: Error) => e instanceof RuleError && /is on S \(2\), which is protected/.test(e.message));
	const out = await JSZip.loadAsync(await convertTable(await guard(""), "T", parseXml, serialize));
	assert.ok(!Object.keys(out.files).some((n) => /slicer.*\.xml/i.test(n)));
});

test("a check whose error alert is off is saved so", async () => {
	const wb = await setValidation(fixture("openpyxl-budget.xlsx"), "Budget", [rect(2, 6, 2, 6)], { type: "whole", operator: "between", formula1: "1", formula2: "10", allowBlank: true, arrow: true, errorStyle: "none" }, parseXml, serialize);
	const xml = /<dataValidation [^>]*sqref="F2"[^>]*>/.exec(await part(wb, "xl/worksheets/sheet1.xml"))?.[0] ?? "";
	assert.match(xml, /showErrorMessage="0"/);
	assert.doesNotMatch(xml, /errorStyle/);
	assert.equal(validationAt(findSheet(await readWorkbook(wb, parseXml), "Budget")!, "F2")?.errorStyle, "none");
});
