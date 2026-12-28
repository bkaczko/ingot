import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { moveFormula, shiftFormula, shiftRefBody, shiftSqref, shiftedFrom, upperRefs, withoutHidden } from "../src/refs";
import { parseTsv, toTsv } from "../src/clipboard";
import { dropColumnRefs, reanchor, shiftStructure, StructureError } from "../src/structure";
import { readWorkbook } from "../src/xlsx";
import { NS, TABLE_PART, linkedBook, linkedRefs, rowsXml, salesTable, smallBook } from "./small-book";
import { strictly, tableSlicerBook } from "./slicer-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (data: Uint8Array, name: string) => (await (await JSZip.loadAsync(data)).file(name)?.async("string")) ?? "";

test("a pasted formula's relative references move with it; absolute ones stay", () => {
	assert.equal(moveFormula("SUM(B4:D4)*$A$1+B$2+$C3", 2, 1), "SUM(C6:E6)*$A$1+C$2+$C5");
	assert.equal(moveFormula("'Net Worth'!B7+\"B7\"", 1, 0), "'Net Worth'!B8+\"B7\"");
	assert.equal(moveFormula("A1", -1, 0), "#REF!");
	assert.equal(moveFormula("SUM(A:A)+SUM(3:3)", 2, 2), "SUM(C:C)+SUM(5:5)");
});

test("inserting rows moves references below the insert and grows ranges across it", () => {
	const s = { sheet: "Data", axis: "row" as const, at: 5, count: 2 };
	assert.equal(shiftFormula("A4+A5+SUM(A2:A10)+SUM(A5:A6)+A:A", "Data", s), "A4+A7+SUM(A2:A12)+SUM(A7:A8)+A:A");
	assert.equal(shiftFormula("Data!B5+Other!B5", "Other", s), "Data!B7+Other!B5");
	assert.equal(shiftFormula("'data'!$B$5", "Other", s), "'data'!$B$7");
});

test("deleting rows shrinks ranges, and references to deleted cells become #REF!", () => {
	const s = { sheet: "S", axis: "row" as const, at: 3, count: -2 }; // rows 3 and 4
	assert.equal(shiftFormula("A2+A3+A5+SUM(A1:A10)+SUM(A3:A4)+SUM(A4:A6)", "S", s), "A2+#REF!+A3+SUM(A1:A8)+SUM(#REF!)+SUM(A3:A4)");
	assert.equal(shiftRefBody("2:5", "row", 3, -2), "2:3");
	assert.equal(shiftSqref("A1:B2 A3:A4 C6", { axis: "row", at: 3, count: -2 }), "A1:B2 C4");
});

test("columns shift like rows", () => {
	const s = { sheet: "S", axis: "col" as const, at: 2, count: 1 };
	assert.equal(shiftFormula("A1+B1+SUM(A1:C1)+B:B+3:3", "S", s), "A1+C1+SUM(A1:D1)+C:C+3:3");
});

test("tab-separated text survives a round trip, quotes and line breaks included", () => {
	const rows = [["a", "b\tc"], ["line\nbreak", "say \"hi\""], ["", "x"]];
	assert.deepEqual(parseTsv(toTsv(rows)), rows);
	assert.deepEqual(parseTsv("1\t2\r\n3\t4\r\n"), [["1", "2"], ["3", "4"]]);
});

const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;

/** Two sheets: Data (values, a merge, a validation, a conditional format, a frozen header) and Report (formulas into Data). */
async function book(): Promise<Uint8Array> {
	const zip = new JSZip();
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${NS}><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="Rate">Data!$B$6</definedName></definedNames></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>`);
	const rows = [1, 2, 3, 4, 5, 6].map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${r * 10}</v></c><c r="C${r}"><f>A${r}*B${r}</f><v>${r * r * 10}</v></c></row>`).join("");
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet ${NS}><dimension ref="A1:C7"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols><col min="2" max="3" width="14" customWidth="1"/></cols><sheetData>${rows}<row r="7"><c r="C7"><f>SUM(C1:C6)</f><v>910</v></c></row></sheetData><mergeCells count="2"><mergeCell ref="D2:E3"/><mergeCell ref="D5:D6"/></mergeCells><conditionalFormatting sqref="C1:C6"><cfRule type="expression" priority="1"><formula>C1&gt;$B$6</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="A1:A6"><formula1>0</formula1></dataValidation></dataValidations></worksheet>`);
	zip.file("xl/worksheets/sheet2.xml", `<?xml version="1.0"?><worksheet ${NS}><sheetData><row r="1"><c r="A1"><f>Data!C7</f><v>910</v></c><c r="B1"><f>SUM(Data!B2:B5)</f><v>140</v></c><c r="C1"><f>Data!A4*Rate</f><v>240</v></c></row></sheetData></worksheet>`);
	return zip.generateAsync({ type: "uint8array" });
}

const xml = async (data: Uint8Array, part: string) => (await JSZip.loadAsync(data)).file(part)!.async("string");

test("dropdowns listing another sheet's cells move with the cells, and go when their cells are deleted", async () => {
	const zip = await JSZip.loadAsync(await book());
	const main = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	zip.file("xl/worksheets/sheet1.xml", main.replace("</worksheet>", `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list"><x14:formula1><xm:f>Report!$A$5:$A$9</xm:f></x14:formula1><xm:sqref>E2:E6</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst></worksheet>`));
	const data = await zip.generateAsync({ type: "uint8array" });
	const moved = await xml(await shiftStructure(data, { sheet: "Data", axis: "col", at: 1, count: 1 }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(moved, /<xm:f>Report!\$A\$5:\$A\$9<\/xm:f>/);
	assert.match(moved, /<xm:sqref>F2:F6<\/xm:sqref>/);
	const listMoved = await xml(await shiftStructure(data, { sheet: "Report", axis: "row", at: 2, count: 1 }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(listMoved, /<x14:formula1><xm:f>Report!\$A\$6:\$A\$10<\/xm:f><\/x14:formula1>/);
	const deleted = await xml(await shiftStructure(data, { sheet: "Data", axis: "col", at: 5, count: -1 }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.doesNotMatch(deleted, /extLst|x14/);
});

test("the recalculation setting goes after links to other workbooks", async () => {
	const zip = await JSZip.loadAsync(await book());
	const wb = await zip.file("xl/workbook.xml")!.async("string");
	zip.file("xl/workbook.xml", wb.replace(/<definedNames>.*<\/definedNames>/, "<externalReferences><externalReference r:id=\"rId9\"/></externalReferences>"));
	const out = await xml(await shiftStructure(await zip.generateAsync({ type: "uint8array" }), { sheet: "Data", axis: "row", at: 2, count: 1 }, parseXml, serialize), "xl/workbook.xml");
	assert.match(out, /<\/externalReferences><calcPr/);
});

test("inserting rows moves cells, formulas on every sheet, names, merges, formats and the frozen header", async () => {
	const after = await shiftStructure(await book(), { sheet: "Data", axis: "row", at: 4, count: 2 }, parseXml, serialize);
	const wb = await readWorkbook(after, parseXml);
	const data = wb.sheets[0]!, report = wb.sheets[1]!;
	assert.equal(data.cells.get("A3")?.value, 3);
	assert.equal(data.cells.get("A4"), undefined);
	assert.equal(data.cells.get("A6")?.value, 4);
	assert.equal(data.cells.get("C6")?.formula, "A6*B6");
	assert.equal(data.cells.get("C9")?.formula, "SUM(C1:C8)");
	assert.equal(report.cells.get("A1")?.formula, "Data!C9");
	assert.equal(report.cells.get("B1")?.formula, "SUM(Data!B2:B7)");
	assert.equal(report.cells.get("C1")?.formula, "Data!A6*Rate");
	assert.equal(wb.names[0]?.formula, "Data!$B$8");
	const sheet = await xml(after, "xl/worksheets/sheet1.xml");
	assert.match(sheet, /<dimension ref="A1:C9"\/>/);
	assert.match(sheet, /<mergeCell ref="D2:E3"\/>/);
	assert.match(sheet, /<mergeCell ref="D7:D8"\/>/);
	assert.match(sheet, /sqref="C1:C8"/);
	assert.match(sheet, /<formula>C1&gt;\$B\$8<\/formula>/);
	assert.match(sheet, /sqref="A1:A8"/);
	assert.match(sheet, /ySplit="1"/);
	assert.match(await xml(after, "xl/workbook.xml"), /fullCalcOnLoad="1"/);
});

test("deleting rows closes the gap; references into it become #REF!, merges inside it go", async () => {
	const after = await shiftStructure(await book(), { sheet: "Data", axis: "row", at: 4, count: -2 }, parseXml, serialize);
	const wb = await readWorkbook(after, parseXml);
	const data = wb.sheets[0]!, report = wb.sheets[1]!;
	assert.equal(data.cells.get("A4")?.value, 6);
	assert.equal(data.cells.get("C5")?.formula, "SUM(C1:C4)");
	assert.equal(report.cells.get("B1")?.formula, "SUM(Data!B2:B3)");
	assert.equal(report.cells.get("C1")?.formula, "Data!#REF!*Rate");
	assert.equal(wb.names[0]?.formula, "Data!$B$4");
	const sheet = await xml(after, "xl/worksheets/sheet1.xml");
	assert.match(sheet, /<mergeCells count="1"><mergeCell ref="D2:E3"\/><\/mergeCells>/);
});

test("inserting a column moves widths and formulas", async () => {
	const after = await shiftStructure(await book(), { sheet: "Data", axis: "col", at: 2, count: 1 }, parseXml, serialize);
	const wb = await readWorkbook(after, parseXml);
	assert.equal(wb.sheets[0]!.cells.get("D3")?.formula, "A3*C3");
	assert.equal(wb.sheets[1]!.cells.get("B1")?.formula, "SUM(Data!C2:C5)");
	assert.match(await xml(after, "xl/worksheets/sheet1.xml"), /<col min="3" max="4"/);
});

test("refuses to split an array formula", async () => {
	const zip = await JSZip.loadAsync(await book());
	const s = (await zip.file("xl/worksheets/sheet2.xml")!.async("string")).replace('<c r="C1">', '<c r="D1"><f t="array" ref="D1:D3">Data!A1:A3</f><v>1</v></c><c r="C1">');
	zip.file("xl/worksheets/sheet2.xml", s);
	const data = await zip.generateAsync({ type: "uint8array" });
	await assert.rejects(shiftStructure(data, { sheet: "Report", axis: "row", at: 2, count: 1 }, parseXml, serialize), StructureError);
});

test("a dynamic array's spill grows and shrinks with rows and columns, and goes with its formula", async () => {
	const zip = await JSZip.loadAsync(await book());
	const spill = '<c r="D1" cm="1"><f t="array" ref="D1:D3">SEQUENCE(3)</f><v>1</v></c>';
	const s = (await zip.file("xl/worksheets/sheet2.xml")!.async("string")).replace('<c r="C1">', `${spill}<c r="C1">`).replace("</sheetData>", '<row r="2"><c r="D2" s="1"><v>2</v></c></row><row r="3"><c r="D3"><v>3</v></c></row></sheetData>');
	assert.match(s, /<row r="2"><c r="D2"/, "the fixture has no row 2 or 3 of its own");
	zip.file("xl/worksheets/sheet2.xml", s);
	const data = await zip.generateAsync({ type: "uint8array" });
	const report = async (out: Uint8Array) => xml(out, "xl/worksheets/sheet2.xml");
	assert.match(await report(await shiftStructure(data, { sheet: "Report", axis: "row", at: 2, count: 1 }, parseXml, serialize)), /<f t="array" ref="D1:D4">SEQUENCE\(3\)<\/f>/);
	assert.match(await report(await shiftStructure(data, { sheet: "Report", axis: "row", at: 2, count: -1 }, parseXml, serialize)), /<f t="array" ref="D1:D2">/);
	assert.match(await report(await shiftStructure(data, { sheet: "Report", axis: "col", at: 4, count: 1 }, parseXml, serialize)), /<c r="E1" cm="1"><f t="array" ref="E1:E3">/);
	// The formula's row deleted: what it filled is emptied, keeping its formatting.
	const gone = await report(await shiftStructure(data, { sheet: "Report", axis: "row", at: 1, count: -1 }, parseXml, serialize));
	assert.doesNotMatch(gone, /SEQUENCE|<v>2<\/v>|<v>3<\/v>/);
	assert.match(gone, /<c r="D1" s="1"\/>/);
});

test("refuses to separate a data table from its inputs and formulas", async () => {
	const zip = await JSZip.loadAsync(await book());
	// A one-row data table in E5:I5; its formula sits in D5, just left of the block.
	const s = (await zip.file("xl/worksheets/sheet2.xml")!.async("string")).replace("</sheetData>", '<row r="5"><c r="D5"><f>Data!C7</f><v>910</v></c><c r="E5"><f t="dataTable" ref="E5:I5" dt2D="0" dtr="1" r1="B2"/><v>1</v></c></row></sheetData>');
	zip.file("xl/worksheets/sheet2.xml", s);
	const data = await zip.generateAsync({ type: "uint8array" });
	await assert.rejects(shiftStructure(data, { sheet: "Report", axis: "col", at: 5, count: 1 }, parseXml, serialize), StructureError);
	await shiftStructure(data, { sheet: "Report", axis: "col", at: 4, count: 1 }, parseXml, serialize); // before it all: fine
});

test("an insert drops empty formatted rows and cells off the sheet's end, but refuses to push data off it", async () => {
	const edge = async (last: string) => {
		const zip = await JSZip.loadAsync(await book());
		const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		zip.file("xl/worksheets/sheet1.xml", sheet.replace("</sheetData>", `<row r="1048575" ht="12.8"/><row r="1048576" ht="12.8">${last}</row></sheetData>`));
		return zip.generateAsync({ type: "uint8array" });
	};
	const out = await shiftStructure(await edge('<c r="B1048576" s="0"/>'), { sheet: "Data", axis: "row", at: 2, count: 1 }, parseXml, serialize);
	const rows = [...(await xml(out, "xl/worksheets/sheet1.xml")).matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1]));
	assert.equal(Math.max(...rows), 1048576, "the old last row went; the one before it moved down to the end");
	assert.doesNotMatch(await xml(out, "xl/worksheets/sheet1.xml"), /B1048577/);
	await assert.rejects(shiftStructure(await edge('<c r="B1048576"><v>1</v></c>'), { sheet: "Data", axis: "row", at: 2, count: 1 }, parseXml, serialize), /no room/);
});

test("a pivot table moves with its sheet's cells; only changes that cut through it, or its filters above, are refused", async () => {
	const zip = await JSZip.loadAsync(await book());
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("xl/worksheets/_rels/sheet2.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>`);
	// The pivot fills D6:F10, with one filter in D4:E4 and a blank row 5.
	zip.file("xl/pivotTables/pivotTable1.xml", `<?xml version="1.0"?><pivotTableDefinition ${NS} name="Sales pivot"><location ref="D6:F10" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" rowPageCount="1" colPageCount="1"/></pivotTableDefinition>`);
	const data = await zip.generateAsync({ type: "uint8array" });
	const run = (axis: "row" | "col", at: number, count: number) => shiftStructure(data, { sheet: "Report", axis, at, count }, parseXml, serialize);
	const loc = async (d: Uint8Array) => /<location ref="([^"]+)"/.exec(await xml(d, "xl/pivotTables/pivotTable1.xml"))![1];
	assert.equal(await loc(await run("row", 2, 2)), "D8:F12", "rows inserted above move it down");
	assert.equal(await loc(await run("row", 1, -2)), "D4:F8", "rows deleted above move it up");
	assert.equal(await loc(await run("row", 11, 3)), "D6:F10", "rows below leave it");
	assert.equal(await loc(await run("col", 2, -1)), "C6:E10", "a column deleted to its left moves it left");
	assert.equal(await loc(await run("col", 7, 1)), "D6:F10");
	assert.equal(await loc(await run("row", 4, 1)), "D7:F11", "inserting right above its filters is fine");
	for (const [axis, at, count] of [["row", 5, 1], ["row", 7, 1], ["row", 10, -1], ["row", 3, -2], ["col", 5, 1], ["col", 6, -1], ["col", 3, -2]] as const) {
		await assert.rejects(run(axis, at, count), (e: Error) => e instanceof StructureError && /pivot table Sales pivot/.test(e.message), `${axis} ${at} ${count}`);
	}
});

test("a pivot table's source grows or shrinks with columns inside it and moves past an insert; its fields wait for a refresh", async () => {
	const zip = await JSZip.loadAsync(await book());
	zip.file("xl/pivotCache/pivotCacheDefinition1.xml", `<?xml version="1.0"?><pivotCacheDefinition ${NS}><cacheSource type="worksheet"><worksheetSource ref="A1:C6" sheet="Data"/></cacheSource><cacheFields count="3"><cacheField name="a"/><cacheField name="b"/><cacheField name="c"/></cacheFields></pivotCacheDefinition>`);
	const data = await zip.generateAsync({ type: "uint8array" });
	const wider = await xml(await shiftStructure(data, { sheet: "Data", axis: "col", at: 2, count: 1 }, parseXml, serialize), "xl/pivotCache/pivotCacheDefinition1.xml");
	assert.match(wider, /ref="A1:D6"/);
	assert.match(wider, /<cacheFields count="3">/, "as in Excel, the fields change when the pivot table is refreshed");
	assert.match(await xml(await shiftStructure(data, { sheet: "Data", axis: "col", at: 3, count: -1 }, parseXml, serialize), "xl/pivotCache/pivotCacheDefinition1.xml"), /ref="A1:B6"/);
	await assert.rejects(shiftStructure(data, { sheet: "Data", axis: "col", at: 1, count: -3 }, parseXml, serialize), /pivot table reads/);
	const rows = await shiftStructure(data, { sheet: "Data", axis: "row", at: 3, count: 2 }, parseXml, serialize);
	assert.match(await xml(rows, "xl/pivotCache/pivotCacheDefinition1.xml"), /ref="A1:C8"/);
	const moved = await shiftStructure(data, { sheet: "Data", axis: "col", at: 1, count: 1 }, parseXml, serialize);
	assert.match(await xml(moved, "xl/pivotCache/pivotCacheDefinition1.xml"), /ref="B1:D6"/);
});

test("a column inserted inside a table becomes a new table column; deleting one turns formulas that read it into #REF!", async () => {
	const book = readFileSync("tests/fixtures/references.xlsx");
	const xml = async (d: Uint8Array, part: string) => (await JSZip.loadAsync(d)).file(part)!.async("string");
	const run = (data: Uint8Array | Buffer, axis: "row" | "col", at: number, count: number) => shiftStructure(data, { sheet: "Sales", axis, at, count }, parseXml, serialize);

	// Insert two columns between Qty (B) and Price (C): the table grows to F, with Column1 and Column2 headed in C1 and D1.
	const grown = await run(book, "col", 3, 2);
	const table = await xml(grown, "xl/tables/table1.xml");
	assert.match(table, /ref="A1:F4"/);
	assert.match(table, /<autoFilter ref="A1:F4"/);
	assert.deepEqual([...table.matchAll(/<tableColumn id="(\d+)" name="([^"]+)"/g)].map((m) => `${m[1]}:${m[2]}`), ["1:Item", "2:Qty", "5:Column1", "6:Column2", "3:Price", "4:Total"]);
	assert.match(table, /<tableColumns count="6">/);
	const wb = await readWorkbook(grown, parseXml);
	const sales = wb.sheets.find((x) => x.name === "Sales")!;
	assert.deepEqual(["A1", "B1", "C1", "D1", "E1", "F1"].map((r) => sales.cells.get(r)?.value), ["Item", "Qty", "Column1", "Column2", "Price", "Total"]);
	// A name already taken is skipped.
	const again = await xml(await run(grown, "col", 4, 1), "xl/tables/table1.xml");
	assert.deepEqual([...again.matchAll(/name="(Column\d+)"/g)].map((m) => m[1]), ["Column1", "Column3", "Column2"]);

	// Columns at the table's edges only move it, and an unused column can be deleted again.
	assert.match(await xml(await run(book, "col", 1, 1), "xl/tables/table1.xml"), /ref="B1:E4"/);
	assert.match(await xml(await run(book, "col", 5, 1), "xl/tables/table1.xml"), /ref="A1:D4"/);
	const shrunk = await xml(await run(grown, "col", 3, -2), "xl/tables/table1.xml");
	assert.match(shrunk, /ref="A1:D4"/);
	assert.deepEqual([...shrunk.matchAll(/name="([^"]+)"/g)].map((m) => m[1]).slice(-4), ["Item", "Qty", "Price", "Total"]);

	// Qty and Price are read by name in D2:D4, Total by G1: those references become #REF!, the others stay.
	const noQty = await run(book, "col", 2, -1);
	const cells = (await readWorkbook(noQty, parseXml)).sheets.find((x) => x.name === "Sales")!.cells;
	assert.equal(cells.get("C2")?.formula, "#REF!*Sales[[#This Row],[Price]]");
	assert.equal(cells.get("F1")?.formula, "SUM(Sales[Total])");
	assert.match(await xml(noQty, "xl/worksheets/sheet1.xml"), /<c r="C2"[^>]*t="e"[^>]*><f>#REF!\*Sales\[\[#This Row\],\[Price\]\]<\/f><v>#REF!<\/v>/);
	assert.equal((await readWorkbook(await run(book, "col", 4, -1), parseXml)).sheets.find((x) => x.name === "Sales")!.cells.get("F1")?.formula, "SUM(#REF!)");
	await assert.rejects(run(book, "col", 1, -4), (e: Error) => e instanceof StructureError && /every column of table Sales/.test(e.message));
});

test("a deleted table column takes its filter along, and later filters renumber", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/references.xlsx"));
	const t = await zip.file("xl/tables/table1.xml")!.async("string");
	zip.file("xl/tables/table1.xml", t.replace('<autoFilter ref="A1:D4" />', '<autoFilter ref="A1:D4"><filterColumn colId="0"><filters><filter val="Pens"/></filters></filterColumn><filterColumn colId="3"><filters><filter val="15"/></filters></filterColumn></autoFilter>'));
	// Without the formulas that read the columns by name, any of them can go.
	const s = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	zip.file("xl/worksheets/sheet1.xml", s.replace(/<f>[^<]*<\/f>/g, ""));
	const data = await zip.generateAsync({ type: "uint8array" });
	const out = await shiftStructure(data, { sheet: "Sales", axis: "col", at: 1, count: -1 }, parseXml, serialize);
	const table = await (await JSZip.loadAsync(out)).file("xl/tables/table1.xml")!.async("string");
	assert.deepEqual([...table.matchAll(/colId="(\d+)"/g)].map((m) => m[1]), ["2"]);
	assert.match(table, /ref="A1:C4"/);
	const ins = await shiftStructure(data, { sheet: "Sales", axis: "col", at: 2, count: 1 }, parseXml, serialize);
	const t2 = await (await JSZip.loadAsync(ins)).file("xl/tables/table1.xml")!.async("string");
	assert.deepEqual([...t2.matchAll(/colId="(\d+)"/g)].map((m) => m[1]), ["0", "4"]);
});

test("structured references to a deleted table column become #REF!; spans ending at one are refused", () => {
	const gone = [{ name: "Sales", tables: ["sales", "salestable"], cols: ["qty", "unit [price]", "gender ", "# athletes"] }, { name: "Liste", tables: ["список"], cols: ["виконано"] }];
	const cases: [string, string][] = [
		["SUM(Sales[Qty])", "SUM(#REF!)"],
		["sales[qty]+Sales[Price]", "#REF!+Sales[Price]"],
		["Sales[[#This Row],[Qty]]*2", "#REF!*2"],
		["Sales[@Qty]+Sales[@[Unit '[Price']]]", "#REF!+#REF!"],
		["Sales[[#Headers],[Qty]]", "#REF!"],
		["SUM(Sales[[Item]:[Total]])", "SUM(Sales[[Item]:[Total]])"],
		["Orders[Qty]+Sales[#All]+Sales", "Orders[Qty]+Sales[#All]+Sales"],
		['"Sales[Qty]"&\'My Sales\'!A1', '"Sales[Qty]"&\'My Sales\'!A1'],
		["Other[it''s]+Sales[Qty]", "Other[it''s]+#REF!"],
		["TRIM(Sales[[#This Row],[gender ]])&Sales[[#This Row],[gender]]", "TRIM(#REF!)&Sales[[#This Row],[gender]]"],
		["Sales[[#This Row],['# athletes]]", "#REF!"],
		["список[[#Headers],[виконано]]", "#REF!"],
	];
	for (const [from, to] of cases) assert.equal(dropColumnRefs(from, gone), to, from);
	assert.throws(() => dropColumnRefs("SUM(Sales[[Qty]:[Total]])", gone), StructureError);
	assert.throws(() => dropColumnRefs("SUM(Sales[[#Data],[Item]:[Qty]])", gone), StructureError);
});

test("a table's column formula moves with the cells, and loses a deleted column's name", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/references.xlsx"));
	const t = await zip.file("xl/tables/table1.xml")!.async("string");
	zip.file("xl/tables/table1.xml", t.replace(/<tableColumn id="4" name="Total"\s*\/>/, '<tableColumn id="4" name="Total"><calculatedColumnFormula>Sales[[#This Row],[Qty]]*C2+$F$1</calculatedColumnFormula></tableColumn>'));
	const data = await zip.generateAsync({ type: "uint8array" });
	const formula = async (at: number, count: number) => {
		const out = await shiftStructure(data, { sheet: "Sales", axis: "col", at, count }, parseXml, serialize);
		return /<calculatedColumnFormula>([^<]*)</.exec(await (await JSZip.loadAsync(out)).file("xl/tables/table1.xml")!.async("string"))?.[1];
	};
	assert.equal(await formula(1, 1), "Sales[[#This Row],[Qty]]*D2+$G$1");
	assert.equal(await formula(2, -1), "#REF!*B2+$E$1");
});

test("a name without a sheet moves with its workbook's only sheet, and stays put when there are several", async () => {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const one = async (sheets: string[]) => {
		const zip = new JSZip();
		zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`);
		zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
		zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${NS}><sheets>${sheets.map((n, i) => `<sheet name="${n}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets><definedNames><definedName name="X">SUM(OFFSET($B$1,3,0,COUNTA($A:$A)))</definedName></definedNames></workbook>`);
		zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${rel}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}</Relationships>`);
		sheets.forEach((_, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row></sheetData></worksheet>`));
		return zip.generateAsync({ type: "uint8array" });
	};
	const name = async (data: Uint8Array) => /<definedName name="X">([^<]*)/.exec(await xml(data, "xl/workbook.xml"))![1];
	assert.equal(await name(await shiftStructure(await one(["S"]), { sheet: "S", axis: "col", at: 2, count: 1 }, parseXml, serialize)), "SUM(OFFSET($C$1,3,0,COUNTA($A:$A)))");
	assert.equal(await name(await shiftStructure(await one(["S"]), { sheet: "S", axis: "col", at: 2, count: -1 }, parseXml, serialize)), "SUM(OFFSET(#REF!,3,0,COUNTA($A:$A)))");
	assert.equal(await name(await shiftStructure(await one(["S", "T"]), { sheet: "S", axis: "col", at: 2, count: 1 }, parseXml, serialize)), "SUM(OFFSET($B$1,3,0,COUNTA($A:$A)))");
});

test("a table's column names and sheet names in any alphabet aren't taken for cells", () => {
	const row = { sheet: "Data", axis: "row" as const, at: 1, count: 1 };
	for (const f of ["SUM(Sales[Q1])", "Sales[[#This Row],[Q1]]", "SUM(Sales[[Q1]:[Q4]])", "[@Q1]", "Sales[FY24'] A1]", "Sales[ Q1 ]"]) {
		assert.equal(shiftFormula(f, "Data", row), f);
		assert.equal(shiftFormula(f, "Data", { ...row, count: -1 }), f);
		assert.equal(moveFormula(f, 3, 2), f);
	}
	assert.equal(shiftFormula("SUM(Sales[Q1])+A5+Sales[Q2]*B6", "Data", row), "SUM(Sales[Q1])+A6+Sales[Q2]*B7");
	assert.equal(moveFormula("Sales[[#This Row],[Q1]]*A1", 1, 1), "Sales[[#This Row],[Q1]]*B2");
	for (const name of ["数据", "Лист1", "Données", "Übersicht", "データ_2"]) {
		assert.equal(shiftFormula(`${name}!A5+A5`, "Data", row), `${name}!A5+A6`);
		assert.equal(shiftFormula(`${name}!A5+A5`, "Data", { ...row, sheet: name }), `${name}!A6+A5`);
	}
	assert.equal(shiftFormula("数A5+A5", "Data", row), "数A5+A6", "a name that ends like a cell");
	assert.equal(shiftFormula("[1]Data!A5+[Book.xlsx]Data!A5+'[1]Data'!A5", "Data", row), "[1]Data!A5+[Book.xlsx]Data!A5+'[1]Data'!A5");
	assert.equal(moveFormula("SUM(A:A)+'My Q1 Data'!B2", 1, 1), "SUM(B:B)+'My Q1 Data'!C3");
});

test("references typed in lowercase move too, and names past the last cell don't", () => {
	const row = { sheet: "Data", axis: "row" as const, at: 1, count: 1 };
	assert.equal(shiftFormula("a1*2+sum(b:b)+data!$c3", "Data", row), "A2*2+sum(b:b)+data!$C4");
	assert.equal(moveFormula("sum(a1:a3)", 1, 1), "sum(B2:B4)");
	assert.equal(upperRefs("sum(a1:a3)+sales[q1]&\"a1\"+rate+log10(a2)+data!b2"), "sum(A1:A3)+sales[q1]&\"a1\"+rate+log10(A2)+data!B2");
	assert.equal(moveFormula("LET(x0,A1,SUM(x0:A5))", 1, 1), "LET(x0,B2,SUM(x0:B6))");
	for (const f of ["'my q1 data'!Total+1", "'it''s q1'!Total", "LET(x0,5,x0*2)", "tax0", "log10 (100)", "LOG10(100)", "zzz1*2", "Tax20261231+1", "_xlpm.x1+1"]) {
		assert.equal(shiftFormula(f, "Data", row), f);
		assert.equal(moveFormula(f, 1, 1), f);
		assert.equal(upperRefs(f), f);
	}
});

test("inserting rows moves a note's box in a drawing saved with openpyxl's namespace names", async () => {
	const p = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
	const ser = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const out = await shiftStructure(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), { sheet: "Budget", axis: "row", at: 2, count: 2 }, p, ser);
	const vml = await (await JSZip.loadAsync(out)).file("xl/drawings/commentsDrawing1.vml")!.async("string");
	const row = p(vml).getElementsByTagNameNS("urn:schemas-microsoft-com:office:excel", "Row")[0]?.textContent;
	assert.equal(row, "3", "the A2 note's box follows it to A4");
});

test("columns of a table a query fills, a slicer filters or a pivot table reads can change, as in Excel", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/references.xlsx"));
	const xml = async (d: Uint8Array, part: string) => (await JSZip.loadAsync(d)).file(part)!.async("string");
	const table = (await zip.file("xl/tables/table1.xml")!.async("string")).replace('<table id="1"', '<table id="1" tableType="queryTable"');
	zip.file("xl/tables/table1.xml", table);
	zip.file("xl/tables/_rels/table1.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable" Target="../queryTables/queryTable1.xml"/></Relationships>`);
	zip.file("xl/queryTables/queryTable1.xml", `<?xml version="1.0"?><queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Q" connectionId="1"><queryTableRefresh nextId="5"><queryTableFields count="4"><queryTableField id="1" name="Item" tableColumnId="1"/><queryTableField id="2" name="Qty" tableColumnId="2"/><queryTableField id="3" name="Price" tableColumnId="3"/><queryTableField id="4" name="Total" tableColumnId="4"/></queryTableFields></queryTableRefresh></queryTable>`);
	zip.file("xl/slicerCaches/slicerCache1.xml", `<?xml version="1.0"?><slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Item" sourceName="Item"><extLst><x:ext xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}"><x15:tableSlicerCache xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" tableId="1" column="1"/></x:ext></extLst></slicerCacheDefinition>`);
	zip.file("xl/pivotCache/pivotCacheDefinition1.xml", `<?xml version="1.0"?><pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource name="Sales"/></cacheSource></pivotCacheDefinition>`);
	const book = await zip.generateAsync({ type: "uint8array" });
	const run = (data: Uint8Array, at: number, count: number) => shiftStructure(data, { sheet: "Sales", axis: "col", at, count }, parseXml, serialize);

	// A new column is one the query doesn't fill.
	const grown = await run(book, 3, 1);
	const query = await xml(grown, "xl/queryTables/queryTable1.xml");
	assert.match(query, /<queryTableRefresh nextId="6"><queryTableFields count="5">.*<queryTableField id="5" name="Column1" dataBound="0" tableColumnId="5"\/><\/queryTableFields>/);
	// Deleting one the query fills lists it as deleted, so a refresh doesn't bring it back; the added one just goes.
	const shrunk = await xml(await run(grown, 3, -2), "xl/queryTables/queryTable1.xml");
	assert.match(shrunk, /<queryTableFields count="3">/);
	assert.doesNotMatch(shrunk, /queryTableField [^>]*name="(Price|Column1)"/);
	assert.match(shrunk, /<\/queryTableFields><queryTableDeletedFields count="1"><deletedField name="Price"\/><\/queryTableDeletedFields>/);
	// The slicer filters Item: that column can't go, but the others can.
	await assert.rejects(run(book, 1, -1), /slicer filters its column "Item"/);
	assert.match(await xml(await run(book, 2, -1), "xl/tables/table1.xml"), /<tableColumns count="3">/);
});

test("scale ends, scenarios, text boxes, form controls and filtered charts follow the cells they name", async () => {
	const out = await shiftStructure(await linkedBook(), { sheet: "S", axis: "row", at: 4, count: 2 }, parseXml, serialize);
	assert.deepEqual(await linkedRefs(out), { bar: "S!$A$7", scenario: "A7", textBox: "S!$A$7", control: "S!$A$7", vml: "S!$A$7", chart: "S!$A$1:$A$7" });
	// A scenario whose only cell is deleted goes, and so does the list with it.
	const gone = await shiftStructure(await linkedBook(), { sheet: "S", axis: "row", at: 5, count: -1 }, parseXml, serialize);
	assert.doesNotMatch(await part(gone, "xl/worksheets/sheet1.xml"), /scenario/);
});

test("rows inserted in a table get its calculated columns' formulas, relative references right for each row", async () => {
	const book = (formula: (r: number) => string, column: string) => smallBook({ S: rowsXml({ 1: { A: "Qty", B: "Dbl" }, 2: { A: 2, B: [formula(2), 4] }, 3: { A: 3, B: [formula(3), 6] } }) + TABLE_PART }, salesTable("A1:B3", ["Qty", "Dbl"], { Dbl: column }));
	const formulas = async (b: Uint8Array, at: number, count: number) => {
		const s = (await readWorkbook(await shiftStructure(b, { sheet: "S", axis: "row", at, count }, parseXml, serialize), parseXml)).sheets[0]!;
		return Array.from({ length: s.rows - 1 }, (_, i) => s.cells.get(`B${i + 2}`)?.formula);
	};
	const named = "Sales[[#This Row],[Qty]]*2";
	assert.deepEqual(await formulas(await book(() => named, named), 3, 1), [named, named, named]);
	assert.deepEqual(await formulas(await book((r) => `A${r}*2`, "A2*2"), 3, 2), ["A2*2", "A3*2", "A4*2", "A5*2"]);
	// Above the first row of data, the cells below say what the formula is.
	assert.deepEqual(await formulas(await book((r) => `A${r}*2`, "A2*2"), 2, 1), ["A2*2", "A3*2", "A4*2"]);
});

test("a column named like a number format's color can be deleted", async () => {
	const t = salesTable("A1:B2", ["Red", "Dbl"]);
	const book = await smallBook({ S: rowsXml({ 1: { A: "Red", B: "Dbl" }, 2: { A: 1, B: 2 } }) + TABLE_PART }, { ...t, parts: { ...t.parts, "xl/styles.xml": `<styleSheet ${NS}><numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0;[Red]-#,##0"/></numFmts></styleSheet>` } });
	assert.match(await part(await shiftStructure(book, { sheet: "S", axis: "col", at: 1, count: -1 }, parseXml, serialize), "xl/tables/table1.xml"), /ref="A1:A2"/);
});

test("a pivot table of another workbook's data keeps its source when a sheet of the same name changes", async () => {
	const path = "xl/pivotCache/pivotCacheDefinition1.xml";
	const book = await smallBook({ S: "<sheetData/>" }, { parts: { [path]: `<pivotCacheDefinition ${NS}><cacheSource type="worksheet"><worksheetSource ref="A1:B9" sheet="S" r:id="rId2"/></cacheSource></pivotCacheDefinition>` } });
	assert.match(await part(await shiftStructure(book, { sheet: "S", axis: "row", at: 3, count: 2 }, parseXml, serialize), path), /ref="A1:B9" sheet="S"/);
});

test("rows inserted under a drawing stretch it only if it sizes with cells", async () => {
	const ends = async (editAs: string) => {
		const book = await smallBook({ S: `${rowsXml({ 1: { A: 1 } })}<drawing r:id="rId1"/>` }, {
			rels: { "xl/worksheets/_rels/sheet1.xml.rels": [["rId1", "drawing", "../drawings/drawing1.xml"]] },
			parts: { "xl/drawings/drawing1.xml": `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor${editAs}><xdr:from><xdr:col>1</xdr:col><xdr:row>3</xdr:row></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:row>8</xdr:row></xdr:to><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>` },
		});
		const rows = async (at: number) => [...(await part(await shiftStructure(book, { sheet: "S", axis: "row", at, count: 2 }, parseXml, serialize), "xl/drawings/drawing1.xml")).matchAll(/<xdr:row>(\d+)/g)].map((m) => Number(m[1]));
		return [await rows(6), await rows(2)]; // inside it, above it
	};
	assert.deepEqual(await ends(""), [[3, 10], [5, 10]]);
	assert.deepEqual(await ends(' editAs="oneCell"'), [[3, 8], [5, 10]]);
	assert.deepEqual(await ends(' editAs="absolute"'), [[3, 8], [3, 8]]);
});

test("deleting rows around ones a filter hides leaves those, in one save", async () => {
	const hidden = new Set([3, 4, 6]);
	const shifts = withoutHidden({ sheet: "S", axis: "row", at: 2, count: -6 }, (r) => hidden.has(r));
	assert.deepEqual(shifts.map((s) => [s.at, s.count]), [[7, -1], [5, -1], [2, -1]]);
	assert.deepEqual(withoutHidden({ sheet: "S", axis: "row", at: 3, count: -2 }, (r) => hidden.has(r)), []);
	const book = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 2 }, 3: { A: 3 }, 4: { A: 4 }, 5: { A: 5 }, 6: { A: 6 }, 7: { A: 7 }, 8: { A: ["SUM(A1:A7)", 28] } }) });
	const s = (await readWorkbook(await shiftStructure(book, shifts, parseXml, serialize), parseXml)).sheets[0]!;
	assert.deepEqual([1, 2, 3, 4].map((r) => s.cells.get(`A${r}`)?.value), [1, 3, 4, 6]);
	assert.equal(s.cells.get("A5")?.formula, "SUM(A1:A4)");
	const from = shiftedFrom(shifts);
	assert.deepEqual([from("S", "A2"), from("S", "A4"), from("S", "A5"), from("T", "A2")], ["S!A3", "S!A6", "S!A8", "T!A2"]);
	assert.equal(shiftedFrom([{ sheet: "S", axis: "row", at: 3, count: 1 }])("S", "A3"), null);
});

test("a rule over several ranges keeps its formula written for the top left of them all", () => {
	// B3:C6 and F1:G2 together start at B1, which is what the formula is for.
	const rows = (at: number, count: number) => ({ sheet: "S", axis: "row" as const, at, count });
	// Two rows in at the top: everything moves down by two.
	assert.equal(reanchor("B1>5", "B3:C6 F1:G2", rows(1, 2), "S"), "B3>5");
	// A row in between the ranges: the top left stays B1.
	assert.equal(reanchor("B1>5", "B3:C6 F1:G2", rows(3, 1), "S"), "B1>5");
	// The top range deleted: B3:C6 is now B1:C4, and its own cells are still what it reads.
	assert.equal(reanchor("B1>5", "B3:C6 F1:G2", rows(1, -2), "S"), "B1>5");
});

test("deleting a table's column takes its slicer along, as in Excel", async () => {
	const out = await shiftStructure(await tableSlicerBook(), { sheet: "S", axis: "col", at: 1, count: -1 }, parseXml, serialize);
	const zip = await JSZip.loadAsync(out);
	assert.ok(!Object.keys(zip.files).some((n) => /(slicer|drawing).*\.xml/i.test(n)));
	assert.match(await zip.file("xl/tables/table1.xml")!.async("string"), /<tableColumns count="1">/);
	const other = await JSZip.loadAsync(await shiftStructure(await tableSlicerBook(), { sheet: "S", axis: "col", at: 2, count: -1 }, parseXml, serialize));
	assert.ok(other.file("xl/slicers/slicer1.xml"));
});

/** The rows of a file's first sheet that are hidden. */
const hiddenRows = async (bytes: Uint8Array) => [...(await JSZip.loadAsync(bytes).then((z) => z.file("xl/worksheets/sheet1.xml")!.async("string"))).matchAll(/<row\b[^>]*>/g)].filter((m) => /\bhidden="1"/.test(m[0])).map((m) => Number(/\br="(\d+)"/.exec(m[0])![1]));
const patched = async (bytes: Uint8Array, path: string, fn: (xml: string) => string) => {
	const zip = await JSZip.loadAsync(bytes);
	const xml = await zip.file(path)!.async("string"), out = fn(xml);
	assert.notEqual(out, xml);
	zip.file(path, out);
	return zip.generateAsync({ type: "uint8array" });
};
const SHEET1 = "xl/worksheets/sheet1.xml", TABLE1 = "xl/tables/table1.xml";
const dropCol = (bytes: Uint8Array, at: number, options = {}) => shiftStructure(bytes, { sheet: "S", axis: "col", at, count: -1 }, parseXml, serialize, options);

test("deleting a filtered column shows the rows only its filter hid", async () => {
	const book = await tableSlicerBook();
	assert.deepEqual(await hiddenRows(book), [3, 5]);
	assert.deepEqual(await hiddenRows(await dropCol(book, 1)), []);
	// The column beside it isn't the filtered one.
	assert.deepEqual(await hiddenRows(await dropCol(book, 2)), [3, 5]);
	// A row the filter shows was hidden by hand, and one in a group may be hidden by the group.
	const byHand = await patched(book, SHEET1, (x) => x.replace('<row r="4"', '<row r="4" hidden="1"').replace('<row r="5"', '<row r="5" outlineLevel="1"'));
	assert.deepEqual(await hiddenRows(await dropCol(byHand, 1)), [4, 5]);
	// One it should hide that's showing (a cell changed since the filter was set) doesn't keep the others hidden.
	const stale = await patched(book, SHEET1, (x) => x.replace('<row r="5" hidden="1"', '<row r="5"'));
	assert.deepEqual(await hiddenRows(await dropCol(stale, 1)), []);
	// A filter that stays still hides its own: Qty over 2 leaves rows 2 and 3 out.
	const both = await patched(await patched(book, TABLE1, (x) => x.replace("</filterColumn>", '</filterColumn><filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="2"/></customFilters></filterColumn>')), SHEET1, (x) => x.replace('<row r="2"', '<row r="2" hidden="1"'));
	assert.deepEqual(await hiddenRows(await dropCol(both, 1)), [2, 3]);
	// One of a kind Ingot can't work out might.
	const other = await patched(book, TABLE1, (x) => x.replace("</filterColumn>", '</filterColumn><filterColumn colId="1"><colorFilter dxfId="0"/></filterColumn>'));
	assert.deepEqual(await hiddenRows(await dropCol(other, 1)), [3, 5]);
	// Going with its own column, it gives back every hidden row under it, unless rows are hidden outside the filter too.
	const color = await patched(book, TABLE1, (x) => x.replace(/<filters>.*<\/filters>/, '<colorFilter dxfId="0"/>'));
	assert.deepEqual(await hiddenRows(await dropCol(color, 1)), []);
	assert.deepEqual(await hiddenRows(await dropCol(await patched(color, SHEET1, (x) => x.replace('<row r="5"', '<row r="5" outlineLevel="1"')), 1)), [5]);
	const outside = await patched(color, SHEET1, (x) => x.replace("</sheetData>", '<row r="9" hidden="1"/></sheetData>'));
	assert.deepEqual(await hiddenRows(await dropCol(outside, 1)), [3, 5, 9]);
});

test("the sheet's own filter gives its rows back too, in a chain of shifts and when its cells alone go", async () => {
	const own = await patched(await tableSlicerBook(), SHEET1, (x) => x.replace(/<drawing\b.*(?=<\/worksheet>)/, "").replace("</sheetData>", '</sheetData><autoFilter ref="A1:B5"><filterColumn colId="0"><filters><filter val="Apple"/></filters></filterColumn></autoFilter>'));
	const zip = await JSZip.loadAsync(own);
	for (const f of ["xl/tables/table1.xml", "xl/worksheets/_rels/sheet1.xml.rels", "xl/slicers/slicer1.xml", "xl/slicerCaches/slicerCache1.xml", "xl/drawings/drawing1.xml"]) zip.remove(f);
	const plain = await zip.generateAsync({ type: "uint8array" });
	assert.deepEqual(await hiddenRows(await dropCol(plain, 1)), []);
	assert.deepEqual(await hiddenRows(await dropCol(plain, 2)), [3, 5]);
	const chain = await shiftStructure(plain, [{ sheet: "S", axis: "row", at: 1, count: 2 }, { sheet: "S", axis: "col", at: 1, count: -1 }], parseXml, serialize);
	assert.deepEqual(await hiddenRows(chain), []);
	assert.deepEqual(await hiddenRows(await shiftStructure(plain, [{ sheet: "S", axis: "row", at: 1, count: 2 }], parseXml, serialize)), [5, 7]);
});

test("in a Strict workbook a deleted table column takes its slicer along, and the file stays Strict", async () => {
	const strict = await strictly(await tableSlicerBook());
	for (const out of [await dropCol(strict, 1), await shiftStructure(strict, { sheet: "S", axis: "col", at: 1, count: -2 }, parseXml, serialize, { tables: true })]) {
		const zip = await JSZip.loadAsync(out);
		assert.ok(!Object.keys(zip.files).some((n) => /slicer.*\.xml/i.test(n)));
		const wb = await zip.file("xl/workbook.xml")!.async("string");
		assert.match(wb, /purl\.oclc\.org\/ooxml\/spreadsheetml\/main/);
		assert.doesNotMatch(wb, /slicer|schemas\.openxmlformats\.org\/spreadsheetml/i);
	}
});

test("a table column isn't deleted when its slicer is on a sheet protected against changing objects", async () => {
	const lock = (objects: string) => async () => patched(await tableSlicerBook(), SHEET1, (x) => x.replace("</sheetData>", `</sheetData><sheetProtection sheet="1"${objects}/>`));
	await assert.rejects(dropCol(await lock(' objects="1"')(), 1), (e: Error) => e instanceof StructureError && /is on S, which is protected\. Unprotect S first/.test(e.message));
	const out = await JSZip.loadAsync(await dropCol(await lock("")(), 1));
	assert.ok(!out.file("xl/slicers/slicer1.xml"));
});

test("deleting a table's first row keeps its calculated column's formula for new rows", async () => {
	const at = (r: number) => `A${r}*2`, book = await smallBook({ S: rowsXml({ 1: { A: "Qty", B: "Dbl" }, 2: { A: 1, B: [at(2), 2] }, 3: { A: 2, B: [at(3), 4] }, 4: { A: 3, B: [at(4), 6] } }) + TABLE_PART }, salesTable("A1:B4", ["Qty", "Dbl"], { Dbl: "A2*2" }));
	let b = await shiftStructure(book, { sheet: "S", axis: "row", at: 2, count: -1 }, parseXml, serialize);
	assert.match(await part(b, "xl/tables/table1.xml"), /<calculatedColumnFormula>A2\*2</);
	b = await shiftStructure(b, { sheet: "S", axis: "row", at: 3, count: 1 }, parseXml, serialize);
	assert.equal((await readWorkbook(b, parseXml)).sheets[0]!.cells.get("B3")?.formula, "A3*2");
});

test("ranges written over every row or column stay whole", async () => {
	assert.equal(shiftFormula("SUM(A1:A1048576)+SUM($1:$1048576)", "S", { sheet: "S", axis: "row", at: 2, count: 3 }), "SUM(A1:A1048576)+SUM($1:$1048576)");
	assert.equal(shiftFormula("SUM(A2:XFD2)", "S", { sheet: "S", axis: "col", at: 1, count: -1 }), "SUM(A2:XFD2)");
	assert.equal(shiftSqref("A1:A1048576", { axis: "row", at: 1, count: -1 }), "A1:A1048576");
});

test("deleting a filter's heading row takes the filter with it and shows what it hid", async () => {
	const book = await smallBook({ S: `${rowsXml({ 1: { A: "Name" }, 2: { A: "a" }, 3: { A: "b" } }, { 2: ' hidden="1"' })}<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="b"/></filters></filterColumn></autoFilter>` },
		{ wb: '<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S!$A$1:$A$3</definedName></definedNames>' });
	const b = await shiftStructure(book, { sheet: "S", axis: "row", at: 1, count: -1 }, parseXml, serialize), sheet = await part(b, "xl/worksheets/sheet1.xml");
	assert.doesNotMatch(sheet, /autoFilter|hidden/);
	assert.doesNotMatch(await part(b, "xl/workbook.xml"), /definedName/);
});

test("a data table whose input cell is deleted says so", async () => {
	const book = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="C3"><v>1</v></c><c r="D3"><f t="dataTable" ref="D3:D4" dt2D="0" dtr="0" r1="A1"/><v>2</v></c></row></sheetData>' });
	assert.match(await part(await shiftStructure(book, { sheet: "S", axis: "row", at: 1, count: -1 }, parseXml, serialize), "xl/worksheets/sheet1.xml"), /<f [^>]*del1="1"/);
});

test("frozen rows that are all deleted leave no pane, and page breaks are counted again", async () => {
	const view = '<sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/></sheetView></sheetViews>';
	const book = await smallBook({ S: `${view}${rowsXml({ 1: { A: 1 }, 4: { A: 2 }, 9: { A: 3 } })}<rowBreaks count="2" manualBreakCount="2"><brk id="3" max="16383" man="1"/><brk id="6" max="16383" man="1"/></rowBreaks>` });
	const xml = async (at: number, count: number) => part(await shiftStructure(book, { sheet: "S", axis: "row", at, count }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	const gone = await xml(1, -2);
	assert.doesNotMatch(gone, /<pane|pane=/);
	assert.match(await xml(1, -1), /<pane ySplit="1" topLeftCell="A2"/);
	assert.match(await xml(4, -1), /<rowBreaks count="1" manualBreakCount="1">/);
	assert.doesNotMatch(await xml(4, -4), /rowBreaks/);
});
