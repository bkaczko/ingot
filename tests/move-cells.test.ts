import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { type CellMove, moveCells, movedFrom } from "../src/move-cells";
import { type Workbook, indexToCol, readWorkbook } from "../src/xlsx";
import type { CellEdit } from "../src/xlsx-write";
import { newThread, replyToThread, setComment } from "../src/comments";
import { setHyperlink } from "../src/sheet-props";
import { type Rect } from "../src/styles";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (n: Node) => new XMLSerializer().serializeToString(n as unknown as Parameters<XMLSerializer["serializeToString"]>[0]);
const rect = (r1: number, c1: number, r2: number, c2: number): Rect => ({ r1, c1, r2, c2 });

/** Cuts and pastes as the grid does: every cell of the range, blank ones too. */
async function cut(bytes: Uint8Array, move: CellMove, options = {}): Promise<{ bytes: Uint8Array; wb: Workbook; xml: (path: string) => Promise<string> }> {
	const wb = await readWorkbook(bytes, parseXml);
	const s = wb.sheets.find((x) => x.name === move.sheet)!;
	const cells: CellEdit[] = [];
	for (let r = move.from.r1; r <= Math.min(move.from.r2, s.rows); r++) for (let c = move.from.c1; c <= Math.min(move.from.c2, s.cols); c++) {
		const cell = s.cells.get(`${indexToCol(c)}${r}`);
		cells.push({ sheet: move.sheet, ref: `${indexToCol(c)}${r}`, value: cell?.value ?? null, ...(cell?.formula ? { formula: cell.formula } : {}) });
	}
	const out = await moveCells(bytes, move, cells, parseXml, serialize, options);
	const zip = await JSZip.loadAsync(out);
	return { bytes: out, wb: await readWorkbook(out, parseXml), xml: async (path) => (await zip.file(path)?.async("string")) ?? "" };
}
const formulas = (wb: Workbook, sheet = 0) => Object.fromEntries([...wb.sheets[sheet]!.cells].filter(([, c]) => c.formula).map(([ref, c]) => [ref, c.formula]));
const values = (wb: Workbook, sheet = 0) => Object.fromEntries([...wb.sheets[sheet]!.cells].filter(([, c]) => c.value !== null).map(([ref, c]) => [ref, c.value]));

test("references to cut cells follow them; ones to part of the cut, and to what stayed, don't", async () => {
	const book = await smallBook({
		Data: rowsXml({ 1: { A: 5, B: 7, C: ["A1*2", 10], D: ["SUM(A1:A2)", 11] }, 2: { A: 6, C: ["SUM(A1:A3)", 11], D: ["$A$1+B1", 12] } }),
		Other: rowsXml({ 1: { A: ["Data!A2", 6], B: ["A1", 6] } }),
	}, { wb: '<definedNames><definedName name="Both">Data!$A$1:$A$2</definedName><definedName name="Three">Data!$A$1:$A$3</definedName></definedNames>' });
	const { wb } = await cut(book, { sheet: "Data", from: rect(1, 1, 2, 1), toSheet: "Data", row: 5, col: 6 });
	assert.deepEqual(formulas(wb), { C1: "F5*2", D1: "SUM(F5:F6)", C2: "SUM(A1:A3)", D2: "$F$5+B1" });
	assert.deepEqual(formulas(wb, 1), { A1: "Data!F6", B1: "A1" });
	assert.deepEqual(wb.names.map((n) => [n.name, n.formula]), [["Both", "Data!$F$5:$F$6"], ["Three", "Data!$A$1:$A$3"]]);
	assert.equal(wb.sheets[0]!.cells.get("F6")?.value, 6);
	assert.equal(wb.sheets[0]!.cells.get("A1")?.value ?? null, null);
});

test("a formula that was cut keeps reading the same cells, and those cut with it where they went", async () => {
	const book = await smallBook({ Data: rowsXml({ 1: { A: 1, B: ["A1+C1", 4], C: 3 } }), "My Sheet": rowsXml({ 1: { A: 9 } }) });
	const near = await cut(book, { sheet: "Data", from: rect(1, 1, 1, 2), toSheet: "Data", row: 4, col: 1 });
	assert.deepEqual(formulas(near.wb), { B4: "A4+C1" });
	const far = await cut(book, { sheet: "Data", from: rect(1, 1, 1, 2), toSheet: "My Sheet", row: 2, col: 2 });
	assert.deepEqual(formulas(far.wb, 1), { C2: "B2+Data!C1" });
	assert.deepEqual(values(far.wb), { C1: 3 });
	// And back: a reference to where they were is to the other sheet, quoted.
	const back = await cut(far.bytes, { sheet: "Data", from: rect(1, 3, 1, 3), toSheet: "My Sheet", row: 9, col: 1 });
	assert.deepEqual(formulas(back.wb, 1), { C2: "B2+'My Sheet'!A9" });
});

test("cells cut to a place that overlaps them all arrive", async () => {
	const book = await smallBook({ S: rowsXml({ 1: { A: 1, B: ["SUM(A1:A3)", 6] }, 2: { A: 2 }, 3: { A: 3 } }) });
	const move: CellMove = { sheet: "S", from: rect(1, 1, 3, 1), toSheet: "S", row: 2, col: 1 };
	const { wb } = await cut(book, move);
	assert.deepEqual(values(wb), { B1: 6, A2: 1, A3: 2, A4: 3 });
	assert.deepEqual(formulas(wb), { B1: "SUM(A2:A4)" });
	const from = movedFrom(move);
	assert.deepEqual([from("S", "A2"), from("S", "A1"), from("S", "B1")], ["S!A1", null, "S!B1"]);
});

test("a whole column takes references to the whole column along", async () => {
	const book = await smallBook({ S: rowsXml({ 1: { A: 1, B: ["SUM(A:A)", 1], C: ["SUM(A:B)", 0] } }) });
	const { wb } = await cut(book, { sheet: "S", from: rect(1, 1, 1048576, 1), toSheet: "S", row: 1, col: 5 });
	assert.deepEqual(formulas(wb), { B1: "SUM(E:E)", C1: "SUM(A:B)" });
});

test("formulas saved as one with offsets are written out before some of them change", async () => {
	const book = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">A1*2</f><v>2</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>4</v></c></row></sheetData>' });
	const { wb } = await cut(book, { sheet: "S", from: rect(2, 1, 2, 1), toSheet: "S", row: 9, col: 9 });
	assert.deepEqual(formulas(wb), { B1: "A1*2", B2: "I9*2" });
});

const RULES = '<conditionalFormatting sqref="A1:A4"><cfRule type="expression" priority="1"><formula>A1&gt;$C$1</formula></cfRule></conditionalFormatting>'
	+ '<conditionalFormatting sqref="C1:C4"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>'
	+ '<dataValidations count="2"><dataValidation type="list" allowBlank="1" sqref="A1:A4"><formula1>$C$1:$C$4</formula1></dataValidation><dataValidation type="whole" sqref="E1:E4"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations>';
const ruled = () => smallBook({ S: rowsXml({ 1: { A: 1, C: 1, E: 1 }, 2: { A: 2, C: 2, E: 2 }, 3: { A: 3, C: 3 }, 4: { A: 4, C: 4 } }) + RULES, T: rowsXml({ 1: { A: 1 } }) });
const blocks = (xml: string, tag: string) => [...xml.matchAll(new RegExp(`<${tag}\\b[^>]*sqref="([^"]*)"[^>]*>(.*?)</${tag}>`, "g"))].map((m) => [m[1], [...m[2]!.matchAll(/<formula\d?>([^<]*)/g)].map((f) => f[1]!.replace("&gt;", ">")).join()]);

test("conditional formats and checks go with the cells, and leave the ones landed on", async () => {
	// All of A1:A4 onto part of E's check.
	const { xml } = await cut(await ruled(), { sheet: "S", from: rect(1, 1, 4, 1), toSheet: "S", row: 3, col: 5 });
	const sheet = await xml("xl/worksheets/sheet1.xml");
	assert.deepEqual(blocks(sheet, "conditionalFormatting"), [["E3:E6", "E3>$C$1"], ["C1:C4", ""]]);
	assert.deepEqual(blocks(sheet, "dataValidation"), [["E3:E6", "$C$1:$C$4"], ["E1:E2", "1,9"]]);
});

test("a rule whose cells part ways is two where it goes by the cell, and one where it doesn't", async () => {
	const some = await cut(await ruled(), { sheet: "S", from: rect(3, 1, 4, 1), toSheet: "S", row: 11, col: 1 });
	const sheet = await some.xml("xl/worksheets/sheet1.xml");
	assert.deepEqual(blocks(sheet, "conditionalFormatting"), [["A1:A2", "A1>$C$1"], ["A11:A12", "A11>$C$1"], ["C1:C4", ""]]);
	assert.deepEqual([...sheet.matchAll(/priority="(\d)"/g)].map((m) => m[1]), ["1", "2", "3"]);
	assert.deepEqual(blocks(sheet, "dataValidation")[0], ["A1:A2 A11:A12", "$C$1:$C$4"]);
	// What a check reads moves too.
	const list = await cut(await ruled(), { sheet: "S", from: rect(1, 3, 4, 3), toSheet: "T", row: 1, col: 2 });
	assert.deepEqual(blocks(await list.xml("xl/worksheets/sheet1.xml"), "dataValidation")[0], ["A1:A4", "T!$B$1:$B$4"]);
	assert.deepEqual(blocks(await list.xml("xl/worksheets/sheet2.xml"), "conditionalFormatting"), [["B1:B4", ""]]);
});

test("rules and checks cut to another sheet still read the cells they did", async () => {
	const { xml } = await cut(await ruled(), { sheet: "S", from: rect(2, 1, 3, 1), toSheet: "T", row: 5, col: 2 });
	const from = await xml("xl/worksheets/sheet1.xml"), to = await xml("xl/worksheets/sheet2.xml");
	assert.deepEqual(blocks(from, "conditionalFormatting")[0], ["A1 A4", "A1>$C$1"]);
	assert.deepEqual(blocks(to, "conditionalFormatting"), [["B5:B6", "B5>S!$C$1"]]);
	assert.deepEqual(blocks(to, "dataValidation"), [["B5:B6", "S!$C$1:$C$4"]]);
	assert.match(to, /<dataValidations count="1"/);
	assert.ok(to.indexOf("<conditionalFormatting") < to.indexOf("<dataValidations"));
});

test("Excel 2010's kinds of checks move too, and an .ods file's rules stay as they are", async () => {
	const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", XM = "http://schemas.microsoft.com/office/excel/2006/main";
	const ext = `<extLst><ext xmlns:x14="${X14}" uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations xmlns:xm="${XM}" count="1"><x14:dataValidation type="list"><x14:formula1><xm:f>T!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>A1:A2</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>`;
	const book = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 2 } }) + ext, T: rowsXml({ 1: { A: 1 } }) });
	const here = await cut(book, { sheet: "S", from: rect(1, 1, 2, 1), toSheet: "S", row: 1, col: 3 });
	assert.match(await here.xml("xl/worksheets/sheet1.xml"), /<xm:sqref>C1:C2<\/xm:sqref>/);
	const there = await cut(book, { sheet: "S", from: rect(1, 1, 2, 1), toSheet: "T", row: 5, col: 3 });
	assert.doesNotMatch(await there.xml("xl/worksheets/sheet1.xml"), /extLst/);
	const list = there.wb.sheets[1]!.validations!;
	assert.deepEqual(list.map((v) => v.formula1), ["T!$A$1:$A$3"]);
	const ods = await cut(await ruled(), { sheet: "S", from: rect(1, 1, 4, 1), toSheet: "S", row: 3, col: 7 }, { rules: false });
	assert.deepEqual(blocks(await ods.xml("xl/worksheets/sheet1.xml"), "conditionalFormatting")[0], ["A1:A4", "A1>$C$1"]);
});

test("notes and links go with their cells, on the sheet and to another", async () => {
	let book = await smallBook({ S: rowsXml({ 1: { A: 1, B: 2 } }), T: rowsXml({ 1: { A: 1 } }) });
	for (const [ref, text] of [["A1", "mine"], ["D4", "in the way"]] as const) book = await setComment(book, "S", ref, text, parseXml, serialize);
	book = await setHyperlink(book, "S", "A1", { url: "https://example.com/" }, parseXml, serialize);
	book = await setHyperlink(book, "S", "B1", { location: "S!A1" }, parseXml, serialize);
	const here = await cut(book, { sheet: "S", from: rect(1, 1, 1, 1), toSheet: "S", row: 4, col: 4 });
	const s = here.wb.sheets[0]!;
	assert.deepEqual([...s.comments!].map(([r, c]) => [r, c.text]), [["D4", "mine"]]);
	assert.match(await here.xml("xl/drawings/vmlDrawing1.vml"), /<x:Row>3<\/x:Row><x:Column>3<\/x:Column>/);
	assert.equal([...(await here.xml("xl/drawings/vmlDrawing1.vml")).matchAll(/ObjectType="Note"/g)].length, 1);
	assert.deepEqual([...s.hyperlinks!.keys()].sort(), ["B1", "D4"]);
	assert.match(await here.xml("xl/worksheets/sheet1.xml"), /location="S!D4"/);
	const there = await cut(book, { sheet: "S", from: rect(1, 1, 1, 1), toSheet: "T", row: 2, col: 2 });
	assert.deepEqual([...there.wb.sheets[0]!.comments!.keys()], ["D4"]);
	assert.equal(there.wb.sheets[1]!.comments!.get("B2")?.text, "mine");
	assert.match(JSON.stringify(there.wb.sheets[1]!.hyperlinks!.get("B2")), /example\.com/);
	assert.deepEqual([...there.wb.sheets[0]!.hyperlinks!.keys()], ["B1"]);
});

test("charts and pivot tables read the cells where they went", async () => {
	const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
	const book = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 2 } }), T: rowsXml({ 1: { A: 1 } }) }, { parts: {
		"xl/charts/chart1.xml": `<c:chartSpace xmlns:c="${C}"><c:val><c:numRef><c:f>S!$A$1:$A$2</c:f></c:numRef></c:val></c:chartSpace>`,
		"xl/pivotCache/pivotCacheDefinition1.xml": '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cacheSource type="worksheet"><worksheetSource ref="A1:A2" sheet="S"/></cacheSource></pivotCacheDefinition>',
	} });
	const { xml } = await cut(book, { sheet: "S", from: rect(1, 1, 2, 1), toSheet: "T", row: 4, col: 2 });
	assert.match(await xml("xl/charts/chart1.xml"), /<c:f>T!\$B\$4:\$B\$5<\/c:f>/);
	assert.match(await xml("xl/pivotCache/pivotCacheDefinition1.xml"), /ref="B4:B5"/);
	assert.match(await xml("xl/pivotCache/pivotCacheDefinition1.xml"), /sheet="T"/);
	// A range follows its last cell, as Excel for the web had it; one pasted over whole reads what's there now.
	const range = async (from: ReturnType<typeof rect>, row: number) => /<c:f>(.*?)<\/c:f>/.exec(await (await cut(book, { sheet: "S", from, toSheet: "S", row, col: 1 })).xml("xl/charts/chart1.xml"))?.[1];
	assert.equal(await range(rect(2, 1, 2, 1), 5), "S!$A$1:$A$5");
	assert.equal(await range(rect(8, 1, 9, 1), 1), "S!$A$1:$A$2");
});

test("a formula that spills moves with what it spilled, and an old array formula can't be cut apart", async () => {
	const meta = { parts: { "xl/metadata.xml": '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>' }, wbRels: [["rId8", "sheetMetadata", "metadata.xml"]] as [string, string, string][] };
	const cells = (cm: string) => `<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"${cm}><f t="array" ref="C1:C2">_xlfn._xlws.SORT(A1:A2)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>2</v></c></row></sheetData>`;
	const { xml } = await cut(await smallBook({ S: cells(' cm="1"') }, meta), { sheet: "S", from: rect(1, 3, 2, 3), toSheet: "S", row: 4, col: 5 });
	const sheet = await xml("xl/worksheets/sheet1.xml");
	assert.match(sheet, /<c r="E4"[^>]*><f[^>]*ref="E4:E5"[^>]*>[^<]*SORT\(A1:A2\)<\/f><v>1<\/v><\/c>/);
	assert.match(sheet, /<c r="E5"[^>]*><v>2<\/v><\/c>/);
	await assert.rejects(cut(await smallBook({ S: cells("") }), { sheet: "S", from: rect(1, 3, 1, 3), toSheet: "S", row: 4, col: 5 }), /array formula/);
	// All of it can, as in Excel.
	const whole = await cut(await smallBook({ S: cells("") }), { sheet: "S", from: rect(1, 3, 2, 3), toSheet: "S", row: 4, col: 5 });
	assert.match(await whole.xml("xl/worksheets/sheet1.xml"), /<c r="E4"[^>]*><f[^>]*t="array"[^>]*ref="E4:E5"[^>]*>[^<]*SORT\(A1:A2\)<\/f><v>1<\/v><\/c>/);
});

test("merged cells go with a cut, and any it lands on, even in part, come apart, as in Excel", async () => {
	const merges = (...refs: string[]) => `<mergeCells count="${refs.length}">${refs.map((r) => `<mergeCell ref="${r}"/>`).join("")}</mergeCells>`;
	const refs = (xml: string) => [...xml.matchAll(/<mergeCell ref="([^"]+)"/g)].map((m) => m[1]);
	const rows = rowsXml({ 2: { A: "one", E: "same", H: "other" }, 12: { A: "x", B: "y" } });
	const book = await smallBook({ S: rows + merges("A2:B3", "E2:F3", "H2:I2"), T: rowsXml({ 1: { A: 1 } }) });
	const near = await cut(book, { sheet: "S", from: rect(2, 1, 3, 2), toSheet: "S", row: 2, col: 5 });
	assert.deepEqual(refs(await near.xml("xl/worksheets/sheet1.xml")), ["H2:I2", "E2:F3"]);
	assert.match(await near.xml("xl/worksheets/sheet1.xml"), /<mergeCells count="2">/);
	assert.equal(near.wb.sheets[0]!.cells.get("E2")?.value, "one");
	// One it only partly covers.
	const part = await cut(book, { sheet: "S", from: rect(12, 1, 12, 2), toSheet: "S", row: 2, col: 4 });
	assert.deepEqual(refs(await part.xml("xl/worksheets/sheet1.xml")), ["A2:B3", "H2:I2"]);
	const far = await cut(book, { sheet: "S", from: rect(2, 1, 3, 6), toSheet: "T", row: 1, col: 1 });
	assert.deepEqual(refs(await far.xml("xl/worksheets/sheet1.xml")), ["H2:I2"]);
	assert.deepEqual(refs(await far.xml("xl/worksheets/sheet2.xml")), ["A1:B2", "E1:F2"]);
	const over = await cut(book, { sheet: "S", from: rect(2, 1, 3, 2), toSheet: "S", row: 3, col: 1 });
	assert.deepEqual(refs(await over.xml("xl/worksheets/sheet1.xml")), ["E2:F3", "H2:I2", "A3:B4"]);
});

test("merged cells aren't cut into a table", async () => {
	const book = await smallBook({ S: `${rowsXml({ 1: { A: "Item" }, 2: { A: 1 } })}${TABLE_PART}`, T: `${rowsXml({ 1: { A: "m" } })}<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>` }, salesTable("A1:A2", ["Item"]));
	await assert.rejects(cut(book, { sheet: "T", from: rect(1, 1, 1, 2), toSheet: "S", row: 2, col: 1 }), /table can't hold merged cells/);
});

test("a comment and its replies go to another sheet with their cell", async () => {
	const book = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 2 } }), T: rowsXml({ 1: { A: 9 } }) });
	let bytes = await newThread(book, "S", "A1", "Is this right?", "Ana", parseXml, serialize);
	bytes = await replyToThread(bytes, "S", "A1", "Yes", "Ben", parseXml, serialize);
	bytes = await newThread(bytes, "S", "A2", "Stays", "Ana", parseXml, serialize);
	const was = (await readWorkbook(bytes, parseXml)).sheets[0]!.comments!;
	const { wb, xml } = await cut(bytes, { sheet: "S", from: rect(1, 1, 1, 1), toSheet: "T", row: 4, col: 3 });
	assert.deepEqual(wb.sheets[1]!.comments?.get("C4")?.thread, was.get("A1")?.thread);
	assert.deepEqual([...wb.sheets[0]!.comments!.keys()], ["A2"]);
	assert.deepEqual(wb.sheets[0]!.comments!.get("A2"), was.get("A2"));
	const id = /<threadedComment\b[^>]*\bid="([^"]+)"/.exec(await xml("xl/threadedComments/threadedComment2.xml"))![1]!;
	assert.ok((await xml("xl/comments2.xml")).includes(`tc=${id}`));
	assert.match(await xml("[Content_Types].xml"), /threadedComment2\.xml/);
});

test("a sparkline goes to another sheet with its cell and its look, still drawing the same cells", async () => {
	const line = (f: string, at: string) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${at}</xm:sqref></x14:sparkline>`;
	const ext = (lines: string) => `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup type="column" high="1"><x14:colorSeries rgb="FF376092"/><x14:sparklines>${lines}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;
	const rows = rowsXml({ 1: { A: 1, B: 2, C: 3, D: 0 }, 2: { A: 4, B: 5, C: 6, D: 0 } });
	const book = await smallBook({ S: rows + ext(line("S!A1:C1", "D1") + line("S!A2:C2", "D2")), T: rowsXml({ 1: { A: 1 } }) });
	const one = await cut(book, { sheet: "S", from: rect(1, 4, 1, 4), toSheet: "T", row: 5, col: 2 });
	assert.equal(one.wb.sheets[0]!.sparklines![0]!.lines.length, 1);
	const there = one.wb.sheets[1]!.sparklines!;
	assert.equal(there.length, 1);
	assert.equal(there[0]!.type, "column");
	assert.match(await one.xml("xl/worksheets/sheet2.xml"), /S!A1:C1<\/xm:f><xm:sqref[^>]*>B5</);
	// Taken with what it draws, it draws that there; the sheet it left has none.
	const all = await cut(one.bytes, { sheet: "S", from: rect(2, 1, 2, 4), toSheet: "T", row: 8, col: 1 });
	assert.doesNotMatch(await all.xml("xl/worksheets/sheet1.xml"), /sparkline|extLst/);
	assert.match(await all.xml("xl/worksheets/sheet2.xml"), /T!A8:C8<\/xm:f><xm:sqref[^>]*>D8</);
	assert.equal(all.wb.sheets[1]!.sparklines!.length, 2);
});

test("cells that were cut leave no format behind, as in Excel", async () => {
	const book = await smallBook({ S: '<sheetData><row r="1"><c r="A1" s="1"><v>5</v></c></row></sheetData>' });
	const { xml } = await cut(book, { sheet: "S", from: rect(1, 1, 1, 1), toSheet: "S", row: 3, col: 1 });
	assert.doesNotMatch(await xml("xl/worksheets/sheet1.xml"), /r="A1"[^>]*s="1"/);
});

test("a sparkline cut on to another sheet's only one leaves no empty group", async () => {
	const ext = (sheet: string) => `<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:f>${sheet}!A1:B1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>`;
	const rows = rowsXml({ 1: { A: 1, B: 2, D: 0 } });
	const book = await smallBook({ S: rows + ext("S"), T: rows + ext("T") });
	const over = await cut(book, { sheet: "S", from: rect(1, 4, 1, 4), toSheet: "T", row: 1, col: 4 });
	assert.deepEqual(over.wb.sheets[1]!.sparklines!.map((g) => g.lines.length), [1]);
	assert.equal((await over.xml("xl/worksheets/sheet2.xml")).match(/<x14:sparklineGroup[ >]/g)?.length, 1);
	const blank = await cut(book, { sheet: "S", from: rect(5, 4, 5, 4), toSheet: "T", row: 1, col: 4 });
	assert.doesNotMatch(await blank.xml("xl/worksheets/sheet2.xml"), /sparkline|extLst/);
});

test("a table cut whole moves with its name and columns, to another sheet too, but not onto another table or while filtered", async () => {
	const at = rowsXml({ 1: { A: "Item" }, 2: { A: 1 }, 3: { A: 2 } });
	const book = await smallBook({ S: `${at}${TABLE_PART}`, T: rowsXml({ 1: { A: 9 } }) }, salesTable("A1:A3", ["Item"]));
	const near = await cut(book, { sheet: "S", from: rect(1, 1, 3, 1), toSheet: "S", row: 2, col: 1 });
	assert.deepEqual(near.wb.tables?.map((t) => [t.sheet, t.ref, t.columns]), [["S", "A2:A4", ["Item"]]]);
	assert.equal(near.wb.sheets[0]!.cells.get("A2")?.value, "Item");
	const far = await cut(book, { sheet: "S", from: rect(1, 1, 3, 2), toSheet: "T", row: 5, col: 3 });
	assert.deepEqual(far.wb.tables?.map((t) => [t.sheet, t.ref, t.columns]), [["T", "C5:C7", ["Item"]]]);
	assert.doesNotMatch(await far.xml("xl/worksheets/sheet1.xml"), /tablePart/);
	assert.match(await far.xml("xl/worksheets/sheet2.xml"), /<tableParts count="1"><tablePart r:id="[^"]+"\/><\/tableParts>/);
	const zip = await JSZip.loadAsync(book), path = Object.keys(zip.files).find((n) => /tables\/table\d*\.xml$/.test(n))!;
	zip.file(path, (await zip.file(path)!.async("string")).replace("<tableColumns", '<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter><tableColumns'));
	await assert.rejects(cut(await zip.generateAsync({ type: "uint8array" }), { sheet: "S", from: rect(1, 1, 3, 1), toSheet: "S", row: 9, col: 1 }), /filtered/);
});

test("a reference to just cells that are pasted over becomes #REF!, as in Excel", async () => {
	const book = await smallBook({ Data: rowsXml({ 1: { A: 5, C: 7, E: ["C1*2", 14], F: ["SUM(C1:C2)", 7], G: ["$C$1+A1", 12] } }), Other: rowsXml({ 1: { A: ["Data!C1", 7], B: ["C1", 0] } }) },
		{ wb: '<definedNames><definedName name="Cell">Data!$C$1</definedName><definedName name="More">Data!$C$1:$C$2</definedName></definedNames>' });
	const { wb } = await cut(book, { sheet: "Data", from: rect(1, 1, 1, 1), toSheet: "Data", row: 1, col: 3 });
	assert.deepEqual(formulas(wb), { E1: "#REF!*2", F1: "SUM(C1:C2)", G1: "#REF!+C1" });
	assert.deepEqual(formulas(wb, 1), { A1: "Data!#REF!", B1: "C1" });
	assert.deepEqual(wb.names.map((n) => n.formula), ["Data!#REF!", "Data!$C$1:$C$2"]);
});

test("a table cut to another sheet keeps its calculated column's formula", async () => {
	const book = await smallBook({ S: rowsXml({ 1: { A: "Qty", B: "Dbl" }, 2: { A: 1, B: ["A2*2", 2] } }) + TABLE_PART, T: rowsXml({ 1: { A: 1 } }) }, salesTable("A1:B2", ["Qty", "Dbl"], { Dbl: "A2*2" }));
	const { xml } = await cut(book, { sheet: "S", from: rect(1, 1, 2, 2), toSheet: "T", row: 5, col: 4 });
	assert.match(await xml("xl/tables/table1.xml"), /<calculatedColumnFormula>D6\*2</);
});

test("a link to a place in another workbook is left alone by a cut", async () => {
	const book = await smallBook({ Data: `${rowsXml({ 1: { A: 1 } })}<hyperlinks><hyperlink ref="A1" r:id="rId9" location="Data!A1"/></hyperlinks>` });
	const { xml } = await cut(book, { sheet: "Data", from: rect(1, 1, 1, 1), toSheet: "Data", row: 5, col: 4 });
	assert.match(await xml("xl/worksheets/sheet1.xml"), /location="Data!A1"/);
});

test("a data table cut whole goes along, and its input cell is followed on its sheet; cut to another, or pasted over, the results are #REF!, as in Excel", async () => {
	const S = '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="H1"><v>3</v></c></row><row r="4"><c r="D4"><f>A1*2</f><v>2</v></c></row><row r="5"><c r="C5"><v>5</v></c><c r="D5"><f t="dataTable" ref="D5:D6" dt2D="0" dtr="0" r1="A1"/><v>10</v></c></row><row r="6"><c r="C6"><v>6</v></c><c r="D6"><v>12</v></c></row></sheetData>';
	const run = async (from: Rect, toSheet: string, row: number, col: number) => {
		const { wb } = await cut(await smallBook({ S, T: rowsXml({ 2: { A: 1 } }) }), { sheet: "S", from, toSheet, row, col }), s = wb.sheets[0]!, t = s.dataTables![0]!;
		return [t.input1, !!t.lost, s.cells.get("D5")!.value, s.cells.get("D6")!.value];
	};
	// Cut whole, the table goes along and is still one.
	const whole = async (from: Rect, toSheet: string, row: number, col: number) => {
		const { wb } = await cut(await smallBook({ S, T: rowsXml({ 2: { A: 1 } }) }), { sheet: "S", from, toSheet, row, col });
		return wb.sheets.flatMap((s) => (s.dataTables ?? []).map((t) => [s.name, `${indexToCol(t.c1)}${t.r1}:${indexToCol(t.c2)}${t.r2}`, t.input1, !!t.lost, s.cells.get(`${indexToCol(t.c1)}${t.r1}`)!.value, s.cells.get(`${indexToCol(t.c2)}${t.r2}`)!.value]));
	};
	assert.deepEqual(await whole(rect(4, 3, 6, 4), "S", 10, 5), [["S", "F11:F12", "A1", false, 10, 12]]);
	assert.deepEqual(await whole(rect(4, 3, 6, 4), "S", 5, 3), [["S", "D6:D7", "A1", false, 10, 12]], "over itself");
	assert.deepEqual(await whole(rect(1, 1, 6, 4), "T", 3, 2), [["T", "E7:E8", "B3", false, 10, 12]], "with its input cell");
	assert.deepEqual(await whole(rect(4, 3, 6, 4), "T", 10, 5), [["T", "F11:F12", "A1", true, "#REF!", "#REF!"]], "without it");
	assert.deepEqual(await run(rect(1, 1, 1, 1), "S", 1, 2), ["B1", false, 10, 12]);
	assert.deepEqual(await run(rect(1, 1, 1, 1), "T", 3, 3), ["A1", true, "#REF!", "#REF!"]);
	assert.deepEqual(await run(rect(1, 8, 1, 8), "S", 1, 1), ["A1", true, "#REF!", "#REF!"]);
	assert.deepEqual(await run(rect(1, 8, 1, 8), "S", 9, 9), ["A1", false, 10, 12]);
	assert.deepEqual(await run(rect(1, 8, 1, 8), "T", 1, 1), ["A1", false, 10, 12]);
});

test("a range whose end is cut or pasted over ends where Excel has it end", async () => {
	const after = async (from: [number, number], row: number, ranges: string[], col = 1) => {
		const src = await smallBook({ S: rowsXml({ 1: { A: 1 } }).replace("</sheetData>", ranges.map((r, i) => `<row r="${i + 20}"><c r="H${i + 20}"><f>SUM(${r})</f></c></row>`).join("") + "</sheetData>") });
		const out = await moveCells(src, { sheet: "S", from: { r1: from[0], c1: col, r2: from[1], c2: col }, toSheet: "S", row, col: 1 }, [], parseXml, serialize);
		return Array.from((await (await JSZip.loadAsync(out)).file("xl/worksheets/sheet1.xml")!.async("string")).matchAll(/<f>SUM\((.*?)\)<\/f>/g)).map((m) => m[1]!.replace(/A/g, "")).join(" ");
	};
	const A = "A1:A4 A4:A5 A3:A7 A5:A7 A4:A6 A6:A8 A2:A6 A1:A8 A2:A4 A6:A7".split(" "), B = "A1:A4 A1:A5 A3:A5 A5:A7 A6:A8 A2:A6 A1:A8 A2:A4 A3:A6 A1:A2".split(" ");
	// What Excel for the web made of each.
	// Whole columns written out in full stay whole.
	assert.equal(await after([1, 1], 10, ["A1:A1048576"]), "1:1048576");
	assert.equal(await after([4, 4], 6, A), "1:6 4:5 3:7 5:7 5:6 6:8 2:6 1:8 2:6 6:7");
	assert.equal(await after([1, 1], 3, A), "2:4 4:5 3:7 5:7 4:6 6:8 2:6 2:8 2:4 6:7");
	assert.equal(await after([1, 2], 6, A), "1:4 4:5 3:7 5:7 4:5 6:8 3:7 3:8 2:4 #REF!");
	assert.equal(await after([6, 6], 2, A), "1:4 4:5 3:7 5:7 4:6 2:8 2:5 1:8 2:4 2:7");
	assert.equal(await after([3, 4], 6, B), "1:7 1:5 3:5 5:7 6:8 2:5 1:8 2:7 5:7 1:2");
	assert.equal(await after([4, 6], 4, B, 2), "1:3 1:3 3:3 7:7 7:8 2:6 1:8 2:3 3:6 1:2");
	assert.equal(await after([2, 3], 1, B), "1:4 1:5 2:5 5:7 6:8 1:6 1:8 1:4 2:6 1:1");
	assert.equal(await after([1, 2], 4, B), "3:5 3:5 3:5 6:7 6:8 5:6 3:8 3:5 3:6 4:5");
	assert.equal(await after([1, 2], 2, ["A2:A3", "A1:A2", "A1:A3", "A1:A4", "A3:A4", "A2:A4"]), "3:3 2:3 2:3 2:4 4:4 3:4");
	// Cells beside a range, whole columns, and only part of a wider one's end.
	assert.equal(await after([1, 1], 6, ["A:A", "A1:B4", "A1:B8", "$A$1:$A$8"]), ": 1:B4 1:B8 $$2:$$8");
});

test("cutting a table's first row of data leaves its column's formula written for a row that stays", async () => {
	const table = '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T1" displayName="T1" ref="A1:B4" totalsRowShown="0"><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Qty"/><tableColumn id="2" name="Double"><calculatedColumnFormula>A2*2*$H$1</calculatedColumnFormula></tableColumn></tableColumns></table>';
	const rows = '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Qty</t></is></c><c r="B1" t="inlineStr"><is><t>Double</t></is></c><c r="H1"><v>1</v></c></row>' + [2, 3, 4].map((r) => `<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><f>A${r}*2*$H$1</f><v>${r * 2}</v></c></row>`).join("") + "</sheetData>";
	const zip = await JSZip.loadAsync(await smallBook({ S: `${rows}<tableParts count="1"><tablePart r:id="rId1"/></tableParts>`, T: "<sheetData/>" }));
	zip.file("xl/tables/table1.xml", table);
	zip.file("xl/worksheets/_rels/sheet1.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>');
	const src = await zip.generateAsync({ type: "uint8array" });
	const formula = async (move: { r1: number; r2: number; to: string; row: number; col: number; c1?: number; c2?: number; reads?: string }) => {
		const zip = await JSZip.loadAsync(src);
		if (move.reads) zip.file("xl/tables/table1.xml", table.replace("A2*2*$H$1", move.reads));
		const out = await moveCells(await zip.generateAsync({ type: "uint8array" }), { sheet: "S", from: { r1: move.r1, c1: move.c1 ?? 1, r2: move.r2, c2: move.c2 ?? 2 }, toSheet: move.to, row: move.row, col: move.col }, [], parseXml, serialize);
		return /<calculatedColumnFormula>(.*?)<\/calculatedColumnFormula>/.exec(await (await JSZip.loadAsync(out)).file("xl/tables/table1.xml")!.async("string"))?.[1];
	};
	assert.equal(await formula({ r1: 2, r2: 2, to: "T", row: 3, col: 3 }), "A3*2*$H$1");
	assert.equal(await formula({ r1: 2, r2: 3, to: "S", row: 12, col: 1 }), "A4*2*$H$1");
	assert.equal(await formula({ r1: 4, r2: 4, to: "T", row: 3, col: 3 }), "A2*2*$H$1");
	// One that reads the row above, too: only when it reads a cell that goes, and never for a row that would.
	assert.equal(await formula({ r1: 2, r2: 2, c1: 2, to: "S", row: 2, col: 10, reads: "A2+N(B1)" }), "A2+N(B1)");
	assert.equal(await formula({ r1: 2, r2: 2, c2: 1, to: "T", row: 2, col: 10, reads: "A2+N(A1)" }), "A4+N(A3)");
	assert.equal(await formula({ r1: 2, r2: 2, c1: 5, c2: 5, to: "T", row: 2, col: 10 }), "A2*2*$H$1");
});
