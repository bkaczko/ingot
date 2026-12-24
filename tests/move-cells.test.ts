import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { type CellMove, moveCells, movedFrom } from "../src/move-cells";
import { type Workbook, indexToCol, readWorkbook } from "../src/xlsx";
import type { CellEdit } from "../src/xlsx-write";
import { setComment } from "../src/comments";
import { setHyperlink } from "../src/sheet-props";
import { type Rect } from "../src/styles";
import { rowsXml, smallBook } from "./small-book";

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
});

test("a formula that spills moves with what it spilled, and an old array formula can't be cut apart", async () => {
	const meta = { parts: { "xl/metadata.xml": '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>' }, wbRels: [["rId8", "sheetMetadata", "metadata.xml"]] as [string, string, string][] };
	const cells = (cm: string) => `<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"${cm}><f t="array" ref="C1:C2">_xlfn._xlws.SORT(A1:A2)</f><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>2</v></c></row></sheetData>`;
	const { xml } = await cut(await smallBook({ S: cells(' cm="1"') }, meta), { sheet: "S", from: rect(1, 3, 2, 3), toSheet: "S", row: 4, col: 5 });
	const sheet = await xml("xl/worksheets/sheet1.xml");
	assert.match(sheet, /<c r="E4"[^>]*><f[^>]*ref="E4:E5"[^>]*>[^<]*SORT\(A1:A2\)<\/f><v>1<\/v><\/c>/);
	assert.match(sheet, /<c r="E5"[^>]*><v>2<\/v><\/c>/);
	await assert.rejects(cut(await smallBook({ S: cells("") }), { sheet: "S", from: rect(1, 3, 2, 3), toSheet: "S", row: 4, col: 5 }), /array formula/);
});
