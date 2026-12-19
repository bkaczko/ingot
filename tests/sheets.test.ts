import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { SheetChange, SheetError, badSheetName, changeSheets, newSheetName, sheetPrefix } from "../src/sheets";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const budget = () => new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
const change = (bytes: Uint8Array, c: SheetChange) => changeSheets(bytes, c, parseXml, serialize);
const part = async (bytes: Uint8Array, name: string) => (await JSZip.loadAsync(bytes)).file(name)?.async("string") ?? null;
/** The fixture with more in its workbook part: sheet-scoped names, a 3-D formula and a link to a place. */
async function richer(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(budget());
	const wb = (await zip.file("xl/workbook.xml")!.async("string")).replace("<definedNames />", `<definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">'Net Worth'!$A$1:$B$3</definedName><definedName name="Total">Budget!$D$5</definedName></definedNames>`);
	zip.file("xl/workbook.xml", wb);
	const s2 = (await zip.file("xl/worksheets/sheet2.xml")!.async("string")).replace("</sheetData>", `<row r="9"><c r="A9"><f>SUM('Budget:Net Worth'!A1)</f><v>0</v></c></row></sheetData><hyperlinks><hyperlink ref="A9" location="Budget!A1"/></hyperlinks>`);
	zip.file("xl/worksheets/sheet2.xml", s2);
	return zip.generateAsync({ type: "uint8array" });
}

test("sheet names: Excel's rules, quoting, and the next free name", () => {
	assert.equal(badSheetName("Q1", ["Budget"]), null);
	assert.match(badSheetName("budget", ["Budget"])!, /already/);
	assert.match(badSheetName("a/b", [])!, /can't have/);
	assert.match(badSheetName("x".repeat(32), [])!, /31/);
	assert.match(badSheetName("'quoted", [])!, /apostrophe/);
	assert.match(badSheetName(" ", [])!, /needs a name/);
	assert.equal(sheetPrefix("Budget"), "Budget!");
	assert.equal(sheetPrefix("Net Worth"), "'Net Worth'!");
	assert.equal(sheetPrefix("A1"), "'A1'!");
	assert.equal(sheetPrefix("R2C3"), "'R2C3'!");
	assert.equal(sheetPrefix("Bob's"), "'Bob''s'!");
	assert.equal(sheetPrefix("2024"), "'2024'!");
	assert.equal(newSheetName(["Sheet1", "Sheet3"]), "Sheet4");
	assert.equal(newSheetName(["Budget", "Net Worth"]), "Sheet3");
});

test("renaming a sheet renames every reference to it", async () => {
	const out = await change(await richer(), { kind: "rename", sheet: "Budget", name: "Q1 Budget" });
	const wb = await readWorkbook(out, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Q1 Budget", "Net Worth"]);
	const s2 = (await part(out, "xl/worksheets/sheet2.xml"))!;
	assert.match(s2, /SUM\('Q1 Budget'!D2:D4\)/);
	assert.match(s2, /SUM\('Q1 Budget:Net Worth'!A1\)/);
	assert.match(s2, /location="'Q1 Budget'!A1"/);
	assert.match((await part(out, "xl/charts/chart1.xml"))!, /'Q1 Budget'!\$B\$2:\$B\$4/);
	assert.match((await part(out, "xl/workbook.xml"))!, /name="Total">'Q1 Budget'!\$D\$5</);
	await assert.rejects(change(out, { kind: "rename", sheet: "Net Worth", name: "q1 budget" }), SheetError);
});

test("adding a sheet puts an empty one after the current sheet and selects it", async () => {
	const out = await change(await richer(), { kind: "add", name: "Sheet3", after: "Budget" });
	const wb = await readWorkbook(out, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Budget", "Sheet3", "Net Worth"]);
	assert.equal(wb.sheets[1]!.cells.size, 0);
	const book = (await part(out, "xl/workbook.xml"))!;
	assert.match(book, /activeTab="1"/);
	// Net Worth's print area is still its own: its index moved from 1 to 2.
	assert.match(book, /localSheetId="2">'Net Worth'/);
	assert.match(book, /name="Sheet3" sheetId="3"/);
	assert.match((await part(out, "[Content_Types].xml"))!, /PartName="\/xl\/worksheets\/sheet3\.xml"/);
	assert.match((await part(out, "xl/worksheets/sheet3.xml"))!, /tabSelected="1"/);
	await assert.rejects(change(out, { kind: "add", name: "budget", after: "Budget" }), SheetError);
});

test("deleting a sheet turns references to it into #REF! and drops what only it used", async () => {
	const out = await change(await richer(), { kind: "delete", sheet: "Budget" });
	const wb = await readWorkbook(out, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Net Worth"]);
	const s2 = (await part(out, "xl/worksheets/sheet2.xml"))!;
	assert.match(s2, /<f>SUM\(#REF!\)<\/f>/);
	assert.match(s2, /t="e"[^>]*>(?:<f>SUM\(#REF!\)<\/f>)<v>#REF!<\/v>|<c[^>]*t="e"[^>]*><f>SUM\(#REF!\)/);
	// A 3-D run that started on it now starts on the next sheet: here only Net Worth is left.
	assert.match(s2, /SUM\('Net Worth'!A1\)/);
	const zip = await JSZip.loadAsync(out);
	for (const gone of ["xl/worksheets/sheet1.xml", "xl/drawings/drawing1.xml", "xl/charts/chart1.xml", "xl/comments/comment1.xml", "xl/worksheets/_rels/sheet1.xml.rels"]) assert.equal(zip.file(gone), null, gone);
	const types = (await part(out, "[Content_Types].xml"))!;
	assert.doesNotMatch(types, /sheet1\.xml|chart1\.xml|drawing1\.xml/);
	const book = (await part(out, "xl/workbook.xml"))!;
	assert.match(book, /localSheetId="0">'Net Worth'/);
	assert.match(book, /name="Total">#REF!</);
	await assert.rejects(change(out, { kind: "delete", sheet: "Net Worth" }), /at least one visible sheet/);
});

test("moving a sheet keeps sheet-scoped names with their sheet", async () => {
	const out = await change(await richer(), { kind: "move", sheet: "Net Worth", to: 0 });
	const wb = await readWorkbook(out, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Net Worth", "Budget"]);
	const book = (await part(out, "xl/workbook.xml"))!;
	assert.match(book, /localSheetId="0">'Net Worth'/);
	assert.match(book, /activeTab="1"/);
});

test("hiding and unhiding a sheet; the last visible one stays", async () => {
	const hidden = await change(budget(), { kind: "hide", sheet: "Budget" });
	let wb = await readWorkbook(hidden, parseXml);
	assert.equal(wb.sheets[0]!.hidden, true);
	assert.match((await part(hidden, "xl/workbook.xml"))!, /activeTab="1"/);
	await assert.rejects(change(hidden, { kind: "hide", sheet: "Net Worth" }), /at least one visible sheet/);
	wb = await readWorkbook(await change(hidden, { kind: "unhide", sheet: "Budget" }), parseXml);
	assert.ok(!wb.sheets[0]!.hidden);
});

test("a workbook whose structure is protected keeps its sheets", async () => {
	const zip = await JSZip.loadAsync(budget());
	zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml")!.async("string")).replace("<workbookProtection />", `<workbookProtection lockStructure="1"/>`));
	const locked = await zip.generateAsync({ type: "uint8array" });
	await assert.rejects(change(locked, { kind: "rename", sheet: "Budget", name: "B" }), /protected/);
});
