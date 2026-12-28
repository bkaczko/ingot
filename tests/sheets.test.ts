import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { SheetChange, SheetError, badSheetName, changeSheets, newSheetName, sheetPrefix } from "../src/sheets";
import { readWorkbook } from "../src/xlsx";
import { refreshPivots } from "../src/pivot-refresh";
import { NS, chain, linkedBook, linkedRefs, rowsXml, smallBook } from "./small-book";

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

test("deleting a sheet with a table: formulas that read the table by name become #REF!, and the table goes", async () => {
	const { addTable } = await import("../src/rules");
	const { applyEdits } = await import("../src/xlsx-write");
	const made = await addTable(budget(), "Budget", { r1: 1, c1: 1, r2: 4, c2: 3 }, ["Category", "Jan", "Feb"], parseXml, serialize);
	const data = await applyEdits(made.bytes, [
		{ sheet: "Net Worth", ref: "D1", value: null, formula: `SUM(${made.name}[Jan])` },
		{ sheet: "Net Worth", ref: "D2", value: null, formula: `ROWS(${made.name})+1` },
		{ sheet: "Net Worth", ref: "D3", value: null, formula: `"${made.name}[Jan]"` },
	], parseXml, serialize);
	const out = await change(data, { kind: "delete", sheet: "Budget" });
	const s = (await readWorkbook(out, parseXml)).sheets.find((x) => x.name === "Net Worth")!;
	assert.deepEqual(["D1", "D2", "D3"].map((r) => s.cells.get(r)?.formula), ["SUM(#REF!)", "ROWS(#REF!)+1", `"${made.name}[Jan]"`]);
	assert.equal(s.cells.get("D1")?.value, "#REF!");
	// Saved without the leading =, as Excel keeps formulas.
	assert.doesNotMatch((await part(out, "xl/worksheets/sheet2.xml"))!, /<f>=/);
	const zip = await JSZip.loadAsync(out);
	assert.equal(Object.keys(zip.files).some((n) => n.startsWith("xl/tables/") && !zip.files[n]!.dir), false);
	assert.doesNotMatch(await zip.file("[Content_Types].xml")!.async("string"), /tables\/table/);
});

test("deleting a sheet with a table slicer drops the slicer's cache too", async () => {
	const { tableSlicerBook } = await import("./slicer-book");
	const two = await change(await tableSlicerBook(), { kind: "add", name: "Other", after: "S" });
	const out = await change(two, { kind: "delete", sheet: "S" });
	const zip = await JSZip.loadAsync(out);
	assert.deepEqual(Object.keys(zip.files).filter((n) => /slicer|tables\//.test(n) && !zip.files[n]!.dir), []);
	assert.doesNotMatch(await zip.file("xl/_rels/workbook.xml.rels")!.async("string"), /slicerCache/);
});

test("deleting a sheet with pivot tables: they go, with their slicers, and the cache once no pivot table uses it", async () => {
	const slicer = () => new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	// Pie Charts has PivotTable2 and PivotTable3 and both slicers; PivotTable4 on Game Progression shares their cache.
	let out = await change(slicer(), { kind: "delete", sheet: "Pie Charts" });
	let zip = await JSZip.loadAsync(out);
	const files = () => Object.keys(zip.files).filter((n) => /pivot|slicer/i.test(n) && !zip.files[n]!.dir).sort();
	assert.deepEqual(files(), ["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", "xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotCache/pivotCacheRecords1.xml", "xl/pivotTables/_rels/pivotTable3.xml.rels", "xl/pivotTables/pivotTable3.xml"]);
	let wb = await zip.file("xl/workbook.xml")!.async("string");
	assert.match(wb, /<pivotCaches><pivotCache cacheId="137" r:id="rId4"\/><\/pivotCaches>/);
	assert.doesNotMatch(wb, /slicerCache|Slicer_Team/);
	assert.doesNotMatch(await zip.file("[Content_Types].xml")!.async("string"), /slicer|pivotTable[12]/i);
	// The other sheet's pivot table still refreshes.
	assert.deepEqual((await refreshPivots(out, parseXml, serialize, { fromCache: true })).report.skipped, []);
	// Then the last one: the cache, its records and the workbook's list of caches go too.
	out = await change(out, { kind: "delete", sheet: "Game Progression " });
	zip = await JSZip.loadAsync(out);
	assert.deepEqual(files(), []);
	wb = await zip.file("xl/workbook.xml")!.async("string");
	assert.doesNotMatch(wb, /pivotCache/);
	assert.doesNotMatch(await zip.file("xl/_rels/workbook.xml.rels")!.async("string"), /pivotCache/);
	assert.doesNotMatch(await zip.file("[Content_Types].xml")!.async("string"), /pivot/i);
});

test("deleting the sheet a slicer's pivot table is on removes that slicer from the sheet it's shown on", async () => {
	// Slicer_Team made to filter PivotTable4 on Game Progression (sheetId 4) rather than a table on Pie Charts.
	const zip0 = await JSZip.loadAsync(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	zip0.file("xl/slicerCaches/slicerCache1.xml", (await zip0.file("xl/slicerCaches/slicerCache1.xml")!.async("string")).replace('<pivotTable tabId="3" name="PivotTable2"/>', '<pivotTable tabId="4" name="PivotTable4"/>'));
	const out = await change(await zip0.generateAsync({ type: "uint8array" }), { kind: "delete", sheet: "Game Progression " });
	const zip = await JSZip.loadAsync(out);
	assert.equal(zip.file("xl/slicerCaches/slicerCache1.xml"), null);
	assert.ok(zip.file("xl/slicerCaches/slicerCache2.xml"));
	assert.doesNotMatch(await zip.file("xl/slicers/slicer1.xml")!.async("string"), /cache="Slicer_Team"/);
	assert.match(await zip.file("xl/slicers/slicer1.xml")!.async("string"), /cache="Slicer_Team1"/);
	const drawing = await zip.file("xl/drawings/drawing1.xml")!.async("string");
	assert.doesNotMatch(drawing, /name="Team"\//);
	assert.match(drawing, /name="Team 1"\//);
	assert.doesNotMatch(await zip.file("xl/workbook.xml")!.async("string"), /"Slicer_Team"/);
	// The pivot cache stays: Pie Charts' pivot tables use it.
	assert.match(await zip.file("xl/workbook.xml")!.async("string"), /<pivotCache cacheId="137"/);
});

test("deleting the sheet a pivot table reads keeps the pivot table and its values; Refresh then leaves it", async () => {
	const { salesPivot } = await import("./pivot-book");
	const made = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
	const out = await change(made.bytes, { kind: "delete", sheet: "Net Worth" });
	const zip = await JSZip.loadAsync(out);
	const cache = await zip.file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
	// Not refreshed on opening, which would fail: its source isn't there.
	assert.doesNotMatch(cache, /refreshOnLoad/);
	assert.ok(zip.file("xl/pivotTables/pivotTable1.xml"));
	const s = (await readWorkbook(out, parseXml)).sheets.find((x) => x.name === made.sheet)!;
	assert.equal(s.cells.get("B7")?.value, 31);
	const { report } = await refreshPivots(out, parseXml, serialize);
	assert.deepEqual([report.changed, report.skipped], [0, ["PivotTable1: the sheet it reads, Net Worth, isn't in the workbook. Change its source in Excel"]]);
});

test("deleting a sheet drops the calculation chain, which names its cells", async () => {
	const book = await smallBook({ A: rowsXml({ 1: { A: ["1+0", 1] } }), B: rowsXml({ 1: { A: ["2+0", 2] } }) }, chain('<c r="A1" i="2"/><c r="A1" i="1"/>'));
	const out = await change(book, { kind: "delete", sheet: "B" });
	assert.equal(await part(out, "xl/calcChain.xml"), null);
	assert.doesNotMatch((await part(out, "[Content_Types].xml"))! + (await part(out, "xl/_rels/workbook.xml.rels"))!, /calcChain/);
});

test("renaming a sheet: scale ends, text boxes, form controls and filtered charts follow", async () => {
	assert.deepEqual(await linkedRefs(await change(await linkedBook(), { kind: "rename", sheet: "S", name: "New" })), { bar: "New!$A$5", scenario: "A5", textBox: "New!$A$5", control: "New!$A$5", vml: "New!$A$5", chart: "New!$A$1:$A$5" });
});

test("a lost reference stops naming its sheet once that's renamed or deleted", async () => {
	const book = await smallBook({ Data: "<sheetData/>", Rep: rowsXml({ 1: { A: ["Data!#REF!+Other!#REF!+LEN(\"Data!#REF!\")", 1] } }) }, { wb: "<definedNames><definedName name=\"N\">Data!#REF!</definedName></definedNames>" });
	for (const c of [{ kind: "rename", sheet: "Data", name: "New" }, { kind: "delete", sheet: "Data" }] as const) {
		const out = await change(book, c);
		assert.match((await part(out, "xl/worksheets/sheet2.xml"))!, /<f>#REF!\+Other!#REF!\+LEN\("Data!#REF!"\)<\/f>/);
		assert.match((await part(out, "xl/workbook.xml"))!, /<definedName name="N">#REF!</);
	}
});

test("a pivot table of another workbook's data doesn't follow a sheet here of the same name", async () => {
	const path = "xl/pivotCache/pivotCacheDefinition1.xml";
	const book = await smallBook({ S: "<sheetData/>", T: "<sheetData/>" }, { parts: { [path]: `<pivotCacheDefinition ${NS} refreshOnLoad="1"><cacheSource type="worksheet"><worksheetSource ref="A1:B9" sheet="S" r:id="rId2"/></cacheSource></pivotCacheDefinition>` } });
	assert.match((await part(await change(book, { kind: "rename", sheet: "S", name: "New" }), path))!, /sheet="S"/);
	assert.match((await part(await change(book, { kind: "delete", sheet: "S" }), path))!, /refreshOnLoad="1"/);
});

test("moving a sheet that ends a 3-D run changes the run as Excel does", async () => {
	const names = ["Tot", "Jan", "Feb", "Mar", "Apr"], book = (f: string) => smallBook(Object.fromEntries(names.map((n) => [n, rowsXml({ 1: { A: n === "Tot" ? [f, 0] : 1 } })])));
	for (const [f, sheet, to, now] of [
		["SUM(Jan:Apr!A1)", "Jan", 4, "SUM(Feb:Apr!A1)"], ["SUM(Jan:Apr!A1)", "Apr", 0, "SUM(Jan:Mar!A1)"],
		["SUM(Jan:Apr!A1)", "Jan", 2, "SUM(Jan:Apr!A1)"], ["SUM(Jan:Apr!A1)", "Feb", 4, "SUM(Jan:Apr!A1)"], ["SUM(Feb:Mar!A1)", "Feb", 4, "SUM(Mar!A1)"],
	] as const) {
		const wb = await readWorkbook(await change(await book(f), { kind: "move", sheet, to }), parseXml);
		assert.equal(wb.sheets.find((s) => s.name === "Tot")!.cells.get("A1")?.formula, now, `${f} ${sheet} ${to}`);
	}
});

test("renaming a sheet leaves links into other workbooks, and a new one isn't declared twice", async () => {
	const linked = await smallBook({ Data: `${rowsXml({ 1: { A: 1 } })}<hyperlinks><hyperlink ref="A1" r:id="rId9" location="Data!A1"/></hyperlinks>` });
	assert.match((await part(await change(linked, { kind: "rename", sheet: "Data", name: "New" }), "xl/worksheets/sheet1.xml"))!, /location="Data!A1"/);
	const spare = '<Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>', zip = await JSZip.loadAsync(await smallBook({ Data: rowsXml({ 1: { A: 1 } }) }));
	zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace("</Types>", `${spare}</Types>`));
	const added = (await part(await change(await zip.generateAsync({ type: "uint8array" }), { kind: "add", name: "Two", after: "Data" }), "[Content_Types].xml"))!;
	assert.equal(added.match(/PartName="\/xl\/worksheets\/sheet2\.xml"/g)?.length, 1);
});
