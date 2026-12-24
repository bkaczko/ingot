// Formulas whose results fill several cells: how far they reach follows what they come to, as in Excel.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { Calculator, isOwnError, resultEdits } from "../src/calc";
import { filteredSubtotals } from "../src/file-formula";
import { odsToXlsx } from "../src/ods";
import { shiftStructure } from "../src/structure";
import { readWorkbook } from "../src/xlsx";
import type { Workbook } from "../src/xlsx";
import { SPILLS, applyEdits } from "../src/xlsx-write";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const META = { parts: { "xl/metadata.xml": '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="1"><metadataType name="XLDAPR"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>' }, wbRels: [["rId8", "sheetMetadata", "metadata.xml"]] as [string, string, string][] };
const xml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string");
const book = (cells: Record<string, { value: unknown; formula?: string; spill?: string; dynamic?: boolean }>): Workbook => ({ names: [], sheets: [{ name: "S", rows: 9, cols: 9, cells: new Map(Object.entries(cells).map(([k, c]) => [k, { text: "", ...c.spill ? { dynamic: true } : {}, ...c }])) }] }) as unknown as Workbook;
const cellsOf = async (b: Uint8Array) => Object.fromEntries([...(await readWorkbook(b, parseXml)).sheets[0]!.cells].map(([k, c]) => [k, c.spill ? [c.value, c.spill] : c.value]));

test("the engine says which cells a formula fills, and when that changes", () => {
	const c = new Calculator(book({ A1: { value: 3 }, A2: { value: 1 }, C1: { value: 1, formula: "_xlfn._xlws.SORT(A1:A2)", spill: "C1:C2" }, C2: { value: 3 } }));
	assert.deepEqual(c.arrays(), []);
	c.setMany("S", [{ ref: "E1", input: "=FILTER(A1:A2,A1:A2>0)" }]);
	assert.deepEqual(c.arrays(), [{ sheet: "S", ref: "E1", values: [[3], [1]], trusted: true }]);
	assert.deepEqual(c.arrays(), []);
	c.setMany("S", [{ ref: "A2", input: "-1" }]);
	assert.deepEqual(c.arrays(), [{ sheet: "S", ref: "E1", values: [[3]], trusted: true }]);
	assert.deepEqual(c.changedFormulaCells().map((x) => `${x.ref}=${x.value}`), ["C1=-1"]);
	c.setMany("S", [{ ref: "C2", input: "5" }]);
	assert.deepEqual(c.arrays().map((a) => [a.ref, a.values]), [["C1", [["#SPILL!"]]]]);
	c.free();
	// One Excel has filling other cells than IronCalc is left to Excel.
	const odd = new Calculator(book({ A1: { value: 3 }, A2: { value: 1 }, C1: { value: 1, formula: "_xlfn._xlws.SORT(A1:A2)", spill: "C1:C3" }, C2: { value: 3 }, C3: { value: 9 } }));
	assert.deepEqual(odd.arrays().map((a) => a.trusted), [false]);
	odd.free();
});

test("results are saved in the cells a formula fills, and leave those it no longer does", async () => {
	const start = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>3</v></c><c r="C1" cm="1"><f t="array" ref="C1:D2">_xlfn.SEQUENCE(A1)</f><v>1</v></c><c r="D1"><v>8</v></c></row><row r="2"><c r="C2"><v>2</v></c><c r="D2"><v>9</v></c></row></sheetData>' }, META);
	const grown = await applyEdits(start, [], parseXml, serialize, { arrays: [{ sheet: "S", ref: "C1", values: [[1], ["#N/A"], [true], ["x"]] }] });
	assert.deepEqual(await cellsOf(grown), { A1: 3, C1: [1, "C1:C4"], C2: "#N/A", C3: true, C4: "x" });
	assert.match(await xml(grown), /<c r="C2" t="e"><v>#N\/A<\/v><\/c>/);
	assert.deepEqual(await cellsOf(await applyEdits(grown, [], parseXml, serialize, { arrays: [{ sheet: "S", ref: "C1", values: [[1]] }] })), { A1: 3, C1: [1, "C1"] });
	// Not over a cell with something in it, one just typed, or for an old array formula.
	const typed = await applyEdits(start, [{ sheet: "S", ref: "C3", value: 7 }], parseXml, serialize, { arrays: [{ sheet: "S", ref: "C1", values: [[1], [2], [3]] }] });
	assert.deepEqual(await cellsOf(typed), { A1: 3, C1: ["#SPILL!", "C1"], C3: 7 });
	const old = await smallBook({ S: '<sheetData><row r="1"><c r="C1"><f t="array" ref="C1:C2">A1:A2</f><v>1</v></c></row><row r="2"><c r="C2"><v>2</v></c></row></sheetData>' });
	assert.deepEqual(await cellsOf(await applyEdits(old, [], parseXml, serialize, { arrays: [{ sheet: "S", ref: "C1", values: [[1]] }] })), { C1: [1, "C1:C2"], C2: 2 });
});

test("all of an old array formula can be cleared or typed over at once, but not part of it", async () => {
	const start = await smallBook({ S: '<sheetData><row r="1"><c r="C1"><f t="array" ref="C1:C2">A1:A2</f><v>1</v></c></row><row r="2"><c r="C2"><v>2</v></c></row></sheetData>' });
	assert.deepEqual(await cellsOf(await applyEdits(start, [{ sheet: "S", ref: "C1", value: null }, { sheet: "S", ref: "C2", value: 5 }], parseXml, serialize)), { C2: 5 });
	await assert.rejects(applyEdits(start, [{ sheet: "S", ref: "C1", value: null }], parseXml, serialize), /array formula/);
});

test("a range worked on before it's summed is saved as a dynamic array; errors that are Excel's own are kept", () => {
	for (const f of ['SUM((A1:A9="x")*B1:B9)', "MAX(LEN(A1:A9))", "SUM(A1:A9*2)", "MATCH(1,(A1:A9=1)*(B1:B9=2),0)", 'SUM(--(A1:A9="x"))']) assert.ok(SPILLS.test(f), f);
	for (const f of ["SUM(A1:A9)*2", 'SUMPRODUCT((A1:A9="x")*B1:B9)', "SUM(A1:A9,B1:B9)", 'COUNTIF(A1:A9,">"&B1)', "SUM(A1:A9)/COUNT(A1:A9)", 'LOOKUP(2,1/(A1:A9="x"),B1:B9)']) assert.ok(!SPILLS.test(f), f);
	assert.ok(isOwnError("SEQUENCE(3)", "#SPILL!") && isOwnError("FILTER(A1:A2,A1:A2>5)", "#CALC!") && !isOwnError("LAMBDA(x,x)", "#CALC!"));
});

test("SUBTOTAL(9) leaves out what a filter hides but counts rows hidden by hand", () => {
	const out = (f: string) => filteredSubtotals(f, () => false, (s) => (s === "" ? [3, 6] : s === "my s" ? [2] : []));
	assert.equal(out("SUBTOTAL(9,A2:A8)"), "SUBTOTAL(9,A2:A2,A4:A5,A7:A8)");
	assert.equal(out("SUBTOTAL(9,$A$3:$B$4,C9:C10)+A2:A8"), "SUBTOTAL(9,$A$4:$B$4,C9:C10)+A2:A8");
	assert.equal(out("SUBTOTAL(1,'My s'!A1:A4)"), "SUBTOTAL(1,'My s'!A1:A1,'My s'!A3:A4)");
	assert.equal(out("SUBTOTAL(109,A2:A8)"), "SUBTOTAL(109,A2:A8)");
});

test("new rows and columns look like the ones before them, and like a table's rows under its headings", async () => {
	const s = '<cols><col min="2" max="2" width="20" style="3"/></cols><sheetData><row r="1" s="2" customFormat="1"><c r="A1" s="1"><v>1</v></c><c r="C1" s="4"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row></sheetData>';
	const start = await smallBook({ S: s });
	const rows = await xml(await shiftStructure(start, { sheet: "S", axis: "row", at: 2, count: 2 }, parseXml, serialize));
	assert.match(rows, /<row r="2" s="2" customFormat="1"><c r="A2" s="1"\/><c r="C2" s="4"\/><\/row><row r="3" s="2" customFormat="1"><c r="A3" s="1"\/><c r="C3" s="4"\/><\/row><row r="4"><c r="A4">/);
	const cols = await xml(await shiftStructure(start, { sheet: "S", axis: "col", at: 3, count: 2 }, parseXml, serialize));
	assert.match(cols, /<cols><col min="2" max="2" width="20" style="3"\/><col min="3" max="4" width="20" style="3"\/><\/cols>/);
	assert.match(await xml(await shiftStructure(start, { sheet: "S", axis: "col", at: 2, count: 1 }, parseXml, serialize)), /<c r="A1" s="1"><v>1<\/v><\/c><c r="B1" s="1"\/><c r="D1" s="4">/);
	assert.doesNotMatch(await xml(await shiftStructure(start, { sheet: "S", axis: "row", at: 2, count: 1 }, parseXml, serialize, { formats: false })), /<row r="2"/);
	assert.doesNotMatch(await xml(await shiftStructure(start, { sheet: "S", axis: "row", at: 1, count: 1 }, parseXml, serialize)), /<row r="1"/);
});

test("BAHTTEXT reads an amount out in Thai, and an XNPV short of an argument doesn't stop the rest", () => {
	const c = new Calculator(book({ A1: { value: 21 } }));
	const value = (f: string) => {
		c.setMany("S", [{ ref: "F1", input: `=${f}` }]);
		return c.value("S", "F1");
	};
	assert.equal(value("BAHTTEXT(1234)"), "หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน");
	assert.equal(value('"("&BAHTTEXT(A1)&")"'), "(ยี่สิบเอ็ดบาทถ้วน)");
	assert.equal(value("BAHTTEXT(-5.5)"), "ลบห้าบาทห้าสิบสตางค์");
	assert.equal(value("BAHTTEXT(1000001)"), "หนึ่งล้านเอ็ดบาทถ้วน");
	assert.equal(value("BAHTTEXT(0)"), "ศูนย์บาทถ้วน");
	for (const f of ["XNPV(1,1)", "XNPV(0,{1,2;3,4})"]) assert.match(String(value(f)), /^#/);
	assert.equal(value("A1*2"), 42);
	c.free();
});

test("rows or columns that hold a whole table can be deleted; what read it is #REF!", async () => {
	const start = await smallBook({ S: `${rowsXml({ 1: { A: "Qty", D: 5 }, 2: { A: 1 }, 3: { A: 2 }, 5: { D: ["SUM(Sales[Qty])", 3] } })}${TABLE_PART}` }, salesTable("A1:A3", ["Qty"]));
	const rows = await shiftStructure(start, { sheet: "S", axis: "row", at: 1, count: -3 }, parseXml, serialize, { tables: true });
	const wb = await readWorkbook(rows, parseXml);
	assert.deepEqual([wb.tables?.length ?? 0, wb.sheets[0]!.cells.get("D2")?.formula], [0, "SUM('S'!#REF!)"]);
	const cols = await readWorkbook(await shiftStructure(start, { sheet: "S", axis: "col", at: 1, count: -1 }, parseXml, serialize, { tables: true }), parseXml);
	assert.deepEqual([cols.tables?.length ?? 0, cols.sheets[0]!.cells.get("C5")?.formula], [0, "SUM('S'!#REF!)"]);
	const cells = await readWorkbook(await shiftStructure(start, { sheet: "S", axis: "row", at: 1, count: -3, band: [1, 1] }, parseXml, serialize, { tables: true }), parseXml);
	assert.deepEqual([cells.tables?.length ?? 0, cells.sheets[0]!.cells.get("D1")?.value], [0, 5]);
	await assert.rejects(shiftStructure(start, { sheet: "S", axis: "row", at: 1, count: -2 }, parseXml, serialize, { tables: true }), /header row/);
});

test("results that would run into merged cells or a table are #SPILL!, until there's room", () => {
	const wb = book({ A1: { value: 3 } });
	wb.sheets[0]!.merges = [{ r1: 3, c1: 3, r2: 3, c2: 4 }];
	const c = new Calculator(wb);
	c.setMany("S", [{ ref: "C1", input: "=SEQUENCE(A1)" }]);
	assert.deepEqual(c.arrays().map((a) => [a.values, a.trusted]), [[[["#SPILL!"]], true]]);
	c.setMany("S", [{ ref: "A1", input: "2" }]);
	assert.deepEqual(c.arrays().map((a) => a.values), [[[1], [2]]]);
	c.setMany("S", [{ ref: "A1", input: "3" }]);
	assert.deepEqual(c.arrays().map((a) => a.values), [[["#SPILL!"]]]);
	assert.deepEqual(c.arrays(), []);
	// Too many to save: said once.
	c.setMany("S", [{ ref: "F1", input: "=SEQUENCE(20001)" }]);
	assert.deepEqual(c.arrays().map((a) => [a.ref, a.big]), [["F1", true]]);
	assert.deepEqual(c.arrays(), []);
	c.free();
});

test("of two array formulas in each other's way, the one the file has as blocked stays blocked", () => {
	const c = new Calculator(book({ A1: { value: 1 }, A2: { value: 4 }, A3: { value: 3 }, E2: { value: "#SPILL!", formula: "A1:A3*2", spill: "E2" }, C4: { value: 1, formula: "_xlfn.SEQUENCE(1,A2)", spill: "C4:F4" }, D4: { value: 2 }, E4: { value: 3 }, F4: { value: 4 } }));
	c.setMany("S", [{ ref: "A2", input: "3" }]);
	assert.deepEqual(c.arrays().map((a) => [a.ref, a.values, a.trusted]), [["C4", [[1, 2, 3]], true]]);
	assert.equal(c.value("S", "E2"), "#SPILL!");
	c.free();
});

test("a formula that becomes blocked or finds nothing is saved with Excel's error", () => {
	const wb = book({ C1: { value: 8, formula: "_xlfn._xlws.FILTER(A1:A2,A1:A2>5)", spill: "C1" }, D1: { value: 2, formula: "_xlfn.LAMBDA(_xlpm.x,_xlpm.x)" } });
	const got = (ref: string, value: string) => resultEdits([{ sheet: "S", ref, value, trusted: true }], wb, () => false).edits.map((e) => e.value);
	assert.deepEqual([got("C1", "#CALC!"), got("C1", "#SPILL!"), got("D1", "#CALC!")], [["#CALC!"], ["#SPILL!"], []]);
});

test("one formula's results can take the cells another leaves in the same save", async () => {
	const start = await smallBook({ S: '<sheetData><row r="1"><c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn.SEQUENCE(5-D1)</f><v>1</v></c><c r="D1"><v>1</v></c></row><row r="2"><c r="C2"><v>2</v></c></row><row r="3"><c r="A3" cm="1"><f t="array" ref="A3:C3">_xlfn.SEQUENCE(1,D1)</f><v>1</v></c><c r="B3"><v>2</v></c><c r="C3"><v>3</v></c></row></sheetData>' }, META);
	const b = await applyEdits(start, [], parseXml, serialize, { arrays: [{ sheet: "S", ref: "C1", values: [[1], [2], [3], [4]] }, { sheet: "S", ref: "A3", values: [[1]] }] });
	assert.deepEqual(await cellsOf(b), { C1: [1, "C1:C4"], D1: 1, C2: 2, A3: [1, "A3"], C3: 3, C4: 4 });
});

test("shifting only some of the cells a formula fills moves the formula's own cell and empties its results", async () => {
	const at = (ref: string) => smallBook({ S: `<sheetData><row r="1"><c r="F1" cm="1"><f t="array" ref="${ref}">_xlfn.SEQUENCE(3)</f><v>1</v></c></row><row r="2"><c r="F2"><v>2</v></c></row><row r="3"><c r="F3"><v>3</v></c></row></sheetData>` }, META);
	const shifted = async (at0: number, count: number, band: [number, number]) => cellsOf(await shiftStructure(await at("F1:F3"), { sheet: "S", axis: "col", at: at0, count, band }, parseXml, serialize));
	assert.deepEqual(await shifted(3, 1, [1, 1]), { G1: [1, "G1"] });
	assert.deepEqual(await shifted(3, 1, [2, 2]), { F1: [1, "F1"] });
	assert.deepEqual(await shifted(3, -1, [2, 3]), { F1: [1, "F1"] });
	assert.deepEqual(await shifted(3, 1, [1, 3]), { G1: [1, "G1:G3"], G2: 2, G3: 3 });
});

test("a table's columns and named ranges count as ranges", () => {
	const named = (n: string) => n === "Qty";
	for (const f of ["SUM(Sales[Qty]*Sales[P])", "MAX(LEN(Sales[Item]))", "Sales[Qty]*2", "SUM(Qty*2)", "MAX(ABS(Qty))", "Sales[[Qty]:[P]]"]) assert.ok(SPILLS.test(f, named), f);
	for (const f of ["SUM(Sales[Qty])", "Sales[@Qty]*2", "Sales[[#This Row],[Qty]]*2", "SUM(Qty)", "Sales[[#Headers],[Qty]]", "'Qty'!A1*2", "Qty2*2", '"Qty"&A1', "[1]Sheet1!A1*2"]) assert.ok(!SPILLS.test(f, named), f);
});

test("SUBTOTAL(9) with whole columns, single cells, everything filtered out, and cells it can't tell", () => {
	const out = (f: string, unsure = true) => filteredSubtotals(f, () => false, () => [3, 6], unsure);
	assert.equal(out("SUBTOTAL(9,A:A)"), "SUBTOTAL(9,A1:A2,A4:A5,A7:A1048576)");
	assert.equal(out("SUBTOTAL(9,A2,A3)"), "SUBTOTAL(9,A2,XFD1048576)");
	assert.equal(out("SUBTOTAL(9,$A$3:$A$3)"), "SUBTOTAL(9,XFD1048576)");
	assert.equal(out("SUBTOTAL(9,OFFSET(A2,0,0,4))+1"), "INGOT.UNKNOWN(SUBTOTAL(9,OFFSET(A2,0,0,4))+1)");
	assert.equal(out("SUBTOTAL(9,Qty)"), "INGOT.UNKNOWN(SUBTOTAL(9,Qty))");
	assert.equal(out("SUBTOTAL(9,Qty)", false), "SUBTOTAL(9,Qty)");
});

test("an .ods file's array formula keeps the cells it fills", async () => {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet");
	zip.file("content.xml", '<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell table:formula="of:=[.C1:.C2]*2" table:number-matrix-rows-spanned="2" table:number-matrix-columns-spanned="1" office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>');
	const x = await odsToXlsx(await zip.generateAsync({ type: "uint8array" }), parseXml);
	assert.deepEqual(await cellsOf(x), { A1: [2, "A1:A2"], A2: 4 });
	const z = await JSZip.loadAsync(x);
	assert.match(await xml(x), /<c r="A1"[^>]* cm="1"/);
	assert.match(await z.file("xl/_rels/workbook.xml.rels")!.async("string"), /sheetMetadata" Target="metadata.xml"/);
	assert.match(await z.file("[Content_Types].xml")!.async("string"), /\/xl\/metadata.xml/);
});

test("an old array formula keeps its range when its result changes size, and a dynamic one doesn't", async () => {
	const sheet = (cm: string, f = "IF(A1&gt;1,5,A1:A3)") => ({ S: `<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="C1"${cm}><f t="array" ref="C1:C3">${f}</f><v>1</v></c><c r="E1"><f>SUM(C1:C3)</f><v>6</v></c></row><row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c><c r="C3"><v>3</v></c></row></sheetData>` });
	const after = async (cm: string, a1: string, f?: string) => {
		const wb = await readWorkbook(await smallBook(sheet(cm, f), META), parseXml), c = new Calculator(wb);
		assert.equal(wb.sheets[0]!.cells.get("C1")!.dynamic, cm ? true : undefined);
		c.set("S", "A1", a1);
		const got = [["C1", "C2", "C3", "E1"].map((r) => c.value("S", r)), c.arrays().length];
		c.free();
		return got;
	};
	assert.deepEqual(await after("", "7"), [[5, 5, 5, 15], 0]);
	const text = new Calculator(await readWorkbook(await smallBook(sheet(""), META), parseXml));
	text.set("S", "G1", "=FORMULATEXT(C1)");
	assert.equal(text.value("S", "G1"), "{=IF(A1>1,5,A1:A3)}");
	text.free();
	assert.deepEqual(await after(' cm="1"', "7"), [[5, null, null, 5], 1]);
	assert.deepEqual(await after("", "9", "_xlfn._xlws.FILTER(A1:A3,A1:A3&lt;4)"), [[2, 3, "#N/A", "#N/A"], 0]);
	// In one cell it shows its first result, whatever is below it; one IronCalc has otherwise than the file isn't trusted.
	const one = new Calculator(book({ A1: { value: 1 }, A2: { value: 2 }, C1: { value: 2, formula: "A1:A2*2", spill: "C1", dynamic: false }, D1: { value: 2, formula: "A1:A2*2", spill: "D1", dynamic: false }, D2: { value: 8 }, F1: { value: 9, formula: "A1:A2", spill: "F1:F2", dynamic: false }, F2: { value: 2 } }));
	one.set("S", "A1", "4");
	assert.deepEqual(["C1", "C2", "D1", "D2"].map((r) => one.value("S", r)), [8, null, 8, 8]);
	assert.deepEqual(one.results().map((x) => [x.ref, x.trusted]).sort(), [["C1", true], ["D1", true], ["F1", false], ["F2", true]]);
	one.free();
});
