import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { Calculator } from "../src/calc";
import { moveFormula } from "../src/refs";
import { copyExtras, putBlocks } from "../src/copy-extras";
import { setComment } from "../src/comments";
import { fillValues } from "../src/fill";
import { replaceMerges } from "../src/merge";
import { moveCells } from "../src/move-cells";
import { checkAllows, formulaJobs, listChoices, workOutCheck } from "../src/cond";
import type { Validation } from "../src/cond";
import { addCondition, setValidation } from "../src/rules";
import { setHyperlink } from "../src/sheet-props";
import { shiftStructure } from "../src/structure";
import { changeTable } from "../src/table-design";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "./small-book";

const P = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const Z = (n: Node) => new XMLSerializer().serializeToString(n as unknown as Parameters<XMLSerializer["serializeToString"]>[0]);
const part = async (b: Uint8Array, path = "xl/worksheets/sheet1.xml") => (await (await JSZip.loadAsync(b)).file(path)?.async("string")) ?? "";
const A = [{ r1: 1, c1: 1, r2: 2, c2: 1 }];

/** A1:A2 with a rule and a check; A1 with a link and a note; C1 with a check of its own. */
async function dressed(): Promise<Uint8Array> {
	let b = await smallBook({ S: rowsXml({ 1: { A: 1, C: 1 }, 2: { A: 2, C: 2 } }), T: rowsXml({ 3: { B: 1 } }) });
	b = await addCondition(b, "S", A, { kind: "expression", formula: "A1>1" }, { fill: "#92d050" }, P, Z);
	b = await setValidation(b, "S", A, { type: "whole", operator: "greaterThan", formula1: "0", allowBlank: true, arrow: true, errorStyle: "stop" }, P, Z);
	b = await setValidation(b, "S", [{ r1: 1, c1: 3, r2: 1, c2: 3 }], { type: "whole", operator: "lessThan", formula1: "9", allowBlank: true, arrow: true, errorStyle: "stop" }, P, Z);
	b = await setHyperlink(b, "S", "A1", { url: "https://example.com/" }, P, Z);
	return setComment(b, "S", "A1", "mine", P, Z);
}

test("copied cells take their conditional formats, checks, links and notes along, as in Excel", async () => {
	const parts = [{ from: A[0]!, row: 1, col: 3 }];
	let b = await copyExtras(await dressed(), { sheet: "S", toSheet: "S", what: "all", parts }, P, Z);
	let xml = await part(b), s = (await readWorkbook(b, P)).sheets[0]!;
	assert.match(xml, /<conditionalFormatting sqref="A1:A2 C1:C2">/);
	assert.match(xml, /operator="greaterThan"[^>]*sqref="A1:A2 C1:C2"/);
	assert.doesNotMatch(xml, /lessThan/); // C1's own check gives way
	assert.ok(s.hyperlinks?.has("C1") && s.comments?.has("C1") && s.comments.has("A1"));
	// Filling leaves notes behind; Formats takes only the conditional formats.
	b = await copyExtras(await dressed(), { sheet: "S", toSheet: "S", what: "fill", parts }, P, Z);
	s = (await readWorkbook(b, P)).sheets[0]!;
	assert.ok(s.hyperlinks?.has("C1") && !s.comments?.has("C1"));
	b = await copyExtras(await dressed(), { sheet: "S", toSheet: "S", what: "formats", parts }, P, Z);
	xml = await part(b);
	assert.match(xml, /<conditionalFormatting sqref="A1:A2 C1:C2">/);
	assert.match(xml, /lessThan/);
	// On another sheet, the rule reads the cells there.
	b = await copyExtras(await dressed(), { sheet: "S", toSheet: "T", what: "all", parts: [{ from: A[0]!, row: 3, col: 2 }] }, P, Z);
	assert.match(await part(b, "xl/worksheets/sheet2.xml"), /<conditionalFormatting sqref="B3:B4">.*<formula>B3&gt;1<\/formula>/);
	assert.ok((await readWorkbook(b, P)).sheets[1]!.comments?.has("B3"));
	// A plain cell copied over takes the rule and check off.
	b = await copyExtras(await dressed(), { sheet: "T", toSheet: "S", what: "all", parts: [{ from: { r1: 9, c1: 9, r2: 9, c2: 9 }, row: 1, col: 1 }] }, P, Z);
	s = (await readWorkbook(b, P)).sheets[0]!;
	assert.match(await part(b), /<conditionalFormatting sqref="A2">/);
	assert.ok(!s.comments?.has("A1") && !s.hyperlinks?.has("A1"));
});

test("a rule comparing with the cell above goes round the sheet's edge when copied to the first row", async () => {
	const book = (sqref: string, f: string) => smallBook({ S: `${rowsXml({ 7: { A: 7 } })}<conditionalFormatting sqref="${sqref}"><cfRule type="expression" priority="1"><formula>${f}</formula></cfRule></conditionalFormatting>`, T: rowsXml({ 1: { A: 1 } }) });
	const rules = async (b: Uint8Array) => Array.from((await part(b)).matchAll(/sqref="([^"]*)".*?<formula>(.*?)<\/formula>/g)).map((m) => `${m[1]}: ${m[2]}`);
	const paste = async (b: Uint8Array, r: number, c: number, row: number, col: number) => rules(await copyExtras(b, { sheet: "S", toSheet: "S", what: "all", parts: [{ from: { r1: r, c1: c, r2: r, c2: c }, row, col }] }, P, Z));
	assert.deepEqual(await paste(await book("A5:A10", "A5=A4"), 7, 1, 1, 2), ["A5:A10 B1: A1=A1048576"]);
	assert.deepEqual(await paste(await book("A1:A10", "A1=A1048576"), 20, 9, 1, 1), ["A2:A10: A2=A1"]);
	// What can't be written for the new first cell gets a rule of its own, and the old one stays.
	assert.deepEqual(await paste(await book("A5:A10", "COUNT(A3:A5)=3"), 7, 1, 1, 2), ["A5:A10: COUNT(A3:A5)=3", "B1: COUNT(#REF!)=3"]);
});

test("rules pasted on another sheet keep their order, and each copy's data bar an id of its own", async () => {
	const X14 = 'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"', id = "{AAAAAAAA-0000-0000-0000-000000000001}";
	const src = await smallBook({ S: `${rowsXml({ 1: { A: 1 } })}<conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="2"><formula>A1&gt;1</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1:A9"><cfRule type="expression" priority="1" stopIfTrue="1"><formula>A1&gt;5</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar><extLst><ext ${X14} uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>${id}</x14:id></ext></extLst></cfRule></conditionalFormatting><extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" ${X14}><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" id="${id}"><x14:dataBar><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/></x14:dataBar></x14:cfRule><xm:sqref>A1:A9</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`, T: rowsXml({ 1: { H: 1 } }) });
	let b = src;
	for (const col of [1, 4]) b = await copyExtras(b, { sheet: "S", toSheet: "T", what: "all", parts: [{ from: { r1: 1, c1: 1, r2: 9, c2: 1 }, row: 1, col }] }, P, Z);
	const xml = await part(b, "xl/worksheets/sheet2.xml");
	const rank = (f: string) => Number(new RegExp(`priority="(\\d+)"[^>]*><formula>${f}`).exec(xml)![1]);
	assert.ok(rank("A1&gt;5") < rank("A1&gt;1") && rank("D1&gt;5") < rank("D1&gt;1"));
	const main = [...xml.matchAll(/<x14:id>(.*?)<\/x14:id>/g)].map((m) => m[1]), ext = [...xml.matchAll(/<x14:cfRule [^>]*\bid="([^"]*)"/g)].map((m) => m[1]);
	assert.equal(new Set([id, ...main]).size, 3);
	assert.deepEqual(main.sort(), ext.sort());
});

test("copied notes keep their fonts and author, and many go in at once", async () => {
	const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const src = await smallBook({ S: rowsXml({ 1: { A: 1 } }) }, { rels: { "xl/worksheets/_rels/sheet1.xml.rels": [["r1", "comments", "../comments1.xml"]] }, parts: { "xl/comments1.xml": `<comments xmlns="${MAIN}" xmlns:r="${REL}"><authors><author>Bob</author></authors><commentList><comment ref="A1" authorId="0"><text><r><rPr><b/></rPr><t>Bob:</t></r><r><t xml:space="preserve"> hi</t></r></text></comment></commentList></comments>` } });
	const parts = Array.from({ length: 3000 }, (_, i) => ({ from: { r1: 1, c1: 1, r2: 1, c2: 1 }, row: 2 + i, col: 2 })), t0 = Date.now();
	const b = await copyExtras(src, { sheet: "S", toSheet: "S", what: "all", parts }, P, Z);
	assert.ok(Date.now() - t0 < 15000);
	const xml = await part(b, "xl/comments1.xml"), vml = await part(b, "xl/drawings/vmlDrawing1.vml");
	assert.equal(xml.match(/<comment ref="B\d+" authorId="0"><text><r><rPr><b\/><\/rPr><t>Bob:<\/t><\/r>/g)?.length, 3000);
	assert.equal(new Set(vml.match(/id="_x0000_s\d+"/g)).size, vml.match(/ObjectType="Note"/g)!.length);
});

test("a link over several cells is copied from each and stays on those nothing went in", async () => {
	const src = await smallBook({ S: `${rowsXml({ 1: { A: "a", B: "b" } })}<hyperlinks><hyperlink ref="A1:B1" location="S!Z9"/></hyperlinks>` });
	const refs = async (b: Uint8Array) => [...(await part(b)).matchAll(/<hyperlink ref="([^"]*)"/g)].map((m) => m[1]);
	const at = (r: number, c: number) => ({ r1: r, c1: c, r2: r, c2: c });
	assert.deepEqual(await refs(await copyExtras(src, { sheet: "S", toSheet: "S", what: "all", parts: [{ from: at(1, 1), row: 5, col: 5 }] }, P, Z)), ["A1:B1", "E5"]);
	assert.deepEqual(await refs(await copyExtras(src, { sheet: "S", toSheet: "S", what: "all", parts: [{ from: at(9, 9), row: 1, col: 1 }] }, P, Z)), ["B1"]);
});

test("part of an old array formula copied is one of just that size", async () => {
	const xml = await part(await putBlocks(await smallBook({ S: rowsXml({ 1: { D: 5 }, 2: { D: 6 } }) }), "S", [{ at: { r1: 1, c1: 5, r2: 2, c2: 5 }, formula: "D1:D3*2" }], P, Z));
	assert.match(xml, /<c r="E1"[^>]*><f t="array" ref="E1:E2">D1:D3\*2<\/f>/);
	assert.doesNotMatch(xml, / cm=/);
});

test("cells pasted over merged ones take them apart, also in rows that don't name their cells", async () => {
	const src = await smallBook({ S: '<sheetData><row r="1"><c><v>1</v></c><c><v>2</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="D1:D3"/></mergeCells>' });
	const b = await replaceMerges(src, "S", [{ r1: 1, c1: 4, r2: 3, c2: 4 }], [{ r1: 1, c1: 1, r2: 1, c2: 2 }], false, P, Z);
	const xml = await part(b);
	assert.match(xml, /<mergeCells count="1"><mergeCell ref="A1:B1"\/>/);
	assert.equal((await readWorkbook(b, P)).sheets[0]!.cells.get("A1")?.value, 1);
});

test("a rule added to a file whose rules have no priority leaves them so", async () => {
	const src = await smallBook({ S: `${rowsXml({ 1: { A: 1 } })}<conditionalFormatting sqref="A1"><cfRule type="duplicateValues"/></conditionalFormatting>` });
	assert.doesNotMatch(await part(await addCondition(src, "S", A, { kind: "expression", formula: "A1>1" }, { fill: "#92d050" }, P, Z)), /NaN/);
});

test("tiny and long numbers go on by their own step, without noise far on", () => {
	const move = (f: string) => f, fill = (a: number, b: number, n: number) => fillValues([{ value: a }, { value: b }], n, move).at(-1)!.value;
	assert.equal(fill(12345678.1234567, 12345679.1234567, 1), 12345680.1234567);
	assert.equal(fill(0.1, 0.2, 1), 0.3);
	assert.equal(fill(100.1, 100.2, 5000), 600.2);
	assert.equal(fill(1.1, 1.2, 20000), 2001.2);
	assert.deepEqual(fillValues([{ value: 1.5e-13 }, { value: 2.5e-13 }], 2, move).map((o) => o.value), [3.5e-13, 4.5e-13]);
});

test("Resize Table fills its calculated columns down, as in Excel", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: "Qty", B: "Twice" }, 2: { A: 1, B: ["A2*2", 2] }, 3: { A: 4 } }) + TABLE_PART }, salesTable("A1:B2", ["Qty", "Twice"], { Twice: "A2*2" }));
	const table = (await readWorkbook(src, P)).tables![0]!;
	const b = await changeTable(src, table.name, { resize: { r1: 1, c1: 1, r2: 3, c2: 2 } }, P, Z);
	const made = (b as { bytes?: Uint8Array }).bytes ?? (b as unknown as Uint8Array);
	assert.equal((await readWorkbook(made, P)).sheets[0]!.cells.get("B3")?.formula, "A3*2");
});

test("two headings of a table swap, and go back to what they were", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: "Column3", B: "Column4", C: "x" }, 2: { A: 1, B: 2, C: 3 } }) + TABLE_PART }, salesTable("A1:C2", ["Column3", "Column4", "x"]));
	const type = (b: Uint8Array, a: string, c: string) => applyEdits(b, [{ sheet: "S", ref: "A1", value: a }, { sheet: "S", ref: "B1", value: c }], P, Z);
	const columns = async (b: Uint8Array) => (await readWorkbook(b, P)).tables![0]!.columns.join();
	const swapped = await type(src, "Column4", "Column3");
	assert.equal(await columns(swapped), "Column4,Column3,x");
	assert.equal(await columns(await type(swapped, "Column3", "Column4")), "Column3,Column4,x");
	assert.equal(await columns(await type(src, "x", "y")), "x2,y,x"); // one that stays is still taken
	assert.equal(await columns(await type(src, "y", "y")), "y,y2,x");
});

test("changing a note's text keeps its box and the fonts of what stays", async () => {
	const b = await setComment(await setComment(await dressed(), "S", "A1", "mine now", P, Z), "S", "A1", "mine again", P, Z);
	assert.equal((await readWorkbook(b, P)).sheets[0]!.comments?.get("A1")?.text, "mine again");
});

test("a picture in a cell stays one when it's copied", async () => {
	const src = await smallBook({ S: '<sheetData><row r="1"><c r="A1" t="e" vm="1"><v>#VALUE!</v></c></row></sheetData>' });
	const cell = (await readWorkbook(src, P)).sheets[0]!.cells.get("A1")!;
	assert.equal(cell.vm, "1");
	assert.match(await part(await applyEdits(src, [{ sheet: "S", ref: "C1", value: cell.value, ...cell.error ? { error: cell.error } : {}, vm: cell.vm } as Parameters<typeof applyEdits>[1][number]], P, Z)), /<c r="C1"[^>]* vm="1"/);
});

test("an inserted row is as tall as the one above it, as in Excel", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 2 }, 3: { A: 3 } }, { 2: ' ht="45" customHeight="1"' }) });
	const heights = async (at: number) => [...(await readWorkbook(await shiftStructure(src, { sheet: "S", axis: "row", at, count: 1 }, P, Z, { formats: true }), P)).sheets[0]!.heights?.entries() ?? []];
	assert.deepEqual(await heights(3), [[2, 60], [3, 60]]);
	assert.deepEqual(await heights(2), [[3, 60]]);
});

test("what's relative in a name stays so far from the cell using it when rows or columns move", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: 1, B: 2 } }) }, { wb: "<definedNames><definedName name=\"LEFTY\">S!XFD1</definedName><definedName name=\"Fixed\">S!$B$1</definedName><definedName name=\"Row\">S!$B1</definedName></definedNames>" });
	const names = async (axis: "row" | "col") => Object.fromEntries((await readWorkbook(await shiftStructure(src, { sheet: "S", axis, at: 1, count: 1 }, P, Z), P)).names.map((n) => [n.name, n.formula]));
	assert.deepEqual(await names("col"), { LEFTY: "S!XFD1", Fixed: "S!$C$1", Row: "S!$C1" });
	assert.deepEqual(await names("row"), { LEFTY: "S!XFD1", Fixed: "S!$B$2", Row: "S!$B1" });
});

test("a name that means the cell to the left is worked out for each cell that uses it", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: 1, B: 10 }, 2: { A: 2, B: 20 }, 3: { A: 3 } }) }, { wb: '<definedNames><definedName name="Lefty">S!XFD1</definedName><definedName name="Twice">Lefty*2</definedName><definedName name="Up">SUM(S!$A$1:$A1)</definedName><definedName name="Near" localSheetId="0">S!XFD1+100</definedName></definedNames>' });
	const wb = await readWorkbook(src, P), c = new Calculator(wb);
	c.setMany("S", [{ ref: "C1", input: "=Lefty" }, { ref: "C2", input: "=Lefty+1" }, { ref: "D2", input: "=Twice" }, { ref: "E3", input: "=Up" }, { ref: "F1", input: "=Near" }]);
	assert.deepEqual(["C1", "C2", "D2", "E3", "F1"].map((r) => c.value("S", r)), [10, 21, 42, 6, 100]);
	c.setMany("S", [{ ref: "B1", input: "50" }]);
	assert.equal(c.value("S", "C1"), 50);
});

test("rules, drop-downs and limits use the cells such a name means for each cell", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: 1, B: 10, C: 5 }, 2: { A: 2, B: 20, C: 6 }, 3: { A: 3, B: 30 } }) }, { wb: '<definedNames><definedName name="Lefty">S!XFD1</definedName><definedName name="Twice">Lefty*2</definedName><definedName name="Two">S!$A1:$B1</definedName><definedName name="All">S!$A$1:$A$3</definedName></definedNames>' });
	const wb = await readWorkbook(src, P), sheet = wb.sheets[0]!, c = new Calculator(wb), rect = { r1: 1, c1: 3, r2: 3, c2: 3 };
	sheet.conditions = [{ ranges: [rect], rules: [{ type: "expression", priority: 1, formulas: ["Twice>30"] }] }] as never;
	const jobs = formulaJobs(sheet, wb);
	assert.deepEqual(jobs.map((j) => j.formula), ["((S!B1)*2)>30", "((S!B2)*2)>30", "((S!B3)*2)>30"]);
	assert.deepEqual(c.evaluate(jobs.map((j) => j.formula), "S"), [false, true, true]);
	const list = { ranges: [rect], type: "list", formula1: "Two", allowBlank: true } as Validation, choices = (v: Validation, row: number) => listChoices(v, sheet, wb, { row, col: 3 }).map((x) => x.text);
	assert.deepEqual([1, 2].map((r) => choices(list, r)), [["1", "10"], ["2", "20"]]);
	assert.deepEqual(choices({ ...list, formula1: "All" }, 2), ["1", "2", "3"]);
	const offset = await workOutCheck({ ...list, formula1: "OFFSET(Lefty,1,0)" }, sheet, wb, { row: 1, col: 3 }, async (l) => c.evaluate(l, "S"));
	assert.deepEqual(offset?.choices?.map((x) => x.text), ["20"]);
	const most = { ranges: [rect], type: "whole", operator: "lessThan", formula1: "Lefty", allowBlank: true, errorStyle: "stop" } as Validation;
	assert.deepEqual([1, 2].map((row) => checkAllows(most, sheet, wb, { row, col: 3 }, "15", "15")), [false, true]);
});

test("a name that means another cell is followed through other names, as one end of a range, and among many names", async () => {
	const many = Array.from({ length: 1000 }, (_, i) => `<definedName name="Plain${i}">S!$A$${i + 1}</definedName>`).join("");
	const src = await smallBook({ S: rowsXml({ 1: { A: 1, B: 10 }, 2: { A: 2, B: 20 }, 3: { A: 3, B: 30 } }) }, { wb: `<definedNames>${many}<definedName name="Lefty">S!XFD1</definedName><definedName name="Twice">Lefty*2</definedName><definedName name="More">Twice+1</definedName></definedNames>` });
	const wb = await readWorkbook(src, P), sheet = wb.sheets[0]!, c = new Calculator(wb);
	const rule = (formula: string, r2 = 2) => { sheet.conditions = [{ ranges: [{ r1: 1, c1: 3, r2, c2: 3 }], rules: [{ type: "expression", priority: 1, formulas: [formula] }] }] as never; return formulaJobs(sheet, wb).map((j) => j.formula); };
	assert.deepEqual(c.evaluate(rule("More>30"), "S"), [false, true]);
	assert.deepEqual(c.evaluate(rule("SUM(Lefty:$B$1)>20"), "S"), [false, true]);
	const start = Date.now();
	sheet.rows = 2000;
	assert.equal(rule("A1>5", 2000).length, 2000);
	const list = { ranges: [{ r1: 1, c1: 4, r2: 9, c2: 4 }], type: "list", formula1: "Plain2", allowBlank: true } as Validation;
	assert.deepEqual(listChoices(list, sheet, wb, { row: 1, col: 4 }).map((x) => x.text), ["3"]);
	assert.ok(Date.now() - start < 2000, "a rule over many cells with many names is quick");
	c.setMany("S", [{ ref: "C3", input: "=SUM(Lefty:B1)" }, { ref: "D3", input: "=SUM(B1:Lefty)" }]);
	assert.deepEqual([c.value("S", "C3"), c.value("S", "D3")], [60, 120]);
});

test("AGGREGATE leaves out hidden rows and other totals in cells given by a name", async () => {
	const src = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><f>SUBTOTAL(9,A1:A2)</f><v>3</v></c></row><row r="4"><c r="A4"><v>4</v></c></row></sheetData>' }, { wb: '<definedNames><definedName name="All">S!$A$1:$A$4</definedName></definedNames>' });
	const c = new Calculator(await readWorkbook(src, P));
	c.setMany("S", [{ ref: "C1", input: "=AGGREGATE(9,7,All)" }, { ref: "C2", input: "=AGGREGATE(9,3,All)" }, { ref: "C3", input: "=AGGREGATE(9,7,A1:A4)" }, { ref: "C4", input: "=AGGREGATE(9,3,A1:A4)" }]);
	assert.deepEqual(["C1", "C2", "C3", "C4"].map((r) => c.value("S", r)), [8, 5, 8, 5]);
});

test("a rule's range with one end fixed can be written the other way round when it's copied up, but not go round the sheet's edge", () => {
	assert.equal(moveFormula("SUM(A$3:A5)", -4, 0, true), "SUM(A$3:A1)");
	assert.equal(moveFormula("SUM(A1:A3)", -1, 0, true), "SUM(#REF!)");
	assert.equal(moveFormula("A1:A2", -2, 0, true), "A1048575:A1048576");
});

test("a rule comparing with the cell above goes on doing so when rows are inserted or deleted", async () => {
	let b = await smallBook({ S: rowsXml({ 1: { A: 1 }, 2: { A: 1 }, 3: { A: 2 } }) });
	b = await addCondition(b, "S", [{ r1: 1, c1: 1, r2: 9, c2: 1 }], { kind: "expression", formula: "A1=A1048576" }, { fill: "#ff0000" }, P, Z);
	for (const [at, count, last] of [[5, 2, 11], [5, -2, 7], [1, 1, 10], [1, -1, 8]] as const) {
		const s = (await readWorkbook(await shiftStructure(b, { sheet: "S", axis: "row", at, count }, P, Z), P)).sheets[0]!.conditions![0]!;
		const top = s.ranges[0]!.r1;
		assert.deepEqual([s.ranges[0]!.r2, s.rules[0]!.formulas], [last, [`A${top}=A${top === 1 ? 1048576 : top - 1}`]], `${count} at ${at}`);
	}
});

test("a rule or check comparing with the cell above is worked out for every cell, and kept when part of it is cut or changed", async () => {
	const rows = rowsXml({ 1: { A: 1 }, 2: { A: 3 }, 3: { A: 2 }, 4: { A: 5 }, 5: { A: 6 }, 6: { A: 4 } }), R = (r1: number, r2: number) => ({ r1, c1: 1, r2, c2: 1 });
	let b = await addCondition(await smallBook({ S: rows }), "S", [R(1, 6)], { kind: "expression", formula: "A1>A1048576" }, { fill: "#ff0000" }, P, Z);
	b = await setValidation(b, "S", [R(1, 6)], { type: "custom", formula1: "A1>A1048576", allowBlank: true, arrow: true, errorStyle: "stop" }, P, Z);
	const wb = await readWorkbook(b, P);
	assert.deepEqual(formulaJobs(wb.sheets[0]!, wb).map((j) => j.formula), ["A1>A1048576", "A2>A1", "A3>A2", "A4>A3", "A5>A4", "A6>A5"]);
	const cut = await moveCells(b, { sheet: "S", from: R(3, 4), toSheet: "S", row: 10, col: 1 }, [{ sheet: "S", ref: "A3", value: 2 }, { sheet: "S", ref: "A4", value: 5 }], P, Z);
	assert.ok(!(await part(cut)).includes("#REF!"));
	const changed = await setValidation(b, "S", [R(1, 2)], { type: "whole", operator: "greaterThan", formula1: "0", allowBlank: true, arrow: true, errorStyle: "stop" }, P, Z);
	assert.match(await part(changed), /sqref="A3:A6"[^]*<formula1>A3&gt;A2<\/formula1>/);
});

test("a range between names kept on sheets, with or without the sheet written", async () => {
	const src = await smallBook({ S: rowsXml({ 1: { A: 1 } }), Data: rowsXml({ 1: { A: 10 }, 2: { A: 20 }, 3: { A: 30 } }) }, { wb: '<definedNames><definedName name="GStart">Data!$A$1</definedName><definedName name="GEnd">Data!$A$3</definedName><definedName name="Start" localSheetId="1">Data!$A$2</definedName><definedName name="End" localSheetId="1">Data!$A$3</definedName></definedNames>' });
	const c = new Calculator(await readWorkbook(src, P));
	c.setMany("S", ["GStart:Data!End", "Data!Start:Data!End", "Data!Start:$A$3", "Data!A1:End", "Data!A:A", "Data!End", "Data!Start:GEnd"].map((f, i) => ({ ref: `C${i + 1}`, input: `=SUM(${f})` })));
	assert.deepEqual([1, 2, 3, 5, 6, 7].map((r) => c.value("S", `C${r}`)), [60, 50, 50, 60, 30, 50]);
});
