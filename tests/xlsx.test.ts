import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook, scanSheet, parseTarget, findSheet, colToIndex, indexToCol, cellLabels, labelText, unescapeText, hiddenByView } from "../src/xlsx";
import { moveFormula } from "../src/refs";
import { formatNumber } from "../src/format";
import { REL, rowsXml, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const load = (name: string) => readWorkbook(readFileSync(`tests/fixtures/${name}`), parseXml);

test("column letters round-trip", () => {
	for (const [s, n] of [["A", 1], ["Z", 26], ["AA", 27], ["AZ", 52], ["XFD", 16384]] as const) {
		assert.equal(colToIndex(s), n);
		assert.equal(indexToCol(n), s);
	}
});

test("parses cell targets", () => {
	assert.deepEqual(parseTarget("Budget!B4"), { sheet: "Budget", start: { row: 4, col: 2 }, end: { row: 4, col: 2 } });
	assert.deepEqual(parseTarget("'Net Worth'!A1:B2")?.sheet, "Net Worth");
	assert.deepEqual(parseTarget("C3:A1")?.start, { row: 1, col: 1 });
	assert.equal(parseTarget("nonsense"), null);
});

test("reads an openpyxl workbook (absolute part paths, no sharedStrings, no cached formula values)", async () => {
	const wb = await load("openpyxl-budget.xlsx");
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Budget", "Net Worth"]);
	const b = findSheet(wb, "budget")!;
	assert.equal(b.cells.get("A1")?.value, "Category");
	assert.equal(b.cells.get("C3")?.text, "$380.25");
	assert.equal(b.cells.get("B6")?.text, "2026-01-31");
	assert.equal(b.cells.get("B7")?.text, "TRUE");
	assert.equal(b.cells.get("D2")?.formula, "SUM(B2:C2)");
	assert.equal(b.cells.get("D2")?.value, null);
	assert.equal(b.rows, 7);
	assert.equal(b.cols, 5);
});

test("reads an IronCalc workbook with cached formula values", async () => {
	const wb = await load("ironcalc-budget.xlsx");
	const b = findSheet(wb, "Budget")!;
	assert.equal(b.cells.get("D2")?.value, 3000);
	assert.equal(findSheet(wb, "Summary")?.cells.get("A1")?.value, 3800);
});

test("number formats", () => {
	assert.equal(formatNumber(1234.5, "#,##0.00"), "1,234.50");
	assert.equal(formatNumber(1234.5, "\"$\"#,##0.00"), "$1,234.50");
	assert.equal(formatNumber(-1234.5, "[$$-409]#,##0.00;[Red]-[$$-409]#,##0.00"), "-$1,234.50");
	assert.equal(formatNumber(-50, "#,##0;(#,##0)"), "(50)");
	assert.equal(formatNumber(0.1234, "0.0%"), "12.3%");
	assert.equal(formatNumber(1500000, "#,##0,\"K\""), "1,500K");
	assert.equal(formatNumber(46053, "yyyy-mm-dd"), "2026-01-31");
	assert.equal(formatNumber(46053.75, "mmm d, yyyy h:mm AM/PM"), "Jan 31, 2026 6:00 PM");
	assert.equal(formatNumber(0.1 + 0.2, "General"), "0.3");
	assert.equal(formatNumber(42, "General"), "42");
});

test("finds wikilinks typed into cells", async () => {
	const { linksInText } = await import("../src/xlsx");
	assert.deepEqual(linksInText("see [[Groceries plan]] and [[Trips/Japan#Budget|Japan]]").map((l) => [l.path, l.subpath, l.alias]), [
		["Groceries plan", undefined, undefined],
		["Trips/Japan", "#Budget", "Japan"],
	]);
	assert.deepEqual(linksInText("no links [here]"), []);
});

test("guesses cell labels from surrounding text", async () => {
	const wb = await load("openpyxl-budget.xlsx");
	const b = findSheet(wb, "Budget")!;
	assert.deepEqual(cellLabels(b, "C3"), { row: "Food", col: "Feb" });
	assert.equal(labelText(cellLabels(b, "E4")), "Fun · Share");
	assert.equal(labelText(cellLabels(b, "A3")), "Category");
	const nw = findSheet(wb, "Net Worth")!;
	// Row 1 holds a number, so "Checking" is a row label, not a column header.
	assert.deepEqual(cellLabels(nw, "B2"), { row: "Budget total" });
});

test("shifts shared formulas like Excel fills them", () => {
	assert.equal(moveFormula("SUM(B2:D2)", 1, 0), "SUM(B3:D3)");
	assert.equal(moveFormula("D2/SUM($D$2:$D$4)", 2, 0), "D4/SUM($D$2:$D$4)");
	assert.equal(moveFormula("B$1*$A2", 1, 1), "C$1*$A3");
	assert.equal(moveFormula('IF(A1="B2",LOG10(A1),0)', 1, 0), 'IF(A2="B2",LOG10(A2),0)');
	assert.equal(moveFormula("'Net Worth'!B2+Budget!E10+'AB1'!C3", 1, 0), "'Net Worth'!B3+Budget!E11+'AB1'!C4");
});

test("tolerates backslash part names, byte-order marks and odd letter case", async () => {
	const JSZip = (await import("jszip")).default;
	const src = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const out = new JSZip();
	for (const [name, f] of Object.entries(src.files)) {
		if (f.dir) continue;
		const text = await f.async("string");
		// Windows-style names in upper case, and a BOM before every XML declaration.
		out.file(name.replace(/\//g, "\\").toUpperCase(), name.endsWith(".xml") || name.endsWith(".rels") ? "﻿" + text : text);
	}
	const wb = await readWorkbook(await out.generateAsync({ type: "uint8array" }), parseXml);
	assert.equal(findSheet(wb, "Budget")?.cells.get("D2")?.value, 3000);
});

test("explains password-protected files", async () => {
	const ole = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
	await assert.rejects(readWorkbook(ole, parseXml), /password-protected/);
});

test("puts the minus sign before currency symbols", () => {
	assert.equal(formatNumber(-1240.33, '"$"#,##0.00'), "-$1,240.33");
	assert.equal(formatNumber(-0.004, '"$"#,##0.00'), "$0.00");
	assert.equal(formatNumber(-5, '"$"#,##0.00;("$"#,##0.00)'), "($5.00)");
	assert.equal(formatNumber(-0.25, "0%"), "-25%");
});

test("decodes Excel's _xHHHH_ character escapes once", () => {
	assert.equal(unescapeText("a_x0041_b"), "aAb");
	assert.equal(unescapeText("a_x005F_x0041_b"), "a_x0041_b");
	assert.equal(unescapeText("line_x000D_"), "line\r");
	assert.equal(unescapeText("plain_text"), "plain_text");
});

// ---------- the fast sheet scanner gives exactly what the document reader gives ----------

async function bookWith(sheetXml: string): Promise<Uint8Array> {
	const { default: JSZip } = await import("jszip");
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
	zip.file("xl/sharedStrings.xml", `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>zero</t></si><si><t>one</t></si></sst>`);
	zip.file("xl/worksheets/sheet1.xml", sheetXml);
	return zip.generateAsync({ type: "uint8array" });
}

const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
const SCANNER_CASES: Record<string, string> = {
	"plain values and types": `<worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>1.5</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="e"><v>#DIV/0!</v></c><c r="E1" t="str"><v>a_x000a_b</v></c></row></sheetData></worksheet>`,
	"no r attributes": `<worksheet ${NS}><sheetData><row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row></sheetData></worksheet>`,
	"prefixed elements": `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="2"><x:c r="B2"><x:f>A1*2</x:f><x:v>4</x:v></x:c></x:row></x:sheetData></x:worksheet>`,
	"entities, CDATA and comments": `<worksheet ${NS}><sheetData><!-- a <c> in a comment --><row r="1"><c r="A1" t="str"><f>"a&amp;b"&amp;"&lt;&#65;&#x42;"</f><v><![CDATA[a&b<AB]]></v></c></row></sheetData></worksheet>`,
	"inline rich text with phonetic runs": `<worksheet ${NS}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><t>漢</t></r><rPh sb="0" eb="1"><t>かん</t></rPh><r><t xml:space="preserve"> 字 </t></r></is></c></row></sheetData></worksheet>`,
	"inline rich text with formatted runs": `<worksheet ${NS}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><r><rPr><b/><color rgb="FFC00000"/></rPr><t xml:space="preserve">Due </t></r><r><t>today</t></r></is></c><c r="B1" t="inlineStr"><is><t>plain</t></is></c></row></sheetData></worksheet>`,
	"prefixed inline rich text": `<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:r><x:rPr><x:i/></x:rPr><x:t>a</x:t></x:r><x:r><x:t>b</x:t></x:r></x:is></x:c></x:row></x:sheetData></x:worksheet>`,
	"shared and array formulas": `<worksheet ${NS}><sheetData><row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">A1+$A$1</f><v>2</v></c><c r="C1"><f t="array" ref="C1:C2">A1:A2*2</f><v>2</v></c></row><row r="2"><c r="B2"><f t="shared" si="0"/><v>3</v></c><c r="C2"><v>4</v></c></row><row r="3"><c r="B3"><f t="shared" si="0"></f><v>4</v></c></row></sheetData></worksheet>`,
	"self-closing and empty elements": `<worksheet ${NS}><sheetData><row r="1"/><row r="2"><c r="A2" s="0"/><c r="B2"><v/></c><c r="C2" t="inlineStr"><is/></c><c r="D2" t="s"><v>0</v></c></row></sheetData></worksheet>`,
	"line breaks and attribute whitespace": `<worksheet ${NS}>\r\n<sheetData>\r\n<row r = '1'>\r\n<c r="A1" t="str"><v>line one\r\nline two</v></c></row></sheetData></worksheet>`,
	"a sheet with no data": `<worksheet ${NS}><sheetData/></worksheet>`,
	"stray elements around cells": `<worksheet ${NS}><sheetData><row r="1"><c r="A1"><v>1</v><extLst><v>99</v></extLst></c><extLst><c r="Z9"><v>7</v></c></extLst></row></sheetData><extLst/></worksheet>`,
};

for (const [name, xml] of Object.entries(SCANNER_CASES)) {
	test(`the fast sheet scanner matches the document reader: ${name}`, async () => {
		const data = await bookWith(xml);
		const fast = await readWorkbook(data, parseXml);
		const slow = await readWorkbook(data, parseXml, { fast: false });
		assert.deepEqual(fast.sheets, slow.sheets);
		assert.ok(scanSheet("S", xml, ["zero", "one"], [], false), "the scanner should read this itself, not hand it back");
		if (name !== "a sheet with no data") assert.ok(slow.sheets[0]!.cells.size > 0, "the case should have cells");
	});
}

test("rich text: each run's font is read, colours from the theme too; plain strings and formulas stay plain", async () => {
	const { default: JSZip } = await import("jszip");
	const zip = await JSZip.loadAsync(await bookWith(`<worksheet ${NS}><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="str"><f>A1</f><v>Total: 5 kg</v></c></row></sheetData></worksheet>`));
	zip.file("xl/sharedStrings.xml", `<?xml version="1.0"?><sst ${NS}>`
		+ `<si><r><rPr><b/><sz val="14"/><color rgb="FFC00000"/><rFont val="Arial"/></rPr><t xml:space="preserve">Total: </t></r><r><rPr><i/><u/><vertAlign val="superscript"/><color theme="4"/></rPr><t>5</t></r><r><t xml:space="preserve"> kg_x0021_</t></r></si>`
		+ `<si><r><t>plain</t></r></si></sst>`);
	const wb = await readWorkbook(await zip.generateAsync({ type: "uint8array" }), parseXml);
	const s = wb.sheets[0]!;
	assert.equal(s.cells.get("A1")?.value, "Total: 5 kg!");
	assert.deepEqual(s.cells.get("A1")?.rich, [
		{ text: "Total: ", bold: true, size: 14, color: "#c00000", font: "Arial", own: true },
		{ text: "5", italic: true, underline: true, vert: "superscript", color: "#4472c4", own: true },
		{ text: " kg!" },
	]);
	assert.equal(s.cells.get("B1")?.rich, undefined);
	assert.equal(s.cells.get("C1")?.rich, undefined);
});

test("rich text in an inline string is read too, by the fast scanner and the document reader alike", async () => {
	for (const fast of [true, false]) {
		const wb = await readWorkbook(await bookWith(SCANNER_CASES["inline rich text with formatted runs"]!), parseXml, { fast });
		const s = wb.sheets[0]!;
		assert.equal(s.cells.get("A1")?.value, "Due today");
		assert.deepEqual(s.cells.get("A1")?.rich, [{ text: "Due ", bold: true, color: "#c00000", own: true }, { text: "today" }]);
		assert.equal(s.cells.get("B1")?.rich, undefined);
		const prefixed = await readWorkbook(await bookWith(SCANNER_CASES["prefixed inline rich text"]!), parseXml, { fast });
		assert.deepEqual(prefixed.sheets[0]!.cells.get("A1")?.rich, [{ text: "a", italic: true, own: true }, { text: "b" }]);
	}
});

test("a link's place and tip are read with their entities decoded", async () => {
	const book = await smallBook({ "R&amp;D": `${rowsXml({ 1: { A: 1, B: 2 } })}<hyperlinks><hyperlink ref="A1" location="&apos;R&amp;amp;D&apos;!B1" tooltip="a &amp;lt; b"/><hyperlink ref="B1" r:id="rId1" location="tab=1&amp;view=all"/></hyperlinks>`.replace(/&amp;amp;/g, "&amp;").replace(/&amp;lt;/g, "&lt;") },
		{ parts: { "xl/worksheets/_rels/sheet1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/hyperlink" Target="https://ingot.test/app" TargetMode="External"/></Relationships>` } });
	const links = (await readWorkbook(book, parseXml)).sheets[0]!.hyperlinks!;
	assert.deepEqual([links.get("A1"), links.get("B1")], [{ location: "'R&D'!B1", tooltip: "a < b" }, { url: "https://ingot.test/app#tab=1&view=all" }]);
});

test("reads whether a sheet's view leaves out its gridlines or its zeros", () => {
	const sheet = (view: string) => `<worksheet><sheetViews>${view}</sheetViews><sheetData><sheetView showZeros="0"/></sheetData></worksheet>`;
	assert.equal(hiddenByView(sheet('<sheetView workbookViewId="0"/>')), null);
	assert.equal(hiddenByView("<worksheet><sheetData/></worksheet>"), null);
	assert.deepEqual(hiddenByView(sheet('<sheetView showGridLines="0" workbookViewId="0"/>')), { grid: true, zeros: false });
	assert.deepEqual(hiddenByView(sheet('<x:sheetView showGridLines="1" showZeros="false"/>')), { grid: false, zeros: true });
});
