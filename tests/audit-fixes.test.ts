// Fixes from the audit after 0.3.0, each checked against what Excel does.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { shiftStructure, reanchor } from "../src/structure";
import { setValidation } from "../src/rules";
import { changeSheets } from "../src/sheets";
import { mapSheetNames } from "../src/refs";
import { decodeCsv, encodeCsv } from "../src/csv";
import { pivotData } from "../src/pivot-data";
import { chartFacts, setTitle, CX, ChartEditError } from "../src/chart-edit";
import { remakeChart } from "../src/chart-kind";
import { readAutoFilter, saveFilter } from "../src/filter";
import { addLooks } from "../src/xls-styles";
import { readWorkbook } from "../src/xlsx";
import { Calculator } from "../src/calc";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

async function book(sheets: [string, string][], names = ""): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${NS}><sheets>${sheets.map(([n], i) => `<sheet name="${n}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>${names}</workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join("")}</Relationships>`);
	sheets.forEach(([, xml], i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet ${NS}>${xml}</worksheet>`));
	return zip.generateAsync({ type: "uint8array" });
}
const part = async (bytes: Uint8Array, name: string) => (await JSZip.loadAsync(bytes)).file(name)!.async("string");

test("deleting the top-left cell of a rule's cells moves its formula to the new top left, as Excel does", async () => {
	const ws = `<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="A1:A10"><cfRule type="expression" priority="1"><formula>A1&gt;5</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="custom" sqref="B2:B10"><formula1>COUNTIF($B$2:$B$10,B2)=1</formula1></dataValidation></dataValidations>`;
	const out = await part(await shiftStructure(await book([["Data", ws]]), { sheet: "Data", axis: "row", at: 1, count: -2 }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(out, /sqref="A1:A8"><cfRule[^>]*><formula>A1&gt;5<\/formula>/);
	assert.match(out, /sqref="B1:B8"><formula1>COUNTIF\(\$B\$1:\$B\$8,B1\)=1<\/formula1>/);
	const D = (axis: "row" | "col", at: number, count: number) => ({ sheet: "Data", axis, at, count });
	// Not deleted: shifted as any formula.
	assert.equal(reanchor("A3>5", "A3:A10", D("row", 1, -1), "Data"), "A2>5");
	assert.equal(reanchor("B1>5", "B1:D4", D("col", 2, -1), "Data"), "B1>5");
	assert.equal(reanchor("A1>5", "A1:A10", D("row", 1, 3), "Data"), "A4>5");
	// Whole columns start at row 1 and whole rows at column A, whatever is inserted or deleted.
	assert.equal(reanchor("$B1>5+A1", "A:C", D("col", 1, -1), "Data"), "$A1>5+A1");
	assert.equal(reanchor("A1>0", "A:C", D("row", 1, -1), "Data"), "A1>0");
	assert.equal(reanchor("A1>0", "A:C", D("row", 1, 1), "Data"), "A1>0");
	assert.equal(reanchor("A1>B1", "1:4", D("col", 1, -1), "Data"), "A1>B1");
	assert.equal(reanchor("A2>5", "2:4", D("row", 2, -1), "Data"), "A2>5");
	// The first range gone: the next one's top-left, both ways.
	assert.equal(reanchor("A2>0", "A2:A3 C10", D("row", 2, -2), "Data"), "C8>0");
	assert.equal(reanchor("A1>0", "A:A C2:D4", D("col", 1, -1), "Data"), "B2>0");
	const cols = await part(await shiftStructure(await book([["Data", `<sheetData/><conditionalFormatting sqref="A:C"><cfRule type="expression" priority="1"><formula>$B1&gt;5</formula></cfRule></conditionalFormatting>`]]), { sheet: "Data", axis: "col", at: 1, count: -1 }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(cols, /sqref="A:B"><cfRule[^>]*><formula>\$A1&gt;5<\/formula>/);
});

test("a validation's titles and messages are kept to Excel's 32 and 255 characters", async () => {
	const bytes = await book([["Data", `<sheetData/>`]]);
	const out = await part(await setValidation(bytes, "Data", [{ r1: 1, c1: 1, r2: 3, c2: 1 }], { type: "whole", operator: "greaterThan", formula1: "0", allowBlank: true, arrow: true, errorStyle: "stop", errorTitle: "T".repeat(40), error: "M".repeat(300), promptTitle: "P".repeat(31) + "😀", prompt: "Q" }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(out, new RegExp(`errorTitle="${"T".repeat(32)}"`));
	assert.match(out, new RegExp(`error="${"M".repeat(255)}"`));
	// Never half a character.
	assert.match(out, new RegExp(`promptTitle="${"P".repeat(31)}"`));
});

test("renaming or deleting a sheet follows names kept on it (Data!Rate), not other workbooks' or text", async () => {
	const names = (extra = "") => `<definedNames>${extra}<definedName name="Rate" localSheetId="0">Data!$A$1</definedName><definedName name="Spare" localSheetId="0">1</definedName><definedName name="Twice" localSheetId="0">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName></definedNames>`;
	const sheets = (): [string, string][] => [["Data", `<sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData>`], ["Report", `<sheetData><row r="1"><c r="A1"><f>Data!Rate*2+'Data'!Rate+Data!A1+[1]Data!Rate+LEN("Data!Rate")+Data!Twice(3)</f><v>9</v></c></row></sheetData>`]];
	const bytes = await book(sheets(), names());
	const renamed = await part(await changeSheets(bytes, { kind: "rename", sheet: "Data", name: "My Inputs" }, parseXml, serialize), "xl/worksheets/sheet2.xml");
	assert.match(renamed, /<f>'My Inputs'!Rate\*2\+'My Inputs'!Rate\+'My Inputs'!A1\+\[1\]Data!Rate\+LEN\("Data!Rate"\)\+'My Inputs'!Twice\(3\)<\/f>/);
	// As Excel deletes it: the names still used become the workbook's ([0]!Rate), the unused one goes.
	const deleted = await changeSheets(bytes, { kind: "delete", sheet: "Data" }, parseXml, serialize);
	assert.match(await part(deleted, "xl/worksheets/sheet2.xml"), /<f>\[0\]!Rate\*2\+\[0\]!Rate\+#REF!\+\[1\]Data!Rate\+LEN\("Data!Rate"\)\+\[0\]!Twice\(3\)<\/f>/);
	assert.match(await part(deleted, "xl/workbook.xml"), /<definedNames><definedName name="Rate">#REF!<\/definedName><definedName name="Twice">_xlfn.LAMBDA\(_xlpm.x,_xlpm.x\*2\)<\/definedName><\/definedNames>/);
	// The workbook has a Rate already: the formula finds that one, and the sheet's goes.
	const clash = await changeSheets(await book(sheets(), names(`<definedName name="Rate">Report!$B$1</definedName>`)), { kind: "delete", sheet: "Data" }, parseXml, serialize);
	assert.match(await part(clash, "xl/workbook.xml"), /<definedNames><definedName name="Rate">Report!\$B\$1<\/definedName><definedName name="Twice">/);
	// Cell references and tables aren't names; a sheet's name can be called, as a LAMBDA.
	assert.equal(mapSheetNames("Data!A1+Data!A:C+Data!Twice(1)+Data!Tbl[Col]+[0]!Rate", () => "X"), "Data!A1+Data!A:C+X(1)+Data!Tbl[Col]+[0]!Rate");
});

test("deleting a sheet keeps only the names Excel keeps, and Ingot works out [0]!Name", async () => {
	const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
	const names = `<definedNames><definedName name="A" localSheetId="0">Data!B*2</definedName><definedName name="B" localSheetId="0">Data!$A$1</definedName><definedName name="OnChart" localSheetId="0">Data!$A$1:$A$2</definedName><definedName name="Linked" localSheetId="0">Data!$A$1</definedName></definedNames>`;
	const zip = await JSZip.loadAsync(await book([["Data", `<sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData><drawing r:id="d1"/>`], ["Report", `<sheetData><row r="1"><c r="A1"><f>Data!A+1</f><v>7</v></c></row></sheetData><hyperlinks><hyperlink ref="B1" location="Data!Linked"/></hyperlinks>`]], names));
	zip.file("xl/worksheets/_rels/sheet1.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="d1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
	zip.file("xl/drawings/drawing1.xml", `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>`);
	zip.file("xl/drawings/_rels/drawing1.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="c1" Type="${REL}/chart" Target="../charts/chart1.xml"/></Relationships>`);
	zip.file("xl/charts/chart1.xml", `<?xml version="1.0"?><c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:f>Data!OnChart</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`);
	const out = await changeSheets(await zip.generateAsync({ type: "uint8array" }), { kind: "delete", sheet: "Data" }, parseXml, serialize);
	// As Excel does: A is used on Report, and keeps B, which it uses. The chart went with the sheet, and a link isn't a use.
	assert.match(await part(out, "xl/workbook.xml"), /<definedNames><definedName name="A">\[0\]!B\*2<\/definedName><definedName name="B">#REF!<\/definedName><\/definedNames>/);
	const report = await part(out, "xl/worksheets/sheet2.xml");
	assert.match(report, /<f>\[0\]!A\+1<\/f>/);
	// Excel leaves a link to it as it was.
	assert.match(report, /location="Data!Linked"/);

	const calc = new Calculator(await readWorkbook(await book([["Report", `<sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1"><f>[0]!Rate*2</f><v>0</v></c><c r="C1"><f>[0]!Twice(3)+LEN("[0]!x")</f><v>0</v></c></row></sheetData>`]], `<definedNames><definedName name="Rate">Report!$A$1</definedName><definedName name="Twice">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName></definedNames>`), parseXml));
	assert.equal(calc.value("Report", "B1"), 14);
	assert.equal(calc.value("Report", "C1"), 11);
	calc.free();
});

test("Ingot works out names kept on a sheet, named with their sheet, and names that aren't references", async () => {
	const names = `<definedNames><definedName name="Amt">100</definedName><definedName name="Amt" localSheetId="1">'My Data'!$A$1</definedName><definedName name="Dbl" localSheetId="1">Amt*2</definedName><definedName name="Twice" localSheetId="1">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName><definedName name="Tax">0.5</definedName><definedName name="Taxed">Tax*Report!$A$1</definedName></definedNames>`;
	const cells = (fs: string[]) => `<sheetData><row r="1"><c r="A1"><v>7</v></c>${fs.map((f, i) => `<c r="${String.fromCharCode(66 + i)}1"><f>${f}</f><v>0</v></c>`).join("")}</row></sheetData>`;
	const calc = new Calculator(await readWorkbook(await book([
		["Report", cells(["Amt", "'My Data'!Amt", "'My Data'!Twice(3)", "'My Data'!Dbl", "Taxed+[0]!Amt", "SUM('My Data'!A1:A2)+LEN(\"'My Data'!Amt\")"])],
		["My Data", cells(["Amt", "Dbl", "Twice(4)", "[0]!Amt"])],
	], names), parseXml));
	// "My Data"!A1 is 7; the workbook's Amt is 100.
	assert.deepEqual(["B1", "C1", "D1", "E1", "F1", "G1"].map((r) => calc.value("Report", r)), [100, 7, 6, 14, 103.5, 20]);
	assert.deepEqual(["B1", "C1", "D1", "E1"].map((r) => calc.value("My Data", r)), [7, 14, 8, 100]);
	calc.free();
});

test("a UTF-16 CSV (Excel's Unicode Text) is read and saved as UTF-16", () => {
	const text = "\uFEFFname\tqty\r\nCafé\t3\r\n";
	for (const enc of ["utf-16le", "utf-16be"] as const) {
		const bytes = encodeCsv(text, enc);
		assert.deepEqual([bytes[0], bytes[1]], enc === "utf-16le" ? [0xff, 0xfe] : [0xfe, 0xff]);
		assert.deepEqual(decodeCsv(bytes), { text, encoding: enc });
	}
});

test("GETPIVOTDATA finds an item's subtotal when the pivot table shows subtotals at the bottom", () => {
	const p = (s: string) => parseXml(s);
	const cache = p(`<pivotCacheDefinition ${NS}><cacheFields count="3"><cacheField name="Region"><sharedItems><s v="East"/><s v="West"/></sharedItems></cacheField><cacheField name="City"><sharedItems><s v="A"/><s v="B"/></sharedItems></cacheField><cacheField name="Amt"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>`);
	const def = (top: string) => p(`<pivotTableDefinition ${NS} name="P" outline="1"><location ref="A3:B11" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow"${top}><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisRow"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1"/></pivotFields><rowFields count="2"><field x="0"/><field x="1"/></rowFields><rowItems count="8"><i><x/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i t="default"><x/></i><i><x v="1"/></i><i r="1"><x/></i><i t="default"><x v="1"/></i><i t="grand"><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="Sum of Amt" fld="2"/></dataFields></pivotTableDefinition>`);
	const east = (d: ReturnType<typeof pivotData>) => d!.cells.find(([k]) => k === "sum of amt|region=east")?.[1];
	assert.equal(east(pivotData("S", def(` subtotalTop="0"`), cache)), "B7");
	// East collapsed: its own line shows its total, with nothing under it.
	const collapsed = p(serialize(def(` subtotalTop="0"`)).replace(`<rowItems count="8"><i><x/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i t="default"><x/></i>`, `<rowItems count="5"><i><x/></i>`).replace(`<location ref="A3:B11"`, `<location ref="A3:B8"`));
	assert.equal(east(pivotData("S", collapsed, cache)), "B4");
	// Values as the outer row field, as Excel saves it: each value's heading line is empty, its total is at the bottom.
	const valuesOuter = p(`<pivotTableDefinition ${NS} name="P" outline="1"><location ref="A3:B11" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="2"><field x="-2"/><field x="0"/></rowFields><rowItems count="8"><i><x/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i i="1"><x v="1"/></i><i r="1" i="1"><x/></i><i r="1" i="1"><x v="1"/></i><i t="grand"><x/></i><i t="grand" i="1"><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="2"><dataField name="Sum of Amt" fld="2" baseField="0" baseItem="0"/><dataField name="Count of Amt" fld="2" subtotal="count" baseField="0" baseItem="0"/></dataFields></pivotTableDefinition>`);
	const got = new Map(pivotData("S", valuesOuter, cache)!.cells);
	assert.equal(got.get("sum of amt"), "B10");
	assert.equal(got.get("count of amt"), "B11");
	assert.equal(got.get("sum of amt|region=east"), "B5");
	assert.equal(got.get("count of amt|region=west"), "B9");
});

test("a chart's title is read from its text, not the words its formatting repeats", () => {
	const A = "http://schemas.openxmlformats.org/drawingml/2006/main", C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
	const linked = `<c:chartSpace xmlns:c="${C}" xmlns:a="${A}"><c:chart><c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$A$2:$A$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
	assert.equal(chartFacts(linked, parseXml).title, "Sales");
	const cx = parseXml(`<cx:chartSpace xmlns:cx="${CX}" xmlns:a="${A}"><cx:chart><cx:title pos="t"><cx:tx><cx:txData><cx:v>Old</cx:v></cx:txData></cx:tx><cx:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr b="1"/></a:pPr><a:r><a:rPr b="1"/><a:t>Old</a:t></a:r><a:r><a:t> more</a:t></a:r></a:p></cx:txPr></cx:title><cx:plotArea/></cx:chart></cx:chartSpace>`);
	setTitle(cx, "New");
	const out = serialize(cx);
	assert.equal(chartFacts(out, parseXml).title, "New");
	assert.match(out, /<a:r><a:rPr b="1"\/><a:t>New<\/a:t><\/a:r><\/a:p>/);
	assert.doesNotMatch(out, /Old| more/);
});

test("a chart grouped with shapes can't change kind, which would lose its place in the group", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const xml = await zip.file("xl/drawings/drawing1.xml")!.async("string");
	zip.file("xl/drawings/drawing1.xml", xml.replace(/<graphicFrame>[\s\S]*<\/graphicFrame>/, (g) => `<grpSp><nvGrpSpPr><cNvPr id="2" name="Group 1"/><cNvGrpSpPr/></nvGrpSpPr><grpSpPr/>${g}<sp><nvSpPr><cNvPr id="3" name="Box"/><cNvSpPr txBox="1"/></nvSpPr><spPr/></sp></grpSp>`));
	const grouped = await zip.generateAsync({ type: "uint8array" });
	await assert.rejects(remakeChart(grouped, "xl/charts/chart1.xml", "waterfall", await readWorkbook(grouped, parseXml), parseXml, serialize), ChartEditError);
});

test("saving a filter keeps the buttons Excel hid on other columns", async () => {
	const ws = `<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Qty</t></is></c><c r="C1" t="inlineStr"><is><t>Note</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>a</t></is></c><c r="B2"><v>1</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>b</t></is></c><c r="B3"><v>2</v></c></row></sheetData><autoFilter ref="A1:C3"><filterColumn colId="2" hiddenButton="1"/></autoFilter>`;
	const bytes = await book([["Data", ws]]);
	const sheet = (await readWorkbook(bytes, parseXml)).sheets[0]!;
	const f = readAutoFilter(await part(bytes, "xl/worksheets/sheet1.xml"))!;
	const out = await part(await saveFilter(bytes, sheet, f, { columns: new Map([[1, { values: ["a"], blank: false }]]) }, parseXml, serialize), "xl/worksheets/sheet1.xml");
	assert.match(out, /<autoFilter ref="A1:C3"><filterColumn colId="0"><filters><filter val="a"\/><\/filters><\/filterColumn><filterColumn colId="2" hiddenButton="1"\/><\/autoFilter>/);
});

test("converting an .xls adds empty bordered cells without breaking the rows around them", () => {
	const border = '<border><left style="thin"/><right/><top/><bottom/><diagonal/></border>';
	const looks = { defaultFont: '<font><sz val="10"/></font>', looks: [{ font: '<font><sz val="10"/></font>', fill: '<fill><patternFill patternType="none"/></fill>', border, alignment: "", wrap: false }], sheets: [new Map([["1,1", 0], ["1,2", 0], ["1,3", 0], ["2,1", 0]])] };
	const styles = `<styleSheet><numFmts/><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0"/></cellXfs></styleSheet>`;
	const sheet = `<worksheet><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="C1" t="s"><v>1</v></c></row></sheetData></worksheet>`;
	const out = addLooks(looks as never, styles, [sheet])!.sheets[0]!;
	assert.match(out, /<row r="1"><c r="A1" s="1" t="s"><v>0<\/v><\/c><c r="B1" s="1"\/><c r="C1" s="1" t="s"><v>1<\/v><\/c><\/row><row r="2"><c r="A2" s="1"\/><\/row>/);
	parseXml(out);
});

test("in a workbook counting days from 1904, date formulas give what Excel gave", async () => {
	const s = (r: string, v: string) => `<c r="${r}" t="inlineStr"><is><t>${v}</t></is></c>`;
	// Each with what Excel for the web worked out in such a workbook.
	const cases: [string, number | string][] = [
		["YEAR(A1)", 2024], ["WEEKDAY(A1)", 2], ["YEAR(A4)", 1904], ["YEAR(A5)", "#NUM!"], ["DATE(2024,1,1)", 43830], ["DATEVALUE(A3)", 43834],
		["VALUE(&quot;2024-01-05&quot;)", 43834], ["VALUE(&quot;5&quot;)", 5], ["EOMONTH(A3,1)", 43889], ["WORKDAY(A1,5,B1:B2)", 43839],
		["NETWORKDAYS(A1,A2,B1:B2)", 5], ["_xlfn.DAYS(A3,A1)", 4], ["YEARFRAC(A1,A2+400,1)", 1.1162790697674418], ["COUNTIF(A1:A2,C1)", 1],
		["SUMIF(A1:A2,&quot;&lt;1/3/2024&quot;,A1:A2)", 43830], ["COUNTIF(A1:A2,&quot;&lt;&gt;1/1/2024&quot;)", 1], ["TEXT(A1,C2)", "2024-01-01"],
		["TEXT(A1,&quot;0.00&quot;)", "43830.00"], ["TEXT(A1,&quot;[h]&quot;)", "1051920"], ["TEXT(A1,&quot;mmm d, yyyy;@&quot;)", "Jan 1, 2024"],
		["COUPNCD(A1,A2+400,2)", 43872], ["PRICE(A1,A2+800,0.05,0.06,100,2)", 97.943907246666555], ["SUMPRODUCT(--(YEAR(A1:A2)=2024))", 2],
		["DATE(1904,1,1)", 0], ["DATEDIF(&quot;2024-01-01&quot;,A2,&quot;d&quot;)", 8], ["TEXT(A1,C3)", "43830"],
	];
	const fixed = [`<c r="A1"><v>43830</v></c><c r="B1"><v>43831</v></c>${s("C1", "&gt;=1/3/2024")}`, `<c r="A2"><v>43838</v></c><c r="B2"><v>43832</v></c>${s("C2", "yyyy-mm-dd")}`, `${s("A3", "2024-01-05")}${s("C3", "General")}`, "", `<c r="A5"><v>-1</v></c>`];
	const rows = cases.map(([f], i) => `<row r="${i + 1}">${fixed[i] ?? ""}<c r="E${i + 1}"><f>${f}</f></c></row>`).join("");
	const zip = await JSZip.loadAsync(await book([["T", `<sheetData>${rows}</sheetData>`]]));
	zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml")!.async("string")).replace("<sheets>", `<workbookPr date1904="1"/><sheets>`));
	const wb = await readWorkbook(await zip.generateAsync({ type: "uint8array" }), parseXml);
	assert.equal(wb.date1904, true);
	const calc = new Calculator(wb);
	const got = cases.map((_, i) => calc.value("T", `E${i + 1}`));
	cases.forEach(([f, want], i) => {
		const v = got[i];
		if (typeof want === "number" && typeof v === "number") assert.ok(Math.abs(v - want) < 1e-9 * Math.max(1, Math.abs(want)), `${f}: ${v}`);
		else assert.equal(v, want, f);
	});
	calc.free();
});

test("a range between two names kept on a sheet, and a LET naming its own Rate, still work", async () => {
	const names = `<definedNames><definedName name="Start" localSheetId="0">T!$A$1</definedName><definedName name="End" localSheetId="0">T!$A$2</definedName><definedName name="Rate" localSheetId="0">0.07</definedName><definedName name="Tax">0.5</definedName></definedNames>`;
	const calc = new Calculator(await readWorkbook(await book([["T", `<sheetData><row r="1"><c r="A1"><v>3</v></c><c r="B1"><f>SUM(Start:End)</f><v>0</v></c></row><row r="2"><c r="A2"><v>4</v></c></row></sheetData>`]], names), parseXml));
	assert.equal(calc.value("T", "B1"), 7);
	calc.setMany("T", [{ ref: "C1", input: "=LET(Rate,5,Rate*2)" }, { ref: "C2", input: "=LAMBDA(Tax,Tax*2)(3)" }, { ref: "C3", input: "=Rate+Tax" }]);
	assert.deepEqual(["C1", "C2", "C3"].map((r) => calc.value("T", r)), [10, 6, 0.57]);
	calc.free();
});

test("conditional formatting's formulas get a sheet's own names and 1904's dates too", async () => {
	const zip = await JSZip.loadAsync(await book([["T", `<sheetData><row r="1"><c r="A1"><v>43830</v></c></row></sheetData>`]], `<definedNames><definedName name="Rate" localSheetId="0">0.07</definedName></definedNames>`));
	zip.file("xl/workbook.xml", (await zip.file("xl/workbook.xml")!.async("string")).replace("<sheets>", `<workbookPr date1904="1"/><sheets>`));
	const calc = new Calculator(await readWorkbook(await zip.generateAsync({ type: "uint8array" }), parseXml));
	assert.deepEqual(calc.evaluate(["YEAR('T'!A1)=2024", "Rate*2", "'T'!A1=DATE(2024,1,1)"], "T"), [true, 0.14, true]);
	calc.free();
});
