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
	const names = `<definedNames><definedName name="Rate" localSheetId="0">Data!$A$1</definedName></definedNames>`;
	const bytes = await book([["Data", `<sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData>`], ["Report", `<sheetData><row r="1"><c r="A1"><f>Data!Rate*2+'Data'!Rate+Data!A1+[1]Data!Rate+LEN("Data!Rate")</f><v>9</v></c></row></sheetData>`]], names);
	const renamed = await part(await changeSheets(bytes, { kind: "rename", sheet: "Data", name: "My Inputs" }, parseXml, serialize), "xl/worksheets/sheet2.xml");
	assert.match(renamed, /<f>'My Inputs'!Rate\*2\+'My Inputs'!Rate\+'My Inputs'!A1\+\[1\]Data!Rate\+LEN\("Data!Rate"\)<\/f>/);
	const deleted = await part(await changeSheets(bytes, { kind: "delete", sheet: "Data" }, parseXml, serialize), "xl/worksheets/sheet2.xml");
	assert.match(deleted, /<f>#REF!\*2\+#REF!\+#REF!\+\[1\]Data!Rate\+LEN\("Data!Rate"\)<\/f>/);
	// Cell references and functions aren't names.
	assert.equal(mapSheetNames("Data!A1+Data!A:C+Data!SUM(1)+Data!Tbl[Col]", () => "X"), "Data!A1+Data!A:C+Data!SUM(1)+Data!Tbl[Col]");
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
