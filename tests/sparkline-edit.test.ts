import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { SparklineError, beside, changeSparklines, clearSparklines, insertSparklines, newLook, sparklineBlock, sparklineLines, sparklinesIn, typedNumber } from "../src/sparkline-edit";
import { sparklineValues } from "../src/sparklines";
import { readWorkbook } from "../src/xlsx";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const budget = () => new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
const three = () => new Uint8Array(readFileSync("tests/fixtures/sparklines.xlsx"));
const sheetXml = async (b: Uint8Array, n = 1) => (await JSZip.loadAsync(b)).file(`xl/worksheets/sheet${n}.xml`)!.async("string");
const S = [{ name: "S" }, { name: "My data" }];

test("a cell for each row or column of the data, checked as Excel checks it", () => {
	assert.deepEqual(sparklineLines("B2:G3", "H2:H3", "S", S), [{ cell: "H2", data: "S!B2:G2" }, { cell: "H3", data: "S!B3:G3" }]);
	assert.deepEqual(sparklineLines("'My data'!$B$2:$C$9", "b10:c10", "S", S), [{ cell: "B10", data: "'My data'!B2:B9" }, { cell: "C10", data: "'My data'!C2:C9" }]);
	// A square block: a column of cells takes its rows, a row its columns.
	assert.equal(sparklineLines("A1:B2", "D1:D2", "S", S)[1]!.data, "S!A2:B2");
	assert.equal(sparklineLines("A1:B2", "A4:B4", "S", S)[1]!.data, "S!B1:B2");
	// One cell takes the whole of a row or a column.
	assert.equal(sparklineLines("A1:A9", "C1", "S", S)[0]!.data, "S!A1:A9");
	assert.equal(sparklineLines("A1:F1", "G1", "S", S)[0]!.data, "S!A1:F1");
	const no = (data: string, at: string, why: RegExp, sheets: Parameters<typeof sparklineLines>[3] = S) => assert.throws(() => sparklineLines(data, at, "S", sheets), (e: Error) => e instanceof SparklineError && why.test(e.message));
	no("B2:G6", "H2:H4", /5 or 6, not 3/);
	no("B2:G6", "H2:I6", /one row or one column/);
	no("B2:G6", "", /cells the sparklines go in/);
	no("words", "H2", /cells to draw/);
	no("Gone!B2:G2", "H2", /no sheet named "Gone"/);
	no("B2:G2", "'My data'!H2", /sheet that's open/);
	no("B2:G3", "H2:H3", /merged/, [{ name: "S", merges: [{ r1: 2, c1: 8, r2: 3, c2: 8 }] }]);
	assert.equal(beside({ r1: 2, c1: 2, r2: 6, c2: 7 }), "H2:H6");
});

test("new sparklines are written as Excel writes them, and read back as made", async () => {
	const wb = await readWorkbook(budget(), parseXml), name = wb.sheets[0]!.name;
	const b = await insertSparklines(budget(), name, { data: "B2:C4", at: "E2:E4" }, wb.sheets, parseXml, serialize);
	const xml = await sheetXml(b);
	assert.match(xml, /<extLst><ext uri="\{05C60535-1F16-4fd2-B633-F4F36F0B64E0\}" xmlns:x14="[^"]*"><x14:sparklineGroups xmlns:xm="[^"]*"><x14:sparklineGroup displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF376092"\/><x14:colorNegative rgb="FFD00000"\/><x14:colorAxis rgb="FF000000"\/><x14:colorMarkers rgb="FFD00000"\/><x14:colorFirst rgb="FFD00000"\/><x14:colorLast rgb="FFD00000"\/><x14:colorHigh rgb="FFD00000"\/><x14:colorLow rgb="FFD00000"\/><x14:sparklines><x14:sparkline><xm:f>Budget!B2:C2<\/xm:f><xm:sqref>E2<\/xm:sqref>/);
	assert.match(xml, /<\/extLst><\/worksheet>$/);
	const group = (await readWorkbook(b, parseXml)).sheets[0]!.sparklines![0]!;
	const { lines, ...look } = group;
	assert.deepEqual(look, newLook());
	assert.deepEqual(sparklineBlock(group, name, wb.sheets), { data: "Budget!B2:C4", at: "E2:E4" });
	assert.equal(lines.length, 3);
	// Others put in the same cells take their place.
	const again = await insertSparklines(b, name, { data: "B2:C2", at: "E2", type: "column", show: { high: true }, min: { type: "group" }, max: { type: "custom", value: 50 }, empty: "zero", rightToLeft: true }, wb.sheets, parseXml, serialize);
	assert.match(await sheetXml(again), /<x14:sparklineGroup manualMax="50" type="column" high="1" minAxisType="group" maxAxisType="custom" rightToLeft="1">/);
	const groups = (await readWorkbook(again, parseXml)).sheets[0]!.sparklines!;
	assert.deepEqual(groups.map((g) => [g.type, g.empty, g.lines.map((l) => l.cell).join()]), [["line", "gap", "E3,E4"], ["column", "zero", "E2"]]);
	await assert.rejects(insertSparklines(b, name, { data: "B2:C2", at: "E2", weight: NaN }, wb.sheets, parseXml, serialize), /width/);
	await assert.rejects(insertSparklines(b, name, { data: "B2:C2", at: "E2", max: { type: "custom", value: NaN } }, wb.sheets, parseXml, serialize), /highest/);
});

test("a group Excel made changes its look, data and place, keeping the rest", async () => {
	const wb = await readWorkbook(three(), parseXml);
	const sheet = wb.sheets[2]!;
	const b = await changeSparklines(three(), sheet.name, "L3", { type: "column", colors: { series: "#00AA00" }, show: { high: true }, weight: 2 }, wb.sheets, parseXml, serialize);
	const g = (await readWorkbook(b, parseXml)).sheets[2]!.sparklines!;
	assert.equal(g.length, 3);
	assert.deepEqual([g[2]!.type, g[2]!.colors.series, g[2]!.show.high, g[2]!.weight, g[2]!.lines.length], ["column", "#00aa00", true, 2, 10]);
	assert.match(await sheetXml(b, 3), /<x14:sparklineGroup [^>]*xr2:uid="\{90089D80/);
	// Moved over another group's cells, it takes them.
	const moved = await changeSparklines(b, sheet.name, "L3", { data: "Sheet3!A1:J2", at: "M1:M2" }, wb.sheets, parseXml, serialize);
	const after = (await readWorkbook(moved, parseXml)).sheets[2]!.sparklines!;
	assert.deepEqual(after.map((x) => x.lines.length), [10, 8, 2]);
	await assert.rejects(changeSparklines(b, sheet.name, "Z9", { weight: 1 }, wb.sheets, parseXml, serialize), /changed since/);
});

test("clearing some leaves the others, and clearing the group takes them all and what held them", async () => {
	const wb = await readWorkbook(three(), parseXml), sheet = wb.sheets[2]!;
	const rect = { r1: 1, c1: 12, r2: 2, c2: 12 };
	assert.deepEqual(sparklinesIn(sheet.sparklines, rect).map((x) => [x.cell, x.group.type]), [["L1", "line"]]);
	const some = await clearSparklines(three(), sheet.name, rect, false, parseXml, serialize);
	assert.deepEqual((await readWorkbook(some, parseXml)).sheets[2]!.sparklines!.map((g) => g.lines.length), [10, 10, 8]);
	const none = await clearSparklines(three(), sheet.name, { r1: 5, c1: 12, r2: 5, c2: 14 }, true, parseXml, serialize);
	assert.doesNotMatch(await sheetXml(none, 3), /extLst|sparkline/);
});

test("cells in hidden rows and columns aren't drawn unless the group says so, and no setting for empty cells means zero", async () => {
	const wb = await readWorkbook(three(), parseXml), sheet = wb.sheets[2]!;
	sheet.hiddenCols = new Set([2, 3]);
	assert.equal(sparklineValues("Sheet3!A1:J1", wb.sheets, sheet).length, 8);
	assert.equal(sparklineValues("Sheet3!A1:J1", wb.sheets, sheet, true).length, 10);
	const zip = await JSZip.loadAsync(three());
	zip.file("xl/worksheets/sheet3.xml", (await zip.file("xl/worksheets/sheet3.xml")!.async("string")).replace(/ displayEmptyCellsAs="gap"/g, ""));
	assert.equal((await readWorkbook(await zip.generateAsync({ type: "uint8array" }), parseXml)).sheets[2]!.sparklines![0]!.empty, "zero");
});

test("a Strict workbook takes sparklines and stays Strict", async () => {
	const b = new Uint8Array(readFileSync("tests/fixtures/poi-strict.xlsx")), wb = await readWorkbook(b, parseXml);
	const out = await insertSparklines(b, wb.sheets[0]!.name, { data: "A1:C1", at: "E1" }, wb.sheets, parseXml, serialize);
	assert.equal((await readWorkbook(out, parseXml)).sheets[0]!.sparklines!.length, 1);
	assert.match(await sheetXml(out), /purl\.oclc\.org\/ooxml\/spreadsheetml\/main/);
});

test("numbers typed in the sparkline window", () => {
	for (const [text, n] of [["1,000", 1000], [" -12,345,678.5 ", -12345678.5], ["1,5", 1.5], ["0,125", 0.125], ["2.25", 2.25], ["1000", 1000]] as const) assert.equal(typedNumber(text), n, text);
	for (const text of ["", " ", "x", "1,00,0"]) assert.ok(Number.isNaN(typedNumber(text)), text);
});
