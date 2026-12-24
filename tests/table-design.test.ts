import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { RuleError, addTable } from "../src/rules";
import { TABLE_STYLES, changeTable, styleSwatch, typedRange } from "../src/table-design";
import type { TableChange } from "../src/table-design";
import { applyEdits } from "../src/xlsx-write";
import { readWorkbook } from "../src/xlsx";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (data: Uint8Array, name: string) => (await (await JSZip.loadAsync(data)).file(name)?.async("string")) ?? "";
const table = (data: Uint8Array) => part(data, "xl/tables/table1.xml");
const change = (data: Uint8Array, c: TableChange) => changeTable(data, "Table1", c, parseXml, serialize);
const cell = async (data: Uint8Array, ref: string) => (await readWorkbook(data, parseXml)).sheets[0]!.cells.get(ref);

/** Budget's Category, Jan and Feb as Table1 (A1:C4). */
async function budget(): Promise<Uint8Array> {
	return (await addTable(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")), "Budget", { r1: 1, c1: 1, r2: 4, c2: 3 }, ["Category", "Jan", "Feb"], parseXml, serialize)).bytes;
}

test("the totals row: on as Excel turns it on, off, and on again with what it had", async () => {
	const src = await budget();
	let wb = await change(src, { option: "totals", on: true });
	let xml = await table(wb);
	assert.match(xml, /<table [^>]*ref="A1:C5" totalsRowCount="1"><autoFilter ref="A1:C4"\/>/);
	assert.doesNotMatch(xml, /totalsRowShown/);
	assert.match(xml, /<tableColumn id="1" name="Category" totalsRowLabel="Total"\/><tableColumn id="2" name="Jan"\/><tableColumn id="3" name="Feb" totalsRowFunction="sum"\/>/);
	assert.equal((await cell(wb, "A5"))?.value, "Total");
	assert.deepEqual([(await cell(wb, "C5"))?.formula, (await cell(wb, "C5"))?.value], ["SUBTOTAL(109,Table1[Feb])", 2140.25]);
	const read = await readWorkbook(wb, parseXml);
	assert.deepEqual([read.tables![0]!.ref, read.tables![0]!.totalsRows], ["A1:C5", 1]);
	// Off: the row's cells are cleared; the columns keep their totals for next time.
	wb = await change(wb, { option: "totals", on: false });
	xml = await table(wb);
	assert.match(xml, /ref="A1:C4"/);
	assert.doesNotMatch(xml, /totalsRowCount/);
	assert.match(xml, /totalsRowFunction="sum"/);
	assert.equal(await cell(wb, "A5"), undefined);
	assert.equal((await cell(wb, "C5"))?.formula, undefined);
	// A column of text is counted; the functions a table had come back.
	const texty = await applyEdits(src, [{ sheet: "Budget", ref: "C3", value: "n/a" }], parseXml, serialize);
	assert.match(await table(await change(texty, { option: "totals", on: true })), /name="Feb" totalsRowFunction="count"/);
	const back = await change(wb, { option: "totals", on: true });
	assert.equal((await cell(back, "C5"))?.formula, "SUBTOTAL(109,Table1[Feb])");
	// Not over something in the row below.
	const blocked = await applyEdits(src, [{ sheet: "Budget", ref: "B5", value: "x" }], parseXml, serialize);
	await assert.rejects(change(blocked, { option: "totals", on: true }), (e) => e instanceof RuleError && /row under the table isn't empty \(B5\)/.test(e.message));
});

test("Resize Table: columns added with their headings, taken away, rows added, and Excel's refusals", async () => {
	const src = await budget();
	let wb = await change(src, { resize: { r1: 1, c1: 1, r2: 4, c2: 5 } });
	let xml = await table(wb);
	assert.match(xml, /ref="A1:E4"/);
	assert.match(xml, /<autoFilter ref="A1:E4"\/>/);
	assert.match(xml, /<tableColumns count="5">.*<tableColumn id="4" name="Total"\/><tableColumn id="5" name="Share"\/><\/tableColumns>/);
	assert.deepEqual((await readWorkbook(wb, parseXml)).tables![0]!.columns, ["Category", "Jan", "Feb", "Total", "Share"]);
	// Blank headings become Column6 and so on, written in their cells; rows can be added under.
	wb = await change(wb, { resize: { r1: 1, c1: 1, r2: 7, c2: 6 } });
	xml = await table(wb);
	assert.match(xml, /ref="A1:F7"/);
	assert.match(xml, /<tableColumn id="6" name="Column6"\/>/);
	assert.equal((await cell(wb, "F1"))?.value, "Column6");
	// Smaller again; a filter's columns follow the left edge.
	wb = await change(wb, { resize: { r1: 1, c1: 1, r2: 4, c2: 2 } });
	assert.match(await table(wb), /ref="A1:B4"[^>]*><autoFilter ref="A1:B4"\/><tableColumns count="2"><tableColumn id="1" name="Category"\/><tableColumn id="2" name="Jan"\/><\/tableColumns>/);
	await assert.rejects(change(src, { resize: { r1: 2, c1: 1, r2: 4, c2: 3 } }), /headers must stay in row 1/);
	await assert.rejects(change(src, { resize: { r1: 1, c1: 5, r2: 4, c2: 6 } }), /overlap/);
	// A column a formula reads by name stays.
	const read = await applyEdits(src, [{ sheet: "Budget", ref: "G2", value: 0, formula: "SUM(Table1[Feb])" }], parseXml, serialize);
	await assert.rejects(change(read, { resize: { r1: 1, c1: 1, r2: 4, c2: 2 } }), /reads the column Feb/);
	const totals = await change(src, { option: "totals", on: true });
	await assert.rejects(change(totals, { resize: { r1: 1, c1: 1, r2: 7, c2: 3 } }), /totals row first/);
	assert.match(await table(await change(totals, { resize: { r1: 1, c1: 1, r2: 5, c2: 4 } })), /ref="A1:D5" totalsRowCount="1"><autoFilter ref="A1:D4"\/>/);
	assert.deepEqual(typedRange("=$A$1:$D$20"), { r1: 1, c1: 1, r2: 20, c2: 4 });
	assert.deepEqual(typedRange("Budget!B2:C3"), { r1: 2, c1: 2, r2: 3, c2: 3 });
	assert.equal(typedRange("nope"), null);
});

test("style options, filter buttons, the header row and the style", async () => {
	const src = await budget();
	let wb = await change(src, { option: "rowStripes", on: false });
	wb = await change(wb, { option: "columnStripes", on: true });
	wb = await change(wb, { option: "firstColumn", on: true });
	assert.match(await table(wb), /<tableStyleInfo name="TableStyleMedium2" showFirstColumn="1" showLastColumn="0" showRowStripes="0" showColumnStripes="1"\/>/);
	wb = await change(wb, { style: "TableStyleLight9" });
	assert.match(await table(wb), /<tableStyleInfo name="TableStyleLight9" /);
	assert.deepEqual((await readWorkbook(wb, parseXml)).tables![0]!.style, { name: "TableStyleLight9", rowStripes: false, columnStripes: true, firstColumn: true, lastColumn: false });
	assert.doesNotMatch(await table(await change(wb, { style: null })), /name="TableStyle/);
	await assert.rejects(change(wb, { style: "Fancy" }), RuleError);
	// Filter buttons off and on.
	wb = await change(src, { option: "filter", on: false });
	assert.doesNotMatch(await table(wb), /autoFilter/);
	assert.equal((await readWorkbook(wb, parseXml)).tables![0]!.filterButtons, false);
	wb = await change(wb, { option: "filter", on: true });
	assert.match(await table(wb), /ref="A1:C4"[^>]*><autoFilter ref="A1:C4"\/><tableColumns/);
	// The header row off: the table starts a row lower, its headings cleared; on again, they're back.
	wb = await change(src, { option: "header", on: false });
	let xml = await table(wb);
	assert.match(xml, /ref="A2:C4"/);
	assert.match(xml, /headerRowCount="0"/);
	assert.doesNotMatch(xml, /autoFilter/);
	assert.equal(await cell(wb, "B1"), undefined);
	await assert.rejects(change(wb, { option: "filter", on: true }), /header row first/);
	wb = await change(wb, { option: "header", on: true });
	xml = await table(wb);
	assert.match(xml, /ref="A1:C4"/);
	assert.doesNotMatch(xml, /headerRowCount/);
	assert.match(xml, /<autoFilter ref="A1:C4"\/>/);
	assert.equal((await cell(wb, "B1"))?.value, "Jan");
});

test("the style picker's styles and swatches", () => {
	assert.deepEqual(TABLE_STYLES.map((g) => g.names.length), [21, 28, 11]);
	assert.equal(TABLE_STYLES[1]!.names[1], "TableStyleMedium2");
	const m2 = styleSwatch("TableStyleMedium2");
	assert.equal(m2.header, "#4472c4");
	assert.equal(styleSwatch("TableStyleLight9").header, "#4472c4");
	for (const g of TABLE_STYLES) for (const n of g.names) assert.match(styleSwatch(n).band1, /^#[0-9a-f]{6}$/, n);
});

test("Resize Table: a number heading in a new column becomes text, as Excel keeps headings", async () => {
	const { addTable } = await import("../src/rules");
	const { applyEdits } = await import("../src/xlsx-write");
	const src = (await addTable(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")), "Budget", { r1: 1, c1: 1, r2: 4, c2: 3 }, ["Category", "Jan", "Feb"], parseXml, serialize)).bytes;
	const withNum = await applyEdits(src, [{ sheet: "Budget", ref: "F1", value: 2024 }], parseXml, serialize);
	const out = await changeTable(withNum, "Table1", { resize: { r1: 1, c1: 1, r2: 4, c2: 6 } }, parseXml, serialize);
	const f1 = (await readWorkbook(out, parseXml)).sheets[0]!.cells.get("F1");
	assert.equal(f1?.value, "2024");
	assert.match((await (await JSZip.loadAsync(out)).file("xl/tables/table1.xml")!.async("string")), /<tableColumn id="\d+" name="2024"\/>/);
});

test("a resize won't take out a column a slicer, a name or a rule reads", async () => {
	const t = salesTable("A1:B2", ["Qty", "Reg"]);
	const book = (wb: string, sheet: string, parts: Record<string, string> = {}) => smallBook({ S: rowsXml({ 1: { A: "Qty", B: "Reg" }, 2: { A: 1, B: 2 } }) + sheet + TABLE_PART }, { ...t, wb, parts: { ...t.parts, ...parts } });
	const resize = async (b: Promise<Uint8Array>, c1: number, c2: number) => changeTable(await b, "Sales", { resize: { r1: 1, c1, r2: 2, c2 } }, parseXml, serialize);
	const slicer = { "xl/slicerCaches/slicerCache1.xml": '<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="Slicer_Reg" sourceName="Reg"><extLst><x:ext xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x15:tableSlicerCache xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" tableId="1" column="2"/></x:ext></extLst></slicerCacheDefinition>' };
	const name = "<definedNames><definedName name=\"Regs\">Sales[Reg]</definedName></definedNames>";
	const rule = '<conditionalFormatting sqref="D1"><cfRule type="expression" priority="1"><formula>SUM(INDIRECT("Sales[Qty]"),Sales[Reg])&gt;1</formula></cfRule></conditionalFormatting>';
	await assert.rejects(resize(book("", "", slicer), 1, 1), (e: Error) => e instanceof RuleError && /^A slicer filters the column Reg\./.test(e.message));
	await assert.rejects(resize(book(name, ""), 1, 1), /The name Regs reads the column Reg\./);
	await assert.rejects(resize(book("", rule), 1, 1), /A formatting rule or validation reads the column Reg\./);
	// The other column can go.
	for (const b of [book("", "", slicer), book(name, "")]) assert.match(await table(await resize(b, 2, 2)), /ref="B1:B2"/);
});
