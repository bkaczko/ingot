import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { RuleError, addTable } from "../src/rules";
import { TABLE_STYLES, changeTable, growTable, styleSwatch, typedRange } from "../src/table-design";
import type { TableChange } from "../src/table-design";
import { applyFormat } from "../src/styles";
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
	// Blank headings become Column1 and so on, written in their cells; rows can be added under.
	wb = await change(wb, { resize: { r1: 1, c1: 1, r2: 7, c2: 6 } });
	xml = await table(wb);
	assert.match(xml, /ref="A1:F7"/);
	assert.match(xml, /<tableColumn id="6" name="Column1"\/>/);
	assert.equal((await cell(wb, "F1"))?.value, "Column1");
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

/** The table Sales on A1:C4, its last column worked out, with what reads it on its sheet and another, and a chart. */
async function growing(more: Record<number, Record<string, string | number | [string, number]>> = {}): Promise<Uint8Array> {
	const t = salesTable("A1:C4", ["Item", "Qty", "Twice"], { Twice: "B2*2" });
	const rows = rowsXml({
		1: { A: "Item", B: "Qty", C: "Twice" }, 2: { A: "a", B: 1, C: ["B2*2", 2] }, 3: { A: "b", B: 2, C: ["B3*2", 4] }, 4: { A: "c", B: 3, C: ["B4*2", 6] },
		8: { E: ["SUM(B2:B4)", 6], F: ["SUM(B2:B3)", 3], G: ["SUM(B1:B4)", 6], H: ["SUM($A$2:$C$4)", 18], I: ["SUM(Sales[Qty])", 6] }, ...more,
	});
	const rules = '<conditionalFormatting sqref="B2:B4 E8"><cfRule type="cellIs" priority="1" operator="greaterThan"><formula>2</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="B2:B4 D9"><formula1>$A$2:$A$4</formula1></dataValidation></dataValidations>';
	return smallBook({ S: rows + rules + TABLE_PART, T: rowsXml({ 1: { A: ["SUM(S!B2:B4)", 6] } }) }, {
		...t, wb: "<definedNames><definedName name=\"Items\">S!$A$2:$A$4</definedName></definedNames>",
		parts: { ...t.parts, "xl/charts/chart1.xml": '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:f>S!$B$2:$B$4</c:f><c:f>S!$B$1</c:f></c:chartSpace>' },
	});
}
const under = { r1: 5, c1: 2, r2: 5, c2: 2 };
const typeIn = (b: Uint8Array, ref: string, value: number | string) => applyEdits(b, [{ sheet: "S", ref, value }], parseXml, serialize);

test("a row typed under a table joins it: its formulas, rules and whatever reads whole columns take it in, as in Excel", async () => {
	const out = await growTable(await typeIn(await growing(), "B5", 10), "S", under, parseXml, serialize);
	const wb = await readWorkbook(out, parseXml), f = (s: number, ref: string) => wb.sheets[s]!.cells.get(ref)?.formula;
	assert.equal(wb.tables![0]!.ref, "A1:C5");
	assert.equal(f(0, "C5"), "B5*2");
	assert.deepEqual(["C4", "E8", "F8", "G8", "H8", "I8"].map((r) => f(0, r)), ["B4*2", "SUM(B2:B5)", "SUM(B2:B3)", "SUM(B1:B5)", "SUM($A$2:$C$5)", "SUM(Sales[Qty])"]);
	assert.equal(f(1, "A1"), "SUM(S!B2:B5)");
	assert.equal(wb.names[0]!.formula, "S!$A$2:$A$5");
	const zip = await JSZip.loadAsync(out), xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(xml, /<conditionalFormatting sqref="B2:B5 E8">/);
	assert.match(xml, /sqref="B2:B5 D9"><formula1>\$A\$2:\$A\$5</);
	assert.match(await zip.file("xl/charts/chart1.xml")!.async("string"), /S!\$B\$2:\$B\$5<.*S!\$B\$1</);
	assert.match(await zip.file("xl/tables/table1.xml")!.async("string"), /<autoFilter ref="A1:C5"/);
});

test("a column typed beside a table joins it with a heading; nothing does beside other cells, or once it's in", async () => {
	const right = { r1: 3, c1: 4, r2: 3, c2: 4 };
	const wide = await readWorkbook(await growTable(await typeIn(await growing(), "D3", "x"), "S", right, parseXml, serialize), parseXml);
	assert.equal(wide.tables![0]!.ref, "A1:D4");
	assert.equal(wide.sheets[0]!.cells.get("D1")?.value, "Column1");
	// The row under it has a note already.
	const noted = await typeIn(await growing({ 5: { A: "note" } }), "B5", 10);
	assert.equal(await growTable(noted, "S", under, parseXml, serialize), noted);
	// Nothing was put there after all.
	const empty = await growing();
	assert.equal(await growTable(empty, "S", under, parseXml, serialize), empty);
	const grown = await growTable(await typeIn(await growing(), "B5", 10), "S", under, parseXml, serialize);
	assert.equal(await growTable(grown, "S", under, parseXml, serialize), grown);
});

test("a table's column formula that reads the whole column takes the new row in, in every row, as in Excel", async () => {
	const share = (row: number, last = 4) => `B${row}/SUM($B$2:B$${last})`;
	const t = salesTable("A1:D4", ["Item", "Qty", "Share", "Run"], { Share: share(2), Run: "SUM($B$2:B2)" });
	const row = (r: number, qty: number, run: number) => ({ A: "x", B: qty, C: [share(r), qty / 4] as [string, number], D: [`SUM($B$2:B${r})`, run] as [string, number] });
	const book = await smallBook({ S: rowsXml({ 1: { A: "Item", B: "Qty", C: "Share", D: "Run" }, 2: row(2, 1, 1), 3: row(3, 1, 2), 4: row(4, 2, 4) }) + TABLE_PART }, t);
	const out = await growTable(await typeIn(book, "B5", 4), "S", under, parseXml, serialize);
	const cells = (await readWorkbook(out, parseXml)).sheets[0]!.cells;
	assert.deepEqual([2, 3, 4, 5].map((r) => cells.get(`C${r}`)?.formula), [2, 3, 4, 5].map((r) => share(r, 5)));
	// A running total still stops at its own row.
	assert.deepEqual([2, 4, 5].map((r) => cells.get(`D${r}`)?.formula), ["SUM($B$2:B2)", "SUM($B$2:B4)", "SUM($B$2:B5)"]);
	assert.match(await table(out), /<calculatedColumnFormula>B2\/SUM\(\$B\$2:B\$5\)</);
});

test("a new row takes its columns' formats, over the one typing a date gives, and from blank cells too", async () => {
	const at = (r: number, c: number) => ({ r1: r, c1: c, r2: r, c2: c });
	const format = (b: Uint8Array, r: number, c: number, change: Parameters<typeof applyFormat>[3]) => applyFormat(b, "Budget", at(r, c), change, parseXml, serialize);
	const put = (b: Uint8Array, ref: string, value: number) => applyEdits(b, [{ sheet: "Budget", ref, value }], parseXml, serialize);
	const base = (await addTable(await budget(), "Budget", { r1: 20, c1: 1, r2: 21, c2: 2 }, ["x", "y"], parseXml, serialize)).bytes;
	let b = await format(await format(base, 21, 1, { numFmt: "d-mmm", bold: true }), 21, 2, { fill: "#FFFF00" });
	b = await format(await put(b, "A22", 46027), 22, 1, { numFmt: "yyyy-mm-dd" });
	const wb = await readWorkbook(await growTable(b, "Budget", { r1: 22, c1: 1, r2: 22, c2: 1 }, parseXml, serialize), parseXml);
	const s = wb.sheets[0]!, look = (ref: string) => wb.styles![s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0]!;
	assert.deepEqual([look("A22").fmt, look("A22").bold, s.cells.get("A22")?.value], ["d-mmm", true, 46027]);
	assert.equal(look("B22").fill, look("B21").fill);
	assert.ok(look("B22").fill);
});

test("another table's column formula that reads the grown column grows with its cells", async () => {
	const t = salesTable("A1:B3", ["Item", "Qty"]);
	const f = (row: number, last = 3) => `F${row}/SUM($B$2:$B$${last})`;
	const other = `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="2" name="Other" displayName="Other" ref="F1:G3"><tableColumns count="2"><tableColumn id="1" name="Q"/><tableColumn id="2" name="S"><calculatedColumnFormula>${f(2)}</calculatedColumnFormula></tableColumn></tableColumns></table>`;
	const book = await smallBook({ S: rowsXml({ 1: { A: "Item", B: "Qty", F: "Q", G: "S" }, 2: { A: "a", B: 1, F: 1, G: [f(2), 0.5] }, 3: { A: "b", B: 1, F: 2, G: [f(3), 1] } }) + '<tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts>' },
		{ rels: { "xl/worksheets/_rels/sheet1.xml.rels": [...t.rels["xl/worksheets/_rels/sheet1.xml.rels"], ["rId2", "table", "../tables/table2.xml"]] }, parts: { ...t.parts, "xl/tables/table2.xml": other } });
	const one = await growTable(await typeIn(book, "B4", 2), "S", { r1: 4, c1: 2, r2: 4, c2: 2 }, parseXml, serialize);
	const two = await growTable(await typeIn(one, "F4", 4), "S", { r1: 4, c1: 6, r2: 4, c2: 6 }, parseXml, serialize);
	const cells = (await readWorkbook(two, parseXml)).sheets[0]!.cells;
	assert.deepEqual([2, 3, 4].map((r) => cells.get(`G${r}`)?.formula), [2, 3, 4].map((r) => f(r, 4)));
});
