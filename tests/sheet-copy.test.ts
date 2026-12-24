import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { copyName, duplicateSheet } from "../src/sheet-copy";
import { SheetError } from "../src/sheets";
import { newThread } from "../src/comments";
import { addCondition, addTable, changeName, convertTable, setValidation } from "../src/rules";
import { readPictures } from "../src/pictures";
import { strictly, tableSlicerBook } from "./slicer-book";
import { applyEdits } from "../src/xlsx-write";
import { readWorkbook } from "../src/xlsx";
import { chartKindsBook } from "./chart-kinds";
import { readCharts } from "../src/chart-read";
import { TABLE_PART, linkedBook, linkedRefs, rowsXml, salesTable, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

async function parts(data: Uint8Array): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(data);
	const out = new Map<string, string>();
	for (const [name, f] of Object.entries(zip.files)) if (!f.dir) out.set(name, await f.async("string"));
	return out;
}

/** The budget fixture (a chart and a note on Budget) with a table, a threaded comment, rules, a check and names. */
export async function richBudget(): Promise<Uint8Array> {
	let b = new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	b = (await addTable(b, "Budget", { r1: 1, c1: 1, r2: 4, c2: 4 }, ["Category", "Jan", "Feb", "Total"], parseXml, serialize)).bytes;
	b = await newThread(b, "Budget", "C3", "Is food right?", "Sam", parseXml, serialize);
	b = await addCondition(b, "Budget", [{ r1: 2, c1: 2, r2: 4, c2: 3 }], { kind: "cellIs", operator: "greaterThan", formulas: ["1000"] }, { fill: "#ffc7ce" }, parseXml, serialize);
	b = await setValidation(b, "Budget", [{ r1: 7, c1: 2, r2: 7, c2: 2 }], { type: "list", formula1: "Budget!$A$2:$A$4", allowBlank: true, arrow: true, errorStyle: "stop" }, parseXml, serialize);
	b = await changeName(b, { next: { name: "Rent", scope: "Budget", formula: "Budget!$B$2" } }, parseXml, serialize);
	b = await changeName(b, { next: { name: "Spend", formula: "Budget!$D$2:$D$4" } }, parseXml, serialize);
	b = await changeName(b, { next: { name: "Worth", scope: "Net Worth", formula: "'Net Worth'!$B$2" } }, parseXml, serialize);
	b = await applyEdits(b, [
		{ sheet: "Budget", ref: "F2", value: 1500, formula: "Budget!B2" },
		{ sheet: "Budget", ref: "F3", value: 3000, formula: "SUM(Table1[Jan])" },
		{ sheet: "Budget", ref: "F4", value: 0, formula: "'Net Worth'!B2" },
	], parseXml, serialize);
	return b;
}

test("a copy's name is Excel's: Budget (2), the next number free, cut to 31 characters", () => {
	assert.equal(copyName("Budget", ["Budget"]), "Budget (2)");
	assert.equal(copyName("Budget", ["Budget", "budget (2)"]), "Budget (3)");
	assert.equal(copyName("Budget (2)", ["Budget", "Budget (2)"]), "Budget (3)");
	assert.equal(copyName("x".repeat(31), ["x".repeat(31)]), `${"x".repeat(27)} (2)`);
});

test("duplicates a sheet with everything it owns, after it, as Excel's Create a copy", async () => {
	const before = await richBudget();
	const { bytes, name } = await duplicateSheet(before, "Budget", parseXml, serialize);
	assert.equal(name, "Budget (2)");
	const wb = await readWorkbook(bytes, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Budget", "Budget (2)", "Net Worth"]);
	const [orig, copy] = [wb.sheets[0]!, wb.sheets[1]!];
	assert.equal(copy.cells.get("A2")?.value, "Rent");
	assert.equal(copy.cells.get("D2")?.formula, "SUM(B2:C2)");
	// References to its own sheet are to the copy; to others, as they were; to its table, to the copy's table.
	assert.equal(copy.cells.get("F2")?.formula, "'Budget (2)'!B2");
	assert.equal(copy.cells.get("F4")?.formula, "'Net Worth'!B2");
	assert.equal(copy.cells.get("F3")?.formula, "SUM(Table13[Jan])");
	assert.equal(orig.cells.get("F3")?.formula, "SUM(Table1[Jan])");
	// The table: a new name (the old with a number, as Excel), id and part.
	const t = wb.tables!.find((x) => x.sheet === "Budget (2)")!;
	assert.deepEqual({ name: t.name, ref: t.ref, columns: t.columns }, { name: "Table13", ref: "A1:D4", columns: ["Category", "Jan", "Feb", "Total"] });
	const p = await parts(bytes);
	assert.match(p.get("xl/tables/table2.xml")!, /<table [^>]*id="2" name="Table13" displayName="Table13" ref="A1:D4"/);
	// Notes, the threaded comment (new ids, its note copy following), rules and checks.
	assert.equal(copy.comments?.get("A1")?.text, orig.comments?.get("A1")?.text);
	assert.equal(copy.comments?.get("C3")?.thread?.[0]?.text, "Is food right?");
	assert.equal(copy.comments?.get("C3")?.thread?.[0]?.author, "Sam");
	const tcOld = /id="(\{[^}]+\})"/.exec(p.get("xl/threadedComments/threadedComment1.xml")!)![1]!;
	const tcNew = /id="(\{[^}]+\})"/.exec(p.get("xl/threadedComments/threadedComment2.xml")!)![1]!;
	assert.notEqual(tcOld, tcNew);
	const copyRels = p.get("xl/worksheets/_rels/sheet3.xml.rels")!;
	const notesPath = /Target="\.\.\/([^"]*comment[^"]*\.xml)"[^>]*\/>/.exec(copyRels.replace(/threadedComments\/[^"]*/, ""))![1]!;
	assert.match(p.get(`xl/${notesPath}`)!, new RegExp(`tc=${tcNew.replace(/[{}]/g, "\\$&")}`));
	assert.deepEqual(copy.conditions?.map((c) => c.ranges), orig.conditions?.map((c) => c.ranges));
	assert.equal(copy.validations?.[0]?.formula1, "'Budget (2)'!$A$2:$A$4");
	// Its drawing and chart are its own, and the chart reads the copy's cells.
	assert.match(copyRels, /Target="\.\.\/drawings\/drawing2.xml"/);
	assert.match(p.get("xl/drawings/_rels/drawing2.xml.rels")!, /Target="\.\.\/charts\/chart2.xml"/);
	assert.match(p.get("xl/charts/chart2.xml")!, /'Budget \(2\)'!\$B\$2:\$B\$4/);
	assert.match(p.get("xl/charts/chart1.xml")!, /'Budget'!\$B\$2:\$B\$4/);
	// The VML drawing claims a new block of shape ids.
	const vml = [...p.keys()].filter((k) => k.endsWith(".vml") && p.get(k) !== undefined);
	const blocks = vml.map((k) => /data="(\d+)"/.exec(p.get(k)!)![1]);
	assert.equal(new Set(blocks).size, blocks.length, `${vml.join(", ")}: ${blocks.join(", ")}`);
	// Names: the sheet's own copied for the copy (pointing at it), others moved along.
	const book = p.get("xl/workbook.xml")!;
	assert.match(book, /<definedName name="Rent" localSheetId="0">Budget!\$B\$2<\/definedName><definedName name="Rent" localSheetId="1">'Budget \(2\)'!\$B\$2<\/definedName>/);
	assert.match(book, /<definedName name="Worth" localSheetId="2">/);
	assert.match(book, /<definedName name="Spend">Budget!\$D\$2:\$D\$4<\/definedName>/);
	assert.match(book, /<sheet name="Budget \(2\)" sheetId="3" r:id="rId\d+"\/>/);
	assert.match(book, /activeTab="1"/);
	assert.match(p.get("xl/worksheets/sheet3.xml")!, /tabSelected="1"/);
	assert.doesNotMatch(p.get("xl/worksheets/sheet1.xml")!, /tabSelected="1"/);
	// Every new part has its type.
	const types = p.get("[Content_Types].xml")!;
	for (const part of ["xl/worksheets/sheet3.xml", "xl/drawings/drawing2.xml", "xl/charts/chart2.xml", "xl/tables/table2.xml", "xl/threadedComments/threadedComment2.xml"]) {
		assert.match(types, new RegExp(`PartName="/${part.replace(/\./g, "\\.")}"`), part);
	}
	// The original is untouched.
	assert.equal(orig.comments?.get("C3")?.thread?.[0]?.text, "Is food right?");
	// Copying the copy: Budget (3), a table name of its own.
	const again = await duplicateSheet(bytes, "Budget (2)", parseXml, serialize);
	assert.equal(again.name, "Budget (3)");
	const wb3 = await readWorkbook(again.bytes, parseXml);
	assert.deepEqual(wb3.sheets.map((s) => s.name), ["Budget", "Budget (2)", "Budget (3)", "Net Worth"]);
	assert.equal(new Set(wb3.tables!.map((x) => x.name.toLowerCase())).size, 3);
});

test("a pivot table's copy shares its cache", async () => {
	const pivot = new Uint8Array(readFileSync("tests/fixtures/poi-getpivotdata.xlsx"));
	const wb = await readWorkbook(pivot, parseXml);
	const sheet = wb.pivots![0]!.sheet;
	const { bytes, name } = await duplicateSheet(pivot, sheet, parseXml, serialize);
	const p = await parts(bytes);
	const tables = [...p.keys()].filter((k) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(k));
	assert.equal(tables.length, 2);
	const caches = tables.map((k) => /Target="([^"]+)"/.exec(p.get(k.replace(/([^/]+)$/, "_rels/$1.rels"))!)![1]);
	assert.equal(caches[0], caches[1]);
	assert.equal([...p.keys()].filter((k) => /pivotCacheDefinition\d*\.xml$/.test(k)).length, 1);
	assert.ok((await readWorkbook(bytes, parseXml)).sheets.some((s) => s.name === name));
	await assert.rejects(duplicateSheet(pivot, "Nope", parseXml, serialize), SheetError);
});

test("a copied newer chart (waterfall, treemap…) gets hidden names of its own, reading the copy", async () => {
	const before = new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const { editChart } = await import("../src/chart-edit");
	const wf = await editChart(before, "xl/charts/chart1.xml", { kind: "waterfall", data: "Budget!A1:B4", title: "Steps" }, await readWorkbook(before, parseXml), parseXml, serialize);
	const { bytes } = await duplicateSheet(wf, "Budget", parseXml, serialize);
	const p = await parts(bytes);
	const book = p.get("xl/workbook.xml")!;
	const names = new Map([...book.matchAll(/<definedName [^>]*name="(_xlchart\.v1\.\d+)"[^>]*>([^<]*)</g)].map((m) => [m[1]!, m[2]!]));
	const refs = (path: string) => [...p.get(path)!.matchAll(/<cx:f[^>]*>(_xlchart\.v1\.\d+)<\/cx:f>/g)].map((m) => m[1]!);
	const cxs = [...p.keys()].filter((k) => /^xl\/charts\/chartEx\d+\.xml$/.test(k)).sort();
	assert.equal(cxs.length, 2);
	const [a, b] = cxs.map(refs);
	assert.ok(a!.length && a!.length === b!.length);
	for (const r of a!) assert.match(names.get(r)!, /^Budget!/);
	for (const r of b!) {
		assert.ok(!a!.includes(r));
		assert.match(names.get(r)!, /^'Budget \(2\)'!/);
	}
});

test("a copied drawing's form-control shapes name the copy's VML shapes", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const xml = await zip.file("xl/drawings/drawing1.xml")!.async("string");
	zip.file("xl/drawings/drawing1.xml", xml.replace("<clientData />", `<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" spid="_x0000_s1026"/></a:ext></a:extLst><clientData />`));
	const { bytes } = await duplicateSheet(await zip.generateAsync({ type: "uint8array" }), "Budget", parseXml, serialize);
	const p = await parts(bytes);
	const vml = [...p.entries()].filter(([k]) => k.endsWith(".vml")).map(([, v]) => /_x0000_s(\d+)/.exec(v)![1]).sort();
	const spids = [...p.entries()].filter(([k]) => /^xl\/drawings\/drawing\d+\.xml$/.test(k)).map(([, v]) => /spid="_x0000_s(\d+)"/.exec(v)![1]).sort();
	assert.equal(vml.length, 2);
	assert.deepEqual(spids, vml);
});

test("a copy gets its own of the workbook's names that read the sheet, and its formulas read the copy's names", async () => {
	const book = await smallBook({ Budget: rowsXml({ 1: { A: 100, B: 0.1, C: ["A1*TaxRate", 10], D: ["A1*Budget!LocalRate", 10] } }), Other: "<sheetData/>" }, {
		wb: '<definedNames><definedName name="LocalRate" localSheetId="0">Budget!$B$1</definedName><definedName name="Far">Other!$A$1</definedName><definedName name="TaxRate">Budget!$B$1</definedName></definedNames>',
	});
	const wb = await readWorkbook((await duplicateSheet(book, "Budget", parseXml, serialize)).bytes, parseXml);
	assert.deepEqual(wb.names.map((n) => [n.name, n.scope, n.formula]).sort(), [
		["Far", undefined, "Other!$A$1"],
		["LocalRate", 0, "Budget!$B$1"],
		["LocalRate", 1, "'Budget (2)'!$B$1"],
		["TaxRate", undefined, "Budget!$B$1"],
		["TaxRate", 1, "'Budget (2)'!$B$1"],
	]);
	const copy = wb.sheets.find((s) => s.name === "Budget (2)")!;
	assert.deepEqual([copy.cells.get("C1")?.formula, copy.cells.get("D1")?.formula], ["A1*TaxRate", "A1*'Budget (2)'!LocalRate"]);
});

test("a copy's scale ends, text boxes, form controls and filtered charts read the copy; the original's stay", async () => {
	const out = (await duplicateSheet(await linkedBook(), "S", parseXml, serialize)).bytes;
	const refs = (s: string) => ({ bar: `${s}!$A$5`, scenario: "A5", textBox: `${s}!$A$5`, control: `${s}!$A$5`, vml: `${s}!$A$5`, chart: `${s}!$A$1:$A$5` });
	assert.deepEqual(await linkedRefs(out), refs("S"));
	assert.deepEqual(await linkedRefs(out, 2, 3), refs("'S (2)'"));
});

test("a chart sheet is copied with its chart, after it", async () => {
	const book = await chartKindsBook(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")));
	const { bytes, name } = await duplicateSheet(book, "Chart1", parseXml, serialize);
	const wb = await readWorkbook(bytes, parseXml);
	assert.deepEqual(wb.chartSheets?.map((c) => [c.name, c.at]), [["Chart1", 1], [name, 1]]);
	const charts = (await readCharts(bytes)).filter((c) => c.anchor === null);
	assert.deepEqual(charts.map((c) => c.sheet), ["Chart1", name]);
	const p = await parts(bytes);
	const own = [...p.keys()].filter((k) => /^xl\/chartsheets\/[^/]+\.xml$/.test(k));
	assert.equal(own.length, 2);
	for (const k of own) assert.ok(p.get("[Content_Types].xml")!.includes(`PartName="/${k}"`), k);
});

test("a copy's lists of links have a content type, in a file that names each of its own", async () => {
	const zip = await JSZip.loadAsync(await linkedBook());
	const listed = Object.keys(zip.files).filter((n) => n.endsWith(".rels")).map((n) => `<Override PartName="/${n}" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`).join("");
	const types = (await zip.file("[Content_Types].xml")!.async("string")).replace(/<Default Extension="rels"[^>]*>/, "").replace("</Types>", `${listed}</Types>`);
	zip.file("[Content_Types].xml", types);
	const { bytes } = await duplicateSheet(await zip.generateAsync({ type: "uint8array" }), "S", parseXml, serialize);
	const after = await (await JSZip.loadAsync(bytes)).file("[Content_Types].xml")!.async("string");
	assert.equal(after.match(/<Default Extension="rels" ContentType="application\/vnd\.openxmlformats-package\.relationships\+xml"\/>/g)?.length, 1);
	// One that has it isn't given another.
	const again = await duplicateSheet(await linkedBook(), "S", parseXml, serialize);
	assert.equal((await (await JSZip.loadAsync(again.bytes)).file("[Content_Types].xml")!.async("string")).match(/Extension="rels"/g)?.length, 1);
});

test("a copied sheet's slicers filter the copy's own table or pivot table", async () => {
	const { bytes, name } = await duplicateSheet(await tableSlicerBook(), "S", parseXml, serialize);
	const p = await parts(bytes), wb = await readWorkbook(bytes, parseXml);
	const table = wb.tables!.find((t) => t.sheet === name)!;
	const pics = (await readPictures(bytes, parseXml, wb)).filter((x) => x.slicer);
	assert.deepEqual(pics.map((x) => [x.sheet, x.name, x.slicer!.table]), [["S", "Fruit", "T"], [name, "Fruit", table.name]]);
	assert.match(p.get("xl/slicers/slicer2.xml")!, /<slicer name="Fruit 1" cache="Slicer_Fruit1" caption="Fruit"/);
	assert.match(p.get("xl/slicerCaches/slicerCache2.xml")!, /name="Slicer_Fruit1".*tableId="8" column="1"/);
	// Only the copy's goes when its table becomes cells.
	const plain = await convertTable(bytes, table.name, parseXml, serialize);
	assert.deepEqual((await readPictures(plain, parseXml, await readWorkbook(plain, parseXml))).filter((x) => x.slicer).map((x) => x.sheet), ["S"]);

	const pivot = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	const copy = await duplicateSheet(pivot, "Pie Charts", parseXml, serialize), q = await parts(copy.bytes), was = await parts(pivot);
	const caches = [...q.keys()].filter((k) => /^xl\/slicerCaches\/[^/]+\.xml$/.test(k)), before = [...was.keys()].filter((k) => /^xl\/slicerCaches\/[^/]+\.xml$/.test(k));
	assert.ok(caches.length > before.length);
	for (const k of before) assert.equal(q.get(k), was.get(k));
	const id = /<sheet [^>]*name="Pie Charts \(2\)"[^>]*sheetId="(\d+)"/.exec(q.get("xl/workbook.xml")!)![1];
	for (const k of caches.filter((c) => !before.includes(c))) {
		assert.deepEqual([...new Set([...q.get(k)!.matchAll(/tabId="(\d+)"/g)].map((m) => m[1]))], [id]);
		assert.match(q.get("xl/_rels/workbook.xml.rels")!, new RegExp(k.slice(3)));
		assert.match(q.get("[Content_Types].xml")!, new RegExp(k));
	}
	const names = [...q.entries()].filter(([k]) => /^xl\/(slicers|slicerCaches)\//.test(k) && !k.includes("_rels")).flatMap(([k, x]) => [...x.matchAll(k.includes("Cache") ? /<slicerCacheDefinition\b[^>]*? name="([^"]*)"/g : /<slicer\b[^>]*? name="([^"]*)"/g)].map((m) => `${k.includes("Cache")}${m[1]!.toLowerCase()}`));
	assert.equal(new Set(names).size, names.length);
});

test("a sheet with a slicer is copied in a Strict workbook, which stays Strict", async () => {
	const book = await strictly(await tableSlicerBook()), was = await parts(book);
	const { bytes, name } = await duplicateSheet(book, "S", parseXml, serialize);
	assert.equal(name, "S (2)");
	const q = await parts(bytes), wb = q.get("xl/workbook.xml")!, rels = q.get("xl/_rels/workbook.xml.rels")!;
	for (const [k, x] of q) assert.doesNotMatch(x, /"http:\/\/schemas\.openxmlformats\.org\/(?:spreadsheetml|drawingml|officeDocument)\//, k);
	// Each cache is listed once, by an id of its own.
	const ids = [...wb.matchAll(/<x14:slicerCache [^>]*>/g)].map((m) => [...m[0].matchAll(/:id="([^"]*)"/g)].map((i) => i[1]!));
	assert.deepEqual(ids.map((i) => i.length), [1, 1]);
	const target = (id: string) => new RegExp(`Id="${id}"[^>]*Target="([^"]*)"`).exec(rels)?.[1];
	assert.deepEqual(ids.map((i) => target(i[0]!)), ["slicerCaches/slicerCache1.xml", "slicerCaches/slicerCache2.xml"]);
	assert.deepEqual([...wb.matchAll(/<sheet [^>]*r:id="([^"]*)"/g)].map((m) => target(m[1]!)), ["worksheets/sheet1.xml", "worksheets/sheet2.xml"]);
	assert.equal(q.get("xl/slicerCaches/slicerCache1.xml"), was.get("xl/slicerCaches/slicerCache1.xml"));
	assert.deepEqual((await readWorkbook(bytes, parseXml)).sheets.map((s) => s.name), ["S", "S (2)"]);
});

test("a copied table's name never reads as a cell", async () => {
	const named = async (name: string) => {
		const table = salesTable("A1:A2", ["Qty"]);
		const book = await smallBook({ S: `${rowsXml({ 1: { A: "Qty" }, 2: { A: 1 }, 3: { C: [`SUM(${name}[Qty])`, 1] } })}${TABLE_PART}` }, { ...table, parts: { "xl/tables/table1.xml": table.parts["xl/tables/table1.xml"].replace(/Sales/g, name) }, types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' });
		const wb = await readWorkbook((await duplicateSheet(book, "S", parseXml, serialize)).bytes, parseXml);
		return [wb.tables![1]!.name, wb.sheets[1]!.cells.get("C3")!.formula];
	};
	assert.deepEqual(await named("Tax"), ["Tax_3", "SUM(Tax_3[Qty])"]);
	assert.deepEqual(await named("Sales"), ["Sales3", "SUM(Sales3[Qty])"]);
	assert.deepEqual(await named("XFE"), ["XFE3", "SUM(XFE3[Qty])"], "past Excel's last column");
});
