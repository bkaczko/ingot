import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { applyEdits } from "../src/xlsx-write";
import { applyNumberFormats } from "../src/styles";
import { shiftStructure } from "../src/structure";
import { readWorkbook } from "../src/xlsx";
import { completeFormula, toFileFormula, withTable } from "../src/file-formula";
import { renameColumns } from "../src/tables";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (doc: Document) => new XMLSerializer().serializeToString(doc as never);
const zipOf = (bytes: Uint8Array) => JSZip.loadAsync(bytes);
const part = async (bytes: Uint8Array, path: string) => (await zipOf(bytes)).file(path)!.async("string");

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", STRICT = "http://purl.oclc.org/ooxml/spreadsheetml/main";

/** A1:C5 is the table Sales (Qty, Price, Total), with a totals row; E1:G4 is filtered on F and sorted by G. */
async function book(strict = false): Promise<Uint8Array> {
	const main = strict ? STRICT : MAIN;
	const rel = strict ? "http://purl.oclc.org/ooxml/officeDocument/relationships" : "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const zip = new JSZip();
	const rels = (list: [string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([t, to], i) => `<Relationship Id="rId${i + 1}" Type="${rel}/${t}" Target="${to}"/>`).join("")}</Relationships>`;
	zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`);
	zip.file("_rels/.rels", rels([["officeDocument", "xl/workbook.xml"]]));
	zip.file("xl/workbook.xml", `<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="q">Sales[Qty]</definedName></definedNames></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", rels([["worksheet", "worksheets/sheet1.xml"], ["styles", "styles.xml"]]));
	zip.file("xl/styles.xml", `<styleSheet xmlns="${main}"><fonts count="1"><font><b/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="14"/><xf numFmtId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>`);
	zip.file("xl/worksheets/_rels/sheet1.xml.rels", rels([["table", "../tables/table1.xml"]]));
	const t = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
	const f = (ref: string, v: string) => `<c r="${ref}"><f>${v}</f><v>1</v></c>`;
	zip.file("xl/worksheets/sheet1.xml", `<worksheet xmlns="${main}"><sheetData><row r="1">${t("A1", "Qty")}${t("B1", "Price")}${t("C1", "Total")}</row><row r="2"><c r="A2" vm="1"><v>2</v></c><c r="B2"><v>3</v></c>${f("C2", "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]")}<c r="D2" s="2"/></row><row r="5">${f("A5", "SUBTOTAL(109,Sales[Qty])")}</row><row r="7">${f("A7", "SUM(Sales[Qty])&amp;&quot;Sales[Qty]&quot;&amp;Other[Qty]")}</row></sheetData><sheetProtection sheet="1"/><autoFilter ref="E1:G4"><filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn><sortState ref="E2:G4"><sortCondition ref="G2:G4"/></sortState></autoFilter></worksheet>`);
	zip.file("xl/tables/table1.xml", `<table xmlns="${main}" id="1" name="Sales" displayName="Sales" ref="A1:C5" totalsRowCount="1"><tableColumns count="3"><tableColumn id="1" name="Qty" totalsRowFunction="sum"/><tableColumn id="2" name="Price"/><tableColumn id="3" name="Total"><calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</calculatedColumnFormula></tableColumn></tableColumns></table>`);
	return zip.generateAsync({ type: "uint8array" });
}

test("typing in a table's heading renames its column, and the formulas reading it follow", async () => {
	const after = await applyEdits(await book(), [{ sheet: "S", ref: "A1", value: "Qty (new)" }, { sheet: "S", ref: "C1", value: 2026 }], parseXml, serialize);
	const table = await part(after, "xl/tables/table1.xml");
	assert.deepEqual([...table.matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1]), ["Qty (new)", "Price", "2026"]);
	assert.match(table, /Sales\[\[#This Row\],\[Qty \(new\)\]\]\*Sales\[\[#This Row\],\[Price\]\]/);
	const s = (await readWorkbook(after, parseXml)).sheets[0]!;
	assert.equal(s.cells.get("C1")!.value, "2026");
	assert.equal(s.cells.get("C2")!.formula, "Sales[[#This Row],[Qty (new)]]*Sales[[#This Row],[Price]]");
	assert.equal(s.cells.get("A7")!.formula, 'SUM(Sales[[Qty (new)]])&"Sales[Qty]"&Other[Qty]');
	assert.match(await part(after, "xl/workbook.xml"), />Sales\[\[Qty \(new\)\]\]</);
	// Headings stay text, filled in, and unlike each other.
	const odd = await applyEdits(await book(), [{ sheet: "S", ref: "A1", value: null }, { sheet: "S", ref: "B1", value: "total" }], parseXml, serialize);
	assert.deepEqual([...(await part(odd, "xl/tables/table1.xml")).matchAll(/<tableColumn [^>]*name="([^"]*)"/g)].map((m) => m[1]), ["Column1", "total2", "Total"]);
	const cells = (await readWorkbook(odd, parseXml)).sheets[0]!.cells;
	assert.deepEqual([cells.get("A1")!.value, cells.get("B1")!.value], ["Column1", "total2"]);
	// Cleared or retyped to the name it already had, a heading keeps it.
	{
		const again = await applyEdits(odd, [{ sheet: "S", ref: "A1", value: "2026" }], parseXml, serialize);
		const twice = await applyEdits(again, [{ sheet: "S", ref: "A1", value: 2026 }], parseXml, serialize);
		assert.equal((await readWorkbook(twice, parseXml)).sheets[0]!.cells.get("A1")!.value, "2026");
	}
	const cleared = await applyEdits(odd, [{ sheet: "S", ref: "A1", value: null }], parseXml, serialize);
	assert.equal((await readWorkbook(cleared, parseXml)).sheets[0]!.cells.get("A1")!.value, "Column1");
	// Other cells leave it alone.
	const same = await applyEdits(await book(), [{ sheet: "S", ref: "A2", value: 9 }], parseXml, serialize);
	assert.equal(await part(same, "xl/tables/table1.xml"), await part(await book(), "xl/tables/table1.xml"));
	assert.doesNotMatch(await part(same, "xl/worksheets/sheet1.xml"), /vm=/);
});

test("columns swapped in one go are each renamed once", () => {
	const swap = [{ tables: ["t"], from: "A", to: "B" }, { tables: ["t"], from: "B", to: "A" }];
	assert.equal(renameColumns("T[A]-T[[#This Row],[B]]+T[[a]:[b]]+'T[A]'!A1", swap), "T[B]-T[[#This Row],[A]]+T[[B]:[A]]+'T[A]'!A1");
});

test("a Strict Open XML workbook keeps its formats, and gets cells of its own kind", async () => {
	const edited = await applyEdits(await book(true), [{ sheet: "S", ref: "J9", value: 46112 }, { sheet: "S", ref: "J10", value: 2, formula: "1+1" }], parseXml, serialize);
	const after = await applyNumberFormats(edited, "S", new Map([["J9", "yyyy-mm-dd"]]), parseXml, serialize);
	const styles = await part(after, "xl/styles.xml");
	assert.match(styles, /locked="0"/);
	for (const p of ["xl/styles.xml", "xl/worksheets/sheet1.xml", "xl/workbook.xml"]) assert.doesNotMatch(await part(after, p), /schemas\.openxmlformats\.org\/spreadsheetml/, p);
	assert.equal((await readWorkbook(after, parseXml)).sheets[0]!.cells.get("J9")!.text, "2026-03-31");
});

test("filters and sorts follow columns, and a table's totals row can be deleted", async () => {
	const at = async (s: { axis: "row" | "col"; at: number; count: number }) => {
		const after = await shiftStructure(await book(), { sheet: "S", ...s }, parseXml, serialize);
		return { sheet: await part(after, "xl/worksheets/sheet1.xml"), table: await part(after, "xl/tables/table1.xml") };
	};
	const filter = (xml: string) => [/autoFilter ref="([^"]*)"/, /colId="(\d+)"/, /sortCondition ref="([^"]*)"/].map((re) => re.exec(xml)?.[1]);
	assert.deepEqual(filter((await at({ axis: "col", at: 4, count: 1 })).sheet), ["F1:H4", "1", "H2:H4"]);
	assert.deepEqual(filter((await at({ axis: "col", at: 6, count: 2 })).sheet), ["E1:I4", "3", "I2:I4"]);
	assert.deepEqual(filter((await at({ axis: "col", at: 5, count: -1 })).sheet), ["E1:F4", "0", "F2:F4"]);
	assert.deepEqual(filter((await at({ axis: "col", at: 6, count: -1 })).sheet), ["E1:F4", undefined, "F2:F4"]);
	assert.deepEqual(filter((await at({ axis: "col", at: 7, count: -1 })).sheet), ["E1:F4", "1", undefined]);
	const totals = (await at({ axis: "row", at: 5, count: -1 })).table;
	assert.match(totals, /ref="A1:C4"/);
	assert.doesNotMatch(totals, /totalsRowCount/);
	await assert.rejects(at({ axis: "row", at: 2, count: -3 }), /every row/);
});

test("what isn't a formula is told from one left unfinished", () => {
	for (const f of ["= Totals ==", "5 apples", "A1+", '"abc', "SUM(", "SUM()", "A1;A2", "A1)", "()", "A1 5", "SUM(A1;A2)", "$100", "A1×2", "?", "$A", "{1;2,3}", "{A1,2}", "{1.2.3}", "{1,}"]) assert.equal(completeFormula(f), null, f);
	for (const f of ["A1", "-A1%", "IF(A1,,2)", "NOW()", "SUM (A1)", "A1:A3 B2", "{1,2;3,4}", '{"a;b",-1;TRUE,#N/A}', "LAMBDA(x,x)(1)", "'a b'!A1#", "@A1:A3", "1E+5", "Größe*2", "[1]Sheet1!A1", "'a':'b'!A1", "T[[#This Row],[a]]", "$A:$B", "$1:$3", "$A$1", "é_1?", "#N/A", "+ milk", 'A1<>""']) assert.equal(completeFormula(f), f, f);
	assert.equal(completeFormula("IF(SUM(A1:A3"), "IF(SUM(A1:A3))");
	assert.equal(withTable("[@Qty]*[Price]+T[x]", "Sales"), "Sales[@Qty]*Sales[Price]+T[x]");
	assert.equal(completeFormula("IF(A1=“yes”,1,—A2)"), 'IF(A1="yes",1,--A2)');
	assert.equal(toFileFormula("テーブル1[@Qty]+Café[@Qty]"), "テーブル1[[#This Row],[Qty]]+Café[[#This Row],[Qty]]");
	assert.equal(withTable("Café[Qty]", "Sales"), "Café[Qty]");
	assert.equal(withTable("[@Qty]", undefined), null);
	assert.equal(toFileFormula("Sales[@Qty]*Sales[@[Unit price]]+GAMMALN(5)+IMSECH(1)"), "Sales[[#This Row],[Qty]]*Sales[[#This Row],[Unit price]]+GAMMALN(5)+_xlfn.IMSECH(1)");
});

test("an empty cell's format is remembered, so an unlocked one can be typed in", async () => {
	const wb = await readWorkbook(await book(), parseXml);
	assert.equal(wb.styles![wb.sheets[0]!.blank!.get("D2")!]!.unlocked, true);
});
