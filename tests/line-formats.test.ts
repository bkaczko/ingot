// Formats a sheet gives whole columns and rows, which the file doesn't repeat on their empty cells.
import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { odsToXlsx } from "../src/ods";
import { saveOds } from "../src/ods-write";
import { shiftStructure } from "../src/structure";
import { applyFormat } from "../src/styles";
import { readWorkbook, styleIndex } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { NS, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const STYLES = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${["FFFFFF00", "FF00FF00"].map((c) => `<fill><patternFill patternType="solid"><fgColor rgb="${c}"/></patternFill></fill>`).join("")}</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs></styleSheet>`;
const YELLOW = "#ffff00", GREEN = "#00ff00";
const fills = async (data: Uint8Array, refs: string[]) => {
	const wb = await readWorkbook(data, parseXml), s = wb.sheets[0]!;
	return refs.map((r) => wb.styles?.[styleIndex(s, r)]?.fill?.toLowerCase());
};

test("an empty cell shows its row's format, or its column's, unless it has its own", async () => {
	const sheet = '<cols><col min="1" max="2" width="9" style="1"/></cols><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="2"><c r="A2"/></row><row r="3" s="2" customFormat="1"><c r="B3" s="1"/></row></sheetData>';
	const book = await smallBook({ S: sheet }, { wbRels: [["rId9", "styles", "styles.xml"]], parts: { "xl/styles.xml": STYLES } });
	const at = ["A1", "B1", "A2", "B2", "A900", "C2", "A3", "B3", "XFD3"];
	assert.deepEqual(await fills(book, at), [YELLOW, undefined, undefined, YELLOW, YELLOW, undefined, GREEN, YELLOW, GREEN]);

	// Cleared, one stays plain; made bold, it keeps the column's fill; typed in, it takes it.
	assert.deepEqual(await fills(await applyFormat(book, "S", { r1: 5, c1: 1, r2: 5, c2: 1 }, { fill: null }, parseXml, serialize), ["A5", "A6"]), [undefined, YELLOW]);
	assert.deepEqual(await fills(await applyFormat(book, "S", { r1: 5, c1: 1, r2: 5, c2: 1 }, { bold: true }, parseXml, serialize), ["A5", "A6"]), [YELLOW, YELLOW]);
	// A plain empty cell pasted there is plain.
	assert.deepEqual(await fills(await applyEdits(book, [{ sheet: "S", ref: "A7", value: null, style: 0 }, { sheet: "S", ref: "D3", value: null, style: 0 }], parseXml, serialize), ["A7", "A8", "D3", "E3"]), [undefined, YELLOW, undefined, GREEN]);
	assert.deepEqual(await fills(await applyEdits(book, [{ sheet: "S", ref: "A7", value: 1 }], parseXml, serialize), ["A7"]), [YELLOW]);
});

const ONS = ["office", "table", "text", "style"].map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`).join(" ");
const ods = (table: string) => {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet");
	zip.file("META-INF/manifest.xml", '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	zip.file("content.xml", `<office:document-content ${ONS} xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"><office:automatic-styles><style:style style:name="y" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffff00"/></style:style><style:style style:name="p" style:family="table-cell"/></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S">${table}</table:table></office:spreadsheet></office:body></office:document-content>`);
	return zip.generateAsync({ type: "uint8array" });
};
const one = (attrs = "") => `<table:table-cell office:value-type="float" office:value="1" ${attrs}><text:p>1</text:p></table:table-cell>`;
const blank = (n: number, attrs = "") => `<table:table-cell table:number-columns-repeated="${n}" ${attrs}/>`;
const rows = (cells: string, n = 1) => `<table:table-row table:number-rows-repeated="${n}">${cells}</table:table-row>`;

test("a column's format in an .ods file shows on its empty cells, and a save leaves them to the column", async () => {
	const original = await ods('<table:table-column/><table:table-column table:number-columns-repeated="16383" table:default-cell-style-name="y"/>' + rows(one() + blank(1, 'table:style-name="p"') + blank(16382)) + rows(blank(16384), 1048575));
	const x = await odsToXlsx(original, parseXml);
	const at = ["A2", "B1", "B2", "Z900", "XFD5"];
	assert.deepEqual(await fills(x, at), [undefined, undefined, YELLOW, YELLOW, YELLOW]);
	assert.match(await (await JSZip.loadAsync(x)).file("xl/worksheets/sheet1.xml")!.async("string"), /<cols><col min="2" max="16384" style="\d+"\/><\/cols>/);
	const saved = await saveOds(original, await applyEdits(x, [{ sheet: "S", ref: "B3", value: 5 }], parseXml, serialize), parseXml, serialize);
	const xml = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.match(xml, /<table:table-cell office:value-type="float" office:value="5"/);
	assert.deepEqual(await fills(await odsToXlsx(saved, parseXml), [...at, "B3"]), [undefined, undefined, YELLOW, YELLOW, YELLOW, YELLOW]);
});

test("an .ods column's default look goes only as far as the file's cells do", async () => {
	const read = async (table: string, at: string[]) => fills(await odsToXlsx(await ods(table), parseXml), at);
	const yellow = '<table:table-column table:default-cell-style-name="y"/><table:table-column table:number-columns-repeated="16383"/>';
	// No rows after the last filled one, or plain ones to the end: nothing below is yellow.
	assert.deepEqual(await read(yellow + rows(one(), 3), ["A3", "A4", "A5000"]), [YELLOW, undefined, undefined]);
	assert.deepEqual(await read(yellow + rows(one(), 3) + rows(blank(1, 'table:style-name="p"') + blank(16383), 1048573), ["A3", "A4", "A5000"]), [YELLOW, undefined, undefined]);
	// A long plain stretch in the middle can't be written cell by cell, so the column has no look of its own.
	assert.deepEqual(await read(yellow + rows(one()) + rows(blank(1, 'table:style-name="p"'), 5000) + rows(blank(1), 1043575), ["A3", "A4000"]), [undefined, undefined]);
	// Nor beside a plain stretch across the sheet, and inserting or deleting there writes no formats of its own.
	const across = '<table:table-column table:number-columns-repeated="16384" table:default-cell-style-name="y"/>' + rows(one() + blank(16383, 'table:style-name="p"')) + rows(blank(16384), 1048575);
	assert.deepEqual(await read(across, ["A1", "A900", "B1", "Z1"]), [YELLOW, YELLOW, undefined, undefined]);
	for (const [axis, count] of [["col", -1], ["col", 1], ["row", -1]] as const) {
		const file = await ods(across), shift = { sheet: "S", axis, at: 10, count };
		const saved = await saveOds(file, await shiftStructure(await odsToXlsx(file, parseXml), shift, parseXml, serialize), parseXml, serialize, shift);
		assert.doesNotMatch(await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string"), /ingot-ce/, `${axis} ${count}`);
	}
	// The empty rows to the end can come in more than one run, as LibreOffice leaves them and typing far down does.
	const split = yellow + rows(one(), 3) + rows(blank(1), 1048570) + rows(blank(1), 3);
	assert.deepEqual(await read(split, ["A900", "A5000", "B900"]), [YELLOW, YELLOW, undefined]);
	const far = await ods(yellow + rows(one(), 3) + rows(blank(16384), 1048573));
	const typed = await saveOds(far, await applyEdits(await odsToXlsx(far, parseXml), [{ sheet: "S", ref: "A1000000", value: 7 }], parseXml, serialize), parseXml, serialize);
	assert.deepEqual(await fills(await odsToXlsx(typed, parseXml), ["A8", "A1500", "A1000000", "A1000001"]), [YELLOW, YELLOW, YELLOW, YELLOW]);
	const long = '<table:table-column table:number-columns-repeated="16384"/>' + rows(one()) + rows(blank(9, 'table:style-name="y"'), 5000) + rows(blank(16384), 1043575);
	for (const [table, axis] of [[split, "col"], [long, "row"]] as const) for (const count of [-1, 1]) {
		const file = await ods(table), shift = { sheet: "S", axis, at: 10, count };
		const saved = await saveOds(file, await shiftStructure(await odsToXlsx(file, parseXml), shift, parseXml, serialize), parseXml, serialize, shift);
		const xml = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
		assert.ok((xml.match(/style-name="ingot-ce/g)?.length ?? 0) <= (count > 0 ? 10 : 0), `${axis} ${count}: ${xml.match(/style-name="ingot-ce/g)?.length}`);
	}
	// Rows formatted across the whole sheet cost no more than before.
	const wide = await readWorkbook(await odsToXlsx(await ods('<table:table-column table:number-columns-repeated="16384"/>' + rows(one('table:style-name="y"') + blank(16383, 'table:style-name="y"')).repeat(4000)), parseXml), parseXml);
	assert.equal(wide.sheets[0]!.rows, 4000);
});
