import { test } from "node:test";
import assert from "node:assert/strict";
import { parseXML } from "../src/chart-convert/xml";

test("a chart part left unclosed ends the parse instead of looping", () => {
	for (const xml of ["<a><![CDATA[x", "<a><?pi", "<a><!x", "<a><!-- c", "<a></a", "<a><b c='1'"]) {
		const start = Date.now();
		try {
			parseXML(xml);
		} catch {
			// Refusing a broken document is fine too; hanging isn't.
		}
		assert.ok(Date.now() - start < 1000, xml);
	}
	assert.equal(parseXML("<a><b/><![CDATA[x").children.length, 1);
});

test("a part with hundreds of thousands of matches doesn't overflow the stack", () => {
	const xml = `<a>${"<r/>".repeat(300_000)}</a>`;
	assert.equal(parseXML(xml).findall("r").length, 300_000);
	assert.equal(parseXML(xml).findall(".//r").length, 300_000);
});

import { Sheet, Workbook } from "../src/chart-convert/workbook";
import JSZip from "jszip";

/** A workbook whose one sheet is `sheetData`'s rows, with `prefix` on the sheet's elements. */
async function bookWith(rows: string, prefix = ""): Promise<Uint8Array> {
	const zip = new JSZip();
	const x = prefix ? `${prefix}:` : "", ns = prefix ? `xmlns:${prefix}` : "xmlns";
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	zip.file("xl/workbook.xml", `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	zip.file("xl/worksheets/sheet1.xml", `<${x}worksheet ${ns}="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><${x}cols><${x}col min="2" max="2" width="20" hidden="1"/></${x}cols><${x}sheetData>${rows.replace(/<(\/?)(row|c|v|f|is|t)\b/g, `<$1${x}$2`)}</${x}sheetData></${x}worksheet>`);
	return zip.generateAsync({ type: "uint8array" });
}

/** Every cell of the sheet as the XML tree reads it, and as the text scan reads it a row at a time, in a jumbled order. */
async function bothWays(data: Uint8Array) {
	Sheet.scanAt = Infinity;
	const tree = (await Workbook.open(data)).sheet("S")!;
	Sheet.scanAt = 0;
	const scan = (await Workbook.open(data)).sheet("S")!;
	Sheet.scanAt = 2_000_000;
	const all = tree.allCells();
	const keys = [...all.keys(), "1,1", "3,3", "9,9"].reverse();
	return {
		tree: keys.map((k) => [k, all.get(k) ?? null, tree.errors.get(k) ?? null]),
		scan: keys.map((k) => [k, scan.cells.get(k) ?? null, scan.errors.get(k) ?? null]),
		rows: [[...tree.rowHeights], [...tree.hiddenRows], [...tree.hiddenCols], [...tree.colWidths]],
		scanRows: [[...scan.rowHeights], [...scan.hiddenRows], [...scan.hiddenCols], [...scan.colWidths]],
	};
}

const ROWS = `<row r="1" ht="30"><c r="A1" t="inlineStr"><is><t>in</t><r><t>line &amp; more</t></r></is></c><c r="B1" t="e"><v>#N/A</v></c><c r="C1" t="b"><v>1</v></c></row>`
	+ `<row r="2" hidden="1"><c r="A2"><f t="shared" ref="A2:A3" si="0">B1+1</f></c><c r="B2" t="str"><f>""</f><v></v></c><c r="C2"><v><![CDATA[7]]></v></c></row>`
	+ `<row r="3"><c r="A3"><f t="shared" si="0"/></c><c r="B3" s="2"/><c r="C3"><v> 12 </v></c></row>`;

test("big sheets read the same cells by scanning their text, a row at a time, as through the XML tree", async () => {
	for (const prefix of ["", "x"]) {
		const r = await bothWays(await bookWith(ROWS, prefix));
		assert.deepEqual(r.scan, r.tree, prefix);
		assert.deepEqual(r.scanRows, r.rows, prefix);
	}
	// The shared formula below its first cell, read before that cell's row: the scan reads the sheet in order.
	const r = await bothWays(await bookWith(ROWS));
	assert.deepEqual(r.tree.find(([k]) => k === "3,1")?.[1], [null, "B2+1", 0]);
});

test("rows a scan can't read on their own are read in order: no number, a repeat, or a cell outside its row", async () => {
	for (const rows of [
		`<row><c r="A1"><v>1</v></c></row><row><c><v>2</v></c></row>`,
		`<row r="1"><c r="A1"><v>1</v></c></row><row r="1"><c r="B1"><v>2</v></c></row>`,
		`<row r="231999999999940"><c r="A22"><v>5</v></c></row>`,
		`<row r="4"><c r="A4"><v>1</v></c><c><v>2</v></c></row>`,
	]) {
		const r = await bothWays(await bookWith(rows));
		assert.deepEqual(r.scan, r.tree, rows);
	}
});
