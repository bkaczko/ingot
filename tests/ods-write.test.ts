import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { excelFormula, odsToXlsx } from "../src/ods";
import { OdsSaveError, odfFormula, saveOds } from "../src/ods-write";
import { shiftOdfFormula, shiftList } from "../src/ods-shift";
import { shiftStructure } from "../src/structure";
import { CellStyle } from "../src/styles";
import { Workbook, readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyFormat, setColumnWidths, setRowHeights } from "../src/styles";
import { setComment } from "../src/comments";
import { setFrozen } from "../src/structure";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"';

async function ods(body: string, styles = ""): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`);
	zip.file("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}

const read = async (bytes: Uint8Array): Promise<Workbook> => readWorkbook(await odsToXlsx(bytes, parseXml), parseXml);
const look = (wb: Workbook, sheet: number, ref: string): CellStyle | undefined => {
	const s = wb.sheets[sheet]!;
	return wb.styles?.[s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0];
};
const LOOK = ["fmt", "bold", "italic", "underline", "strike", "color", "fill", "align", "wrap", "size", "font", "border", "diagonal"] as const;

/** Every cell's contents and format, and every column width and row height, the same in both. */
function same(a: Workbook, b: Workbook): void {
	for (const [i, sa] of a.sheets.entries()) {
		const sb = b.sheets[i]!;
		for (const ref of new Set([...sa.cells.keys(), ...sb.cells.keys()])) {
			const x = sa.cells.get(ref), y = sb.cells.get(ref);
			assert.deepEqual([y?.value ?? null, y?.formula, !!y?.error], [x?.value ?? null, x?.formula, !!x?.error], `${sa.name}!${ref}`);
			const lx = look(a, i, ref), ly = look(b, i, ref);
			for (const k of LOOK) assert.deepEqual(ly?.[k] ?? null, lx?.[k] ?? null, `${sa.name}!${ref} ${k}`);
		}
		for (const c of sa.widths?.keys() ?? []) assert.equal(sb.widths?.get(c), sa.widths?.get(c), `${sa.name} column ${c}`);
		for (const r of new Set([...sa.heights?.keys() ?? [], ...sb.heights?.keys() ?? []])) assert.equal(sb.heights?.get(r), sa.heights?.get(r), `${sa.name} row ${r}`);
	}
}

test("formulas in OpenDocument's form, which read back as they were", () => {
	const cases: [string, string][] = [
		["SUM(B2:C4)", "SUM([.B2:.C4])"],
		["Sheet2!A1+$B$2", "[$Sheet2.A1]+[.$B$2]"],
		["'My Sheet'!A1:B2*2", "[$'My Sheet'.A1:.B2]*2"],
		["SUM('Q''s'!A1:A3)", "SUM([$'Q''s'.A1:.A3])"],
		['IF(A1>0,"a,b;c","d")', 'IF([.A1]>0;"a,b;c";"d")'],
		['"say ""hi"""&A1', '"say ""hi"""&[.A1]'],
		["SUM({1,2;3,4})", "SUM({1;2|3;4})"],
		["_xlfn.CONCAT(A1,A2)", "COM.MICROSOFT.CONCAT([.A1];[.A2])"],
		["_xlfn._xlws.FILTER(A1:A9,B1:B9>0)", "COM.MICROSOFT.FILTER([.A1:.A9];[.B1:.B9]>0)"],
		["NORMSDIST(1)", "LEGACY.NORMSDIST(1)"],
		["ERROR.TYPE(A1)", "ERRORTYPE([.A1])"],
		["_xlfn.FORMULATEXT(F4)", "FORMULA([.F4])"],
		["SUM(A:A)", "SUM([.A:.A])"],
		["SUM(1:3)", "SUM([.1:.3])"],
		["IF(ISERROR(A1),#DIV/0!,#N/A)", "IF(ISERROR([.A1]);#DIV/0!;#N/A)"],
		["_xlfn.STDEV.S(1,3,5)", "COM.MICROSOFT.STDEV.S(1;3;5)"],
		["Total*2", "Total*2"],
		["SUM(A1:B2 B1:C3)", "SUM([.A1:.B2]![.B1:.C3])"],
	];
	for (const [excel, odf] of cases) {
		assert.equal(odfFormula(excel), odf, excel);
		assert.equal(excelFormula(`of:=${odf}`), excel, odf);
	}
	// Sheets the .xlsx copy renamed are named as the file names them.
	assert.equal(odfFormula("Bad__Name_!A1", new Map([["bad__name_", "Bad:/Name?"]])), "[$'Bad:/Name?'.A1]");
	assert.throws(() => odfFormula("Sales[Amount]"), OdsSaveError);
	assert.throws(() => odfFormula("SUM(Sheet1:Sheet3!A1)"), OdsSaveError);
	assert.throws(() => odfFormula("[1]Prices!A1"), OdsSaveError);
});

test("saves typed values, formulas, formats, widths and heights into the .ods file, which reads back as edited", async () => {
	const original = new Uint8Array(readFileSync("tests/fixtures/budget.ods"));
	let x = await odsToXlsx(original, parseXml);
	const name = (await readWorkbook(x, parseXml)).sheets[0]!.name;
	x = await applyEdits(x, [
		{ sheet: name, ref: "H2", value: 1234.5 },
		{ sheet: name, ref: "H3", value: "  two  spaces\tand a tab\nsecond line" },
		{ sheet: name, ref: "H4", value: true },
		{ sheet: name, ref: "H5", value: 6, formula: "SUM(H2,4.5)" },
		{ sheet: name, ref: "H6", value: "a", formula: 'IF(H2>1,"a;b","c")' },
		{ sheet: name, ref: "H7", value: 2, formula: "ROWS('Net Worth'!A1:B2)" },
		{ sheet: name, ref: "H8", value: 46000 },
		{ sheet: name, ref: "H9", value: 0.6041666666666666 },
		{ sheet: name, ref: "H10", value: "#DIV/0!", formula: "1/0" },
		{ sheet: name, ref: "Z300", value: "far away" },
		{ sheet: name, ref: "B2", value: null },
	], parseXml, serialize);
	const format = async (r1: number, c1: number, r2: number, c2: number, change: Parameters<typeof applyFormat>[3]) => {
		x = await applyFormat(x, name, { r1, c1, r2, c2 }, change, parseXml, serialize);
	};
	await format(2, 8, 2, 8, { numFmt: '"$"#,##0.00', bold: true, color: "#c00000" });
	await format(3, 8, 3, 8, { wrap: true, fill: "#ffff00", italic: true, align: "center" });
	await format(8, 8, 8, 8, { numFmt: "yyyy-mm-dd" });
	await format(9, 8, 9, 8, { numFmt: "h:mm", underline: true, strike: true });
	await format(3, 3, 4, 4, { borders: "all" });
	await format(5, 5, 5, 5, { borders: "thick-outside", size: 16, font: "Courier New" });
	await format(6, 6, 6, 6, { borders: "double-bottom", numFmt: "0.00E+00" });
	await format(5, 8, 5, 8, { numFmt: "#,##0.000;[Red]-#,##0.000" });
	await format(1, 1, 1, 1, { clear: true });
	x = await setColumnWidths(x, name, [8], 150, parseXml, serialize);
	x = await setColumnWidths(x, name, [30], 40, parseXml, serialize);
	x = await setRowHeights(x, name, [3], 45, parseXml, serialize);
	x = await setRowHeights(x, name, [6], 0, parseXml, serialize);
	const saved = await saveOds(original, x, parseXml, serialize);
	same(await readWorkbook(x, parseXml), await read(saved));

	// Still an OpenDocument file: its type first and stored as it is, and the parts Ingot didn't change kept byte for byte.
	const was = await JSZip.loadAsync(original), now = await JSZip.loadAsync(saved);
	assert.equal(Object.keys(now.files)[0], "mimetype");
	const view = new DataView(saved.buffer, saved.byteOffset);
	assert.equal(view.getUint16(8, true), 0, "mimetype is stored, not compressed");
	assert.equal(saved.subarray(30, 38).toString(), new TextEncoder().encode("mimetype").toString());
	for (const part of Object.keys(was.files).filter((p) => p !== "content.xml" && !p.endsWith("/"))) {
		assert.deepEqual(await now.file(part)!.async("uint8array"), await was.file(part)!.async("uint8array"), part);
	}

	// Putting the file back as it was (undo) saves the original contents again.
	const back = await saveOds(saved, await odsToXlsx(original, parseXml), parseXml, serialize);
	same(await read(original), await read(back));
	// Nothing changed, nothing written.
	assert.equal(await saveOds(original, await odsToXlsx(original, parseXml), parseXml, serialize), original);
});

test("splits repeated rows and cells to change one, and keeps what Ingot doesn't read", async () => {
	const styles = '<style:style style:name="ce1" style:family="table-cell"><style:text-properties fo:font-weight="bold"/></style:style>'
		+ '<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style>';
	const body = '<table:table table:name="Data"><table:table-column table:style-name="co1" table:number-columns-repeated="3" table:default-cell-style-name="ce1"/><table:table-column table:number-columns-repeated="1021"/>'
		+ '<table:table-header-rows><table:table-row><table:table-cell office:value-type="string"><text:p>Head</text:p><office:annotation><text:p>A note</text:p></office:annotation></table:table-cell></table:table-row></table:table-header-rows>'
		+ '<table:table-row table:number-rows-repeated="4"><table:table-cell table:number-columns-repeated="3" office:value-type="float" office:value="5"><text:p>5</text:p></table:table-cell></table:table-row>'
		+ '<table:table-row><table:table-cell table:formula="of:=ORG.OPENOFFICE.WEEKS([.B2];[.B3];0)" office:value-type="float" office:value="9"><text:p>9</text:p></table:table-cell></table:table-row>'
		+ '<table:table-row table:number-rows-repeated="1048570"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>'
		+ "</table:table>";
	const original = await ods(body, styles);
	let x = await odsToXlsx(original, parseXml);
	x = await applyEdits(x, [{ sheet: "Data", ref: "B3", value: 7 }, { sheet: "Data", ref: "D9", value: "new" }], parseXml, serialize);
	x = await applyFormat(x, "Data", { r1: 4, c1: 3, r2: 4, c2: 3 }, { italic: true }, parseXml, serialize);
	const saved = await saveOds(original, x, parseXml, serialize);
	const wb = await read(saved);
	same(await readWorkbook(x, parseXml), wb);
	const sheet = wb.sheets[0]!;
	assert.deepEqual(["B2", "C2", "A3", "B3", "C3", "A5"].map((r) => sheet.cells.get(r)?.value), [5, 5, 5, 7, 5, 5]);
	// The column's bold is kept under the new italic, and the cells beside the changed ones keep their column's look.
	assert.deepEqual([look(wb, 0, "C4")?.bold, look(wb, 0, "C4")?.italic, look(wb, 0, "B4")?.bold, look(wb, 0, "B4")?.italic], [true, true, true, undefined]);
	const content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	// The note, the header row and a formula Ingot can't read are all still there.
	assert.match(content, /<office:annotation><text:p>A note<\/text:p><\/office:annotation>/);
	assert.match(content, /<table:table-header-rows>/);
	assert.match(content, /of:=ORG\.OPENOFFICE\.WEEKS/);
	// The rows still add up to a whole sheet.
	const doc = parseXml(content);
	const rows = Array.from(doc.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:table:1.0", "table-row"));
	assert.equal(rows.reduce((n, r) => n + Number(r.getAttribute("table:number-rows-repeated") ?? 1), 0), 1048576);
});

test("number formats Ingot offers are saved as OpenDocument number styles that read back the same", async () => {
	const formats = ["General", "#,##0.00", "#,##0", '"$"#,##0.00', "0%", "0.00%", "yyyy-mm-dd", "yyyy-mm-dd h:mm", "h:mm", "0.00E+00", "@",
		"0.0", "0", "#,##0.000", "0.000%", "d-mmm-yy", "mmm-yy", "h:mm:ss", "h:mm AM/PM", "[h]:mm", "dddd, mmmm d, yyyy", "#,##0;[Red]-#,##0", "0.00;(0.00)"];
	const original = await ods('<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="1.5"><text:p>1.5</text:p></table:table-cell></table:table-row></table:table>');
	let x = await odsToXlsx(original, parseXml);
	for (const [i, numFmt] of formats.entries()) {
		x = await applyEdits(x, [{ sheet: "S", ref: `A${i + 2}`, value: 45000.25 }], parseXml, serialize);
		x = await applyFormat(x, "S", { r1: i + 2, c1: 1, r2: i + 2, c2: 1 }, { numFmt }, parseXml, serialize);
	}
	const wb = await read(await saveOds(original, x, parseXml, serialize));
	assert.deepEqual(formats.map((_, i) => look(wb, 0, `A${i + 2}`)?.fmt ?? "General"), formats);
	assert.deepEqual(formats.map((_, i) => wb.sheets[0]!.cells.get(`A${i + 2}`)?.value), formats.map(() => 45000.25));
	await assert.rejects(async () => {
		const y = await applyFormat(x, "S", { r1: 2, c1: 1, r2: 2, c2: 1 }, { numFmt: "0.0;-0.0;\"zero\";@" }, parseXml, serialize);
		await saveOds(original, y, parseXml, serialize);
	}, OdsSaveError);
});

test("changes an .ods file can't hold are refused, not lost", async () => {
	const original = await ods('<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row></table:table>');
	const x = await odsToXlsx(original, parseXml);
	for (const change of [
		applyEdits(x, [{ sheet: "S", ref: "A2", value: 3, formula: "SUM(Sheet1:Sheet3!A1)" }], parseXml, serialize),
	]) await assert.rejects(saveOds(original, await change, parseXml, serialize), OdsSaveError);
});

test("frozen panes and notes are saved where LibreOffice keeps them, in a file with or without view settings", async () => {
	const cell = (v: number, note = "") => `<table:table-cell office:value-type="float" office:value="${v}">${note}<text:p>${v}</text:p></table:table-cell>`;
	const annotation = '<office:annotation office:name="n1"><dc:creator>Ann</dc:creator><text:p>Old</text:p><text:p>note</text:p></office:annotation>';
	const original = await ods(`<table:table table:name="S"><table:table-row table:number-rows-repeated="3">${cell(1)}${cell(2)}</table:table-row><table:table-row>${cell(3, annotation)}<table:table-cell table:number-columns-repeated="5"/></table:table-row></table:table><table:table table:name="T"><table:table-row>${cell(4)}</table:table-row></table:table>`
		.replace("<office:annotation", '<office:annotation xmlns:dc="http://purl.org/dc/elements/1.1/"'));
	const before = await read(original);
	assert.deepEqual([...before.sheets[0]!.comments!], [["A4", { text: "Old\nnote", author: "Ann" }]]);
	assert.equal(before.sheets[0]!.frozen, undefined);

	let x = await odsToXlsx(original, parseXml);
	x = await setFrozen(x, "S", 2, 1, parseXml, serialize);
	x = await setComment(x, "S", "B2", "Two  spaces\tand a tab\nsecond line", parseXml, serialize);
	x = await setComment(x, "S", "A4", "New", parseXml, serialize);
	x = await setFrozen(x, "T", 0, 1, parseXml, serialize);
	const saved = await saveOds(original, x, parseXml, serialize);
	const after = await read(saved);
	assert.deepEqual(after.sheets.map((s) => s.frozen), [{ rows: 2, cols: 1 }, { rows: 0, cols: 1 }]);
	assert.deepEqual(new Map(after.sheets[0]!.comments), new Map([["A4", { text: "New", author: "Ann" }], ["B2", { text: "Two  spaces\tand a tab\nsecond line" }]]));
	// The file had no settings.xml: it gets one, listed in the manifest.
	const zip = await JSZip.loadAsync(saved);
	assert.match(await zip.file("META-INF/manifest.xml")!.async("string"), /full-path="settings\.xml"/);
	// The rows around the noted cell keep their values.
	assert.deepEqual(["A1", "B3", "A4"].map((r) => after.sheets[0]!.cells.get(r)?.value), [1, 2, 3]);

	// Unfreezing and deleting the note, from the saved file.
	let y = await odsToXlsx(saved, parseXml);
	y = await setFrozen(y, "S", 0, 0, parseXml, serialize);
	y = await setComment(y, "S", "A4", null, parseXml, serialize);
	const again = await read(await saveOds(saved, y, parseXml, serialize));
	assert.equal(again.sheets[0]!.frozen, undefined);
	assert.deepEqual([...again.sheets[0]!.comments!.keys()], ["B2"]);
	assert.equal(again.sheets[0]!.cells.get("A4")?.value, 3);
});

test("a note on a cell a merge covers is read and saved, as LibreOffice shows it", async () => {
	const original = await ods('<table:table table:name="S"><table:table-row><table:table-cell table:number-columns-spanned="3" office:value-type="string"><text:p>Title</text:p></table:table-cell><table:covered-table-cell table:number-columns-repeated="2"/></table:table-row></table:table>');
	let x = await odsToXlsx(original, parseXml);
	x = await setComment(x, "S", "B1", "Under the merge", parseXml, serialize);
	const saved = await saveOds(original, x, parseXml, serialize);
	const back = await read(saved);
	assert.deepEqual([...back.sheets[0]!.comments!], [["B1", { text: "Under the merge" }]]);
	assert.equal(back.sheets[0]!.cells.get("A1")?.value, "Title");
});

test("a new formula in a file that never declared OpenDocument's formula names still reads as one", async () => {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", '<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>');
	const original = await zip.generateAsync({ type: "uint8array" });
	const x = await applyEdits(await odsToXlsx(original, parseXml), [{ sheet: "S", ref: "B1", value: 4, formula: "A1*2" }], parseXml, serialize);
	const saved = await saveOds(original, x, parseXml, serialize);
	const content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.match(content, /xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1\.2"/);
	assert.match(content, /table:formula="of:=\[\.A1\]\*2"/);
	assert.equal((await read(saved)).sheets[0]!.cells.get("B1")?.formula, "A1*2");
});

test("a formula whose result is all that changed keeps the file's own text", async () => {
	const original = await ods('<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell>'
		+ '<table:table-cell table:formula="of:=[.A1] * 2 + [.A1:.A1] ! [.A1]" office:value-type="float" office:value="6"><text:p>6</text:p></table:table-cell></table:table-row></table:table>');
	const x = await applyEdits(await odsToXlsx(original, parseXml), [{ sheet: "S", ref: "A1", value: 3 }, { sheet: "S", ref: "B1", value: 9, resultOnly: true }], parseXml, serialize);
	const content = await (await JSZip.loadAsync(await saveOds(original, x, parseXml, serialize))).file("content.xml")!.async("string");
	assert.match(content, /table:formula="of:=\[\.A1\] \* 2 \+ \[\.A1:\.A1\] ! \[\.A1\]"[^>]*office:value="9"|office:value="9"[^>]*table:formula="of:=\[\.A1\] \* 2 \+ \[\.A1:\.A1\] ! \[\.A1\]"/);
});

test("references in OpenDocument's form move with inserted and deleted rows and columns", () => {
	const ins = { sheet: "S", axis: "row" as const, at: 3, count: 2 };
	assert.equal(shiftOdfFormula("of:=SUM([.A1:.B4])+[$S.C5]+[$T.A9]+\"[.A9]\"", "S", ins), "of:=SUM([.A1:.B6])+[$S.C7]+[$T.A9]+\"[.A9]\"");
	assert.equal(shiftOdfFormula("of:=[$'My S'.A5]+[.A5]", "T", { ...ins, sheet: "My S" }), "of:=[$'My S'.A7]+[.A5]");
	// Whole columns don't move with rows; another file's cells don't move at all.
	assert.equal(shiftOdfFormula("of:=SUM([.A:.B])+['file:///x.ods'#$S.A5]", "S", ins), "of:=SUM([.A:.B])+['file:///x.ods'#$S.A5]");
	const del = { sheet: "S", axis: "col" as const, at: 2, count: -2 };
	assert.equal(shiftOdfFormula("of:=[.B1]+[.A1:.D1]+[.E1]", "S", del), "of:=#REF!+[.A1:.B1]+[.C1]");
	// A table column named with a quote isn't a sheet's quote.
	assert.equal(shiftOdfFormula("of:=SUBTOTAL(109;[column'#]))", "S", del), "of:=SUBTOTAL(109;[column'#]))");
	assert.equal(shiftList("S.A1:S.A5 S.B1:S.C5 S.D1", null, del), "S.A1:S.A5 S.B1");
	assert.equal(shiftList("S.B1:S.C5", null, del), null);
	assert.equal(odfFormula("Sheet1!#REF!+'My S'!#REF!+\"Sheet1!#REF!\""), "#REF!+#REF!+\"Sheet1!#REF!\"");
});

test("inserting and deleting rows and columns in an .ods file moves its cells, merges, notes and every reference to them", async () => {
	const NSX = ' xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:dc="http://purl.org/dc/elements/1.1/"';
	const n = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const f = (formula: string, v: number) => `<table:table-cell table:formula="of:=${formula}" office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const body = '<table:content-validations><table:content-validation table:name="val1" table:condition="of:cell-content-is-in-list([.$A$1:.$A$4])" table:base-cell-address="S.C1"/></table:content-validations>'
		+ '<table:table table:name="S" table:print-ranges="S.A1:S.C4">'
		+ '<table:table-column table:number-columns-repeated="3"/>'
		+ `<table:table-row>${n(1)}<table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="1" office:value-type="string"><text:p>Wide</text:p></table:table-cell><table:covered-table-cell/></table:table-row>`
		+ `<table:table-row>${n(2)}<table:table-cell table:content-validation-name="val1"/>${n(20)}</table:table-row>`
		+ `<table:table-row><table:table-cell table:number-rows-spanned="2" office:value-type="float" office:value="3"><office:annotation><text:p>Tall</text:p></office:annotation><text:p>3</text:p></table:table-cell>${n(30)}${n(31)}</table:table-row>`
		+ `<table:table-row><table:covered-table-cell/>${f("SUM([.A1:.A3])", 6)}${f("[.C2]*2", 40)}</table:table-row>`
		+ '<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="S.C2:S.C4"><calcext:condition calcext:apply-style-name="Good" calcext:value="&gt;[.A1]" calcext:base-cell-address="S.C2"/></calcext:conditional-format></calcext:conditional-formats>'
		+ '</table:table>'
		+ `<table:table table:name="T"><table:table-row>${f("[$S.A3]+[$S.B4]", 9)}</table:table-row></table:table>`
		+ '<table:named-expressions><table:named-range table:name="Data" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$A$1:.$C$4"/></table:named-expressions>';
	const original = await ods(body.replace('<table:table table:name="S"', `<table:table${NSX} table:name="S"`));
	const check = async (shift: { sheet: string; axis: "row" | "col"; at: number; count: number }) => {
		const want = await shiftStructure(await odsToXlsx(original, parseXml), shift, parseXml, serialize);
		const saved = await saveOds(original, want, parseXml, serialize, shift);
		const back = await read(saved);
		const expected = await readWorkbook(want, parseXml);
		for (const [i, sheet] of expected.sheets.entries()) {
			for (const ref of new Set([...sheet.cells.keys(), ...back.sheets[i]!.cells.keys()])) {
				const a = back.sheets[i]!.cells.get(ref), b = sheet.cells.get(ref);
				// LibreOffice's #REF! names no sheet, where Excel's may.
				const plain = (x?: string) => (x ?? "").replace(/\w+!#REF!/g, "#REF!");
				assert.deepEqual([plain(a?.formula), a?.error ? "err" : a?.value ?? null], [plain(b?.formula), b?.error ? "err" : b?.value ?? null], `${shift.axis} ${shift.count} ${sheet.name}!${ref}`);
			}
		}
		assert.deepEqual(back.names, expected.names);
		return { back, xml: await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string") };
	};

	// Two rows at row 3: through the tall merge's top, so it moves down whole.
	let { back, xml } = await check({ sheet: "S", axis: "row", at: 3, count: 2 });
	assert.equal(back.sheets[0]!.cells.get("B6")?.formula, "SUM(A1:A5)");
	assert.equal(back.sheets[1]!.cells.get("A1")?.formula, "S!A5+S!B6");
	assert.deepEqual([...back.sheets[0]!.comments!.keys()], ["A5"]);
	assert.match(xml, /table:print-ranges="S\.A1:S\.C6"/);
	assert.match(xml, /calcext:target-range-address="S\.C2:S\.C6"/);
	assert.match(xml, /table:cell-range-address="\$S\.\$A\$1:\.\$C\$6"/);
	assert.match(xml, /cell-content-is-in-list\(\[\.\$A\$1:\.\$A\$6\]\)/);

	// One row at row 4: inside the tall merge, which grows to take it in.
	({ xml } = await check({ sheet: "S", axis: "row", at: 4, count: 1 }));
	assert.match(xml, /table:number-rows-spanned="3"/);

	// Column B deleted: the wide merge shrinks to one cell, so it's no merge; references to B become #REF!.
	({ back, xml } = await check({ sheet: "S", axis: "col", at: 2, count: -1 }));
	assert.doesNotMatch(xml, /number-columns-spanned/);
	assert.equal(back.sheets[1]!.cells.get("A1")?.formula, "S!A3+#REF!");
	assert.match(xml, /calcext:target-range-address="S\.B2:S\.B4"/);

	// A column inserted at B: the wide merge grows across it.
	({ xml } = await check({ sheet: "S", axis: "col", at: 3, count: 1 }));
	assert.match(xml, /table:number-columns-spanned="3"/);

	// Deleting the merge's row and the rows with the note.
	({ back } = await check({ sheet: "S", axis: "row", at: 1, count: -3 }));
	assert.equal(back.sheets[0]!.comments?.size ?? 0, 0);
});

test("rows or columns an .ods file can't move are refused before anything changes", async () => {
	const cell = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const array = await ods(`<table:table table:name="S"><table:table-row>${cell(1)}<table:table-cell table:formula="of:=[.A1:.A2]*2" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="2" office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row><table:table-row>${cell(2)}<table:table-cell office:value-type="float" office:value="4"><text:p>4</text:p></table:table-cell></table:table-row></table:table>`);
	const protectedSheet = await ods(`<table:table table:name="S" table:protected="true"><table:table-row>${cell(1)}</table:table-row></table:table>`);
	for (const [file, shift] of [[array, { sheet: "S", axis: "row", at: 2, count: 1 }], [protectedSheet, { sheet: "S", axis: "row", at: 1, count: 1 }]] as const) {
		const x = await shiftStructure(await odsToXlsx(file, parseXml), shift, parseXml, serialize);
		await assert.rejects(saveOds(file, x, parseXml, serialize, shift), OdsSaveError);
	}
});

test("a protected .ods sheet is read as protected, with the cells it leaves unlocked", async () => {
	const styles = '<style:style style:name="open" style:family="table-cell"><style:table-cell-properties style:cell-protect="none"/></style:style>';
	const file = await ods('<table:table table:name="S" table:protected="true"><table:table-row><table:table-cell table:style-name="open" office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell><table:table-cell office:value-type="float" office:value="2"><text:p>2</text:p></table:table-cell></table:table-row></table:table>', styles);
	const wb = await read(file);
	assert.ok(wb.sheets[0]!.protection);
	assert.equal(look(wb, 0, "A1")?.unlocked, true);
	assert.notEqual(look(wb, 0, "B1")?.unlocked, true);
	// Typing into the unlocked cell saves as usual.
	const x = await applyEdits(await odsToXlsx(file, parseXml), [{ sheet: "S", ref: "A1", value: 5 }], parseXml, serialize);
	assert.equal((await read(await saveOds(file, x, parseXml, serialize))).sheets[0]!.cells.get("A1")?.value, 5);
});

test("deleting all of an .ods named range makes it #REF!, and a filter keeps to its column or loses a deleted one's condition", async () => {
	const cell = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const rows = [1, 2, 3].map((r) => `<table:table-row>${cell(r)}${cell(r * 10)}${cell(r * 100)}${cell(r * 1000)}</table:table-row>`).join("");
	const file = await ods(`<table:table table:name="S">${rows}</table:table>`
		+ '<table:named-expressions><table:named-range table:name="colB" table:base-cell-address="$S.$A$1" table:cell-range-address="$S.$B$1:.$B$3"/></table:named-expressions>'
		+ '<table:database-ranges><table:database-range table:name="db" table:target-range-address="S.A1:S.D3"><table:filter><table:filter-and>'
		+ '<table:filter-condition table:field-number="2" table:operator="&gt;" table:value="150" table:data-type="number"/>'
		+ '<table:filter-condition table:field-number="1" table:operator="&gt;" table:value="5" table:data-type="number"/>'
		+ "</table:filter-and></table:filter></table:database-range></table:database-ranges>");
	const save = async (shift: { sheet: string; axis: "row" | "col"; at: number; count: number }) => {
		const x = await shiftStructure(await odsToXlsx(file, parseXml), shift, parseXml, serialize);
		return (await JSZip.loadAsync(await saveOds(file, x, parseXml, serialize, shift))).file("content.xml")!.async("string");
	};
	// Deleting column B: the name is #REF!, its filter condition goes, and column C's condition follows it to place 1.
	const b = await save({ sheet: "S", axis: "col", at: 2, count: -1 });
	assert.match(b, /table:name="colB"[^>]*table:cell-range-address="#REF!"/);
	assert.match(b, /target-range-address="S\.A1:S\.C3"/);
	assert.deepEqual([...b.matchAll(/field-number="(\d)" table:operator="&gt;" table:value="(\d+)"/g)].map((m) => [m[1], m[2]]), [["1", "150"]]);
	// Deleting both filtered columns leaves the range without a filter.
	const bc = await save({ sheet: "S", axis: "col", at: 2, count: -2 });
	assert.doesNotMatch(bc, /table:filter/);
	assert.match(bc, /<table:database-range [^>]*target-range-address="S\.A1:S\.B3"\/>/);
});
