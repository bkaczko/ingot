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
import { copyExtras } from "../src/copy-extras";
import { replaceMerges } from "../src/merge";
import { addCondition, changeName, setValidation } from "../src/rules";
import { setHyperlink } from "../src/sheet-props";
import { setFrozen } from "../src/structure";
import { Calculator, resultEdits } from "../src/calc";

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
const LOOK = ["fmt", "bold", "italic", "underline", "strike", "color", "fill", "align", "valign", "wrap", "rotate", "indent", "size", "font", "border", "diagonal"] as const;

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
		["ERROR.TYPE(A1)", "ERROR.TYPE([.A1])"],
		["_xlfn.F.DIST(1,2,3,TRUE())+FDIST(1,2,3)", "FDIST(1;2;3;TRUE())+LEGACY.FDIST(1;2;3)"],
		["RANK(1,(B1:B2,B3),0)+SUM({1,2},(3))", "RANK(1;([.B1:.B2]~[.B3]);0)+SUM({1;2};(3))"],
		["_xlfn.F.INV(A1,2,3)+FINV(A1,2,3)+_xlfn.SKEW.P(A1,2,3)", "FINV([.A1];2;3)+LEGACY.FINV([.A1];2;3)+SKEWP([.A1];2;3)"],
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
	assert.equal(odfFormula("SUM(Sheet1:Sheet3!A1)"), "SUM([$Sheet1.A1:$Sheet3.A1])");
	assert.equal(odfFormula("SUM('Jan 1:Dec'!A1:B2)"), "SUM([$'Jan 1'.A1:$Dec.B2])");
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
	await format(4, 8, 4, 8, { valign: "top", rotate: 90, indent: 2, align: "right" });
	await format(7, 8, 7, 8, { valign: "center", rotate: -45 });
	await format(10, 8, 10, 8, { rotate: 255, indent: 1 });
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
		"0.0", "0", "#,##0.000", "0.000%", "d-mmm-yy", "mmm-yy", "h:mm:ss", "h:mm AM/PM", "[h]:mm", "dddd, mmmm d, yyyy", "#,##0;[Red]-#,##0", "0.00;(0.00)",
		// Three and four sections, conditions, thousands and millions, digits shown as spaces, fractions.
		'#,##0.00;[Red]-#,##0.00;"zero"', "0;-0;0;@", "[<100]0;0.00", "[>=1000]#,##0;[Red]0;0.0", "0.0,", '#,##0,,"M"', "0.0??", "???.??", "0.0#", "# ?/?", "# ??/16", "?/10"];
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
		const y = await applyFormat(x, "S", { r1: 2, c1: 1, r2: 2, c2: 1 }, { numFmt: "[DBNum1]0" }, parseXml, serialize);
		await saveOds(original, y, parseXml, serialize);
	}, OdsSaveError);
});

test("changes an .ods file can't hold are refused, not lost", async () => {
	const original = await ods('<table:table table:name="S"><table:table-row><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row></table:table>');
	const x = await odsToXlsx(original, parseXml);
	for (const change of [
		applyEdits(x, [{ sheet: "S", ref: "A2", value: 3, formula: "SUM(Sales[Amount])" }], parseXml, serialize),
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

test("records edits the way LibreOffice does while it's recording changes", async () => {
	const original = await ods(`<table:tracked-changes/><table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="10"><text:p>10</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>old</text:p></table:table-cell><table:table-cell table:formula="of:=[.A1]*2" office:value-type="float" office:value="20"><text:p>20</text:p></table:table-cell></table:table-row></table:table>`);
	const edit = async (bytes: Uint8Array, edits: Parameters<typeof applyEdits>[1]) => saveOds(bytes, await applyEdits(await odsToXlsx(bytes, parseXml), edits, parseXml, serialize), parseXml, serialize);
	// A1 and B1 typed over, D1 new, and C1 recalculated: only what was typed is a change.
	const once = await edit(original, [{ sheet: "Sheet1", ref: "A1", value: 5 }, { sheet: "Sheet1", ref: "B1", value: "new" }, { sheet: "Sheet1", ref: "D1", value: 1 }, { sheet: "Sheet1", ref: "C1", value: 10, resultOnly: true }]);
	const changes = async (bytes: Uint8Array) => {
		const doc = parseXml((await (await JSZip.loadAsync(bytes)).file("content.xml")!.async("string")));
		return Array.from(doc.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:table:1.0", "cell-content-change")).map((c) => {
			const a = c.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:table:1.0", "cell-address")[0]!;
			const prev = c.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:table:1.0", "previous")[0]!;
			const old = prev.firstChild as Element;
			return [c.getAttribute("table:id"), `${a.getAttribute("table:column")},${a.getAttribute("table:row")}`, prev.getAttribute("table:id") ?? "", old.getAttribute("office:value") ?? old.textContent, c.getElementsByTagName("dc:creator")[0]?.textContent];
		});
	};
	assert.deepEqual(await changes(once), [
		["ct1", "0,0", "", "10", "Unknown Author"],
		["ct2", "1,0", "", "old", "Unknown Author"],
		["ct3", "3,0", "", "", "Unknown Author"],
	]);
	// A second change to A1 follows its first.
	const twice = await edit(once, [{ sheet: "Sheet1", ref: "A1", value: 6 }]);
	assert.deepEqual((await changes(twice)).at(-1), ["ct4", "0,0", "ct1", "5", "Unknown Author"]);
	// Without recording, edits aren't recorded.
	const plain = await ods(`<table:table table:name="Sheet1"><table:table-row><table:table-cell office:value-type="float" office:value="10"><text:p>10</text:p></table:table-cell></table:table-row></table:table>`);
	assert.deepEqual(await changes(await edit(plain, [{ sheet: "Sheet1", ref: "A1", value: 5 }])), []);
});

test("records inserted and deleted rows and columns the way LibreOffice does while it's recording changes", async () => {
	const T = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
	const cell = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const rows = [1, 2, 3, 4].map((r) => `<table:table-row>${cell(r * 10)}${cell(r * 10 + 1)}</table:table-row>`).join("");
	// A change already recorded to B4.
	const original = await ods(`<table:tracked-changes><table:cell-content-change table:id="ct1"><table:cell-address table:column="1" table:row="3" table:table="0"/><office:change-info><dc:creator xmlns:dc="http://purl.org/dc/elements/1.1/">Ana</dc:creator><dc:date xmlns:dc="http://purl.org/dc/elements/1.1/">2026-01-01T00:00:00</dc:date></office:change-info><table:previous><table:change-track-table-cell office:value-type="float" office:value="5"/></table:previous></table:cell-content-change></table:tracked-changes><table:table table:name="Sheet1">${rows}</table:table>`);
	const shifted = async (bytes: Uint8Array, shift: { sheet: string; axis: "row" | "col"; at: number; count: number }) =>
		saveOds(bytes, await shiftStructure(await odsToXlsx(bytes, parseXml), shift, parseXml, serialize), parseXml, serialize, shift);
	const records = async (bytes: Uint8Array) => {
		const doc = parseXml(await (await JSZip.loadAsync(bytes)).file("content.xml")!.async("string"));
		const tc = doc.getElementsByTagNameNS(T, "tracked-changes")[0]!;
		return Array.from(tc.childNodes).filter((n): n is Element => n.nodeType === 1).map((r) => {
			const a = r.getElementsByTagNameNS(T, "cell-address")[0];
			const link = r.getElementsByTagNameNS(T, "change-deletion")[0]?.getAttribute("table:id");
			const gone = Array.from(r.getElementsByTagNameNS(T, "change-track-table-cell")).map((c) => c.getAttribute("office:value")).join(" ");
			return [r.localName, r.getAttribute("table:id"), r.getAttribute("table:type") ?? `${a?.getAttribute("table:column")},${a?.getAttribute("table:row")}`, r.getAttribute("table:position") ?? "", r.getAttribute("table:multi-deletion-spanned") ?? r.getAttribute("table:count") ?? "", link ?? "", gone].join("|");
		});
	};
	// Rows 2 and 3 deleted: one deletion each, the second following the first, and B4's change moves up to B2.
	assert.deepEqual(await records(await shifted(original, { sheet: "Sheet1", axis: "row", at: 2, count: -2 })), [
		"cell-content-change|ct1|1,1||||5",
		"deletion|ct2|row|1|2||20 21",
		"deletion|ct3|row|1||ct2|30 31",
	]);
	// Two columns inserted before A: one insertion, and B4's change moves to D4.
	assert.deepEqual(await records(await shifted(original, { sheet: "Sheet1", axis: "col", at: 1, count: 2 })), [
		"cell-content-change|ct1|3,3||||5",
		"insertion|ct2|column|0|2||",
	]);
	// Row 4 deleted: B4's own change is what that cell's deletion points to.
	const doc = parseXml(await (await JSZip.loadAsync(await shifted(original, { sheet: "Sheet1", axis: "row", at: 4, count: -1 }))).file("content.xml")!.async("string"));
	const gone = Array.from(doc.getElementsByTagNameNS(T, "cell-content-deletion"));
	assert.deepEqual(gone.map((g) => g.getAttribute("table:id") ?? "address"), ["address", "ct1"]);
});

test("sheets added, renamed, deleted, moved, hidden and shown in an .ods file, with what refers to them, as LibreOffice does", async () => {
	const { changeSheets } = await import("../src/sheets");
	const n = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const f = (formula: string, v: number) => `<table:table-cell table:formula="${formula}" office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const original = await ods(`<table:table table:name="Sheet1">`
		+ `<table:table-row>${f("of:=[Sheet2.A1]+1", 2)}</table:table-row><table:table-row>${f("of:=SUM([Sheet2.A1:.A2])", 3)}</table:table-row>`
		+ `<table:table-row>${f("of:=SUM([Sheet1.B1:Sheet3.B1])", 0)}</table:table-row></table:table>`
		+ `<table:table table:name="Sheet2"><table:table-row>${n(1)}</table:table-row><table:table-row>${n(2)}</table:table-row></table:table>`
		+ `<table:table table:name="Sheet3"><table:table-row>${n(5)}</table:table-row></table:table>`
		+ `<table:named-expressions><table:named-range table:name="Data" table:base-cell-address="$Sheet1.$A$1" table:cell-range-address="$Sheet2.$A$1:.$A$2"/></table:named-expressions>`);
	const step = async (file: Uint8Array, change: Parameters<typeof changeSheets>[1]) => saveOds(file, await changeSheets(await odsToXlsx(file, parseXml), change, parseXml, serialize), parseXml, serialize);
	const content = async (file: Uint8Array) => (await JSZip.loadAsync(file)).file("content.xml")!.async("string");

	// Renamed: what refers to it follows, written as LibreOffice writes it.
	const renamed = await step(original, { kind: "rename", sheet: "Sheet2", name: "My Data" });
	let xml = await content(renamed);
	for (const want of ["of:=['My Data'.A1]+1", "of:=SUM(['My Data'.A1:.A2])", "of:=SUM([Sheet1.B1:Sheet3.B1])", `table:cell-range-address="$'My Data'.$A$1:.$A$2"`]) assert.ok(xml.includes(want.replace(/'/g, "&apos;")) || xml.includes(want), want);
	let wb = await read(renamed);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Sheet1", "My Data", "Sheet3"]);
	assert.deepEqual(wb.names.map((x) => [x.name, x.formula]), [["Data", "'My Data'!$A$1:$A$2"]]);

	// Deleted: references to it are #REF!, and a run of sheets that ended on it ends on the one next to it.
	const deleted = await step(renamed, { kind: "delete", sheet: "My Data" });
	xml = await content(deleted);
	for (const want of ["of:=[#REF!]+1", "of:=SUM([#REF!])", 'table:cell-range-address="#REF!"']) assert.ok(xml.includes(want), want);
	wb = await read(deleted);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Sheet1", "Sheet3"]);
	assert.equal(wb.sheets[0]!.cells.get("A1")?.value, "#REF!");
	const ends = await step(original, { kind: "delete", sheet: "Sheet3" });
	assert.ok((await content(ends)).includes("of:=SUM([Sheet1.B1:Sheet2.B1])"));

	// Added after the first, moved to the front, hidden then shown.
	let file = await step(original, { kind: "add", name: "New", after: "Sheet1" });
	file = await step(file, { kind: "move", sheet: "Sheet3", to: 0 });
	file = await step(file, { kind: "hide", sheet: "Sheet2" });
	wb = await read(file);
	assert.deepEqual(wb.sheets.map((s) => [s.name, !!s.hidden]), [["Sheet3", false], ["Sheet1", false], ["New", false], ["Sheet2", true]]);
	assert.equal(wb.sheets[1]!.cells.get("A2")?.formula, "SUM(Sheet2!A1:A2)");
	wb = await read(await step(file, { kind: "unhide", sheet: "Sheet2" }));
	assert.deepEqual(wb.sheets.map((s) => !!s.hidden), [false, false, false, false]);
	// A pivot table reading a sheet keeps it, as in Excel.
	const pivot = await ods(`<table:table table:name="A"><table:table-row>${n(1)}</table:table-row></table:table><table:table table:name="B"><table:table-row>${n(1)}</table:table-row></table:table>`
		+ `<table:data-pilot-tables><table:data-pilot-table table:name="P" table:target-range-address="B.A3:B.B5"><table:source-cell-range table:cell-range-address="A.A1:A.A1"/></table:data-pilot-table></table:data-pilot-tables>`);
	await assert.rejects(step(pivot, { kind: "delete", sheet: "A" }), /pivot table reads A/);
});

test("merging and unmerging cells is saved into the .ods file as LibreOffice saves merged cells", async () => {
	const { setMerge } = await import("../src/merge");
	const body = '<table:table table:name="Data"><table:table-column table:number-columns-repeated="5"/>'
		+ '<table:table-row><table:table-cell office:value-type="string"><text:p>Title</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>gone</text:p></table:table-cell><table:table-cell table:number-columns-repeated="3"/></table:table-row>'
		+ '<table:table-row table:number-rows-repeated="3"><table:table-cell table:number-columns-repeated="5"/></table:table-row>'
		+ '<table:table-row><table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="1" office:value-type="string"><text:p>Old</text:p></table:table-cell><table:covered-table-cell/><table:table-cell table:number-columns-repeated="3"/></table:table-row>'
		+ "</table:table>";
	const original = await ods(body);
	let x = await odsToXlsx(original, parseXml);
	assert.deepEqual((await readWorkbook(x, parseXml)).sheets[0]!.merges, [{ r1: 5, c1: 1, r2: 5, c2: 2 }]);
	x = (await setMerge(x, "Data", { r1: 1, c1: 1, r2: 2, c2: 3 }, true, parseXml, serialize)).bytes;
	x = (await setMerge(x, "Data", { r1: 5, c1: 1, r2: 5, c2: 2 }, false, parseXml, serialize)).bytes;
	const saved = await saveOds(original, x, parseXml, serialize);
	const wb = await read(saved);
	assert.deepEqual(wb.sheets[0]!.merges, [{ r1: 1, c1: 1, r2: 2, c2: 3 }]);
	assert.equal(wb.sheets[0]!.cells.get("A1")?.value, "Title");
	assert.equal(wb.sheets[0]!.cells.get("B1")?.value ?? null, null);
	assert.equal(wb.sheets[0]!.cells.get("A5")?.value, "Old");
	const content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.match(content, /<table:table-cell [^>]*table:number-columns-spanned="3" table:number-rows-spanned="2"[^>]*><text:p>Title<\/text:p><\/table:table-cell><table:covered-table-cell\/><table:covered-table-cell\/>/);
	assert.equal((content.match(/covered-table-cell/g) ?? []).length, 5);
});

test("an .ods sheet's filter is read with its conditions, and adding, changing and removing one is saved", async () => {
	const { saveFilter } = await import("../src/filter");
	const rows = [["Fruit", "Qty"], ["Apple", 5], ["Pear", 2], ["Plum", 9], ["Apple", 1]];
	const row = (cells: (string | number)[], hidden = false) => `<table:table-row${hidden ? ' table:visibility="filter"' : ""}>${cells.map((v) => typeof v === "number" ? `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>` : `<table:table-cell office:value-type="string"><text:p>${v}</text:p></table:table-cell>`).join("")}</table:table-row>`;
	const body = `<table:table table:name="Data"><table:table-column table:number-columns-repeated="2"/>${rows.map((r, i) => row(r, i === 2)).join("")}</table:table>`
		+ '<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="Data.A1:Data.B5" table:display-filter-buttons="true"><table:filter><table:filter-condition table:field-number="1" table:value="3" table:operator="&gt;" table:data-type="number"/></table:filter></table:database-range></table:database-ranges>';
	const original = await ods(body);
	let x = await odsToXlsx(original, parseXml);
	let sheet = (await readWorkbook(x, parseXml)).sheets[0]!;
	const af = sheet.autoFilters![0]!;
	assert.deepEqual([af.range, [...af.columns]], [{ r1: 1, c1: 1, r2: 5, c2: 2 }, [[2, { custom: [{ op: "greaterThan", val: "3" }], and: false }]]]);
	assert.deepEqual([...(sheet.hiddenRows ?? [])], [3]);
	// Show only apples: the Qty condition stays, Fruit gets a list.
	x = await saveFilter(x, sheet, af, { columns: new Map([...af.columns, [1, { values: ["Apple"], blank: false }]]) }, parseXml, serialize, false, () => false);
	let saved = await saveOds(original, x, parseXml, serialize);
	let content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.match(content, /<table:filter><table:filter-and><table:filter-condition table:field-number="0" table:value="Apple" table:operator="="><table:filter-set-item table:value="Apple"\/><\/table:filter-condition><table:filter-condition table:field-number="1" table:value="3" table:operator="&gt;" table:data-type="number"\/><\/table:filter-and><\/table:filter>/);
	sheet = (await read(saved)).sheets[0]!;
	assert.deepEqual([...(sheet.hiddenRows ?? [])].sort(), [3, 4, 5]);
	assert.deepEqual([...sheet.autoFilters![0]!.columns.keys()].sort(), [1, 2]);
	assert.match(content, /<table:table-row table:visibility="filter">/);
	// Removing the filter takes the database range away and shows the rows.
	x = await odsToXlsx(saved, parseXml);
	const s2 = (await readWorkbook(x, parseXml)).sheets[0]!;
	x = await saveFilter(x, s2, s2.autoFilters![0]!, { remove: true }, parseXml, serialize, false, () => false);
	saved = await saveOds(saved, x, parseXml, serialize);
	content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.doesNotMatch(content, /database-range/);
	sheet = (await read(saved)).sheets[0]!;
	assert.deepEqual([sheet.autoFilters?.length ?? 0, sheet.hiddenRows?.size ?? 0], [0, 0]);
	// And a new one.
	x = await saveFilter(x, sheet, { range: { r1: 1, c1: 1, r2: 5, c2: 2 }, columns: new Map() }, { add: true }, parseXml, serialize, false, () => false);
	saved = await saveOds(saved, x, parseXml, serialize);
	content = await (await JSZip.loadAsync(saved)).file("content.xml")!.async("string");
	assert.match(content, /<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="Data\.A1:Data\.B5" table:display-filter-buttons="true"\/><\/table:database-ranges>/);
});

test("a chart inserted in an .ods file is saved as an embedded chart object reading the sheet's cells", async () => {
	const { insertChart } = await import("../src/chart-insert");
	const original = new Uint8Array(readFileSync("tests/fixtures/budget.ods"));
	let x = await odsToXlsx(original, parseXml);
	x = (await insertChart(x, "Budget", "Budget!A1:C4", "column", "Spend", await readWorkbook(x, parseXml), parseXml, serialize)).bytes;
	const saved = await saveOds(original, x, parseXml, serialize);
	const zip = await JSZip.loadAsync(saved);
	const content = await zip.file("content.xml")!.async("string");
	assert.match(content, /<draw:frame [^>]*table:end-cell-address="Budget\.M16"[^>]*><draw:object [^>]*draw:notify-on-update-of-ranges="Budget\.\$A\$2:\.\$A\$4 Budget\.\$B\$2:\.\$B\$4 Budget\.\$B\$1 Budget\.\$C\$2:\.\$C\$4 Budget\.\$C\$1" xlink:href="\.\/Object 2"/);
	const chart = await zip.file("Object 2/content.xml")!.async("string");
	assert.match(chart, /<chart:chart [^>]*chart:class="chart:bar"><chart:title><text:p>Spend<\/text:p><\/chart:title>/);
	assert.match(chart, /<chart:series chart:style-name="s0" chart:values-cell-range-address="Budget\.\$B\$2:\.\$B\$4" chart:label-cell-address="Budget\.\$B\$1" chart:class="chart:bar">/);
	assert.match(await zip.file("META-INF/manifest.xml")!.async("string"), /manifest:full-path="Object 2\/"[^>]*manifest:media-type="application\/vnd\.oasis\.opendocument\.chart"/);
	// Ingot reads it back as a chart of the same cells; a second save adds nothing.
	const back = await odsToXlsx(saved, parseXml);
	const backZip = await JSZip.loadAsync(back);
	const charts = Object.keys(backZip.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n));
	assert.equal(charts.length, 2);
	assert.match((await Promise.all(charts.map((c) => backZip.file(c)!.async("string")))).join(""), /Budget!\$C\$2:\$C\$4/);
	assert.equal(await saveOds(saved, back, parseXml, serialize), saved);
	// A kind an .ods file can't hold here is refused.
	const y = (await insertChart(await odsToXlsx(original, parseXml), "Budget", "Budget!A1:B4", "waterfall", "", await readWorkbook(x, parseXml), parseXml, serialize)).bytes;
	await assert.rejects(saveOds(original, y, parseXml, serialize), /column, bar, line, area, pie and doughnut/);
});

test("a blank run takes each column's own format, and a number in a TRUE or FALSE cell stays a number", async () => {
	const styles = '<number:currency-style style:name="N1"><number:currency-symbol>$</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:currency-style><number:boolean-style style:name="N2"><number:boolean/></number:boolean-style>'
		+ '<style:style style:name="money" style:family="table-cell" style:data-style-name="N1"/><style:style style:name="yes" style:family="table-cell" style:data-style-name="N2"/>';
	const cell = (v: string) => `<table:table-cell table:style-name="yes" office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const wb = await read(await ods('<table:table table:name="S"><table:table-column table:default-cell-style-name="money"/><table:table-column table:number-columns-repeated="3"/>'
		+ '<table:table-row><table:table-cell table:number-columns-repeated="2"/><table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row>'
		+ `<table:table-row>${cell("620.5")}${cell("1")}${cell("0")}${cell("5")}</table:table-row></table:table>`, styles));
	const s = wb.sheets[0]!;
	assert.match(look(wb, 0, "A1")?.fmt ?? "", /\$/);
	assert.equal(look(wb, 0, "B1")?.fmt ?? "General", "General");
	assert.deepEqual(["A2", "B2", "C2", "D2"].map((r) => s.cells.get(r)?.value), [620.5, true, false, 5]);
});

test("a number past the last date is saved as a number, not a date LibreOffice can't read", async () => {
	const bytes = await ods('<table:table table:name="S"><table:table-row><table:table-cell table:style-name="d" office:value-type="date" office:date-value="2026-01-31"><text:p>2026-01-31</text:p></table:table-cell></table:table-row></table:table>',
		'<number:date-style style:name="N1"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style><style:style style:name="d" style:family="table-cell" style:data-style-name="N1"/>');
	for (const [value, saved] of [[2958465, /office:date-value="9999-12-31T00:00:00"/], [2958466, /office:value="2958466"/], [5551234567, /office:value="5551234567"/]] as const) {
		const out = await saveOds(bytes, await applyEdits(await odsToXlsx(bytes, parseXml), [{ sheet: "S", ref: "A1", value }], parseXml, serialize), parseXml, serialize);
		assert.match(await (await JSZip.loadAsync(out)).file("content.xml")!.async("string"), saved);
		assert.equal((await read(out)).sheets[0]!.cells.get("A1")?.value, value);
	}
});

test("an .ods array formula keeps the cells it fills when its result changes size, as in LibreOffice, and can be edited and cleared", async () => {
	const cell = (v: number, more = "") => `<table:table-cell${more} office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
	const matrix = (f: string) => ` table:formula="of:=${f}" table:number-matrix-columns-spanned="1" table:number-matrix-rows-spanned="3"`;
	const file = await ods(`<table:table table:name="S">${[1, 2, 3].map((r) => `<table:table-row>${cell(r)}${cell(r, r === 1 ? matrix("IF([.A1]&gt;1;5;[.A1:.A3])") : "")}${cell(r, r === 1 ? matrix("COM.MICROSOFT.FILTER([.A1:.A3];[.A1:.A3]&lt;4)") : "")}</table:table-row>`).join("")}</table:table>`);
	const wb = await read(file);
	assert.deepEqual([wb.sheets[0]!.cells.get("B1")!.spill, wb.sheets[0]!.cells.get("B1")!.dynamic], ["B1:B3", undefined]);
	const calc = new Calculator(wb);
	const type = async (inputs: { ref: string; input: string }[], from = file) => {
		calc.setMany("S", inputs);
		const edits = inputs.map(({ ref, input }) => ({ sheet: "S", ref, value: calc.value("S", ref), ...input.startsWith("=") ? { formula: input.slice(1), array: true } : {} }));
		const arrays = calc.arrays(), results = resultEdits(calc.changedFormulaCells(), wb, (_s, ref) => inputs.some((i) => i.ref === ref));
		return saveOds(from, await applyEdits(await odsToXlsx(from, parseXml), [...edits, ...results.edits], parseXml, serialize, { arrays }), parseXml, serialize);
	};
	const shown = async (b: Uint8Array, col: string) => { const c = (await read(b)).sheets[0]!.cells; return [...[1, 2, 3].map((r) => c.get(`${col}${r}`)?.value ?? null), c.get(`${col}1`)?.spill]; };
	const grown = await type([{ ref: "A1", input: "7" }]);
	assert.deepEqual(await shown(grown, "B"), [5, 5, 5, "B1:B3"]);
	assert.deepEqual(await shown(grown, "C"), [2, 3, "#N/A", "C1:C3"]);
	// Another formula in its first cell, a value typed over a result, and Delete on the first cell.
	assert.deepEqual(await shown(await type([{ ref: "B1", input: "=A2:A3*2" }], grown), "B"), [4, 6, null, "B1:B2"]);
	const over = await applyEdits(await odsToXlsx(file, parseXml), [{ sheet: "S", ref: "B2", value: 9 }], parseXml, serialize);
	assert.deepEqual(await shown(await saveOds(file, over, parseXml, serialize), "B"), ["#SPILL!", 9, null, "B1"]);
	const cleared = await applyEdits(await odsToXlsx(file, parseXml), [{ sheet: "S", ref: "B1", value: null }], parseXml, serialize);
	assert.deepEqual(await shown(await saveOds(file, cleared, parseXml, serialize), "B"), [null, null, null, undefined]);
	calc.free();
});

const num = (n: number, more = "") => `<table:table-cell ${more} office:value-type="float" office:value="${n}"><text:p>${n}</text:p></table:table-cell>`;
const contentOf = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("content.xml")!.async("string");

test("a character XML can't hold never makes it into the file: Word's line break starts a new line", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row>${num(1)}</table:table-row></table:table>`);
	const edited = await applyEdits(await odsToXlsx(src, parseXml), [{ sheet: "S", ref: "A1", value: "one\u000btwo\u0002\uffff" }], parseXml, serialize);
	const out = await saveOds(src, edited, parseXml, serialize);
	// eslint-disable-next-line no-control-regex
	assert.doesNotMatch(await contentOf(out), /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/);
	assert.equal((await read(out)).sheets[0]!.cells.get("A1")?.value, "one\ntwo");
});

test("a relative name reads from its own cell, and stays as it is when rows or columns move", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row>${num(1)}${num(2)}</table:table-row></table:table><table:named-expressions><table:named-expression table:name="LEFTY" table:base-cell-address="$S.$C$3" table:expression="[.B3]"/><table:named-range table:name="Fixed" table:base-cell-address="$S.$C$3" table:cell-range-address="$S.$B$1:.$B$2"/></table:named-expressions>`);
	assert.deepEqual((await read(src)).names.map((n) => [n.name, n.formula]), [["LEFTY", "S!XFD1"], ["Fixed", "S!$B$1:$B$2"]]);
	for (const axis of ["row", "col"] as const) {
		const s = { sheet: "S", axis, at: 1, count: 1 };
		const out = await saveOds(src, await shiftStructure(await odsToXlsx(src, parseXml), s, parseXml, serialize), parseXml, serialize, s);
		assert.match(await contentOf(out), /table:name="LEFTY" table:base-cell-address="\$S\.\$C\$3" table:expression="\[\.B3\]"/);
		assert.deepEqual((await read(out)).names.map((n) => n.formula), ["S!XFD1", axis === "row" ? "S!$B$2:$B$3" : "S!$C$1:$C$2"]);
	}
});

test("relative names of every kind keep meaning the same place when rows or columns come and go, and when changed", async () => {
	const named = (name: string, attrs: string) => `<table:named-expression table:name="${name}" ${attrs}/>`;
	const src = await ods(`<table:table table:name="S"><table:table-row>${num(1)}${num(2)}${num(3)}${num(4)}</table:table-row></table:table><table:named-expressions>${named("ColL", 'table:base-cell-address="$S.$C$1" table:expression="SUM([.B:.B])"')}${named("RowU", 'table:base-cell-address="$S.$A$3" table:expression="SUM([.2:.2])"')}<table:named-range table:name="LeftR" table:base-cell-address="$S.$C$3" table:cell-range-address="$S.B3"/></table:named-expressions>`);
	const list = async (b: Uint8Array) => (await contentOf(b)).match(/<table:named-expressions>.*<\/table:named-expressions>/)![0];
	const was = await list(src);
	for (const [axis, at, count] of [["col", 2, 1], ["row", 2, 1], ["row", 3, -1], ["col", 3, -1]] as const) {
		const s = { sheet: "S", axis, at, count };
		assert.equal(await list(await saveOds(src, await shiftStructure(await odsToXlsx(src, parseXml), s, parseXml, serialize), parseXml, serialize, s)), was, `${axis} ${at} ${count}`);
	}
	// Changed in Ingot, a name is written for the cell it was; a new one far enough in that LibreOffice needn't go round the edge.
	let b = await odsToXlsx(src, parseXml);
	b = await changeName(b, { old: (await readWorkbook(b, parseXml)).names.find((n) => n.name === "LeftR")!, next: { name: "LeftR", formula: "S!XFD1*2" } }, parseXml, serialize);
	b = await changeName(b, { next: { name: "Above", formula: "S!A1048576" } }, parseXml, serialize);
	const now = await list(await saveOds(src, b, parseXml, serialize));
	assert.match(now, /table:name="LeftR" table:base-cell-address="\$S\.\$C\$3" table:expression="\[\$S\.B3\]\*2"/);
	assert.match(now, /table:name="Above" table:base-cell-address="\$S\.\$[A-Z]+\$524288" table:cell-range-address="\$S\.[A-Z]+524287"/);
});

test("a rule and a check comparing with the cell above, from the first row, are written where that isn't round the edge", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row>${num(1)}${num(2)}</table:table-row></table:table>`);
	let b = await odsToXlsx(src, parseXml);
	b = await addCondition(b, "S", [{ r1: 1, c1: 1, r2: 9, c2: 1 }], { kind: "expression", formula: "A1=A1048576" }, { fill: "#ff0000" }, parseXml, serialize);
	b = await setValidation(b, "S", [{ r1: 1, c1: 2, r2: 9, c2: 2 }], { type: "custom", formula1: "B1>B1048576", allowBlank: true, arrow: true, errorStyle: "stop" }, parseXml, serialize);
	const out = await saveOds(src, b, parseXml, serialize), xml = await contentOf(out);
	assert.match(xml, /calcext:value="formula-is\(\[\.[A-Z]+524288\]=\[\.[A-Z]+524287\]\)"/);
	assert.match(await (await JSZip.loadAsync(await odsToXlsx(out, parseXml))).file("xl/worksheets/sheet1.xml")!.async("string"), /<formula>A1=A1048576<\/formula>[^]*<formula1>B1&gt;B1048576<\/formula1>/);
	assert.match(xml, /is-true-formula\(\[\.[A-Z]+524288\]&gt;\[\.[A-Z]+524287\]\)/);
});

test("a rule on a whole column stays on all of it, in the file as on screen", () => {
	assert.equal(shiftList("S.A1:S.A1048576", null, { sheet: "S", axis: "row", at: 1, count: 1 }), "S.A1:S.A1048576");
	assert.equal(shiftList("S.A1:S.A1048576", null, { sheet: "S", axis: "row", at: 5, count: -1 }), "S.A1:S.A1048576");
});

test("a repeated row's merged cells are merged in each row, and stay so when one is inserted among them", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row table:number-rows-repeated="3">${num(1, 'table:number-columns-spanned="2" table:number-rows-spanned="1"')}<table:covered-table-cell/>${num(3)}</table:table-row></table:table>`);
	const merged = async (b: Uint8Array) => (await read(b)).sheets[0]!.merges?.map((m) => `${m.r1}:${m.c1}-${m.c2}`);
	assert.deepEqual(await merged(src), ["1:1-2", "2:1-2", "3:1-2"]);
	const s = { sheet: "S", axis: "row" as const, at: 2, count: 1 };
	assert.deepEqual(await merged(await saveOds(src, await shiftStructure(await odsToXlsx(src, parseXml), s, parseXml, serialize), parseXml, serialize, s)), ["1:1-2", "3:1-2", "4:1-2"]);
});

test("copied cells take their rules, checks, links and notes along in an .ods file too, and merged cells come apart", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p>one</text:p></table:table-cell>${num(2)}${num(3, 'table:number-columns-spanned="2" table:number-rows-spanned="1"')}<table:covered-table-cell/></table:table-row><table:table-row>${num(2)}</table:table-row></table:table>`);
	const save = async (b: Uint8Array, change: (x: Uint8Array) => Promise<Uint8Array>) => saveOds(b, await change(await odsToXlsx(b, parseXml)), parseXml, serialize);
	const A = [{ r1: 1, c1: 1, r2: 2, c2: 1 }];
	const dressed = await save(src, async (b) => {
		b = await addCondition(b, "S", A, { kind: "expression", formula: "A1>1" }, { fill: "#92d050" }, parseXml, serialize);
		b = await setValidation(b, "S", A, { type: "whole", operator: "greaterThan", formula1: "0", allowBlank: true, arrow: true, errorStyle: "stop" }, parseXml, serialize);
		return setComment(await setHyperlink(b, "S", "A1", { url: "https://example.com/" }, parseXml, serialize), "S", "A1", "mine", parseXml, serialize);
	});
	const out = await save(dressed, async (b) => {
		b = await applyEdits(b, [{ sheet: "S", ref: "D1", value: "one" }, { sheet: "S", ref: "D2", value: 2 }], parseXml, serialize);
		b = await copyExtras(b, { sheet: "S", toSheet: "S", what: "all", parts: [{ from: A[0]!, row: 1, col: 4 }] }, parseXml, serialize);
		return replaceMerges(b, "S", [{ r1: 1, c1: 3, r2: 1, c2: 4 }], [], false, parseXml, serialize);
	});
	const s = (await read(out)).sheets[0]!, at = (list?: { ranges: { c1: number }[] }[]) => list?.flatMap((x) => x.ranges.map((r) => r.c1)).sort();
	assert.deepEqual([at(s.conditions), at(s.validations), s.merges?.length ?? 0], [[1, 4], [1, 4], 0]);
	assert.ok(s.hyperlinks?.has("D1") && s.comments?.has("D1") && s.comments.has("A1"));
	assert.equal(s.cells.get("D1")?.value, "one");
});

test("formulas with ranges joined or crossed in ways only OpenDocument writes apart", () => {
	for (const [excel, odf] of [
		["S!$A$1:$A$2,S!$C$1:$C$2", "[$S.$A$1:.$A$2]~[$S.$C$1:.$C$2]"],
		["SUM(A1:B2 (A1,B2))", "SUM([.A1:.B2]!([.A1]~[.B2]))"],
		["SUM(Rows Cols)", "SUM(Rows!Cols)"],
		["SUM(A1:C3 OFFSET(A1,1,1))", "SUM([.A1:.C3]!OFFSET([.A1];1;1))"],
		["A1 + B1", "[.A1] + [.B1]"],
		["IF(A1, B1 ,{1,2})", "IF([.A1]; [.B1] ;{1;2})"],
	] as const) assert.equal(odfFormula(excel), odf);
	// F.DIST without its last argument, with a list among the others.
	assert.match(excelFormula("of:=COM.MICROSOFT.F.DIST({1;2;3};2;3;TRUE())"), /F\.DIST\(\{1,2,3\},2,3,TRUE\(\)\)/);
	assert.equal(shiftOdfFormula("of:=SUM([.$2:.$5])", "S", { sheet: "S", axis: "row", at: 1, count: 1 }), "of:=SUM([.$3:.$6])");
});

test("a name that works something out from a cell is saved as that, not as a range", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row>${num(5)}</table:table-row></table:table>`);
	const out = await saveOds(src, await changeName(await odsToXlsx(src, parseXml), { next: { name: "Tax", formula: "0.2*S!$A$1" } }, parseXml, serialize), parseXml, serialize);
	assert.match(await contentOf(out), /<table:named-expression [^>]*table:expression="0\.2\*\[\$S\.\$A\$1\]"/);
	assert.deepEqual((await read(out)).names.map((n) => [n.name, n.formula]), [["Tax", "0.2*S!$A$1"]]);
});

test("a check on a whole column stays on all of it when rows are inserted or deleted, in the file as on screen", async () => {
	const src = await ods(`<table:table table:name="S">${`<table:table-row>${num(1)}${num(2)}</table:table-row>`.repeat(3)}</table:table>`);
	const checked = await saveOds(src, await setValidation(await odsToXlsx(src, parseXml), "S", [{ r1: 1, c1: 2, r2: 1048576, c2: 2 }], { type: "list", formula1: '"Yes,No"', allowBlank: true, arrow: true, errorStyle: "stop" }, parseXml, serialize), parseXml, serialize);
	const where = async (b: Uint8Array) => (await read(b)).sheets[0]!.validations?.map((v) => v.ranges);
	const whole = [[{ r1: 1, c1: 2, r2: 1048576, c2: 2 }]];
	assert.deepEqual(await where(checked), whole);
	for (const [at, count] of [[1, 1], [1, -1], [2, 1], [3, -1], [3, 2]] as const) {
		const s = { sheet: "S", axis: "row" as const, at, count };
		const out = await saveOds(checked, await shiftStructure(await odsToXlsx(checked, parseXml), s, parseXml, serialize), parseXml, serialize, s);
		assert.deepEqual(await where(out), whole, `${count} at ${at}`);
		assert.equal((await read(out)).sheets[0]!.cells.get("A1")?.value ?? null, at === 1 && count === 1 ? null : 1);
	}
});

test("a rule's range down to the sheet's last row is saved as it is", async () => {
	const src = await ods(`<table:table table:name="S"><table:table-row>${num(1)}${num(2)}</table:table-row></table:table>`);
	for (const formula of ["SUM(B4:B1048576)>1", "AND(SUM(B2:B1048576)>0,A1048576<9)"]) {
		const b = await addCondition(await odsToXlsx(src, parseXml), "S", [{ r1: 1, c1: 2, r2: 8, c2: 2 }], { kind: "expression", formula }, { fill: "#ff0000" }, parseXml, serialize);
		assert.deepEqual((await read(await saveOds(src, b, parseXml, serialize))).sheets[0]!.conditions?.map((c) => c.rules[0]!.formulas), [[formula]]);
	}
});
