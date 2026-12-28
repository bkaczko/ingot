import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { OdsError, excelFormula, isOds, odsToXlsx } from "../src/ods";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"';

async function ods(body: string, styles = "", extra: Record<string, string> = {}): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`);
	zip.file("META-INF/manifest.xml", extra.manifest ?? '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}

test("OpenDocument formulas in Excel's form", () => {
	const cases: [string, string | null][] = [
		["of:=SUM([.B2:.C4])", "SUM(B2:C4)"],
		["of:=[$Sheet2.A1]+[.$B$2]", "Sheet2!A1+$B$2"],
		["of:=[$'My Sheet'.A1:.B2]*2", "'My Sheet'!A1:B2*2"],
		["of:=SUM(['Q''s'.A1:.A3])", "SUM('Q''s'!A1:A3)"],
		['of:=IF([.A1]>0;"a;b[.x]";"c")', 'IF(A1>0,"a;b[.x]","c")'],
		['of:="say ""hi"""&[.A1]', '"say ""hi"""&A1'],
		["of:=SUM({1;2|3;4})", "SUM({1,2;3,4})"],
		["of:=COM.MICROSOFT.CONCAT([.A1];[.A2])", "_xlfn.CONCAT(A1,A2)"],
		["of:=LEGACY.NORMSDIST(1)", "NORMSDIST(1)"],
		["of:=ERRORTYPE([.A1])", "ERROR.TYPE(A1)"],
		["of:=FDIST(1;2;3;TRUE())+LEGACY.FDIST(1;2;3)+COM.MICROSOFT.F.DIST.RT(1;2;3)", "_xlfn.F.DIST(1,2,3,TRUE())+FDIST(1,2,3)+_xlfn.F.DIST.RT(1,2,3)"],
		["of:=SUM([.A1:.A5]![.A3:.B3]~[.C1])", "SUM((A1:A5 A3:B3,C1))"],
		["of:=SUM(([.C1]~[.A1:.A5]![.A3:.B3]))", "SUM((C1,A1:A5 A3:B3))"],
		["of:=RANK(1;Two~[.A1];0)+AREAS(([.A1]~[.B1])~[.C1])", "RANK(1,(Two,A1),0)+AREAS(((A1,B1),C1))"],
		["of:=AREAS([.A1]~OFFSET([.A1];1;1))", "AREAS((A1,OFFSET(A1,1,1)))"],
		["of:=[.A1]~[.B1]", "(A1,B1)"],
		["of:=SUM([.A1]~[.B1]+1)", null],
		["oooc:=FDIST(1;2;3)+FINV(0.1;2;3)", "FDIST(1,2,3)+FINV(0.1,2,3)"],
		["of:=FDIST([.A1];(2);3)", "_xlfn.F.DIST(A1,(2),3,TRUE())"],
		["of:=[$'5\" pipe'.A1]+COM.MICROSOFT.STDEV.P([$'5\" pipe'.A1:.A2])", "'5\" pipe'!A1+_xlfn.STDEV.P('5\" pipe'!A1:A2)"],
		["of:=[$'FDIST(1)'.A1]", "'FDIST(1)'!A1"],
		["of:=SUM([.A1:.B1]~[.A2])+RANK(1;([.B1]~[.B3]);0)+AREAS(([.A1]~[.A2]))", "SUM((A1:B1,A2))+RANK(1,(B1,B3),0)+AREAS((A1,A2))"],
		["of:=FINV([.A1];2;3)+SKEWP([.A1];2)", "_xlfn.F.INV(A1,2,3)+_xlfn.SKEW.P(A1,2)"],
		["of:=\"LEGACY.Data FORMULA(x)\"&[.A1]", "\"LEGACY.Data FORMULA(x)\"&A1"],
		["msoxl:=SUM(A1:A2)", "SUM(A1:A2)"],
		["of:=[.A:.A]", "A:A"],
		["of:=[.1:.3]", "1:3"],
		["of:=[.A1] ! [.A1:.B2]", "A1 A1:B2"],
		["of:=SUM([.A1:.A2]~[.C1])", "SUM((A1:A2,C1))"],
		["of:=ORG.OPENOFFICE.WEEKS([.A1];[.A2];0)", null],
		["of:=MULTIPLE.OPERATIONS([.A1];[.B1];[.C1])", null],
		["of:=[Sheet1.A1:Sheet2.B2]", "Sheet1:Sheet2!A1:B2"],
		["of:=[.#REF!]", "#REF!"],
		["of:=IF(ISERROR([.A1]);#DIV/0!;#n/a)", "IF(ISERROR(A1),#DIV/0!,#N/A)"],
		["of:=#ref!", "#REF!"],
		["of:=FORMULA([.F4])", "_xlfn.FORMULATEXT(F4)"],
		["of:=CEILING.XCL([.A1];2)", "CEILING(A1,2)"],
		["xyz:=1", null],
		["of:=1+1", "1+1"],
	];
	for (const [from, to] of cases) assert.equal(excelFormula(from), to, from);
});

test("reads values of every kind, repeats, merges, spaces, line breaks and formats", async () => {
	const styles = '<number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:number-style>'
		+ '<number:percentage-style style:name="P0"><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text>%</number:text></number:percentage-style>'
		+ '<number:currency-style style:name="C1"><number:currency-symbol>$</number:currency-symbol><number:number number:decimal-places="2" number:min-integer-digits="1" number:grouping="true"/></number:currency-style>'
		+ '<number:date-style style:name="D1"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style>'
		+ '<number:time-style style:name="T1"><number:hours number:style="long"/><number:text>:</number:text><number:minutes number:style="long"/></number:time-style>'
		+ '<style:style style:name="ce1" style:family="table-cell" style:data-style-name="N2"/>'
		+ '<style:style style:name="ce2" style:family="table-cell" style:data-style-name="P0"/>'
		+ '<style:style style:name="ce3" style:family="table-cell" style:data-style-name="C1"/>'
		+ '<style:style style:name="ce4" style:family="table-cell" style:data-style-name="D1"/>'
		+ '<style:style style:name="ce5" style:family="table-cell" style:data-style-name="T1"/>'
		+ '<style:style style:name="bold" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffff00" fo:wrap-option="wrap"/><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-weight="bold" fo:color="#ff0000" fo:font-size="14pt"/></style:style>'
		+ '<style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="2.54cm"/></style:style>'
		+ '<style:style style:name="ro1" style:family="table-row"><style:table-row-properties style:row-height="0.5in" style:use-optimal-row-height="false"/></style:style>'
		+ '<style:style style:name="ta2" style:family="table"><style:table-properties table:display="false"/></style:style>';
	const cell = (attrs: string, text = "") => `<table:table-cell ${attrs}>${text ? `<text:p>${text}</text:p>` : ""}</table:table-cell>`;
	const body = '<table:table table:name="Data"><table:table-column table:style-name="co1" table:number-columns-repeated="2"/><table:table-column table:number-columns-repeated="1022"/>'
		+ `<table:table-row>${cell('office:value-type="string"', "Name")}${cell('office:value-type="float" office:value="1234.5" table:style-name="ce1"', "1,234.50")}${cell('office:value-type="percentage" office:value="0.25" table:style-name="ce2"', "25%")}${cell('office:value-type="currency" office:currency="USD" office:value="-3.5" table:style-name="ce3"', "-$3.50")}</table:table-row>`
		+ `<table:table-row table:style-name="ro1">${cell('office:value-type="date" office:date-value="2026-01-15" table:style-name="ce4"', "2026-01-15")}${cell('office:value-type="date" office:date-value="2026-01-15T18:00:00"', "x")}${cell('office:value-type="time" office:time-value="PT10H30M00S" table:style-name="ce5"', "10:30")}${cell('office:value-type="boolean" office:boolean-value="true"', "TRUE")}</table:table-row>`
		+ `<table:table-row>${cell('table:formula="of:=SUM([.B1];[.D1])" office:value-type="float" office:value="1231"', "1231")}${cell('table:formula="of:=1/0" office:value-type="string" office:string-value="" calcext:value-type="error"', "#DIV/0!")}${cell('table:formula="of:=[.A1]&amp;&quot;!&quot;" office:value-type="string" office:string-value="Name!"', "Name!")}${cell('table:style-name="bold" office:value-type="string"', "Big")}</table:table-row>`
		+ `<table:table-row><table:table-cell office:value-type="string"><text:p>a<text:s text:c="3"/>b<text:tab/>c</text:p><text:p>second<text:line-break/>third</text:p></table:table-cell>`
		+ `<table:table-cell table:number-columns-spanned="2" table:number-rows-spanned="2" office:value-type="string"><text:p>Merged</text:p></table:table-cell><table:covered-table-cell/>${cell('office:value-type="float" office:value="7"', "7")}</table:table-row>`
		+ `<table:table-row><table:table-cell/><table:covered-table-cell table:number-columns-repeated="2"/>${cell('office:value-type="float" office:value="8"', "8")}</table:table-row>`
		+ `<table:table-row table:number-rows-repeated="3">${cell('office:value-type="float" office:value="5" table:number-columns-repeated="2"', "5")}</table:table-row>`
		+ '<table:table-row table:number-rows-repeated="1048567"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>'
		+ "</table:table>"
		+ '<table:table table:name="Hidden" table:style-name="ta2"><table:table-row><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row></table:table>'
		+ '<table:table table:name="Bad:/Name?"><table:table-row><table:table-cell table:formula="of:=[$Data.B1]*2" office:value-type="float" office:value="2469"><text:p>2469</text:p></table:table-cell></table:table-row></table:table>';
	const file = await ods(body, styles);
	assert.equal(await isOds(file), true);
	const xlsx = await odsToXlsx(file, parseXml);
	const wb = await readWorkbook(xlsx, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Data", "Hidden", "Bad__Name_"]);
	const d = wb.sheets[0]!;
	const v = (ref: string) => d.cells.get(ref)?.value ?? null;
	const t = (ref: string) => d.cells.get(ref)?.text ?? "";
	assert.equal(v("A1"), "Name");
	assert.equal(v("B1"), 1234.5);
	assert.equal(t("B1"), "1,234.50");
	assert.equal(t("C1"), "25%");
	assert.equal(v("D1"), -3.5);
	assert.match(t("D1"), /^-?\$-?3\.50$|^\(\$3\.50\)$/);
	assert.equal(v("A2"), 46037);
	assert.equal(t("A2"), "2026-01-15");
	assert.equal(v("B2"), 46037.75);
	assert.equal(v("C2"), 0.4375);
	assert.equal(t("C2"), "10:30");
	assert.equal(v("D2"), true);
	assert.equal(d.cells.get("A3")?.formula, "SUM(B1,D1)");
	assert.equal(v("A3"), 1231);
	assert.equal(t("B3"), "#DIV/0!");
	assert.equal(d.cells.get("C3")?.formula, 'A1&"!"');
	assert.equal(v("C3"), "Name!");
	assert.equal(v("D3"), "Big");
	assert.equal(v("A4"), "a   b\tc\nsecond\nthird");
	assert.equal(v("B4"), "Merged");
	assert.equal(v("D4"), 7);
	assert.equal(v("D5"), 8);
	for (const r of [6, 7, 8]) for (const c of ["A", "B"]) assert.equal(v(`${c}${r}`), 5);
	assert.equal(d.rows, 8);
	assert.equal(d.widths?.get(1), 96);
	assert.equal(d.heights?.get(2), 48);
	const look = wb.styles![d.cells.get("D3")!.style!]!;
	assert.equal(look.bold, true);
	assert.equal(look.align, "center");
	assert.equal(look.wrap, true);
	assert.match(String(look.fill), /ffff00/i);
	assert.match(String(look.color), /ff0000/i);
	// The renamed sheet's formula still points at the right sheet.
	assert.equal(wb.sheets[2]!.cells.get("A1")?.formula, "Data!B1*2");
	// Merges and the hidden sheet are in the file.
	const zip = await JSZip.loadAsync(xlsx);
	assert.match(await zip.file("xl/worksheets/sheet1.xml")!.async("string"), /<mergeCell ref="B4:C5"\/>/);
	assert.match(await zip.file("xl/workbook.xml")!.async("string"), /name="Hidden" sheetId="2" state="hidden"/);
});

test("refuses password-protected, damaged and non-spreadsheet files with a reason", async () => {
	const enc = await ods("", "", { manifest: '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>' });
	await assert.rejects(odsToXlsx(enc, parseXml), (e: Error) => e instanceof OdsError && /password-protected/.test(e.message));
	await assert.rejects(odsToXlsx(new Uint8Array([1, 2, 3]), parseXml), (e: Error) => e instanceof OdsError && /damaged/.test(e.message));
	const noContent = new JSZip();
	noContent.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet");
	await assert.rejects(odsToXlsx(await noContent.generateAsync({ type: "uint8array" }), parseXml), (e: Error) => e instanceof OdsError && /content\.xml/.test(e.message));
	await assert.rejects(odsToXlsx(await ods(""), parseXml), (e: Error) => e instanceof OdsError && /no sheets/.test(e.message));
	assert.equal(await isOds(new Uint8Array([0x50, 0x4b, 0, 0])), false);
});

test("a sheet of only empty rows, and an empty sheet among filled ones", async () => {
	const wb = await readWorkbook(await odsToXlsx(await ods('<table:table table:name="Empty"><table:table-row table:number-rows-repeated="1048576"><table:table-cell table:number-columns-repeated="16384"/></table:table-row></table:table><table:table table:name="One"><table:table-row><table:table-cell office:value-type="float" office:value="1"/></table:table-row></table:table>'), parseXml), parseXml);
	assert.deepEqual(wb.sheets.map((s) => [s.name, s.cells.size]), [["Empty", 0], ["One", 1]]);
});

test("1904 dates, defined names, covered cells, older error cells, escaped text and hidden-value formats", async () => {
	const cell = (attrs: string, text = "") => `<table:table-cell ${attrs}>${text ? `<text:p>${text}</text:p>` : ""}</table:table-cell>`;
	const body = '<table:calculation-settings><table:null-date table:date-value="1904-01-01"/></table:calculation-settings>'
		+ '<table:table table:name="Sheet 1">'
		+ `<table:table-row>${cell('office:value-type="date" office:date-value="2015-11-09"', "2015-11-09")}${cell('office:value-type="string"', "_x0041_ stays")}${cell('table:style-name="hide" office:value-type="float" office:value="57.22"', "")}</table:table-row>`
		+ `<table:table-row>${cell('table:number-rows-spanned="2" office:value-type="string"', "top")}${cell('table:formula="of:=1/0" office:value-type="string" office:string-value=""', "#DIV/0!")}${cell('table:formula="of:=1/0" office:value-type="string" office:string-value="" calcext:value-type="error"', "Err:502")}</table:table-row>`
		+ `<table:table-row><table:covered-table-cell office:value-type="string"><text:p>under</text:p></table:covered-table-cell></table:table-row>`
		+ '<table:named-expressions><table:named-range table:name="Local1" table:base-cell-address="$\'Sheet 1\'.$A$1" table:cell-range-address="$\'Sheet 1\'.$A$1:.$A$3"/></table:named-expressions>'
		+ "</table:table>"
		+ '<table:named-expressions><table:named-range table:name="Rate" table:base-cell-address="$\'Sheet 1\'.$A$1" table:cell-range-address="$\'Sheet 1\'.$C$1"/>'
		+ '<table:named-expression table:name="Twice" table:base-cell-address="$\'Sheet 1\'.$A$1" table:expression="of:=[$\'Sheet 1\'.$C$1]*2"/>'
		+ '<table:named-expression table:name="Excel_BuiltIn_Print_Area" table:base-cell-address="$\'Sheet 1\'.$A$1" table:expression="[$\'Sheet 1\'.$A$1]"/>'
		+ '<table:named-range table:name="DışVeri" table:base-cell-address="$\'Sheet 1\'.$A$1" table:cell-range-address="$\'Sheet 1\'.$B$1"/>'
		+ '<table:named-range table:name="PDOC\\10\\x" table:base-cell-address="$\'Sheet 1\'.$A$1" table:cell-range-address="$\'Sheet 1\'.$B$1"/>'
		+ '<table:named-range table:name="A1" table:base-cell-address="$\'Sheet 1\'.$A$1" table:cell-range-address="$\'Sheet 1\'.$A$1"/></table:named-expressions>';
	const styles = '<number:number-style style:name="N9P0" style:volatile="true"><number:text/></number:number-style><number:text-style style:name="N9"><number:text/><style:map style:condition="value()&gt;0" style:apply-style-name="N9P0"/></number:text-style>'
		+ '<style:style style:name="hide" style:family="table-cell" style:data-style-name="N9"/>';
	const bytes = await odsToXlsx(await ods(body, styles), parseXml);
	const wb = await readWorkbook(bytes, parseXml);
	const s = wb.sheets[0]!;
	assert.equal(wb.date1904, true);
	// 2015-11-09 counted from 1904-01-01, so Excel shows the same day.
	assert.equal(s.cells.get("A1")?.value, (Date.UTC(2015, 10, 9) - Date.UTC(1904, 0, 1)) / 86400000);
	assert.equal(s.cells.get("B1")?.value, "_x0041_ stays");
	const sheetXml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(sheetXml, /_x005F_x0041_ stays/);
	assert.match(sheetXml, /<mergeCell ref="A2:A3"\/>/);
	assert.equal(s.cells.get("C1")?.value, 57.22);
	assert.equal(s.cells.get("C1")?.text, "");
	assert.equal(s.cells.get("B2")?.value, "#DIV/0!");
	assert.equal(s.cells.get("C2")?.value, "#VALUE!");
	assert.equal(s.cells.get("A3")?.value, "under");
	assert.deepEqual(wb.names.map((n) => [n.name, n.scope, n.formula]).sort(), [
		["DışVeri", undefined, "'Sheet 1'!$B$1"],
		["Local1", 0, "'Sheet 1'!$A$1:$A$3"],
		["PDOC_10_x", undefined, "'Sheet 1'!$B$1"],
		["Rate", undefined, "'Sheet 1'!$C$1"],
		["Twice", undefined, "'Sheet 1'!$C$1*2"],
	]);
});

test("keeps fonts, with LibreOffice's stand-in fonts as the Office fonts they stand in for", async () => {
	const styles = '<style:style style:name="big" style:family="table-cell"><style:text-properties style:font-name="Carlito" fo:font-size="14pt"/></style:style>';
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet");
	zip.file("content.xml", `<?xml version="1.0"?><office:document-content ${NS} xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"><office:font-face-decls><style:font-face style:name="Carlito" svg:font-family="'Carlito'"/></office:font-face-decls><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-row><table:table-cell office:value-type="string"><text:p>plain</text:p></table:table-cell><table:table-cell table:style-name="big" office:value-type="string"><text:p>big</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`);
	zip.file("styles.xml", `<?xml version="1.0"?><office:document-styles ${NS}><office:styles><style:default-style style:family="table-cell"><style:table-cell-properties fo:wrap-option="wrap"/><style:text-properties style:font-name="Liberation Sans" fo:font-size="10pt"/></style:default-style></office:styles></office:document-styles>`);
	const out = await JSZip.loadAsync(await odsToXlsx(await zip.generateAsync({ type: "uint8array" }), parseXml));
	const fonts = (await out.file("xl/styles.xml")!.async("string")).match(/<font>.*?<\/font>/g) ?? [];
	assert.match(fonts[0]!, /<sz val="10"\/><name val="Arial"\/>/);
	// LibreOffice's defaults turn on wrapping, which it doesn't show: only the font is taken from them.
	assert.doesNotMatch(await out.file("xl/styles.xml")!.async("string"), /wrapText/);
	assert.ok(fonts.some((f) => /<sz val="14"\/><name val="Calibri"\/>/.test(f)), fonts.join(""));
});

test("renamed sheets don't chain in formulas, bad repeat counts, and unstyled cells take the default style", async () => {
	const long = "Data_values_for_the_year_two_thousand";
	const cell = (attrs: string, text = "") => `<table:table-cell ${attrs}>${text ? `<text:p>${text}</text:p>` : ""}</table:table-cell>`;
	const body = `<table:table table:name="${long}"><table:table-row>${cell('office:value-type="float" office:value="1"', "1")}</table:table-row></table:table>`
		+ `<table:table table:name="X${long}"><table:table-row>${cell('office:value-type="float" office:value="2"', "2")}</table:table-row></table:table>`
		+ `<table:table table:name="${long.slice(0, 31)}"><table:table-row>${cell('office:value-type="float" office:value="3"', "3")}</table:table-row></table:table>`
		+ `<table:table table:name="F"><table:table-row>${cell(`table:formula="of:=[$X${long}.A1]+[$${long}.A1]&amp;&quot;${long}!&quot;" office:value-type="float" office:value="3"`, "3")}`
		+ `${cell('table:number-columns-repeated="-5" office:value-type="float" office:value="7"', "7")}${cell('office:value-type="float" office:value="8"', "8")}</table:table-row>`
		+ `<table:table-row table:number-rows-repeated="-3">${cell('office:value-type="float" office:value="9"', "9")}</table:table-row></table:table>`;
	const styles = '<number:number-style style:name="N2"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>'
		+ '<style:style style:name="Default" style:family="table-cell" style:data-style-name="N2"/>';
	const bytes = await odsToXlsx(await ods(body, styles), parseXml);
	const wb = await readWorkbook(bytes, parseXml);
	const names = wb.sheets.map((s) => s.name);
	assert.equal(new Set(names.map((n) => n.toLowerCase())).size, 4);
	assert.ok(names.every((n) => n.length <= 31), names.join("|"));
	const f = wb.sheets[3]!;
	// Each sheet's formula reference goes to that sheet's new name, and the text in quotes stays as it was.
	assert.equal(f.cells.get("A1")?.formula, `'${names[1]}'!A1+'${names[0]}'!A1&"${long}!"`);
	assert.equal(f.cells.get("B1")?.value, 7);
	assert.equal(f.cells.get("C1")?.value, 8);
	assert.equal(f.cells.get("A2")?.value, 9);
	const sheetXml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet4.xml")!.async("string");
	assert.doesNotMatch(sheetXml, /<row r="-|<c r="(?![A-Z]+[1-9]\d*")/);
	assert.match(await (await JSZip.loadAsync(bytes)).file("xl/styles.xml")!.async("string"), /<cellXfs count="\d+"><xf numFmtId="2"/);
});

test("a StarCalc null date still shows each date on its own day", async () => {
	const body = '<table:calculation-settings><table:null-date table:date-value="1899-12-31"/></table:calculation-settings>'
		+ '<table:table table:name="S"><table:table-row><table:table-cell office:value-type="date" office:date-value="2024-01-15T12:00:00"><text:p>2024-01-15</text:p></table:table-cell></table:table-row></table:table>';
	const wb = await readWorkbook(await odsToXlsx(await ods(body, ""), parseXml), parseXml);
	assert.equal(wb.date1904, false);
	// Excel's 1900 system: 45306 is 2024-01-15.
	assert.equal(wb.sheets[0]!.cells.get("A1")?.value, 45306.5);
});

test("a formatted empty row is kept, and absurd digit counts in a format are capped", async () => {
	const styles = '<number:number-style style:name="N9"><number:number number:decimal-places="300000000" number:min-integer-digits="300000000"/></number:number-style>'
		+ '<style:style style:name="many" style:family="table-cell" style:data-style-name="N9"/>'
		+ '<style:style style:name="yellow" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffff00"/></style:style>';
	const body = '<table:table table:name="S">'
		+ '<table:table-row><table:table-cell office:value-type="float" office:value="1"><text:p>1</text:p></table:table-cell></table:table-row>'
		+ '<table:table-row><table:table-cell table:style-name="yellow"/></table:table-row>'
		+ '<table:table-row><table:table-cell table:style-name="many" office:value-type="float" office:value="3"><text:p>3</text:p></table:table-cell></table:table-row>'
		+ "</table:table>";
	const started = Date.now();
	const bytes = await odsToXlsx(await ods(body, styles), parseXml);
	assert.ok(Date.now() - started < 2000, "it doesn't spend seconds on a format");
	const zip = await JSZip.loadAsync(bytes);
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(sheet, /<row r="2"[^>]*>\s*<c r="A2" s="[1-9]/, "the yellow row 2 is kept with its style");
	const stylesXml = await zip.file("xl/styles.xml")!.async("string");
	const code = /formatCode="([^"]*)"/.exec(stylesXml)?.[1] ?? "";
	assert.ok(code.length > 0 && code.length < 100, `format code ${code.length} characters`);
});
