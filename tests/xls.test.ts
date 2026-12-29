import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "jszip";
import { CFB, utils, write } from "xlsx";
import { XlsError, fixNames, spellRefs, markLinks, xlsToXlsx, xlsbToXlsx } from "../src/xls";
import { readXlsLinks, readXlsPages } from "../src/xls-page";
import { type XlsRules, addRules } from "../src/xls-rules";
import { readXlsLooks } from "../src/xls-styles";
import { readWorkbook } from "../src/xlsx";
import { writeCompound } from "../src/crypt/cfb";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

// tests/fixtures/budget.xls: openpyxl-budget.xlsx saved as .xls by LibreOffice.
test("reads an .xls workbook's values, formulas and number formats", async () => {
	const xls = new Uint8Array(readFileSync("tests/fixtures/budget.xls"));
	const xlsx = new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const [a, b] = [await readWorkbook(xlsToXlsx(xls), parseXml), await readWorkbook(xlsx, parseXml)];
	assert.deepEqual(a.sheets.map((s) => s.name), b.sheets.map((s) => s.name));
	assert.equal(a.sheets[0]!.comments?.get("A2")?.text, "fixed lease");
	for (const sb of b.sheets) {
		const sa = a.sheets.find((s) => s.name === sb.name)!;
		for (const [ref, cb] of sb.cells) {
			if (cb.value === null) continue;
			const ca = sa.cells.get(ref);
			assert.equal(ca?.value, cb.value, `${sb.name}!${ref}`);
			assert.equal(ca?.text, cb.text, `${sb.name}!${ref} text`);
			// LibreOffice saves a TRUE or FALSE typed in a cell as the formula =TRUE() in .xls files.
			if (typeof cb.value !== "boolean") assert.equal(!!ca?.formula, !!cb.formula, `${sb.name}!${ref} formula`);
			if (cb.formula && typeof cb.value !== "boolean") assert.equal(ca!.formula!.replace(/\$/g, ""), cb.formula.replace(/\$/g, ""));
		}
	}
});

test("refuses damaged, empty and non-Excel files with a reason", () => {
	assert.throws(() => xlsToXlsx(new Uint8Array([1, 2, 3])), (e: Error) => e instanceof XlsError && /damaged/.test(e.message));
	assert.throws(() => xlsToXlsx(new TextEncoder().encode("a,b\n1,2\n".repeat(100))), (e: Error) => e instanceof XlsError && /damaged/.test(e.message));
	assert.throws(() => xlsToXlsx(writeCompound(new Map([["Workbook", new Uint8Array(4000)]]))), (e: Error) => e instanceof XlsError);
	const cut = new Uint8Array(readFileSync("tests/fixtures/budget.xls")).slice(0, 3000);
	assert.throws(() => xlsToXlsx(cut), (e: Error) => e instanceof XlsError);
});

test("a sheet renamed onto another sheet's name keeps both sheets' cells", async () => {
	const { utils, write } = await import("xlsx");
	const wb = utils.book_new();
	utils.book_append_sheet(wb, utils.aoa_to_sheet([[1]]), "xQy");
	utils.book_append_sheet(wb, utils.aoa_to_sheet([[2]]), "x_y");
	utils.book_append_sheet(wb, utils.aoa_to_sheet([[3]]), "F");
	const bytes = new Uint8Array(write(wb, { bookType: "biff8", type: "array" }) as ArrayBuffer);
	// "x:y" isn't a name Excel allows, but old files can hold one: patch it into the sheet list.
	const buf = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const wide = buf.indexOf(Buffer.from("xQy", "utf16le")), narrow = buf.indexOf("xQy");
	assert.ok(wide > 0 || narrow > 0);
	if (wide > 0) bytes[wide + 2] = ":".charCodeAt(0);
	else bytes[narrow + 1] = ":".charCodeAt(0);
	const out = await readWorkbook(xlsToXlsx(bytes), parseXml);
	assert.deepEqual(out.sheets.map((s) => s.name), ["x_y", "x_y_2", "F"]);
	assert.equal(out.sheets[0]!.cells.get("A1")?.value, 1);
	assert.equal(out.sheets[1]!.cells.get("A1")?.value, 2);
});

test("opens a password-protected .xls workbook with its password, in each of Excel's ways of encrypting one", async () => {
	const { createHash } = await import("crypto");
	const { md5 } = await import("../src/crypt/biff");
	const { WrongPassword } = await import("../src/crypt/office");
	const { XlsLocked, isLockedXls, unlockXls, defaultXlsKey } = await import("../src/xls");
	for (const text of ["", "a", "abc", "x".repeat(55), "y".repeat(56), "z".repeat(64), "w".repeat(1000)]) {
		const data = new TextEncoder().encode(text);
		assert.equal(Buffer.from(md5(data)).toString("hex"), createHash("md5").update(data).digest("hex"));
	}
	const cases: [string, string, string, unknown][] = [
		["poi-xor-abc.xls", "abc", "A3", 3],
		["poi-rc4-password.xls", "password", "D5", null],
		["poi-cryptoapi-freedom.xls", "freedom", "A1", "hello there!"],
	];
	for (const [name, password, ref, value] of cases) {
		const bytes = new Uint8Array(readFileSync(`tests/fixtures/${name}`));
		assert.ok(isLockedXls(bytes), name);
		assert.throws(() => xlsToXlsx(bytes), XlsLocked);
		assert.throws(() => unlockXls(bytes, password.toUpperCase()), WrongPassword, name);
		assert.equal(defaultXlsKey(bytes), null);
		const wb = await readWorkbook(xlsToXlsx(bytes, unlockXls(bytes, password)), parseXml);
		const cell = wb.sheets[0]!.cells.get(ref);
		if (value === null) assert.match(String(cell?.value), /^A ZIP bomb is a variant of mail-bombing/);
		else assert.equal(cell?.value, value, name);
	}
	assert.ok(!isLockedXls(new Uint8Array(readFileSync("tests/fixtures/budget.xls"))));
	// Excel 95, protected only from changes: Excel's no-password default opens it.
	const excel95 = new Uint8Array(readFileSync("tests/fixtures/poi-excel95-no-password.xls"));
	assert.ok(isLockedXls(excel95));
	const key = defaultXlsKey(excel95);
	assert.equal(key?.kind, "xor");
	const wb = await readWorkbook(xlsToXlsx(excel95, key!), parseXml);
	assert.equal(wb.sheets[0]!.cells.get("B3")?.value, "PI PAD Attenuator (ver 3.2)");
	assert.equal(wb.sheets[0]!.cells.get("K3")?.formula, "POWER(10,ATT/10)");
});

test("an .xls workbook keeps its fonts, fills, borders and alignment, and styled empty cells", async () => {
	const wb = await readWorkbook(xlsToXlsx(new Uint8Array(readFileSync("tests/fixtures/styled.xls"))), parseXml);
	const sheet = wb.sheets[0]!;
	const style = (ref: string) => wb.styles![sheet.cells.get(ref)?.style ?? sheet.blank?.get(ref) ?? 0]!;
	assert.deepEqual(
		{ bold: style("A1").bold, italic: style("A1").italic, color: style("A1").color, size: style("A1").size, font: style("A1").font },
		{ bold: true, italic: true, color: "#ff0000", size: 14, font: "Times New Roman" },
	);
	assert.deepEqual({ underline: style("A2").underline, strike: style("A2").strike, fill: style("A2").fill, align: style("A2").align, wrap: style("A2").wrap }, { underline: true, strike: true, fill: "#ffff00", align: "center", wrap: true });
	// An empty cell with borders, which SheetJS on its own leaves out.
	assert.deepEqual(style("B3").border, { left: { style: "thin", color: "#0000ff" }, right: { style: "medium", color: "#000000" }, top: { style: "dashed", color: "#000000" }, bottom: { style: "double", color: "#000000" } });
	assert.equal(style("A1").baseFont, "Arial");
});

// tests/fixtures/calamine-formula-values.xlsb has =CONCAT("A", "b"), stored as _xlfn.CONCAT.
test("newer functions keep the prefix Excel stores them with, in an .xlsb workbook", async () => {
	const xlsx = xlsbToXlsx(new Uint8Array(readFileSync("tests/fixtures/calamine-formula-values.xlsb")));
	const sheet = await (await JSZip.loadAsync(xlsx)).file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(sheet, /<f>_xlfn\.CONCAT\(/);
});

// tests/fixtures/libreoffice-newer-functions.xls: CONCAT, STDEV.S and IFS in cells and CONCAT in a name, saved as .xls by LibreOffice.
test("newer functions in an .xls workbook, a name's too, keep the prefix Excel stores them with", async () => {
	const zip = await JSZip.loadAsync(xlsToXlsx(new Uint8Array(readFileSync("tests/fixtures/libreoffice-newer-functions.xls"))));
	const formulas = [...(await zip.file("xl/worksheets/sheet1.xml")!.async("string")).matchAll(/<f>([^(]*)/g)].map((m) => m[1]);
	assert.deepEqual(formulas, ["_xlfn.CONCAT", "_xlfn.STDEV.S", "_xlfn.IFS", "IFERROR"]);
	const names = [...(await zip.file("xl/workbook.xml")!.async("string")).matchAll(/<definedName [^>]*name="([^"]*)"[^>]*>([^<(]*)/g)].map((m) => [m[1], m[2]]);
	assert.deepEqual(names, [["Joined", "_xlfn.CONCAT"]]);
});

// tests/fixtures/poi-bug66682.xlsb: test2!C8 reads another workbook, whose last value was #REF!.
test("a link to another workbook keeps its last value in a converted .xlsb workbook", async () => {
	const xlsx = xlsbToXlsx(new Uint8Array(readFileSync("tests/fixtures/poi-bug66682.xlsb")));
	const zip = await JSZip.loadAsync(xlsx);
	assert.doesNotMatch((await Promise.all(Object.keys(zip.files).filter((n) => /\.xml$/.test(n)).map((n) => zip.file(n)!.async("string")))).join(""), /SH33TJS/);
	const cell = (await readWorkbook(xlsx, parseXml)).sheets.find((s) => s.name === "test2")!.cells.get("C8")!;
	assert.deepEqual([cell.formula, cell.text], [undefined, "#REF!"]);
});

test("the sheets of workbooks an .xls links to are told from its own of the same name", () => {
	const record = (type: number, body: number[]) => [type & 255, type >> 8, body.length & 255, body.length >> 8, ...body];
	const text = (s: string, wide: boolean) => [s.length, 0, wide ? 1 : 0, ...[...s].flatMap((c) => (wide ? [c.charCodeAt(0), 0] : [c.charCodeAt(0)]))];
	const own = record(0x01ae, [2, 0, 1, 4]), end = record(0x0a, []);
	assert.equal(markLinks(Uint8Array.from([...own, ...end])), null);
	const link = (name: (s: string, wide: boolean) => number[]) => record(0x01ae, [2, 0, ...text("a.xls", false), ...name("Sheet1", false), ...name("Two", true)]);
	const blot = (s: string, wide: boolean) => text("\u0001".repeat(s.length), wide);
	assert.deepEqual([...markLinks(Uint8Array.from([...own, ...link(text), ...end]))!], [...own, ...link(blot), ...end]);
	// A long one goes on in Continue records, cut between names or inside one.
	const go = (cut: number[]) => record(0x3c, cut), head = [2, 0, ...text("a.xls", false)];
	const long = (a: string, b: string) => [...record(0x01ae, [...head, 4, 0, 0, a.charCodeAt(0), a.charCodeAt(1)]), ...go([1, b.charCodeAt(0), 0, b.charCodeAt(1), 0]), ...go(text(a, false)), ...end];
	assert.deepEqual([...markLinks(Uint8Array.from(long("Da", "ta")))!], long("\u0001\u0001", "\u0001\u0001"));
});

const u16 = (...n: number[]) => n.flatMap((x) => [x & 255, (x >> 8) & 255]);
const u32 = (...n: number[]) => n.flatMap((x) => u16(x & 0xffff, x >>> 16));
const f64 = (...n: number[]) => [...new Uint8Array(new Float64Array(n).buffer)];
const ascii = (s: string) => [...s].map((c) => c.charCodeAt(0));
const utf16 = (s: string) => u16(...ascii(s));
/** The workbook stream of an .xls file of one sheet, S, from its records: the workbook's own (after its fonts and cell styles) and the sheet's. */
function xlsStream(excel95: boolean, book: number[][], sheet: number[][]): Uint8Array {
	const rec = (type: number, ...body: number[]) => [...u16(type, body.length), ...body];
	const bof = (kind: number) => rec(0x809, ...u16(excel95 ? 0x500 : 0x600, kind, 0x0dbb, 0x07cc), ...(excel95 ? [] : u32(0, 6)));
	const name = (s: string) => (excel95 ? [s.length, ...ascii(s)] : [s.length, 0, ...ascii(s)]);
	const font = (bold: boolean, face: string) => rec(0x31, ...u16(200, 0, 0x7fff, bold ? 700 : 400, 0), 0, 0, 0, 0, ...name(face));
	const head = [bof(5), font(false, "Arial"), font(true, "Bold & Co"), rec(0xe0, ...u16(0, 0, 1), ...Array<number>(excel95 ? 10 : 14).fill(0)), ...book.map(([t, ...b]) => rec(t!, ...b))].flat();
	const start = head.length + 4 + 6 + name("S").length + 4;
	return Uint8Array.from([...head, ...rec(0x85, ...u32(start), 0, 0, ...name("S")), ...rec(0x0a), ...bof(16), ...sheet.flatMap(([t, ...b]) => rec(t!, ...b)), ...rec(0x0a), ...Array<number>(5000).fill(0)]);
}
const smallXls = (excel95: boolean, book: number[][], sheet: number[][]) => writeCompound(new Map([[excel95 ? "Book" : "Workbook", xlsStream(excel95, book, sheet)]]));
const sheetXml = async (xlsx: Uint8Array, n = 1) => (await JSZip.loadAsync(xlsx)).file(`xl/worksheets/sheet${n}.xml`)!.async("string");
const text8 = (s: string) => [...u16(s.length), 0, ...ascii(s)];
const setup = (paper: number, scale: number, first: number, wide: number, tall: number, bits: number) => [0xa1, ...u16(paper, scale, first, wide, tall, bits, 600, 600), ...f64(0.2, 0.4), ...u16(1)];

test("an .xls workbook keeps its panes, page setup, breaks, headers and tab colour, not a saved view's", async () => {
	const xlsx = xlsToXlsx(smallXls(false, [], [
		[0x81, ...u16(0x100)], [0x2a, ...u16(1)], [0x2b, ...u16(1)], [0x83, ...u16(1)], [0x84, ...u16(0)],
		[0x1b, ...u16(2), ...u16(9, 0, 255), ...u16(4, 0, 255)], [0x1a, ...u16(1), ...u16(3, 0, 65535)],
		[0x14, ...text8("&L&G<R&&G>")], [0x15, ...text8("Page &P")], [0x26, ...f64(1.5)], setup(9, 80, 5, 1, 0, 0x81),
		[0x89c, ...Array<number>(28).fill(0), ...u16(0xe, 0, 0, 5, 0), ...text8("First")],
		[0x203, ...u16(0, 0, 0), ...f64(7)],
		[0x23e, ...u16(0x8, 2, 0), ...u32(64), ...u16(0, 0), ...u32(0)], [0xa0, ...u16(3, 4)], [0x41, ...u16(1, 2, 6, 1), 0, 0],
		[0x862, ...u16(0x862), ...Array<number>(10).fill(0), ...u32(20, 10)],
		[0x1aa], [0x14, ...text8("Saved view")], setup(1, 100, 1, 1, 1, 2), [0x1ab],
	]));
	const xml = await sheetXml(xlsx);
	assert.match(xml, /<sheetPr><tabColor rgb="FFFF0000"\/>.*<pageSetUpPr fitToPage="1"\/><\/sheetPr><dimension/);
	assert.match(xml, /<sheetView [^>]*showGridLines="0" showRowColHeaders="0" showZeros="0" zoomScale="75" zoomScaleNormal="75" topLeftCell="A3"><pane xSplit="1" ySplit="2" topLeftCell="B7" activePane="bottomRight" state="frozen"\/><\/sheetView>/);
	assert.ok(xml.includes('<printOptions horizontalCentered="1" headings="1" gridLines="1"/><pageMargins left="1.5" right="0.75" top="1" bottom="1" header="0.2" footer="0.4"/><pageSetup paperSize="9" scale="80" firstPageNumber="5" fitToHeight="0" pageOrder="overThenDown" orientation="landscape" useFirstPageNumber="1"/><headerFooter differentFirst="1"><oddHeader>&amp;L&lt;R&amp;&amp;G&gt;</oddHeader><oddFooter>Page &amp;P</oddFooter><firstHeader>First</firstHeader></headerFooter><rowBreaks count="2" manualBreakCount="2"><brk id="4" max="16383" man="1"/><brk id="9" max="16383" man="1"/></rowBreaks><colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>'), xml);
	const wb = await readWorkbook(xlsx, parseXml);
	assert.equal(wb.sheets[0]!.cells.get("A1")?.value, 7);
	// Records too short for what they say are passed over.
	const cut = xlsStream(false, [], [[0x26, 1, 2], [0xa1, 1], [0x1b], [0x81, 1], [0x41, 1], [0x862, 1], [0x89c, 1], [0xd6, 1], [0xfd, 1], [0x1b8, ...u16(0, 0, 0, 0), 1], [0x14, ...u16(900), 0, 65], [0x2a, 1, 0]]);
	const looks = readXlsLooks(cut)!, [page] = readXlsPages(cut, looks);
	assert.deepEqual([page!.margins, page!.setup, page!.breaks, page!.pane, page!.options, page!.headerFooter], [null, "", "", "", ' headings="1"', '<headerFooter alignWithMargins="0"><oddHeader>A</oddHeader></headerFooter>']);
	assert.deepEqual(readXlsLinks(cut, looks.xls!.starts), [[]]);
	// Settings a printer never gave say nothing.
	assert.doesNotMatch(await sheetXml(xlsToXlsx(smallXls(false, [], [setup(9, 80, 5, 1, 1, 4)]))), /paperSize|scale|orientation/);
});

test("text formatted part by part keeps its parts, from an .xls workbook of either kind", async () => {
	// Two shared strings: a plain one, and "Naïve & new" (bold from "&") cut by a Continue record, which starts with its width again.
	const sst = [0xfc, ...u32(2, 2), ...text8("Plain"), ...u16(11), 8, ...u16(1), ...ascii("Na\u00ef")];
	const rest = [0x3c, 1, ...utf16("ve & new"), ...u16(6, 1)];
	const rich = async (xlsx: Uint8Array, ref: string) => (await readWorkbook(xlsx, parseXml)).sheets[0]!.cells.get(ref)!;
	const new97 = xlsToXlsx(smallXls(false, [sst, rest], [[0xfd, ...u16(0, 0, 0), ...u32(0)], [0xfd, ...u16(1, 0, 0), ...u32(1)]]));
	assert.deepEqual([(await rich(new97, "A1")).text, (await rich(new97, "A1")).rich], ["Plain", undefined]);
	const cell = await rich(new97, "A2");
	assert.equal(cell.text, "Naïve & new");
	assert.deepEqual(cell.rich?.map((r) => [r.text, r.bold, r.font]), [["Naïve ", undefined, undefined], ["& new", true, "Bold & Co"]]);
	// Excel 95 keeps such text in the cell, its headers without a width, and its page breaks by row alone.
	const old = xlsToXlsx(smallXls(true, [[0x42, ...u16(1251)]], [[0xd6, ...u16(0, 0, 0, 4), ...ascii("a<b "), 1, 1, 1], [0x14, 3, 0xcf, 0xf0, 0x21], [0x1b, ...u16(2, 3, 8)]]));
	assert.deepEqual((await rich(old, "A1")).rich?.map((r) => [r.text, r.bold]), [["a", undefined], ["<b ", true]]);
	assert.match(await sheetXml(old), /<oddHeader>Пр!<\/oddHeader>.*<brk id="3" [^>]*><brk id="8" /);
});

test("links on empty cells of an .xls workbook come across", async () => {
	const moniker = [0xe0, 0xc9, 0xea, 0x79, 0xf9, 0xba, 0xce, 0x11, 0x8c, 0x82, 0, 0xaa, 0, 0x4b, 0xa9, 0x0b];
	const link = (row: number, col: number, to: number[]) => [0x1b8, ...u16(row, row, col, col), ...Array<number>(16).fill(0), ...u32(2), ...to];
	const url = "https://example.com/?a=1&b=2\0", place = "S!A1\0";
	const xlsx = xlsToXlsx(smallXls(false, [], [
		[0x203, ...u16(0, 0, 0), ...f64(1)],
		link(2, 1, [...u32(3), ...moniker, ...u32(url.length * 2), ...utf16(url)]),
		[0x800, ...u16(0x800, 2, 2, 1, 1), ...utf16("Tip\0")],
		link(3, 1, [...u32(8), ...u32(place.length), ...utf16(place)]),
	]));
	const links = [...(await sheetXml(xlsx)).matchAll(/<hyperlink ref="(\w+)"(?: r:id="\w+")?(?: location="([^"]*)")?(?: tooltip="([^"]*)")?/g)].map((m) => m.slice(1));
	assert.deepEqual(links, [["B3", undefined, "Tip"], ["B4", "S!A1", undefined]]);
	assert.match(await (await JSZip.loadAsync(xlsx)).file("xl/worksheets/_rels/sheet1.xml.rels")!.async("string"), /Target="https:\/\/example\.com\/\?a=1&amp;b=2"/);
});

test("an .xlsb workbook keeps its page setup, panes and text formatted part by part", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/poi-bug66682.xlsb"));
	const rec = (type: number, ...body: number[]) => [...(type > 127 ? [(type & 127) | 128, type >> 7] : [type]), body.length, ...body];
	const wide = (s: string) => [...u32(s.length), ...utf16(s)];
	const bin = [...await zip.file("xl/worksheets/sheet1.bin")!.async("uint8array")];
	// A cell in the last row's column T, then the settings before the sheet's end; those of a saved view aren't the sheet's.
	const end = Buffer.from(bin).lastIndexOf(Buffer.from(rec(146)));
	bin.splice(end, 0, ...rec(62, ...u32(19, 0), 1, ...wide("one two"), ...u32(1), ...u16(4, 0)));
	const page = (header: string) => [rec(477, 5, 0), rec(476, ...f64(1, 2, 3, 4, 0.5, 0.6)), rec(478, ...u32(9, 90, 600, 600, 1, 1, 2, 0), ...u16(2), ...u32(0)), rec(479, ...u16(12), ...wide(header), ...Array<number>(20).fill(255))].flat();
	const at = bin.length - 3;
	assert.deepEqual(bin.slice(at), rec(130));
	bin.splice(at, 0, ...rec(423), ...page("Saved"), ...rec(424), ...page("A & B"), ...rec(392, ...u32(1, 1)), ...rec(396, ...u32(7, 0, 16383, 1, 0)), ...rec(393),
		...rec(137, ...u16(0x398), ...u32(0, 0, 0, 64), ...u16(150, 0, 0, 0), ...u32(0)), ...rec(151, ...f64(0, 1), ...u32(1, 0, 2), 1));
	zip.file("xl/worksheets/sheet1.bin", Uint8Array.from(bin));
	const xlsx = xlsbToXlsx(await zip.generateAsync({ type: "uint8array" }));
	const xml = await sheetXml(xlsx);
	assert.ok(xml.includes('<printOptions horizontalCentered="1" headings="1"/><pageMargins left="1" right="2" top="3" bottom="4" header="0.5" footer="0.6"/><pageSetup paperSize="9" scale="90" fitToWidth="2" fitToHeight="0" orientation="landscape"/><headerFooter><oddHeader>A &amp; B</oddHeader></headerFooter><rowBreaks count="1" manualBreakCount="1"><brk id="7" max="16383" man="1"/></rowBreaks>'), xml);
	assert.match(xml, /showGridLines="0" zoomScale="150" zoomScaleNormal="150"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"\/>/);
	const cell = (await readWorkbook(xlsx, parseXml)).sheets[0]!.cells.get("T10")!;
	assert.equal(cell.text, "one two");
	assert.deepEqual(cell.rich?.map((r) => [r.text, !!r.font]), [["one ", false], ["two", true]]);
});

test("a first page numbered below 0, which .xlsx can't say, is left out", async () => {
	const xml = async (first: number) => /<pageSetup[^>]*>/.exec(await sheetXml(xlsToXlsx(smallXls(false, [], [setup(9, 80, first & 0xffff, 1, 1, 0x82)]))))![0];
	assert.equal(await xml(-3), '<pageSetup paperSize="9" scale="80" orientation="portrait"/>');
	assert.equal(await xml(0), '<pageSetup paperSize="9" scale="80" firstPageNumber="0" orientation="portrait" useFirstPageNumber="1"/>');
});

test("an Excel 95 workbook's headers are read in its own code page", async () => {
	const header = async (page: number, ...bytes: number[]) => /<oddHeader>(.*)<\/oddHeader>/.exec(await sheetXml(xlsToXlsx(smallXls(true, [[0x42, ...u16(page)]], [[0x14, bytes.length, ...bytes]]))))?.[1];
	assert.equal(await header(932, 0x94, 0x84, 0x8f, 0xe3), "売上");
	assert.equal(await header(936, 0xcf, 0xfa, 0xca, 0xdb), "销售");
	assert.equal(await header(949, 0xb8, 0xc5, 0xc3, 0xe2), "매출");
	assert.equal(await header(950, 0xbe, 0x50, 0xb0, 0xe2), "銷售");
	assert.equal(await header(10000, 0x8e), "é");
	// One no decoder has (437, DOS): plain letters are the same in all of them, others left out.
	assert.equal(await header(437, 0x41, 0x42), "AB");
	assert.equal(await header(437, 0x41, 0x82), undefined);
});

// What SheetJS writes that makes Excel say "We found a problem with some content" and repair the workbook.
test("an .xls workbook's oddities are written the way Excel accepts them", async () => {
	const book = utils.book_new();
	const s = utils.aoa_to_sheet([[1, 2], [3, 4]]);
	s["!cols"] = [{ width: 400 }];
	s["!rows"] = [{ hpt: 900 }];
	utils.book_append_sheet(book, s, "Main");
	utils.book_append_sheet(book, utils.aoa_to_sheet([[1]]), "S2");
	utils.book_append_sheet(book, utils.aoa_to_sheet([[1]]), "2024");
	book.Props = { Title: " Budget ", Author: " " };
	const zip = await JSZip.loadAsync(xlsToXlsx(new Uint8Array(write(book, { type: "array", bookType: "biff8" }) as ArrayBuffer)));
	const text = (path: string) => zip.file(path)!.async("string");
	const sheet = await text("xl/worksheets/sheet1.xml");
	for (const m of sheet.matchAll(/\bwidth="([\d.]+)"/g)) assert.ok(Number(m[1]) <= 255);
	for (const m of sheet.matchAll(/\bht="([\d.]+)"/g)) assert.ok(Number(m[1]) <= 409.5);
	assert.doesNotMatch(await text("docProps/core.xml"), /xml:space/);
});

test("references to deleted sheets, and names other programs spell their own way, are ones Excel accepts", () => {
	const names = [
		{ Name: "April", Ref: "#REF!$G$44" }, { Name: "Titles 3", Ref: "(#REF!$A$1:$F$9,#REF!$1:$1)" }, { Name: "Note", Ref: '"#REF!A1"' },
		{ Name: "_xlnm.Print_Area", Ref: "Data!$A$1:$B$2" }, { Name: "_xlnm.Print_Titles", Ref: "$A$1:$A$1" }, { Name: "Loose", Ref: "$A$1:$A$2" }, { Name: "TAX2010", Ref: "Data!$A$1" },
	];
	const book = { SheetNames: ["Data"], Sheets: { Data: { A1: { t: "n", v: 1, f: "Titles 3+#REF!E2+TAX2010+XTAX2010" } } }, Workbook: { Names: names } };
	fixNames(book as unknown as Parameters<typeof fixNames>[0]);
	assert.deepEqual(book.Workbook.Names.map((n) => [n.Name, n.Ref, (n as { Sheet?: number }).Sheet]), [
		["April", "#REF!", undefined], ["Titles_3", "(#REF!,#REF!)", undefined], ["Note", '"#REF!A1"', undefined],
		["_xlnm.Print_Area", "Data!$A$1:$B$2", 0], ["Loose", "'Data'!$A$1:$A$2", undefined], ["_TAX2010", "Data!$A$1", undefined],
	]);
	assert.equal(book.Sheets.Data.A1.f, "Titles_3+#REF!E2+_TAX2010+XTAX2010");
	assert.equal(spellRefs(`#REF!E2+SUM(#REF!$A:$B)+S2!A1+2024!A1+TRUE!A1+Data!A1+S2:S3!A1+'S2'!A1&"S2!A1"`), `#REF!+SUM(#REF!)+'S2'!A1+'2024'!A1+'TRUE'!A1+Data!A1+'S2:S3'!A1+'S2'!A1&"S2!A1"`);
});

// scripts/gl-imports.mjs mends the SheetJS loops that never ended on these.
test("a damaged .xlsb workbook whose text claims to be endless opens or is refused, without freezing", () => {
	const zip = CFB.read(new Uint8Array(readFileSync("tests/fixtures/calamine-formula-values.xlsb")), { type: "array" });
	const part = CFB.find(zip, "/xl/workbook.bin")!, bytes = Uint8Array.from(part.content);
	// Each sheet's name follows its relationship's id ("rId1"): its length in four bytes, then its text.
	const at = bytes.findIndex((_, i) => String.fromCharCode(...[0, 2, 4].map((k) => bytes[i + k]!)) === "rId") + 8;
	assert.ok(at > 8 && bytes[at]! < 32 && bytes[at + 1] === 0);
	bytes.set([0xff, 0xff, 0xff, 0x7f], at);
	part.content = bytes;
	const damaged = Uint8Array.from(CFB.write(zip, { fileType: "zip", type: "array" }));
	const start = Date.now();
	try {
		xlsbToXlsx(damaged);
	} catch (e) {
		assert.ok(e instanceof XlsError);
	}
	assert.ok(Date.now() - start < 5000);
});

test("a damaged byte gives a message or the workbook, and never runs out of memory", async () => {
	for (const [name, at, to] of [["budget.xls", 6684, 0], ["styled.xls", 4151, 127]] as const) {
		const b = new Uint8Array(readFileSync(`tests/fixtures/${name}`));
		b[at] = to;
		assert.ok(xlsToXlsx(b).length, name);
	}
	// A text with nothing in it, not even its length.
	assert.throws(() => xlsToXlsx(new Uint8Array([9, 4, 6, 0, 0, 0, 16, 0, 0, 0, 7, 0, 0, 0, 10, 0, 0, 0])), XlsError);
	// Folders, or sectors, that go round in a circle.
	for (const [name, at, to] of [["styled.xls", 5064, 2], ["budget.xls", 76, 14]] as const) {
		const b = new Uint8Array(readFileSync(`tests/fixtures/${name}`));
		new DataView(b.buffer).setUint32(at, to, true);
		assert.throws(() => xlsToXlsx(b), XlsError, name);
	}
	for (const [name, part, at, to] of [["poi-bug66682.xlsb", "xl/metadata.bin", 37, 51], ["calamine-merge-cells.xlsb", "xl/worksheets/sheet1.bin", 467, 207]] as const) {
		const zip = await JSZip.loadAsync(readFileSync(`tests/fixtures/${name}`)), d = await zip.file(part)!.async("uint8array");
		d[at] = to;
		zip.file(part, d);
		const b = await zip.generateAsync({ type: "uint8array" });
		try {
			assert.ok(xlsbToXlsx(b).length, name);
		} catch (e) {
			assert.ok(e instanceof XlsError, `${name}: ${String(e)}`);
		}
	}
});

test("a rule's number format with $ and quotes comes through whole", () => {
	const dxf = '<dxf><numFmt numFmtId="NEXT" formatCode="&quot;$&quot;#,##0"/></dxf>';
	for (const styles of ['<styleSheet><dxfs count="0"/></styleSheet>', "<styleSheet></styleSheet>"]) assert.ok(addRules({ dxfs: [dxf], sheets: [] } as unknown as XlsRules, styles, [])?.styles.includes('formatCode="&quot;$&quot;#,##0"'), styles);
});
