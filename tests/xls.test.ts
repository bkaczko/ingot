import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "jszip";
import { XlsError, xlsToXlsx, xlsbToXlsx } from "../src/xls";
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
