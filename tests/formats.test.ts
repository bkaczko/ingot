import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { xlsToXlsx, xlsbToXlsx } from "../src/xls";
import { xlsbLooks } from "../src/xlsb-styles";
import JSZip from "jszip";
import { smallBook } from "./small-book";
import { applyFormat } from "../src/styles";
import { applyEdits } from "../src/xlsx-write";
import { fodsToOds, odsToXlsx } from "../src/ods";
import { decodeCsv, encodeCsv } from "../src/csv";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

test(".xlsb workbooks are read: values, formulas and merges", async () => {
	const wb = await readWorkbook(xlsbToXlsx(readFileSync("tests/fixtures/calamine-formula-values.xlsb")), parseXml);
	const s = wb.sheets[0]!;
	assert.deepEqual([s.cells.get("A1")?.value, s.cells.get("A1")?.formula], [3, "1+2"]);
	assert.equal(s.cells.get("A2")?.text, "Ab");
	const merged = await readWorkbook(xlsbToXlsx(readFileSync("tests/fixtures/calamine-merge-cells.xlsb")), parseXml);
	assert.ok(merged.sheets[0]!.merges?.length, "its merged cells");
	assert.throws(() => xlsbToXlsx(readFileSync("tests/fixtures/encrypted-budget.xlsx")), /password-protected/);
});

test(".xlsb cells keep their fonts, fills, borders and alignment", async () => {
	const zip = await JSZip.loadAsync(xlsbToXlsx(readFileSync("tests/fixtures/poi-bug66682.xlsb")));
	const styles = await zip.file("xl/styles.xml")!.async("string");
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(styles, /<font><sz val="8"\/><color rgb="FF7030A0"\/><name val="Arial"\/><\/font>/);
	const s = Number(/<c r="A2" s="(\d+)"/.exec(sheet)?.[1]);
	const xf = [...styles.slice(styles.indexOf("<cellXfs")).matchAll(/<xf [^>]*>/g)][s]![0];
	const fonts = [...styles.matchAll(/<font>[\s\S]*?<\/font>/g)].map((m) => m[0]);
	assert.match(fonts[Number(/fontId="(\d+)"/.exec(xf)![1])]!, /Arial/, "A2 uses it");

	// Records built as MS-XLSB lays them out: a bold red font, a solid yellow fill, a thin top and thick bottom border,
	// and a cell format using them, centred and wrapped, on B3.
	const rec = (type: number, bytes: number[]) => [...type < 128 ? [type] : [(type & 0x7f) | 0x80, type >> 7], bytes.length, ...bytes];
	const u16 = (n: number) => [n & 255, n >> 8], u32 = (n: number) => [n & 255, (n >> 8) & 255, (n >> 16) & 255, n >>> 24];
	const wide = (t: string) => [...u32(t.length), ...[...t].flatMap((c) => u16(c.charCodeAt(0)))];
	const rgb = (r: number, g: number, b: number) => [2 << 1 | 1, 0, 0, 0, r, g, b, 255];
	const none = [0, 0, 0, 0, 0, 0, 0, 0];
	const side = (style: number, color: number[]) => [style, 0, ...color];
	const bin = new Uint8Array([
		...rec(43, [...u16(220), 0, 0, ...u16(700), 0, 0, 0, 2, 0, 0, ...rgb(255, 0, 0), 2, ...wide("Arial")]),
		...rec(45, [...u32(1), ...rgb(255, 255, 0), ...none, ...new Array(48).fill(0)]),
		...rec(46, [0, ...side(1, rgb(0, 0, 255)), ...side(5, none), ...side(0, none), ...side(0, none), ...side(0, none)]),
		...rec(617, [...u32(1)]),
		...rec(47, [...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u16(0), 0, 0, ...u16(0), ...u16(0)]),
		...rec(47, [...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u16(0), 45, 0, ...u16(2 | 1 << 3 | 0x40), ...u16(0)]),
		...rec(618, []),
	]);
	const cells = new Uint8Array([...rec(0, [...u32(2), ...new Array(13).fill(0)]), ...rec(1, [...u32(1), 1, 0, 0, 0])]);
	const looks = xlsbLooks(bin, [cells])!;
	assert.equal(looks.sheets[0]!.get("3,2"), 1, "B3's format");
	const l = looks.looks[1]!;
	assert.equal(l.font, '<font><b/><sz val="11"/><color rgb="FFFF0000"/><name val="Arial"/></font>');
	assert.equal(l.fill, '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/></patternFill></fill>');
	assert.equal(l.border, '<border><left/><right/><top style="thin"><color rgb="FF0000FF"/></top><bottom style="thick"><color auto="1"/></bottom><diagonal/></border>');
	assert.equal(l.alignment, '<alignment horizontal="center" vertical="center" wrapText="1" textRotation="45"/>');
});

test(".xls conditional formats and dropdown lists are read, as LibreOffice reads them", async () => {
	const cf = (await readWorkbook(xlsToXlsx(readFileSync("tests/fixtures/poi-conditional-formatting.xls")), parseXml)).sheets[0]!;
	assert.deepEqual(cf.conditions?.[0]?.ranges, [{ r1: 1, c1: 1, r2: 8, c2: 1 }]);
	assert.deepEqual(cf.conditions?.[0]?.rules.map((r) => [r.type, r.operator, r.formulas]), [["cellIs", "greaterThan", ["3"]], ["cellIs", "lessThan", ["-3"]]]);
	const styles = await (await JSZip.loadAsync(xlsToXlsx(readFileSync("tests/fixtures/poi-conditional-formatting.xls")))).file("xl/styles.xml")!.async("string");
	assert.match(styles, /<dxf><font><b\/><i val="0"\/><color rgb="FF008000"\/><\/font><\/dxf>/, "bold green");
	assert.match(styles, /<fill><patternFill><bgColor rgb="FFCCCCFF"\/><\/patternFill><\/fill>/, "a solid fill");

	const dv = (await readWorkbook(xlsToXlsx(readFileSync("tests/fixtures/poi-dropdown-list.xls")), parseXml)).sheets[0]!;
	const list = dv.validations?.find((v) => v.type === "list");
	assert.equal(list?.formula1, '"Karen,Donna,Vito,Other"');
	assert.deepEqual(list?.ranges[0], { r1: 2, c1: 4, r2: 50, c2: 4 });
});

test("flat OpenDocument spreadsheets (.fods) are read as an .ods file is", async () => {
	const wb = await readWorkbook(await odsToXlsx(await fodsToOds(readFileSync("tests/fixtures/libreoffice-draw-image-link.fods")), parseXml), parseXml);
	assert.equal(wb.sheets[0]!.cells.get("A1")?.text, "test");
	await assert.rejects(fodsToOds(new TextEncoder().encode("<html/>")), /flat OpenDocument/);
});

test("a Windows-1252 CSV file is read as it is, and text it can't hold fails to encode (saved as UTF-8 instead)", () => {
	const bytes = new Uint8Array([0x63, 0x61, 0x66, 0xe9, 0x2c, 0x80]);
	const { text, encoding } = decodeCsv(bytes);
	assert.deepEqual([text, encoding], ["café,€", "windows-1252"]);
	assert.deepEqual([...encodeCsv(text, encoding)], [...bytes]);
	assert.throws(() => encodeCsv("café →", "windows-1252"), /Windows-1252/);
	assert.deepEqual([...encodeCsv("﻿→", "utf-8")], [0xef, 0xbb, 0xbf, 0xe2, 0x86, 0x92]);
});

test("Unprotect sheet: passwords are checked as Excel and LibreOffice keep them, and the protection is taken away", async () => {
	const { XMLSerializer } = await import("@xmldom/xmldom");
	const { findSheet } = await import("../src/xlsx");
	const { unprotectSheet } = await import("../src/styles");
	const { saveOds } = await import("../src/ods-write");
	const { sheetPasswordMatches, sheetPassword, legacyHashes } = await import("../src/protection");
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	assert.equal(legacyHashes("password")[0], "83AF");
	const xlsx = readFileSync("tests/fixtures/libreoffice-protected.xlsx");
	const ods = readFileSync("tests/fixtures/libreoffice-protected.ods");
	for (const wb of [await readWorkbook(xlsx, parseXml), await readWorkbook(await odsToXlsx(ods, parseXml), parseXml)]) {
		const p = findSheet(wb, "S")!.protection!.password;
		assert.deepEqual([sheetPasswordMatches(p, "Sécret1"), sheetPasswordMatches(p, "sécret1")], [true, false]);
		assert.equal(sheetPasswordMatches(findSheet(wb, "Ascii")!.protection!.password, "secret"), true);
		assert.equal(findSheet(wb, "Open")!.protection!.password.kind, "none");
	}
	// Excel 2010 and later: SHA-512 with a salt, spun 100,000 times.
	const excel = sheetPassword('<sheetProtection algorithmName="SHA-512" hashValue="7GXbaWxQMB9CNWrD2Xx3AcrsT8Y/zOrbQEzADTAqhB/G+8sROdOqzeBqo3Gh4WFV5mjlEW4hjUKmWnJ2kEgHvA==" saltValue="8hYVvsJ3KbyaYQ1M+uw/9Q==" spinCount="100000" sheet="1"/>');
	assert.equal(excel.kind, "hashed");
	const after = await readWorkbook(await unprotectSheet(xlsx, "S", parseXml, serialize), parseXml);
	assert.deepEqual([!!findSheet(after, "S")!.protection, !!findSheet(after, "Open")!.protection], [false, true]);
	const odsAfter = await saveOds(ods, await unprotectSheet(await odsToXlsx(ods, parseXml), "S", parseXml, serialize), parseXml, serialize);
	const back = await readWorkbook(await odsToXlsx(odsAfter, parseXml), parseXml);
	assert.deepEqual([!!findSheet(back, "S")!.protection, !!findSheet(back, "Open")!.protection], [false, true]);
});

test(".ods pictures and charts are drawn as Excel's would be, in place, with their data from the cells", async () => {
	const { readPictures } = await import("../src/pictures");
	const { convertXlsx } = await import("../src/chart-convert/index");
	for (const name of ["libreoffice-pictures-charts.ods", "libreoffice-pictures-charts.fods"]) {
		const bytes = readFileSync(`tests/fixtures/${name}`);
		const x = await odsToXlsx(name.endsWith(".fods") ? await fodsToOds(bytes) : bytes, parseXml);
		const pics = await readPictures(x, parseXml);
		assert.deepEqual(pics.map((p) => [p.from.col, p.from.row, p.width, p.height, p.mime]).sort(), [[1, 7, 30, 30, "image/png"], [5, 2, 76, 38, "image/png"]].sort());
		const charts = (await convertXlsx(x, { preferCells: true })).charts;
		assert.equal(charts.length, 3, name);
		const bars = charts.find((c) => c.title === "Sales and costs")!;
		assert.equal(bars.anchor, "E1");
		const series = (bars.option as { series: { type: string; name: string; data: number[] }[] }).series;
		assert.deepEqual(series.map((s) => [s.type, s.name, s.data]), [["bar", "Sales", [10, 14, 9, 17]], ["bar", "Costs", [4, 6, 5, 8]]]);
		assert.deepEqual(charts.map((c) => (c.option as { series: { type: string }[] }).series[0]!.type).sort(), ["bar", "line", "pie"]);
	}
});

test("a .fods file saves as a flat file: edits, inserted rows (moving its charts' ranges) and frozen panes", async () => {
	const { XMLSerializer } = await import("@xmldom/xmldom");
	const { odsToFods, isFods } = await import("../src/ods");
	const { saveOds } = await import("../src/ods-write");
	const { applyEdits } = await import("../src/xlsx-write");
	const { shiftStructure, setFrozen } = await import("../src/structure");
	const { findSheet } = await import("../src/xlsx");
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const fods = readFileSync("tests/fixtures/libreoffice-pictures-charts.fods");
	const ods = await fodsToOds(fods);
	const x = await odsToXlsx(ods, parseXml);
	const shift = { sheet: "Data", axis: "row" as const, at: 3, count: 1 };
	let edited = await shiftStructure(x, shift, parseXml, serialize);
	edited = await setFrozen(edited, "Data", 1, 0, parseXml, serialize);
	edited = await applyEdits(edited, [{ sheet: "Data", ref: "B2", value: 100 }], parseXml, serialize);
	const saved = await odsToFods(await saveOds(ods, edited, parseXml, serialize, shift), parseXml, serialize);
	assert.equal(isFods(saved), true);
	assert.equal(isFods(ods), false);
	const text = new TextDecoder().decode(saved);
	assert.equal((text.match(/<draw:frame\b/g) ?? []).length, 5);
	assert.match(text, /chart:values-cell-range-address="Data\.B2:Data\.B6"/);
	const s = findSheet(await readWorkbook(await odsToXlsx(await fodsToOds(saved), parseXml), parseXml), "Data")!;
	assert.deepEqual([s.cells.get("B2")?.value, s.cells.get("A4")?.text, s.cells.get("A3")?.text, s.frozen], [100, "Feb", undefined, { rows: 1, cols: 0 }]);
	// The file's other settings stay.
	assert.match(new TextDecoder().decode(fods), /config:name="ooo:configuration-settings"/);
	assert.match(text, /config:name="ooo:configuration-settings"/);
	assert.equal((text.match(/<office:settings>/g) ?? []).length, 1);
});

test("a password-protected .xlsb is encrypted as an .xlsx is, and opens once unlocked", async () => {
	const { decryptWorkbook, encryptWorkbook, newKey } = await import("../src/crypt/office");
	const { isCompoundFile } = await import("../src/crypt/cfb");
	const plain = new Uint8Array(readFileSync("tests/fixtures/calamine-formula-values.xlsb"));
	const locked = await encryptWorkbook(plain, newKey("secret", new Map(), "SHA-512", 1000));
	assert.ok(isCompoundFile(locked));
	assert.throws(() => xlsbToXlsx(locked), /password-protected/);
	const wb = await readWorkbook(xlsbToXlsx((await decryptWorkbook(locked, "secret")).xlsx), parseXml);
	assert.deepEqual([wb.sheets[0]!.cells.get("A1")?.value, wb.sheets[0]!.cells.get("A1")?.formula], [3, "1+2"]);
});

test("a built-in number format the file redefines isn't used, and LibreOffice's row formats are seen", async () => {
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="10" formatCode="&quot;$&quot;0"/></numFmts><fonts count="1"><font><sz val="11"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;
	const book = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>0.5</v></c></row><row r="2" s="1" customFormat="true"><c r="A2" s="1"><v>1</v></c></row></sheetData>' }, { wbRels: [["rIdS", "styles", "styles.xml"]], parts: { "xl/styles.xml": styles }, types: '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' });
	const wb = await readWorkbook(await applyEdits(await applyFormat(book, "S", { r1: 1, c1: 1, r2: 1, c2: 1 }, { numFmt: "0.00%" }, parseXml, serialize), [{ sheet: "S", ref: "C2", value: 0.25 }], parseXml, serialize), parseXml);
	assert.equal(wb.sheets[0]!.cells.get("A1")?.text, "50.00%");
	assert.equal(wb.sheets[0]!.cells.get("C2")?.text, "25%");
});

test("No border clears the edges shared with the cells beside, and only those", async () => {
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const cell = (r: number, c: number) => ({ r1: r, c1: c, r2: r, c2: c });
	let book = await smallBook({ S: `<sheetData>${[1, 2, 3].map((r) => `<row r="${r}">${["A", "B", "C"].map((c) => `<c r="${c}${r}"><v>1</v></c>`).join("")}</row>`).join("")}</sheetData>` });
	for (const [r, c] of [[2, 1], [1, 2], [2, 3], [3, 2], [1, 1]] as const) book = await applyFormat(book, "S", cell(r, c), { borders: "outside" }, parseXml, serialize);
	const wb = await readWorkbook(await applyFormat(book, "S", cell(2, 2), { borders: "none" }, parseXml, serialize), parseXml);
	const sides = (ref: string) => Object.entries(wb.styles![wb.sheets[0]!.cells.get(ref)!.style ?? 0]!.border ?? {}).filter(([, v]) => v).map(([k]) => k).sort().join(" ");
	assert.deepEqual(["A2", "B1", "C2", "B3", "A1", "B2"].map(sides), ["bottom left top", "left right top", "bottom right top", "bottom left right", "bottom left right top", ""]);
});

test("No border clears a shared edge that comes from a whole column's or row's format", async () => {
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const run = async (base: Uint8Array, rect: Parameters<typeof applyFormat>[2], borders: "all" | "none") => applyFormat(base, "S", rect, { borders }, parseXml, serialize);
	const MAXR = 1048576, MAXC = 16384;
	const blank = await smallBook({ S: "<sheetData/>" });
	const sheetXml = async (b: Uint8Array) => (await (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string"));
	const sides = async (b: Uint8Array, s: number) => { const wb = await readWorkbook(b, parseXml); return Object.entries(wb.styles![s]!.border ?? {}).filter(([, v]) => v).map(([k]) => k).sort().join(" "); };
	const colA = await run(blank, { r1: 1, c1: 1, r2: MAXR, c2: 1 }, "all");
	const one = await run(colA, { r1: 5, c1: 2, r2: 5, c2: 2 }, "none");
	assert.equal(await sides(one, Number(/r="A5"[^>]*s="(\d+)"/.exec(await sheetXml(one))![1])), "bottom left top");
	const colB = await run(colA, { r1: 1, c1: 2, r2: MAXR, c2: 2 }, "none");
	assert.equal(await sides(colB, Number(/<col [^>]*min="1"[^>]*style="(\d+)"/.exec(await sheetXml(colB))![1])), "bottom left top");
	const row3 = await run(await run(blank, { r1: 3, c1: 1, r2: 3, c2: MAXC }, "all"), { r1: 4, c1: 1, r2: 4, c2: MAXC }, "none");
	assert.equal(await sides(row3, Number(/<row [^>]*r="3"[^>]*\bs="(\d+)"/.exec(await sheetXml(row3))![1])), "left right top");
});

test("a new border takes the place of a different line on the edge a cell shares, and leaves the others", async () => {
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const at = (c: number) => ({ r1: 1, c1: c, r2: 1, c2: c });
	const book = await smallBook({ S: '<sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c></row></sheetData>' });
	const thick = await applyFormat(book, "S", at(1), { borders: "thick-outside" }, parseXml, serialize);
	const sides = async (b: Uint8Array) => { const wb = await readWorkbook(b, parseXml); return Object.entries(wb.styles![wb.sheets[0]!.cells.get("A1")!.style ?? 0]!.border ?? {}).filter(([, v]) => v).map(([k]) => k).sort().join(" "); };
	assert.equal(await sides(await applyFormat(thick, "S", at(2), { borders: "all" }, parseXml, serialize)), "bottom left top");
	assert.equal(await sides(await applyFormat(thick, "S", at(2), { borders: "bottom" }, parseXml, serialize)), "bottom left right top");
	assert.equal(await sides(await applyFormat(thick, "S", at(2), { borders: "thick-outside" }, parseXml, serialize)), "bottom left right top");
});

test("No border finds a neighbour's line named start or end, and cells that don't say their place", async () => {
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const at = (r: number, c: number) => ({ r1: r, c1: c, r2: r, c2: c });
	const book = await smallBook({ S: `<sheetData>${[1, 2, 3].map((r) => `<row r="${r}">${["A", "B", "C"].map((c) => `<c r="${c}${r}"><v>1</v></c>`).join("")}</row>`).join("")}</sheetData>` });
	const zip = await JSZip.loadAsync(await applyFormat(book, "S", { r1: 1, c1: 1, r2: 3, c2: 3 }, { borders: "all" }, parseXml, serialize));
	const swap = async (name: string, f: (s: string) => string) => { zip.file(name, f(await zip.file(name)!.async("string"))); };
	await swap("xl/styles.xml", (s) => s.replace(/<(\/?)left\b/g, "<$1start").replace(/<(\/?)right\b/g, "<$1end"));
	await swap("xl/worksheets/sheet1.xml", (s) => s.replace(/<c r="[A-Z]\d+"/g, "<c"));
	const wb = await readWorkbook(await applyFormat(await zip.generateAsync({ type: "uint8array" }), "S", at(2, 2), { borders: "none" }, parseXml, serialize), parseXml);
	const sides = (ref: string) => Object.entries(wb.styles![wb.sheets[0]!.cells.get(ref)!.style ?? 0]!.border ?? {}).filter(([, v]) => v).map(([k]) => k).sort().join(" ");
	assert.deepEqual(["A2", "B1", "C2", "B3", "B2"].map(sides), ["bottom left top", "left right top", "bottom right top", "bottom left right", ""]);
});
