import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { adjustDecimals, applyCellFormats, applyFormat, clearPartFonts, ptToPx, pxToPt, readStyleSheet, setColumnWidths, setRowHeights } from "../src/styles";
import { csvToXlsx } from "../src/csv";
import { applyEdits } from "../src/xlsx-write";
import { formatCodeError } from "../src/format";
import { strictly } from "./slicer-book";
import { smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => readFileSync(`tests/fixtures/${name}`);

async function parts(data: Uint8Array | Buffer): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(data);
	const out = new Map<string, string>();
	for (const [name, f] of Object.entries(zip.files)) if (!f.dir) out.set(name, await f.async("string"));
	return out;
}

const styleOf = async (data: Uint8Array, sheet: string, ref: string) => {
	const wb = await readWorkbook(data, parseXml);
	const s = findSheet(wb, sheet)!;
	const i = s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0;
	return { style: wb.styles![i]!, cell: s.cells.get(ref), sheet: s };
};

test("bold, italic and colours apply to a range and keep each cell's number format", async () => {
	const before = fixture("ironcalc-budget.xlsx");
	let data = await applyFormat(before, "Budget", { r1: 2, c1: 1, r2: 3, c2: 2 }, { bold: true, color: "#c00000" }, parseXml, serialize);
	data = await applyFormat(data, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { italic: true, fill: "#fff2cc", align: "center" }, parseXml, serialize);
	const b2 = await styleOf(data, "Budget", "B2");
	assert.equal(b2.style.bold, true);
	assert.equal(b2.style.italic, true);
	assert.equal(b2.style.color, "#c00000");
	assert.equal(b2.style.fill, "#fff2cc");
	assert.equal(b2.style.align, "center");
	assert.equal(b2.cell?.text, "$1,500.00", "the number format stays");
	const a3 = await styleOf(data, "Budget", "A3");
	assert.equal(a3.style.bold, true);
	assert.equal(a3.style.italic, undefined);
	assert.equal((await styleOf(data, "Budget", "A4")).style.bold, undefined, "cells outside the range are untouched");

	// Only the worksheet and the style list change.
	const p0 = await parts(before), p1 = await parts(data);
	assert.deepEqual([...p0.keys()].filter((k) => p0.get(k) !== p1.get(k)).sort(), ["xl/styles.xml", "xl/worksheets/sheet1.xml"]);

	// Turning bold off again, and clearing.
	data = await applyFormat(data, "Budget", { r1: 2, c1: 1, r2: 3, c2: 2 }, { bold: false }, parseXml, serialize);
	assert.equal((await styleOf(data, "Budget", "B2")).style.bold, undefined);
	assert.equal((await styleOf(data, "Budget", "B2")).style.italic, true);
	data = await applyFormat(data, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { clear: true }, parseXml, serialize);
	const cleared = await styleOf(data, "Budget", "B2");
	assert.equal(cleared.cell?.style, undefined);
	assert.equal(cleared.cell?.text, "1500");
});

test("reuses fonts and formats already in the list instead of adding copies", async () => {
	const once = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 2, c1: 1, r2: 2, c2: 1 }, { bold: true }, parseXml, serialize);
	const twice = await applyFormat(once, "Budget", { r1: 5, c1: 1, r2: 5, c2: 1 }, { bold: true }, parseXml, serialize);
	const count = async (d: Uint8Array) => {
		const xml = (await parts(d)).get("xl/styles.xml")!;
		return [(xml.match(/<font>|<font /g) ?? []).length, (xml.match(/<xf /g) ?? []).length];
	};
	assert.deepEqual(await count(twice), await count(once));
});

test("number formats: built in, custom, and more or fewer decimals", async () => {
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { numFmt: "0.00%" }, parseXml, serialize);
	assert.equal((await styleOf(data, "Budget", "B2")).cell?.text, "150000.00%");
	data = await applyFormat(data, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { numFmt: "#,##0.000" }, parseXml, serialize);
	assert.equal((await styleOf(data, "Budget", "B2")).cell?.text, "1,500.000");
	assert.match((await parts(data)).get("xl/styles.xml")!, /numFmtId="(1[6-9]\d|[2-9]\d\d)" formatCode="#,##0.000"/);

	assert.equal(adjustDecimals("General", 1), "0.0");
	assert.equal(adjustDecimals("General", -1), "0");
	assert.equal(adjustDecimals("#,##0", 1), "#,##0.0");
	assert.equal(adjustDecimals("#,##0.00", -1), "#,##0.0");
	assert.equal(adjustDecimals("0.0", -1), "0");
	assert.equal(adjustDecimals("0%", 1), "0.0%");
	assert.equal(adjustDecimals("\"$\"#,##0.00;(\"$\"#,##0.00)", 1), "\"$\"#,##0.000;(\"$\"#,##0.000)");
	assert.equal(adjustDecimals("[$€-407]#,##0.00", -1), "[$€-407]#,##0.0");
	assert.equal(adjustDecimals("yyyy-mm-dd", 1), "yyyy-mm-dd");
});

test("filling empty cells creates them, and the reader keeps their fill", async () => {
	const data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 20, c1: 4, r2: 21, c2: 5 }, { fill: "#ddebf7" }, parseXml, serialize);
	const r = await styleOf(data, "Budget", "E21");
	assert.equal(r.style.fill, "#ddebf7");
	assert.equal(r.cell, undefined, "still empty");
	assert.equal(r.sheet.rows < 20, true, "an empty filled cell doesn't grow the sheet");
	const slow = findSheet(await readWorkbook(data, parseXml, { fast: false }), "Budget")!;
	assert.deepEqual([...slow.blank!], [...r.sheet.blank!], "both readers agree");
});

test("formats a workbook that has no style list", async () => {
	const zip = await JSZip.loadAsync(await csvToXlsx([["a", "1"]], "S"));
	zip.remove("xl/styles.xml");
	const rels = (await zip.file("xl/_rels/workbook.xml.rels")!.async("string")).replace(/<Relationship Id="rId2"[^>]*\/>/, "");
	zip.file("xl/_rels/workbook.xml.rels", rels);
	const bare = await zip.generateAsync({ type: "uint8array" });
	const data = await applyFormat(bare, "S", { r1: 1, c1: 1, r2: 1, c2: 2 }, { bold: true }, parseXml, serialize);
	assert.equal((await styleOf(data, "S", "B1")).style.bold, true);
	const p = await parts(data);
	assert.match(p.get("[Content_Types].xml")!, /styles\+xml/);
	assert.match(p.get("xl/_rels/workbook.xml.rels")!, /\/styles"/);
});

test("column widths: set one, split a range, and read them back in pixels", async () => {
	let data = await setColumnWidths(fixture("ironcalc-budget.xlsx"), "Budget", [2], 100, parseXml, serialize);
	let sheet = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.equal(sheet.widths?.get(2), 100);
	data = await setColumnWidths(data, "Budget", [1, 2, 3, 4, 5], 80, parseXml, serialize);
	data = await setColumnWidths(data, "Budget", [3], 150, parseXml, serialize);
	sheet = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.deepEqual([1, 2, 3, 4, 5].map((c) => sheet.widths?.get(c)), [80, 80, 150, 80, 80]);
	const xml = (await parts(data)).get("xl/worksheets/sheet1.xml")!;
	assert.ok(xml.indexOf("<cols>") < xml.indexOf("<sheetData"), "cols come before the cells");
});

test("reads theme colours, tints and indexed colours", () => {
	const styles = parseXml(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
		<fonts><font/><font><b/><color theme="4"/></font><font><color theme="1"/></font><font><i/><color indexed="10"/></font></fonts>
		<fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
			<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/></patternFill></fill>
			<fill><patternFill patternType="solid"><fgColor theme="0"/></patternFill></fill></fills>
		<cellXfs><xf/><xf fontId="1" fillId="2"/><xf fontId="2" fillId="3"><alignment horizontal="right" wrapText="1"/></xf><xf fontId="3"/></cellXfs>
	</styleSheet>`);
	const s = readStyleSheet(styles, null);
	assert.deepEqual(s[1], { fmt: "General", baseSize: 11, bold: true, color: "#4472c4", fill: "#dae3f3" });
	assert.deepEqual(s[2], { fmt: "General", baseSize: 11, align: "right", wrap: true }, "the theme's usual text and background stay automatic");
	assert.deepEqual(s[3], { fmt: "General", baseSize: 11, italic: true, color: "#ff0000" });
});

test("borders: each button sets the right edges, and they read back", async () => {
	const rect = { r1: 2, c1: 1, r2: 4, c2: 3 };
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", rect, { borders: "outside" }, parseXml, serialize);
	const edges = async (ref: string) => {
		const b = (await styleOf(data, "Budget", ref)).style.border ?? {};
		return Object.fromEntries(Object.entries(b).map(([k, v]) => [k, v!.style]));
	};
	assert.deepEqual(await edges("A2"), { top: "thin", left: "thin" });
	assert.deepEqual(await edges("B3"), {}, "the middle has none");
	assert.deepEqual(await edges("C4"), { bottom: "thin", right: "thin" });
	data = await applyFormat(data, "Budget", { r1: 4, c1: 1, r2: 4, c2: 3 }, { borders: "top-double-bottom" }, parseXml, serialize);
	assert.deepEqual(await edges("C4"), { top: "thin", bottom: "double", right: "thin" }, "edges not changed are kept");
	data = await applyFormat(data, "Budget", rect, { borders: "all" }, parseXml, serialize);
	assert.deepEqual(await edges("B3"), { top: "thin", right: "thin", bottom: "thin", left: "thin" });
	data = await applyFormat(data, "Budget", rect, { borders: "none" }, parseXml, serialize);
	assert.deepEqual(await edges("C4"), {});
	const styles = (await parts(data)).get("xl/styles.xml")!;
	assert.match(styles, /<border><left\/><right\/><top\/><bottom\/><diagonal\/><\/border>/, "a border with every edge listed, as Excel writes them");
});

test("reads border colours and styles, including start and end", () => {
	const styles = parseXml(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
		<fonts><font><sz val="10"/></font><font><sz val="14"/><b/></font></fonts>
		<borders><border/><border><start style="medium"><color rgb="FFFF0000"/></start><end/><top style="none"/><bottom style="dashed"><color indexed="64"/></bottom></border></borders>
		<cellXfs><xf/><xf fontId="1" borderId="1"/></cellXfs>
	</styleSheet>`);
	const s = readStyleSheet(styles, null);
	assert.deepEqual(s[1], { fmt: "General", baseSize: 10, bold: true, size: 14, border: { left: { style: "medium", color: "#ff0000" }, bottom: { style: "dashed" } } });
	assert.equal(s[0]!.size, undefined, "the usual size isn't listed");
});

test("font size: set, read back, and back to the usual size", async () => {
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 1, c1: 1, r2: 1, c2: 2 }, { size: 16, bold: true }, parseXml, serialize);
	let a1 = await styleOf(data, "Budget", "A1");
	assert.equal(a1.style.size, 16);
	assert.equal(a1.style.bold, true);
	data = await applyFormat(data, "Budget", { r1: 1, c1: 1, r2: 1, c2: 1 }, { size: null }, parseXml, serialize);
	a1 = await styleOf(data, "Budget", "A1");
	assert.equal(a1.style.size, undefined);
	assert.equal(a1.style.bold, true, "other font settings stay");
});

test("row heights: set, read back by both readers, and fit again", async () => {
	let data = await setRowHeights(fixture("ironcalc-budget.xlsx"), "Budget", [2, 3, 60], 40, parseXml, serialize);
	for (const fast of [true, false]) {
		const sheet = findSheet(await readWorkbook(data, parseXml, { fast }), "Budget")!;
		assert.deepEqual([...sheet.heights!].sort((a, b) => a[0] - b[0]), [[2, 40], [3, 40], [60, 40]], `fast: ${fast}`);
	}
	const xml = (await parts(data)).get("xl/worksheets/sheet1.xml")!;
	assert.match(xml, /<row r="60" ht="30" customHeight="1"\/>/, "a new row for an empty one, in points");
	const rows = [...xml.matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1]));
	assert.deepEqual(rows, [...rows].sort((a, b) => a - b), "rows stay in order");
	data = await setRowHeights(data, "Budget", [3], null, parseXml, serialize);
	const sheet = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.deepEqual([...sheet.heights!.keys()].sort((a, b) => a - b), [2, 60]);
	assert.equal(ptToPx(pxToPt(37)), 37);
});

test("rows whose height the file doesn't set by hand, or that are hidden, keep fitting their contents", async () => {
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const path = "xl/worksheets/sheet1.xml";
	let xml = await zip.file(path)!.async("string");
	xml = xml.replace(/<row r="2"/, '<row r="2" ht="30"').replace(/<row r="3"/, '<row r="3" ht="30" customHeight="1" hidden="1"').replace(/<row r="4"/, '<row r="4" ht="6" customHeight="true"');
	zip.file(path, xml);
	const data = await zip.generateAsync({ type: "uint8array" });
	for (const fast of [true, false]) {
		const sheet = findSheet(await readWorkbook(data, parseXml, { fast }), "Budget")!;
		assert.deepEqual([...(sheet.heights ?? [])], [[4, 8]], `fast: ${fast}`);
	}
});

test("font names: set, read back, and back to the usual font", async () => {
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 1, c1: 1, r2: 1, c2: 2 }, { font: "Georgia", bold: true }, parseXml, serialize);
	let a1 = await styleOf(data, "Budget", "A1");
	const usual = a1.style.baseFont;
	assert.ok(usual && usual !== "Georgia");
	assert.equal(a1.style.font, "Georgia");
	assert.equal(a1.style.bold, true);
	const font = (await parts(data)).get("xl/styles.xml")!.match(/<font>(?:(?!<\/font>).)*Georgia(?:(?!<\/font>).)*<\/font>/)?.[0] ?? "";
	assert.doesNotMatch(font, /<scheme/, "a theme font would override the new name");
	// The fixture's red font has <b/> after <name>; Excel wants b, i, …, sz, color, name, so a copy is put in order.
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	zip.file("xl/worksheets/sheet1.xml", (await zip.file("xl/worksheets/sheet1.xml")!.async("string")).replace('<c r="B2" s="2"', '<c r="B2" s="1"'));
	const red = await applyFormat(await zip.generateAsync({ type: "uint8array" }), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { italic: true }, parseXml, serialize);
	const fonts = (await parts(red)).get("xl/styles.xml")!.match(/<font>(?:(?!<\/font>).)*<\/font>/g)!;
	assert.equal(fonts.length, 3);
	assert.match(fonts[2], /^<font><b\/><i\/><sz val="11"\/><color rgb="FFFF0000"\/><name val="Inter"\/><family val="2"\/><scheme val="minor"\/><\/font>$/);
	data = await applyFormat(data, "Budget", { r1: 1, c1: 1, r2: 1, c2: 1 }, { font: null }, parseXml, serialize);
	a1 = await styleOf(data, "Budget", "A1");
	assert.equal(a1.style.font, undefined);
	assert.equal(a1.style.bold, true, "other font settings stay");
	assert.equal((await styleOf(data, "Budget", "B1")).style.font, "Georgia");
});

test("diagonal borders: each direction, both, kept beside the edges, and taken away", async () => {
	const rect = { r1: 2, c1: 1, r2: 2, c2: 1 };
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", rect, { borders: "all" }, parseXml, serialize);
	data = await applyFormat(data, "Budget", rect, { borders: "diagonal-down" }, parseXml, serialize);
	let s = (await styleOf(data, "Budget", "A2")).style;
	assert.deepEqual(s.diagonal, { down: true, line: { style: "thin" } });
	assert.equal(s.border?.top?.style, "thin", "edges stay");
	data = await applyFormat(data, "Budget", rect, { borders: "diagonal-up" }, parseXml, serialize);
	s = (await styleOf(data, "Budget", "A2")).style;
	assert.deepEqual(s.diagonal, { up: true, down: true, line: { style: "thin" } });
	assert.match((await parts(data)).get("xl/styles.xml")!, /<border diagonal(?:Up|Down)="1" diagonal(?:Up|Down)="1"><left style="thin">.*?<\/right><top style="thin">.*?<\/bottom><diagonal style="thin"><color indexed="64"\/><\/diagonal><\/border>/, "in Excel's order");
	data = await applyFormat(data, "Budget", rect, { borders: "none" }, parseXml, serialize);
	s = (await styleOf(data, "Budget", "A2")).style;
	assert.equal(s.diagonal, undefined);
	assert.equal(s.border, undefined);
});

test("reads diagonal lines only where a direction is on", () => {
	const styles = parseXml(`<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
		<fonts><font><sz val="11"/><name val="Aptos"/></font><font><sz val="11"/><name val="Courier New"/></font></fonts>
		<borders><border><diagonal style="thin"/></border><border diagonalUp="true"><diagonal style="dashed"><color rgb="FF0000FF"/></diagonal></border></borders>
		<cellXfs><xf/><xf fontId="1" borderId="1"/></cellXfs>
	</styleSheet>`);
	const s = readStyleSheet(styles, null);
	assert.deepEqual(s[0], { fmt: "General", baseSize: 11, baseFont: "Aptos" }, "a diagonal style with neither direction on draws nothing");
	assert.deepEqual(s[1], { fmt: "General", baseSize: 11, baseFont: "Aptos", font: "Courier New", diagonal: { up: true, line: { style: "dashed", color: "#0000ff" } } });
});

test("borders in a Strict workbook use its own names for left and right", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const styles = await zip.file("xl/styles.xml")!.async("string");
	zip.file("xl/styles.xml", styles.replace("http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main").replace(/<borders.*?<\/borders>/s, '<borders count="1"><border><start/><end/><top/><bottom/><diagonal/></border></borders>'));
	const out = await applyFormat(await zip.generateAsync({ type: "uint8array" }), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { borders: "all" }, parseXml, serialize);
	const borders = /<borders.*?<\/borders>/s.exec(await (await JSZip.loadAsync(out)).file("xl/styles.xml")!.async("string"))![0];
	assert.match(borders, /<start style="thin">.*<end style="thin">/s);
	assert.doesNotMatch(borders, /<left|<right/);
});

test("a font Hancom Office wrote two ways is one font", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const styles = await zip.file("xl/styles.xml")!.async("string");
	const font = (name: string) => `<font><sz val="11"/><name val="${name}"/></font>`;
	const alt = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="hs" xmlns:hs="urn:hs">${font("H")}</mc:Choice><mc:Fallback>${font("F")}</mc:Fallback></mc:AlternateContent>`;
	zip.file("xl/styles.xml", styles.replace(/<fonts.*?<\/fonts>/s, `<fonts count="3">${font("A")}${alt}${font("C")}</fonts>`));
	const out = await applyFormat(await zip.generateAsync({ type: "uint8array" }), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { font: "New" }, parseXml, serialize);
	const fonts = /<fonts.*?<\/fonts>/s.exec(await (await JSZip.loadAsync(out)).file("xl/styles.xml")!.async("string"))![0];
	assert.deepEqual([...fonts.matchAll(/<name val="(\w+)"/g)].map((m) => m[1]), ["A", "F", "C", "New"]);
});

test("a custom number format and colours are saved as typed, and bad format codes are refused", async () => {
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { numFmt: '[Blue]#,##0.0" kg";[Red]-#,##0.0" kg";"none"', color: "#1f77b4", fill: "#abcdef" }, parseXml, serialize);
	const b2 = await styleOf(data, "Budget", "B2");
	assert.equal(b2.cell?.text, "1,500.0 kg");
	assert.equal(b2.style?.color, "#1f77b4");
	assert.equal(b2.style?.fill, "#abcdef");
	assert.match((await parts(data)).get("xl/styles.xml")!, /formatCode="\[Blue\]#,##0\.0&quot; kg&quot;;\[Red\]-#,##0\.0&quot; kg&quot;;&quot;none&quot;"/);
	data = await applyFormat(data, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { numFmt: "0.0,,\"M\"" }, parseXml, serialize);
	assert.equal((await styleOf(data, "Budget", "B2")).cell?.text, "0.0M");

	for (const ok of ["0.00", "#,##0;(#,##0)", "[<1000]0;0.0,\"k\"", "yyyy-mm-dd hh:mm", "\\$0", "@"]) assert.equal(formatCodeError(ok), null, ok);
	for (const bad of ["", "0\"kg", "[Red0", "0]", "0;0;0;0;0", "0".repeat(256)]) assert.notEqual(formatCodeError(bad), null, bad);
});

test("vertical alignment, text direction and indent are saved as Excel writes them, and read back", async () => {
	let data = await applyFormat(fixture("ironcalc-budget.xlsx"), "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { valign: "top", rotate: -90, indent: 3 }, parseXml, serialize);
	data = await applyFormat(data, "Budget", { r1: 3, c1: 2, r2: 3, c2: 2 }, { valign: "center", rotate: 255, align: "right", indent: 1 }, parseXml, serialize);
	data = await applyFormat(data, "Budget", { r1: 4, c1: 2, r2: 4, c2: 2 }, { rotate: 45 }, parseXml, serialize);
	const styles = (await parts(data)).get("xl/styles.xml")!;
	assert.match(styles, /<alignment [^>]*vertical="top"[^>]*textRotation="180"|<alignment [^>]*textRotation="180"[^>]*vertical="top"/);
	assert.match(styles, /indent="3"/);
	assert.deepEqual(pick((await styleOf(data, "Budget", "B2")).style), { valign: "top", rotate: -90, indent: 3, align: "left" });
	assert.deepEqual(pick((await styleOf(data, "Budget", "B3")).style), { valign: "center", rotate: 255, indent: 1, align: "right" });
	assert.deepEqual(pick((await styleOf(data, "Budget", "B4")).style), { rotate: 45 });
	// A step in or out goes from each cell's own indent; centring takes the indent away, as in Excel.
	let stepped = await applyFormat(data, "Budget", { r1: 2, c1: 2, r2: 3, c2: 2 }, { indentBy: 1 }, parseXml, serialize);
	assert.equal((await styleOf(stepped, "Budget", "B2")).style?.indent, 4);
	assert.equal((await styleOf(stepped, "Budget", "B3")).style?.indent, 2);
	stepped = await applyFormat(stepped, "Budget", { r1: 2, c1: 2, r2: 2, c2: 2 }, { align: "center" }, parseXml, serialize);
	assert.deepEqual(pick((await styleOf(stepped, "Budget", "B2")).style), { valign: "top", rotate: -90, align: "center" });
	// Back to level, bottom and no indent: nothing of them is left.
	data = await applyFormat(data, "Budget", { r1: 2, c1: 2, r2: 4, c2: 2 }, { valign: "bottom", rotate: null, indent: null, align: null }, parseXml, serialize);
	for (const ref of ["B2", "B3", "B4"]) assert.deepEqual(pick((await styleOf(data, "Budget", ref)).style), {}, ref);
});

const pick = (s?: { valign?: string; rotate?: number; indent?: number; align?: string }) =>
	Object.fromEntries(Object.entries({ valign: s?.valign, rotate: s?.rotate, indent: s?.indent, align: s?.align }).filter(([, v]) => v !== undefined));

/** A1 and A2 share a text with a red Arial 9 part; A3 has one in it; all of A4 is one red part. */
const partsBook = () => {
	const red = '<rPr><b/><u val="double"/><sz val="9"/><color rgb="FFFF0000"/><rFont val="Arial"/><family val="2"/></rPr>';
	return smallBook({ S: `<sheetData>${[1, 2].map((r) => `<row r="${r}"><c r="A${r}" t="s"><v>1</v></c></row>`).join("")}<row r="3"><c r="A3" t="inlineStr"><is><r><t xml:space="preserve">x </t></r><r>${red}<t>y</t></r></is></c></row><row r="4"><c r="A4" t="s"><v>2</v></c></row></sheetData>` }, {
		wbRels: [["rId8", "sharedStrings", "sharedStrings.xml"]],
		parts: { "xl/sharedStrings.xml": `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>plain</t></si><si><r><t xml:space="preserve">a </t></r><r>${red}<t>red</t></r></si><si><r>${red}<t>all</t></r></si></sst>` },
	});
};
const RED = { own: true, bold: true, underline: true, color: "#ff0000", size: 9, font: "Arial" };

test("formatting a whole cell changes the parts of its text with fonts of their own, and only in that cell", async () => {
	for (const start of [await partsBook(), await strictly(await partsBook())]) {
		const rich = async (b: Uint8Array, ref: string) => (await readWorkbook(b, parseXml)).sheets[0]!.cells.get(ref)?.rich;
		const format = (change: Parameters<typeof applyFormat>[3], r1 = 1, r2 = r1) => applyFormat(start, "S", { r1, c1: 1, r2, c2: 1 }, change, parseXml, serialize);
		const blue = await format({ color: "#0000FF" });
		assert.deepEqual(await rich(blue, "A1"), [{ text: "a " }, { text: "red", ...RED, color: "#0000ff" }]);
		assert.deepEqual(await rich(blue, "A2"), [{ text: "a " }, { text: "red", ...RED }], "the text they share stays");
		assert.deepEqual((await rich(await format({ bold: false, italic: true, underline: false, strike: true }, 3), "A3"))![1], { text: "y", own: true, italic: true, strike: true, color: "#ff0000", size: 9, font: "Arial" });
		assert.deepEqual((await rich(await format({ size: 20, font: "Georgia", color: null }, 3), "A3"))![1], { text: "y", own: true, bold: true, underline: true, size: 20, font: "Georgia" });
		assert.deepEqual((await rich(await format({ size: null, font: null }, 3), "A3"))![1], { text: "y", ...RED, size: 11, font: "Calibri" });
		// A whole column, one cell's own format, and a fill, which no part has.
		assert.equal((await rich(await format({ italic: true }, 1, 1048576), "A2"))![1]!.italic, true);
		const one = await applyCellFormats(start, "S", new Map([["A2", { change: { italic: true } }]]), parseXml, serialize);
		assert.deepEqual([(await rich(one, "A1"))![1]!.italic, (await rich(one, "A2"))![1]!.italic], [undefined, true]);
		assert.match((await parts(await format({ fill: "#ffff00" }))).get("xl/worksheets/sheet1.xml")!, /<c r="A1"[^>]*t="s"/);
		// Clearing the formats takes the parts' fonts away.
		const clear = await format({ clear: true });
		assert.deepEqual([(await rich(clear, "A1"))?.some((r) => r.own) ?? false, (await readWorkbook(clear, parseXml)).sheets[0]!.cells.get("A1")!.value], [false, "a red"]);
	}
});

test("a text that is all one part with a font of its own shows it, and keeps it when moved", async () => {
	const start = await partsBook(), cell = (await readWorkbook(start, parseXml)).sheets[0]!.cells.get("A4")!;
	assert.deepEqual(cell.rich, [{ text: "all", ...RED }]);
	const moved = await applyEdits(start, [{ sheet: "S", ref: "A4", value: null }, { sheet: "S", ref: "B4", value: cell.value, rich: cell.rich }], parseXml, serialize);
	assert.deepEqual((await readWorkbook(moved, parseXml)).sheets[0]!.cells.get("B4")!.rich, cell.rich);
});

test("pasting only a format onto text with parts of its own gives the parts the cell's font too", async () => {
	const start = await partsBook(), cells = async (b: Uint8Array) => (await readWorkbook(b, parseXml)).sheets[0]!.cells;
	const plain = (c: { value: unknown; rich?: { own?: true }[] } | undefined) => [c?.value, !c?.rich?.some((r) => r.own)];
	// From this workbook (after its style is set), and from another app.
	const own = await cells(await clearPartFonts(start, "S", ["A1", "A3", "A4", "C9"], parseXml, serialize));
	assert.deepEqual(["A1", "A2", "A3", "A4"].map((r) => plain(own.get(r))), [["a red", true], ["a red", false], ["x y", true], ["all", true]]);
	const other = await cells(await applyCellFormats(start, "S", new Map([["A1", { change: { italic: true }, fresh: true }]]), parseXml, serialize));
	assert.deepEqual(["A1", "A2"].map((r) => plain(other.get(r))), [["a red", true], ["a red", false]]);
	assert.equal(await clearPartFonts(start, "S", ["B1"], parseXml, serialize), start);
});
