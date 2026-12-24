import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyNumberFormats, cellFormats } from "../src/styles";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => readFileSync(`tests/fixtures/${name}`);

async function parts(data: Uint8Array | Buffer): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(data);
	const out = new Map<string, string>();
	for (const [name, f] of Object.entries(zip.files)) if (!f.dir) out.set(name, await f.async("string"));
	return out;
}

test("edits values and leaves every other part untouched", async () => {
	const before = fixture("ironcalc-budget.xlsx");
	const after = await applyEdits(before, [
		{ sheet: "Budget", ref: "B2", value: 1600 },
		{ sheet: "budget", ref: "A9", value: "  Notes with spaces " },
		{ sheet: "Budget", ref: "B9", value: true },
	], parseXml, serialize);
	const wb = await readWorkbook(after, parseXml);
	const b = findSheet(wb, "Budget")!;
	assert.equal(b.cells.get("B2")?.value, 1600);
	assert.equal(b.cells.get("B2")?.text, "$1,600.00", "keeps the cell's number format");
	assert.equal(b.cells.get("A9")?.value, "  Notes with spaces ");
	assert.equal(b.cells.get("B9")?.value, true);
	assert.equal(b.cells.get("A2")?.value, "Rent", "other cells unchanged");

	const p0 = await parts(before), p1 = await parts(after);
	assert.deepEqual([...p1.keys()].sort(), [...p0.keys()].sort());
	const changed = [...p0.keys()].filter((k) => p0.get(k) !== p1.get(k));
	assert.equal(changed.length, 1, `only one worksheet should change, got ${changed.join(", ")}`);
});

test("clearing a cell keeps its style; clearing a missing cell is a no-op", async () => {
	const rowsBefore = findSheet(await readWorkbook(fixture("ironcalc-budget.xlsx"), parseXml), "Budget")!.rows;
	const after = await applyEdits(fixture("ironcalc-budget.xlsx"), [
		{ sheet: "Budget", ref: "C3", value: null },
		{ sheet: "Budget", ref: "Z99", value: null },
	], parseXml, serialize);
	const b = findSheet(await readWorkbook(after, parseXml), "Budget")!;
	assert.equal(b.cells.get("C3"), undefined);
	assert.equal(b.rows, rowsBefore, "no row created for Z99");
});

test("formula edits store the result, drop calcChain and ask for a recalculation", async () => {
	const after = await applyEdits(fixture("ironcalc-budget.xlsx"), [{ sheet: "Budget", ref: "F2", formula: "D2*2", value: 6000 }], parseXml, serialize);
	const c = findSheet(await readWorkbook(after, parseXml), "Budget")!.cells.get("F2");
	assert.equal(c?.formula, "D2*2");
	assert.equal(c?.value, 6000);
	const p = await parts(after);
	assert.match(p.get("xl/workbook.xml") ?? "", /fullCalcOnLoad="1"/);
	assert.ok(![...p.keys()].some((k) => /calcChain/i.test(k)));
	assert.doesNotMatch(p.get("[Content_Types].xml") ?? "", /calcChain/i);
});

test("editing the first cell of a shared formula keeps the rest of the group", async () => {
	// Build a sheet whose D2:D4 share one formula, the way Excel writes a filled-down column.
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const sheetName = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))!;
	let xml = await zip.file(sheetName)!.async("string");
	xml = xml.replace(/<c r="D2"([^>]*)><f>[^<]*<\/f>/, '<c r="D2"$1><f t="shared" ref="D2:D4" si="0">SUM(B2:C2)</f>')
		.replace(/<c r="D3"([^>]*)><f>[^<]*<\/f>/, '<c r="D3"$1><f t="shared" si="0"/>')
		.replace(/<c r="D4"([^>]*)><f>[^<]*<\/f>/, '<c r="D4"$1><f t="shared" si="0"/>');
	zip.file(sheetName, xml);
	const shared = await zip.generateAsync({ type: "uint8array" });
	const pre = findSheet(await readWorkbook(shared, parseXml), "Budget")!;
	assert.equal(pre.cells.get("D4")?.formula, "SUM(B4:C4)", "test setup: D4 shares D2's formula");

	const after = await applyEdits(shared, [{ sheet: "Budget", ref: "D2", formula: "B2+C2", value: 3000 }], parseXml, serialize);
	const b = findSheet(await readWorkbook(after, parseXml), "Budget")!;
	assert.equal(b.cells.get("D2")?.formula, "B2+C2");
	assert.equal(b.cells.get("D3")?.formula, "SUM(B3:C3)");
	assert.equal(b.cells.get("D4")?.formula, "SUM(B4:C4)");
});

test("new cells go in order, in new or existing rows", async () => {
	const after = await applyEdits(fixture("openpyxl-budget.xlsx"), [
		{ sheet: "Budget", ref: "G3", value: 1 },
		{ sheet: "Budget", ref: "A5", value: "Inserted" },
		{ sheet: "Budget", ref: "AA20", value: 2 },
	], parseXml, serialize);
	const b = findSheet(await readWorkbook(after, parseXml), "Budget")!;
	assert.equal(b.cells.get("G3")?.value, 1);
	assert.equal(b.cells.get("A5")?.value, "Inserted");
	assert.equal(b.cells.get("AA20")?.value, 2);
	const xml = (await parts(after)).get("xl/worksheets/sheet1.xml") ?? "";
	const rows = [...xml.matchAll(/<row r="(\d+)"/g)].map((m) => Number(m[1]));
	assert.deepEqual(rows, [...rows].sort((a, b) => a - b), "rows stay sorted");
	assert.match(xml, /<c r="E3"[^]*<c r="G3"/, "G3 comes after E3");
});

test("rejects unknown sheets and array formulas", async () => {
	await assert.rejects(applyEdits(fixture("ironcalc-budget.xlsx"), [{ sheet: "Nope", ref: "A1", value: 1 }], parseXml, serialize), /No sheet named "Nope"/);
	// D2 holds an array formula filling D2:D4; Excel won't let any cell in that range change on its own.
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const sheetName = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))!;
	const xml = (await zip.file(sheetName)!.async("string")).replace(/<c r="D2"([^>]*)><f>([^<]*)<\/f>/, '<c r="D2"$1><f t="array" ref="D2:D4">$2</f>');
	zip.file(sheetName, xml);
	const array = await zip.generateAsync({ type: "uint8array" });
	for (const ref of ["D2", "D3", "D4"]) {
		await assert.rejects(applyEdits(array, [{ sheet: "Budget", ref, value: 1 }], parseXml, serialize), /array formula/);
	}
	await applyEdits(array, [{ sheet: "Budget", ref: "D5", value: 1 }], parseXml, serialize);
});

test("a spilling formula is edited as in Excel: its own cell changes it, typing over a spilled cell blocks it", async () => {
	// D2 holds a dynamic array (cm marks it) spilling into D2:D4, whose values are saved in D3 and D4.
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const sheetName = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))!;
	const xml = (await zip.file(sheetName)!.async("string")).replace(/<c r="D2"([^>]*)><f>([^<]*)<\/f>/, '<c r="D2"$1 cm="1"><f t="array" ref="D2:D4">$2</f>').replace(/(<c r="D[34]"[^>]*>)<f>[^<]*<\/f>/g, "$1");
	zip.file(sheetName, xml);
	const spill = await zip.generateAsync({ type: "uint8array" });
	const sheetXml = async (d: Uint8Array) => (await JSZip.loadAsync(d)).file(sheetName)!.async("string");
	const cell = (x: string, ref: string) => x.match(new RegExp(`<c r="${ref}"[^>]*/>|<c r="${ref}"[^]*?</c>`))?.[0] ?? "";
	// Delete on a spilled cell does nothing.
	assert.equal(cell(await sheetXml(await applyEdits(spill, [{ sheet: "Budget", ref: "D3", value: null }], parseXml, serialize)), "D3"), cell(xml, "D3"));
	// Its own cell: a new formula, still spilling; the old spilled values go until Excel works them out again.
	let x = await sheetXml(await applyEdits(spill, [{ sheet: "Budget", ref: "D2", value: 7, formula: "SEQUENCE(3)" }], parseXml, serialize));
	assert.match(cell(x, "D2"), /cm="1"[^>]*><f t="array" ref="D2">SEQUENCE\(3\)<\/f>/);
	assert.doesNotMatch(cell(x, "D3") + cell(x, "D4"), /<v>/);
	// Typing over a spilled cell: the value stays, and the formula shows #SPILL!.
	x = await sheetXml(await applyEdits(spill, [{ sheet: "Budget", ref: "D4", value: 5 }], parseXml, serialize));
	assert.match(cell(x, "D4"), /<v>5<\/v>/);
	assert.match(cell(x, "D2"), /t="e"[^>]*><f t="array" ref="D2">[^<]*<\/f><v>#SPILL!<\/v>/);
	assert.doesNotMatch(cell(x, "D3"), /<v>/);
	// Clearing its own cell takes the spill away.
	x = await sheetXml(await applyEdits(spill, [{ sheet: "Budget", ref: "D2", value: null }], parseXml, serialize));
	assert.doesNotMatch(cell(x, "D2") + cell(x, "D3") + cell(x, "D4"), /<v>|<f/);
});

test("keeps an .xlsm file's macros and its macro-enabled workbook type", async () => {
	// A macro workbook is an .xlsx package with a vbaProject.bin part and a different workbook content type.
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const vba = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 1, 2, 3, 4]);
	zip.file("xl/vbaProject.bin", vba);
	const ct = (await zip.file("[Content_Types].xml")!.async("string"))
		.replace("spreadsheetml.sheet.main+xml", "ms-excel.sheet.macroEnabled.main+xml")
		.replace("</Types>", '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>');
	zip.file("[Content_Types].xml", ct);
	const before = await zip.generateAsync({ type: "uint8array" });

	const after = await applyEdits(before, [{ sheet: "Budget", ref: "B2", value: 1700 }], parseXml, serialize);
	assert.equal(findSheet(await readWorkbook(after, parseXml), "Budget")!.cells.get("B2")?.value, 1700);
	const out = await JSZip.loadAsync(after);
	assert.deepEqual(await out.file("xl/vbaProject.bin")!.async("uint8array"), vba, "macros kept byte for byte");
	assert.equal(await out.file("[Content_Types].xml")!.async("string"), ct, "still a macro-enabled workbook");
});

test("control characters are saved as Excel writes them, and come back", async () => {
	const v = "soft\u000Bbreak \u0001 _x000B_ cr\r\nend\uFFFF";
	const after = await applyEdits(fixture("ironcalc-budget.xlsx"), [{ sheet: "Budget", ref: "A9", value: v }, { sheet: "Budget", ref: "A10", formula: "\"a\u000Bb\"", value: "a\u000Bb" }], parseXml, serialize);
	for (const [name, xml] of await parts(after)) assert.doesNotMatch(xml, /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFF]/, name);
	const b = findSheet(await readWorkbook(after, parseXml), "Budget")!;
	assert.equal(b.cells.get("A9")?.value, v);
	assert.equal(b.cells.get("A10")?.value, "a\u000Bb");
});

test("a typed date gets a date format, only where there's none", async () => {
	const before = await applyEdits(fixture("ironcalc-budget.xlsx"), [{ sheet: "Budget", ref: "H9", value: 46112 }, { sheet: "Budget", ref: "B2", value: 46112 }], parseXml, serialize);
	const was = findSheet(await readWorkbook(before, parseXml), "Budget")!;
	const after = await applyNumberFormats(before, "Budget", new Map([["H9", "yyyy-mm-dd"], ["B2", "yyyy-mm-dd"]]), parseXml, serialize);
	const b = findSheet(await readWorkbook(after, parseXml), "Budget")!;
	assert.equal(b.cells.get("H9")?.text, "2026-03-31");
	assert.equal(b.cells.get("B2")?.text, was.cells.get("B2")?.text, "a cell with a format keeps it");
});

test("finds cells formatted as Text, by cell, row and column", async () => {
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const name = Object.keys(zip.files).find((n) => /worksheets\/sheet1\.xml$/.test(n))!;
	zip.file(name, '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="4" max="5" style="1"/></cols><sheetData><row r="1"><c r="A1" s="1"/><c r="B1"/></row><row r="2" s="1" customFormat="1"><c r="A2" s="0"/></row></sheetData></worksheet>');
	const bytes = await zip.generateAsync({ type: "uint8array" });
	const styles = [{ fmt: "General", baseSize: 11 }, { fmt: "@", baseSize: 11 }];
	const got = await cellFormats(bytes, "Budget", ["A1", "B1", "C1", "D1", "E9", "F9", "A2", "B2"], styles, parseXml);
	assert.deepEqual([...got].filter(([, f]) => f === "@").map(([r]) => r).sort(), ["A1", "B2", "D1", "E9"]);
});

test("rich text moved or copied keeps each run's look, and is saved plain if the text no longer matches", async () => {
	const rich = [{ text: "Due ", bold: true, color: "#ff0000", size: 12, font: "Arial", own: true as const }, { text: "today" }, { text: "2", italic: true, underline: true, vert: "superscript" as const, own: true as const }];
	const after = await applyEdits(fixture("ironcalc-budget.xlsx"), [
		{ sheet: "Budget", ref: "H1", value: "Due today2", rich },
		{ sheet: "Budget", ref: "H2", value: "changed", rich },
	], parseXml, serialize);
	const b = findSheet(await readWorkbook(after, parseXml), "Budget")!;
	assert.deepEqual(b.cells.get("H1")?.rich, rich);
	assert.equal(b.cells.get("H2")?.value, "changed");
	assert.equal(b.cells.get("H2")?.rich, undefined);
	// Excel's order inside <rPr>.
	assert.match((await parts(after)).get("xl/worksheets/sheet1.xml") ?? "", /<rPr><rFont val="Arial"\/><b\/><color rgb="FFFF0000"\/><sz val="12"\/><\/rPr>/);
});

test("a formula that spills is saved as Excel saves a dynamic array, adding the metadata part if need be", async () => {
	for (const name of ["ironcalc-budget.xlsx", "openpyxl-budget.xlsx"]) {
		const after = await applyEdits(fixture(name), [
			{ sheet: "Budget", ref: "H1", formula: "_xlfn.UNIQUE(A1:A3)", value: "Category" },
			{ sheet: "Budget", ref: "H9", formula: "SUM(A1:A3)", value: 0 },
		], parseXml, serialize);
		const p = await parts(after);
		const sheet = p.get("xl/worksheets/sheet1.xml") ?? "";
		assert.match(sheet, /<c r="H1"[^>]*cm="1"[^>]*><f t="array" ref="H1">_xlfn\.UNIQUE\(A1:A3\)<\/f>|<c r="H1"[^>]*><f t="array" ref="H1">/, name);
		assert.match(sheet, /<c r="H1"[^>]*cm="1"/, name);
		assert.doesNotMatch(sheet, /<c r="H9"[^>]*cm=/, name);
		assert.match(p.get("xl/metadata.xml") ?? "", /fDynamic="1"/, name);
		assert.match(p.get("xl/_rels/workbook.xml.rels") ?? "", /sheetMetadata/, name);
		assert.match(p.get("[Content_Types].xml") ?? "", /sheetMetadata\+xml/, name);
		assert.equal(findSheet(await readWorkbook(after, parseXml), "Budget")!.cells.get("H1")?.spill, "H1");
	}
});

test("a spilling formula in a workbook whose metadata part has no dynamic-array type gets one added", async () => {
	const first = await applyEdits(fixture("openpyxl-budget.xlsx"), [{ sheet: "Budget", ref: "H1", formula: "_xlfn.UNIQUE(A1:A3)", value: "Category" }], parseXml, serialize);
	// As if the part held only other metadata (rich values, say).
	const zip = await JSZip.loadAsync(first);
	zip.file("xl/metadata.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/></metadataTypes><valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>');
	const plain = await zip.generateAsync({ type: "uint8array" });
	const after = await applyEdits(plain, [{ sheet: "Budget", ref: "H5", formula: "_xlfn.SORT(A1:A3)", value: "Category" }], parseXml, serialize);
	const p = await parts(after);
	const meta = p.get("xl/metadata.xml") ?? "";
	assert.match(meta, /<metadataTypes count="2"><metadataType name="XLRICHVALUE"[^>]*\/><metadataType name="XLDAPR"/);
	assert.match(meta, /<\/metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="\{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3\}"><xda:dynamicArrayProperties [^>]*fDynamic="1"/);
	assert.match(meta, /<cellMetadata count="1"><bk><rc t="2" v="0"\/><\/bk><\/cellMetadata><valueMetadata/);
	assert.match(p.get("xl/worksheets/sheet1.xml") ?? "", /<c r="H5"[^>]*cm="1"/);
});

test("which formulas are saved as dynamic arrays", async () => {
	const { SPILLS } = await import("../src/xlsx-write");
	for (const f of ["_xlfn.UNIQUE(A1:A3)", "A1:A5", "A1:A5*2", "Data!B2:C9", "'My Sheet'!A:A", "TRANSPOSE(A1:C1)", "MMULT(A1:B2,C1:D2)"]) assert.equal(SPILLS.test(f), true, f);
	for (const f of ["SUM(A1:A5)", "\"UNIQUE(\"&A1", "A1*2", "VLOOKUP(A1,B1:C9,2,0)", "COUNTIF(A:A,\"x:y\")", "LOG10(A1)"]) assert.equal(SPILLS.test(f), false, f);
});
