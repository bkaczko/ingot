import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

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
