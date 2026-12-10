import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { emptyCellStyle, readProtection, wholeLineUnlocked } from "../src/protection";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

/** The budget fixture with B2 unlocked and its first sheet protected by `protection`. */
async function protectedBudget(protection: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const styles = await zip.file("xl/styles.xml")!.async("string");
	zip.file("xl/styles.xml", styles.replace(/<cellXfs count="(\d+)">(.*?)<\/cellXfs>/, (_m, n: string, xfs: string) =>
		`<cellXfs count="${Number(n) + 1}">${xfs}<xf xfId="0" borderId="0" fillId="0" fontId="0" numFmtId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs>`));
	const n = (styles.match(/<cellXfs count="(\d+)"/)![1]!);
	const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	zip.file("xl/worksheets/sheet1.xml", sheet.replace(/<c r="B2"( s="\d+")?/, `<c r="B2" s="${n}"`).replace("</sheetData>", `</sheetData>${protection}`));
	return zip.generateAsync({ type: "uint8array" });
}

test("reads a protected sheet: what it allows, and which formats are unlocked", async () => {
	const wb = await readWorkbook(await protectedBudget('<sheetProtection sheet="1" objects="1" scenarios="1" formatColumns="0" insertRows="0"/>'), parseXml);
	const sheet = findSheet(wb, "Budget")!;
	assert.deepEqual([...sheet.protection!.allowed].sort(), ["formatColumns", "insertRows"]);
	assert.equal(wb.styles[sheet.cells.get("B2")!.style ?? 0]!.unlocked, true);
	assert.equal(wb.styles[sheet.cells.get("C2")!.style ?? 0]!.unlocked, undefined);
	const open = findSheet(await readWorkbook(await protectedBudget('<sheetProtection sheet="0"/>'), parseXml), "Budget")!;
	assert.equal(open.protection, undefined, "sheet=0 means not protected");
	const plain = findSheet(await readWorkbook(readFileSync("tests/fixtures/ironcalc-budget.xlsx"), parseXml), "Budget")!;
	assert.equal(plain.protection, undefined);
});

test("objects (comments) are allowed only when the file doesn't protect them", () => {
	assert.ok(readProtection('<sheetProtection sheet="1"/>')!.allowed.has("objects"));
	assert.ok(!readProtection('<sheetProtection sheet="1" objects="1"/>')!.allowed.has("objects"));
	assert.deepEqual([...readProtection('<sheetProtection sheet="true" formatCells="false"/>')!.allowed], ["formatCells", "objects"]);
});

test("empty cells take their row's format, else their column's, else the default", () => {
	const p = readProtection('<worksheet><cols><col min="2" max="3" style="4"/></cols><sheetData><row r="5" s="7" customFormat="1"/><row r="6" s="9"/></sheetData><sheetProtection sheet="1"/></worksheet>')!;
	assert.equal(emptyCellStyle(p, 5, 2), 7);
	assert.equal(emptyCellStyle(p, 6, 2), 4, "a row's s without customFormat doesn't apply");
	assert.equal(emptyCellStyle(p, 1, 1), 0);
});

test("deleting a whole row or column needs every cell in it unlocked", () => {
	const unlocked = (s: number) => s === 1;
	const whole = readProtection('<worksheet><cols><col min="1" max="16384" style="1"/></cols><sheetData/><sheetProtection sheet="1"/></worksheet>')!;
	assert.equal(wholeLineUnlocked(whole, "row", 3, [1, 1], unlocked), true);
	assert.equal(wholeLineUnlocked(whole, "row", 3, [1, 0], unlocked), false, "one locked cell");
	const part = readProtection('<worksheet><cols><col min="1" max="5" style="1"/></cols><sheetData/><sheetProtection sheet="1"/></worksheet>')!;
	assert.equal(wholeLineUnlocked(part, "row", 3, [], unlocked), false, "columns past E are locked");
	assert.equal(wholeLineUnlocked(part, "col", 2, [], unlocked), true);
	assert.equal(wholeLineUnlocked(part, "col", 7, [], unlocked), false);
	const row = readProtection('<worksheet><sheetData><row r="3" s="1" customFormat="1"/></sheetData><sheetProtection sheet="1"/></worksheet>')!;
	assert.equal(wholeLineUnlocked(row, "row", 3, [1], unlocked), true);
	assert.equal(wholeLineUnlocked(row, "col", 2, [], unlocked), false);
});

test("an empty cell put back to the default format stays locked in an unlocked column", async () => {
	const zip = await JSZip.loadAsync(await protectedBudget('<sheetProtection sheet="1"/>'));
	const xml = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	const n = /<c r="B2" s="(\d+)"/.exec(xml)![1]!;
	zip.file("xl/worksheets/sheet1.xml", xml.replace(/<cols>.*?<\/cols>|<cols\/>/s, "").replace(/<sheetData>/, `<cols><col min="8" max="9" style="${n}"/></cols><sheetData>`)
		.replace("</sheetData>", `<row r="900"><c r="H900"/><c r="I900" s="0"/></row></sheetData>`));
	const data = await zip.generateAsync({ type: "uint8array" });
	const sheet = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.equal(sheet.blank?.get("H900"), 0);
	assert.equal(sheet.blank?.get("I900"), 0);
	assert.equal(emptyCellStyle(sheet.protection!, 901, 8), Number(n));
});
