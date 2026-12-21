import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { linkFileName, linkPath, linkUses, resolveLink, updateLinks } from "../src/link-update";
import { readWorkbook } from "../src/xlsx";
import { Calculator } from "../src/calc";
import { applyEdits } from "../src/xlsx-write";
import { linkedBook, linkingBook } from "./link-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (bytes: Uint8Array, name: string) => (await JSZip.loadAsync(bytes)).file(name)!.async("string");

/** The workbook with its formulas' results worked out again, as Update links saves it. */
async function recalculated(bytes: Uint8Array): Promise<Uint8Array> {
	const wb = await readWorkbook(bytes, parseXml);
	const calc = new Calculator(wb);
	const edits = wb.sheets.flatMap((s) => [...s.cells].filter(([, c]) => c.formula).map(([ref, c]) => ({ sheet: s.name, ref, value: calc.value(s.name, ref), resultOnly: true, was: c.value })))
		.filter((e) => e.value !== e.was).map(({ was: _, ...e }) => e);
	calc.free();
	return edits.length ? applyEdits(bytes, edits, parseXml, serialize) : bytes;
}

test("a link's target is found in the vault by its path from the workbook, then by its name", () => {
	const files = ["Reports/A.xlsx", "Data/B.xlsx", "Old/B.xlsx", "Inbox/C.xlsx"];
	// Relative to the workbook's folder.
	assert.deepEqual(resolveLink("../Data/B.xlsx", "Reports/A.xlsx", files), ["Data/B.xlsx"]);
	assert.deepEqual(resolveLink("..\\Old\\B.xlsx", "Reports/A.xlsx", files), ["Old/B.xlsx"]);
	// Elsewhere, by name: one file has it.
	assert.deepEqual(resolveLink("file:///C:\\Work\\C.xlsx", "Reports/A.xlsx", files), ["Inbox/C.xlsx"]);
	assert.deepEqual(resolveLink("https://example.sharepoint.com/Shared%20Documents/C.xlsx", "Reports/A.xlsx", files), ["Inbox/C.xlsx"]);
	// Two files have the name: the user picks, unless the link's folders tell them apart.
	assert.deepEqual(resolveLink("file:///C:\\Work\\B.xlsx", "Reports/A.xlsx", files), ["Data/B.xlsx", "Old/B.xlsx"]);
	assert.deepEqual(resolveLink("file:///C:\\Work\\Old\\B.xlsx", "Reports/A.xlsx", files), ["Old/B.xlsx"]);
	// Not in the vault.
	assert.deepEqual(resolveLink("Missing.xlsx", "Reports/A.xlsx", files), []);
	assert.equal(linkFileName("file:///C:\\My%20Files\\Budget%202025.xlsx"), "Budget 2025.xlsx");
	assert.equal(linkPath("file:///\\\\server\\share\\B.xlsx"), "/server/share/B.xlsx");
});

test("finds the linked cells and names formulas use", async () => {
	const wb = await readWorkbook(await linkingBook("B.xlsx"), parseXml);
	assert.equal(wb.links?.[0]?.target, "B.xlsx");
	const use = linkUses(wb).get(1)!;
	assert.deepEqual(use.ranges.get("data"), [
		{ r1: 2, r2: 2, c1: 2, c2: 2 }, { r1: 2, r2: 4, c1: 2, c2: 2 }, { r1: 5, r2: 5, c1: 3, c2: 3 }, { r1: 6, r2: 6, c1: 2, c2: 2 },
	]);
	assert.deepEqual([...use.names], ["rate"]);
	const other = { ...wb, sheets: [{ ...wb.sheets[0]!, cells: new Map([["A1", { value: 0, text: "", formula: "SUM('[2]My Sheet'!A:A)+[2]Data!Total" }]]) }], names: [] };
	const two = linkUses(other).get(2)!;
	assert.deepEqual(two.ranges.get("my sheet"), [{ r1: 1, r2: 1048576, c1: 1, c2: 1 }]);
	assert.deepEqual([...two.names], ["data!total"]);
});

test("Update links reads the linked workbook's saved values and formulas follow them", async () => {
	const before = await linkingBook("B.xlsx");
	const source = await readWorkbook(await linkedBook(), parseXml);
	const { bytes, report } = await updateLinks(before, [source], parseXml, serialize);
	// B2, E1 and B6 changed and C5 is new (a cell formulas now use, which Excel hadn't kept).
	assert.deepEqual(report, { updated: 1, changed: 4, missingSheets: [] });
	const link = (await readWorkbook(bytes, parseXml)).links![0]!;
	assert.deepEqual(new Map(link.sheets[0]!.cells), new Map<string, unknown>([["E1", 2], ["B2", 11], ["B3", 20], ["B4", 30], ["C5", "new"], ["B6", 61]]));
	assert.equal(link.target, "B.xlsx");
	const xml = await part(bytes, "xl/externalLinks/externalLink1.xml");
	assert.match(xml, /<row r="5"><cell r="C5" t="str"><v>new<\/v><\/cell><\/row><row r="6">/);
	assert.match(xml, /<sheetNames>.*<\/sheetNames><definedNames>.*<\/definedNames><sheetDataSet>/);
	// The link to B is kept, so Excel still lists it.
	assert.match(await part(bytes, "xl/externalLinks/_rels/externalLink1.xml.rels"), /Target="B.xlsx" TargetMode="External"/);

	const after = await readWorkbook(await recalculated(bytes), parseXml);
	const report2 = after.sheets[0]!;
	assert.deepEqual(["A1", "A2", "A3", "A4", "A5", "A6"].map((r) => report2.cells.get(r)?.value), [11, 61, 4, "new", 61, 122]);
	// Up to date: nothing changes.
	const again = await updateLinks(bytes, [source], parseXml, serialize);
	assert.equal(again.report.changed, 0);
	assert.equal(again.bytes, bytes);
});

test("a workbook not found, and a sheet it no longer has, keep the values Excel saved", async () => {
	const before = await linkingBook("B.xlsx");
	const missing = await updateLinks(before, [null], parseXml, serialize);
	assert.equal(missing.bytes, before);
	assert.equal(missing.report.updated, 0);
	const renamed = await readWorkbook(await linkedBook(), parseXml);
	renamed.sheets[0]!.name = "March";
	const r = await updateLinks(before, [renamed], parseXml, serialize);
	assert.deepEqual(r.report.missingSheets, [{ link: 1, sheet: "Data" }]);
	assert.equal(r.report.changed, 0);
	assert.deepEqual(new Map((await readWorkbook(r.bytes, parseXml)).links![0]!.sheets[0]!.cells).get("B2"), 10);
});

test("a sheet Excel couldn't read last time is read again: refreshError goes", async () => {
	const zip = await JSZip.loadAsync(await linkingBook("B.xlsx"));
	const name = "xl/externalLinks/externalLink1.xml";
	zip.file(name, (await zip.file(name)!.async("string")).replace(/<sheetData sheetId="0">.*<\/sheetData>/, '<sheetData sheetId="0" refreshError="1"/>'));
	const before = await zip.generateAsync({ type: "uint8array" });
	assert.equal((await readWorkbook(before, parseXml)).links![0]!.sheets[0]!.cells.length, 0);
	const { bytes } = await updateLinks(before, [await readWorkbook(await linkedBook(), parseXml)], parseXml, serialize);
	const xml = await part(bytes, name);
	assert.doesNotMatch(xml, /refreshError/);
	assert.deepEqual(new Map((await readWorkbook(bytes, parseXml)).links![0]!.sheets[0]!.cells).get("B2"), 11);
});

test("Formulas over updated links work out as value() reads them, as the editor recalculates them", async () => {
	const { bytes } = await updateLinks(await linkingBook("B.xlsx"), [await readWorkbook(await linkedBook(), parseXml)], parseXml, serialize);
	const wb = await readWorkbook(bytes, parseXml);
	const calc = new Calculator(wb);
	const s = wb.sheets[0]!.name.replace(/'/g, "''");
	assert.deepEqual(calc.evaluate([`'${s}'!A2`, `'${s}'!A5`]), [61, 61]);
	calc.free();
});
