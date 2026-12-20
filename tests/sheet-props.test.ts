import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { odsToXlsx } from "../src/ods";
import { saveOds } from "../src/ods-write";
import { unprotectSheet } from "../src/styles";
import { sheetPasswordMatches } from "../src/protection";
import { LinkError, protectSheet, setHyperlink, setTabColor } from "../src/sheet-props";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (bytes: Uint8Array, name: string) => (await JSZip.loadAsync(bytes)).file(name)!.async("string");

test("Protect sheet: a password kept as Excel keeps it, and as LibreOffice does in an .ods file", async () => {
	const open = await unprotectSheet(readFileSync("tests/fixtures/libreoffice-protected.xlsx"), "S", parseXml, serialize);
	const xlsx = await protectSheet(open, "S", "Pässw0rd", false, parseXml, serialize);
	const p = findSheet(await readWorkbook(xlsx, parseXml), "S")!.protection!;
	assert.deepEqual([p.password.kind, sheetPasswordMatches(p.password, "Pässw0rd"), sheetPasswordMatches(p.password, "pässw0rd")], ["hashed", true, false]);
	assert.equal(p.allowed.size, 0, "only selecting cells, as Excel's defaults");
	assert.match(await part(xlsx, "xl/worksheets/sheet1.xml"), /<\/sheetData><sheetProtection algorithmName="SHA-512" hashValue="[^"]+" saltValue="[^"]+" spinCount="100000" sheet="1" objects="1" scenarios="1"\/>/);
	// Excel's algorithm (MS-OFFCRYPTO 2.4.2.4: SHA-512 of salt + UTF-16 password, spun with a 32-bit counter), worked out
	// with Node's own SHA-512; LibreOffice unprotects a sheet Ingot protected this way with the right password only.
	const { newPasswordAttrs } = await import("../src/protection");
	const salt = Uint8Array.from(atob("8hYVvsJ3KbyaYQ1M+uw/9Q=="), (c) => c.charCodeAt(0));
	assert.equal(newPasswordAttrs("password", false, salt).hashValue, "MvBp6NYOTwHspQLAnaQ3rLsKjpv1Mj84K01UdBxAjzh6a6bOFNANYSPk2Ql9hbHb4KdzjUE46210hrjBZhHZ3w==");
	const none = findSheet(await readWorkbook(await protectSheet(open, "S", "", false, parseXml, serialize), parseXml), "S")!.protection!;
	assert.equal(none.password.kind, "none");

	// .ods: LibreOffice's own file has S protected with "Sécret1"; taking that away and protecting it again gives its hash.
	const ods = readFileSync("tests/fixtures/libreoffice-protected.ods");
	const bare = await saveOds(ods, await unprotectSheet(await odsToXlsx(ods, parseXml), "S", parseXml, serialize), parseXml, serialize);
	const again = await saveOds(bare, await protectSheet(await odsToXlsx(bare, parseXml), "S", "Sécret1", true, parseXml, serialize), parseXml, serialize);
	const table = /<table:table table:name="S"[^>]*>(<loext:table-protection[^>]*>)?/.exec(await part(again, "content.xml"))!;
	assert.match(table[0], /table:protected="true"/);
	assert.match(table[0], /table:protection-key="VasswMLxJv\/oxH9wPmN7h9ptL14="/);
	assert.match(table[0], /protection-key-digest-algorithm="http:\/\/www.w3.org\/2000\/09\/xmldsig#sha1"/);
	assert.ok(table[1], "LibreOffice's select-cells settings");
	const back = findSheet(await readWorkbook(await odsToXlsx(again, parseXml), parseXml), "S")!.protection!;
	assert.equal(sheetPasswordMatches(back.password, "Sécret1"), true);
});

test("Tab color: set, read back as CSS, changed and taken away", async () => {
	const xlsx = readFileSync("tests/fixtures/libreoffice-protected.xlsx");
	const red = await setTabColor(xlsx, "S", "C00000", parseXml, serialize);
	assert.equal(findSheet(await readWorkbook(red, parseXml), "S")!.tabColor, "#c00000");
	assert.match(await part(red, "xl/worksheets/sheet1.xml"), /<worksheet[^>]*><sheetPr[^>]*><tabColor rgb="FFC00000"\/>/);
	const blue = await setTabColor(red, "S", "4472C4", parseXml, serialize);
	assert.equal((await part(blue, "xl/worksheets/sheet1.xml")).match(/<tabColor/g)!.length, 1);
	const plain = await setTabColor(blue, "S", null, parseXml, serialize);
	assert.equal(findSheet(await readWorkbook(plain, parseXml), "S")!.tabColor, undefined);
	assert.doesNotMatch(await part(plain, "xl/worksheets/sheet1.xml"), /tabColor/);
	// Theme colours, as Excel's palette writes them, are read too.
	const { readTabColor, themeColors } = await import("../src/styles");
	assert.equal(readTabColor('<worksheet><sheetPr><tabColor theme="4" tint="0.39997558519241921"/></sheetPr><sheetData/></worksheet>', themeColors(null), parseXml), "#8faadc");
});

test("Insert link: a web address or a place in the workbook, replaced and removed with its relationship", async () => {
	const xlsx = readFileSync("tests/fixtures/libreoffice-protected.xlsx");
	let bytes = await setHyperlink(xlsx, "S", "A1", { url: "https://example.com/a?b=1&c=2" }, parseXml, serialize);
	bytes = await setHyperlink(bytes, "S", "$b$2", { location: "'Open'!A1" }, parseXml, serialize);
	let s = findSheet(await readWorkbook(bytes, parseXml), "S")!;
	assert.deepEqual(s.hyperlinks?.get("A1"), { url: "https://example.com/a?b=1&c=2" });
	assert.deepEqual(s.hyperlinks?.get("B2"), { location: "'Open'!A1" });
	bytes = await setHyperlink(bytes, "S", "A1", { url: "https://example.org" }, parseXml, serialize);
	const rels = await part(bytes, "xl/worksheets/_rels/sheet1.xml.rels");
	assert.equal(rels.match(/\/hyperlink"/g)!.length, 1, "the old address went with its link");
	assert.match(rels, /Target="https:\/\/example.org" TargetMode="External"/);
	bytes = await setHyperlink(await setHyperlink(bytes, "S", "A1", null, parseXml, serialize), "S", "B2", null, parseXml, serialize);
	s = findSheet(await readWorkbook(bytes, parseXml), "S")!;
	assert.equal(s.hyperlinks, undefined);
	assert.doesNotMatch(await part(bytes, "xl/worksheets/sheet1.xml"), /hyperlinks/);
	assert.doesNotMatch((await part(bytes, "xl/worksheets/_rels/sheet1.xml.rels").catch(() => "")) ?? "", /hyperlink"/);
	// A link over several cells can't be changed from one of them.
	const wide = await setHyperlink(xlsx, "S", "A1", { location: "S!C3" }, parseXml, serialize);
	const widened = (await JSZip.loadAsync(wide));
	widened.file("xl/worksheets/sheet1.xml", (await widened.file("xl/worksheets/sheet1.xml")!.async("string")).replace('<hyperlink ref="A1"', '<hyperlink ref="A1:B2"'));
	await assert.rejects(setHyperlink(await widened.generateAsync({ type: "uint8array" }), "S", "B2", null, parseXml, serialize), LinkError);
});

test("Insert link: what's typed as the address", async () => {
	const { linkTarget } = await import("../src/sheet-props");
	const sheets = ["Data", "My Sheet", "Q1 2024", "it's"];
	assert.deepEqual(linkTarget("https://example.com", sheets, "Data"), { url: "https://example.com" });
	assert.deepEqual(linkTarget("www.example.com", sheets, "Data"), { url: "https://www.example.com" });
	assert.deepEqual(linkTarget("me@example.com", sheets, "Data"), { url: "mailto:me@example.com" });
	assert.deepEqual(linkTarget("b4", sheets, "Data"), { location: "Data!B4" });
	assert.deepEqual(linkTarget("'my sheet'!$A$1:B2", sheets, "Data"), { location: "'My Sheet'!A1:B2" });
	assert.deepEqual(linkTarget("#Q1 2024!C3", sheets, "Data"), { location: "'Q1 2024'!C3" });
	assert.deepEqual(linkTarget("'it''s'!A1", sheets, "Data"), { location: "'it''s'!A1" });
	assert.deepEqual(linkTarget("Budget 2025.xlsx", sheets, "Data"), { url: "Budget%202025.xlsx" });
	assert.deepEqual(linkTarget("google.com", sheets, "Data"), { url: "https://google.com" });
	assert.deepEqual(linkTarget("docs.example.org/a/b?c=1", sheets, "Data"), { url: "https://docs.example.org/a/b?c=1" });
	assert.deepEqual(linkTarget("notes.md", sheets, "Data"), { url: "notes.md" });
	assert.equal(linkTarget("Nope!A1", sheets, "Data"), null);
	assert.equal(linkTarget("hello there", sheets, "Data"), null);
});

test("Paste special › Formats changes only the cells' formats, and Values keeps an error as an error", async () => {
	const { setCellStyles } = await import("../src/sheet-props");
	const { applyEdits } = await import("../src/xlsx-write");
	const xlsx = readFileSync("tests/fixtures/libreoffice-protected.xlsx");
	const before = await part(xlsx, "xl/worksheets/sheet1.xml");
	const cells = [...before.matchAll(/<c r="([A-Z]+\d+)"[^>]*>(.*?)<\/c>/g)].map((m) => [m[1], m[2]]);
	const [ref, inner] = cells[0]!;
	const styled = await setCellStyles(xlsx, "S", new Map([[ref!, 1], ["Z50", 1]]), parseXml, serialize);
	const after = await part(styled, "xl/worksheets/sheet1.xml");
	assert.match(after, new RegExp(`<c r="${ref}"[^>]*s="1"[^>]*>${inner!.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}</c>`), "same contents, new format");
	assert.match(after, /<row r="50"[^>]*><c r="Z50" s="1"\/><\/row>/);
	const err = await applyEdits(xlsx, [{ sheet: "S", ref: "D9", value: "#DIV/0!", error: true }, { sheet: "S", ref: "D10", value: "#DIV/0!" }], parseXml, serialize);
	const x = await part(err, "xl/worksheets/sheet1.xml");
	assert.match(x, /<c r="D9" t="e"><v>#DIV\/0!<\/v><\/c>/);
	assert.match(x, /<c r="D10" t="inlineStr">/);
});
