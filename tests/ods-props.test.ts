import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { odsToXlsx } from "../src/ods";
import { OdsSaveError, odfPlace, saveOds } from "../src/ods-write";
import { Workbook, readWorkbook } from "../src/xlsx";
import { setHyperlink, setTabColor } from "../src/sheet-props";
import { setOutline } from "../src/styles";
import { changeName } from "../src/rules";
import { saveFilter } from "../src/filter";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
// Made by LibreOffice: sheet S (green tab, links in A1 and A2, rows 5–7 grouped with 6 two deep, columns C:D
// grouped and collapsed, names Rate and Twice) and sheet "T 2".
const fixture = new Uint8Array(readFileSync("tests/fixtures/libreoffice-props.ods"));

const plain = (v: unknown) => JSON.parse(JSON.stringify(v, (_k, x) => (x instanceof Map || x instanceof Set ? [...x] : x)));
const content = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("content.xml")!.async("string");
const reread = async (b: Uint8Array): Promise<Workbook> => readWorkbook(await odsToXlsx(b, parseXml), parseXml);

test(".ods: reads LibreOffice's tab colour, links, groups and names", async () => {
	const wb = await reread(fixture);
	const s = wb.sheets[0]!;
	assert.equal(s.tabColor, "#00b050");
	assert.deepEqual(plain(s.hyperlinks), [["A1", { url: "https://example.com/a%20b" }], ["A2", { location: "'T 2'!B3" }]]);
	assert.deepEqual(plain(s.outline), { rows: [[5, 1], [6, 2], [7, 1]], cols: [[3, 1], [4, 1]], collapsedRows: [], collapsedCols: [5] });
	assert.deepEqual(plain(s.hiddenCols), [3, 4]);
	assert.equal(wb.sheets[1]!.tabColor, undefined);
	assert.deepEqual(plain(wb.names), [{ name: "Rate", formula: "S!$A$4" }, { name: "Twice", formula: "S!$A$4*2" }]);
});

test(".ods: a hidden column keeps its width for when it's shown again", async () => {
	let x = await odsToXlsx(fixture, parseXml);
	x = await setOutline(x, "S", "col", { show: [3, 4], summary: 5, collapsed: false }, parseXml, serialize);
	const out = await saveOds(fixture, x, parseXml, serialize);
	const s = (await reread(out)).sheets[0]!;
	assert.deepEqual(plain(s.hiddenCols ?? []), []);
	assert.equal(s.widths?.get(3), s.widths?.get(1));
	assert.doesNotMatch(await content(out), /table:display="false"/);
});

test(".ods: saves tab colours, links and groups as LibreOffice does", async () => {
	let x = await odsToXlsx(fixture, parseXml);
	x = await setTabColor(x, "T 2", "#ff0000", parseXml, serialize);
	x = await setTabColor(x, "S", null, parseXml, serialize);
	x = await setHyperlink(x, "S", "A1", { url: "https://ingot.test/x" }, parseXml, serialize);
	x = await setHyperlink(x, "S", "A2", { location: "'T 2'!C5" }, parseXml, serialize);
	x = await setOutline(x, "S", "row", { lines: [8, 9], by: 1 }, parseXml, serialize);
	x = await setOutline(x, "S", "row", { lines: [5], by: -1 }, parseXml, serialize);
	x = await setOutline(x, "S", "row", { hide: [6, 7, 8, 9], summary: 10, collapsed: true }, parseXml, serialize);
	const want = await readWorkbook(x, parseXml);
	const out = await saveOds(fixture, x, parseXml, serialize);
	const got = await reread(out);
	for (const k of ["tabColor", "hyperlinks", "outline", "hiddenRows"] as const) {
		for (const i of [0, 1]) assert.deepEqual(plain(got.sheets[i]![k] ?? null), plain(want.sheets[i]![k] ?? null), `${k} of sheet ${i}`);
	}
	const xml = await content(out);
	assert.match(xml, /table:tab-color="#ff0000"/);
	assert.doesNotMatch(xml, /#00b050/);
	assert.match(xml, /<text:a xlink:href="https:\/\/ingot\.test\/x" xlink:type="simple">site<\/text:a>/);
	assert.match(xml, /<text:a xlink:href="#'T 2'\.C5" xlink:type="simple">jump<\/text:a>/);
	assert.match(xml, /<table:table-row-group table:display="false"><table:table-row-group>/);
	// Saving again with nothing changed changes nothing.
	assert.equal(await saveOds(out, await odsToXlsx(out, parseXml), parseXml, serialize), out);
});

test(".ods: a link on a number isn't saved (LibreOffice keeps links only on text)", async () => {
	const x = await setHyperlink(await odsToXlsx(fixture, parseXml), "S", "A4", { url: "https://ingot.test" }, parseXml, serialize);
	await assert.rejects(saveOds(fixture, x, parseXml, serialize), (e: Error) => e instanceof OdsSaveError && /links on numbers/.test(e.message));
});

test(".ods: a top or bottom filter", async () => {
	let x = await odsToXlsx(fixture, parseXml);
	const wb = await readWorkbook(x, parseXml);
	x = await saveFilter(x, wb.sheets[0]!, { range: { r1: 3, c1: 1, r2: 9, c2: 1 }, columns: new Map() }, { add: true, columns: new Map([[1, { top10: { top: false, percent: false, val: 2 } }]]) }, parseXml, serialize);
	const out = await saveOds(fixture, x, parseXml, serialize);
	assert.match(await content(out), /table:operator="bottom values"/);
	const got = (await reread(out)).sheets[0]!;
	assert.deepEqual(plain(got.autoFilters![0]!.columns), [[1, { top10: { top: false, percent: false, val: 2 } }]]);
	assert.deepEqual(plain(got.hiddenRows), [6, 7, 8, 9]);
});

test(".ods: names added, changed and deleted, the workbook's and a sheet's", async () => {
	let x = await odsToXlsx(fixture, parseXml);
	x = await changeName(x, { next: { name: "Tax", formula: "S!$A$5:$A$6" } }, parseXml, serialize);
	x = await changeName(x, { next: { name: "Local", scope: "T 2", formula: "'T 2'!$B$3*3" } }, parseXml, serialize);
	x = await changeName(x, { old: { name: "Rate" }, next: { name: "Rate", formula: "S!$A$7" } }, parseXml, serialize);
	x = await changeName(x, { old: { name: "Twice" } }, parseXml, serialize);
	const out = await saveOds(fixture, x, parseXml, serialize);
	const key = (n: { name: string }) => n.name;
	assert.deepEqual(plain((await reread(out)).names.sort((a, b) => key(a).localeCompare(key(b)))), [
		{ name: "Local", scope: 1, formula: "'T 2'!$B$3*3" }, { name: "Rate", formula: "S!$A$7" }, { name: "Tax", formula: "S!$A$5:$A$6" },
	]);
	const xml = await content(out);
	assert.match(xml, /<table:named-range table:name="Tax" table:base-cell-address="\$S\.\$A\$1" table:cell-range-address="\$S\.\$A\$5:\$S\.\$A\$6"\/>/);
	assert.doesNotMatch(xml, /Twice/);
	// In a different order, the same names: nothing to save.
	assert.equal(await saveOds(out, await odsToXlsx(out, parseXml), parseXml, serialize), out);
	await assert.rejects(saveOds(fixture, await changeName(await odsToXlsx(fixture, parseXml), { next: { name: "Note", formula: "S!$A$1", comment: "hi" } }, parseXml, serialize), parseXml, serialize), OdsSaveError);
});

test("odfPlace: Excel's place in the workbook as an .ods link's", () => {
	assert.equal(odfPlace("'T 2'!B3"), "'T 2'.B3");
	assert.equal(odfPlace("Sheet1!a1:b2"), "Sheet1.A1:Sheet1.B2");
	assert.equal(odfPlace("Rate"), "Rate");
	assert.equal(odfPlace("Data_1!A1", new Map([["data_1", "Data/1"]])), "'Data/1'.A1");
});

test(".ods: a link to a place on a sheet follows the sheet when it's renamed", async () => {
	const { changeSheets } = await import("../src/sheets");
	const x = await changeSheets(await odsToXlsx(fixture, parseXml), { kind: "rename", sheet: "T 2", name: "Totals" }, parseXml, serialize);
	const out = await saveOds(fixture, x, parseXml, serialize);
	assert.match(await content(out), /xlink:href="#Totals\.B3"/);
	assert.deepEqual(plain((await reread(out)).sheets[0]!.hyperlinks), [["A1", { url: "https://example.com/a%20b" }], ["A2", { location: "Totals!B3" }]]);
});
