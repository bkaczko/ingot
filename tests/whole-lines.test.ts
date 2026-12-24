// Formatting whole columns and rows, which goes on the column or row itself.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { applyFormat } from "../src/styles";
import { readWorkbook, styleIndex } from "../src/xlsx";
import { MAX_COL, MAX_ROW } from "../src/refs";
import { NS, smallBook } from "./small-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const STYLES = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${["FFFFFF00", "FF00FF00"].map((c) => `<fill><patternFill patternType="solid"><fgColor rgb="${c}"/></patternFill></fill>`).join("")}</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs></styleSheet>`;
const Y = "#ffff00", G = "#00ff00";
const book = (sheet: string) => smallBook({ S: sheet }, { wbRels: [["rId9", "styles", "styles.xml"]], parts: { "xl/styles.xml": STYLES } });
const xml = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("xl/worksheets/sheet1.xml")!.async("string");
/** Each cell as its fill, "+b" when bold, and its borders. */
const looks = async (b: Uint8Array, refs: string[]) => {
	const wb = await readWorkbook(b, parseXml), s = wb.sheets[0]!;
	return refs.map((r) => { const x = wb.styles?.[styleIndex(s, r)]; return `${x?.fill === Y ? "y" : x?.fill === G ? "g" : "-"}${x?.bold ? "+b" : ""}${Object.keys(x?.border ?? {}).map((k) => k[0]).sort().join("")}`; });
};
const columns = (c1: number, c2: number) => ({ r1: 1, c1, r2: MAX_ROW, c2 }), lines = (r1: number, r2: number) => ({ r1, c1: 1, r2, c2: MAX_COL });
const SHEET = '<cols><col min="2" max="4" width="9" style="1"/></cols><sheetData><row r="2"><c r="A2"><v>1</v></c><c r="C2" s="2"><v>2</v></c></row><row r="3" s="2" customFormat="1"><c r="D3" s="1"/></row></sheetData>';

test("whole columns take a format for their empty cells and rows to come, keeping what each had", async () => {
	const b = await applyFormat(await book(SHEET), "S", columns(3, 6), { bold: true }, parseXml, serialize);
	assert.deepEqual(await looks(b, ["A2", "B2", "C2", "D2", "C3", "D3", "B3", "C900", "E900", "G900", "F3"]), ["-", "y", "g+b", "y+b", "g+b", "y+b", "g", "y+b", "-+b", "-", "g+b"]);
	assert.match(await xml(b), /<cols><col min="2" max="2" width="9" style="1"\/><col min="3" max="4" width="9" style="\d+"\/><col min="5" max="6" width="8.7109375" style="\d+"\/><\/cols>/);
	// Off again, and a width of its own stays.
	const off = await applyFormat(b, "S", columns(3, 6), { bold: false }, parseXml, serialize);
	assert.deepEqual(await looks(off, ["C2", "D2", "C3", "E900", "F3"]), ["g", "y", "g", "-", "g"]);
	const none = await applyFormat(await book('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>'), "S", columns(1, 1), { fill: null }, parseXml, serialize);
	assert.deepEqual(await looks(none, ["A1", "A9", "B1"]), ["-", "-", "-"]);
});

test("a border round whole columns goes on their outer edges only", async () => {
	const b = await applyFormat(await book('<sheetData><row r="5"><c r="B5"><v>1</v></c></row></sheetData>'), "S", columns(2, 4), { borders: "outside" }, parseXml, serialize);
	assert.deepEqual(await looks(b, ["B1", "C1", "D1", "B5", "C5", "D5", "B99", "C99", "D99", "E99"]), ["-lt", "-t", "-rt", "-l", "-", "-r", "-l", "-", "-r", "-"]);
	assert.deepEqual(await looks(await applyFormat(await book("<sheetData/>"), "S", columns(2, 2), { borders: "outside" }, parseXml, serialize), ["B1", "B2"]), ["-lrt", "-lr"]);
});

test("whole rows take a format, a column's own cells keeping theirs", async () => {
	const b = await applyFormat(await book(SHEET), "S", lines(2, 4), { bold: true }, parseXml, serialize);
	assert.deepEqual(await looks(b, ["A2", "B2", "C2", "E2", "XFD2", "B3", "D3", "B4", "E4", "B5", "E5"]), ["-+b", "y+b", "g+b", "-+b", "-+b", "g+b", "y+b", "y+b", "-+b", "y", "-"]);
	const off = await applyFormat(b, "S", lines(2, 4), { bold: false }, parseXml, serialize);
	assert.deepEqual(await looks(off, ["A2", "B2", "C2", "E2", "B3", "B4", "E4"]), ["-", "y", "g", "-", "g", "y", "-"]);
	// With no formatted columns, a cleared row is plain.
	const plain = await book('<sheetData><row r="1" s="1" customFormat="1"/></sheetData>');
	assert.deepEqual(await looks(await applyFormat(plain, "S", lines(1, 1), { fill: null }, parseXml, serialize), ["A1", "Z1"]), ["-", "-"]);
});

test("the whole sheet takes a format on its columns, without a cell for each", async () => {
	const b = await applyFormat(await book(SHEET), "S", { r1: 1, c1: 1, r2: MAX_ROW, c2: MAX_COL }, { bold: true, borders: "all" }, parseXml, serialize);
	assert.deepEqual(await looks(b, ["A1", "A2", "B2", "C2", "F3", "D3", "XFD900"]), ["-+bblrt", "-+bblrt", "y+bblrt", "g+bblrt", "g+bblrt", "y+bblrt", "-+bblrt"]);
	assert.ok((await xml(b)).length < 3000);
	// Many formatted columns: a row still takes the format most of them have.
	const wide = await applyFormat(b, "S", lines(9, 9), { italic: true }, parseXml, serialize);
	assert.deepEqual(await looks(wide, ["A9", "C9", "E9"]), ["-+bblrt", "y+bblrt", "-+bblrt"]);
	assert.ok((await xml(wide)).length < 3000);
});
