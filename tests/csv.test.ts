import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { shiftStructure } from "../src/structure";
import { csvSheetName, csvToXlsx, decodeCsv, encodeCsv, parseCsv, sniff, workbookToCsv } from "../src/csv";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

const load = async (text: string, ext = "csv") => {
	const d = sniff(text, ext);
	const bytes = await csvToXlsx(parseCsv(text, d.delimiter), "Data");
	return { d, bytes, wb: await readWorkbook(bytes, parseXml) };
};

test("works out the delimiter, line endings and byte order mark", () => {
	assert.deepEqual(sniff("a,b\n1,2\n", "csv"), { delimiter: ",", newline: "\n", bom: false, trailingNewline: true });
	assert.deepEqual(sniff("﻿a;b\r\n1,5;2\r\n3;4", "csv"), { delimiter: ";", newline: "\r\n", bom: true, trailingNewline: false });
	assert.equal(sniff("a\tb\n1\t2", "tsv").delimiter, "\t");
	assert.equal(sniff("name,\"x;y\"\nb,c\n", "csv").delimiter, ",", "delimiters inside quotes don't count");
});

test("parses quoted fields with delimiters, quotes and line breaks", () => {
	assert.deepEqual(parseCsv("a,\"b,c\",\"say \"\"hi\"\"\"\n\"two\nlines\",,x\r\n", ","), [["a", "b,c", "say \"hi\""], ["two\nlines", "", "x"]]);
	assert.deepEqual(parseCsv("", ","), []);
	assert.deepEqual(parseCsv("only", ","), [["only"]]);
});

test("reads numbers only where nothing is lost, and writes the file back as it was", async () => {
	const text = "﻿Item,Amount,Code,Note\r\nRent,1500,007,\"Paid, on time\"\r\nFood,12.50,1e5,\"He said \"\"ok\"\"\"\r\nBig,12345678901234567890,-0.5,  spaced  \r\n";
	const { d, wb } = await load(text);
	const s = wb.sheets[0]!;
	assert.equal(s.cells.get("B2")?.value, 1500);
	assert.equal(s.cells.get("B3")?.value, 12.5);
	assert.equal(s.cells.get("B3")?.text, "12.50", "shown with its decimals");
	assert.equal(s.cells.get("C2")?.value, "007", "leading zeros make it text");
	assert.equal(s.cells.get("C3")?.value, "1e5");
	assert.equal(s.cells.get("B4")?.value, "12345678901234567890", "too many digits for a number");
	assert.equal(s.cells.get("C4")?.value, -0.5);
	assert.equal(workbookToCsv(wb, d), text);
});

test("saves an edit as CSV, changing only that cell", async () => {
	const text = "a,b\n1,2.50\n3,4\n";
	const { d, bytes } = await load(text);
	const after = await applyEdits(bytes, [{ sheet: "Data", ref: "A3", value: 30 }, { sheet: "Data", ref: "C1", value: "new, text" }], parseXml, serialize);
	assert.equal(workbookToCsv(await readWorkbook(after, parseXml), d), "a,b,\"new, text\"\n1,2.50,\n30,4,\n");
});

test("keeps formulas as typed, with their results", async () => {
	const d = sniff("x\n", "csv");
	const bytes = await csvToXlsx(parseCsv("1\n2\n=SUM(A1:A2)\n\"=XLOOKUP(1,A1:A2,A1:A2)\"\n", ","), "Data", new Map([["A3", { value: 3, isError: false }]]));
	const wb = await readWorkbook(bytes, parseXml);
	assert.equal(wb.sheets[0]!.cells.get("A3")?.value, 3);
	assert.equal(wb.sheets[0]!.cells.get("A4")?.formula, "_xlfn.XLOOKUP(1,A1:A2,A1:A2)");
	assert.equal(workbookToCsv(wb, d), "1\n2\n=SUM(A1:A2)\n\"=XLOOKUP(1,A1:A2,A1:A2)\"\n");
});

test("inserting a row moves the rows below and their formulas", async () => {
	const { d, bytes } = await load("1\n2\n=SUM(A1:A2)\n");
	const after = await shiftStructure(bytes, { sheet: "Data", axis: "row", at: 2, count: 1 }, parseXml, serialize);
	assert.equal(workbookToCsv(await readWorkbook(after, parseXml), d), "1\n\n2\n=SUM(A1:A3)\n");
});

test("tab-separated files and sheet names", async () => {
	const text = "a\tb\n1\t\"x\ty\"\n";
	const { d, wb } = await load(text, "tsv");
	assert.equal(workbookToCsv(wb, d), text);
	assert.equal(csvSheetName("Q1 [draft]: costs?"), "Q1 _draft__ costs_");
	assert.equal(csvSheetName("a".repeat(40)).length, 31);
});

test("keeps the byte order mark, and reads and writes Windows-1252 files", () => {
	const utf8 = new Uint8Array([0xef, 0xbb, 0xbf, 0x61, 0x2c, 0xc3, 0xa9]);
	const a = decodeCsv(utf8);
	assert.deepEqual(a, { text: "\uFEFFa,é", encoding: "utf-8" });
	assert.deepEqual(encodeCsv(a.text, a.encoding), utf8);
	const cp = new Uint8Array([0x43, 0x61, 0x66, 0xe9, 0x2c, 0x80, 0x35, 0x2c, 0x93, 0x71, 0x94]);
	const b = decodeCsv(cp);
	assert.deepEqual(b, { text: "Café,€5,\u201Cq\u201D", encoding: "windows-1252" });
	assert.deepEqual(encodeCsv(b.text, b.encoding), cp);
	assert.throws(() => encodeCsv("日本", "windows-1252"), /can't be saved/);
});
