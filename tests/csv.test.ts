import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { shiftStructure } from "../src/structure";
import { csvSheetName, csvToXlsx, csvWidths, decodeCsv, encodeCsv, parseCsv, saveCsv, shiftShort, sniff, withoutAdded, workbookToCsv } from "../src/csv";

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
	assert.deepEqual(parseCsv("a\n\"\"", ","), [["a"], [""]]);
	assert.deepEqual(parseCsv("a\n", ","), [["a"]]);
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

/** Saves edits to a CSV text, as Ingot does. */
async function edited(text: string, edits: Parameters<typeof applyEdits>[1]): Promise<string> {
	const { d, bytes } = await load(text);
	const after = await applyEdits(bytes, edits.map((e) => ({ style: 0, ...e })), parseXml, serialize);
	return workbookToCsv(await readWorkbook(after, parseXml), d, await csvWidths(after, parseXml));
}

test("an edit keeps every other row's columns", async () => {
	const edit = (value: string | number | null, ref = "A2") => [{ sheet: "Data", ref, value }];
	assert.equal(await edited("a,b,,\n1,2,,\n", edit(9)), "a,b,,\n9,2,,\n");
	assert.equal(await edited("# exported\n1,2,3\n\nx,,\n", edit(9)), "# exported\n9,2,3\n\nx,,\n");
	assert.equal(await edited("a,b,c\n1,2,3\n", [...edit(null, "C1"), ...edit(null, "C2")]), "a,b\n1,2\n", "a column emptied here is gone, as it always was");
	// Typing far out pads the way there; clearing it takes the padding away, though not what the file had itself.
	for (const [text, ref, at] of [["a,b\n1,2\n", "A8"], ["a,b\n1,2\n", "D1"], ["# exported\n1,2,3\n", "F1"], ["a,b\n\n1,2\n", "B2"], ["a,b,,\n1,2,,\n,,,\n", "F9"], ["a,b\n1,2\n3,4\n", "A3", "B3"]]) {
		const own = await csvWidths((await load(text!)).bytes, parseXml);
		const padded = at ? await edited(text!, edit(null, ref)) : await edited(text!, edit("x", ref));
		const { d, bytes } = await load(padded);
		const after = await applyEdits(bytes, [{ sheet: "Data", ref: at ?? ref!, value: null, style: 0 }], parseXml, serialize);
		assert.equal(workbookToCsv(await readWorkbook(after, parseXml), d, withoutAdded(await csvWidths(after, parseXml), own)), at ? "a,b\n1,2\n" : text);
	}
	const typed = await edited("a,b\n1,2\n", edit("x", "D8"));
	assert.equal((await edited("a,b\n1,2\n", [...edit("x", "D8"), ...edit(null, "D8")])), "a,b\n1,2\n", "typed and cleared leaves no blank rows");
	assert.match(typed, /,x\n$/);
	assert.equal(await edited("a,b\n1\n", edit("x", "B2")), "a,b\n1,x\n");
	assert.equal(await edited("a,b\n1,2\n", edit("x", "A4")), "a,b\n1,2\n,\nx,\n", "new rows are as wide as the rest");
	assert.equal(await edited("a,\"one\r\ntwo\"\r\n1,2\r\n", edit(9)), "a,\"one\r\ntwo\"\r\n9,2\r\n");
	assert.equal(await edited("_x000B_,a\u000Bb\n1,2\n", edit(9)), "_x000B_,a\u000Bb\n9,2\n");
	assert.equal(await edited("1.50,2.5\n1,2.123\n", edit("1.50")), "1.50,2.5\n1.50,2.123\n");
});

test("columns inserted and deleted take the empty ones with them", async () => {
	const { d, bytes } = await load("a,b,,\n1\n");
	const out = async (shift: Parameters<typeof shiftStructure>[1]) => {
		const after = await shiftStructure(bytes, shift, parseXml, serialize);
		return workbookToCsv(await readWorkbook(after, parseXml), d, await csvWidths(after, parseXml));
	};
	assert.equal(await out({ sheet: "Data", axis: "col", at: 1, count: 1 }), ",a,b,,\n,1\n");
	assert.equal(await out({ sheet: "Data", axis: "col", at: 4, count: -1 }), "a,b,\n1\n");
	assert.equal(await out({ sheet: "Data", axis: "row", at: 1, count: -1 }), "1\n");
});

test("rows shorter than the rest stay short when columns come and go", () => {
	const short = new Map([[2, 1], [3, 4]]);
	const after = (at: number, count: number) => [...shiftShort(short, { sheet: "Data", axis: "col", at, count }).values()];
	assert.deepEqual(after(2, -1), [1, 3]);
	assert.deepEqual(after(1, -2), [0, 2]);
	assert.deepEqual(after(4, -5), [1, 3]);
	assert.deepEqual(after(5, -1), [1, 4]);
	assert.deepEqual(after(2, 2), [1, 6]);
	assert.deepEqual(after(1, 1), [2, 5]);
});

test("a file cut down to one column is read back as one", async () => {
	const { wb } = await load("a\n\"x,y\"\n1\n");
	const text = saveCsv(wb, sniff("a;b\n", "csv"), "csv");
	assert.equal(text, "a\n\"x,y\"\n1\n");
	assert.equal(saveCsv((await load("a;b\nx,y;2\n")).wb, sniff("a;b\n", "csv"), "csv"), "a;b\nx,y;2\n", "no quotes where they aren't needed");
	const short = await load("a,\n1,3\n\"x,y\",6\n");
	assert.equal(saveCsv(short.wb, sniff("a;b\n", "csv"), "csv", { rows: 0, cols: 2, short: new Map([[1, 1]]) }), "a;\n1;3\n\"x,y\";6\n", "a short first row would hide the delimiter");
	const rows = { rows: 3, cols: 3, short: new Map([[2, 1], [3, 1]]) };
	const list = await load("\"a;b;c;d\",note,\nx\n\ny,2\n");
	assert.equal(saveCsv(list.wb, sniff("name,note,\nx\n\ny,2\n", "csv"), "csv", { ...rows, short: new Map([...rows.short, [4, 2]]) }), "\"a;b;c;d\",note,\nx\n\ny,2\n", "quoting alone is enough");
});

test("a workbook made from a CSV file has no leftover marks", async () => {
	const bytes = await csvToXlsx(parseCsv("a,b,,\n1\n", ","), "Data", undefined, false);
	assert.deepEqual(await csvWidths(bytes, parseXml), { rows: 0, cols: 0, short: new Map() });
});

test("an edit keeps empty rows at the end, line endings and other cells' formulas", async () => {
	const edit = [{ sheet: "Data", ref: "A2", value: 9 }];
	assert.equal(await edited("a,b\n1,2\n,\n,\n", edit), "a,b\n9,2\n,\n,\n");
	assert.equal(await edited("a,b\n1,2\n\n\n", edit), "a,b\n9,2\n\n\n");
	assert.equal(await edited("a,\"x\r\ny\"\n1,2\n3,4\n", edit), "a,\"x\r\ny\"\n9,2\n3,4\n");
	assert.equal(await edited("a,\"=1+\n2\"\n1,2\n", edit), "a,\"=1+\n2\"\n9,2\n");
	assert.doesNotMatch(await edited("a,\"=1+\r\n2\"\r\n1,2\r\n", edit), /_x000D_/);
	assert.equal(await edited("a,\"=\"\"_x0041_\"\"\"\n1,2\n", edit), "a,\"=\"\"_x0041_\"\"\"\n9,2\n");
});

test("fields nobody changed keep their own quotes and capitals, wherever they've moved", async () => {
	const { rawFields } = await import("../src/csv");
	const raw = rawFields('"a",b,"c ""d"""\r\n"x\ny",=norm.dist(1,"",2\r\n"b",7', ",");
	assert.deepEqual([raw(1, 1, "a"), raw(1, 3, 'c "d"'), raw(2, 1, "x\ny"), raw(2, 2, "=NORM.DIST(1"), raw(2, 3, ""), raw(3, 2, "7")], ['"a"', '"c ""d"""', '"x\ny"', "=norm.dist(1", '""', "7"]);
	assert.equal(raw(9, 9, "a"), '"a"', "one that moved");
	assert.equal(raw(9, 9, "b"), undefined, "written two ways: as Ingot writes it");
	assert.equal(raw(1, 1, "changed"), undefined);
});

test("a quote never closed doesn't take in what's written after it", async () => {
	const { rawFields } = await import("../src/csv");
	const raw = rawFields('a,b\n1,"x', ",");
	assert.equal(raw(2, 2, "x"), undefined);
	assert.equal(raw(2, 1, "1"), "1");
	assert.equal(raw(4, 1, "x"), undefined);
});
