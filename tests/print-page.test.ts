import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { fitNumber, headerFor, headerParts, paperSize, partRuns, pieces, spill } from "../src/print-page";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const names = { sheet: "Pages", file: "Book.xlsx", folder: "Work/", date: "12/22/2026", time: "9:05 AM" };

test("a sheet's page breaks, page order, fit to pages tall and headers and footers are read", async () => {
	const wb = await readWorkbook(new Uint8Array(readFileSync("tests/fixtures/print-pages.xlsx")), parseXml);
	const s = wb.sheets[0]!;
	assert.equal(s.printArea, "Pages!$A$1:$D$4,Pages!$A$6:$B$6");
	assert.equal(s.printTitles, "Pages!$A:$A,Pages!$1:$1");
	assert.deepEqual(s.page?.rowBreaks, [2]);
	assert.deepEqual(s.page?.colBreaks, [2]);
	assert.equal(s.page?.fitHeight, undefined);
	const hf = s.page!.headerFooter!;
	assert.deepEqual({ ...hf, pictures: undefined }, {
		odd: { header: '&L&A&C&"Arial,Bold"&14Sales && costs&RPage &P of &N', footer: "&L&G&C&F" },
		first: { header: "&CFirst page" },
		header: 0.3,
		footer: 0.25,
		pictures: undefined,
	});
	// The footer's picture, 36 by 18 points.
	assert.deepEqual(Object.keys(hf.pictures ?? {}), ["LF"]);
	assert.equal(hf.pictures!.LF!.type, "image/png");
	assert.deepEqual([hf.pictures!.LF!.width, hf.pictures!.LF!.height], [48, 24]);
	assert.deepEqual([...hf.pictures!.LF!.data.slice(1, 4)], [80, 78, 71]);
	// Fitting reads both ways; across then down is kept.
	const fit = await readWorkbook(new Uint8Array(readFileSync("tests/fixtures/print.xlsx")), parseXml);
	assert.equal(fit.sheets[0]!.page?.fitWidth, 1);
	assert.equal(fit.sheets[0]!.page?.fitHeight, 0);
});

test("header and footer codes become the page's text, styled from each code on, with its number, the count and pictures", () => {
	const p = headerParts('&L&A&C&"Arial,Bold"&14Sales && costs&RPage &P of &N &K00FF00&Z&F &D', names);
	assert.deepEqual(p.left?.runs, [{ text: "Pages", style: {} }]);
	assert.deepEqual(p.center?.runs, [{ text: "Sales & costs", style: { font: "Arial", bold: true, size: 14 } }]);
	assert.deepEqual(partRuns(p.right!, 3, 7), [{ text: "Page 3 of 7 ", style: {} }, { text: "Work/Book.xlsx 12/22/2026", style: { color: "#00FF00" } }]);
	// Bold from &B to the next &B only; a colour from &K on; a theme colour (6 characters) prints in the usual colour.
	assert.deepEqual(partRuns(headerParts("&BTitle&B Page &P+1&KFF0000 red&K01+033 plain", names).center!, 4, 9), [
		{ text: "Title", style: { bold: true } },
		{ text: " Page 5", style: { bold: false } },
		{ text: " red", style: { bold: false, color: "#FF0000" } },
		{ text: " plain", style: { bold: false, color: undefined } },
	]);
	// No section code: the centre. A picture is a run of its own.
	assert.deepEqual(headerParts("&Gtop\nline", names), { center: { runs: [{ picture: true, style: {} }, { text: "top\nline", style: {} }] } });
	// The first page's own, then even pages' own (by the number printed on them), else the odd pages'.
	const hf = { odd: { header: "odd" }, even: { header: "even" }, first: { footer: "first" }, header: 0.3, footer: 0.3 };
	assert.deepEqual([1, 2, 3, 4].map((n) => headerFor(hf, n)), [{ footer: "first", suffix: "FIRST" }, { header: "even", suffix: "EVEN" }, { header: "odd", suffix: "" }, { header: "even", suffix: "EVEN" }]);
	assert.deepEqual(headerFor(hf, 2, 5), { header: "odd", suffix: "" });
});

test("a Custom View's page setup is skipped, and the first page number and fixed-size headers are read", async () => {
	const z = await JSZip.loadAsync(readFileSync("tests/fixtures/print-pages.xlsx"));
	const p = "xl/worksheets/sheet1.xml";
	const x = await z.file(p)!.async("string");
	z.file(p, x
		.replace("<sheetData>", '<customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"><pageMargins left="2" right="2" top="2" bottom="2" header="1" footer="1"/><pageSetup orientation="landscape" paperSize="5"/></customSheetView></customSheetViews><sheetData>')
		.replace('<pageSetup orientation="portrait"/>', '<pageSetup orientation="portrait" firstPageNumber="5" useFirstPageNumber="1"/>')
		.replace('<headerFooter differentFirst="1">', '<headerFooter differentFirst="1" scaleWithDoc="0">'));
	const page = (await readWorkbook(await z.generateAsync({ type: "uint8array" }), parseXml)).sheets[0]!.page!;
	assert.equal(page.landscape, undefined);
	assert.equal(page.paper, undefined);
	assert.equal(page.margins?.left, 0.7);
	assert.equal(page.firstNumber, 5);
	assert.equal(page.headerFooter?.fixedSize, true);
});

test("a number too wide for its column never prints cut off", () => {
	// 10 pixels a character.
	const fit = (text: string, room: number, value?: number, narrower?: number) => fitNumber(text, text.length * 10, room, value, value !== undefined, narrower);
	assert.deepEqual(fit("$1,234.50", 90), { text: "$1,234.50" });
	assert.deepEqual(fit("$1,234.50", 60), { text: "######" });
	assert.deepEqual(fit("12/22/2026", 64), { text: "######" });
	assert.deepEqual(fit("x", 3), { text: "#" });
	// Without a format it loses decimals, then goes scientific, but never becomes 0.
	assert.deepEqual(fit("1234.5678", 60, 1234.5678), { text: "1234.6" });
	assert.deepEqual(fit("1234,5678", 60, 1234.5678), { text: "1234,6" });
	assert.deepEqual(fit("1234567890", 70, 1234567890), { text: "1.2E+09" });
	assert.deepEqual(fit("0.000012345", 50, 0.000012345), { text: "1E-05" });
	assert.deepEqual(fit("1234567890", 40, 1234567890), { text: "####" });
	// A wider font standing in for the workbook's prints smaller, not as ####.
	assert.deepEqual(fit("$1,234.50", 81, undefined, 0.9), { text: "$1,234.50", size: 0.9 });
});

test("long text runs over the empty cells beside it, from the side it's aligned to", () => {
	assert.equal(spill(50, 60, undefined, 100, 100), null);
	assert.equal(spill(100, 60, undefined, 100, 0), null);
	assert.deepEqual(spill(100, 60, undefined, 100, 100), { left: 0, right: 40, start: 0 });
	assert.deepEqual(spill(100, 60, "left", 0, 25), { left: 0, right: 25, start: 0 });
	assert.deepEqual(spill(100, 60, "right", 30, 100), { left: 30, right: 0, start: -10 });
	assert.deepEqual(spill(100, 60, "center", 5, 100), { left: 5, right: 20, start: -15 });
});

test("paper sizes turn on their side", () => {
	assert.deepEqual(paperSize(9, false), [8.27, 11.69]);
	assert.deepEqual(paperSize(undefined, true), [11, 8.5]);
	assert.deepEqual(paperSize(999, undefined), [8.5, 11]);
});

test("text that runs past a page's edge goes on where the next page starts", () => {
	// Columns 50 pixels wide, D hidden.
	const width = (c: number) => (c === 4 ? 0 : 50), left = (c: number) => (c - 1) * 50 - (c > 4 ? 50 : 0);
	const on = (cols: number[], from = 4, to = 230, home = 1) => pieces(from, to, home, cols, left, width);
	assert.deepEqual(on([1, 2, 3, 5, 6, 7]), [{ col: 1, x: 4, width: 226, skip: 0 }]);
	assert.deepEqual(on([1, 2, 3]), [{ col: 1, x: 4, width: 146, skip: 0 }]);
	assert.deepEqual(on([5, 6, 7]), [{ col: 5, x: 0, width: 80, skip: 146 }]);
	assert.deepEqual(on([7, 8]), []);
	// A title column on the left of each page is apart from the page's own.
	assert.deepEqual(on([1, 5, 6]), [{ col: 1, x: 4, width: 46, skip: 0 }, { col: 5, x: 0, width: 80, skip: 146 }]);
	// Aligned right, it runs back over the pages before its own.
	assert.deepEqual(on([1, 2], 60, 246, 6), [{ col: 2, x: 10, width: 40, skip: 0 }]);
	assert.deepEqual(on([3, 5, 6], 60, 246, 6), [{ col: 6, x: -100, width: 146, skip: 40 }]);
});
