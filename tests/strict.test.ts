import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { setComment } from "../src/comments";
import { insertChart } from "../src/chart-insert";
import { chartFacts, editChart } from "../src/chart-edit";
import { fromStrict, toStrict } from "../src/strict";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const TRANSITIONAL = /schemas\.openxmlformats\.org\/(?:spreadsheetml|drawingml|officeDocument)\//;

test("a Strict Open XML workbook takes notes and charts in its own form, as Excel opened them without repair", async () => {
	let x = new Uint8Array(readFileSync("tests/fixtures/poi-strict.xlsx"));
	const sheet = (await readWorkbook(x, parseXml)).sheets[0]!.name;
	x = await applyEdits(x, [["A10", "Fruit"], ["B10", "Qty"], ["A11", "Apple"], ["B11", 4], ["A12", "Pear"], ["B12", 7]].map(([ref, value]) => ({ sheet, ref: ref as string, value })), parseXml, serialize);
	x = await setComment(x, sheet, "A2", "A note", parseXml, serialize);
	let wb = await readWorkbook(x, parseXml);
	assert.equal(wb.sheets[0]!.comments?.get("A2")?.text, "A note");
	const made = await insertChart(x, sheet, `${sheet}!A10:B12`, "column", "Fruit", wb, parseXml, serialize);
	wb = await readWorkbook(made.bytes, parseXml);
	const pie = await editChart(made.bytes, made.part, { kind: "pie", title: "Fruit pie" }, wb, parseXml, serialize);
	const zip = await JSZip.loadAsync(pie);
	const text = async (p: string) => zip.file(p)!.async("string");
	const chart = await text(made.part);
	assert.match(chart, /<c:pieChart>/);
	assert.doesNotMatch(chart, TRANSITIONAL);
	assert.deepEqual(chartFacts(chart, parseXml).kind, "pie");
	assert.doesNotMatch(await text("xl/drawings/drawing1.xml"), TRANSITIONAL);
	// VML isn't part of Strict: its relationship keeps the usual name, as in Excel's own Strict files.
	const rels = await text("xl/worksheets/_rels/sheet1.xml.rels");
	assert.match(rels, /Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/vmlDrawing"/);
	assert.match(rels, /Type="http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/(?:comments|drawing)"/);
	// Parts the changes didn't touch are as they were.
	const before = await JSZip.loadAsync(readFileSync("tests/fixtures/poi-strict.xlsx"));
	assert.equal(await text("xl/styles.xml"), await before.file("xl/styles.xml")!.async("string"));

	// One of Excel's newer kinds keeps Microsoft's own part in its usual names, as Excel writes it.
	wb = await readWorkbook(pie, parseXml);
	const funnel = await JSZip.loadAsync(await editChart(pie, made.part, { kind: "funnel" }, wb, parseXml, serialize));
	const ex = Object.keys(funnel.files).find((n) => /chartEx\d*\.xml$/.test(n))!;
	assert.match(await funnel.file(ex)!.async("string"), /xmlns:a="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/main"/);
});

test("Strict percentages: DrawingML's colours in %, a chart's gap and overlap as plain numbers", () => {
	const usual = '<c:gapWidth val="150"/><a:lumMod val="75000"/><a:gs pos="50000">';
	const strict = toStrict(usual, true);
	assert.equal(strict, '<c:gapWidth val="150"/><a:lumMod val="75%"/><a:gs pos="50%">');
	assert.equal(fromStrict(strict, true), usual);
	assert.equal(fromStrict('<c:gapWidth val="150%"/>', true), '<c:gapWidth val="150"/>');
});
