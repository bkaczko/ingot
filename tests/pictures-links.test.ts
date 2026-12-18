import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { readPictures } from "../src/pictures";
import { findSheet, readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

test("a sheet's pictures are read with where they sit and their size", async () => {
	const pics = await readPictures(readFileSync("tests/fixtures/picture.xlsx"), parseXml);
	assert.equal(pics.length, 1);
	const p = pics[0]!;
	assert.deepEqual([p.sheet, p.from, p.width, p.height, p.mime], ["Sheet1", { col: 3, row: 2, x: 8, y: 5 }, 200, 80, "image/png"]);
	assert.deepEqual([...p.data.slice(1, 4)], [80, 78, 71], "the image's own bytes (PNG)");
	assert.deepEqual(await readPictures(readFileSync("tests/fixtures/ironcalc-budget.xlsx"), parseXml), []);
});

test("hyperlinks are read: places in the workbook, and web addresses with their tips", async () => {
	const inner = findSheet(await readWorkbook(readFileSync("tests/fixtures/hyperlinks-internal.xlsx"), parseXml), "Sheet1")!;
	assert.deepEqual(inner.hyperlinks?.get("A1"), { location: "Sheet2!A1" });
	assert.deepEqual(inner.hyperlinks?.get("A5"), { location: "'Data Sheet'!D5" });
	assert.equal(inner.hyperlinks?.get("A18")?.tooltip, "Tool Tip 1");
	for (const fast of [true, false]) {
		const web = findSheet(await readWorkbook(readFileSync("tests/fixtures/hyperlinks-web.xlsx"), parseXml, { fast }), "Sheet1")!;
		assert.equal(web.hyperlinks?.get("A1")?.url, "http://www.perl.org/");
		assert.deepEqual(web.hyperlinks?.get("A5"), { url: "http://www.perl.org/", tooltip: "Tool Tip" });
		assert.equal(web.hyperlinks?.get("B1"), undefined);
	}
});
