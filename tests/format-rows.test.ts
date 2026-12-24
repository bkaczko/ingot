import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { runsOf } from "../src/fill";
import { formatRows } from "../src/format-rows";
import { blankWorkbook } from "../src/new-workbook";
import { applyFormat } from "../src/styles";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (n: Node) => new XMLSerializer().serializeToString(n as unknown as Parameters<XMLSerializer["serializeToString"]>[0]);

test("rows a filter hides aren't among the runs", () => {
	assert.deepEqual(runsOf(2, 9, (r) => r === 2 || r === 5 || r === 6), [{ r1: 3, r2: 4 }, { r1: 7, r2: 9 }]);
	assert.deepEqual(runsOf(2, 3, () => true), []);
});

for (const [rows, what] of [[8, "a few"], [60, "many"]] as const) test(`formatting ${what} rows leaves the hidden ones between them as they were`, async () => {
	let book = await blankWorkbook();
	const name = (await readWorkbook(book, parseXml)).sheets[0]!.name;
	book = await applyEdits(book, Array.from({ length: rows }, (_, i) => ({ sheet: name, ref: `A${i + 1}`, value: i })), parseXml, serialize);
	book = await applyFormat(book, name, { r1: 3, c1: 1, r2: 3, c2: 1 }, { italic: true }, parseXml, serialize);
	const hidden = (r: number) => r % 2 === 1;
	const out = await readWorkbook(await formatRows(book, name, { r1: 1, c1: 1, r2: rows, c2: 2 }, runsOf(1, rows, hidden), { bold: true }, parseXml, serialize), parseXml);
	const s = out.sheets[0]!, look = (ref: string) => out.styles?.[s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0];
	for (let r = 1; r <= rows; r++) {
		assert.equal(!!look(`A${r}`)?.bold, !hidden(r), `A${r}`);
		assert.equal(!!look(`B${r}`)?.bold, !hidden(r), `B${r}`);
		assert.equal(s.cells.get(`A${r}`)?.value, r - 1);
	}
	assert.equal(look("A3")?.italic, true);
});
