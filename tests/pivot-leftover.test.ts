import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";
import { salesPivot } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const show = async (b: Uint8Array, sheet: string) => {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	for (let r = 4; s.cells.get(`A${r}`); r++) out.push(["A", "B"].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join(" "));
	return out;
};

/** The sales by region, with kind B hidden in a field that isn't in the table: Excel remembers the filter of a field
 *  that's been taken out (seen in Excel for the web, which refreshed this very table to 3, 15, 13 and 31). */
async function leftover(): Promise<{ bytes: Uint8Array; sheet: string }> {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize), z = await JSZip.loadAsync(bytes), path = "xl/pivotTables/pivotTable1.xml";
	let n = -1;
	z.file(path, (await z.file(path)!.async("string")).replace(/<pivotField\b[^>]*?(\/>|>[\s\S]*?<\/pivotField>)/g, (m) => (++n === 1 ? '<pivotField multipleItemSelectionAllowed="1" showAll="0"><items count="3"><item x="0"/><item h="1" x="1"/><item t="default"/></items></pivotField>' : m)));
	return { bytes: await z.generateAsync({ type: "uint8array" }), sheet };
}

void test("a filter left on a field that isn't in the pivot table doesn't filter it", async () => {
	const { bytes, sheet } = await leftover(), all = ["East 3", "North 15", "South 13", "Grand Total 31"];
	const cache = "xl/pivotCache/pivotCacheDefinition1.xml", z = await JSZip.loadAsync(bytes);
	// The cache lists kinds only once a table uses them.
	z.file(cache, (await z.file(cache)!.async("string")).replace(/<cacheField name="Kind"[^>]*>[\s\S]*?<\/cacheField>/, '<cacheField name="Kind" numFmtId="0"><sharedItems count="2"><s v="A"/><s v="B"/></sharedItems></cacheField>'));
	const file = await z.generateAsync({ type: "uint8array" });
	assert.deepEqual(await show((await refreshPivots(file, parseXml, serialize)).bytes, sheet), all);
	const more = await refreshPivots(await applyEdits(file, [{ sheet: "Net Worth", ref: "M3", value: 22 }], parseXml, serialize), parseXml, serialize);
	assert.deepEqual(await show(more.bytes, sheet), ["East 3", "North 15", "South 23", "Grand Total 41"]);
	const f = await pivotFieldsAt(file, sheet, 5, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual(await show((await changePivot(file, sheet, 5, 1, { ...f.spec, grandCol: true }, parseXml, serialize)).bytes, sheet), all);
	// Put back in the table, its filter is there again, as in Excel.
	assert.deepEqual(await show((await changePivot(file, sheet, 5, 1, { ...f.spec, rows: [1] }, parseXml, serialize)).bytes, sheet), ["A 11", "Grand Total 11"]);
});
