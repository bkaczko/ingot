// Changing the fields of pivot tables with groups made in Excel (of numbers, of items picked by hand, of dates with their
// own start or end): the groups stay as they are, in the cache that has them.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import type { PivotSpec } from "../src/pivot-create";
import { groupField } from "../src/pivot-dates";
import { refreshPivots } from "../src/pivot-refresh";
import { pickedGroups } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)!.async("string");
const lines = async (b: Uint8Array, sheet: string, col = "A") => {
	const w = await readWorkbook(b, parseXml), s = w.sheets.find((x) => x.name === sheet)!, p = w.pivots!.find((x) => x.sheet === sheet && x.ref.startsWith(col))!;
	const [, c1, r1, c2, r2] = /^([A-Z])(\d+):([A-Z])(\d+)$/.exec(p.ref)!, out: string[] = [];
	for (let r = Number(r1); r <= Number(r2); r++) out.push(Array.from({ length: c2!.charCodeAt(0) - c1!.charCodeAt(0) + 1 }, (_, i) => String(s.cells.get(`${String.fromCharCode(c1!.charCodeAt(0) + i)}${r}`)?.value ?? "")).join("|"));
	return out;
};
const change = async (b: Uint8Array, sheet: string, over: Partial<PivotSpec>) => {
	const f = await pivotFieldsAt(b, sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const c = await changePivot(b, sheet, 4, 1, { ...f.spec, ...over }, parseXml, serialize);
	// Refreshed, nothing moves: the table, its items and its cache agree.
	assert.deepEqual(await lines((await refreshPivots(c.bytes, parseXml, serialize)).bytes, sheet), await lines(c.bytes, sheet));
	return c.bytes;
};
void test("items grouped by hand stay grouped as the fields change", async () => {
	const { bytes, sheet, group } = await pickedGroups(parseXml, serialize), g = groupField(5, 0, "group");
	const f = await pivotFieldsAt(bytes, sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual([f.grouped, f.spec.rows], [[g], [0]]);
	const both = await change(bytes, sheet, { rows: [g, 0] });
	assert.deepEqual(await lines(both, sheet), ["Row Labels|Sum of Amt", "Coast|16", "East|3", "South|13", "North|15", "North|15", "Grand Total|31"]);
	assert.ok((await part(both, CACHE)).includes(group));
	// The groups alone, across, and back out.
	const across = await change(both, sheet, { rows: [1], cols: [g] });
	assert.deepEqual((await lines(across, sheet))[1], "Row Labels|Coast|North|Grand Total");
	assert.deepEqual(await lines(await change(across, sheet, { rows: [0], cols: [] }), sheet), await lines(bytes, sheet));
	// A calculated field joins its cache, whose groups stay Excel's; an item they don't take in isn't guessed at.
	const twice = await change(bytes, sheet, { rows: [g], calculated: [{ name: "Twice", formula: "Amt*2" }] });
	assert.deepEqual(await lines(twice, sheet), ["Row Labels|Sum of Amt", "Coast|16", "North|15", "Grand Total|31"]);
	assert.ok((await part(twice, CACHE)).includes(group) && /name="Twice"[^>]*formula="Amt\*2"/.test(await part(twice, CACHE)));
	const more = await applyEdits(bytes, [{ sheet: "Net Worth", ref: "J3", value: "West" }], parseXml, serialize);
	await assert.rejects(change(more, sheet, { rows: [g] }), /items that the groups of Region don't take in/);
});

void test("numbers grouped by range stay so as the fields change", async () => {
	const file = new Uint8Array(readFileSync("tests/fixtures/pivot-numgroup.xlsx")), p = (await readWorkbook(file, parseXml)).pivots!.find((x) => x.ref.startsWith("F"))!;
	const at = /^([A-Z])(\d+)/.exec(p.ref)!, row = Number(at[2]), col = at[1]!.charCodeAt(0) - 64;
	const f = await pivotFieldsAt(file, p.sheet, row, col, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const years = groupField(f.headings.length, 0, "years");
	assert.deepEqual([f.spec.dateRules?.map((g) => [g.field, g.start, g.end]), f.dates.includes(0), f.place.own!.map((g) => g.key)], [[[0, 21321, 39975]], true, ["f"]]);
	// Years (from their own start) down and the numbers' ranges across: each amount is where its row's year and range say.
	const c = await changePivot(file, p.sheet, row, col, { ...f.spec, rows: [years], cols: [5], values: [f.spec.values[0]!] }, parseXml, serialize), got = await lines(c.bytes, p.sheet, "F");
	assert.deepEqual(got[1]!.split("|").slice(1, -1), ["32674-47673", "47674-62673", "62674-77673", "77674-92673", "92674-107673"]);
	assert.deepEqual(got.slice(2, -1).map((l) => l.split("|")[0]), ["1965", "1989", "2000", "2004", "2007"]);
	const src = (await readWorkbook(file, parseXml)).sheets.find((s) => s.name === f.spec.sheet)!, { r1, r2 } = f.spec.rect, want = new Map<string, number>();
	assert.equal(f.spec.rect.c1, 1);
	const year = (n: number) => new Date(Math.round((n - 25569) * 86400000)).getUTCFullYear();
	for (let r = r1 + 1; r <= r2; r++) {
		const at = (x: string) => Number(src.cells.get(`${x}${r}`)!.value), k = `${year(at("A"))}|${Math.floor((at("F") - 32674) / 15000)}`;
		want.set(k, (want.get(k) ?? 0) + at("C"));
	}
	for (const l of got.slice(2, -1)) { const [y, ...v] = l.split("|"); assert.deepEqual(v.slice(0, 5).map(Number), [0, 1, 2, 3, 4].map((k) => want.get(`${y}|${k}`) ?? 0)); }
	assert.deepEqual(await lines((await refreshPivots(c.bytes, parseXml, serialize)).bytes, p.sheet, "F"), got);
	const rules = (x: string) => [...x.matchAll(/<rangePr [\s\S]*?<\/groupItems>/g)].map((m) => m[0]);
	assert.deepEqual(rules(await part(c.bytes, CACHE)), rules(await part(file, CACHE)));
});
