// Items of a pivot table's field grouped by hand.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readFileSync } from "fs";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt, pivotItemsAt } from "../src/pivot-change";
import { nextGroupName, withGroup } from "../src/pivot-picked";
import type { PickedField } from "../src/pivot-picked";
import { refreshPivots } from "../src/pivot-refresh";
import { pickedGroups } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", ROWS = [["Region", "Kind", "Amt"], ["North", "A", 1], ["South", "B", 2], ["East", "A", 4], ["West", "B", 8], ["Centre", "A", 16], ["North", "B", 32]];
async function book(over: Partial<PivotSpec> = {}, rows: (string | number | null)[][] = ROWS) {
	const cells = rows.flatMap((r, i) => r.flatMap((value, j) => (value === null ? [] : [{ sheet: S, ref: `${"JKL"[j]}${i + 1}`, value }])));
	return createPivot(await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), cells, parseXml, serialize), { sheet: S, rect: { r1: 1, c1: 10, r2: rows.length, c2: 12 }, rows: [0], cols: [], values: [{ field: 2, fn: "sum" }], ...over }, parseXml, serialize);
}
async function lines(bytes: Uint8Array, sheet: string) {
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	for (let r = 3; s.cells.get(`A${r}`) || s.cells.get(`B${r}`); r++) out.push(["A", "B", "C", "D", "E", "F", "G"].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join("|").replace(/\|+$/, ""));
	return out;
}
const refreshed = async (b: Uint8Array) => (await refreshPivots(b, parseXml, serialize)).bytes;
const steady = async (b: Uint8Array, sheet: string) => { const l = await lines(b, sheet); assert.deepEqual(await lines(await refreshed(b), sheet), l); return l; };
const at = async (b: Uint8Array, sheet: string, row: number, col = 1): Promise<PickedField> => { const p = await pivotItemsAt(b, sheet, row, col, parseXml); assert.ok(typeof p !== "string", String(p)); return p; };
/** Groups the items named, from the label at `row`. */
async function group(b: Uint8Array, sheet: string, row: number, name: string, labels: string[], col = 1) {
	const p = await at(b, sheet, row, col), groups = withGroup(p, name, p.items.filter((i) => labels.includes(i.label)).map((i) => i.key), p.group);
	assert.ok(typeof groups !== "string", String(groups));
	return (await changePivot(b, sheet, row, col, { groups }, parseXml, serialize)).bytes;
}

void test("items picked by hand are grouped, more are added, and a group is taken apart", async () => {
	const m = await book(), before = await lines(m.bytes, m.sheet), p = await at(m.bytes, m.sheet, 5);
	assert.deepEqual([p.items.map((i) => i.label), p.item, nextGroupName(p), p.groups], [["Centre", "East", "North", "South", "West"], "seast", "Group1", []]);
	const one = await group(m.bytes, m.sheet, 5, "Group1", ["East", "West"]);
	assert.deepEqual((await steady(one, m.sheet)).filter((l) => /^(Group1|Centre|East|West|Grand Total)/.test(l)).sort(), ["Centre|16", "Centre|16", "East|4", "Grand Total|63", "Group1|12", "West|8"]);
	// As Excel saves them: single items, then groups.
	const cache = await (await JSZip.loadAsync(one)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
	assert.match(cache, /<cacheField name="Region"[^>]*><sharedItems count="5">.*?<\/sharedItems><fieldGroup par="3"\/><\/cacheField>/);
	assert.match(cache, /<cacheField name="Region2" numFmtId="0" databaseField="0"><fieldGroup base="0"><discretePr count="5">(<x v="\d"\/>){5}<\/discretePr><groupItems count="4"><s v="Centre"\/><s v="North"\/><s v="South"\/><s v="Group1"\/>/);
	const row = (await lines(one, m.sheet)).indexOf("Group1|12") + 3, g = await at(one, m.sheet, row);
	assert.deepEqual([g.group, g.groups.map((x) => x.name), nextGroupName(g)], [0, ["Group1"], "Group2"]);
	// Another group, taking an item from the first.
	const two = await group(one, m.sheet, row + 1, "Coast", ["South", "West"]);
	const l = await steady(two, m.sheet);
	assert.ok(l.includes("Coast|10") && l.includes("Group1|4"), l.join());
	// The groups by themselves, across.
	const f = await pivotFieldsAt(two, m.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const across = (await changePivot(two, m.sheet, 4, 1, { ...f.spec, rows: [1], cols: [f.grouped[0]!] }, parseXml, serialize)).bytes;
	assert.equal((await steady(across, m.sheet))[1]!.split("|").slice(1).sort().join(), "Centre,Coast,Grand Total,Group1,North");
	// None left: the field is as it was.
	let b = two;
	for (const name of ["Coast", "Group1"]) b = await group(b, m.sheet, (await lines(b, m.sheet)).findIndex((x) => x.startsWith(`${name}|`)) + 3, name, []);
	assert.deepEqual(await steady(b, m.sheet), before);
});

void test("groups made in Excel can be changed", async () => {
	const { bytes, sheet } = await pickedGroups(parseXml, serialize), p = await at(bytes, sheet, 4);
	assert.deepEqual([p.name, p.groups.map((g) => [g.name, g.keys.length])], ["Region2", [["Coast", 2]]]);
	const more = await group(bytes, sheet, 4, "Inland", ["North"]);
	assert.deepEqual((await steady(more, sheet)).slice(1), ["Coast|16", "East|3", "South|13", "Inland|15", "North|15", "Grand Total|31"]);
});

void test("groups in columns, of numbers and with empty cells", async () => {
	const m = await book({ rows: [1], cols: [0] }), across = await group(m.bytes, m.sheet, 4, "Coast", ["East", "West"], 2);
	assert.ok((await steady(across, m.sheet)).some((l) => /Coast/.test(l)));
	const rows = [["Size", "Kind", "Amt"], [1, "A", 1], [2, "B", 2], [null, "A", 4], [30, "B", 8]], n = await book({}, rows);
	const g = await group(n.bytes, n.sheet, 4, "Small", ["1", "2"]), l = await steady(g, n.sheet);
	assert.ok(l.includes("Small|3") && l.filter((x) => x === "(blank)|4").length === 2, l.join());
});

void test("Refresh gives an item that's new a group by itself", async () => {
	const m = await book(), one = await group(m.bytes, m.sheet, 5, "Group1", ["East", "West"]);
	const next = await refreshed(await applyEdits(one, [{ sheet: S, ref: "J3", value: "Island" }], parseXml, serialize)), l = await lines(next, m.sheet);
	assert.equal(l.filter((x) => x === "Island|2").length, 2, l.join());
	assert.ok(!l.some((x) => x.startsWith("South")) && l.includes("Group1|12") && l.at(-1) === "Grand Total|63", l.join());
});

void test("what can't be grouped is refused in words", async () => {
	const m = await book(), p = await at(m.bytes, m.sheet, 4);
	assert.match(String(withGroup(p, "", [p.items[0]!.key])), /Give the group a name/);
	assert.match(String(withGroup(p, "north", [p.items[0]!.key])), /already an item or group named/);
	assert.match(String(withGroup(p, "X", [])), /Tick the items/);
	assert.match(String(await pivotItemsAt(m.bytes, m.sheet, 4, 2, parseXml)), /Pick a row or column label/);
	const tens = await book({ rows: [2], values: [{ field: 2, fn: "count" }], numberGroups: [{ field: 2, step: 10 }] });
	assert.match(String(await pivotItemsAt(tens.bytes, tens.sheet, 4, 1, parseXml)), /ranges of numbers/);
});
