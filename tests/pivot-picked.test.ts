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
import { pickPivotSlicer, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { applyCellFormats, applyNumberFormats } from "../src/styles";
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

/** The definition's items of the groups' field, which comes last. */
const defOf = async (b: Uint8Array) => { const zip = await JSZip.loadAsync(b); return zip.file(Object.keys(zip.files).find((x) => /pivotTables\/pivotTable\d+\.xml$/.test(x))!)!.async("string"); };
const cacheOf = async (b: Uint8Array) => { const zip = await JSZip.loadAsync(b); return zip.file(Object.keys(zip.files).find((x) => /pivotCacheDefinition\d+\.xml$/.test(x))!)!.async("string"); };
const rowOf = async (b: Uint8Array, sheet: string, label: string) => (await lines(b, sheet)).findIndex((l) => l.startsWith(`${label}|`)) + 3;
/** Leaves a group out as Excel's filter does. */
async function hide(b: Uint8Array, group: string) {
	const zip = await JSZip.loadAsync(b), n = Object.keys(zip.files).find((x) => /pivotTables\/pivotTable\d+\.xml$/.test(x))!, def = await zip.file(n)!.async("string");
	const k = [.../<groupItems.*?<\/groupItems>/.exec(await cacheOf(b))![0].matchAll(/ v="([^"]*)"/g)].findIndex((x) => x[1] === group), last = def.match(/<pivotField\b[^>]*?(?:\/>|>.*?<\/pivotField>)/gs)!.at(-1)!;
	assert.ok(last.includes(`<item x="${k}"/>`));
	zip.file(n, def.replace(last, last.replace(`<item x="${k}"/>`, `<item h="1" x="${k}"/>`)));
	return refreshed(await zip.generateAsync({ type: "uint8array" }));
}

void test("changing one group leaves the others hidden, collapsed, picked and in their order", async () => {
	const m = await book(), one = await group(m.bytes, m.sheet, 4, "Coast", ["East", "West"]);
	// Hidden: another group is made, and then the hidden one is renamed.
	const hid = await hide(one, "Coast");
	assert.equal((await lines(hid, m.sheet)).at(-1), "Grand Total|51");
	let b = await group(hid, m.sheet, await rowOf(hid, m.sheet, "Centre"), "Inland", ["Centre", "South"]), l = await steady(b, m.sheet);
	assert.ok(l.includes("Inland|18") && !l.some((x) => /Coast|East|West/.test(x)) && l.at(-1) === "Grand Total|51", l.join());
	const p = await at(b, m.sheet, await rowOf(b, m.sheet, "Inland")), to = p.groups.map((g) => (g.name === "Coast" ? { ...g, name: "Sea" } : g));
	b = (await changePivot(b, m.sheet, await rowOf(b, m.sheet, "Inland"), 1, { groups: to }, parseXml, serialize)).bytes;
	assert.equal((await steady(b, m.sheet)).at(-1), "Grand Total|51");
	// An item taken out of a hidden group stays out; one put in a group that shows is shown.
	const q = withGroup(p, "Inland", p.items.filter((i) => ["Centre", "South", "East"].includes(i.label)).map((i) => i.key), p.group);
	assert.ok(typeof q !== "string");
	assert.equal((await steady((await changePivot(b, m.sheet, await rowOf(b, m.sheet, "Inland"), 1, { groups: q }, parseXml, serialize)).bytes, m.sheet)).at(-1), "Grand Total|55");
	// Collapsed.
	const shut = (await changePivot(one, m.sheet, await rowOf(one, m.sheet, "Coast"), 1, "toggle", parseXml, serialize)).bytes;
	l = await steady(await group(shut, m.sheet, await rowOf(shut, m.sheet, "Centre"), "Inland", ["Centre", "South"]), m.sheet);
	assert.ok(l.includes("Coast|12") && !l.some((x) => /^(East|West)/.test(x)) && l.includes("South|2"), l.join());
	// Picked over the table.
	const own = await pickedGroups(parseXml, serialize), f = await pivotFieldsAt(own.bytes, own.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const over = (await changePivot(own.bytes, own.sheet, 4, 1, { ...f.spec, rows: [0], pages: [f.grouped[0]!] }, parseXml, serialize)).bytes, zip = await JSZip.loadAsync(over), def = "xl/pivotTables/pivotTable1.xml", xml = await zip.file(def)!.async("string");
	const xs = [.../<pivotField axis="axisPage".*?<\/pivotField>/s.exec(xml)![0].matchAll(/<item x="(\d)"/g)].map((x) => x[1]);
	zip.file(def, xml.replace(/<pageField fld="5"/, `<pageField fld="5" item="${xs.indexOf("1")}"`));
	const coast = await refreshed(await zip.generateAsync({ type: "uint8array" }));
	assert.equal((await lines(coast, own.sheet)).at(-1), "Grand Total|16");
	const more = await group(coast, own.sheet, await rowOf(coast, own.sheet, "East"), "Inland", ["North"]);
	assert.equal((await steady(more, own.sheet)).at(-1), "Grand Total|16");
	assert.equal((await readWorkbook(more, parseXml)).sheets.find((s) => s.name === own.sheet)!.cells.get("B1")?.value, "Coast");
});

void test("values between two fields across stay where they are as items are grouped", async () => {
	const rows = [["Region", "Kind", "Amt"], ["North", "A", 1], ["South", "B", 2], ["East", "A", 4]];
	const three = await book({ rows: [2], cols: [0, 1], values: [{ field: 2, fn: "sum" }, { field: 2, fn: "count" }], valuesAt: 1 }, rows);
	const across = async (b: Uint8Array) => [.../<colFields.*?<\/colFields>/s.exec(await defOf(b))![0].matchAll(/x="(-?\d+)"/g)].map((x) => Number(x[1]));
	assert.deepEqual(await across(three.bytes), [0, -2, 1]);
	const rowed = await group(three.bytes, three.sheet, 7, "Few", ["1", "2"]);
	assert.deepEqual(await across(rowed), [0, -2, 1]);
	const first = await group(three.bytes, three.sheet, 4, "Coast", ["East", "South"], 2);
	assert.deepEqual(await across(first), [3, 0, -2, 1]);
	assert.deepEqual(await across(await group(first, three.sheet, 4, "Coast", [], 2)), [0, -2, 1]);
});

void test("the groups' field gets a name no other field has", async () => {
	const m = await book({}, [["Region", "Region2", "Amt"], ["North", "x", 1], ["South", "y", 2], ["East", "x", 4]]), g = await group(m.bytes, m.sheet, 4, "Coast", ["East", "South"]);
	assert.deepEqual([...(await cacheOf(g)).matchAll(/<cacheField name="([^"]*)"/g)].map((x) => x[1]), ["Region", "Region2", "Amt", "Region3"]);
	const f = await pivotFieldsAt(g, m.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	await assert.rejects(changePivot(g, m.sheet, 4, 1, { ...f.spec, calculated: [{ name: "Region3", formula: "Amt*2" }] }, parseXml, serialize), /already a field named Region3/);
});

void test("an item that's new as the fields change joins the groups of its field", async () => {
	const { bytes, sheet } = await pickedGroups(parseXml, serialize), b = await applyEdits(bytes, [{ sheet: S, ref: "J2", value: "West" }], parseXml, serialize), f = await pivotFieldsAt(b, sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const c = (await changePivot(b, sheet, 4, 1, { ...f.spec, layout: "tabular" }, parseXml, serialize)).bytes, cache = await cacheOf(c);
	assert.match(cache, /<discretePr count="4">.*<x v="2"\/><\/discretePr><groupItems count="3">.*<s v="West"\/><\/groupItems>/s);
	const again = await pivotFieldsAt(c, sheet, 4, 1, parseXml);
	assert.ok(typeof again !== "string", String(again));
	const l = await steady((await changePivot(c, sheet, 4, 1, { ...again.spec, layout: "compact", rows: [again.grouped[0]!, 0] }, parseXml, serialize)).bytes, sheet);
	assert.equal(l.filter((x) => x.startsWith("West|")).length, 2, l.join());
});

void test("dates aren't grouped by hand", async () => {
	const cells = [["When", "Kind", "Amt"], [45300, "x", 1], [45301, "y", 2]], b = await book({}, cells);
	const dated = await applyNumberFormats(b.bytes, S, new Map([["J2", "m/d/yyyy"], ["J3", "m/d/yyyy"]]), parseXml, serialize);
	assert.match(String(await pivotItemsAt(dated, b.sheet, 4, 1, parseXml)), /has dates, which are grouped under/);
});

void test("items that are new to groups made by hand are saved as Excel saves them", async () => {
	const m = await book(), one = await group(m.bytes, m.sheet, 5, "Group1", ["East", "West"]), put = async (b: Uint8Array, ref: string, value: string | number | null) => refreshPivots(await applyEdits(b, [{ sheet: S, ref, value }], parseXml, serialize), parseXml, serialize);
	const field = async (b: Uint8Array, name: string) => new RegExp(`<cacheField name="${name}".*?</cacheField>`, "s").exec(await cacheOf(b))![0];
	const odd = (await put(one, "J3", "x\u000by")).bytes;
	assert.match(await field(odd, "Region"), /<s v="x_x000B_y"\/>/);
	assert.match(await field(odd, "Region2"), /<s v="x_x000B_y"\/>/);
	assert.match(await field((await put(one, "J3", 5)).bytes, "Region"), /<sharedItems containsMixedTypes="1" containsNumber="1" containsInteger="1" minValue="5" maxValue="5" count="6">/);
	const n = await book({}, [["Size", "Kind", "Amt"], [1, "A", 1], [2, "B", 2], [7, "A", 4], [30, "B", 8]]), g = await group(n.bytes, n.sheet, 4, "Small", ["1", "2"]);
	assert.match(await field((await put(g, "J4", null)).bytes, "Size"), /<sharedItems containsString="0" containsBlank="1" containsNumber="1" containsInteger="1" minValue="1" maxValue="30" count="5">|<sharedItems containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="30" containsBlank="1" count="5">/);
	assert.match(await field((await put(g, "J4", "txt")).bytes, "Size"), /containsMixedTypes="1"/);
	// One with a group's own name is a group beside it, as in Excel.
	const clash = await put(one, "J3", "GROUP1");
	assert.deepEqual([clash.report.newItems, (await lines(clash.bytes, m.sheet)).filter((l) => /^group1/i.test(l)).sort()], [[], ["GROUP1|2", "GROUP1|2", "Group1|12"]]);
});

void test("what goes by a group goes by the same one when groups change", async () => {
	const rows = [["Region", "Kind", "Amt"], ["East", "A", 1], ["West", "B", 2], ["North", "A", 300], ["Isle", "B", 100], ["North", "C", 60], ["East", "C", 900], ["Peak", "C", 500]];
	const m = await book({ rows: [1], cols: [0], sorts: [{ field: 1, down: true, measure: 0, at: [{ field: 0, key: "snorth" }] }] }, rows);
	const kinds = async (b: Uint8Array) => (await steady(b, m.sheet)).map((l) => l.split("|")[0]!).filter((l) => /^[ABC]$/.test(l)).join("");
	assert.equal(await kinds(m.bytes), "ACB");
	// By North's column still, inside its group; then by the group's.
	const a = await group(m.bytes, m.sheet, 4, "Alpha", ["East", "West"], 2);
	assert.equal(await kinds(a), "ACB");
	const f = await pivotFieldsAt(a, m.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const g = f.grouped[0]!, p = await at(a, m.sheet, 4, 2), beta = p.items.filter((i) => ["North", "Isle"].includes(i.label)).map((i) => i.key);
	const two = (await changePivot(a, m.sheet, 4, 2, { groups: [...p.groups, { name: "Beta", keys: beta }] }, parseXml, serialize)).bytes, h = await pivotFieldsAt(two, m.sheet, 4, 1, parseXml);
	assert.ok(typeof h !== "string", String(h));
	const cache = await cacheOf(two), k = [.../<groupItems.*?<\/groupItems>/s.exec(cache)![0].matchAll(/ v="([^"]*)"/g)].findIndex((x) => x[1] === "Beta");
	const by = (await changePivot(two, m.sheet, 4, 1, { ...h.spec, cols: [g], sorts: [{ field: 1, down: true, measure: 0, at: [{ field: g, key: `o${k}` }] }] }, parseXml, serialize)).bytes;
	assert.equal(await kinds(by), "ABC");
	const q = await at(by, m.sheet, 4, 2);
	const less = (await changePivot(by, m.sheet, 4, 2, { groups: q.groups.filter((x) => x.name === "Beta") }, parseXml, serialize)).bytes;
	assert.equal(await kinds(less), "ABC");
	// The group it went by is gone: the order stays.
	const gone = (await changePivot(by, m.sheet, 4, 2, { groups: q.groups.filter((x) => x.name === "Alpha") }, parseXml, serialize)).bytes;
	assert.equal(await kinds(gone), "ABC");
	// A value compared with a group follows its new name.
	const diff = (await changePivot(two, m.sheet, 4, 1, { ...h.spec, cols: [g], sorts: [], values: [{ field: 2, fn: "sum", show: { as: "difference", base: g, item: "Alpha" } }] }, parseXml, serialize)).bytes, r = await at(diff, m.sheet, 4, 2);
	const named = (await changePivot(diff, m.sheet, 4, 2, { groups: r.groups.map((x) => (x.name === "Alpha" ? { ...x, name: "Omega" } : x)) }, parseXml, serialize)).bytes;
	assert.match(await defOf(named), /showDataAs="difference"/);
	assert.deepEqual((await steady(named, m.sheet)).map((l) => l.replace("Omega", "Alpha")), await lines(diff, m.sheet));
});

void test("a picked group that's replaced leaves what its items are in picked", async () => {
	const own = await pickedGroups(parseXml, serialize), f = await pivotFieldsAt(own.bytes, own.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const over = (await changePivot(own.bytes, own.sheet, 4, 1, { ...f.spec, rows: [0], pages: [f.grouped[0]!] }, parseXml, serialize)).bytes, zip = await JSZip.loadAsync(over), def = "xl/pivotTables/pivotTable1.xml", xml = await zip.file(def)!.async("string");
	const xs = [.../<pivotField axis="axisPage".*?<\/pivotField>/s.exec(xml)![0].matchAll(/<item x="(\d)"/g)].map((x) => x[1]);
	zip.file(def, xml.replace(/<pageField fld="5"/, `<pageField fld="5" item="${xs.indexOf("1")}"`));
	const coast = await refreshed(await zip.generateAsync({ type: "uint8array" })), row = await rowOf(coast, own.sheet, "East"), p = await at(coast, own.sheet, row), key = (n: string) => p.items.find((i) => i.label === n)!.key;
	const to = async (groups: PickedField["groups"]) => { const b = (await changePivot(coast, own.sheet, row, 1, { groups }, parseXml, serialize)).bytes; return [(await readWorkbook(b, parseXml)).sheets.find((s) => s.name === own.sheet)!.cells.get("B1")?.value, (await steady(b, own.sheet)).at(-1)]; };
	assert.deepEqual(await to([{ name: "Sea", keys: [key("East"), key("South")] }]), ["Sea", "Grand Total|16"]);
	assert.deepEqual(await to([{ name: "Sea", keys: [key("East"), key("North")] }]), ["(All)", "Grand Total|31"]);
	// Its items by themselves, both still shown and nothing else.
	assert.deepEqual(await to([{ name: "Hill", keys: [key("North")] }]), ["(Multiple Items)", "Grand Total|16"]);
});

void test("an item that's new to a group's filter doesn't stand in the way of the next change", async () => {
	const m = await book(), one = await hide(await group(m.bytes, m.sheet, 4, "Coast", ["East", "West"]), "Centre");
	const next = await refreshed(await applyEdits(one, [{ sheet: S, ref: "J3", value: "Reef" }], parseXml, serialize)), l = await steady(next, m.sheet);
	assert.ok(!l.some((x) => /Reef/.test(x)), l.join());
	const p = await at(next, m.sheet, await rowOf(next, m.sheet, "North"));
	assert.ok(p.items.some((i) => i.label === "Reef"));
	assert.ok((await steady(await group(next, m.sheet, await rowOf(next, m.sheet, "North"), "Hill", ["North"]), m.sheet)).includes("Hill|33"));
	const f = await pivotFieldsAt(next, m.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual((await steady((await changePivot(next, m.sheet, 4, 1, { ...f.spec, layout: "outline" }, parseXml, serialize)).bytes, m.sheet)).at(-1)!.split("|").at(-1), l.at(-1)!.split("|").at(-1));
});

test("hundreds of items grouped by hand are refreshed without trying each for every row and cell", async () => {
	const rows = [["Region", "Kind", "Amt"], ...Array.from({ length: 2000 }, (_, i) => [`Item${(i * 7919) % 200}`, "A", i % 97])];
	const m = await book({}, rows), items = (await pivotItemsAt(m.bytes, m.sheet, 5, 1, parseXml, serialize))!;
	const grouped = await changePivot(m.bytes, m.sheet, 5, 1, { groups: withGroup(items, "Top", items.items.slice(0, 3).map((i) => i.key)) }, parseXml, serialize);
	const b = await applyEdits(grouped.bytes, [{ sheet: S, ref: "L2", value: 1000 }], parseXml, serialize), start = performance.now(), after = await refreshed(b);
	// It took 25 times as long before.
	assert.ok(performance.now() - start < 2000);
	const total = rows.slice(1).reduce((n, r) => n + (r[2] as number), 0) + 1000 - (rows[1]![2] as number);
	assert.equal((await lines(after, m.sheet)).at(-1), `Grand Total|${total}`);
});

test("one item's own format stays with it when a slicer leaves only that item for a while", async () => {
	const m = await book({}, [ROWS[0]!, ...["Centre", "East", "North", "South", "West"].map((r, i) => [r, "A", i + 1])]), named = { change: { color: "#ff0000", bold: true } };
	const at = (await lines(m.bytes, m.sheet)).findIndex((l) => l.startsWith("North")) + 3;
	const zip = await JSZip.loadAsync(await applyCellFormats(m.bytes, m.sheet, new Map([[`A${at}`, named]]), parseXml, serialize));
	const styles = await zip.file("xl/styles.xml")!.async("string"), dxfs = '<dxfs count="1"><dxf><font><b/><color rgb="FFFF0000"/></font></dxf></dxfs>';
	zip.file("xl/styles.xml", /<dxfs\b[^>]*\/>/.test(styles) ? styles.replace(/<dxfs\b[^>]*\/>/, dxfs) : /<dxfs/.test(styles) ? styles.replace(/<dxfs[\s\S]*?<\/dxfs>/, dxfs) : styles.replace("</cellStyles>", `</cellStyles>${dxfs}`));
	const items = ["Centre", "East", "North", "South", "West"], path = "xl/pivotTables/pivotTable1.xml";
	zip.file(path, (await zip.file(path)!.async("string")).replace("</dataFields>", '</dataFields><formats count="1"><format dxfId="0"><pivotArea dataOnly="0" labelOnly="1" fieldPosition="0"><references count="1"><reference field="0" count="1"><x v="2"/></reference></references></pivotArea></format></formats>'));
	let b = await insertPivotSlicers(await zip.generateAsync({ type: "uint8array" }), m.sheet, 4, 1, [0], parseXml, serialize);
	const red = async (picked: number[]) => {
		b = (await pickPivotSlicer(b, "Slicer_Region", picked, parseXml, serialize)).bytes;
		const wb = await readWorkbook(b, parseXml), cells = wb.sheets.find((s) => s.name === m.sheet)!.cells;
		return [...cells].filter(([ref, c]) => ref.startsWith("A") && items.includes(String(c.value)) && wb.styles![c.style ?? 0]!.color).map(([, c]) => c.value);
	};
	assert.deepEqual(await red([2]), ["North"]);
	assert.deepEqual(await red([3]), []);
	assert.deepEqual(await red([0, 1, 2, 3, 4]), ["North"]);
});
