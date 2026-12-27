// Pivot tables of every sort of layout, each laid out by Excel for the web and found the same, cell for cell and line
// for line: the fixture has their settings and a hash of what Excel saved (its location, lines, merged cells and values).
import { test } from "node:test";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { changeSheets } from "../src/sheets";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { createPivot } from "../src/pivot-create";
import type { PivotPlace, PivotSpec } from "../src/pivot-create";
import type { PivotForm } from "../src/pivot-layout";
import { refreshPivots } from "../src/pivot-refresh";
import { SALES, salesBook } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", P = "Pivot", AMT = { field: 3, fn: "sum" as const }, QTY = { field: 4, fn: "sum" as const };
type Case = Partial<PivotSpec> & { two?: boolean; blank?: string[]; fill?: string[]; subs?: Record<string, string[]>; closed?: Record<string, string[]>; forms?: Record<string, PivotForm>; options?: Record<string, string> };
const blank = async () => changeSheets(await salesBook(parseXml, serialize), { kind: "add", name: P, after: S }, parseXml, serialize);
async function made(book: Uint8Array, { two, blank: spaced = [], fill, subs = {}, closed, forms, options, ...spec }: Case): Promise<{ bytes: Uint8Array; row: number }> {
	const fieldOptions = new Map<string, Record<string, string>>(spaced.map((f) => [f, { insertBlankRow: "1" }]));
	for (const [f, fns] of Object.entries(subs)) fieldOptions.set(f, { ...fieldOptions.get(f), ...Object.fromEntries(fns.map((fn) => [`${fn}Subtotal`, "1"])) });
	const place: PivotPlace = { sheet: P, row: 1, col: 1, name: "PivotTable1", fieldOptions, options, ...(fill ? { fill: new Set(fill) } : {}), ...(forms ? { forms: new Map(Object.entries(forms)) } : {}), ...(closed ? { closed: new Map(Object.entries(closed).map(([f, ks]) => [f, new Set(ks)])) } : {}) };
	const { bytes, ref } = await createPivot(book, { sheet: S, rect: SALES, rows: [], cols: [], values: two ? [AMT, QTY] : [AMT], ...spec }, parseXml, serialize, place);
	return { bytes, row: Number(/\d+/.exec(ref)![0]) };
}
/** What's compared: its place, lines, merged cells and cells. */
async function look(b: Uint8Array): Promise<string> {
	const def = await (await JSZip.loadAsync(b)).file(/pivotTables\/pivotTable\d+\.xml$/).at(-1)!.async("string");
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === P)!;
	const part = (re: RegExp) => re.exec(def)?.[0] ?? "";
	return [part(/<location[^>]*>/), part(/<rowItems[^]*<\/rowItems>/), part(/<colItems[^]*<\/colItems>/), (s.merges ?? []).map((m) => [m.r1, m.c1, m.r2, m.c2].join()).sort().join(" "),
		...[...s.cells].filter(([, c]) => c.value !== null && c.value !== "").map(([ref, c]) => `${ref}=${typeof c.value === "number" ? Number(c.value.toPrecision(12)) : String(c.value)}`).sort()].join("\n");
}
const grid = async (c: Case) => {
	const s = (await readWorkbook((await made(await blank(), c)).bytes, parseXml)).sheets.find((x) => x.name === P)!, out: string[] = [];
	for (const [ref, cell] of s.cells) { const [, col, row] = /^([A-Z])(\d+)$/.exec(ref)!; (out[Number(row)] ??= ""); if (cell.value !== null && cell.value !== "") out[Number(row)] += `${col}:${typeof cell.value === "number" ? Math.round(cell.value * 100) / 100 : String(cell.value)} `; }
	return out.filter((x) => x !== undefined).map((x) => x.trim());
};

const CASES = JSON.parse(readFileSync("tests/fixtures/pivot-layouts.json", "utf8")) as Record<string, Case>, HASHES = "tests/fixtures/pivot-layouts-excel.json";
const hashes = existsSync(HASHES) ? JSON.parse(readFileSync(HASHES, "utf8")) as Record<string, string> : {};
for (let part = 0; part < 4; part++) void test(`pivot tables are laid out as Excel lays them out (${part + 1} of 4)`, async () => {
	const book = await blank();
	for (const [name, c] of Object.entries(CASES).filter((_, i) => i % 4 === part)) {
		const { bytes, row } = await made(book, c), now = await look(bytes), hash = createHash("sha256").update(now).digest("hex").slice(0, 16);
		if (process.env.INGOT_WRITE_PIVOTS) { hashes[name] = hash; continue; }
		assert.equal(hash, hashes[name], `${name} ${JSON.stringify(c)}\n${now}`);
		// Refresh finds nothing to change, and a change of nothing leaves it as it is.
		const { report } = await refreshPivots(bytes, parseXml, serialize);
		assert.deepEqual([report.changed, report.skipped, report.relaid], [0, [], []], name);
		const fields = await pivotFieldsAt(bytes, P, row, 1, parseXml);
		assert.ok(typeof fields !== "string", `${name}: ${String(fields)}`);
		assert.equal(await look((await changePivot(bytes, P, row, 1, fields.spec, parseXml, serialize)).bytes), now, name);
	}
	if (process.env.INGOT_WRITE_PIVOTS) writeFileSync(HASHES, JSON.stringify(Object.fromEntries(Object.entries(hashes).sort())));
});

void test("a value listed before a field names its items' subtotals, and a collapsed item has its totals", async () => {
	assert.deepEqual((await grid({ rows: [0, 1], two: true, valuesOnRows: true, valuesAt: 0, layout: "tabular" })).slice(0, 5), ["A:Values B:Region C:Kind", "A:Sum of Amt B:East C:A D:3", "B:East Total D:3", "B:North C:A D:7", "C:B D:8"]);
	assert.deepEqual((await grid({ rows: [0, 1, 2], two: true, valuesOnRows: true, valuesAt: 1, closed: { region: ["snorth"] } })).slice(8, 13), ["A:East Sum of Amt B:3", "A:East Sum of Qty B:4", "A:North", "A:Sum of Amt B:15", "A:Sum of Qty B:10"]);
});

void test("the innermost field's own subtotals are over all the others, at the end", async () => {
	assert.deepEqual((await grid({ rows: [0, 1], subs: { kind: ["avg", "max"] } })).slice(-5), ["A:A Average B:2.75", "A:A Max B:5", "A:B Average B:10", "A:B Max B:12", "A:Grand Total B:31"]);
	assert.deepEqual((await grid({ rows: [0, 1], subs: { kind: ["avg", "max"] }, closed: { region: ["seast"] } })).slice(-2), ["A:B B:12", "A:Grand Total B:31"]);
});

void test("a collapsed item's total is its value's own, whatever its subtotals", async () => {
	assert.deepEqual((await grid({ rows: [0, 1], subs: { region: ["max"] }, closed: { region: ["snorth"] } })).slice(1, 5), ["A:East B:3", "A:A B:3", "A:North B:15", "A:South B:12"]);
});

void test("without its headers, the row they'd be in goes", async () => {
	assert.deepEqual((await grid({ rows: [0], cols: [1], two: true, options: { showHeaders: "0" } })).slice(0, 3), ["B:A D:B F:Total Sum of Amt G:Total Sum of Qty", "B:Sum of Amt C:Sum of Qty D:Sum of Amt E:Sum of Qty", "A:East B:3 C:4 F:3 G:4"]);
	assert.equal((await grid({ rows: [0], cols: [1], options: { showHeaders: "0" } }))[0], "A:Sum of Amt");
});
