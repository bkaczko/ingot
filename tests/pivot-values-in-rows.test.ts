// Values listed along the rows, before other fields, or without any row field, checked against what Excel for the web
// saved for the same pivot tables (fixtures/excel-values-in-rows.json: each table's lines and cells).
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot } from "../src/pivot-create";
import type { PivotPlace, PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { pivotData, pivotKey } from "../src/pivot-data";
import { readLayout } from "../src/pivot-relay";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
interface Was { ref: string; first: number; heads: number; labels: number; rows: string; cols: string; cells: string[] }
const S = "Net Worth", WAS = JSON.parse(readFileSync("tests/fixtures/excel-values-in-rows.json", "utf8")) as Record<string, Was>;
const ROWS = [["Region", "Kind", "Size", "Amt", "Qty", "Team"], ["East", "A", "L", 10, 1, "X"], ["East", "A", "M", 20, 2, "Y"], ["East", "B", "L", 5, 3, "X"], ["North", "A", "L", 7, 4, "Y"], ["North", "B", "M", 1, 5, "X"], ["North", "B", "S", 40, 6, "Y"], ["South", "A", "S", 2, 7, "X"], ["South", "B", "L", 3, 8, "Y"]];
const V = -2;
type Case = [PivotSpec["layout"], number[], number[], { one?: boolean; subtotals?: PivotSpec["subtotals"]; grandRow?: boolean; shut?: Record<string, string[]>; blank?: string[]; fill?: string[] }?];
const SHUT = { region: ["seast"], kind: ["sb"] };
const CASES: Record<string, Case> = {
	compV: ["compact", [V], []], compVcol: ["compact", [V], [1]], outVcol: ["outline", [V], [1]], tabV: ["tabular", [V], []],
	comp1V: ["compact", [0, V], []], comp1Vcol: ["compact", [0, V], [1]], comp2Vcol: ["compact", [0, 1, V], [2]], comp3V: ["compact", [0, 1, 2, V], []],
	comp2Voff: ["compact", [0, 1, V], [], { subtotals: "off" }], comp2Vbottom: ["compact", [0, 1, V], [], { subtotals: "bottom" }],
	out1V: ["outline", [0, V], []], out2Vcol: ["outline", [0, 1, V], [2]], out2Vbottom: ["outline", [0, 1, V], [], { subtotals: "bottom" }],
	tab1Vcol: ["tabular", [0, V], [1]], tab2V: ["tabular", [0, 1, V], []], tab3Vcol2: ["tabular", [0, 1, 2, V], [5]], tab2Vfill: ["tabular", [0, 1, V], [], { fill: ["region", "kind"] }],
	comp3Vshut: ["compact", [0, 1, 2, V], [], { shut: SHUT }], tab3Vshut: ["tabular", [0, 1, 2, V], [], { shut: SHUT }], out3Vshut: ["outline", [0, 1, 2, V], [], { shut: SHUT }],
	comp2Vblank: ["compact", [0, 1, V], [], { blank: ["region", "kind"] }], tab2Vblank: ["tabular", [0, 1, V], [], { blank: ["region", "kind"] }], comp2Vcolnogrand: ["compact", [0, 1, V], [2], { grandRow: false }],
	compNone1: ["compact", [], [], { one: true }], compNone2: ["compact", [], [V]], compNoCol1: ["compact", [], [1], { one: true }], compNoCol2: ["compact", [], [0, 1], { one: true }],
	compNoCol2V: ["compact", [], [0, 1, V]], tabNoCol2: ["tabular", [], [0, 1], { one: true }], tabNoCol2V: ["tabular", [], [0, 1, V]], tabNone1: ["tabular", [], [], { one: true }], tabNone2: ["tabular", [], [V]], compNoColshut: ["compact", [], [0, 1], { one: true, shut: { region: ["seast"] } }],
	compVfirst: ["compact", [V, 0], []], compVmid: ["compact", [0, V, 1], []], tabVfirst: ["tabular", [V, 0], [1]], tabVmid: ["tabular", [0, V, 1], []], colVfirst: ["compact", [0], [V, 1]], colVmid: ["compact", [0], [1, V, 2]],
};
const put = (d: Uint8Array, rows: unknown[][], at = 1) => applyEdits(d, rows.flatMap((r, i) => r.map((value, j) => ({ sheet: S, ref: `${"JKLMNO"[j]}${at + i}`, value: value as string | number }))), parseXml, serialize);
/** The case's pivot table as Ingot makes it. */
async function make(name: string): Promise<{ bytes: Uint8Array; sheet: string; path: string }> {
	const [layout, rows, cols, o = {}] = CASES[name]!, real = (l: number[]) => l.filter((f) => f >= 0), onRows = rows.includes(V), at = (onRows ? rows : cols).indexOf(V);
	const spec: PivotSpec = { sheet: S, rect: { r1: 1, c1: 10, r2: ROWS.length, c2: 15 }, layout, rows: real(rows), cols: real(cols), values: [{ field: 3, fn: "sum" }, ...(o.one ? [] : [{ field: 4, fn: "sum" as const }])], valuesOnRows: onRows, ...(at >= 0 ? { valuesAt: at } : {}), ...(o.subtotals ? { subtotals: o.subtotals } : {}), ...(o.grandRow === false ? { grandRow: false } : {}) };
	const base = await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS);
	if (!o.shut && !o.blank && !o.fill) return createPivot(base, spec, parseXml, serialize);
	const place: Partial<PivotPlace> = { sheet: "Budget", row: 1, col: 30, name: "P", closed: new Map(Object.entries(o.shut ?? {}).map(([k, v]) => [k, new Set(v)])), fieldOptions: new Map((o.blank ?? []).map((k) => [k, { insertBlankRow: "1" }])), fill: new Set(o.fill) };
	return createPivot(base, spec, parseXml, serialize, place as PivotPlace);
}
const partOf = async (d: Uint8Array, re: RegExp) => { const z = await JSZip.loadAsync(d); return z.file(Object.keys(z.files).find((n) => re.test(n))!)!.async("string"); };
const defOf = async (d: Uint8Array, path: string) => (await JSZip.loadAsync(d)).file(path)!.async("string");
const lines = (xml: string) => [/<rowItems[^>]*>([\s\S]*?)<\/rowItems>/.exec(xml)![1], /<colItems[^>]*>([\s\S]*?)<\/colItems>/.exec(xml)![1], ...["firstHeaderRow", "firstDataRow", "firstDataCol"].map((a) => Number(new RegExp(`${a}="(\\d+)"`).exec(xml)![1]))];
const colNo = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
/** What the pivot table's cells show, by row and column from its top left. */
const shown = async (d: Uint8Array, name: string, xml: string) => {
	const [, c1, r1, c2 = c1, r2 = r1] = /<location ref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"/.exec(xml)!;
	return [...(await readWorkbook(d, parseXml)).sheets.find((s) => s.name === name)!.cells].flatMap(([ref, c]) => {
		const [, col, row] = /^([A-Z]+)(\d+)$/.exec(ref)!;
		if (c.value === null || c.value === "" || Number(row) < Number(r1) || Number(row) > Number(r2) || colNo(col!) < colNo(c1!) || colNo(col!) > colNo(c2!)) return [];
		return [`${Number(row) - Number(r1) + 1},${colNo(col!) - colNo(c1!) + 1}:${String(c.value)}`];
	}).sort();
};
const excels = (was: Was) => was.cells.flatMap((l) => l.split(/ (?=[A-Z]+\d+:)/)).map((x) => { const [, c, r, v] = /^([A-Z]+)(\d+):(.*)$/.exec(x)!; return `${Number(r) - 2},${colNo(c!)}:${v}`; }).sort();

for (const name of Object.keys(CASES)) test(`laid out as Excel lays it out: ${name}`, async () => {
	const was = WAS[name]!, { bytes, sheet, path } = await make(name), xml = await defOf(bytes, path);
	assert.deepEqual(lines(xml), [was.rows, was.cols, was.first, was.heads, was.labels]);
	assert.deepEqual(await shown(bytes, sheet, xml), excels(was));
	const [, col, row] = /<location ref="([A-Z]+)(\d+)/.exec(xml)!, wb = await readWorkbook(bytes, parseXml);
	const read = readLayout(parseXml(xml), parseXml(await partOf(bytes, /pivotCacheDefinition\d+\.xml$/)), wb.sheets.find((s) => s.name === sheet)!, wb.styles, wb.date1904);
	assert.ok(typeof read !== "string", String(read));
	const same = (await refreshPivots(bytes, parseXml, serialize)).report;
	assert.deepEqual([same.changed, same.skipped, same.newItems, same.relaid], [0, [], [], []]);
	const at = [sheet, Number(row), colNo(col!)] as const, f = await pivotFieldsAt(bytes, ...at, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const again = await changePivot(bytes, ...at, f.spec, parseXml, serialize), next = await defOf(again.bytes, path);
	assert.deepEqual(lines(next), lines(xml));
	assert.deepEqual(await shown(again.bytes, sheet, next), excels(was));
	// A region that's new gets its lines, where the regions show.
	const more = await refreshPivots(await put(bytes, [["West", "A", "L", 100, 1, "X"]], 9), parseXml, serialize), region = CASES[name]!.slice(1, 3).some((l) => (l as number[]).includes(0));
	assert.deepEqual([more.report.skipped, more.report.newItems, more.report.relaid.length], [[], [], region ? 1 : 0]);
	const xmlMore = await defOf(more.bytes, path), now = await shown(more.bytes, sheet, xmlMore);
	assert.equal(now.some((x) => x.endsWith(":West")), region);
	const twice = (await refreshPivots(more.bytes, parseXml, serialize)).report;
	assert.deepEqual([twice.changed, twice.skipped, twice.relaid], [0, [], []]);
	// Laid out from the start with the new region, it's the same.
	const g = await changePivot(more.bytes, ...at, f.spec, parseXml, serialize);
	assert.deepEqual(await shown(g.bytes, sheet, await defOf(g.bytes, path)), now);
});

test("GETPIVOTDATA finds the value's own row, not the heading over it", async () => {
	for (const [name, ask, want] of [["comp1V", [["Region", "East"]], "B6"], ["comp3Vshut", [["Region", "East"]], null], ["compVmid", [["Region", "East"], ["Kind", "A"]], "B9"], ["comp2Vcol", [["Region", "North"], ["Kind", "B"], ["Size", "S"]], "D20"], ["compNone2", [], "B5"]] as const) {
		const { bytes, sheet, path } = await make(name), xml = await defOf(bytes, path), data = pivotData(sheet, parseXml(xml), parseXml(await partOf(bytes, /pivotCacheDefinition\d+\.xml$/)))!;
		const at = data.cells.find(([k]) => k === pivotKey("Sum of Qty", ask.map(([a, b]) => [a, b] as [string, string])))?.[1];
		if (want) assert.equal(at, want, name);
		else { const cell = (await readWorkbook(bytes, parseXml)).sheets.find((s) => s.name === sheet)!.cells.get(at!); assert.equal(cell?.value, 6, name); }
	}
});

test("a value's number format goes on its own rows", async () => {
	const base = await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS);
	const made = await createPivot(base, { sheet: S, rect: { r1: 1, c1: 10, r2: ROWS.length, c2: 15 }, rows: [0], cols: [], values: [{ field: 3, fn: "sum" }, { field: 3, fn: "sum", show: { as: "percentOfTotal" } }], valuesOnRows: true }, parseXml, serialize);
	const wb = await readWorkbook(made.bytes, parseXml), s = wb.sheets.find((x) => x.name === made.sheet)!, fmt = (r: string) => wb.styles?.[s.cells.get(r)?.style ?? s.blank?.get(r) ?? 0]?.fmt ?? "General";
	assert.deepEqual(["B4", "B5", "B6", "B13", "B14"].map(fmt), ["General", "General", "0.00%", "General", "0.00%"]);
});

test("moving the values between the columns and the rows and back", async () => {
	const { bytes, sheet, path } = await make("comp2Vcol"), f = await pivotFieldsAt(bytes, sheet, 3, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const over = await changePivot(bytes, sheet, 3, 1, { ...f.spec, valuesOnRows: false }, parseXml, serialize);
	assert.match(await defOf(over.bytes, path), /<colFields count="2"><field x="2"\/><field x="-2"\/>/);
	const back = await changePivot(over.bytes, sheet, 3, 1, f.spec, parseXml, serialize), xml = await defOf(back.bytes, path);
	assert.deepEqual(await shown(back.bytes, sheet, xml), excels(WAS["comp2Vcol"]!));
	// One value has no place of its own.
	const single = await changePivot(bytes, sheet, 3, 1, { ...f.spec, values: f.spec.values.slice(0, 1) }, parseXml, serialize);
	assert.doesNotMatch(await defOf(single.bytes, path), /dataOnRows|x="-2"/);
});
