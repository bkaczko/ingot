// Collapsed items and blank rows, checked against what Excel for the web saved for the same pivot tables
// (fixtures/excel-collapsed.json: each table's lines and cells).
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { pivotData, pivotKey } from "../src/pivot-data";
import { readLayout } from "../src/pivot-relay";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", WAS = JSON.parse(readFileSync("tests/fixtures/excel-collapsed.json", "utf8")) as Record<string, { ref: string; heads: number; rows: string; cols: string; cells: string[] }>;
const ROWS = [["Region", "Kind", "Size", "Amt", "Qty", "Team"], ["East", "A", "L", 10, 1, "X"], ["East", "A", "M", 20, 2, "Y"], ["East", "B", "L", 5, 3, "X"], ["North", "A", "L", 7, 4, "Y"], ["North", "B", "M", 1, 5, "X"], ["North", "B", "S", 40, 6, "Y"], ["South", "A", "S", 2, 7, "X"], ["South", "B", "L", 3, 8, "Y"]];
const one: PivotSpec["values"] = [{ field: 3, fn: "sum" }], two: PivotSpec["values"] = [...one, { field: 4, fn: "sum" }];
const R3 = { rows: [0, 1, 2], cols: [] as number[], values: one }, C3 = { rows: [5], cols: [0, 1, 2], values: two };
interface Case { spec: Partial<PivotSpec>; shut?: string[]; blank?: number[]; fill?: boolean }
const CASES: Record<string, Case> = {
	cols3two: { spec: { ...C3, layout: "compact" }, shut: ["0:0", "1:1"] },
	cols3one: { spec: { ...C3, values: one, layout: "compact" }, shut: ["0:0", "1:1"] },
	cols3twotab: { spec: { ...C3, layout: "tabular" }, shut: ["0:0", "1:1"] },
	tabblank3: { spec: { ...R3, layout: "tabular" }, blank: [0, 1] },
	tabblank3shut: { spec: { ...R3, layout: "tabular" }, blank: [0, 1], shut: ["0:0", "1:1"] },
	outblank3bottom: { spec: { ...R3, layout: "outline", subtotals: "bottom" }, blank: [0, 1], shut: ["0:0"] },
	compblank3: { spec: { ...R3, layout: "compact" }, blank: [0, 1] },
	compblankouter: { spec: { ...R3, layout: "compact" }, blank: [0], shut: ["1:1"] },
	tabblankinner: { spec: { ...R3, layout: "tabular" }, blank: [1], shut: ["0:0"] },
	tabfill: { spec: { ...R3, layout: "tabular" }, fill: true, shut: ["0:0", "1:1"] },
	tab3two: { spec: { ...R3, values: two, layout: "tabular" }, shut: ["0:0", "1:1"] },
	tab3off: { spec: { ...R3, layout: "tabular", subtotals: "off" }, shut: ["0:0", "1:1"] },
};

const put = (d: Uint8Array, rows: unknown[][], at = 1) => applyEdits(d, rows.flatMap((r, i) => r.map((value, j) => ({ sheet: S, ref: `${"JKLMNO"[j]}${at + i}`, value: value as string | number }))), parseXml, serialize);
/** The case's pivot table with the lines and cells Excel gave it. */
async function excels(name: string): Promise<{ bytes: Uint8Array; sheet: string; path: string }> {
	const c = CASES[name]!, was = WAS[name]!;
	const made = await createPivot(await put(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS), { sheet: S, rect: { r1: 1, c1: 10, r2: ROWS.length, c2: 15 }, ...c.spec } as PivotSpec, parseXml, serialize);
	const cells = new Map(was.cells.flatMap((l) => l.split(/ (?=[A-Z]+\d+:)/)).map((x) => [x.slice(0, x.indexOf(":")), x.slice(x.indexOf(":") + 1)]));
	const old = (await readWorkbook(made.bytes, parseXml)).sheets.find((s) => s.name === made.sheet)!;
	const bytes = await applyEdits(made.bytes, [...new Set([...old.cells.keys(), ...cells.keys()])].map((ref) => { const v = cells.get(ref); return { sheet: made.sheet, ref, value: v === undefined ? null : /^\d/.test(v) ? Number(v) : v }; }), parseXml, serialize);
	const zip = await JSZip.loadAsync(bytes);
	let i = -1;
	const xml = (await zip.file(made.path)!.async("string"))
		.replace(/<pivotField\b[^>]*?(?:\/>|>[\s\S]*?<\/pivotField>)/g, (f) => {
			i++;
			if (c.blank?.includes(i)) f = f.replace("<pivotField", `<pivotField insertBlankRow="1"`);
			for (const s of c.shut ?? []) { const [at, k] = s.split(":").map(Number); let n = -1; if (at === i) f = f.replace(/<item (?!t=)/g, (m) => (++n === k ? `<item sd="0" ` : m)); }
			return c.fill && i < 2 ? f.replace("</pivotField>", `<extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotField fillDownLabels="1"/></ext></extLst></pivotField>`) : f;
		})
		.replace(/<rowItems[\s\S]*?<\/rowItems>/, () => `<rowItems>${was.rows}</rowItems>`).replace(/<colItems[\s\S]*?<\/colItems>/, () => `<colItems>${was.cols}</colItems>`)
		.replace(/<location ref="[^"]*"/, `<location ref="${was.ref}"`);
	zip.file(made.path, xml);
	return { bytes: await zip.generateAsync({ type: "uint8array" }), sheet: made.sheet, path: made.path };
}
const cacheOf = async (d: Uint8Array) => { const z = await JSZip.loadAsync(d); return parseXml(await z.file(Object.keys(z.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!)!.async("string")); };
const defOf = async (d: Uint8Array, path: string) => (await JSZip.loadAsync(d)).file(path)!.async("string");
const linesIn = (xml: string) => [/<rowItems[^>]*>([\s\S]*?)<\/rowItems>/.exec(xml)![1], /<colItems[^>]*>([\s\S]*?)<\/colItems>/.exec(xml)![1], /<location ref="([^"]*)"/.exec(xml)![1]];
const shown = async (d: Uint8Array, name: string) => [...(await readWorkbook(d, parseXml)).sheets.find((s) => s.name === name)!.cells].filter(([, c]) => c.value !== null && c.value !== "").map(([r, c]) => `${r}:${String(c.value)}`).sort();

for (const name of Object.keys(CASES)) test(`Excel's own layout is read, kept and made again: ${name}`, async () => {
	const was = WAS[name]!, { bytes, sheet, path } = await excels(name), wb = await readWorkbook(bytes, parseXml);
	const read = readLayout(parseXml(await defOf(bytes, path)), await cacheOf(bytes), wb.sheets.find((s) => s.name === sheet)!, wb.styles, wb.date1904);
	assert.ok(typeof read !== "string", String(read));
	assert.deepEqual([read.layout.rowXml, read.layout.colXml], [was.rows, was.cols]);
	const same = (await refreshPivots(bytes, parseXml, serialize)).report;
	assert.deepEqual([same.changed, same.skipped, same.newItems, same.relaid], [0, [], [], []]);
	// Changing it to the fields it has lays it out from the start.
	const f = await pivotFieldsAt(bytes, sheet, 3 + was.heads, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const again = await changePivot(bytes, sheet, 3 + was.heads, 1, f.spec, parseXml, serialize);
	assert.deepEqual(linesIn(await defOf(again.bytes, path)), [was.rows, was.cols, was.ref]);
	assert.deepEqual(await shown(again.bytes, sheet), await shown(bytes, sheet));
	// A region that's new gets its lines, and the others keep theirs.
	const more = await refreshPivots(await put(bytes, [["West", "A", "L", 100, 1, "X"]], 9), parseXml, serialize);
	assert.deepEqual([more.report.skipped, more.report.newItems, more.report.relaid.length], [[], [], 1]);
	assert.ok((await shown(more.bytes, sheet)).some((x) => x.endsWith(":West")));
	const twice = (await refreshPivots(more.bytes, parseXml, serialize)).report;
	assert.deepEqual([twice.changed, twice.skipped, twice.relaid], [0, [], []]);
});

test("GETPIVOTDATA finds a collapsed column's total when there are several values", async () => {
	const { bytes, sheet, path } = await excels("cols3two"), data = pivotData(sheet, parseXml(await defOf(bytes, path)), await cacheOf(bytes))!;
	const at = (value: string, pairs: [string, string][]) => data.cells.find(([k]) => k === pivotKey(value, pairs))?.[1];
	assert.equal(at("Sum of Qty", [["Region", "East"], ["Team", "X"]]), "C8");
	assert.equal(at("Sum of Amt", [["Region", "North"], ["Kind", "B"], ["Team", "Y"]]), "H9");
});
