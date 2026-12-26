// Excel's Field Settings: subtotals of a field's own, items with no data, and a sort by one item's values. What's
// expected is what Excel for the web laid out and saved for these same tables.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changeSheets } from "../src/sheets";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { createPivot } from "../src/pivot-create";
import { WORDS, layoutPivot } from "../src/pivot-layout";
import type { PivotForm } from "../src/pivot-layout";
import type { PivotPlace, PivotSpec } from "../src/pivot-create";
import { refreshPivots } from "../src/pivot-refresh";
import { SALES, salesBook } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", P = "Pivot";
const AMT = { field: 3, fn: "sum" as const }, QTY = { field: 4, fn: "sum" as const };
type Setting = { subs?: Record<string, string[]>; empties?: string[]; spec?: Partial<PivotSpec>; cells?: Record<string, string | number>; page?: string; merge?: boolean; forms?: Map<string, PivotForm> };
async function made({ subs = {}, empties = [], spec = {}, cells = {}, page, forms, merge }: Setting): Promise<Uint8Array> {
	const book = await applyEdits(await salesBook(parseXml, serialize), Object.entries(cells).map(([ref, value]) => ({ sheet: S, ref, value })), parseXml, serialize);
	const place: PivotPlace = {
		sheet: P, row: 1, col: 1, name: "PivotTable1", empties: new Set(empties), ...(forms ? { forms } : {}), ...(merge ? { options: { mergeItem: "1" } } : {}), fieldOptions: new Map(Object.entries(subs).map(([f, fns]) => [f, Object.fromEntries(fns.map((fn) => [`${fn}Subtotal`, "1"]))])),
		...(page ? { filtered: new Map([["year", { hidden: new Set(["n2024", "n2025"].filter((k) => k !== page)), shown: new Set([page]), one: true }]]) } : {}),
	};
	return (await createPivot(await changeSheets(book, { kind: "add", name: P, after: S }, parseXml, serialize), { sheet: S, rect: SALES, rows: [0, 1], cols: [], values: [AMT], ...spec }, parseXml, serialize, place)).bytes;
}
const lines = async (b: Uint8Array, axis: "row" | "col") => new RegExp(`<${axis}Items[^>]*>([\\s\\S]*?)</${axis}Items>`).exec(await (await JSZip.loadAsync(b)).file(/pivotTables\/pivotTable\d+\.xml$/).at(-1)!.async("string"))![1]!;
const show = async (b: Uint8Array, cols = 2, from = 3) => {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === P)!, out: string[] = [], last = Math.max(...[...s.cells.keys()].map((k) => Number(k.replace(/\D/g, ""))));
	for (let r = from; r <= last; r++) out.push(Array.from({ length: cols }, (_, c) => { const v = s.cells.get(`${String.fromCharCode(65 + c)}${r}`)?.value ?? ""; return String(typeof v === "number" ? Math.round(v * 100) / 100 : v); }).join("|"));
	return out;
};
/** The same pivot table with its fields' attributes set by hand, laid out by Ingot. */
const byHand = async (setting: Setting, fields: Record<number, string>): Promise<Uint8Array> => {
	const forms = new Map(Object.entries(fields).map(([f, form]) => [["region", "kind", "year"][Number(f)]!, form as PivotForm]));
	return made({ ...setting, forms });
};
const change = async (b: Uint8Array, to: Partial<PivotSpec>, row = 4) => {
	const f = await pivotFieldsAt(b, P, row, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	return (await changePivot(b, P, row, 1, { ...f.spec, ...to }, parseXml, serialize)).bytes;
};
/** Refresh finds nothing to change, and neither does a change of nothing. */
const settled = async (b: Uint8Array, cols: number) => {
	const { report } = await refreshPivots(b, parseXml, serialize);
	assert.deepEqual([report.changed, report.skipped, report.relaid], [0, [], []]);
	const again = await change(b, {});
	assert.deepEqual(await show(again, cols, 1), await show(b, cols, 1));
	assert.equal(await lines(again, "row"), await lines(b, "row"));
	assert.equal(await lines(again, "col"), await lines(b, "col"));
};

void test("a field's own subtotals are laid out as Excel lays them out", async () => {
	const tab = await made({ subs: { region: ["avg", "countA"] }, spec: { layout: "tabular", values: [AMT, QTY] } });
	assert.deepEqual(await show(tab, 4, 4), ["Region|Kind|Sum of Amt|Sum of Qty", "East|A|3|4", "East Count||1|1", "East Average||3|4", "North|A|7|7", "|B|8|3", "North Count||3|3", "North Average||5|3.33", "South|A|1|5", "|B|12|2", "South Count||2|2", "South Average||6.5|3.5", "Grand Total||31|21"]);
	await settled(tab, 4);
	const onRows = await made({ subs: { region: ["avg", "countA"] }, spec: { values: [AMT, QTY], valuesOnRows: true } });
	assert.equal((await lines(onRows, "row")).slice(0, 330), `<i><x/></i><i r="1"><x/></i><i r="2"><x/></i><i r="2" i="1"><x v="1"/></i><i t="countA"><x/></i><i t="countA" i="1"><x/></i><i t="avg"><x/></i><i t="avg" i="1"><x/></i><i><x v="1"/></i><i r="1"><x/></i><i r="2"><x/></i><i r="2" i="1"><x v="1"/></i><i r="1"><x v="1"/></i><i r="2"><x/></i><i r="2" i="1"><x v="1"/></i><i t="countA"`);
	assert.deepEqual((await show(onRows, 2, 4)).slice(0, 8), ["East|", "A|", "Sum of Amt|3", "Sum of Qty|4", "East Count of Amt|1", "East Count of Qty|1", "East Average of Amt|3", "East Average of Qty|4"]);
	await settled(onRows, 2);
	const onCols = await made({ subs: { region: ["max", "min"] }, spec: { rows: [2], cols: [0, 1], values: [AMT, QTY] } });
	assert.ok((await lines(onCols, "col")).startsWith(`<i><x/><x/><x/></i><i r="2" i="1"><x v="1"/></i><i t="max"><x/></i><i t="max" i="1"><x/></i><i t="min"><x/></i><i t="min" i="1"><x/></i><i><x v="1"/><x/><x/></i><i r="2" i="1"><x v="1"/></i><i r="1"><x v="1"/><x/></i><i r="2" i="1"><x v="1"/></i><i t="max"><x v="1"/></i><i t="max" `));
	assert.deepEqual(await show(onCols, 13, 4), ["|East||East Max of Amt|East Max of Qty|East Min of Amt|East Min of Qty|North||||North Max of Amt|North Max of Qty", "|A||||||A||B|||", "Row Labels|Sum of Amt|Sum of Qty|||||Sum of Amt|Sum of Qty|Sum of Amt|Sum of Qty||", "2024|||||||5|1|||5|1", "2025|3|4|3|4|3|4|2|6|8|3|8|6", "Grand Total|3|4|3|4|3|4|7|7|8|3|8|6"]);
	await settled(onCols, 24);
});

void test("one subtotal of a field's own is on its items' lines, and two kinds have nothing where they cross", async () => {
	const one = await made({ subs: { region: ["avg"] }, spec: { values: [AMT, QTY] } });
	assert.deepEqual(await show(one, 3, 5), ["East|3|4", "A|3|4", "North|5|3.33", "A|7|7", "B|8|3", "South|6.5|3.5", "A|1|5", "B|12|2", "Grand Total|31|21"]);
	await settled(one, 3);
	const cross = await made({ subs: { region: ["avg", "sum"], year: ["max"] }, spec: { cols: [2, 4] } });
	assert.equal(await lines(cross, "col"), `<i><x/><x/></i><i r="1"><x v="1"/></i><i r="1"><x v="4"/></i><i t="max"><x/></i><i><x v="1"/><x v="2"/></i><i r="1"><x v="3"/></i><i r="1"><x v="5"/></i><i t="max"><x v="1"/></i><i t="grand"><x/></i>`);
	assert.deepEqual(await show(cross, 10, 4), ["|2024|||2024 Max|2025|||2025 Max|Grand Total", "Row Labels|1|2|5||3|4|6||", "East|||||||||", "A||||||3||3|3", "East Sum||||||3|||3", "East Average||||||3|||3", "North|||||||||", "A|5|||5|||2|2|7", "B|||||8|||8|8", "North Sum|5||||8||2||15", "North Average|5||||8||2||5", "South|||||||||", "A|||1|1|||||1", "B||12||12|||||12", "South Sum||12|1||||||13", "South Average||12|1||||||6.5", "Grand Total|5|12|1|12|8|3|2|8|31"]);
	await settled(cross, 10);
	// Taken off, they go; and a new item gets its own.
	assert.deepEqual((await show(await change(one, { subtotals: "off" }), 3, 5)).slice(0, 2), ["East||", "A|3|4"]);
	const more = await refreshPivots(await applyEdits(one, [{ sheet: S, ref: "J2", value: "West" }], parseXml, serialize), parseXml, serialize);
	assert.deepEqual((await show(more.bytes, 3, 5)).slice(-3), ["West|5|1", "A|5|1", "Grand Total|31|21"]);
});

void test("items with no data are shown as Excel shows them", async () => {
	const inner = await made({ empties: ["kind"] });
	assert.deepEqual(await show(inner), ["Row Labels|Sum of Amt", "East|3", "A|3", "B|", "North|15", "A|7", "B|8", "South|13", "A|1", "B|12", "Grand Total|31"]);
	await settled(inner, 2);
	// An item with no data at all has every item inside it, whatever the field inside shows.
	const outer = await made({ empties: ["region"], cells: { K4: "C" }, spec: { pages: [2] }, page: "n2025" });
	assert.equal(await lines(outer, "row"), `<i><x/></i><i r="1"><x/></i><i><x v="1"/></i><i r="1"><x/></i><i r="1"><x v="2"/></i><i><x v="2"/></i><i r="1"><x/></i><i r="1"><x v="1"/></i><i r="1"><x v="2"/></i><i t="grand"><x/></i>`);
	assert.deepEqual(await show(outer), ["Row Labels|Sum of Amt", "East|3", "A|3", "North|10", "A|2", "C|8", "South|", "A|", "B|", "C|", "Grand Total|13"]);
	await settled(outer, 2);
	const across = await made({ empties: ["region"], spec: { rows: [1], cols: [0], pages: [2] }, page: "n2025" });
	assert.deepEqual(await show(across, 5, 4), ["Row Labels|East|North|South|Grand Total", "A|3|2||5", "B||8||8", "Grand Total|3|10||13"]);
	await settled(across, 5);
	// A kind that's new is under every region.
	const more = await refreshPivots(await applyEdits(inner, [{ sheet: S, ref: "K7", value: "C" }], parseXml, serialize), parseXml, serialize);
	assert.equal(more.report.relaid.length, 1, more.report.skipped.join());
	assert.deepEqual((await show(more.bytes)).slice(1, 6), ["East|3", "A|3", "B|", "C|", "North|15"]);
});

void test("a field sorted by one item's values stays so, an item without any counting as 0", async () => {
	const at = (down: boolean, key: string): Setting => ({ spec: { rows: [0], cols: [1], sorts: [{ field: 0, down, measure: 0, at: [{ field: 1, key }] }] } });
	const regions = async (b: Uint8Array) => (await show(b, 1, 5)).slice(0, 3).join(" ");
	assert.equal(await regions(await made(at(true, "sa"))), "North East South");
	assert.equal(await regions(await made(at(true, "sb"))), "South North East");
	assert.equal(await regions(await made(at(false, "sb"))), "East North South");
	assert.equal(await regions(await made({ ...at(false, "sb"), cells: { M3: -12 } })), "South East North");
	const b = await made(at(true, "sb"));
	assert.match(await (await JSZip.loadAsync(b)).file(/pivotTables\/pivotTable\d+\.xml$/).at(-1)!.async("string"), /<references count="2"><reference field="4294967294" count="1" selected="0"><x v="0"\/><\/reference><reference field="1" count="1" selected="0"><x v="1"\/><\/reference><\/references>/);
	await settled(b, 4);
	// North sells more of B, and goes first.
	assert.equal(await regions((await refreshPivots(await applyEdits(b, [{ sheet: S, ref: "M4", value: 80 }], parseXml, serialize), parseXml, serialize)).bytes), "North South East");
	// Within each year, by A.
	const inner = await made({ spec: { rows: [2, 0], cols: [1], sorts: [{ field: 0, down: true, measure: 0, at: [{ field: 1, key: "sa" }] }] } });
	assert.deepEqual((await show(inner, 1, 5)), ["2024", "North", "South", "2025", "East", "North", "Grand Total"]);
	// Without its columns, it goes by the whole total.
	assert.equal((await show(await change(b, { cols: [] }), 1, 4)).slice(0, 3).join(" "), "North South East");
});

void test("fields with layouts of their own are laid out as Excel lays them out", async () => {
	const all = { spec: { rows: [0, 1, 2] } };
	const tab = await byHand(all, { 1: "tabular", 2: "tabular" });
	assert.deepEqual(await show(tab, 3), ["Row Labels|Year|Sum of Amt", "East||3", "A|2025|3", "A Total||3", "North||15", "A|2024|5", "|2025|2", "A Total||7", "B|2025|8", "B Total||8", "South||13", "A|2024|1", "A Total||1", "B|2024|12", "B Total||12", "Grand Total||31"]);
	await settled(tab, 3);
	const outline = await byHand(all, { 0: "outline" });
	assert.deepEqual((await show(outline, 3)).slice(0, 9), ["Row Labels|Kind|Sum of Amt", "East||3", "|A|3", "|2025|3", "North||15", "|A|7", "|2024|5", "|2025|2", "|B|8"]);
	await settled(outline, 3);
	const inner = await byHand({ spec: { rows: [0, 1, 2], layout: "tabular" } }, { 1: "compact" });
	assert.deepEqual((await show(inner, 3)).slice(0, 10), ["Row Labels|Kind|Sum of Amt", "East|A|3", "|2025|3", "East Total||3", "North|A|7", "|2024|5", "|2025|2", "|B|8", "|2025|8", "North Total||15"]);
	await settled(inner, 3);
	const s = (await readWorkbook(inner, parseXml)), at = s.sheets.find((x) => x.name === P)!;
	assert.equal(s.styles?.[at.cells.get("B5")!.style ?? 0]?.indent, 1);
	// Picking a layout gives it to them all; other changes and Refresh keep each one's.
	assert.deepEqual((await show(await change(tab, { layout: "compact" }), 2)).slice(0, 4), ["Row Labels|Sum of Amt", "East|3", "A|3", "2025|3"]);
	assert.deepEqual((await show(await change(tab, { rows: [0, 1] }), 2)).slice(0, 4), ["Row Labels|Sum of Amt", "East|3", "A|3", "North|15"]);
	const more = await refreshPivots(await applyEdits(tab, [{ sheet: S, ref: "J2", value: "West" }], parseXml, serialize), parseXml, serialize);
	assert.equal(more.report.relaid.length, 1, more.report.skipped.join());
	assert.deepEqual((await show(more.bytes, 3)).slice(-4), ["West||5", "A|2024|5", "A Total||5", "Grand Total||31"]);
});

void test("merged labels are merged as Excel merges them, and follow the pivot table", async () => {
	const merged = async (b: Uint8Array) => ((await readWorkbook(b, parseXml)).sheets.find((x) => x.name === P)!.merges ?? []).map((m) => `${String.fromCharCode(64 + m.c1)}${m.r1}:${String.fromCharCode(64 + m.c2)}${m.r2}`).sort().join(" ");
	const as = (s: string) => s.split(" ").sort().join(" ");
	const deep = await made({ merge: true, spec: { rows: [0, 1, 2], cols: [4], layout: "tabular" } });
	assert.equal(await merged(deep), as("A19:C19 B6:C6 B8:B9 B10:C10 B12:C12 B15:C15 B17:C17 A5:A6 A7:C7 A8:A12 A13:C13 A14:A17 A18:C18"));
	await settled(deep, 10);
	const across = await made({ merge: true, spec: { rows: [0], cols: [2, 1], layout: "tabular", values: [AMT, QTY] } });
	assert.equal(await merged(across), as("N4:N6 O4:O6 B5:C5 D5:E5 H5:I5 J5:K5 B4:E4 F4:F6 G4:G6 H4:K4 L4:L6 M4:M6"));
	await settled(across, 15);
	const onRows = await made({ merge: true, spec: { rows: [0, 1], layout: "tabular", values: [AMT, QTY], valuesOnRows: true } });
	assert.equal(await merged(onRows), as("A14:A17 A18:C18 A19:C19 A20:C20 A21:C21 B4:B5 B8:B9 B10:B11 B14:B15 B16:B17 A4:A5 A6:C6 A7:C7 A8:A11 A12:C12 A13:C13"));
	await settled(onRows, 4);
	assert.equal(await merged(await made({ merge: true, spec: { cols: [2], values: [AMT, QTY] } })), "B4:C4 D4:E4 F4:F5 G4:G5");
	assert.equal(await merged(await made({ merge: true, spec: { rows: [0, 1, 2], layout: "outline" } })), "");
	const wb = await readWorkbook(deep, parseXml), look = (ref: string) => wb.styles?.[wb.sheets.find((x) => x.name === P)!.cells.get(ref)!.style ?? 0];
	assert.deepEqual([look("A8")?.align, look("A8")?.valign], ["center", "center"]);
	// A new region has its labels merged and centred too; those merged where it no longer is come apart.
	const more = await refreshPivots(await applyEdits(deep, [{ sheet: S, ref: "J5", value: "West" }], parseXml, serialize), parseXml, serialize);
	assert.equal(more.report.relaid.length, 1, more.report.skipped.join());
	assert.equal(await merged(more.bytes), as("A5:A9 B5:B6 B7:C7 B9:C9 A10:C10 A11:A14 B12:C12 B14:C14 A15:C15 A16:A17 B17:C17 A18:C18 A19:C19"));
	assert.equal((await refreshPivots(more.bytes, parseXml, serialize)).report.changed, 0);
	assert.equal(await merged(await change(more.bytes, {})), await merged(more.bytes));
	assert.equal(await merged(await change(deep, { rows: [0, 1], cols: [] })), "A11:B11 A12:B12 A5:B5 A6:A7 A8:B8 A9:A10");
	assert.equal(await merged(await change(deep, { layout: "compact", cols: [] })), "");
});

void test("a pivot table over whole columns, all but a few of their rows blank, is still laid out", async () => {
	const rows = Array.from({ length: 1.2e5 }, () => [0, 0]);
	const f = { name: "F", label: () => "a", text: () => "a", subtotal: true, top: true, list: [0] };
	const o = { form: "compact" as const, colCompact: true, rows: [f, f], cols: [], rowLeaves: rows, colLeaves: [], values: ["Sum"], grandRow: true, grandCol: true, headers: true, valuesRow: false, words: WORDS };
	for (const all of [false, true]) {
		const l = layoutPivot({ ...o, rows: [f, { ...f, all }] });
		assert.equal(typeof l === "string" ? l : l.rows.length, 3);
	}
});
