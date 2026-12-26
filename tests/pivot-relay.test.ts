// Pivot tables laid out again: by a refresh when the items change, by a slicer on a row field, and by changing their
// fields in each of Excel's layouts.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import type { CellValue } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot } from "../src/pivot-create";
import type { PivotPlace, PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { pickPivotSlicer, refreshPivots } from "../src/pivot-refresh";
import { Calculator } from "../src/calc";
import { salesBook, salesPivot, SALES } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const DEF = "xl/pivotTables/pivotTable1.xml", CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
const SUM = [{ field: 3, fn: "sum" as const }];
const set = (b: Uint8Array, cells: Record<string, CellValue>, sheet = "Net Worth") => applyEdits(b, Object.entries(cells).map(([ref, value]) => ({ sheet, ref, value })), parseXml, serialize);
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)!.async("string");
const patch = async (b: Uint8Array, changes: Record<string, (x: string) => string>) => {
	const zip = await JSZip.loadAsync(b);
	for (const [name, f] of Object.entries(changes)) zip.file(name, f(await zip.file(name)!.async("string")));
	return zip.generateAsync({ type: "uint8array" });
};
/** What the pivot table shows, a line for each row, and the cells under it, which must be empty. */
async function shown(b: Uint8Array, sheet: string, n = 0): Promise<string[]> {
	const wb = await readWorkbook(b, parseXml), p = wb.pivots!.filter((x) => x.sheet === sheet)[n]!;
	const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(p.ref)!, s = wb.sheets.find((x) => x.name === sheet)!;
	const row = (r: number) => Array.from({ length: m[3]!.charCodeAt(0) - m[1]!.charCodeAt(0) + 1 }, (_, i) => {
		const v = s.cells.get(`${String.fromCharCode(m[1]!.charCodeAt(0) + i)}${r}`)?.value ?? "";
		return typeof v === "number" ? Math.round(v * 1e4) / 1e4 : v;
	}).join("|");
	assert.equal(row(Number(m[4]) + 1).replace(/\|/g, ""), "", "a row left under the pivot table");
	return Array.from({ length: Number(m[4]) - Number(m[2]) + 1 }, (_, i) => row(Number(m[2]) + i));
}
/** The lists of a pivot table say how many they have, its lines name items it lists, and a second refresh does nothing. */
async function sound(b: Uint8Array): Promise<void> {
	const zip = await JSZip.loadAsync(b);
	for (const name of Object.keys(zip.files).filter((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n))) {
		const root = parseXml(await zip.file(name)!.async("string")).documentElement;
		const kids = (e: Element) => Array.from(e.childNodes).filter((x): x is Element => x.nodeType === 1);
		for (const e of Array.from(root.getElementsByTagName("*"))) if (e.getAttribute("count") && !["reference", "references"].includes(e.localName)) assert.equal(kids(e).length, Number(e.getAttribute("count")), `${name} ${e.localName}`);
		const lists = kids(kids(root).find((e) => e.localName === "pivotFields")!).map((f) => Array.from(f.getElementsByTagName("item")));
		for (const [fields, lines] of [["rowFields", "rowItems"], ["colFields", "colItems"]] as const) {
			const order = Array.from(root.getElementsByTagName(fields)[0]?.getElementsByTagName("field") ?? []).map((f) => Number(f.getAttribute("x")));
			for (const i of Array.from(root.getElementsByTagName(lines)[0]!.getElementsByTagName("i"))) {
				if (i.getAttribute("t") === "grand") continue;
				Array.from(i.getElementsByTagName("x")).forEach((x, k) => {
					const f = order[k + Number(i.getAttribute("r") ?? 0)];
					if (f === undefined || f < 0) return;
					const it = lists[f]![Number(x.getAttribute("v") ?? 0)];
					assert.ok(it?.getAttribute("x") && it.getAttribute("h") !== "1" && !it.getAttribute("m"), `${name} ${lines}`);
				});
			}
		}
	}
	const again = await refreshPivots(b, parseXml, serialize);
	assert.deepEqual([again.report.changed, again.report.relaid, again.report.newItems, again.report.skipped], [0, [], [], []]);
	assert.equal(again.bytes, b);
}
const refresh = async (b: Uint8Array) => {
	const r = await refreshPivots(b, parseXml, serialize);
	await sound(r.bytes);
	return r;
};
const at = (name: string, sheet: string, more: Partial<PivotPlace> = {}): PivotPlace => ({ sheet, row: 1, col: 1, name, ...more });

test("Refresh gives new items their rows and columns, last, and takes out those that are gone", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0, 1], cols: [2], values: SUM }, parseXml, serialize);
	const start = await shown(bytes, sheet);
	// East is gone; Midway comes last, with a year and a kind of its own, as no field has a sort saved.
	const r = await refresh(await set(bytes, { J5: "Midway", K5: "C", L5: 2023 }));
	assert.deepEqual([r.report.relaid, r.report.newItems], [["PivotTable1"], []]);
	assert.deepEqual(await shown(r.bytes, sheet), ["Sum of Amt|Column Labels|||", "Row Labels|2024|2025|2023|Grand Total", "North|5|10||15", "A|5|2||7", "B||8||8", "South|13|||13", "A|1|||1", "B|12|||12", "Midway|||3|3", "C|||3|3", "Grand Total|18|10|3|31"]);
	// The items keep their places in the cache, where slicers name them.
	assert.match(await part(r.bytes, CACHE), /<s v="North"\/><s v="South"\/><s v="East"[^>]*\/><s v="Midway"\/>/);
	// Put back, it's as it was, formats too.
	const back = await refresh(await set(r.bytes, { J5: "East", K5: "A", L5: 2025 }));
	assert.deepEqual(await shown(back.bytes, sheet), start);
	const styles = async (b: Uint8Array) => { const w = await readWorkbook(b, parseXml), c = w.sheets.find((s) => s.name === sheet)!.cells; return ["A5", "A6", "A7", "B6", "D8"].map((k) => { const y = w.styles?.[c.get(k)?.style ?? 0]; return [y?.align, y?.indent, y?.fmt]; }); };
	assert.deepEqual(await styles(back.bytes), await styles(bytes));
});

test("formulas that read a pivot table and GETPIVOTDATA follow it when it's laid out again", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const asked = await applyEdits(bytes, [{ sheet, ref: "E1", value: null, formula: 'GETPIVOTDATA("Sum of Amt",$A$3,"Region","Midway")' }, { sheet, ref: "E2", value: null, formula: "SUM(B4:B20)/2" }], parseXml, serialize);
	const r = await refresh(await set(asked, { J3: "Midway" }));
	const calc = new Calculator(await readWorkbook(r.bytes, parseXml));
	assert.deepEqual([calc.value(sheet, "E1"), calc.value(sheet, "E2")], [12, 31]);
	calc.free();
});

test("a new item goes last in a field put in order by hand, and a field sorted Z to A stays so", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const items = /<items count="4">.*?<\/items>/;
	const hand = await patch(bytes, { [DEF]: (x) => x.replace(items, '<items count="4"><item x="1"/><item x="0"/><item x="2"/><item t="default"/></items>') });
	const byHand = await refreshPivots(await set(await set(hand, { A4: "South", B4: 13, A5: "North", B5: 15, A6: "East", B6: 3 }, sheet), { J7: "Alpha" }), parseXml, serialize);
	assert.deepEqual((await shown(byHand.bytes, sheet)).map((l) => l.split("|")[0]), ["Row Labels", "South", "North", "East", "Alpha", "Grand Total"]);
	await sound(byHand.bytes);
	// With no sort saved it's last even when the others are A to Z, and stays there when the fields change; sorted, it's in its place.
	const plain = await refresh(await set(bytes, { J7: "Alpha" }));
	assert.deepEqual((await shown(plain.bytes, sheet)).map((l) => l.split("|")[0]), ["Row Labels", "East", "North", "South", "Alpha", "Grand Total"]);
	const f = await pivotFieldsAt(plain.bytes, sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const across = await changePivot(plain.bytes, sheet, 4, 1, { ...f.spec, cols: [1] }, parseXml, serialize);
	assert.deepEqual((await shown(across.bytes, sheet)).slice(2).map((l) => l.split("|")[0]), ["East", "North", "South", "Alpha", "Grand Total"]);
	const sorted = await refresh(await set(await patch(bytes, { [DEF]: (x) => x.replace('<pivotField axis="axisRow"', '<pivotField axis="axisRow" sortType="ascending"') }), { J7: "Alpha" }));
	assert.deepEqual((await shown(sorted.bytes, sheet)).map((l) => l.split("|")[0]), ["Row Labels", "Alpha", "East", "North", "South", "Grand Total"]);
	const down = await createPivot(await salesBook(parseXml, serialize), { sheet: "Net Worth", rect: SALES, rows: [0], cols: [], values: SUM }, parseXml, serialize, at("P", "Budget", { row: 40, fieldOptions: new Map([["region", { sortType: "descending" }]]) })).catch((e: Error) => e);
	assert.ok(!(down instanceof Error), String(down));
	const r = await refresh(await set(down.bytes, { J7: "Pole" }));
	assert.deepEqual((await shown(r.bytes, "Budget")).map((l) => l.split("|")[0]), ["Row Labels", "South", "Pole", "North", "East", "Grand Total"]);
});

test("a pivot table that would grow over cells that aren't empty is left as it is, saying which", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const near = await set(await set(bytes, { B8: "mine" }, sheet), { J7: "Pole" });
	const r = await refreshPivots(near, parseXml, serialize);
	assert.deepEqual([r.report.relaid, r.report.skipped], [[], ["PivotTable1: The pivot table would grow over B8, which isn't empty. Move what's there, or the pivot table, first."]]);
	const cells = (await readWorkbook(r.bytes, parseXml)).sheets.find((s) => s.name === sheet)!.cells;
	assert.deepEqual([cells.get("B8")?.value, cells.get("A7")?.value, cells.get("B7")?.value], ["mine", "Grand Total", 31]);
});

test("pivot tables that share a cache are each laid out with its new items", async () => {
	const one = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const zip = await JSZip.loadAsync(one.bytes);
	// A second pivot table on the same cache, under the first's sheet's columns F and G.
	zip.file("xl/pivotTables/pivotTable2.xml", (await zip.file(DEF)!.async("string")).replace('name="PivotTable1"', 'name="Second"').replace('ref="A3:B7"', 'ref="F3:G7"'));
	zip.file("xl/pivotTables/_rels/pivotTable2.xml.rels", await zip.file("xl/pivotTables/_rels/pivotTable1.xml.rels")!.async("string"));
	const rels = Object.keys(zip.files).filter((n) => /worksheets\/_rels\/.+\.rels$/.test(n));
	for (const n of rels) { const x = await zip.file(n)!.async("string"); if (x.includes("pivotTable1.xml")) zip.file(n, x.replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable2.xml"/></Relationships>')); }
	zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace("</Types>", '<Override PartName="/xl/pivotTables/pivotTable2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>'));
	const both = await set(await zip.generateAsync({ type: "uint8array" }), { F3: "Row Labels", G3: "Sum of Amt", F4: "East", G4: 3, F5: "North", G5: 15, F6: "South", G6: 13, F7: "Grand Total", G7: 31 }, one.sheet);
	await sound(both);
	const r = await refresh(await set(both, { J3: "Alpha" }));
	assert.deepEqual(r.report.relaid, ["PivotTable1", "Second"]);
	const want = ["Row Labels|Sum of Amt", "East|3", "North|15", "South|1", "Alpha|12", "Grand Total|31"];
	assert.deepEqual([await shown(r.bytes, one.sheet, 0), await shown(r.bytes, one.sheet, 1)], [want, want]);
});

test("Excel's words in another language stay when the pivot table is laid out again", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [2], values: SUM }, parseXml, serialize);
	const german = await set(bytes, { B3: "Spaltenbeschriftungen", A4: "Zeilenbeschriftungen", D4: "Gesamtergebnis", A8: "Gesamtergebnis" }, sheet);
	await sound(german);
	const r = await refresh(await set(german, { J5: "", L3: 2023 }));
	assert.deepEqual(await shown(r.bytes, sheet), ["Sum of Amt|Spaltenbeschriftungen|||", "Zeilenbeschriftungen|2024|2025|2023|Gesamtergebnis", "North|5|10||15", "South|1||12|13", "(blank)||3||3", "Gesamtergebnis|6|13|12|31"]);
	const f = await pivotFieldsAt(german, sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const c = await changePivot(german, sheet, 4, 1, { ...f.spec, rows: [1] }, parseXml, serialize);
	assert.deepEqual([(await shown(c.bytes, sheet))[1], (await shown(c.bytes, sheet)).at(-1)], ["Zeilenbeschriftungen|2024|2025|Gesamtergebnis", "Gesamtergebnis|18|13|31"]);
});

test("a slicer on a row field lays the pivot table out with the items picked", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0, 1], cols: [], values: SUM }, parseXml, serialize);
	const zip = await JSZip.loadAsync(bytes);
	const tab = /sheetId="(\d+)"/.exec(new RegExp(`<sheet [^>]*name="${sheet}"[^>]*>`).exec(await zip.file("xl/workbook.xml")!.async("string"))![0])![1];
	zip.file("xl/slicerCaches/slicerCache1.xml", `<slicerCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" name="S" sourceName="Region"><pivotTables><pivotTable tabId="${tab}" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="1"><items count="3"><i x="2" s="1"/><i x="0" s="1"/><i x="1" s="1"/></items></tabular></data></slicerCacheDefinition>`);
	const start = await zip.generateAsync({ type: "uint8array" }), before = await shown(start, sheet);
	const south = await pickPivotSlicer(start, "S", [1], parseXml, serialize);
	assert.deepEqual(await shown(south.bytes, sheet), ["Row Labels|Sum of Amt", "South|13", "A|1", "B|12", "Grand Total|13"]);
	assert.equal(((await part(south.bytes, DEF)).match(/ h="1"/g) ?? []).length, 2);
	await sound(south.bytes);
	const all = await pickPivotSlicer(south.bytes, "S", [0, 1, 2], parseXml, serialize);
	assert.deepEqual(await shown(all.bytes, sheet), before);
	assert.doesNotMatch(await part(all.bytes, DEF), / h="1"/);
	// Its rows can't be laid out (page breaks after items, saved in the sheet): refused, and nothing is saved.
	const field = (x: string) => x.replace('axis="axisRow"', 'axis="axisRow" insertPageBreak="1"'), shown1 = `xl/worksheets/sheet${Object.keys(zip.files).filter((k) => /worksheets\/sheet\d+\.xml$/.test(k)).length}.xml`;
	const breaks = await patch(start, { [DEF]: field, [shown1]: (x) => x.replace("</worksheet>", '<rowBreaks count="1" manualBreakCount="1"><brk id="5" max="16383" man="1" pt="1"/></rowBreaks></worksheet>') });
	await assert.rejects(pickPivotSlicer(breaks, "S", [1], parseXml, serialize), /page breaks/);
	// Without breaks in the sheet, as Excel for the web saves it, there's nothing to move.
	assert.deepEqual(await shown((await pickPivotSlicer(await patch(start, { [DEF]: field }), "S", [1], parseXml, serialize)).bytes, sheet), ["Row Labels|Sum of Amt", "South|13", "A|1", "B|12", "Grand Total|13"]);
});

test("a new pivot table can be in outline or tabular form, its totals where they're wanted, and is changed from one to another", async () => {
	const spec = { rows: [0, 1], cols: [], values: SUM };
	const tabular = await salesPivot({ ...spec, layout: "tabular" }, parseXml, serialize);
	assert.deepEqual(await shown(tabular.bytes, tabular.sheet), ["Region|Kind|Sum of Amt", "East|A|3", "East Total||3", "North|A|7", "|B|8", "North Total||15", "South|A|1", "|B|12", "South Total||13", "Grand Total||31"]);
	await sound(tabular.bytes);
	const def = await part(tabular.bytes, DEF);
	assert.match(def, /<pivotField axis="axisRow" compact="0" outline="0" showAll="0">/);
	assert.match(def, / compact="0" compactData="0"/);
	assert.doesNotMatch(/<pivotTableDefinition[^>]*>/.exec(def)![0], /outline/);
	const outline = await salesPivot({ ...spec, layout: "outline", subtotals: "bottom", grandRow: false }, parseXml, serialize);
	assert.deepEqual(await shown(outline.bytes, outline.sheet), ["Region|Kind|Sum of Amt", "East||", "|A|3", "East Total||3", "North||", "|A|7", "|B|8", "North Total||15", "South||", "|A|1", "|B|12", "South Total||13"]);
	await sound(outline.bytes);
	// Read back as made, then to compact with no subtotals and years across.
	const f = await pivotFieldsAt(tabular.bytes, tabular.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual([f.spec.layout, f.spec.subtotals, f.spec.grandRow, f.spec.grandCol], ["tabular", "top", true, true]);
	const c = await changePivot(tabular.bytes, tabular.sheet, 4, 1, { ...f.spec, layout: "compact", subtotals: "off", cols: [2], grandCol: false }, parseXml, serialize);
	assert.deepEqual(await shown(c.bytes, tabular.sheet), ["Sum of Amt|Column Labels|", "Row Labels|2024|2025", "East||", "A||3", "North||", "A|5|2", "B||8", "South||", "A|1|", "B|12|", "Grand Total|18|13"]);
	await sound(c.bytes);
	// New items get their lines in each form.
	const r = await refresh(await set(tabular.bytes, { J5: "Midway" }));
	assert.deepEqual((await shown(r.bytes, tabular.sheet)).slice(-3), ["Midway|A|3", "Midway Total||3", "Grand Total||31"]);
});

test("values as shares, running totals, ranks and differences", async () => {
	const spec: Omit<PivotSpec, "sheet" | "rect"> = { rows: [0], cols: [2], values: SUM };
	const lines = async (show: { as: string; base?: number; item?: CellValue }) => {
		const p = await salesPivot({ ...spec, values: [{ field: 3, fn: "sum", show }] }, parseXml, serialize);
		await sound(p.bytes);
		const f = await pivotFieldsAt(p.bytes, p.sheet, 4, 1, parseXml);
		assert.ok(typeof f !== "string", String(f));
		assert.deepEqual([f.spec.values[0]!.show!.as, f.spec.values[0]!.show!.base], [show.as, show.base]);
		return (await shown(p.bytes, p.sheet)).slice(2);
	};
	// East 2025 3; North 5, 10; South 13 in 2024. 31 in all.
	assert.deepEqual(await lines({ as: "percentOfTotal" }), ["East|0|0.0968|0.0968", "North|0.1613|0.3226|0.4839", "South|0.4194|0|0.4194", "Grand Total|0.5806|0.4194|1"]);
	assert.deepEqual(await lines({ as: "percentOfRow" }), ["East|0|1|1", "North|0.3333|0.6667|1", "South|1|0|1", "Grand Total|0.5806|0.4194|1"]);
	assert.deepEqual(await lines({ as: "percentOfCol" }), ["East|0|0.2308|0.0968", "North|0.2778|0.7692|0.4839", "South|0.7222|0|0.4194", "Grand Total|1|1|1"]);
	assert.deepEqual(await lines({ as: "runTotal", base: 0 }), ["East|0|3|3", "North|5|13|18", "South|18|13|31", "Grand Total|||"]);
	const pct = await salesPivot({ ...spec, values: [{ field: 3, fn: "sum", show: { as: "percentOfTotal" } }] }, parseXml, serialize);
	assert.match(await part(pct.bytes, DEF), /<dataField name="Sum of Amt" fld="3" showDataAs="percentOfTotal" baseField="0" baseItem="0" numFmtId="10"\/>/);
	const rank = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum", show: { as: "rankDescending", base: 0 } }] }, parseXml, serialize);
	assert.match(await part(rank.bytes, DEF), /baseItem="0"><extLst><ext uri="\{E15A36E0[^>]*><x14:dataField pivotShowAs="rankDescending"\/><\/ext><\/extLst><\/dataField>/);
	assert.deepEqual(await shown(rank.bytes, rank.sheet), ["Row Labels|Sum of Amt", "East|3", "North|1", "South|2", "Grand Total|"]);
	// Back to plain amounts: no longer a percentage's format.
	const f = await pivotFieldsAt(pct.bytes, pct.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string");
	assert.doesNotMatch(await part((await changePivot(pct.bytes, pct.sheet, 4, 1, { ...f.spec, values: SUM }, parseXml, serialize)).bytes, DEF), /numFmtId|showDataAs/);
	await assert.rejects(salesPivot({ ...spec, values: [{ field: 3, fn: "sum", show: { as: "runTotal", base: 1 } }] }, parseXml, serialize), /worked out along a field/);
});

test("fields change with blank rows, repeated labels, renamed and hidden items, hidden headings and Excel's own words for empty", async () => {
	const book = await salesBook(parseXml, serialize), spec: PivotSpec = { sheet: "Net Worth", rect: SALES, rows: [0, 1], cols: [], values: SUM };
	const make = async (s: Partial<PivotSpec>, more: Partial<PivotPlace>) => (await createPivot(book, { ...spec, ...s }, parseXml, serialize, at("P", "Budget", { row: 40, ...more }))).bytes;
	const change = async (b: Uint8Array, s: Partial<PivotSpec>) => {
		await sound(b);
		const f = await pivotFieldsAt(b, "Budget", 43, 1, parseXml);
		assert.ok(typeof f !== "string", String(f));
		const out = await changePivot(b, "Budget", 43, 1, { ...f.spec, ...s }, parseXml, serialize);
		await sound(out.bytes);
		return { lines: await shown(out.bytes, "Budget"), def: await part(out.bytes, DEF) };
	};
	const blank = await change(await make({}, { fieldOptions: new Map([["region", { insertBlankRow: "1" }]]) }), { values: [{ field: 3, fn: "max" }] });
	assert.deepEqual(blank.lines, ["Row Labels|Max of Amt", "East|3", "A|3", "|", "North|8", "A|5", "B|8", "|", "South|12", "A|1", "B|12", "|", "Grand Total|12"]);
	assert.match(blank.def, /<i t="blank"/);
	const fill = await change(await make({ layout: "tabular", subtotals: "off" }, { fill: new Set(["region"]) }), { values: [{ field: 3, fn: "max" }] });
	assert.deepEqual(fill.lines, ["Region|Kind|Max of Amt", "East|A|3", "North|A|5", "North|B|8", "South|A|1", "South|B|12", "Grand Total||12"]);
	assert.match(fill.def, /fillDownLabels="1"/);
	const named = await change(await make({ rows: [0] }, { itemNames: new Map([["region", new Map([["snorth", "The north"]])]]), filtered: new Map([["region", { hidden: new Set(["seast"]), shown: new Set(["snorth", "ssouth"]), one: false }]]) }), { rows: [0, 1], cols: [] });
	assert.deepEqual(named.lines, ["Row Labels|Sum of Amt", "South|13", "A|1", "B|12", "The north|15", "A|7", "B|8", "Grand Total|28"]);
	assert.match(named.def, /<item n="The north" x="0"\/>/);
	assert.match(named.def, /<item h="1" x="2"\/>/);
	const bare = await change(await make({ rows: [0] }, { options: { dataCaption: "Values", showHeaders: "0" } }), { rows: [1] });
	assert.deepEqual(bare.lines, ["|Sum of Amt", "A|11", "B|20", "Grand Total|31"]);
	const empty = await change(await make({ rows: [0], cols: [2] }, { options: { dataCaption: "Values", missingCaption: "none" } }), { rows: [1] });
	assert.deepEqual(empty.lines, ["Sum of Amt|Column Labels||", "Row Labels|2024|2025|Grand Total", "A|6|5|11", "B|12|8|20", "Grand Total|18|13|31"]);
	const words = await make({ rows: [0], cols: [2] }, { options: { dataCaption: "Values", missingCaption: "none" } });
	assert.deepEqual((await shown(words, "Budget")).slice(2, 5), ["East|none|3|3", "North|5|10|15", "South|13|none|13"]);
});

test("Excel's own tabular pivot table with a grand total hidden and a field sorted Z to A has its fields changed", async () => {
	const file = new Uint8Array(readFileSync("tests/fixtures/pivot-stale.xlsx"));
	const f = await pivotFieldsAt(file, "Sheet2", 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual([f.spec.layout, f.spec.subtotals, f.spec.grandRow], ["tabular", "off", false]);
	const same = await changePivot(file, "Sheet2", 4, 1, f.spec, parseXml, serialize);
	assert.deepEqual((await shown(same.bytes, "Sheet2")), ["Name|Type|Sum of Price", "X1|A|101", "X2|B|200", "X3|B|150", "X4|C|100", "X5|A|50"]);
	const lines = (d: string) => ["rowItems", "colItems", "rowFields", "location"].map((t) => new RegExp(`<${t}[ >].*?(?:</${t}>|/>)`).exec(d)![0]);
	assert.deepEqual(lines(await part(same.bytes, DEF)), lines(await part(file, DEF)));
	const other = await changePivot(file, "Sheet2", 4, 1, { ...f.spec, rows: [1, 0] }, parseXml, serialize);
	assert.deepEqual(await shown(other.bytes, "Sheet2"), ["Type|Name|Sum of Price", "C|X4|100", "B|X2|200", "|X3|150", "A|X1|101", "|X5|50"]);
	await sound(other.bytes);
});

test("fields change when the source is a table or a defined name, which stays the source", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const named = await patch(bytes, {
		[CACHE]: (x) => x.replace(/<worksheetSource [^>]*\/>/, '<worksheetSource name="Sales"/>'),
		"xl/workbook.xml": (x) => (x.includes("<definedNames>") ? x.replace("<definedNames>", `<definedNames><definedName name="Sales">'Net Worth'!$J$1:$N$7</definedName>`) : x.replace("</sheets>", `</sheets><definedNames><definedName name="Sales">'Net Worth'!$J$1:$N$7</definedName></definedNames>`)),
	});
	const f = await pivotFieldsAt(named, sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual(f.spec.rect, SALES);
	const out = await changePivot(named, sheet, 4, 1, { ...f.spec, rows: [1] }, parseXml, serialize);
	assert.deepEqual(await shown(out.bytes, sheet), ["Row Labels|Sum of Amt", "A|11", "B|20", "Grand Total|31"]);
	const zip = await JSZip.loadAsync(out.bytes);
	assert.match(await zip.file(Object.keys(zip.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!)!.async("string"), /<worksheetSource name="Sales"\/>/);
	const lost = await patch(named, { "xl/workbook.xml": (x) => x.replace("$J$1:$N$7", "$J$1:$N$7,'Net Worth'!$P$1") });
	assert.match(String(await pivotFieldsAt(lost, sheet, 4, 1, parseXml)), /isn't one block of cells/);
});

test("an item picked in a filter stays picked when the fields change, and items sorted by their totals are sorted again", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], pages: [1], values: SUM }, parseXml, serialize);
	const place = at("P", "Budget", { row: 40, filtered: new Map([["kind", { hidden: new Set(["sa"]), shown: new Set(["sb"]), one: true }]]) });
	const picked = (await createPivot(bytes, { sheet: "Net Worth", rect: SALES, rows: [0], cols: [], pages: [1], values: SUM }, parseXml, serialize, place)).bytes;
	const f = await pivotFieldsAt(picked, "Budget", 43, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const out = (await changePivot(picked, "Budget", 43, 1, { ...f.spec, rows: [2] }, parseXml, serialize)).bytes;
	assert.deepEqual(await shown(out, "Budget"), ["Row Labels|Sum of Amt", "2024|12", "2025|8", "Grand Total|20"]);
	assert.equal((await readWorkbook(out, parseXml)).sheets.find((s) => s.name === "Budget")!.cells.get("B40")?.value, "B");

	const scope = '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference></references></pivotArea></autoSortScope>';
	const byTotal = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	// North 15, South 13, East 3, as Excel saves them sorted largest first.
	const sorted = await set(await patch(byTotal.bytes, { [DEF]: (x) => x.replace('axis="axisRow" showAll="0"', 'axis="axisRow" showAll="0" sortType="descending"').replace("</items></pivotField>", `</items>${scope}</pivotField>`).replace(/<rowItems.*?<\/rowItems>/, '<rowItems count="4"><i><x v="1"/></i><i><x v="2"/></i><i><x/></i><i t="grand"><x/></i></rowItems>') }), { A4: "North", B4: 15, A5: "South", B5: 13, A6: "East", B6: 3 }, byTotal.sheet);
	await sound(sorted);
	const r = await refresh(await set(sorted, { M5: 14 }));
	assert.deepEqual(await shown(r.bytes, byTotal.sheet), ["Row Labels|Sum of Amt", "North|15", "East|14", "South|13", "Grand Total|42"]);
	const g = await pivotFieldsAt(sorted, byTotal.sheet, 4, 1, parseXml);
	assert.ok(typeof g !== "string", String(g));
	const kept = await changePivot(sorted, byTotal.sheet, 4, 1, { ...g.spec, grandRow: false }, parseXml, serialize);
	assert.deepEqual(await shown(kept.bytes, byTotal.sheet), ["Row Labels|Sum of Amt", "North|15", "South|13", "East|3"]);
});

test("a pivot table with dates or a blank in its rows is one the grid knows, and GETPIVOTDATA keeps what it can't look up", async () => {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: SUM }, parseXml, serialize);
	const r = await refresh(await set(bytes, { J5: null }));
	const p = (await readWorkbook(r.bytes, parseXml)).pivots![0]!;
	assert.deepEqual([p.ref, p.fields, new Map(p.cells).get("sum of amt|region=(blank)")], ["A3:B7", ["region"], "B6"]);
	const dated = await patch(bytes, { [CACHE]: (x) => x.replace('<s v="North"/><s v="South"/><s v="East"/>', '<d v="2026-01-05T00:00:00"/><d v="2026-01-06T00:00:00"/><d v="2026-01-07T00:00:00"/>') });
	const d = (await readWorkbook(dated, parseXml)).pivots![0]!;
	assert.deepEqual([d.sheet, d.ref, d.fields, d.cells], [sheet, "A3:B7", [], [["sum of amt", "B7"], ["amt", "B7"]]]);
});
