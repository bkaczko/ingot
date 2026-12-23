import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot, PivotError } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));

async function made(): Promise<{ bytes: Uint8Array; sheet: string }> {
	const rows: (string | number | null)[][] = [["Region", "Kind", "Year", "Amt"],
		["North", "A", 2025, 5], ["South", "B", 2026, 12], ["North", "B", 2025, 8], ["East", "A", 2026, 3], ["South", "A", 2025, 1],
		["North", "A", 2026, 7], ["East", "B", 2025, 4], ["South", "B", 2025, 6], ["North", "B", 2026, 2], ["East", "A", 2025, 9]];
	const src = await applyEdits(fixture("openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKLM"[j]}${i + 1}`, value }))), parseXml, serialize);
	return createPivot(src, { sheet: "Net Worth", rect: { r1: 1, c1: 10, r2: 11, c2: 13 }, rows: [0, 1], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize);
}
const grid = async (bytes: Uint8Array, sheet: string, n: number, m: number) => {
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	return Array.from({ length: n }, (_, r) => Array.from({ length: m }, (_, c) => {
		const v = s.cells.get(`${String.fromCharCode(65 + c)}${r + 1}`)?.value ?? null;
		return typeof v === "number" ? Math.round(v * 1e6) / 1e6 : v;
	}));
};

test("a pivot table's fields are read, changed and laid out again in its place, the old one gone", async () => {
	const { bytes, sheet } = await made();
	const f = await pivotFieldsAt(bytes, sheet, 5, 2, parseXml);
	assert.ok(typeof f !== "string", String(f));
	assert.deepEqual([f.spec.rows, f.spec.cols, f.spec.values, f.spec.pages, f.headings, f.ref], [[0, 1], [], [{ field: 3, fn: "sum" }], [], ["Region", "Kind", "Year", "Amt"], "A3:B13"]);
	assert.equal(await pivotFieldsAt(bytes, sheet, 20, 2, parseXml), "Select a cell of a pivot table first.");
	const out = await changePivot(bytes, sheet, 5, 2, { ...f.spec, rows: [0], cols: [1], values: [{ field: 3, fn: "sum" }, { field: 3, fn: "average" }], pages: [2] }, parseXml, serialize);
	assert.equal(out.ref, "A3:G9");
	assert.deepEqual(await grid(out.bytes, sheet, 13, 7), [
		["Year", "(All)", null, null, null, null, null], [null, null, null, null, null, null, null],
		[null, "Column Labels", null, null, null, null, null],
		[null, "A", null, "B", null, "Total Sum of Amt", "Total Average of Amt"],
		["Row Labels", "Sum of Amt", "Average of Amt", "Sum of Amt", "Average of Amt", null, null],
		["East", 12, 6, 4, 4, 16, 5.333333], ["North", 12, 6, 10, 5, 22, 5.5], ["South", 1, 1, 18, 9, 19, 6.333333], ["Grand Total", 25, 5, 32, 6.4, 57, 5.7],
		// The old layout's last rows are cleared.
		[null, null, null, null, null, null, null], [null, null, null, null, null, null, null], [null, null, null, null, null, null, null], [null, null, null, null, null, null, null]]);
	const zip = await JSZip.loadAsync(out.bytes);
	assert.deepEqual(Object.keys(zip.files).filter((n) => /\.xml(\.rels)?$/.test(n) && /pivot/i.test(n)).sort(), ["xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotTables/_rels/pivotTable1.xml.rels", "xl/pivotTables/pivotTable1.xml"]);
	assert.equal((await zip.file("xl/workbook.xml")!.async("string")).match(/<pivotCache /g)?.length, 1);
	assert.equal((await zip.file("[Content_Types].xml")!.async("string")).match(/pivotTable\+xml/g)?.length, 1);
	assert.equal((await zip.file("xl/worksheets/_rels/sheet3.xml.rels")!.async("string")).match(/pivotTable"/g)?.length, 1);
	assert.equal((await refreshPivots(out.bytes, parseXml, serialize)).report.changed, 0);
	// Smaller again: what it covered before is cleared, formats too.
	const back = await changePivot(out.bytes, sheet, 6, 2, { ...f.spec, rows: [1], cols: [], values: [{ field: 3, fn: "sum" }], pages: [] }, parseXml, serialize);
	assert.equal(back.ref, "A3:B6");
	const s = (await readWorkbook(back.bytes, parseXml)).sheets.find((x) => x.name === sheet)!;
	assert.deepEqual([...s.cells].filter(([, c]) => c.value !== null).map(([k, c]) => `${k}=${c.value}`), ["A3=Row Labels", "B3=Sum of Amt", "A4=A", "B4=25", "A5=B", "B5=32", "A6=Grand Total", "B6=57"]);
});

test("a value's own name is kept, and a pivot table won't grow over cells that aren't empty", async () => {
	const { bytes, sheet } = await made();
	const zip = await JSZip.loadAsync(bytes);
	zip.file("xl/pivotTables/pivotTable1.xml", (await zip.file("xl/pivotTables/pivotTable1.xml")!.async("string")).replace('name="Sum of Amt"', 'name="Total spend"'));
	const named = await zip.generateAsync({ type: "uint8array" });
	const f = await pivotFieldsAt(named, sheet, 3, 1, parseXml);
	assert.ok(typeof f !== "string");
	const out = await changePivot(named, sheet, 3, 1, { ...f.spec, rows: [1] }, parseXml, serialize);
	assert.deepEqual((await grid(out.bytes, sheet, 3, 2))[2], ["Row Labels", "Total spend"]);
	const crowded = await applyEdits(bytes, [{ sheet, ref: "D5", value: "note" }], parseXml, serialize);
	await assert.rejects(changePivot(crowded, sheet, 3, 1, { ...f.spec, rows: [0], cols: [2] }, parseXml, serialize), (e: Error) => e instanceof PivotError && /grow over D5/.test(e.message));
});

test("pivot tables Ingot can't lay out again without losing something are refused, saying why", async () => {
	const why = async (name: string, sheet: string, row: number, col: number) => pivotFieldsAt(fixture(name), sheet, row, col, parseXml);
	const wb = async (name: string) => (await readWorkbook(fixture(name), parseXml)).pivots!;
	const first = async (name: string) => {
		const p = (await wb(name))[0]!;
		const m = /^([A-Z]+)(\d+)/.exec(p.ref)!;
		return why(name, p.sheet, Number(m[2]), m[1]!.charCodeAt(0) - 64);
	};
	assert.match(String(await first("pivot-dategroup.xlsx")), /grouped or calculated fields/);
	assert.match(String(await first("pivot-showas.xlsx")), /subtotals/);
	assert.match(String(await first("pivot-slicer.xlsx")), /slicer or timeline/);
	assert.match(String(await first("pivot-stale.xlsx")), /subtotals/);
	// Excel's own, plain: the same fields give the same pivot table.
	const plain = (await wb("poi-getpivotdata.xlsx"))[0]!;
	const f = await why("poi-getpivotdata.xlsx", plain.sheet, 8, 1);
	assert.ok(typeof f !== "string", String(f));
	const out = await changePivot(fixture("poi-getpivotdata.xlsx"), plain.sheet, 8, 1, f.spec, parseXml, serialize);
	assert.equal(out.ref, plain.ref);
	assert.equal((await refreshPivots(out.bytes, parseXml, serialize)).report.changed, 0);
});

test("a value's number format, renamed fields and its own headings are kept when the fields change", async () => {
	const { bytes, sheet } = await made();
	const zip = await JSZip.loadAsync(bytes);
	const def = (await zip.file("xl/pivotTables/pivotTable1.xml")!.async("string"))
		.replace('baseItem="0"/>', 'baseItem="0" numFmtId="4"/>')
		.replace('multipleFieldFilters="0"', 'multipleFieldFilters="0" rowHeaderCaption="Where" grandTotalCaption="All of it"')
		.replace(/(<pivotFields[^>]*>(?:<pivotField\b[^>]*?(?:\/>|>.*?<\/pivotField>)){2})<pivotField/, '$1<pivotField name="When"');
	zip.file("xl/pivotTables/pivotTable1.xml", def);
	const own = await zip.generateAsync({ type: "uint8array" });
	const f = await pivotFieldsAt(own, sheet, 3, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	const out = await changePivot(own, sheet, 3, 1, { ...f.spec, rows: [0], pages: [2] }, parseXml, serialize);
	const g = await grid(out.bytes, sheet, 9, 2);
	assert.deepEqual([g[0], g[2], g[6]], [["When", "(All)"], ["Where", "Sum of Amt"], ["All of it", 57]]);
	const after = await JSZip.loadAsync(out.bytes);
	const newDef = await after.file(Object.keys(after.files).find((k) => /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(k))!)!.async("string");
	assert.match(newDef, /numFmtId="4"/);
	assert.match(newDef, /rowHeaderCaption="Where"/);
	assert.match(newDef, /<pivotField [^>]*name="When"/);
	const s = (await readWorkbook(out.bytes, parseXml));
	const cell = s.sheets.find((x) => x.name === sheet)!.cells.get("B7")!;
	assert.equal(s.styles?.[cell.style ?? 0]?.fmt, "#,##0.00");
	assert.equal(cell.text, "57.00");
});

test("a pivot table's banded rows and Excel 2010's options are kept, and blank rows after items are refused", async () => {
	const { bytes, sheet } = await made();
	const p = "xl/pivotTables/pivotTable1.xml";
	const edit = async (f: (x: string) => string) => {
		const z = await JSZip.loadAsync(bytes);
		z.file(p, f(await z.file(p)!.async("string")));
		return z.generateAsync({ type: "uint8array" });
	};
	const ext = '<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotTableDefinition hideValuesRow="1"/></ext></extLst>';
	const banded = await edit((x) => x.replace('showRowStripes="0"', 'showRowStripes="1"').replace("</pivotTableDefinition>", `${ext}</pivotTableDefinition>`));
	const f = await pivotFieldsAt(banded, sheet, 3, 1, parseXml);
	assert.ok(typeof f !== "string");
	const out = await changePivot(banded, sheet, 3, 1, { ...f.spec, rows: [1] }, parseXml, serialize);
	const z = await JSZip.loadAsync(out.bytes);
	const x = await z.file(Object.keys(z.files).find((k) => /pivotTables\/pivotTable\d+\.xml$/.test(k))!)!.async("string");
	assert.match(x, /showRowStripes="1"/);
	assert.ok(x.endsWith(`${ext}</pivotTableDefinition>`));
	// An extLst using a prefix it doesn't declare isn't copied.
	const loose = await edit((x) => x.replace("<pivotTableDefinition ", '<pivotTableDefinition xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ').replace("</pivotTableDefinition>", '<extLst><ext uri="{1}"><x14:pivotTableDefinition hideValuesRow="1"/></ext></extLst></pivotTableDefinition>'));
	const f2 = await pivotFieldsAt(loose, sheet, 3, 1, parseXml);
	assert.ok(typeof f2 !== "string");
	const z2 = await JSZip.loadAsync((await changePivot(loose, sheet, 3, 1, { ...f2.spec, rows: [1] }, parseXml, serialize)).bytes);
	assert.doesNotMatch(await z2.file(Object.keys(z2.files).find((k) => /pivotTables\/pivotTable\d+\.xml$/.test(k))!)!.async("string"), /extLst/);
	const blank = await edit((x) => x.replace('<pivotField axis="axisRow"', '<pivotField axis="axisRow" insertBlankRow="1"'));
	assert.match(String(await pivotFieldsAt(blank, sheet, 3, 1, parseXml)), /blank rows or page breaks after items/);
	const repeat = await edit((x) => x.replace(/<pivotField axis="axisRow"([^>]*?)\/>/, '<pivotField axis="axisRow"$1><extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotField fillDownLabels="1"/></ext></extLst></pivotField>').replace(/<pivotField axis="axisRow"([^>]*?)>(?!<extLst)/, '<pivotField axis="axisRow"$1><extLst><ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:pivotField fillDownLabels="1"/></ext></extLst>'));
	assert.match(String(await pivotFieldsAt(repeat, sheet, 3, 1, parseXml)), /repeats item labels/);
});
