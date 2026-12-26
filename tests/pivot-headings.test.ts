// The headings over a pivot table's labels, as Excel gives them (checked in Excel for the web), and what's read from them.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { refreshPivots } from "../src/pivot-refresh";
import { SALES, salesBook } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const DEF = "xl/pivotTables/pivotTable1.xml", SUM = { field: 3, fn: "sum" as const }, QTY = { field: 4, fn: "sum" as const };

async function patch(b: Uint8Array, parts: Record<string, (x: string) => string>) {
	const zip = await JSZip.loadAsync(b);
	for (const [n, f] of Object.entries(parts)) zip.file(n, f(await zip.file(n)!.async("string")));
	return zip.generateAsync({ type: "uint8array" });
}
/** The fields with these numbers made compact. */
const compact = (which: number[]) => (x: string) => { let k = 0; return x.replace(/<pivotField [^>]*>/g, (t) => (which.includes(k++) ? t.replace(/ (compact|outline)="0"/g, "") : t)); };
async function rows(b: Uint8Array, sheet: string, from: number, to: number) {
	const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name === sheet)!;
	return Array.from({ length: to - from + 1 }, (_, i) => ["A", "B", "C", "D"].map((c) => String(s.cells.get(`${c}${from + i}`)?.value ?? "")).join("|"));
}
const fieldsOf = async (b: Uint8Array, sheet: string) => { const f = await pivotFieldsAt(b, sheet, 4, 1, parseXml, serialize); assert.ok(typeof f !== "string", String(f)); return f; };
const again = async (b: Uint8Array, sheet: string, to: Partial<PivotSpec> = {}) => (await changePivot(b, sheet, 4, 1, { ...(await fieldsOf(b, sheet)).spec, ...to }, parseXml, serialize)).bytes;
const forms = async (b: Uint8Array) => [...(await (await JSZip.loadAsync(b)).file(DEF)!.async("string")).matchAll(/<pivotField [^>]*>/g)].map((m) => (m[0].includes('compact="0"') ? "t" : "c")).join("");

void test("one compact field gives a table Excel's own headings, wherever it is, and fields keep their layouts", async () => {
	const cases: [Partial<PivotSpec>, number[], [string, string], [string, string]][] = [
		[{ rows: [2, 1], cols: [0], values: [SUM] }, [0], ["Sum of Amt||Region|", "Year|Kind|East|North"], ["Sum of Amt||Column Labels|", "Row Labels|Kind|East|North"]],
		[{ rows: [2, 1], cols: [0], values: [SUM] }, [4], ["Sum of Amt||Region|", "Year|Kind|East|North"], ["Sum of Amt||Column Labels|", "Row Labels|Kind|East|North"]],
		[{ rows: [2, 1], cols: [0], values: [SUM], layout: "outline" }, [0], ["Sum of Amt||Region|", "Year|Kind|East|North"], ["Sum of Amt||Column Labels|", "Row Labels|Kind|East|North"]],
		[{ rows: [2], cols: [0, 1], values: [SUM] }, [1], ["Sum of Amt|Region|Kind|", "|East|East Total|North"], ["Sum of Amt|Column Labels||", "|East|East Total|North"]],
		[{ rows: [2], cols: [0], values: [SUM, QTY] }, [0], ["|Region|Values|", "|East||North"], ["|Column Labels||", "|East||North"]],
		[{ rows: [2, 1], cols: [], values: [SUM, QTY], valuesOnRows: true, valuesAt: 0, subtotals: "off" }, [4], ["Values|Year|Kind|", "Sum of Amt|2024|A|6"], ["Row Labels|Year|Kind|", "Sum of Amt|2024|A|6"]],
	];
	for (const [spec, which, names, words] of cases) {
		const { bytes, sheet } = await createPivot(await salesBook(parseXml, serialize), { sheet: "Net Worth", rect: SALES, layout: "tabular", ...spec } as PivotSpec, parseXml, serialize);
		assert.deepEqual(await rows(bytes, sheet, 3, 4), names);
		// As Excel has it once the field is compact: its own words over the labels.
		const heads = names.flatMap((n, i) => n.split("|").flatMap((was, c) => { const now = words[i]!.split("|")[c]!; return was === now ? [] : [{ sheet, ref: `${"ABCD"[c]}${3 + i}`, value: now || null }]; }));
		// (With two column fields the row heading is a line further down.)
		if (spec.cols?.length === 2 || (spec.values?.length === 2 && spec.cols?.length)) heads.push({ sheet, ref: "A5", value: "Row Labels" });
		const excel = await patch(await applyEdits(bytes, heads, parseXml, serialize), { [DEF]: compact(which) }), made = await forms(excel);
		assert.ok(made.includes("c") && made.includes("t"));
		const same = await again(excel, sheet);
		assert.deepEqual(await rows(same, sheet, 3, 4), words);
		assert.equal(await forms(same), made);
		assert.deepEqual(await rows(same, sheet, 5, 12), await rows(excel, sheet, 5, 12));
		// And with new data.
		const more = await refreshPivots(await applyEdits(same, [{ sheet: "Net Worth", ref: "M2", value: 105 }], parseXml, serialize), parseXml, serialize);
		assert.ok(more.report.changed > 0);
		assert.deepEqual(more.report.skipped, []);
		assert.equal((await rows(more.bytes, sheet, 3, 4))[0], words[0]);
	}
});

void test("a calculated field in a tabular table leaves its headings the fields' names, and older files are still read", async () => {
	const { bytes, sheet } = await createPivot(await salesBook(parseXml, serialize), { sheet: "Net Worth", rect: SALES, rows: [2, 1], cols: [0], values: [SUM], layout: "tabular", calculated: [{ name: "Each", formula: "Amt/Qty" }] }, parseXml, serialize);
	assert.equal(await forms(bytes), "tttttt");
	// As Ingot left it up to 0.3.6: the calculated field compact, under the fields' names.
	const old = await patch(bytes, { [DEF]: compact([5]) });
	assert.equal(await forms(old), "tttttc");
	const next = await again(old, sheet, { rows: [2] });
	assert.deepEqual(await rows(next, sheet, 3, 4), ["Sum of Amt|Region||", "Year|East|North|South"]);
	assert.equal(await forms(next), "tttttt");
});

void test("an error's name in the file's language is known, and kept", async () => {
	const book = await patch(await salesBook(parseXml, serialize), { "xl/worksheets/sheet2.xml": (x) => x.replace(/<c r="J5"[^>]*>.*?<\/c>/, '<c r="J5" t="e"><v>#N/A</v></c>') });
	const { bytes, sheet } = await createPivot(book, { sheet: "Net Worth", rect: SALES, rows: [0], cols: [1], values: [SUM] }, parseXml, serialize);
	const at = (await rows(bytes, sheet, 5, 8)).findIndex((r) => r.startsWith("#N/A"));
	assert.ok(at >= 0);
	const hungarian = await applyEdits(bytes, [{ sheet, ref: `A${5 + at}`, value: "#HIÁNYZIK" }, { sheet, ref: "A4", value: "Sorcímkék" }, { sheet, ref: "B3", value: "Oszlopcímkék" }], parseXml, serialize);
	const next = await rows(await again(hungarian, sheet), sheet, 3, 8);
	assert.equal(next[0], "Sum of Amt|Oszlopcímkék||");
	assert.ok(next[1]!.startsWith("Sorcímkék|"));
	assert.ok(next[2 + at]!.startsWith("#HIÁNYZIK|"), next.join("\n"));
});

void test("an item with nothing to total counts as 0 in a table sorted by it", async () => {
	const book = await applyEdits(await salesBook(parseXml, serialize), [{ sheet: "Net Worth", ref: "J5", value: null }], parseXml, serialize);
	const { bytes, sheet } = await createPivot(book, { sheet: "Net Worth", rect: SALES, rows: [0], cols: [], values: [{ field: 0, fn: "count" }], sorts: [{ field: 0, measure: 0, down: true }] }, parseXml, serialize);
	const want = ["North|3||", "South|2||", "(blank)|||", "Grand Total|5||"];
	assert.deepEqual(await rows(bytes, sheet, 4, 7), want);
	assert.deepEqual(await rows(await again(bytes, sheet), sheet, 4, 7), want);
});
