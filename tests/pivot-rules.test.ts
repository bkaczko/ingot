import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import type { PivotSpec } from "../src/pivot-create";
import { refreshPivots } from "../src/pivot-refresh";
import { SALES, ruledPivot } from "./pivot-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const change = async (b: Uint8Array, sheet: string, to: Partial<PivotSpec>) => {
	const f = await pivotFieldsAt(b, sheet, 5, 1, parseXml);
	assert.ok(typeof f !== "string", String(f));
	return (await changePivot(b, sheet, 5, 1, { ...f.spec, ...to }, parseXml, serialize)).bytes;
};
/** Each rule's colour with the cells it's on, by what's in them. */
const on = async (b: Uint8Array, sheet: string) => {
	const wb = await readWorkbook(b, parseXml), s = wb.sheets.find((x) => x.name === sheet)!, z = await JSZip.loadAsync(b), out: string[] = [];
	const def = await z.file("xl/pivotTables/pivotTable1.xml")!.async("string");
	for (const n of Object.keys(z.files).filter((x) => /worksheets\/sheet\d+\.xml$/.test(x))) for (const m of (await z.file(n)!.async("string")).matchAll(/<conditionalFormatting[^>]*pivot="1"[^>]*sqref="([^"]*)"[^>]*>.*?priority="(\d)"/gs)) {
		assert.match(def, new RegExp(`<conditionalFormat [^>]*priority="${m[2]!}"`));
		const cells: string[] = [];
		for (const part of m[1]!.split(" ")) {
			const [, c1, r1, c2 = c1, r2 = r1] = /^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(part)!;
			for (let r = Number(r1); r <= Number(r2); r++) for (let c = c1!.charCodeAt(0); c <= c2!.charCodeAt(0); c++) cells.push(String(s.cells.get(`${String.fromCharCode(c)}${r}`)?.value ?? "-"));
		}
		out.push(`${m[2]}: ${cells.join(" ")}`);
	}
	return out.sort();
};

void test("conditional formatting kept with a pivot table follows its fields", async () => {
	const { bytes, sheet } = await ruledPivot(parseXml, serialize);
	// Regions with their kinds: Sum of Amt, then Sum of Qty. All of Amt; each region's Qty; East's kinds' Amt.
	assert.deepEqual(await on(bytes, sheet), ["1: 3 3 15 7 8 13 1 12 31", "2: 4 10 7", "3: 3"]);
	const same = await change(bytes, sheet, {});
	assert.deepEqual(await on(same, sheet), await on(bytes, sheet));
	// Its values the other way round, and South first.
	const turned = await change(bytes, sheet, { values: [{ field: 4, fn: "sum" }, { field: 3, fn: "sum" }], sorts: [{ field: 0, down: true }] });
	assert.deepEqual(await on(turned, sheet), ["1: 13 1 12 15 7 8 3 3 31", "2: 7 10 4", "3: 3"]);
	// Without its kinds, the rule for them goes; without Qty, that one.
	assert.deepEqual(await on(await change(bytes, sheet, { rows: [0] }), sheet), ["1: 3 15 13 31", "2: 4 10 7"]);
	assert.deepEqual(await on(await change(bytes, sheet, { values: [{ field: 3, fn: "sum" }] }), sheet), ["1: 3 3 15 7 8 13 1 12 31", "3: 3"]);
});

void test("conditional formatting kept with a pivot table follows a refresh", async () => {
	const { bytes, sheet } = await ruledPivot(parseXml, serialize);
	const more = await applyEdits(bytes, [{ sheet: "Net Worth", ref: `K${SALES.r1 + 4}`, value: "C" }, { sheet: "Net Worth", ref: `J${SALES.r2}`, value: "East" }], parseXml, serialize);
	const { bytes: fresh, report } = await refreshPivots(more, parseXml, serialize);
	assert.equal(report.relaid.length, 1, report.skipped.join());
	const wb = await readWorkbook(fresh, parseXml), s = wb.sheets.find((x) => x.name === sheet)!;
	const rows: string[] = [];
	for (let r = 4; s.cells.get(`A${r}`); r++) rows.push(["A", "B", "C"].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join("|"));
	const [amt, qty, east] = await on(fresh, sheet);
	assert.equal(amt, `1: ${rows.slice(1).map((r) => r.split("|")[1]).join(" ")}`, rows.join("\n"));
	assert.equal(qty, `2: ${rows.filter((r) => /^(East|North|South)\|/.test(r)).map((r) => r.split("|")[2]).join(" ")}`);
	const at = rows.findIndex((r) => r.startsWith("East|")), to = rows.findIndex((r, i) => i > at && /^(North|South|Grand)/.test(r));
	assert.equal(east, `3: ${rows.slice(at + 1, to).map((r) => r.split("|")[1]).join(" ")}`);
});

void test("a rule on other cells than its area says isn't moved", async () => {
	const { bytes, sheet } = await ruledPivot(parseXml, serialize, "B5");
	const f = await pivotFieldsAt(bytes, sheet, 5, 1, parseXml);
	assert.match(String(f), /conditional formatting that Ingot can't lay out again/);
});

void test("conditional formatting goes where Excel puts it in other layouts", async () => {
	const { bytes, sheet } = await ruledPivot(parseXml, serialize);
	// Seen in Excel for the web: subtotals under their items; then none, which leaves the regions' rule without cells.
	assert.deepEqual(await on(await change(bytes, sheet, { layout: "tabular", subtotals: "bottom" }), sheet), ["1: 3 3 7 8 15 1 12 13 31", "2: 4 10 7", "3: 3"]);
	const off = await change(bytes, sheet, { layout: "tabular", subtotals: "off" });
	assert.deepEqual((await on(off, sheet)).filter((x) => !x.startsWith("2")), ["1: 3 7 8 1 12 31", "3: 3"]);
	// Regions and kinds as columns: a region's rule is on its kinds too, and on the grand total's row, not its columns.
	const across = await on(await change(bytes, sheet, { rows: [2], cols: [0, 1], subtotals: "off" }), sheet);
	const sorted = (x: string) => x.slice(3).split(" ").filter((v) => v !== "-").map(Number).sort((a, b) => a - b).join(" ");
	assert.deepEqual(across.map(sorted), ["1 1 2 3 3 5 7 8 8 12 12 13 18 31", "1 2 2 3 3 4 4 5 5 6 7", "3 3"]);
});
