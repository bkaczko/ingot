// Numbers grouped by range in a pivot table. The groups' names were checked against Excel for the web, which works them
// out again itself when it opens a file.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { numberGroups } from "../src/pivot-numbers";
import type { NumberGroups } from "../src/pivot-numbers";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth";
/** Numbers in J, 1, 2, 4… in K, and x or y in L. */
async function book(nums: (number | string | null)[], groups: Omit<NumberGroups, "field">, over: Partial<PivotSpec> = {}) {
	const cells = nums.flatMap((n, i) => [["J", n], ["K", 2 ** i], ["L", i % 2 ? "y" : "x"]].map(([c, value]) => ({ sheet: S, ref: `${c}${i + 2}`, value: value as string | number })).filter((e) => e.value !== null));
	const bytes = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), [["J", "Num"], ["K", "Amt"], ["L", "Kind"]].map(([c, value]) => ({ sheet: S, ref: `${c}1`, value: value! })).concat(cells as never), parseXml, serialize);
	return createPivot(bytes, { sheet: S, rect: { r1: 1, c1: 10, r2: nums.length + 1, c2: 12 }, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }], numberGroups: [{ field: 0, ...groups }], ...over }, parseXml, serialize);
}
async function lines(bytes: Uint8Array, sheet: string) {
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	for (let r = 3; s.cells.get(`A${r}`) || s.cells.get(`B${r}`); r++) out.push(["A", "B", "C", "D", "E"].map((c) => String(s.cells.get(`${c}${r}`)?.value ?? "")).join("|").replace(/\|+$/, ""));
	return out;
}
const refreshed = async (b: Uint8Array) => (await refreshPivots(b, parseXml, serialize)).bytes;
const steady = async (b: Uint8Array, sheet: string) => { const l = await lines(b, sheet); assert.deepEqual(await lines(await refreshed(b), sheet), l); return l; };

void test("numbers are grouped, named and placed as Excel does", async () => {
	const made = async (nums: (number | null)[], g: Omit<NumberGroups, "field">) => { const m = await book(nums, g); return (await steady(m.bytes, m.sheet)).slice(1, -1); };
	assert.deepEqual(await made([3, 7, 12, 25, 31, 48, 97], { step: 10 }), ["3-12|7", "23-32|24", "43-52|32", "93-102|64"]);
	// Past a typed end, though the last group's name would take it in.
	assert.deepEqual(await made([3, 7, 12, 25, 31, 48, 89, 97], { step: 10, start: 5, end: 88 }), ["<5|1", "5-14|6", "25-34|24", "45-54|32", ">95|192"]);
	assert.deepEqual(await made([0.5, 1.25, 3.75, 9.5, 12.25, 20], { step: 2.5 }), ["0.5-3|3", "3-5.5|4", "8-10.5|8", "10.5-13|16", "18-20.5|32"]);
	assert.deepEqual(await made([1, 2, 3, 4, 5, 6], { step: 1.5 }), ["1-2.5|3", "2.5-4|4", "4-5.5|24", "5.5-7|32"]);
	assert.deepEqual(await made([-12, -3, null, 4, 15, 28], { step: 10 }), ["-12--3|3", "-2-7|8", "8-17|16", "18-28|32", "(blank)|4"]);
	assert.deepEqual(await made([0, 5, 10, 15, 20], { step: 10, start: 0, end: 20 }), ["0-9|3", "10-20|28"]);
});

void test("numbers that can't be grouped are refused in words", async () => {
	await assert.rejects(book([1, "two"], { step: 10 }), /cells that aren't numbers/);
	await assert.rejects(book([1, 2], { step: 0 }), /by a number above 0/);
	await assert.rejects(book([1, 2], { step: 1, start: 5, end: 2 }), /end before they start/);
	await assert.rejects(book([1, 1e9], { step: 1 }), /larger number/);
	assert.equal(typeof numberGroups({ field: 0, step: 1, start: 9 }, [1, 2]), "string");
});

void test("a pivot table's numbers are grouped, regrouped and ungrouped", async () => {
	const m = await book([3, 7, 12, 25], { step: 10 }, { numberGroups: [] });
	const change = async (b: Uint8Array, numberGroups: NumberGroups[], over: Partial<PivotSpec> = {}) => {
		const f = await pivotFieldsAt(b, m.sheet, 4, 1, parseXml);
		assert.ok(typeof f !== "string", String(f));
		assert.deepEqual(f.numbers, [0, 1]);
		return (await changePivot(b, m.sheet, 4, 1, { ...f.spec, numberGroups, ...over }, parseXml, serialize)).bytes;
	};
	const tens = await change(m.bytes, [{ field: 0, step: 10 }]);
	assert.deepEqual(await steady(tens, m.sheet), ["Row Labels|Sum of Amt", "3-12|7", "23-32|8", "Grand Total|15"]);
	const f = await pivotFieldsAt(tens, m.sheet, 4, 1, parseXml);
	assert.ok(typeof f !== "string");
	assert.deepEqual(f.spec.numberGroups, [{ field: 0, step: 10 }]);
	// Another field across: the groups stay as they are.
	assert.deepEqual(await steady(await change(tens, [{ field: 0, step: 10 }], { cols: [2] }), m.sheet), ["Sum of Amt|Column Labels", "Row Labels|x|y|Grand Total", "3-12|5|2|7", "23-32||8|8", "Grand Total|5|10|15"]);
	const fives = await change(tens, [{ field: 0, step: 5, start: 0, end: 20 }]);
	assert.deepEqual(await steady(fives, m.sheet), ["Row Labels|Sum of Amt", "0-4|1", "5-9|2", "10-14|4", ">20|8", "Grand Total|15"]);
	assert.deepEqual(await steady(await change(fives, []), m.sheet), await lines(m.bytes, m.sheet));
});

void test("Refresh groups the numbers again past the ends Excel sets", async () => {
	for (const [typed, ref, value] of [[[3, 7, 12, 25], "J5", 47], [[3, 7, 12, 25], "J2", -8], [[3, 7, null, 25], "J5", 47], [[3, 7, 12, 25], "J3", 30.5]] as const) {
		const m = await book([...typed], { step: 10 }), next: (number | null)[] = [...typed];
		next[Number(ref.slice(1)) - 2] = value;
		const got = await refreshed(await applyEdits(m.bytes, [{ sheet: S, ref, value }], parseXml, serialize)), fresh = await book(next, { step: 10 });
		assert.deepEqual(await lines(got, m.sheet), await lines(fresh.bytes, fresh.sheet), `${ref}=${value}`);
	}
});

void test("Refresh follows a new end that leaves the groups their names, and whole numbers that become others", async () => {
	const to = async (nums: number[], ...ends: number[]) => {
		const m = await book(nums, { step: 10 });
		let b = m.bytes;
		for (const [i, v] of ends.entries()) {
			b = await applyEdits(b, [{ sheet: S, ref: `J${nums.length + 1}`, value: v }], parseXml, serialize);
			const r = await refreshPivots(b, parseXml, serialize), fresh = await book([...nums.slice(0, -1), v], { step: 10 });
			assert.deepEqual([r.report.newItems, r.report.skipped, await lines(r.bytes, m.sheet)], [[], [], await lines(fresh.bytes, fresh.sheet)], `${ends.slice(0, i + 1).join()}`);
			b = r.bytes;
		}
		const f = await pivotFieldsAt(b, m.sheet, 4, 1, parseXml);
		assert.ok(typeof f !== "string", String(f));
		assert.deepEqual(await lines((await changePivot(b, m.sheet, 4, 1, { ...f.spec, layout: "outline" }, parseXml, serialize)).bytes, m.sheet).then((l) => l.at(-1)), "Grand Total|15");
	};
	await to([3, 7, 12, 25], 26, 30, 32, 33, 24);
	await to([3, 7, 12, 25], 30.5, 61.5, 61, 28);
	await to([3, 7, 12.5, 25], 61, 40.25);
});
