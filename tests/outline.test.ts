import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { groupBySummary, outlineGroups, summaryButton, toggleGroup } from "../src/outline";
import { setHidden, setOutline } from "../src/styles";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const sheetXml = async (data: Uint8Array) => (await JSZip.loadAsync(data)).file("xl/worksheets/sheet1.xml")!.async("string");

test("outline groups and their summary rows, below or above, innermost first at a shared summary", () => {
	const levels = new Map([[2, 1], [3, 2], [4, 2], [5, 1], [8, 1]]);
	assert.deepEqual(outlineGroups(levels), [
		{ start: 2, end: 5, level: 1, summary: 6 },
		{ start: 8, end: 8, level: 1, summary: 9 },
		{ start: 3, end: 4, level: 2, summary: 5 },
	]);
	assert.deepEqual(outlineGroups(new Map([[1, 1], [2, 1]]), true), []); // no row 0 for a summary above row 1
	const shared = groupBySummary(outlineGroups(new Map([[2, 1], [3, 2], [4, 2]])));
	const inner = { start: 3, end: 4, level: 2, summary: 5 }, outer = { start: 2, end: 4, level: 1, summary: 5 };
	assert.deepEqual(shared.get(5), [inner, outer]);
	// The button collapses the inner group, then the outer one; with both shut, it expands the outer one.
	const list = shared.get(5)!;
	assert.deepEqual(summaryButton(list, () => false), { group: inner, collapse: true });
	assert.deepEqual(summaryButton(list, (g) => g.level === 2), { group: outer, collapse: true });
	assert.deepEqual(summaryButton(list, () => true), { group: outer, collapse: false });
});

test("expanding a group leaves a collapsed group inside it collapsed", () => {
	const groups = outlineGroups(new Map([[2, 1], [3, 2], [4, 2], [5, 1]]));
	const outer = groups.find((g) => g.level === 1)!;
	assert.deepEqual(toggleGroup(outer, groups, new Set(), true), { hide: [2, 3, 4, 5], show: [] });
	assert.deepEqual(toggleGroup(outer, groups, new Set([5]), false), { hide: [], show: [2, 5] });
	assert.deepEqual(toggleGroup(outer, groups, new Set(), false), { hide: [], show: [2, 3, 4, 5] });
});

test("groups, collapses, expands and ungroups rows and columns in the file, and reads them back", async () => {
	const before = readFileSync("tests/fixtures/ironcalc-budget.xlsx");
	let data = await setOutline(before, "Budget", "row", { lines: [2, 3], by: 1 }, parseXml, serialize);
	data = await setOutline(data, "Budget", "col", { lines: [2, 3], by: 1 }, parseXml, serialize);
	let s = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.deepEqual([...s.outline!.rows], [[2, 1], [3, 1]]);
	assert.deepEqual([...s.outline!.cols], [[2, 1], [3, 1]]);
	assert.match(await sheetXml(data), /<sheetFormatPr[^>]*outlineLevelRow="1"[^>]*outlineLevelCol="1"|<sheetFormatPr[^>]*outlineLevelCol="1"[^>]*outlineLevelRow="1"/);

	// Collapse the rows: hidden, and the summary row (4) marked collapsed.
	data = await setOutline(data, "Budget", "row", { hide: [2, 3], summary: 4, collapsed: true }, parseXml, serialize);
	s = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.deepEqual([...s.hiddenRows!].sort(), [2, 3]);
	assert.deepEqual([...s.outline!.collapsedRows], [4]);
	data = await setOutline(data, "Budget", "row", { show: [2, 3], summary: 4, collapsed: false }, parseXml, serialize);
	s = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.equal(s.hiddenRows?.size ?? 0, 0);
	assert.equal(s.outline!.collapsedRows.size, 0);

	// Ungroup both: the levels and the sheet's outline depth go.
	data = await setOutline(data, "Budget", "row", { lines: [2, 3], by: -1 }, parseXml, serialize);
	data = await setOutline(data, "Budget", "col", { lines: [2, 3], by: -1 }, parseXml, serialize);
	s = findSheet(await readWorkbook(data, parseXml), "Budget")!;
	assert.equal(s.outline?.rows.size ?? 0, 0);
	assert.equal(s.outline?.cols.size ?? 0, 0);
	assert.doesNotMatch(await sheetXml(data), /outlineLevel/);
});

test("a row hidden or grouped where there was none goes in its place among the rows", async () => {
	const before = readFileSync("tests/fixtures/openpyxl-budget.xlsx"); // rows 1-4, 6 and 7
	const order = async (data: Uint8Array) => [...(await sheetXml(data)).matchAll(/<row [^>]*\br="(\d+)"/g)].map((m) => Number(m[1]));
	const rows = await order(new Uint8Array(before));
	const empty = Array.from({ length: Math.max(...rows) }, (_, i) => i + 1).find((r) => !rows.includes(r)) ?? Math.max(...rows) + 1;
	for (const data of [await setHidden(before, "Budget", "row", [empty], true, parseXml, serialize), await setOutline(before, "Budget", "row", { lines: [empty], by: 1 }, parseXml, serialize)]) {
		const got = await order(data);
		assert.deepEqual(got, [...got].sort((a, b) => a - b));
		assert.ok(got.includes(empty));
		assert.equal(empty, 5);
	}
});

test("expanding the outer of two groups sharing a summary line shows the inner one too", () => {
	const groups = outlineGroups(new Map([[2, 1], [3, 2], [4, 2]]));
	const outer = groups.find((g) => g.level === 1)!;
	assert.deepEqual(toggleGroup(outer, groups, new Set([5]), false), { hide: [], show: [2, 3, 4] });
});
