import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { SparklineGroup, groupScale, sparklineSvg, sparklineValues } from "../src/sparklines";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

test("sparklines are read with their settings and the cells they show", async () => {
	const wb = await readWorkbook(new Uint8Array(readFileSync("tests/fixtures/sparklines.xlsx")), parseXml);
	const sheet = wb.sheets[0]!;
	const groups = sheet.sparklines!;
	assert.ok(groups.length >= 2);
	const line = groups[0]!, column = groups[1]!;
	assert.equal(line.type, "line");
	assert.deepEqual([line.show.markers, line.show.high, line.show.axis], [true, true, true]);
	assert.equal(column.type, "column");
	assert.deepEqual(line.lines[0], { data: "Sheet1!B1:M1", cell: "A2" });
	const values = sparklineValues(line.lines[0]!.data, wb.sheets, sheet);
	assert.equal(values.length, 12);
	assert.ok(values.every((v) => v === null || typeof v === "number"));
});

const group = (over: Partial<SparklineGroup> = {}): SparklineGroup => ({
	type: "line", weight: 0.75, empty: "gap", rightToLeft: false, lines: [],
	min: { type: "individual" }, max: { type: "individual" },
	colors: { series: "#111111", negative: "#ff0000", markers: "#222222", first: "#333333", last: "#444444", high: "#00ff00", low: "#0000ff", axis: "#000000" },
	show: { markers: false, first: false, last: false, high: false, low: false, negative: false, axis: false },
	...over,
});

test("a line breaks at a gap, and joins across one when set to", () => {
	assert.equal((sparklineSvg(group(), [1, null, 3, 2], 100, 20).match(/M/g) ?? []).length, 2);
	assert.equal((sparklineSvg(group({ empty: "span" }), [1, null, 3, 2], 100, 20).match(/M/g) ?? []).length, 1);
	const marked = sparklineSvg(group({ show: { ...group().show, high: true, low: true } }), [1, 5, 3], 100, 20);
	assert.match(marked, /fill="#00ff00"/);
	assert.match(marked, /fill="#0000ff"/);
});

test("columns from zero, negatives in their colour; win/loss as up and down", () => {
	const cols = sparklineSvg(group({ type: "column", show: { ...group().show, negative: true } }), [2, -1, 3], 90, 20);
	assert.equal((cols.match(/<rect/g) ?? []).length, 3);
	assert.match(cols, /fill="#ff0000"/);
	const wl = sparklineSvg(group({ type: "stacked" }), [5, -2, 0, 1], 90, 20);
	assert.equal((wl.match(/<rect/g) ?? []).length, 3);
	assert.deepEqual(groupScale(group({ min: { type: "custom", value: 0 }, max: { type: "group" } }), [[1, 4], [9, null]]), { min: 0, max: 9 });
});

test("drawn right to left, the first point is the one at the right", () => {
	const dots = (rightToLeft: boolean) => Array.from(sparklineSvg(group({ type: "line", rightToLeft, show: { ...group().show, first: true, last: true, high: false, low: false, negative: false, markers: false }, colors: { ...group().colors, first: "#111111", last: "#222222" } }), [1, 5, 2], 100, 20).matchAll(/<circle cx="([\d.]+)"[^>]*fill="([^"]+)"/g), (m) => [Number(m[1]) > 50, m[2]]);
	assert.deepEqual(dots(false), [[false, "#111111"], [true, "#222222"]]);
	assert.deepEqual(dots(true), [[false, "#222222"], [true, "#111111"]]);
});
