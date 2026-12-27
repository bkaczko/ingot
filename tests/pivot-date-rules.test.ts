// Dates grouped by several days, and from and up to days of their own. What each case shows is what Excel for the web
// showed for the same data and rule.
import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { applyEdits } from "../src/xlsx-write";
import { applyCellFormats } from "../src/styles";
import { createPivot, makeFilter } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";
import { groupField } from "../src/pivot-dates";
import type { DateRule, DateUnit } from "../src/pivot-dates";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", D = 45292; // 1/1/2024
const PLAIN = [3, 9, 17, 18, 40, 61], TIMES = [3.5, 9.25, 17.75, 24, 31.99], BLANK = [3, null, 17, 25], LONG = [3, 300, 800];
type Rule = Omit<DateRule, "field">;

const setDays = async (bytes: Uint8Array, at: [string, number][]) => applyCellFormats(await applyEdits(bytes, at.map(([ref, value]) => ({ sheet: S, ref, value })), parseXml, serialize), S, new Map(at.map(([ref]) => [ref, { change: { numFmt: "m/d/yyyy" } }])), parseXml, serialize);
/** Days (from 1/1/2024) and amounts of 1, 2, 4… at J1, summed by `units` with `rule`. */
async function pivot(days: (number | null)[], rule: Rule | null, units: DateUnit[] = ["days"], more: Partial<PivotSpec> = {}) {
	let b: Uint8Array = readFileSync("tests/fixtures/openpyxl-budget.xlsx");
	b = await applyEdits(b, [{ sheet: S, ref: "J1", value: "Day" }, { sheet: S, ref: "K1", value: "Amt" }, ...days.map((_, i) => ({ sheet: S, ref: `K${i + 2}`, value: 2 ** i }))], parseXml, serialize);
	b = await setDays(b, days.flatMap((d, i): [string, number][] => (d === null ? [] : [[`J${i + 2}`, D + d]])));
	return createPivot(b, { sheet: S, rect: { r1: 1, c1: 10, r2: days.length + 1, c2: 11 }, rows: units.map((u) => groupField(2, 0, u)), cols: [], values: [{ field: 1, fn: "sum" }], ...(rule ? { dateRules: [{ field: 0, ...rule }] } : {}), ...more }, parseXml, serialize);
}
const lines = async (bytes: Uint8Array, sheet: string) => {
	const s = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!, out: string[] = [];
	let first = 3;
	while (s.cells.get(`A${first}`)?.value !== "Row Labels") first++;
	for (let r = first + 1; s.cells.get(`A${r}`)?.value != null; r++) out.push(`${String(s.cells.get(`A${r}`)!.value)}: ${String(s.cells.get(`B${r}`)?.value ?? "")}`);
	return out.slice(0, -1);
};
const rangeOf = async (bytes: Uint8Array) => /<rangePr[^>]*>/.exec(await (await JSZip.loadAsync(bytes)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"))![0];

test("dates are grouped by several days as Excel groups them", async () => {
	const cases: [string, (number | null)[], Rule, string[]][] = [
		["from the first day", PLAIN, { days: 7 }, ["1/4/2024 - 1/10/2024: 3", "1/18/2024 - 1/24/2024: 12", "2/8/2024 - 2/14/2024: 16", "2/29/2024 - 3/3/2024: 32"]],
		["from and up to days typed", PLAIN, { days: 14, start: D + 4, end: D + 20 }, ["<1/5/2024: 1", "1/5/2024 - 1/18/2024: 6", "1/19/2024 - 1/21/2024: 8", ">1/21/2024: 48"]],
		["the end's own day after a full last group", PLAIN, { days: 14, start: D + 4, end: D + 18 }, ["<1/5/2024: 1", "1/5/2024 - 1/18/2024: 6", ">1/19/2024: 56"]],
		["times, which end the last group", TIMES, { days: 7 }, ["1/4/2024 - 1/10/2024: 3", "1/18/2024 - 1/24/2024: 4", "1/25/2024 - 1/31/2024: 8", "2/1/2024 - 2/1/2024: 16"]],
		["empty cells", BLANK, { days: 7 }, ["(blank): 2", "1/4/2024 - 1/10/2024: 1", "1/18/2024 - 1/24/2024: 4", "1/25/2024 - 1/27/2024: 8"]],
		["empty cells with a start typed", BLANK, { days: 7, start: D + 10 }, ["<1/11/2024 or (blank): 3", "1/18/2024 - 1/24/2024: 4", "1/25/2024 - 1/27/2024: 8"]],
	];
	for (const [what, days, rule, want] of cases) { const r = await pivot(days, rule); assert.deepEqual(await lines(r.bytes, r.sheet), want, what); }
	assert.equal(await rangeOf((await pivot(TIMES, { days: 7 })).bytes), '<rangePr groupBy="days" startDate="2024-01-04T12:00:00" endDate="2024-02-01T23:45:36" groupInterval="7"/>');
	assert.equal(await rangeOf((await pivot(PLAIN, { days: 14, start: D, end: D + 40 })).bytes), '<rangePr autoStart="0" autoEnd="0" groupBy="days" startDate="2024-01-01T00:00:00" endDate="2024-02-10T00:00:00" groupInterval="14"/>');
});

test("months and years start and end at days typed", async () => {
	const m = await pivot(PLAIN, { start: D + 9, end: D + 40 }, ["months"]);
	assert.deepEqual(await lines(m.bytes, m.sheet), ["<1/10/2024: 1", "Jan: 14", "Feb: 16", ">2/10/2024: 32"]);
	const y = await pivot(LONG, { end: D + 366 }, ["years"]);
	assert.deepEqual(await lines(y.bytes, y.sheet), ["2024: 3", ">1/1/2025: 4"]);
});

test("a pivot table's date rule is read back, kept when its fields change, and changed", async () => {
	const { bytes, sheet } = await pivot(PLAIN, { days: 7, start: D });
	const got = await pivotFieldsAt(bytes, sheet, 4, 1, parseXml);
	assert.ok(typeof got !== "string");
	assert.deepEqual([got.spec.dateRules, got.spec.rows, got.dates], [[{ field: 0, days: 7, start: D }], [groupField(2, 0, "days")], [0]]);
	const kept = await changePivot(bytes, sheet, 4, 1, { ...got.spec, values: [...got.spec.values, { field: 1, fn: "count" }] }, parseXml, serialize);
	assert.deepEqual(await lines(kept.bytes, sheet), await lines(bytes, sheet));
	assert.equal(await rangeOf(kept.bytes), await rangeOf(bytes));
	const other = await changePivot(bytes, sheet, 4, 1, { ...got.spec, dateRules: [{ field: 0, days: 30, start: D }] }, parseXml, serialize);
	assert.deepEqual(await lines(other.bytes, sheet), ["1/1/2024 - 1/30/2024: 15", "1/31/2024 - 2/29/2024: 16", "3/1/2024 - 3/3/2024: 32"]);
	const months = await changePivot(bytes, sheet, 4, 1, { ...got.spec, rows: [groupField(2, 0, "months")], dateRules: [] }, parseXml, serialize);
	assert.deepEqual(await lines(months.bytes, sheet), ["Jan: 15", "Feb: 16", "Mar: 32"]);
	await assert.rejects(changePivot(bytes, sheet, 4, 1, { ...got.spec, rows: [groupField(2, 0, "months"), groupField(2, 0, "days")] }, parseXml, serialize), /can't go with its other groups/);
});

test("Refresh gives new dates their groups, from the first day unless a start was typed", async () => {
	const { bytes, sheet } = await pivot([3, 9, 17], { days: 7 });
	const later = await refreshPivots(await setDays(bytes, [["J4", D + 25]]), parseXml, serialize);
	assert.deepEqual(await lines(later.bytes, sheet), ["1/4/2024 - 1/10/2024: 3", "1/25/2024 - 1/27/2024: 4"]);
	const sooner = await refreshPivots(await setDays(bytes, [["J2", D + 1]]), parseXml, serialize);
	assert.deepEqual(await lines(sooner.bytes, sheet), ["1/2/2024 - 1/8/2024: 1", "1/9/2024 - 1/15/2024: 2", "1/16/2024 - 1/19/2024: 4"]);
	const typed = await pivot([3, 9, 17], { days: 7, start: D });
	assert.deepEqual(await lines((await refreshPivots(await setDays(typed.bytes, [["J4", D + 25]]), parseXml, serialize)).bytes, typed.sheet), ["1/1/2024 - 1/7/2024: 1", "1/8/2024 - 1/14/2024: 2", "1/22/2024 - 1/27/2024: 4"]);
	const years = await pivot(LONG, { start: D + 100 }, ["years"]);
	assert.deepEqual(await lines((await refreshPivots(await setDays(years.bytes, [["J4", D + 1200]]), parseXml, serialize)).bytes, years.sheet), ["<4/10/2024: 1", "2024: 2", "2027: 4"]);
});

test("a pivot table on the same data can change without touching the dates' groups it doesn't show", async () => {
	const file = new Uint8Array(readFileSync("tests/fixtures/pivot-numgroup.xlsx")), at = async (b: Uint8Array, col: string) => (await readWorkbook(b, parseXml)).pivots!.find((x) => x.ref.startsWith(col))!;
	const p = await at(file, "A"), cache = async (b: Uint8Array) => (await JSZip.loadAsync(b)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string");
	const got = await pivotFieldsAt(file, p.sheet, 3, 1, parseXml);
	assert.ok(typeof got !== "string", String(got));
	const c = await changePivot(file, p.sheet, 3, 1, { ...got.spec, values: [{ field: 2, fn: "count" }] }, parseXml, serialize);
	const groups = (x: string) => x.match(/<rangePr [\s\S]*?<\/groupItems>/g);
	assert.deepEqual(groups(await cache(c.bytes)), groups(await cache(file)));
	const r = await refreshPivots(c.bytes, parseXml, serialize);
	assert.deepEqual([r.report.skipped, r.report.changed], [[], 0]);
});

test("a date emptied after grouping goes with the empty cells, and Excel is told the column has some", async () => {
	const cases: [string, Rule | null, DateUnit[], string[]][] = [
		["months", null, ["months"], ["(blank): 2", "Jan: 13", "Feb: 16", "Mar: 32"]],
		["months from a day typed", { start: D + 9 }, ["months"], ["<1/10/2024 or (blank): 3", "Jan: 12", "Feb: 16", "Mar: 32"]],
		["years and months", null, ["years", "months"], ["<1/4/2024: 2", "(blank): 2", "2024: 61", "Jan: 13", "Feb: 16", "Mar: 32"]],
		["weeks", { days: 7 }, ["days"], ["(blank): 2", "1/4/2024 - 1/10/2024: 1", "1/18/2024 - 1/24/2024: 12", "2/8/2024 - 2/14/2024: 16", "2/29/2024 - 3/3/2024: 32"]],
	];
	for (const [what, rule, units, want] of cases) {
		const made = await pivot(PLAIN, rule, units), r = await refreshPivots(await applyEdits(made.bytes, [{ sheet: S, ref: "J3", value: null }], parseXml, serialize), parseXml, serialize);
		assert.deepEqual([r.report.skipped, await lines(r.bytes, made.sheet)], [[], want], what);
		const x = await (await JSZip.loadAsync(r.bytes)).file("xl/pivotCache/pivotCacheDefinition1.xml")!.async("string"), shared = /<sharedItems([^>]*)>(.*?)<\/sharedItems>/.exec(x)!;
		assert.ok(/containsBlank="1"/.test(shared[1]!) && !/containsSemiMixedTypes/.test(shared[1]!) && shared[2]!.endsWith("<m/>") && /count="7"/.test(shared[1]!), `${what}: ${shared[0]}`);
		// Refreshed again, it stays.
		assert.deepEqual(await lines((await refreshPivots(r.bytes, parseXml, serialize)).bytes, made.sheet), want, what);
	}
});

test("the first date going earlier with one emptied, the years' first group follows it", async () => {
	const made = await pivot(PLAIN, null, ["years", "months"]);
	let b = await applyEdits(made.bytes, [{ sheet: S, ref: "J3", value: null }], parseXml, serialize);
	b = await setDays(b, [["J2", D - 100]]);
	const r = await refreshPivots(b, parseXml, serialize);
	assert.deepEqual([r.report.skipped, await lines(r.bytes, made.sheet)], [[], ["<9/23/2023: 2", "(blank): 2", "2023: 1", "Sep: 1", "2024: 60", "Jan: 12", "Feb: 16", "Mar: 32"]]);
});

test("a pivot table of dates its filter emptied fills again with dates", async () => {
	const made = await pivot([3, 9, 17], null, ["days"], { rows: [0], filters: [makeFilter(0, 2, "0", 0)] }), amounts = (vs: number[]) => vs.map((value, i) => ({ sheet: S, ref: `K${i + 2}`, value }));
	const look = async (b: Uint8Array) => { const wb = await readWorkbook(b, parseXml), s = wb.sheets.find((x) => x.name === made.sheet)!; return [4, 5, 6, 7, 8].map((r) => { const c = s.cells.get(`A${r}`); return c ? `${String(c.value)} ${wb.styles?.[c.style]?.fmt ?? "General"}` : ""; }); };
	const none = await refreshPivots(await applyEdits(made.bytes, amounts([-1, -1, -1]), parseXml, serialize), parseXml, serialize);
	assert.deepEqual([none.report.skipped, (await look(none.bytes)).filter((x) => /^\d/.test(x))], [[], []]);
	const back = await refreshPivots(await applyEdits(none.bytes, amounts([1, 2, 4]), parseXml, serialize), parseXml, serialize);
	assert.deepEqual([back.report.skipped, await look(back.bytes)], [[], await look(made.bytes)]);
});

test("Refresh groups again from the first to the last when the data moves on, or back, or takes up less", async () => {
	const seen = async (bytes: Uint8Array, name: string) => {
		const cells = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === name)!.cells;
		return Array.from({ length: 12 }, (_, i) => i + 4).flatMap((r) => (cells.get(`A${r}`)?.value ? [`${String(cells.get(`A${r}`)!.value)}=${String(cells.get(`B${r}`)?.value ?? "")}`] : []));
	};
	const total = "Grand Total=15", dates = [45300, 45380, 45390, 45400], numbers = [0, 80, 90, 100];
	for (const [was, now, want] of [
		[[45300, 45310, 45320, 45400], [45700, 45710, 45720, 45730], ["2/12/2025 - 2/18/2025=1", "2/19/2025 - 2/25/2025=2", "2/26/2025 - 3/4/2025=4", "3/12/2025 - 3/15/2025=8", total]],
		[dates, [45410, 45380, 45390, 45400], ["3/29/2024 - 4/4/2024=2", "4/5/2024 - 4/11/2024=4", "4/12/2024 - 4/18/2024=8", "4/26/2024 - 4/29/2024=1", total]],
		[dates, [45300, 45290, 45310, 45320], ["12/30/2023 - 1/5/2024=2", "1/6/2024 - 1/12/2024=1", "1/13/2024 - 1/19/2024=4", "1/27/2024 - 1/30/2024=8", total]],
		[dates, [45385, 45380, 45390, 45400], ["3/29/2024 - 4/4/2024=3", "4/5/2024 - 4/11/2024=4", "4/12/2024 - 4/18/2024=8", total]],
		[numbers, [200, 210, 220, 230], ["200-209=1", "210-219=2", "220-230=12", total]],
		[numbers, [50, 80, 90, 120], ["50-59=1", "80-89=2", "90-99=4", "110-120=8", total]],
		[numbers, [0, 80, 90, 60], ["0-9=1", "60-69=8", "80-90=6", total]],
		[numbers, [-30, -20, 10, 20], ["-30--21=1", "-20--11=2", "10-20=12", total]],
	] as [number[], number[], string[]][]) {
		const dated = was[0]! > 1000;
		let made = dated ? await pivot(was.map((v) => v - D), { days: 7 }) : null;
		if (!made) {
			const b = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), [{ sheet: S, ref: "J1", value: "Size" }, { sheet: S, ref: "K1", value: "Amt" }, ...was.flatMap((v, i) => [{ sheet: S, ref: `J${i + 2}`, value: v }, { sheet: S, ref: `K${i + 2}`, value: 2 ** i }])], parseXml, serialize);
			made = await createPivot(b, { sheet: S, rect: { r1: 1, c1: 10, r2: 5, c2: 11 }, rows: [0], cols: [], values: [{ field: 1, fn: "sum" }], numberGroups: [{ field: 0, step: 10 }] }, parseXml, serialize);
		}
		const moved = await applyEdits(made.bytes, now.map((value, i) => ({ sheet: S, ref: `J${i + 2}`, value })), parseXml, serialize);
		const r = await refreshPivots(moved, parseXml, serialize);
		assert.deepEqual([r.report.skipped, r.report.newItems, await seen(r.bytes, made.sheet)], [[], [], want]);
		const again = await refreshPivots(r.bytes, parseXml, serialize);
		assert.deepEqual([again.report.changed, again.report.relaid], [0, []]);
	}
});

test("totals named after a date, for several values in rows, are read back", async () => {
	const rows = [["When", "Kind", "Amt"], [45290, "a", 6], [45290, "c", 11], [45294, "b", 19], [45294, "a", 30]];
	let b = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKL"[c]}${i + 1}`, value }))), parseXml, serialize);
	b = await setDays(b, rows.slice(1).map((r, i): [string, number] => [`J${i + 2}`, r[0] as number]));
	for (const valuesAt of [1, 2]) {
		const made = await createPivot(b, { sheet: S, rect: { r1: 1, c1: 10, r2: 5, c2: 12 }, rows: [0, 1], cols: [], values: [{ field: 2, fn: "sum" }, { field: 2, fn: "count" }], layout: "outline", subtotals: "bottom", valuesOnRows: true, valuesAt }, parseXml, serialize);
		const f = await pivotFieldsAt(made.bytes, made.sheet, 3, 1, parseXml, serialize);
		assert.ok(typeof f !== "string", String(f));
	}
});

/** Two pivot tables made on the same source, on one cache as when Excel copies one. */
async function onOneCache(b: Uint8Array, first: string, second: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(b), text = (n: string) => zip.file(n)!.async("string"), rels = (n: string) => n.replace("pivotTables/", "pivotTables/_rels/") + ".rels", cacheOf = async (n: string) => /pivotCacheDefinition\d+\.xml/.exec(await text(rels(n)))![0];
	const keep = await cacheOf(first), drop = await cacheOf(second), books = "xl/_rels/workbook.xml.rels", rel = new RegExp(`<Relationship [^>]*${drop}[^>]*/>`).exec(await text(books))![0];
	zip.file(rels(second), (await text(rels(second))).replace(drop, keep));
	zip.file(second, (await text(second)).replace(/cacheId="\d+"/, /cacheId="\d+"/.exec(await text(first))![0]));
	zip.file(books, (await text(books)).replace(rel, ""));
	zip.file("xl/workbook.xml", (await text("xl/workbook.xml")).replace(new RegExp(`<pivotCache [^>]*r:id="${/ Id="([^"]*)"/.exec(rel)![1]!}"[^>]*/>`), ""));
	zip.file("[Content_Types].xml", (await text("[Content_Types].xml")).replace(new RegExp(`<Override[^>]*${drop}[^>]*/>`), ""));
	zip.remove(`xl/pivotCache/${drop}`);
	return zip.generateAsync({ type: "uint8array" });
}
const grid = async (bytes: Uint8Array, sheet: string) => {
	const cells = (await readWorkbook(bytes, parseXml)).sheets.find((x) => x.name === sheet)!.cells;
	return Array.from({ length: 16 }, (_, i) => ["A", "B", "C", "D", "E"].map((c) => String(cells.get(`${c}${i + 4}`)?.value ?? "")).join("|").replace(/\|+$/, "")).filter(Boolean);
};
const sized = async (was: number[]) => applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), [["Size", "Kind", "Amt"], ...was.map((v, i) => [v, "ab"[i % 2]!, 2 ** i])].flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKL"[c]}${i + 1}`, value }))), parseXml, serialize);
const BY_TEN = { sheet: S, rect: { r1: 1, c1: 10, r2: 5, c2: 12 }, values: [{ field: 2, fn: "sum" as const }], numberGroups: [{ field: 0, step: 10 }] };
const resize = (b: Uint8Array, now: number[]) => applyEdits(b, now.map((value, i) => ({ sheet: S, ref: `J${i + 2}`, value })), parseXml, serialize);

test("groups two pivot tables share move for both, or for neither", async () => {
	const a = await createPivot(await sized([0, 80, 90, 100]), { ...BY_TEN, rows: [0], cols: [] }, parseXml, serialize), b = await createPivot(a.bytes, { ...BY_TEN, rows: [1], cols: [0] }, parseXml, serialize);
	const both = await resize(await onOneCache(b.bytes, a.path, b.path), [50, 80, 90, 60]), r = await refreshPivots(both, parseXml, serialize);
	assert.deepEqual([r.report.skipped, r.report.newItems], [[], []]);
	assert.deepEqual(await grid(r.bytes, a.sheet), ["50-59|1", "60-69|8", "80-90|6", "Grand Total|15"]);
	assert.deepEqual(await grid(r.bytes, b.sheet), ["Row Labels|50-59|60-69|80-90|Grand Total", "a|1||4|5", "b||8|2|10", "Grand Total|1|8|6|15"]);
	assert.equal((await refreshPivots(r.bytes, parseXml, serialize)).report.changed, 0);
	// One whose sheet has something in the way can't, so the groups stay for both.
	const inWay = await applyEdits(await resize(await onOneCache(b.bytes, a.path, b.path), [50, 150, 160, 175]), [{ sheet: b.sheet, ref: "F4", value: "note" }], parseXml, serialize);
	const left = await refreshPivots(inWay, parseXml, serialize), labels = async (x: Uint8Array) => (await grid(x, a.sheet)).map((l) => l.split("|")[0]);
	assert.deepEqual(await labels(left.bytes), await labels(inWay));
	assert.equal((await grid(left.bytes, b.sheet))[0], (await grid(inWay, b.sheet))[0]);
});

test("a pivot table that shows items with no data lists the groups it has now, and none that are gone", async () => {
	const made = await createPivot(await sized([0, 80, 90, 100]), { ...BY_TEN, rows: [0], cols: [], filters: [makeFilter(0, 2, "-1")] }, parseXml, serialize), zip = await JSZip.loadAsync(made.bytes);
	zip.file(made.path, (await zip.file(made.path)!.async("string")).replace(' showAll="0"', ""));
	const full = await refreshPivots(await zip.generateAsync({ type: "uint8array" }), parseXml, serialize), f = await pivotFieldsAt(full.bytes, made.sheet, 3, 1, parseXml, serialize);
	assert.ok(typeof f !== "string", String(f));
	const all = await changePivot(full.bytes, made.sheet, 3, 1, { ...f.spec, filters: [] }, parseXml, serialize);
	assert.equal((await grid(all.bytes, made.sheet)).length, 13);
	for (const [now, want] of [
		[[50, 80, 90, 60], ["<50", "50-59|1", "60-69|8", "70-79", "80-90|6", ">90", "Grand Total|15"]],
		[[90, 100, 110, 120], ["<90", "90-99|1", "100-109|2", "110-120|12", ">120", "Grand Total|15"]],
	] as [number[], string[]][]) {
		const r = await refreshPivots(await resize(all.bytes, now), parseXml, serialize);
		assert.deepEqual([r.report.skipped, await grid(r.bytes, made.sheet)], [[], want]);
		assert.equal((await refreshPivots(r.bytes, parseXml, serialize)).report.changed, 0);
	}
});
