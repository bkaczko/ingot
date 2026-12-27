// Where a row and a column of a pivot table have no data together, and what "Show values as" and calculated fields make
// of it. The numbers are those Excel for the web shows for the same tables.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { createPivot, makeFilter } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { pivotData } from "../src/pivot-data";
import { refreshPivots } from "../src/pivot-refresh";
import { applyEdits } from "../src/xlsx-write";
import { readWorkbook } from "../src/xlsx";
const p = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document, z = (d: Document) => new XMLSerializer().serializeToString(d as never);

const S = "Net Worth";
const ROWS: (string | number)[][] = [["Shop", "Region", "Year", "Kind", "Amt", "Cost"],
	["x", "East", 2024, "A", 10, 2], ["x", "East", 2025, "B", 10, 5], ["x", "West", 2024, "A", 7, 1], ["w", "Alps", 2024, "A", 3, 1], ["w", "Zed", 2025, "A", 23, 1], ["w", "East", 2025, "A", 5, 1],
	["x", "North", 2025, "B", 30, 3], ["y", "East", 2024, "A", 4, 0], ["y", "West", 2024, "B", 9, 3], ["y", "West", 2025, "A", 9, 4], ["z", "North", 2025, "A", 30, 6], ["z", "East", 2025, "B", 8, 2]];
const div = { name: "Div", formula: "Amt/Cost" }, plus = { name: "Plus", formula: "Cost*2+1" };

/** The table's body, a row as `label: 2024 | 2025 | total`. */
async function body(spec: object): Promise<string[]> {
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z);
	const made = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, rows: [0, 1], cols: [2], layout: "tabular", subtotals: "bottom", ...spec } as unknown as PivotSpec, p, z);
	const again = await refreshPivots(made.bytes, p, z);
	assert.deepEqual([again.report.changed, again.report.skipped], [0, []]);
	const cells = (await readWorkbook(made.bytes, p)).sheets.find((s) => s.name === made.sheet)!.cells, out: string[] = [];
	for (let r = 5; r < 40; r++) {
		const at = (c: string) => cells.get(`${c}${r}`)?.value ?? "", show = (v: unknown) => (typeof v === "number" ? String(Math.round(v * 1e4) / 1e4) : String(v));
		if (at("A") || at("B")) out.push(`${[at("A"), at("B")].filter(Boolean).join(" ")}: ${["C", "D", "E"].map((c) => show(at(c))).join(" | ")}`);
	}
	return out;
}
const as = (kind: string, more: object = {}, field = 4) => ({ values: [{ field, fn: "sum", show: { as: kind, base: 1, ...more } }] });

test("a calculated field has a value where a row and a column have no data together", async () => {
	const lines = await body({ values: [{ field: 6, fn: "sum" }], calculated: [plus] });
	assert.deepEqual(lines.slice(0, 4), ["w Alps: 3 | 1 | 3", "East: 1 | 3 | 3", "Zed: 1 | 3 | 3", "w Total: 3 | 5 | 7"]);
});

test("an error in a column of totals goes into the totals under it, and in no other column", async () => {
	const lines = await body({ values: [{ field: 6, fn: "sum" }], calculated: [div] });
	assert.deepEqual(lines.slice(-7), ["y East: #DIV/0! | #DIV/0! | #DIV/0!", "West: 3 | 2.25 | 2.5714", "y Total: 4.3333 | 2.25 | #DIV/0!", "z East: #DIV/0! | 4 | 4", "North: #DIV/0! | 5 | 5", "z Total: #DIV/0! | 4.75 | 4.75", "Grand Total: 4.7143 | 5.2273 | #DIV/0!"]);
});

test("the item before is the nearest with a row beside it, and two empty values differ by 0", async () => {
	assert.deepEqual((await body(as("difference", { item: "previous" }))).filter((l) => !l.includes("Total")), ["w Alps:  |  | ", "East: -3 | 5 | 2", "Zed: 0 | 18 | 18", "x East:  |  | ", "North: -10 | 20 | 10", "West: 7 | -30 | -23", "y East:  |  | ", "West: 5 | 9 | 14", "z East:  |  | ", "North: 0 | 22 | 22"]);
	const share = await body(as("percent", { item: "previous" }));
	assert.deepEqual([share[2], share[4], share[8]], ["Zed: #NULL! | 4.6 | 4.6", "x East: 1 | 1 | 1", "y East: 1 |  | 1"]);
});

test("ranks go on with the next number after a tie, among the rows shown", async () => {
	const lines = await body({ ...as("rankAscending", {}, 6), calculated: [plus] });
	assert.deepEqual(lines.slice(0, 3), ["w Alps: 2 | 1 | 1", "East: 1 | 2 | 1", "Zed: 1 | 2 | 1"]);
	assert.deepEqual(lines.slice(4, 7), ["x East: 3 | 3 | 3", "North: 1 | 2 | 2", "West: 2 | 1 | 1"]);
});

test("a share of a running total is of the total over it", async () => {
	const lines = await body({ values: [{ field: 4, fn: "max", show: { as: "percentOfRunningTotal", base: 1 } }] });
	assert.deepEqual([lines[1], lines[2], lines[4], lines[12]], ["East: 1 | 0.2174 | 0.3478", "Zed: 1 | 1.2174 | 1.3478", "x East: 1 | 0.3333 | 0.3333", "North:  | 1.2667 | 1.2667"]);
});

test("without subtotals, a share of a running total is of the grand total, and along an outer field of its items' sum", async () => {
	const share = (field: number, fn: string, base: number) => ({ values: [{ field, fn, show: { as: "percentOfRunningTotal", base } }], ...(field === 6 ? { calculated: [plus] } : {}) });
	const off = await body({ ...share(4, "max", 1), subtotals: "off" });
	assert.deepEqual([off[0], off[2], off[9]], ["w Alps: 0.3 | 0 | 0.1", "Zed: 0.3 | 0.9333 | 1.0333", "North: 0 | 1.2667 | 1.2667"]);
	const outer = await body(share(6, "sum", 0));
	assert.deepEqual([outer[1], outer[3], outer[4]], ["East: 0.125 | 0.15 | 0.125", "w Total: 0.2 | 0.1111 | 0.1186", "x East: 0.75 | 0.7 | 0.75"]);
});

const amt = { field: 4, fn: "sum" }, east = { field: 1, name: "EW", formula: "East*West" }, both = { field: 2, name: "Both", formula: "'2024'+'2025'" };
/** Every cell of a pivot table's body and its headings, a row at a time. */
async function grid(spec: object): Promise<string[]> {
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z);
	const made = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, layout: "tabular", subtotals: "bottom", values: [amt], ...spec } as unknown as PivotSpec, p, z);
	const again = await refreshPivots(made.bytes, p, z);
	assert.deepEqual([again.report.changed, again.report.relaid, again.report.skipped], [0, [], []]);
	const cells = (await readWorkbook(made.bytes, p)).sheets.find((s) => s.name === made.sheet)!.cells;
	return Array.from({ length: 30 }, (_, r) => ["A", "B", "C", "D", "E"].map((c) => cells.get(`${c}${r + 4}`)?.value ?? "").join("|").replace(/\|+$/, "")).filter(Boolean);
}
// Kinds of filter by their places in the list: 0 top, 1 bottom, 4 less than, 7 doesn't contain.
const by = (field: number, kind: number, text: string) => makeFilter(field, kind, text);

test("a value filter on the rows leaves the columns their lines, and one on the columns the rows theirs", async () => {
	assert.deepEqual(await grid({ rows: [1], cols: [2], filters: [by(1, 4, "20")] }), ["Region|2024|2025|Grand Total", "Alps|3||3", "Grand Total|3||3"]);
	assert.deepEqual(await grid({ rows: [1], cols: [2], filters: [by(2, 0, "1")] }), ["Region|2025|Grand Total", "Alps", "East|23|23", "North|60|60", "West|9|9", "Zed|23|23", "Grand Total|115|115"]);
	// A label filter takes the lines it leaves nothing in.
	assert.deepEqual((await grid({ rows: [1], cols: [2], filters: [by(2, 7, "2024")] }))[1], "East|23|23");
});

test("value filters go in the order they're listed, and an item an earlier one left nothing in counts as 0", async () => {
	const kind = by(3, 2, "20"), shop = by(0, 4, "30");
	assert.deepEqual(await grid({ rows: [0], cols: [3], filters: [kind, shop] }), ["Shop|A|B|Grand Total", "y|13|9|22", "Grand Total|13|9|22"]);
	assert.deepEqual(await grid({ rows: [0], cols: [3], filters: [shop, kind] }), ["Shop|Grand Total", "y", "Grand Total"]);
	assert.deepEqual(await grid({ rows: [3, 2], cols: [0], filters: [by(0, 1, "2"), by(2, 0, "2")] }), ["Kind|Year|w|y|Grand Total", "A|2024|3|4|7", "|2025|28|9|37", "A Total||31|13|44", "B|2024||9|9", "|2025", "B Total|||9|9", "Grand Total||31|22|53"]);
});

test("calculated items are filtered by their own labels and values", async () => {
	assert.deepEqual(await grid({ rows: [1], cols: [2], items: [east], filters: [by(2, 0, "1")] }), ["Region|2025|Grand Total", "Alps", "East|23|23", "North|60|60", "West|9|9", "Zed|23|23", "EW|207|207", "Grand Total|322|322"]);
	assert.deepEqual(await grid({ rows: [1], cols: [2], items: [both], filters: [by(1, 4, "30"), by(2, 0, "1")] }), ["Region|2024|Both|Grand Total", "Alps|3|3|6", "Grand Total|3|3|6"]);
	assert.deepEqual(await grid({ rows: [0, 1], cols: [2], items: [east], filters: [by(0, 7, "x"), by(1, 0, "2")] }), ["Shop|Region|2024|2025|Grand Total", "w|East||5|5", "|Zed||23|23", "w Total|||28|28", "y|West|9|9|18", "|EW|36|0|36", "y Total||45|9|54", "z|East||8|8", "|North||30|30", "z Total|||38|38", "Grand Total||45|75|120"]);
});

test("a pivot table whose filters leave nothing is emptied as Excel empties it, and fills again when its data is back", async () => {
	const start = async (spec: object) => createPivot(await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z),
		{ sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, layout: "tabular", subtotals: "bottom", values: [amt], ...spec } as unknown as PivotSpec, p, z);
	const seen = async (bytes: Uint8Array, name: string) => {
		const cells = (await readWorkbook(bytes, p)).sheets.find((s) => s.name === name)!.cells;
		return Array.from({ length: 30 }, (_, r) => ["A", "B", "C", "D", "E", "F"].map((c) => cells.get(`${c}${r + 3}`)?.value ?? "").join("|").replace(/\|+$/, "")).filter(Boolean);
	};
	const amounts = (v?: number) => ROWS.slice(1).map((r, i) => ({ sheet: S, ref: `N${i + 2}`, value: v ?? r[4]! }));
	for (const [spec, empty] of [
		[{ rows: [0, 1], cols: [2], filters: [by(0, 2, "30")] }, ["Sum of Amt||Year", "Shop|Region|2024|2025|Grand Total", "Grand Total"]],
		// A filter on an inner field takes the grand total too.
		[{ rows: [0, 1], cols: [2], filters: [by(1, 2, "20")] }, ["Sum of Amt||Year", "Shop|Region|2024|2025|Grand Total"]],
		[{ rows: [2], cols: [0, 1], filters: [by(1, 2, "20")] }, ["Sum of Amt|Shop|Region", "Year", "2024", "2025", "Grand Total"]],
		[{ rows: [2], cols: [0], grandCol: false, filters: [by(0, 2, "30")] }, ["Sum of Amt|Shop", "Year", "2024", "2025", "Grand Total"]],
	] as const) {
		const made = await start(spec), full = await seen(made.bytes, made.sheet);
		const none = await refreshPivots(await applyEdits(made.bytes, amounts(1), p, z), p, z);
		assert.deepEqual([none.report.skipped, await seen(none.bytes, made.sheet)], [[], empty]);
		// Made with nothing to show, it's the same, and its filters can be taken off.
		const bare = await createPivot(await applyEdits(made.bytes, amounts(1), p, z), { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, layout: "tabular", subtotals: "bottom", values: [amt], ...spec } as unknown as PivotSpec, p, z);
		assert.deepEqual(await seen(bare.bytes, bare.sheet), empty);
		const f = await pivotFieldsAt(bare.bytes, bare.sheet, 3, 1, p, z);
		assert.ok(typeof f !== "string", String(f));
		assert.ok((await seen((await changePivot(bare.bytes, bare.sheet, 3, 1, { ...f.spec, filters: [] }, p, z)).bytes, bare.sheet)).length > 3);
		// GETPIVOTDATA reads no cell past its end.
		const zip = await JSZip.loadAsync(none.bytes), part = async (n: string) => p(await zip.file(Object.keys(zip.files).find((x) => x.includes(n) && x.endsWith(".xml"))!)!.async("string")), def = await part("pivotTables/pivotTable");
		const [r2, c2] = [/\d+$/, /[A-Z]+(?=\d+$)/].map((x) => x.exec(def.getElementsByTagName("location")[0]!.getAttribute("ref")!)![0]);
		for (const [, ref] of pivotData(made.sheet, def, await part("pivotCacheDefinition"))!.cells) assert.ok(Number(ref.slice(1)) <= Number(r2) && ref.slice(0, 1) <= c2!, `${ref} is outside the table`);
		const back = await refreshPivots(await applyEdits(none.bytes, amounts(), p, z), p, z);
		assert.deepEqual([back.report.skipped, await seen(back.bytes, made.sheet)], [[], full]);
	}
});

test("an item new to the data goes by its field's value filter at once", async () => {
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z);
	const made = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, rows: [0], cols: [], layout: "tabular", subtotals: "bottom", values: [amt], filters: [by(0, 2, "30")] } as unknown as PivotSpec, p, z);
	for (const [amount, rows] of [[5, ["w", "x", "z", "Grand Total"]], [500, ["w", "x", "z", "new", "Grand Total"]]] as const) {
		const got = await refreshPivots(await applyEdits(made.bytes, [{ sheet: S, ref: "J9", value: "new" }, { sheet: S, ref: "N9", value: amount }], p, z), p, z);
		const cells = (await readWorkbook(got.bytes, p)).sheets.find((s) => s.name === made.sheet)!.cells;
		assert.deepEqual([got.report.skipped, [4, 5, 6, 7, 8].map((r) => cells.get(`A${r}`)?.value ?? null).filter((v) => v !== null)], [[], rows]);
	}
});

test("a value's number format and a label's place are right with a calculated item, and after filters emptied it", async () => {
	const look = async (bytes: Uint8Array, name: string) => {
		const wb = await readWorkbook(bytes, p), s = wb.sheets.find((x) => x.name === name)!;
		return [...s.cells].filter(([, c]) => c.value !== null && c.value !== "").map(([ref, c]) => { const x = wb.styles?.[c.style]; return `${ref} ${String(c.value)} ${x?.fmt ?? "General"} ${x?.align ?? ""} ${String(x?.indent ?? 0)}`; }).sort();
	};
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z);
	const made = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, rows: [2, 1], cols: [0], layout: "compact", subtotals: "bottom", valuesOnRows: true, values: [{ field: 4, fn: "sum", show: { as: "percentOfCol" } }, { field: 5, fn: "sum" }], items: [{ field: 1, name: "EW", formula: "East+West" }], filters: [by(1, 2, "20")] } as unknown as PivotSpec, p, z);
	const was = await look(made.bytes, made.sheet), rows = new Map(was.filter((x) => x.startsWith("A")).map((x) => [/^A(\d+)/.exec(x)![1], x]));
	const values = was.filter((x) => /^[B-F]\d+ -?[\d.]+ /.test(x));
	assert.ok(values.length > 8);
	for (const x of values) assert.equal(/ 0\.00% /.test(x), /Sum of Amt/.test(rows.get(/^[A-Z]+(\d+)/.exec(x)![1])!), x);
	const amounts = (v?: number) => ROWS.slice(1).map((r, i) => ({ sheet: S, ref: `N${i + 2}`, value: v ?? r[4]! }));
	const none = await refreshPivots(await applyEdits(made.bytes, amounts(1), p, z), p, z), back = await refreshPivots(await applyEdits(none.bytes, amounts(), p, z), p, z);
	assert.ok((await look(none.bytes, made.sheet)).length < 10);
	assert.deepEqual([back.report.skipped, await look(back.bytes, made.sheet)], [[], was]);
});

test("which filter took the last of an empty pivot table's columns says whether it has a grand total", async () => {
	const at = (v: (n: number) => number) => ROWS.slice(1).map((r, i) => ({ sheet: S, ref: `N${i + 2}`, value: v(r[4] as number) }));
	const spec = { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, rows: [], cols: [0, 1], layout: "tabular", subtotals: "top", values: [amt], filters: [by(1, 2, "10"), by(0, 4, "10")] } as unknown as PivotSpec;
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z);
	const head = async (b: Uint8Array, name: string) => [...(await readWorkbook(b, p)).sheets.find((s) => s.name === name)!.cells.values()].some((c) => c.value === "Grand Total");
	const made = await createPivot(book, spec, p, z), low = await refreshPivots(await applyEdits(made.bytes, at(() => 1), p, z), p, z), high = await refreshPivots(await applyEdits(low.bytes, at((n) => n), p, z), p, z);
	assert.deepEqual([await head(made.bytes, made.sheet), await head(low.bytes, made.sheet), await head(high.bytes, made.sheet)], [true, false, true]);
});

test("items with no data go by label and value filters as 0, as in Excel", async () => {
	const book = await applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), ROWS.flatMap((r, i) => r.map((value, c) => ({ sheet: S, ref: `${"JKLMNO"[c]}${i + 1}`, value }))), p, z);
	const seen = async (bytes: Uint8Array, name: string) => {
		const cells = (await readWorkbook(bytes, p)).sheets.find((s) => s.name === name)!.cells;
		return Array.from({ length: 40 }, (_, r) => ["A", "B", "C", "D"].map((c) => cells.get(`${c}${r + 4}`)?.value ?? "").join("|").replace(/\|+$/, "")).filter(Boolean);
	};
	const rows01 = { rows: [0, 1], cols: [] }, east = ["w|East|5", "|West", "|Zed|23", "w Total||28", "x|East|20", "|West|7", "|Zed", "x Total||27", "y|East|4", "|West|20", "|Zed", "y Total||24", "z|East|8", "|West", "|Zed", "z Total||8", "Grand Total||87"];
	for (const [spec, full, want] of [
		// Those with no data pass "less than 9", the outer filter first.
		[{ ...rows01, filters: [by(0, 2, "30"), by(1, 4, "9")] }, [1], ["w|Alps|3", "|East|5", "|North", "|West", "w Total||8", "x|Alps", "|West|7", "|Zed", "x Total||7", "z|Alps", "|East|8", "|West", "|Zed", "z Total||8", "Grand Total||23"]],
		[{ ...rows01, filters: [makeFilter(1, 6, "e")] }, [1], east],
		[{ ...rows01, filters: [by(1, 2, "9")] }, [1], ["w|Zed|23", "w Total||23", "x|East|20", "|North|30", "x Total||50", "y|West|20", "y Total||20", "z|North|30", "z Total||30", "Grand Total||123"]],
		// A filter on a column leaves the rows with no data theirs.
		[{ rows: [0], cols: [1], filters: [makeFilter(1, 6, "Z")] }, [0], ["Shop|Zed|Grand Total", "w|23|23", "x", "y", "z", "Grand Total|23|23"]],
	] as const) {
		const made = await createPivot(book, { sheet: S, rect: { r1: 1, c1: 10, r2: 13, c2: 15 }, layout: "tabular", subtotals: "bottom", values: [amt], ...spec } as unknown as PivotSpec, p, z);
		const zip = await JSZip.loadAsync(made.bytes);
		let n = -1;
		zip.file(made.path, (await zip.file(made.path)!.async("string")).replace(/<pivotField\b[^>]*>/g, (x) => (n++, (full as readonly number[]).includes(n) ? x.replace(' showAll="0"', "") : x)));
		// Excel's data: y's West in 2024 is 11.
		const got = await refreshPivots(await applyEdits(await zip.generateAsync({ type: "uint8array" }), [{ sheet: S, ref: "N10", value: 11 }], p, z), p, z);
		assert.deepEqual([got.report.skipped, await seen(got.bytes, made.sheet)], [[], want]);
		// Its filters off and on again, by changing its fields.
		const f = await pivotFieldsAt(got.bytes, made.sheet, 3, 1, p, z);
		assert.ok(typeof f !== "string", String(f));
		const off = await changePivot(got.bytes, made.sheet, 3, 1, { ...f.spec, filters: [] }, p, z);
		assert.notDeepEqual(await seen(off.bytes, made.sheet), want);
		assert.deepEqual(await seen((await changePivot(off.bytes, made.sheet, 3, 1, f.spec, p, z)).bytes, made.sheet), want);
	}
});
