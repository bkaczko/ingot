import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync, writeFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { applyCellFormats } from "../src/styles";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { refreshPivots } from "../src/pivot-refresh";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const S = "Net Worth", HEADS = ["Region", "Kind", "Amt", "Cost"];
const rows = [["East", "A", 10, 4], ["East", "B", 20, 5], ["North", "A", 5, 1], ["North", "C", 7, 7], ["West", "A", 40, 10]];
const source = () => applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), [HEADS, ...rows].flatMap((row, i) => row.map((value, j) => ({ sheet: S, ref: `${"JKLM"[j]}${1 + i}`, value }))), parseXml, serialize);
const spec: PivotSpec = { sheet: S, rect: { r1: 1, c1: 10, r2: rows.length + 1, c2: 13 }, rows: [0, 1], cols: [], values: [{ field: 2, fn: "sum" }, { field: 3, fn: "sum" }] };
const VALUE = (d: number) => `<reference field="4294967294" count="1" selected="0"><x v="${d}"/></reference>`, ITEM = (f: number, k: number, more = "") => `<reference field="${f}" count="1"${more}><x v="${k}"/></reference>`;
const area = (attrs: string, refs: string[]) => `<pivotArea ${attrs} fieldPosition="0"><references count="${refs.length}">${refs.join("")}</references></pivotArea>`;
/** North's own line of Sum of Cost in yellow, East's B label in red, and the Sum of Amt heading in bold. */
const FORMATS = [area("", [VALUE(1), ITEM(0, 1)]), area(`dataOnly="0" labelOnly="1"`, [ITEM(0, 0, ` selected="0"`), ITEM(1, 1)]), area(`dataOnly="0" labelOnly="1" outline="0"`, [VALUE(0)])];
const DXFS = [`<dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf>`, `<dxf><font><color rgb="FFFF0000"/></font></dxf>`, `<dxf><font><b/></font></dxf>`];

/** A pivot table with formats kept with it, its cells formatted as Excel leaves them. */
async function formatted(at = { yellow: "C8", red: "A7", bold: "B4" }): Promise<{ bytes: Uint8Array; sheet: string }> {
	const { bytes, sheet, path } = await createPivot(await source(), spec, parseXml, serialize);
	const look = await applyCellFormats(bytes, sheet, new Map([[at.yellow, { change: { fill: "#ffff00" } }], [at.red, { change: { color: "#ff0000" } }], [at.bold, { change: { bold: true } }]]), parseXml, serialize);
	const z = await JSZip.loadAsync(look), styles = await z.file("xl/styles.xml")!.async("string"), own = `<dxfs count="3">${DXFS.join("")}</dxfs>`;
	z.file("xl/styles.xml", /<dxfs\b[^>]*\/>/.test(styles) ? styles.replace(/<dxfs\b[^>]*\/>/, own) : /<dxfs/.test(styles) ? styles.replace(/<dxfs[\s\S]*?<\/dxfs>/, own) : styles.replace("</cellStyles>", `</cellStyles>${own}`));
	z.file(path, (await z.file(path)!.async("string")).replace("</dataFields>", `</dataFields><formats count="3">${FORMATS.map((f, i) => `<format dxfId="${i}">${f}</format>`).join("")}</formats>`));
	return { bytes: await z.generateAsync({ type: "uint8array" }), sheet };
}
/** The formatted cells: what each says, and its look. */
const marks = async (data: Uint8Array, name: string) => {
	const wb = await readWorkbook(data, parseXml), out: string[] = [], s = wb.sheets.find((x) => x.name === name)!;
	for (const [ref, c] of s.cells) { const st = wb.styles![c.style ?? 0]!; if (st.fill || st.color || st.bold) out.push(`${ref} ${String(c.value)} ${st.fill ?? ""}${st.color ?? ""}${st.bold ? "bold" : ""}`); }
	return out.sort();
};
const fields = async (d: Uint8Array, sheet: string) => { const f = await pivotFieldsAt(d, sheet, 5, 1, parseXml); assert.ok(typeof f !== "string", String(f)); return f; };

test("formats kept with a pivot table follow their items and values when its fields change", async () => {
	const { bytes, sheet } = await formatted();
	assert.deepEqual(await marks(bytes, sheet), ["A7 B #ff0000", "B4 Sum of Amt bold", "C8 8 #ffff00"]);
	const f = await fields(bytes, sheet);
	const swapped = await changePivot(bytes, sheet, 5, 1, { ...f.spec, values: [f.spec.values[1]!, f.spec.values[0]!], sorts: [{ field: 0, down: true }] }, parseXml, serialize);
	const now = await marks(swapped.bytes, sheet);
	assert.equal(now.length, 3, now.join(" | "));
	assert.ok(now.some((m) => /^B\d+ 8 #ffff00$/.test(m)) && now.some((m) => /^C\d+ Sum of Amt bold$/.test(m)) && now.some((m) => /^A\d+ B #ff0000$/.test(m)), now.join(" | "));
	const again = await fields(swapped.bytes, sheet);
	const back = await changePivot(swapped.bytes, sheet, 5, 1, { ...again.spec, values: f.spec.values, sorts: [{ field: 0, down: false }] }, parseXml, serialize);
	assert.deepEqual(await marks(back.bytes, sheet), await marks(bytes, sheet));
	const fewer = await changePivot(bytes, sheet, 5, 1, { ...f.spec, values: [f.spec.values[0]!] }, parseXml, serialize);
	assert.equal((await marks(fewer.bytes, sheet)).length, 2, "the format of a value that's gone goes with it");
	assert.equal((await refreshPivots(back.bytes, parseXml, serialize)).report.changed, 0);
});

test("a pivot table whose formats aren't where Ingot thinks isn't changed", async () => {
	const { bytes, sheet } = await formatted({ yellow: "C9", red: "A7", bold: "B4" });
	assert.match(String(await pivotFieldsAt(bytes, sheet, 5, 1, parseXml)), /formats of its own/);
});

test("write a sample of kept formats for Excel", { skip: !process.env["SAMPLES"] }, async () => {
	const { bytes, sheet } = await formatted(), f = await fields(bytes, sheet);
	const made = await changePivot(bytes, sheet, 5, 1, { ...f.spec, values: [f.spec.values[1]!, f.spec.values[0]!], sorts: [{ field: 0, down: true, measure: 1 }] }, parseXml, serialize);
	writeFileSync(`${process.env["SAMPLES"]!}/130-formats.xlsx`, made.bytes);
});

test("a kept format on empty cells moves with its item and leaves no colour behind", async () => {
	// North's line, whose C column is empty but coloured: rows Region, columns Kind.
	const { bytes: made, sheet, path } = await createPivot(await applyEdits(await source(), [{ sheet: S, ref: "K5", value: "A" }], parseXml, serialize), { ...spec, rows: [0], cols: [1], values: [spec.values[0]!] }, parseXml, serialize);
	const look = await applyCellFormats(made, sheet, new Map(["B6", "C6", "D6"].map((ref) => [ref, { change: { fill: "#ffff00" } }])), parseXml, serialize);
	const z = await JSZip.loadAsync(look), styles = await z.file("xl/styles.xml")!.async("string"), own = `<dxfs count="1">${DXFS[0]}</dxfs>`;
	z.file("xl/styles.xml", /<dxfs\b[^>]*\/>/.test(styles) ? styles.replace(/<dxfs\b[^>]*\/>/, own) : /<dxfs/.test(styles) ? styles.replace(/<dxfs[\s\S]*?<\/dxfs>/, own) : styles.replace("</cellStyles>", `</cellStyles>${own}`));
	z.file(path, (await z.file(path)!.async("string")).replace("</dataFields>", `</dataFields><formats count="1"><format dxfId="0">${area("", [ITEM(0, 1)])}</format></formats>`));
	const bytes = await z.generateAsync({ type: "uint8array" });
	const yellow = async (d: Uint8Array) => { const wb = await readWorkbook(d, parseXml), s = wb.sheets.find((x) => x.name === sheet)!; return [...new Set([...s.cells.keys(), ...(s.blank?.keys() ?? [])])].filter((ref) => wb.styles![s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0]?.fill).sort(); };
	assert.deepEqual(await yellow(bytes), ["B6", "C6", "D6"]);
	const f = await fields(bytes, sheet);
	const moved = await changePivot(bytes, sheet, 5, 1, { ...f.spec, sorts: [{ field: 0, down: false, measure: 0 }] }, parseXml, serialize);
	assert.deepEqual(await yellow(moved.bytes), ["B5", "C5", "D5"]);
	const again = await fields(moved.bytes, sheet);
	const gone = await changePivot(moved.bytes, sheet, 5, 1, { ...again.spec, rows: [1], cols: [], sorts: [] }, parseXml, serialize);
	assert.deepEqual(await yellow(gone.bytes), []);
});

/** One format of `look` kept with a pivot table of `over`, as `area`, on the cells `refs`. */
async function keeping(over: Partial<PivotSpec>, kept: string, refs: string[]): Promise<{ bytes: Uint8Array; sheet: string }> {
	const { bytes, sheet, path } = await createPivot(await source(), { ...spec, ...over }, parseXml, serialize);
	const look = await applyCellFormats(bytes, sheet, new Map(refs.map((ref) => [ref, { change: { fill: "#ffff00" } }])), parseXml, serialize);
	const z = await JSZip.loadAsync(look), styles = await z.file("xl/styles.xml")!.async("string"), own = `<dxfs count="1">${DXFS[0]}</dxfs>`;
	z.file("xl/styles.xml", /<dxfs\b[^>]*\/>/.test(styles) ? styles.replace(/<dxfs\b[^>]*\/>/, own) : /<dxfs/.test(styles) ? styles.replace(/<dxfs[\s\S]*?<\/dxfs>/, own) : styles.replace("</cellStyles>", `</cellStyles>${own}`));
	z.file(path, (await z.file(path)!.async("string")).replace("</dataFields>", `</dataFields><formats count="1"><format dxfId="0">${kept}</format></formats>`));
	return { bytes: await z.generateAsync({ type: "uint8array" }), sheet };
}
const BUTTON = (field: number, at: number) => `<pivotArea field="${field}" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisRow" fieldPosition="${at}"/>`;

test("a heading's own format goes where its field goes", async () => {
	const tab = { layout: "tabular", subtotals: "off" } as const;
	const { bytes, sheet } = await keeping(tab, BUTTON(1, 1), ["B4"]), f = await fields(bytes, sheet);
	assert.deepEqual(await marks(bytes, sheet), ["B4 Kind #ffff00"]);
	const change = async (over: Partial<PivotSpec>) => { const r = await changePivot(bytes, sheet, 5, 1, { ...f.spec, ...over }, parseXml, serialize); await fields(r.bytes, sheet); assert.equal((await refreshPivots(r.bytes, parseXml, serialize)).report.changed, 0); return marks(r.bytes, sheet); };
	assert.deepEqual(await change({ rows: [1] }), ["A4 Kind #ffff00"]);
	assert.deepEqual(await change({ rows: [1, 0] }), ["A4 Kind #ffff00"]);
	assert.deepEqual(await change({ rows: [0], cols: [1], values: [f.spec.values[0]!] }), ["B3 Kind #ffff00"]);
	assert.deepEqual(await change({ rows: [0] }), []);
	assert.deepEqual(await change({ rows: [0], pages: [1] }), []);
	// Compact has one heading, its first field's: it stays with the rows.
	assert.deepEqual(await change({ layout: "compact" }), []);
	const c = await keeping({}, BUTTON(0, 0), ["A4"]), g = await fields(c.bytes, c.sheet);
	const swapped = await changePivot(c.bytes, c.sheet, 5, 1, { ...g.spec, rows: [1, 0] }, parseXml, serialize);
	assert.deepEqual(await marks(swapped.bytes, c.sheet), ["A4 Row Labels #ffff00"]);
	await fields(swapped.bytes, c.sheet);
});

test("a value summarised another way keeps its formats; one that's gone doesn't leave them to another", async () => {
	const { bytes, sheet } = await formatted(), f = await fields(bytes, sheet), [amt, cost] = f.spec.values;
	const as = async (values: PivotSpec["values"]) => { const r = await changePivot(bytes, sheet, 5, 1, { ...f.spec, values }, parseXml, serialize); await fields(r.bytes, sheet); return marks(r.bytes, sheet); };
	assert.deepEqual(await as([amt!, { ...cost!, fn: "average" }]), ["A7 B #ff0000", "B4 Sum of Amt bold", "C8 4 #ffff00"]);
	assert.deepEqual(await as([{ ...amt!, fn: "max" }, cost!]), ["A7 B #ff0000", "B4 Max of Amt bold", "C8 8 #ffff00"]);
	// Another value of the same field: the one that's the same takes them.
	assert.deepEqual(await as([amt!, { ...cost!, fn: "count" }, cost!]), ["A7 B #ff0000", "B4 Sum of Amt bold", "D8 8 #ffff00"]);
	assert.deepEqual(await as([amt!, { ...amt!, fn: "count" }]), ["A7 B #ff0000", "B4 Sum of Amt bold"]);
});
