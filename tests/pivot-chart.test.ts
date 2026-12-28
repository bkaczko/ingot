// Pivot charts follow their pivot table: a series for each column it has now and a label for each row, looks kept.
import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { readWorkbook } from "../src/xlsx";
import type { CellValue } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { insertChart } from "../src/chart-insert";
import type { PivotSpec } from "../src/pivot-create";
import { changePivot, pivotFieldsAt } from "../src/pivot-change";
import { pickPivotSlicer, refreshPivots } from "../src/pivot-refresh";
import { insertPivotSlicers } from "../src/slicer-insert";
import { salesPivot } from "./pivot-book";
import { strictly } from "./slicer-book";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const CHART = "xl/charts/chart2.xml", PIE = "xl/charts/chart1.xml";
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)!.async("string");
const patch = async (b: Uint8Array, changes: Record<string, (x: string) => string>) => {
	const zip = await JSZip.loadAsync(b);
	for (const [name, f] of Object.entries(changes)) zip.file(name, f(await zip.file(name)!.async("string")));
	return zip.generateAsync({ type: "uint8array" });
};
const set = (b: Uint8Array, cells: Record<string, CellValue>, sheet = "Net Worth") => applyEdits(b, Object.entries(cells).map(([ref, value]) => ({ sheet, ref, value })), parseXml, serialize);
const refresh = (b: Uint8Array) => refreshPivots(b, parseXml, serialize);

/** A chart's series: their cells and saved texts and values, and their colour. */
async function series(b: Uint8Array, path = CHART) {
	const doc = parseXml(await part(b, path));
	const all = (el: Document | Element, name: string) => Array.from(el.getElementsByTagNameNS("*", name));
	return all(doc, "ser").map((s) => {
		const of = (name: string) => all(s, name)[0], saved = (el?: Element) => (el ? all(el, "pt").map((p) => `${p.getAttribute("idx")}:${p.textContent}`).join(" ") : "");
		const look = Array.from(s.childNodes).find((n) => (n as Element).localName === "spPr") as Element | undefined;
		const color = look ? [...all(look, "srgbClr"), ...all(look, "schemeClr")][0]?.getAttribute("val") : undefined;
		return { f: ["tx", "cat", "val"].map((n) => all(of(n) ?? s, "f")[0]?.textContent?.replace(/^.*!/, "").replace(/\$/g, "")).join(" "), name: all(of("tx")!, "v")[0]?.textContent, cats: of("cat") && all(of("cat")!, "lvl").length ? all(of("cat")!, "lvl").map(saved).join(" / ") : saved(of("cat")), vals: saved(of("val")), color };
	});
}

const pts = (vs: (string | number | null)[]) => `<c:ptCount val="${vs.length}"/>${vs.map((v, i) => (v === null ? "" : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join("")}`;
/** A pivot table with a column chart of it, as Excel saves one. */
async function charted(spec: Omit<PivotSpec, "sheet" | "rect">, sers: { tx: string; name: string; val: string; vals: (number | null)[]; look?: string }[], cat: string, cats: string): Promise<{ bytes: Uint8Array; sheet: string }> {
	const p = await salesPivot(spec, parseXml, serialize);
	const made = await insertChart(p.bytes, p.sheet, `${p.sheet}!A4:B6`, "column", "", await readWorkbook(p.bytes, parseXml), parseXml, serialize);
	assert.equal(made.part, CHART);
	const xml = sers.map((s, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>${p.sheet}!${s.tx}</c:f><c:strCache>${pts([s.name])}</c:strCache></c:strRef></c:tx><c:spPr>${s.look ?? `<a:solidFill><a:schemeClr val="accent${i + 1}"/></a:solidFill>`}</c:spPr><c:invertIfNegative val="0"/><c:cat>${cats.replace("REF", `${p.sheet}!${cat}`)}</c:cat><c:val><c:numRef><c:f>${p.sheet}!${s.val}</c:f><c:numCache><c:formatCode>0.0</c:formatCode>${pts(s.vals)}</c:numCache></c:numRef></c:val></c:ser>`).join("");
	const bytes = await patch(made.bytes, { [CHART]: (x) => x.replace(/<c:chart>/, `<c:pivotSource><c:name>[Book1.xlsx]${p.sheet}!PivotTable1</c:name><c:fmtId val="0"/></c:pivotSource><c:chart>`).replace(/<c:ser>.*<\/c:ser>/s, xml) });
	return { bytes, sheet: p.sheet };
}
const flat = (vs: string[]) => `<c:strRef><c:f>REF</c:f><c:strCache>${pts(vs)}</c:strCache></c:strRef>`;
const SUM = [{ field: 3, fn: "sum" as const }];
/** Region down, Kind across. */
const crossed = (looks: (string | undefined)[] = []) => charted({ rows: [0], cols: [1], values: SUM }, [
	{ tx: "$B$3:$B$4", name: "A", val: "$B$5:$B$8", vals: [3, 7, 1], look: looks[0] },
	{ tx: "$C$3:$C$4", name: "B", val: "$C$5:$C$8", vals: [null, 8, 12], look: looks[1] },
], "$A$5:$A$8", flat(["East", "North", "South"]));

void test("a refresh gives a pivot chart the new items' labels and series", async () => {
	const { bytes } = await crossed();
	const r = await refresh(await set(bytes, { J2: "West", K3: "C" }));
	assert.deepEqual([r.report.relaid, r.report.charts], [["PivotTable1"], []]);
	const got = await series(r.bytes);
	assert.deepEqual(got.map((s) => [s.f, s.name, s.cats, s.color]), [
		["B3:B4 A5:A9 B5:B9", "A", "0:East 1:North 2:South 3:West", "accent1"],
		["C3:C4 A5:A9 C5:C9", "B", "0:East 1:North 2:South 3:West", "accent2"],
		["D3:D4 A5:A9 D5:D9", "C", "0:East 1:North 2:South 3:West", "accent3"],
	]);
	assert.equal(got[2]!.vals, "2:12");
	const xml = await part(r.bytes, CHART);
	assert.deepEqual([...xml.matchAll(/<c:order val="(\d+)"/g)].map((m) => m[1]), ["0", "1", "2"]);
	assert.equal(xml.match(/<c:formatCode>0\.0</g)?.length, 2);
	// And back.
	const back = await refresh(await set(r.bytes, { J2: "North", K3: "B" }));
	assert.deepEqual(await series(back.bytes), await series(bytes));
});

void test("a series keeps its look when one before it goes", async () => {
	const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>';
	const { bytes, sheet } = await crossed([undefined, red]);
	const s = await insertPivotSlicers(bytes, sheet, 4, 1, [1], parseXml, serialize);
	const r = await pickPivotSlicer(s, "Slicer_Kind", [1], parseXml, serialize);
	assert.deepEqual((await series(r.bytes)).map((x) => [x.f, x.name, x.cats, x.vals, x.color]), [["B3:B4 A5:A7 B5:B7", "B", "0:North 1:South", "0:8 1:12", "FF0000"]]);
	const all = await pickPivotSlicer(r.bytes, "Slicer_Kind", [0, 1], parseXml, serialize);
	assert.deepEqual((await series(all.bytes)).map((x) => [x.name, x.f]), [["A", "B3:B4 A5:A8 B5:B8"], ["B", "C3:C4 A5:A8 C5:C8"]]);
	assert.equal((await series(all.bytes))[1]!.color, "FF0000");
});

void test("labels of two row fields come in levels, without the subtotals", async () => {
	const levels = `<c:multiLvlStrRef><c:f>REF</c:f><c:multiLvlStrCache><c:ptCount val="5"/><c:lvl/><c:lvl/></c:multiLvlStrCache></c:multiLvlStrRef>`;
	const { bytes } = await charted({ rows: [0, 1], cols: [], values: SUM }, [{ tx: "$B$3", name: "Total", val: "$B$4:$B$12", vals: [3, 7, 8, 1, 12] }], "$A$4:$A$12", levels);
	const r = await refresh(await set(bytes, { M2: 6 }));
	assert.deepEqual([r.report.charts, r.report.relaid], [[], []]);
	const [s] = await series(r.bytes);
	assert.equal(s!.name, "Total");
	assert.equal(s!.cats, "0:A 1:A 2:B 3:A 4:B / 0:East 1:North 3:South");
	assert.equal(s!.vals.split(" ")[1], "1:8");
});

void test("changing a pivot table's fields draws its chart again", async () => {
	const { bytes, sheet } = await crossed();
	const got = await pivotFieldsAt(bytes, sheet, 5, 1, parseXml);
	assert.ok(typeof got !== "string", String(got));
	const c = await changePivot(bytes, sheet, 5, 1, { ...got.spec, rows: [1], cols: [] }, parseXml, serialize);
	assert.deepEqual(c.charts, []);
	assert.deepEqual((await series(c.bytes)).map((x) => [x.f, x.name, x.cats]), [["B3 A4:A6 B4:B6", "Total", "0:A 1:B"]]);
});

void test("a chart follows its pivot table's values from the columns to the rows", async () => {
	const { bytes, sheet } = await crossed();
	const got = await pivotFieldsAt(bytes, sheet, 5, 1, parseXml);
	assert.ok(typeof got !== "string", String(got));
	const c = await changePivot(bytes, sheet, 5, 1, { ...got.spec, cols: [], values: [...got.spec.values, { field: 3, fn: "count" }], valuesOnRows: true }, parseXml, serialize);
	assert.deepEqual(c.charts, []);
	const [s, more] = await series(c.bytes);
	assert.equal(more, undefined);
	assert.deepEqual([s!.f, s!.name, s!.cats], ["B3 A4:A14 B4:B14", "Total", "0:Sum of Amt 1:Count of Amt 2:Sum of Amt 3:Count of Amt 4:Sum of Amt 5:Count of Amt / 0:East 2:North 4:South"]);
	assert.match(s!.vals, /^0:3 1:\d/);
});

/** `crossed` with a look kept for Kind A's series, B's, and B's point for the North. */
async function keeping() {
	const { bytes, sheet } = await crossed();
	const def = Object.keys((await JSZip.loadAsync(bytes)).files).filter((n) => /pivotTables\/pivotTable\d+\.xml$/.test(n)).at(-1)!;
	const ref = (f: number, x: number) => `<reference field="${f}" count="1" selected="0"><x v="${x}"/></reference>`;
	const one = (format: number, refs: string[], series = "") => `<chartFormat chart="0" format="${format}"${series}><pivotArea type="data" outline="0" fieldPosition="0"><references count="${refs.length}">${refs.join("")}</references></pivotArea></chartFormat>`;
	const V = ref(4294967294, 0), kept = `<chartFormats count="3">${one(0, [V, ref(1, 0)], ' series="1"')}${one(1, [V, ref(1, 1)], ' series="1"')}${one(2, [V, ref(1, 1), ref(0, 1)])}</chartFormats>`;
	const fmt = (i: number, rgb: string) => `<c:pivotFmt><c:idx val="${i}"/><c:spPr><a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill></c:spPr></c:pivotFmt>`;
	return { sheet, bytes: await patch(bytes, {
		[def]: (x) => x.replace("<pivotTableStyleInfo", `${kept}<pivotTableStyleInfo`),
		[CHART]: (x) => x.replace("<c:plotArea>", `<c:pivotFmts>${fmt(0, "FF0000")}${fmt(1, "00FF00")}${fmt(2, "0000FF")}</c:pivotFmts><c:plotArea>`),
	}) };
}
const keptIn = async (b: Uint8Array) => {
	const zip = await JSZip.loadAsync(b), out: string[] = [];
	for (const n of Object.keys(zip.files).filter((x) => /pivotTables\/pivotTable\d+\.xml$/.test(x))) for (const m of (await zip.file(n)!.async("string")).matchAll(/<chartFormat chart="(\d+)" format="(\d+)"( series="1")?>.*?<\/chartFormat>/gs)) out.push(`${m[2]}${m[3] ? "s" : ""}:${[...m[0].matchAll(/<reference field="(\d+)"[^>]*><x v="(\d+)"/g)].map((r) => `${r[1] === "4294967294" ? "v" : r[1]}=${r[2]}`).join(",")}`);
	return out;
};

void test("a chart's own formats stay with their items when the fields change", async () => {
	const { bytes, sheet } = await keeping();
	assert.deepEqual(await keptIn(bytes), ["0s:v=0,1=0", "1s:v=0,1=1", "2:v=0,1=1,0=1"]);
	const read = async (b: Uint8Array) => { const got = await pivotFieldsAt(b, sheet, 5, 1, parseXml); assert.ok(typeof got !== "string", String(got)); return got.spec; };
	const spec = await read(bytes);
	// The same fields again, and turned round: Excel keeps them all, used or not.
	const again = await changePivot(bytes, sheet, 5, 1, spec, parseXml, serialize);
	assert.deepEqual([await keptIn(again.bytes), again.charts], [await keptIn(bytes), []]);
	const turned = await changePivot(bytes, sheet, 5, 1, { ...spec, rows: [1], cols: [0] }, parseXml, serialize);
	assert.deepEqual([await keptIn(turned.bytes), turned.charts], [await keptIn(bytes), []]);
	// Turned back, each series and point has its own colour.
	const back = await changePivot(turned.bytes, sheet, 5, 1, { ...(await read(turned.bytes)), rows: [0], cols: [1] }, parseXml, serialize);
	const got = await series(back.bytes);
	assert.deepEqual(got.map((s) => [s.name, s.color]), [["A", "FF0000"], ["B", "00FF00"]]);
	// A value put before it: the formats follow theirs.
	const two = await changePivot(bytes, sheet, 5, 1, { ...spec, values: [{ field: 3, fn: "count" }, ...spec.values] }, parseXml, serialize);
	assert.deepEqual(await keptIn(two.bytes), ["0s:v=1,1=0", "1s:v=1,1=1", "2:v=1,1=1,0=1"]);
	// A field taken out takes the formats that name it.
	const less = await changePivot(bytes, sheet, 5, 1, { ...spec, rows: [1], cols: [] }, parseXml, serialize);
	assert.deepEqual(await keptIn(less.bytes), ["0s:v=0,1=0", "1s:v=0,1=1"]);
	const none = await changePivot(bytes, sheet, 5, 1, { ...spec, cols: [] }, parseXml, serialize);
	assert.deepEqual([await keptIn(none.bytes), none.charts], [[], []]);
});

void test("a chart that isn't what its pivot table gave is left alone, and said so", async () => {
	const { bytes } = await crossed();
	const odd = await patch(bytes, { [CHART]: (x) => x.replace("$C$5:$C$8", "$C$5:$C$7") });
	const r = await refresh(await set(odd, { J2: "West" }));
	assert.deepEqual(r.report.charts, ["PivotTable1"]);
	assert.equal(await part(r.bytes, CHART), await part(odd, CHART));
	// Nothing changed: nothing to say.
	assert.deepEqual((await refresh(odd)).report.charts, []);
});

void test("a pivot chart in a Strict workbook stays Strict", async () => {
	const { bytes } = await crossed();
	const r = await refresh(await set(await strictly(bytes), { K3: "C" }));
	assert.equal((await series(r.bytes)).length, 3);
	assert.doesNotMatch(await part(r.bytes, CHART), /schemas\.openxmlformats\.org\/drawingml/);
});

void test("Excel's own pivot pie follows its slicer, each slice in the next colour", async () => {
	const b = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	const at = async (x: Uint8Array) => { const [s] = await series(x, PIE); return [s!.f, s!.cats, s!.vals]; };
	assert.equal((await refresh(b)).report.charts.length, 0);
	const r = await pickPivotSlicer(b, "Slicer_Team", [0], parseXml, serialize);
	assert.deepEqual([r.report.charts, await at(r.bytes)], [[], ["B3 A4:A10 B4:B10", "0:A 1:AE 2:B 3:K 4:OE 5:SE", "0:6 1:1 2:1 3:3 4:1 5:2"]]);
	const more = await pickPivotSlicer(r.bytes, "Slicer_Team", [0, 1], parseXml, serialize);
	const slices = [...(await part(more.bytes, PIE)).matchAll(/<c:dPt><c:idx val="(\d+)"\/>.*?<a:schemeClr val="(accent\d)"/gs)].map((m) => `${m[1]}${m[2]}`);
	assert.deepEqual(slices, [1, 2, 3, 4, 5, 6, 1, 2, 3].map((a, i) => `${i}accent${a}`));
});

void test("a pivot chart follows its table again after slicers left it nothing", async () => {
	const { bytes, sheet } = await crossed();
	let b = await insertPivotSlicers(bytes, sheet, 5, 1, [0, 1], parseXml, serialize);
	const zip = await JSZip.loadAsync(b), names = new Map<string, string>();
	for (const n of Object.keys(zip.files).filter((x) => /slicerCaches\/[^/]+\.xml$/.test(x))) { const d = parseXml(await zip.file(n)!.async("string")).documentElement; names.set(d.getAttribute("sourceName")!, d.getAttribute("name")!); }
	const pick = async (field: string, k: number[]) => { const r = await pickPivotSlicer(b, names.get(field)!, k, parseXml, serialize); b = r.bytes; return r.report.charts.length; };
	const before = (await series(b)).map((s) => [s.f, s.name, s.cats, s.vals]), regions = (await part(b, "xl/pivotCache/pivotCacheDefinition1.xml")).match(/<cacheField name="Region".*?<\/cacheField>/s)![0], all = [...regions.matchAll(/<s v="([^"]*)"/g)].map((m) => m[1]);
	await pick("Region", [all.indexOf("East")]);
	assert.equal(await pick("Kind", [1]), 1);
	assert.equal(await pick("Kind", [0, 1]), 0);
	await pick("Region", all.map((_, i) => i));
	assert.deepEqual((await series(b)).map((s) => [s.f, s.name, s.cats, s.vals]), before);
});
