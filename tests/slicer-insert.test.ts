import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { deleteDrawing } from "../src/drawings";
import { saveFilter } from "../src/filter";
import { readPictures } from "../src/pictures";
import { createPivot } from "../src/pivot-create";
import { pickPivotSlicer } from "../src/pivot-refresh";
import { insertPivotSlicers, insertTableSlicers, pivotSlicerFields } from "../src/slicer-insert";
import { readSlicer } from "../src/slicers";
import { applyFormat } from "../src/styles";
import { changeTable } from "../src/table-design";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { tableSlicerBook } from "./slicer-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (b: Uint8Array, name: string) => (await JSZip.loadAsync(b)).file(name)?.async("string") ?? "";
const names = async (b: Uint8Array) => Object.values((await JSZip.loadAsync(b)).files).filter((f) => !f.dir).map((f) => f.name).sort();

/** The table's book with no slicer, drawing or filter on it. */
async function plain(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await tableSlicerBook());
	const edit = async (name: string, from: RegExp) => { zip.file(name, (await zip.file(name)!.async("string")).replace(from, "")); };
	for (const n of ["xl/slicers/slicer1.xml", "xl/slicerCaches/slicerCache1.xml", "xl/drawings/drawing1.xml"]) zip.remove(n);
	await edit("xl/_rels/workbook.xml.rels", /<Relationship [^>]*slicerCache1[^>]*>/);
	await edit("xl/worksheets/_rels/sheet1.xml.rels", /<Relationship [^>]*(?:drawing1|slicer1)[^>]*>/g);
	await edit("xl/workbook.xml", /<definedNames>.*<\/definedNames>|<extLst>.*<\/extLst>/g);
	await edit("xl/worksheets/sheet1.xml", /<drawing[^>]*>| hidden="1"|<extLst>.*<\/extLst>/g);
	await edit("xl/tables/table1.xml", /<filterColumn.*<\/filterColumn>/);
	return zip.generateAsync({ type: "uint8array" });
}

test("a new table slicer is listed everywhere Excel lists one, drawn, and filters", async () => {
	const start = await plain();
	assert.ok(!(await names(start)).some((n) => /slicer|drawing1/.test(n)));
	const b = await insertTableSlicers(start, "T", [0, 1], parseXml, serialize);
	const wb = await part(b, "xl/workbook.xml"), sheet = await part(b, "xl/worksheets/sheet1.xml");
	assert.match(wb, /<definedName name="Slicer_Fruit">#N\/A<\/definedName><definedName name="Slicer_Qty">/);
	assert.match(wb, /uri="\{46BE6895-7355-4a93-B00E-2C351335B9C9\}"[^>]*><x15:slicerCaches[^>]*><x14:slicerCache [^>]*r:id="rId\d+"/);
	assert.match(sheet, /uri="\{3A4CF648-6AED-40f4-86FF-DC5316D8AED3\}"[^>]*><x14:slicerList[^>]*><x14:slicer [^>]*r:id="rId\d+"/);
	assert.match(await part(b, "xl/slicerCaches/slicerCache1.xml"), /sourceName="Fruit">.*<x15:tableSlicerCache tableId="7" column="1"\/>/);
	assert.match(await part(b, "[Content_Types].xml"), /slicerCache2\.xml" ContentType="application\/vnd\.ms-excel\.slicerCache\+xml"/);
	const book = await readWorkbook(b, parseXml);
	const pics = await readPictures(b, parseXml, book);
	assert.deepEqual(pics.map((p) => [p.name, p.slicer?.col, p.slicer?.buttons.length]), [["Fruit", 1, 3], ["Qty", 2, 4]]);
	assert.ok(pics[1]!.from.col > pics[0]!.from.col);
	// Filtered as a click does it: the other column's slicer greys what's gone, this one's doesn't.
	const s = book.sheets[0]!, f = s.autoFilters!.find((x) => x.table === "T")!;
	const after = await saveFilter(b, s, f, { columns: new Map([[1, { values: ["Pear"], blank: false }]]) }, parseXml, serialize);
	const wb2 = await readWorkbook(after, parseXml), zip = await JSZip.loadAsync(after);
	assert.deepEqual((await readSlicer(zip, "Fruit", parseXml, wb2))!.items.map((i) => [i.text, i.picked, i.noData]), [["Apple", false, false], ["Pear", true, false], ["Plum", false, false]]);
	assert.deepEqual((await readSlicer(zip, "Qty", parseXml, wb2))!.items.map((i) => [i.text, i.noData]), [["2", false], ["1", true], ["3", true], ["4", true]]);
});

test("a second slicer on a column shares its cache and gets a name of its own; both delete cleanly", async () => {
	const b = await insertTableSlicers(await plain(), "T", [0], parseXml, serialize);
	const two = await insertTableSlicers(b, "T", [0], parseXml, serialize);
	assert.equal((await names(two)).filter((n) => /slicerCaches\/slicerCache/.test(n)).length, 1);
	assert.match(await part(two, "xl/slicers/slicer1.xml"), /name="Fruit" .*name="Fruit 1" cache="Slicer_Fruit" caption="Fruit"/);
	const del = (x: Uint8Array) => deleteDrawing(x, { sheet: "S", drawing: "xl/drawings/drawing1.xml", index: 0 }, parseXml, serialize);
	const none = await del(await del(two));
	assert.ok(!(await names(none)).some((n) => /slicer|drawing/.test(n)));
	assert.doesNotMatch(await part(none, "xl/workbook.xml") + await part(none, "xl/worksheets/sheet1.xml"), /licer|extLst|definedNames/);
});

test("a slicer finds its column by the column's id, not its place", async () => {
	const zip = await JSZip.loadAsync(await plain());
	zip.file("xl/tables/table1.xml", (await zip.file("xl/tables/table1.xml")!.async("string")).replace('id="1" name="Fruit"', 'id="9" name="Fruit"'));
	const b = await insertTableSlicers(await zip.generateAsync({ type: "uint8array" }), "T", [0], parseXml, serialize);
	assert.match(await part(b, "xl/slicerCaches/slicerCache1.xml"), /column="9"/);
	assert.equal((await readPictures(b, parseXml, await readWorkbook(b, parseXml)))[0]!.slicer!.col, 1);
});

test("a table without filter buttons is refused", async () => {
	const off = await changeTable(await plain(), "T", { option: "filter", on: false }, parseXml, serialize);
	await assert.rejects(insertTableSlicers(off, "T", [0], parseXml, serialize), /no filter buttons/);
	await assert.rejects(insertTableSlicers(off, "Nope", [0], parseXml, serialize), /no table named/);
});

test("a new pivot slicer on a field off the pivot table filters it", async () => {
	const src = await plain();
	const made = await createPivot(src, { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 2 }, rows: [1], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize);
	const got = await pivotSlicerFields(made.bytes, made.sheet, 4, 1, parseXml);
	assert.deepEqual(typeof got === "string" ? got : got.fields, [{ field: 0, name: "Fruit" }, { field: 1, name: "Qty" }]);
	const b = await insertPivotSlicers(made.bytes, made.sheet, 4, 1, [0], parseXml, serialize);
	const cache = await part(b, "xl/slicerCaches/slicerCache1.xml"), def = await part(b, "xl/pivotCache/pivotCacheDefinition1.xml");
	const id = /<x14:pivotCacheDefinition[^>]* pivotCacheId="(\d+)"/.exec(def)![1]!;
	assert.match(cache, new RegExp(`<pivotTable tabId="\\d+" name="PivotTable1"/></pivotTables><data><tabular pivotCacheId="${id}"><items count="3"><i x="0" s="1"/>`));
	assert.match(await part(b, "xl/workbook.xml"), /uri="\{BBE1A952-AA13-448e-AADC-164F8A28A991\}"[^>]*><x14:slicerCaches/);
	const picked = await pickPivotSlicer(b, "Slicer_Fruit", [0], parseXml, serialize);
	const cells = (await readWorkbook(picked.bytes, parseXml)).sheets.find((s) => s.name === made.sheet)!.cells;
	const total = [...cells].find(([, c]) => c.text === "Grand Total")![0].replace("A", "B");
	assert.equal(cells.get(total)!.value, 4, "Apple's 1 and 3");
	// One on its row field lays its rows out for the items picked; not when Ingot can't lay them out.
	const onRow = await insertPivotSlicers(made.bytes, made.sheet, 4, 1, [1], parseXml, serialize);
	const one = (await readWorkbook((await pickPivotSlicer(onRow, "Slicer_Qty", [0], parseXml, serialize)).bytes, parseXml)).pivots![0]!;
	assert.equal(one.ref, "A3:B5");
	const zip = await JSZip.loadAsync(made.bytes), p = "xl/pivotTables/pivotTable1.xml";
	zip.file(p, (await zip.file(p)!.async("string")).replace("<pivotTableDefinition ", '<pivotTableDefinition gridDropZones="1" '));
	await assert.rejects(insertPivotSlicers(await zip.generateAsync({ type: "uint8array" }), made.sheet, 4, 1, [1], parseXml, serialize), /row or column field/);
	assert.match(String(await pivotSlicerFields(src, "S", 1, 1, parseXml)), /Select a cell of a pivot table/);
});

test("a field of numbers Excel listed no values for gets them, and its records name them", async () => {
	const src = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx"));
	const got = await pivotSlicerFields(src, "Pie Charts", 5, 1, parseXml);
	assert.ok(typeof got !== "string" && got.fields.some((f) => f.name === "Position") && got.fields.some((f) => f.name === "Event"), JSON.stringify(got));
	const b = await insertPivotSlicers(src, "Pie Charts", 5, 1, [4], parseXml, serialize);
	const def = await part(b, "xl/pivotCache/pivotCacheDefinition1.xml"), recs = await part(b, "xl/pivotCache/pivotCacheRecords1.xml"), was = await part(src, "xl/pivotCache/pivotCacheRecords1.xml");
	const items = [...parseXml(def).getElementsByTagNameNS("*", "cacheField")[4]!.getElementsByTagNameNS("*", "sharedItems")[0]!.childNodes] as Element[];
	assert.ok(items.length > 2 && items.length <= 7);
	const last = (xml: string, k: number) => { const r = parseXml(xml).getElementsByTagNameNS("*", "r")[k]!.childNodes; return r[r.length - 1] as Element; };
	for (const k of [0, 5, 20]) assert.equal(items[Number(last(recs, k).getAttribute("v"))]!.getAttribute("v"), last(was, k).getAttribute("v"));
	// The sheet's slicers share one part, and its new one has a cache and name of its own.
	assert.match(await part(b, "xl/slicers/slicer1.xml"), /name="Team 1".*name="Position"/s);
	assert.equal((await names(b)).filter((n) => /slicers\/slicer/.test(n)).length, 1);
	const s = await readSlicer(await JSZip.loadAsync(b), "Position", parseXml);
	assert.ok(s!.items.every((i) => i.picked && i.text !== ""));
	assert.equal(s!.items.at(-1)!.text, "(blank)");
});

test("a second slicer of a pivot table's field shares the first one's cache, and picks", async () => {
	const made = await createPivot(await plain(), { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 2 }, rows: [1], cols: [], values: [{ field: 1, fn: "sum" }] }, parseXml, serialize);
	let b = await insertPivotSlicers(made.bytes, made.sheet, 4, 1, [0], parseXml, serialize);
	b = await insertPivotSlicers(b, made.sheet, 4, 1, [0], parseXml, serialize);
	assert.equal((await names(b)).filter((n) => /slicerCaches\/slicerCache/.test(n)).length, 1);
	const shown = async (x: Uint8Array) => (await readPictures(x, parseXml, await readWorkbook(x, parseXml))).flatMap((p) => (p.slicer ? [p.slicer.buttons.map((q) => !!q.picked)] : []));
	const picked = await shown((await pickPivotSlicer(b, "Slicer_Fruit", [0], parseXml, serialize)).bytes);
	assert.equal(picked.length, 2);
	assert.deepEqual(picked[0], picked[1]);
	assert.equal(picked[0]!.filter(Boolean).length, 1);
	// One deleted, the other keeps the cache.
	const drawing = (await names(b)).find((n) => /drawings\/drawing/.test(n))!;
	const left = await deleteDrawing(b, { sheet: made.sheet, drawing, index: 0 }, parseXml, serialize);
	assert.equal((await shown(left)).length, 1);
	assert.ok((await names(left)).includes("xl/slicerCaches/slicerCache1.xml"));
});

test("a slicer's cache doesn't take a table's name, and follows a heading with a line break", async () => {
	const zip = await JSZip.loadAsync(await plain()), t = "xl/tables/table1.xml";
	const table = await zip.file(t)!.async("string"), first = /<tableColumn [^>]*?name="([^"]*)"/.exec(table)![1]!;
	const slicer = `Slicer_${first.replace(/\W/g, "_")}`;
	zip.file(t, table.replace(/displayName="[^"]*"/, `displayName="${slicer}"`));
	const b = await insertTableSlicers(await zip.generateAsync({ type: "uint8array" }), slicer, [0], parseXml, serialize);
	const cache = async (x: Uint8Array) => { const r = parseXml(await part(x, "xl/slicerCaches/slicerCache1.xml")).documentElement; return [r.getAttribute("name"), r.getAttribute("sourceName")]; };
	assert.equal((await cache(b))[0], `${slicer}1`);
	const def = (await readWorkbook(b, parseXml)).tables!.find((x) => x.name === slicer)!, ref = def.ref.split(":")[0]!;
	for (const [name, written] of [["new\nbreak", "new_x000a_break"], ["plain", "plain"]] as const) {
		const now = await applyEdits(name === "plain" ? await applyEdits(b, [{ sheet: def.sheet, ref, value: "new\nbreak" }], parseXml, serialize) : b, [{ sheet: def.sheet, ref, value: name }], parseXml, serialize);
		assert.equal((await cache(now))[1], written);
		assert.ok((await part(now, t)).includes(`name="${written}"`));
	}
});

test("a table slicer shows what date groups and conditions keep as picked, one button for a value in two cases", async () => {
	const zip = await JSZip.loadAsync(await plain());
	const sheet = "xl/worksheets/sheet1.xml", table = "xl/tables/table1.xml";
	const days = [45306, 45342, 45660, 45319];
	let xml = await zip.file(sheet)!.async("string");
	days.forEach((d, i) => { xml = xml.replace(new RegExp(`(<c r="B${i + 2}"><v>)[^<]*`), `$1${d}`); });
	zip.file(sheet, xml.replace(/(<c r="A4"[^>]*><is><t>)Apple/, "$1APPLE"));
	const dated = await applyFormat(await zip.generateAsync({ type: "uint8array" }), "S", { r1: 2, c1: 2, r2: 5, c2: 2 }, { numFmt: "yyyy-mm-dd" }, parseXml, serialize);
	const b = await insertTableSlicers(dated, "T", [0, 1], parseXml, serialize);
	const filtered = async (columns: string) => {
		const z = await JSZip.loadAsync(b), t = await z.file(table)!.async("string");
		z.file(table, t.replace(/<autoFilter ref="A1:B5"\s*(?:\/>|><\/autoFilter>)/, `<autoFilter ref="A1:B5">${columns}</autoFilter>`));
		const wb = await readWorkbook(await z.generateAsync({ type: "uint8array" }), parseXml);
		assert.equal(wb.sheets[0]!.autoFilters![0]!.columns.size, 1);
		return async (name: string) => (await readSlicer(z, name, parseXml, wb))!.items.filter((i) => i.picked).map((i) => i.text);
	};
	const dates = await filtered('<filterColumn colId="1"><filters><dateGroupItem year="2024" month="1" dateTimeGrouping="month"/></filters></filterColumn>');
	assert.deepEqual(await dates("Qty"), ["2024-01-15", "2024-01-28"]);
	const over = await filtered('<filterColumn colId="1"><customFilters><customFilter operator="greaterThan" val="45320"/></customFilters></filterColumn>');
	assert.deepEqual(await over("Qty"), ["2024-02-20", "2025-01-03"]);
	assert.deepEqual(await over("Fruit"), ["Apple", "Pear", "Plum"]);
});

test("a slicer too small for all its values still knows the others, so a click keeps them", async () => {
	const zip = await JSZip.loadAsync(await tableSlicerBook());
	const d = "xl/drawings/drawing1.xml";
	zip.file(d, (await zip.file(d)!.async("string")).replace(/(<xdr:to><xdr:col>\d+<\/xdr:col><xdr:colOff>\d+<\/xdr:colOff><xdr:row>)\d+/, "$12"));
	const b = await zip.generateAsync({ type: "uint8array" }), s = (await readPictures(b, parseXml, await readWorkbook(b, parseXml)))[0]!.slicer!;
	assert.ok(s.buttons.length < 3, `${s.buttons.length} buttons`);
	assert.deepEqual(s.items!.map((i) => [i.text, i.picked]), [["Apple", true], ["Pear", false], ["Plum", false]]);
});
