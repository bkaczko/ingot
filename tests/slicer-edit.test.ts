import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readPictures } from "../src/pictures";
import { editSlicer, slicerLook } from "../src/slicer-edit";
import type { SlicerLook } from "../src/slicer-edit";
import { SLICER_STYLES, slicerSvg } from "../src/slicers";
import { readWorkbook } from "../src/xlsx";
import { strictly, tableSlicerBook } from "./slicer-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const part = async (b: Uint8Array, name = "xl/slicers/slicer1.xml") => (await JSZip.loadAsync(b)).file(name)?.async("string") ?? "";
const edit = (b: Uint8Array, change: Partial<SlicerLook>, name = "Fruit") => editSlicer(b, name, change, parseXml, serialize);
const look = (b: Uint8Array, name = "Fruit") => slicerLook(b, name, parseXml);
const shown = async (b: Uint8Array) => (await readPictures(b, parseXml, await readWorkbook(b, parseXml))).filter((p) => p.slicer);
const svg = (p: { data: Uint8Array }) => new TextDecoder().decode(p.data);

test("a table slicer's caption, columns, style and button height change, and it's drawn by them", async () => {
	const b = await tableSlicerBook();
	assert.deepEqual(await look(b), { caption: "Fruit", columns: 2, height: 19, style: "SlicerStyleLight1" });
	const e = await edit(b, { caption: ' Which "fruit" & <veg> ', columns: 1, height: 30, style: "SlicerStyleDark3" });
	assert.match(await part(e), /<slicer name="Fruit" cache="Slicer_Fruit" caption="Which &quot;fruit&quot; &amp; &lt;veg(&gt;|>)" columnCount="1" rowHeight="381000" style="SlicerStyleDark3"\/>/);
	assert.deepEqual(await look(e), { caption: 'Which "fruit" & <veg>', columns: 1, height: 30, style: "SlicerStyleDark3" });
	const [p] = await shown(e);
	assert.equal(p!.slicer!.name, "Fruit");
	// One to a row and taller, two fit.
	assert.deepEqual(p!.slicer!.buttons.map((x) => [x.text, x.x, x.h]), [["Apple", 8, 40], ["Pear", 8, 40]]);
	// The theme's third accent, whole, behind white text.
	assert.match(svg(p!), /fill="#a5a5a5" stroke="none"\/><text[^>]*fill="#ffffff">Apple/i);
	assert.match(svg(p!), /Which &quot;fruit&quot; &amp; &lt;veg&gt;/);
	// Everything else in the file is as it was.
	const [x, y] = [await JSZip.loadAsync(b), await JSZip.loadAsync(e)];
	for (const n of Object.keys(x.files)) if (!/slicers\/slicer1/.test(n) && !x.files[n]!.dir) assert.equal(await y.file(n)!.async("string"), await x.file(n)!.async("string"), n);
});

test("only what's changed is written; Excel's own attributes and its other slicer stay", async () => {
	const b = new Uint8Array(readFileSync("tests/fixtures/pivot-slicer.xlsx")), was = await part(b);
	assert.deepEqual(await look(b, "Team 1"), { caption: "Team", columns: 1, height: 18.17, style: "SlicerStyleLight1" });
	const e = await edit(b, { columns: 2 }, "Team 1");
	assert.equal((await part(e)).replace(' columnCount="2"', "").replace(/^<\?xml.*?\?>\s*/, ""), was.replace(/^<\?xml.*?\?>\s*/, ""));
	assert.deepEqual((await shown(e)).map((p) => new Set(p.slicer!.buttons.map((x) => x.x)).size), [1, 2]);
});

test("a style of the workbook's own, or its usual one, is kept", async () => {
	const zip = await JSZip.loadAsync(await tableSlicerBook());
	zip.file("xl/slicers/slicer1.xml", (await zip.file("xl/slicers/slicer1.xml")!.async("string")).replace("<slicer name", '<slicer style="My &amp; style" name'));
	const own = await zip.generateAsync({ type: "uint8array" });
	assert.equal((await look(own)).style, "My & style");
	assert.match(await part(await edit(own, { columns: 3 })), /style="My &amp; style"/);
	assert.ok((await shown(own)).length);
	const usual = await JSZip.loadAsync(await tableSlicerBook());
	usual.file("xl/styles.xml", `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><extLst><ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:slicerStyles defaultSlicerStyle="SlicerStyleOther2"/></ext></extLst></styleSheet>`);
	const b = await usual.generateAsync({ type: "uint8array" });
	assert.equal((await look(b)).style, "SlicerStyleOther2");
	assert.doesNotMatch(await part(await edit(b, { columns: 3 })), /style=/);
	assert.deepEqual(SLICER_STYLES.map((s) => s.name).sort(), ["Dark1", "Dark2", "Dark3", "Dark4", "Dark5", "Dark6", "Light1", "Light2", "Light3", "Light4", "Light5", "Light6", "Other1", "Other2"].map((s) => `SlicerStyle${s}`));
});

test("what Excel wouldn't take is refused; many columns don't break the drawing; Strict stays Strict", async () => {
	const b = await tableSlicerBook();
	for (const c of [{ columns: 0 }, { columns: 1.5 }, { columns: NaN }, { columns: 101 }]) await assert.rejects(edit(b, c), /Columns go from 1 to 100/);
	for (const c of [{ height: 5 }, { height: NaN }, { height: 500 }]) await assert.rejects(edit(b, c), /height goes from 11 to 409/);
	await assert.rejects(edit(b, { caption: "  " }), /caption/);
	await assert.rejects(edit(b, { columns: 2 }, "Gone"), /couldn't find/);
	const many = (await shown(await edit(b, { columns: 100 })))[0]!;
	assert.ok(many.slicer!.buttons.length && many.slicer!.buttons.every((x) => x.w > 0) && !/width="-/.test(svg(many)));
	const s = await edit(await strictly(b), { caption: "Strict" });
	assert.match(await part(s), /caption="Strict"/);
	assert.match(await part(s, "xl/workbook.xml"), /purl\.oclc\.org/);
});

test("each slicer style is drawn as Excel shows it", () => {
	const s = { caption: "Fruit", showCaption: true, columns: 1, rowHeight: 26, items: [{ text: "Apple", picked: true, noData: false }, { text: "Pear", picked: false, noData: false }] };
	const draw = (style: string) => slicerSvg({ ...s, style } as never, 192, 140, { accent2: "ED7D31" });
	assert.match(draw("SlicerStyleLight2"), /stroke="#ED7D31"\/>.*fill="#f8cbad" stroke="#999999".*fill="#ffffff" stroke="#cccccc"/);
	assert.match(draw("SlicerStyleDark2"), /fill="#ED7D31" stroke="none".*fill="#ffffff">Apple.*fill="#c0c0c0" stroke="none".*fill="#000000">Pear/);
	assert.match(draw("SlicerStyleOther1"), /stroke="#808080"\/>.*fill="#c0c0c0" stroke="#999999"/);
	assert.match(draw("SlicerStyleOther2"), /stop-color="#a2b9e0".*stroke="#4f81bd"\/>.*fill="url\(#p\)"/);
	assert.match(draw("Mine"), /stroke="#4472C4"/, "a custom style as Light 1");
});
