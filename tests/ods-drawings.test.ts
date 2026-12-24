import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { chartFactsIn, editChart } from "../src/chart-edit";
import { insertChart } from "../src/chart-insert";
import { readCharts } from "../src/chart-read";
import { deleteDrawing, insertPicture, orderDrawing, placeDrawing } from "../src/drawings";
import type { Placement } from "../src/drawings";
import { fodsToOds, odsToFods, odsToXlsx } from "../src/ods";
import { copyDrawings } from "../src/ods-drawings";
import type { CopyDrawing } from "../src/ods-drawings";
import { OdsSaveError, saveOds } from "../src/ods-write";
import { shiftStructure } from "../src/structure";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const copy = (bytes: Uint8Array) => odsToXlsx(bytes, parseXml);
const save = (from: Uint8Array, edited: Uint8Array) => saveOds(from, edited, parseXml, serialize);
const part = async (bytes: Uint8Array, name = "content.xml") => (await JSZip.loadAsync(bytes)).file(name)!.async("string");
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:xlink="http://www.w3.org/1999/xlink"';
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));
/** A .png that says it's `w` by `h`. */
const png = (w: number, h: number) => { const b = PNG.slice(), v = new DataView(b.buffer); v.setUint32(16, w); v.setUint32(20, h); return b; };
/** A photo's start: a .jpg that says it's `w` by `h`, taken turned (`way`, from its EXIF). */
function photo(w: number, h: number, way: number): Uint8Array {
	const exif = [0x45, 0x78, 0x69, 0x66, 0, 0, 0x4d, 0x4d, 0, 0x2a, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, way, 0, 0, 0, 0, 0, 0];
	return Uint8Array.from([0xff, 0xd8, 0xff, 0xe1, 0, exif.length + 2, ...exif, 0xff, 0xc0, 0, 17, 8, h >> 8, h & 255, w >> 8, w & 255, 3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1, 0xff, 0xd9]);
}

const row = (n: number, extra = "") => `<table:table-row><table:table-cell office:value-type="float" office:value="${n}"><text:p>${n}</text:p>${extra}</table:table-cell><table:table-cell office:value-type="float" office:value="${n * 2}"><text:p>${n * 2}</text:p></table:table-cell></table:table-row>`;
const image = (name: string, z: number, more: string, href = "Pictures/a.png") => `<draw:frame draw:name="${name}" draw:z-index="${z}" svg:width="1in" svg:height="0.5in" ${more}><draw:image xlink:href="${href}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/></draw:frame>`;

async function ods(body?: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	const sheet = body ?? `<table:table table:name="Data"><table:table-column table:number-columns-repeated="2"/>${[1, 2, 3, 4].map((n) => row(n)).join("")}</table:table><table:table table:name="Other"><table:table-column/>${row(9)}</table:table>`;
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles/><office:body><office:spreadsheet>${sheet}</office:spreadsheet></office:body></office:document-content>`);
	if (body) zip.file("Pictures/a.png", PNG);
	zip.file("META-INF/manifest.xml", `<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">${body ? '<manifest:file-entry manifest:full-path="Pictures/a.png" manifest:media-type="image/png"/>' : ""}</manifest:manifest>`);
	return zip.generateAsync({ type: "uint8array" });
}

const drawn = async (xlsx: Uint8Array, sheet = 0) => (await copyDrawings(await JSZip.loadAsync(xlsx), parseXml))[sheet]!;
const near = (a: CopyDrawing, b: CopyDrawing) => {
	// Mirrored top to bottom is the same as left to right and turned half round.
	const turn = ({ rot, flipH, flipV }: CopyDrawing["turn"]) => (flipV ? [(rot + 180) % 360, !flipH] : [rot, flipH]);
	assert.deepEqual([a.kind, a.col, a.row, turn(a.turn)], [b.kind, b.col, b.row, turn(b.turn)]);
	for (const k of ["x", "y", "width", "height"] as const) assert.ok(Math.abs(a[k] - b[k]) <= 1, `${k}: ${a[k]} for ${b[k]}`);
};
/** Saves the copy, checks its drawings read back in their places, that saving again changes nothing, and that a later edit keeps them. */
async function there(from: Uint8Array, edited: Uint8Array): Promise<Uint8Array> {
	const saved = await save(from, edited), back = await copy(saved);
	const want = await drawn(edited), got = await drawn(back);
	assert.equal(got.length, want.length);
	got.forEach((d, i) => near(d, want[i]!));
	assert.equal(await save(saved, back), saved);
	const last = await drawn(await copy(await save(saved, await applyEdits(back, [{ sheet: "Data", ref: "B2", value: 77 }], parseXml, serialize))));
	assert.deepEqual(last, got);
	return saved;
}
const files = async (bytes: Uint8Array) => Object.keys((await JSZip.loadAsync(bytes)).files).filter((f) => /^(Pictures|Object)/.test(f) && !f.endsWith("/"));
const picture = (x: Uint8Array, at: { row: number; col: number }, data: Uint8Array, name: string) => insertPicture(x, "Data", at, data, name, parseXml, serialize);
const target = (index: number, sheet = 1) => ({ sheet: "Data", drawing: `xl/drawings/drawing${sheet}.xml`, index });
const move = (x: Uint8Array, index: number, p: Partial<Placement>) => placeDrawing(x, target(index), { dx: 0, dy: 0, dw: 0, dh: 0, ...p }, parseXml, serialize);

test("a picture inserted, as LibreOffice writes one", async () => {
	const file = await ods();
	const saved = await there(file, await picture(await copy(file), { row: 3, col: 2 }, png(192, 96), "photo & sky.png"));
	const xml = await part(saved);
	assert.match(xml, /<draw:frame draw:name="Picture 1" draw:style-name="ingot-gr1" svg:width="2in" svg:height="1in" svg:x="0in" svg:y="0in" draw:z-index="0"><draw:image xlink:href="Pictures\/ingot1\.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad" draw:mime-type="image\/png"\/><svg:desc>photo &amp; sky\.png<\/svg:desc><\/draw:frame>/);
	assert.match(xml, /<style:style style:name="ingot-gr1" style:family="graphic"><style:graphic-properties draw:stroke="none" draw:fill="none" style:mirror="none"\/>/);
	assert.match(await part(saved, "META-INF/manifest.xml"), /full-path="Pictures\/ingot1\.png" manifest:media-type="image\/png"/);
	assert.deepEqual(await (await JSZip.loadAsync(saved)).file("Pictures/ingot1.png")!.async("uint8array"), png(192, 96));
	// Another, on cells past the ones the sheet has, in front of the first.
	const two = await there(saved, await picture(await copy(saved), { row: 20, col: 6 }, png(50, 50), "b.png"));
	assert.deepEqual(await files(two), ["Pictures/ingot1.png", "Pictures/ingot2.png"]);
	assert.match(await part(two), /draw:z-index="1"/);
});

test("photos taken turned or mirrored keep their turn", async () => {
	const file = await ods();
	for (const way of [2, 3, 4, 5, 6, 7, 8]) {
		const saved = await there(file, await picture(await copy(file), { row: 2, col: 2 }, photo(300, 200, way), "p.jpg"));
		const xml = await part(saved);
		if (way === 6) assert.match(xml, /svg:width="3.125in" svg:height="2.083333in" draw:transform="rotate \(-1\.5707963267949\) translate \(2\.083333in 0in\)"/);
		if (way === 2) assert.match(xml, /style:mirror="horizontal"/);
		// Moved and made bigger, it's still turned.
		await there(saved, await move(await copy(saved), 0, { dx: 90, dy: 40, dw: 30, dh: 45 }));
	}
});

test("a picture moved, resized, sent back and deleted, in a cell and on the sheet", async () => {
	const cellPic = image("In cell", 0, 'svg:x="0.1in" svg:y="0.1in" table:end-cell-address="Data.B4" table:end-x="0.2in" table:end-y="0.1in"');
	const file = await ods(`<table:table table:name="Data"><table:shapes>${image("On sheet", 1, 'svg:x="1in" svg:y="0.3in"')}</table:shapes><table:table-column table:number-columns-repeated="2"/>${row(1)}${row(2, cellPic)}${row(3)}${row(4)}</table:table>`);
	const x = await copy(file);
	assert.equal((await drawn(x)).length, 2);
	const moved = await there(file, await move(x, 0, { dx: 200, dy: 60 }));
	assert.match(await part(moved), /end-cell-address="Data\.[A-Z]+\d+"/);
	assert.ok((await part(moved)).includes(image("On sheet", 1, 'svg:x="1in" svg:y="0.3in"')));
	const placed = await there(moved, await move(await copy(moved), 1, { dx: 100, dy: 100, dw: 24, dh: 12 }));
	assert.match(await part(placed), /<table:shapes><draw:frame draw:name="On sheet" draw:z-index="1" svg:width="1.25in" svg:height="0.625in"/);
	const back = await there(placed, await orderDrawing(await copy(placed), target(1), "back", parseXml, serialize));
	assert.deepEqual((await drawn(await copy(back))).map((d) => d.name), ["On sheet", "In cell"]);
	// Both show the same file, which stays until neither does.
	const one = await there(back, await deleteDrawing(await copy(back), target(0), parseXml, serialize));
	assert.deepEqual(await files(one), ["Pictures/a.png"]);
	assert.doesNotMatch(await part(one), /table:shapes/);
	const none = await there(one, await deleteDrawing(await copy(one), target(0), parseXml, serialize));
	assert.deepEqual(await files(none), []);
	assert.doesNotMatch(await part(none, "META-INF/manifest.xml"), /Pictures/);
});

const chart = async (x: Uint8Array) => (await insertChart(x, "Data", "Data!A1:B4", "column", "T", await readWorkbook(x, parseXml), parseXml, serialize)).bytes;

test("a chart moved, resized and deleted, next to a picture", async () => {
	const file = await ods();
	const one = await save(file, await chart(await copy(file)));
	const both = await there(one, await picture(await copy(one), { row: 1, col: 1 }, png(40, 40), "a.png"));
	const moved = await there(both, await move(await copy(both), 0, { dx: 50, dy: -10, dw: 100, dh: 30 }));
	assert.equal((await files(moved)).length, 2);
	const gone = await there(moved, await deleteDrawing(await copy(moved), { sheet: "Data", chart: (await drawn(await copy(moved)))[0]!.part }, parseXml, serialize));
	assert.deepEqual(await files(gone), ["Pictures/ingot1.png"]);
	assert.doesNotMatch(await part(gone, "META-INF/manifest.xml"), /Object/);
});

test("a flat .fods file keeps its new pictures and charts inside it", async () => {
	const file = new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8"?><office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:automatic-styles/><office:body><office:spreadsheet><table:table table:name="Data"><table:table-column table:number-columns-repeated="2"/>${[1, 2, 3, 4].map((n) => row(n)).join("")}</table:table></office:spreadsheet></office:body></office:document>`);
	const zipped = await fodsToOds(file);
	const flat = async (saved: Uint8Array) => fodsToOds(await odsToFods(saved, parseXml, serialize));
	const one = await flat(await save(zipped, await picture(await copy(zipped), { row: 2, col: 1 }, png(60, 30), "a.png")));
	const two = await flat(await save(one, await chart(await copy(one))));
	const seen = await drawn(await copy(two));
	assert.deepEqual(seen.map((d) => d.kind), ["picture", "chart"]);
	const moved = await flat(await save(two, await move(await copy(two), 1, { dx: 30, dy: 30 })));
	assert.deepEqual((await drawn(await copy(moved))).map((d) => d.kind), ["picture", "chart"]);
});

test("LibreOffice's own pictures and charts: one moved leaves the others as they were", async () => {
	const file = new Uint8Array(readFileSync("tests/fixtures/libreoffice-pictures-charts.ods"));
	const x = await copy(file), names = (await readWorkbook(x, parseXml)).sheets.map((s) => s.name);
	assert.equal(await save(file, x), file);
	const all = await copyDrawings(await JSZip.loadAsync(x), parseXml), sheet = all.findIndex((l) => l.length);
	assert.ok(sheet >= 0);
	const d = { sheet: names[sheet]!, drawing: "xl/drawings/drawing1.xml", index: 0 };
	const edited = await placeDrawing(x, d, { dx: 33, dy: 21, dw: 10, dh: 10 }, parseXml, serialize);
	const got = (await copyDrawings(await JSZip.loadAsync(await copy(await save(file, edited))), parseXml))[sheet]!, want = (await copyDrawings(await JSZip.loadAsync(edited), parseXml))[sheet]!;
	assert.equal(got.length, want.length);
	got.forEach((g, i) => near(g, want[i]!));
});

test("a picture LibreOffice can't be given is refused", async () => {
	const file = await ods(), zip = await JSZip.loadAsync(await picture(await copy(file), { row: 1, col: 1 }, png(9, 9), "a.png"));
	// A picture of a kind the file can't be sure of, as a paste from another file could bring.
	const p = "xl/drawings/_rels/drawing1.xml.rels";
	zip.file(p, (await zip.file(p)!.async("string")).replace("image1.png", "image1.emf"));
	await assert.rejects(zip.generateAsync({ type: "uint8array" }).then((e) => save(file, e)), (e: Error) => e instanceof OdsSaveError && /\.png, \.jpg and \.gif/.test(e.message));
});

test("a chart whose cells are all deleted stays, empty, and can be given others or deleted", async () => {
	const was = new Uint8Array(readFileSync("tests/fixtures/budget.ods")), sh = { sheet: "Budget", axis: "col", at: 2, count: -1 } as const;
	const file = await saveOds(was, await shiftStructure(await copy(was), sh, parseXml, serialize), parseXml, serialize, sh);
	const xlsx = await copy(file), wb = await readWorkbook(xlsx, parseXml), PART = "xl/charts/chart1.xml";
	const facts = await chartFactsIn(xlsx, PART, parseXml);
	assert.deepEqual([facts?.kind, facts?.data], ["column", ""]);
	assert.equal((await readCharts(xlsx)).length, 1);
	const now = await save(file, await editChart(xlsx, PART, { data: "'Net Worth'!A1:B2" }, wb, parseXml, serialize));
	assert.equal((await chartFactsIn(await copy(now), PART, parseXml))?.data, "'Net Worth'!A1:B2");
	const drawing = Object.keys((await JSZip.loadAsync(xlsx)).files).find((n) => /drawings\/drawing\d+\.xml$/.test(n))!;
	const gone = await save(file, await deleteDrawing(xlsx, { sheet: "Budget", drawing, index: 0 }, parseXml, serialize));
	assert.equal((await readCharts(await copy(gone))).length, 0);
});
