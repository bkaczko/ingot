import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { DrawingError, cornerToPx, deleteDrawing, imageInfo, insertPicture, orderDrawing, placeDrawing, pxToCorner } from "../src/drawings";
import { readPictures, sheetGrid } from "../src/pictures";
import { readCharts } from "../src/chart-read";
import { readWorkbook } from "../src/xlsx";
import { tableSlicerBook } from "./slicer-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (doc: Document) => new XMLSerializer().serializeToString(doc as never);
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
const text = async (bytes: Uint8Array, part: string) => (await JSZip.loadAsync(bytes)).file(part)?.async("string") ?? null;
const corner = (xml: string, tag: string) => {
	const m = new RegExp(`<xdr:${tag}><xdr:col>(\\d+)</xdr:col><xdr:colOff>(\\d+)</xdr:colOff><xdr:row>(\\d+)</xdr:row><xdr:rowOff>(\\d+)</xdr:rowOff></xdr:${tag}>`).exec(xml);
	return m ? m.slice(1).map(Number) : null;
};
const png = async () => (await JSZip.loadAsync(fixture("picture.xlsx"))).file("xl/media/image1.png")!.async("uint8array");

/** One sheet with a few cells and no drawing. */
async function plain(): Promise<Uint8Array> {
	const zip = new JSZip();
	const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	zip.file("_rels/.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	zip.file("xl/worksheets/sheet1.xml", `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="2" width="20" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="3" ht="30" customHeight="1"><c r="A3"><v>2</v></c></row></sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/><tableParts count="0"/></worksheet>`);
	return zip.generateAsync({ type: "uint8array" });
}

test("anchor corners and pixels convert both ways, by the sheet's widths and heights, past hidden columns", () => {
	const grid = sheetGrid(`<worksheet><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="20" customWidth="1"/><col min="3" max="3" width="9" hidden="1"/></cols><sheetData><row r="2" ht="30"/></sheetData></worksheet>`);
	assert.equal(grid.col(1), 64);
	assert.equal(grid.col(2), 145);
	assert.equal(grid.col(3), 0);
	assert.equal(grid.row(2), 40);
	assert.deepEqual(cornerToPx(grid, { col: 2, colOff: 9525 * 5, row: 2, rowOff: 9525 * 3 }), { x: 64 + 145 + 5, y: 20 + 40 + 3 });
	// A point at the end of column B is the start of D: C is hidden.
	assert.deepEqual(pxToCorner(grid, 209, 60), { col: 3, colOff: 0, row: 2, rowOff: 0 });
	assert.deepEqual(pxToCorner(grid, 214, 63), { col: 3, colOff: 5 * 9525, row: 2, rowOff: 3 * 9525 });
	assert.deepEqual(pxToCorner(grid, -10, -10), { col: 0, colOff: 0, row: 0, rowOff: 0 });
});

test("a moved picture's anchor and its own box follow it; a resized one keeps where its top left is", async () => {
	const before = fixture("picture.xlsx");
	const [pic] = await readPictures(before, parseXml);
	assert.deepEqual([pic!.drawing, pic!.index], ["xl/drawings/drawing1.xml", 0]);
	const target = { sheet: "Sheet1", drawing: pic!.drawing!, index: pic!.index! };
	// From C2 (8, 5 px in), 200 by 80: one column right and one row down.
	const moved = await placeDrawing(before, target, { dx: 64, dy: 20, dw: 0, dh: 0 }, parseXml, serialize);
	let xml = (await text(moved, "xl/drawings/drawing1.xml"))!;
	assert.deepEqual(corner(xml, "from"), [3, 76200, 2, 47625]);
	assert.deepEqual(corner(xml, "to"), [6, 16 * 9525, 6, 5 * 9525]);
	assert.match(xml, /editAs="oneCell"/);
	assert.match(xml, /<a:off x="1905000" y="428625"\/><a:ext cx="1905000" cy="762000"\/>/);
	const [after] = await readPictures(moved, parseXml);
	assert.deepEqual(after!.from, { col: 4, row: 3, x: 8, y: 5 });
	const grown = await placeDrawing(before, target, { dx: 0, dy: 0, dw: 100, dh: 40 }, parseXml, serialize);
	xml = (await text(grown, "xl/drawings/drawing1.xml"))!;
	assert.deepEqual(corner(xml, "from"), [2, 76200, 1, 47625]);
	assert.match(xml, /<a:ext cx="2857500" cy="1143000"\/>/);
	const [big] = await readPictures(grown, parseXml);
	assert.deepEqual([big!.width, big!.height], [300, 120]);
});

test("a chart placed at one cell moves and resizes by its anchor's size", async () => {
	const before = fixture("openpyxl-budget.xlsx");
	const [chart] = await readCharts(before);
	const target = { sheet: "Budget", chart: chart!.part };
	const after = await placeDrawing(before, target, { dx: 64, dy: 0, dw: 10, dh: -20 }, parseXml, serialize);
	const xml = (await text(after, "xl/drawings/drawing1.xml"))!;
	assert.match(xml, /<oneCellAnchor><from><col>7<\/col><colOff>0<\/colOff><row>1<\/row><rowOff>0<\/rowOff><\/from><ext cx="5495250" cy="2509500"\/>/);
	const [moved] = await readCharts(after);
	assert.equal(moved!.anchor, "H2");
	assert.equal(Math.round(moved!.width), Math.round(5400000 / 9525 + 10));
});

test("bring to front and send to back reorder the drawing's anchors", async () => {
	const pic = await insertPicture(fixture("openpyxl-budget.xlsx"), "Budget", { row: 10, col: 1 }, await png(), "logo.png", parseXml, serialize);
	const [chart] = await readCharts(pic);
	const front = await orderDrawing(pic, { sheet: "Budget", chart: chart!.part }, "front", parseXml, serialize);
	assert.match((await text(front, "xl/drawings/drawing1.xml"))!, /<\/xdr:twoCellAnchor><oneCellAnchor>/);
	const back = await orderDrawing(front, { sheet: "Budget", drawing: "xl/drawings/drawing1.xml", index: 1 }, "back", parseXml, serialize);
	assert.match((await text(back, "xl/drawings/drawing1.xml"))!, /<\/oneCellAnchor><xdr:twoCellAnchor/);
});

test("deleting a chart takes its part, its own parts and their content types; the last object takes the drawing", async () => {
	let before = await insertPicture(fixture("openpyxl-budget.xlsx"), "Budget", { row: 10, col: 1 }, await png(), "logo.png", parseXml, serialize);
	// The chart's style and colours, as Excel 2013 and later add them.
	const zip = await JSZip.loadAsync(before);
	zip.file("xl/charts/_rels/chart1.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/chartStyle" Target="style1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors1.xml"/></Relationships>`);
	zip.file("xl/charts/style1.xml", `<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>`);
	zip.file("xl/charts/colors1.xml", `<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" meth="cycle" id="10"/>`);
	const ct = (await zip.file("[Content_Types].xml")!.async("string")).replace("</Types>", `<Override PartName="/xl/charts/style1.xml" ContentType="application/vnd.ms-office.chartstyle+xml"/><Override PartName="/xl/charts/colors1.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"/></Types>`);
	zip.file("[Content_Types].xml", ct);
	before = await zip.generateAsync({ type: "uint8array" });

	const noChart = await deleteDrawing(before, { sheet: "Budget", chart: "xl/charts/chart1.xml" }, parseXml, serialize);
	const z = await JSZip.loadAsync(noChart);
	const files = Object.keys(z.files).filter((f) => !z.files[f]!.dir);
	assert.deepEqual(files.filter((f) => f.startsWith("xl/charts")), []);
	const types = (await text(noChart, "[Content_Types].xml"))!;
	assert.doesNotMatch(types, /charts\//);
	assert.match(types, /drawing1\.xml/);
	const drawing = (await text(noChart, "xl/drawings/drawing1.xml"))!;
	assert.doesNotMatch(drawing, /oneCellAnchor/);
	assert.match(drawing, /<xdr:pic>/);
	assert.doesNotMatch((await text(noChart, "xl/drawings/_rels/drawing1.xml.rels"))!, /chart/);
	assert.equal((await readCharts(noChart)).length, 0);

	const none = await deleteDrawing(noChart, { sheet: "Budget", drawing: "xl/drawings/drawing1.xml", index: 0 }, parseXml, serialize);
	const left = await JSZip.loadAsync(none);
	assert.equal(left.file("xl/drawings/drawing1.xml"), null);
	assert.equal(left.file("xl/drawings/_rels/drawing1.xml.rels"), null);
	assert.equal(left.file("xl/media/image1.png"), null);
	// The notes' VML drawing stays.
	const sheet = (await text(none, "xl/worksheets/sheet1.xml"))!;
	assert.doesNotMatch(sheet, /<drawing /);
	assert.match(sheet, /<legacyDrawing /);
	const rels = (await text(none, "xl/worksheets/_rels/sheet1.xml.rels"))!;
	assert.doesNotMatch(rels, /\/drawing"/);
	assert.match(rels, /vmlDrawing/);
	assert.doesNotMatch((await text(none, "[Content_Types].xml"))!, /drawing1\.xml/);
});

test("deleting a picture keeps its image while another picture shows it", async () => {
	const before = fixture("picture.xlsx");
	// A second anchor showing the same image.
	const zip = await JSZip.loadAsync(before);
	const xml = (await zip.file("xl/drawings/drawing1.xml")!.async("string"));
	const anchor = /<xdr:twoCellAnchor[\s\S]*<\/xdr:twoCellAnchor>/.exec(xml)![0];
	zip.file("xl/drawings/drawing1.xml", xml.replace("</xdr:wsDr>", `${anchor.replace('id="2"', 'id="3"')}</xdr:wsDr>`));
	const two = await zip.generateAsync({ type: "uint8array" });
	const one = await deleteDrawing(two, { sheet: "Sheet1", drawing: "xl/drawings/drawing1.xml", index: 0 }, parseXml, serialize);
	const left = await JSZip.loadAsync(one);
	assert.ok(left.file("xl/media/image1.png"));
	assert.match(await left.file("xl/drawings/_rels/drawing1.xml.rels")!.async("string"), /image1\.png/);
	assert.equal((await readPictures(one, parseXml)).length, 1);
});

test("a picture inserted into a sheet with no drawing, as Excel writes one", async () => {
	const image = await png();
	const info = imageInfo(image)!;
	const after = await insertPicture(await plain(), "Data", { row: 3, col: 2 }, image, "logo & mark.png", parseXml, serialize);
	const sheet = (await text(after, "xl/worksheets/sheet1.xml"))!;
	assert.match(sheet, /<pageMargins[^>]*\/><drawing [^>]*r:id="rId1"\/><tableParts/);
	assert.match((await text(after, "xl/worksheets/_rels/sheet1.xml.rels"))!, /Type="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships\/drawing" Target="..\/drawings\/drawing1.xml"/);
	assert.match((await text(after, "xl/drawings/_rels/drawing1.xml.rels"))!, /Id="rId1" Type="http:\/\/schemas.openxmlformats.org\/officeDocument\/2006\/relationships\/image" Target="..\/media\/image1.png"/);
	const types = (await text(after, "[Content_Types].xml"))!;
	assert.match(types, /<Default Extension="png" ContentType="image\/png"\/>/);
	assert.match(types, /PartName="\/xl\/drawings\/drawing1.xml" ContentType="application\/vnd.openxmlformats-officedocument.drawing\+xml"/);
	const drawing = (await text(after, "xl/drawings/drawing1.xml"))!;
	assert.match(drawing, /<xdr:twoCellAnchor [^>]*editAs="oneCell"><xdr:from><xdr:col>1<\/xdr:col><xdr:colOff>0<\/xdr:colOff><xdr:row>2<\/xdr:row><xdr:rowOff>0<\/xdr:rowOff><\/xdr:from>/);
	assert.match(drawing, /<xdr:cNvPr id="2" name="Picture 1" descr="logo &amp; mark.png"\/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"\/><\/xdr:cNvPicPr>/);
	assert.match(drawing, /<a:blip xmlns:r="[^"]+" r:embed="rId1"\/>/);
	// B is 145 px wide and row 3 40 px tall: the picture's top left is at (64, 40).
	assert.match(drawing, new RegExp(`<a:off x="${64 * 9525}" y="${40 * 9525}"/><a:ext cx="${info.width * 9525}" cy="${info.height * 9525}"/>`));
	const [pic] = await readPictures(after, parseXml);
	assert.deepEqual(pic!.from, { col: 2, row: 3, x: 0, y: 0 });
	assert.deepEqual([pic!.width, pic!.height], [info.width, info.height]);
	assert.equal(pic!.mime, "image/png");
});

test("a picture inserted into a sheet's own drawing beside what's there", async () => {
	const after = await insertPicture(fixture("picture.xlsx"), "Sheet1", { row: 10, col: 1 }, await png(), "again.png", parseXml, serialize);
	const zip = await JSZip.loadAsync(after);
	assert.ok(zip.file("xl/media/image2.png"));
	assert.equal(Object.keys(zip.files).filter((f) => /^xl\/drawings\/drawing\d+\.xml$/.test(f)).length, 1);
	assert.match(await zip.file("xl/drawings/_rels/drawing1.xml.rels")!.async("string"), /Id="rId2"[^>]*Target="..\/media\/image2.png"/);
	assert.match(await zip.file("xl/drawings/drawing1.xml")!.async("string"), /<xdr:cNvPr id="3" name="Picture 2"/);
	const pics = await readPictures(after, parseXml);
	assert.deepEqual(pics.map((p) => [p.from.col, p.from.row, p.index]), [[3, 2, 0], [1, 10, 1]]);
	// A huge picture is placed smaller, its shape kept.
	const big = new Uint8Array(await png());
	new DataView(big.buffer).setUint32(16, 4000);
	new DataView(big.buffer).setUint32(20, 2000);
	const placed = await insertPicture(fixture("picture.xlsx"), "Sheet1", { row: 1, col: 1 }, big, "big.png", parseXml, serialize);
	assert.match((await text(placed, "xl/drawings/drawing1.xml"))!, /<a:ext cx="7620000" cy="3810000"\/><\/a:xfrm><a:prstGeom/);
});

test("picture kinds and sizes are read from their first bytes; others are refused", async () => {
	assert.deepEqual(imageInfo(Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 10, 0, 5, 0, 0])), { kind: "gif", width: 10, height: 5 });
	const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, 0, 4, 0, 0, 0xff, 0xc4, 0, 2, 0xff, 0xc2, 0, 11, 8, 0, 30, 0, 40, 3, 0, 0, 0, 0]);
	assert.deepEqual(imageInfo(jpeg), { kind: "jpeg", width: 40, height: 30 });
	assert.equal(imageInfo(new TextEncoder().encode("<svg/>")), null);
	await assert.rejects(insertPicture(await plain(), "Data", { row: 1, col: 1 }, new TextEncoder().encode("<svg/>"), "x.svg", parseXml, serialize), DrawingError);
});

test("deleting a slicer takes its cache and name once no other slicer uses them, and keeps its filter, as Excel does", async () => {
	const book = fixture("pivot-slicer.xlsx");
	const wb = await readWorkbook(book, parseXml);
	// Both show the caption "Team"; the slicer named Team is the top one.
	const slicers = async (bytes: Uint8Array) => (await readPictures(bytes, parseXml, wb)).filter((p) => p.slicer).sort((a, b) => a.from.row - b.from.row);
	const [team, team1] = await slicers(book);
	assert.ok(team && team1);
	const filter = (await text(book, "xl/pivotTables/pivotTable2.xml"))!.match(/<pivotField multipleItemSelectionAllowed.*?<\/items>/)![0];
	const one = await deleteDrawing(book, { sheet: team.sheet, drawing: team.drawing!, index: team.index! }, parseXml, serialize);
	// What Excel for the web saved after deleting it.
	assert.equal(await text(one, "xl/slicerCaches/slicerCache1.xml"), null);
	assert.match((await text(one, "xl/slicers/slicer1.xml"))!, /<slicers[^>]*><slicer name="Team 1"[^>]*\/><\/slicers>/);
	const wbXml = (await text(one, "xl/workbook.xml"))!;
	assert.match(wbXml, /<definedNames><definedName name="Slicer_Team1">#N\/A<\/definedName><\/definedNames>/);
	assert.equal(wbXml.match(/<x14:slicerCache /g)?.length, 1);
	assert.doesNotMatch((await text(one, "xl/_rels/workbook.xml.rels"))!, /slicerCache1\.xml/);
	assert.doesNotMatch((await text(one, "[Content_Types].xml"))!, /slicerCache1\.xml/);
	assert.ok((await text(one, "xl/pivotTables/pivotTable2.xml"))!.includes(filter));
	const left = await slicers(one);
	assert.deepEqual(left.map((p) => p.from), [team1.from]);
	const last = left[0]!;
	const none = await deleteDrawing(one, { sheet: last.sheet, drawing: last.drawing!, index: last.index! }, parseXml, serialize);
	const zip = await JSZip.loadAsync(none);
	assert.deepEqual(Object.keys(zip.files).filter((n) => !zip.files[n]!.dir && /slicer/i.test(n)), []);
	assert.doesNotMatch((await text(none, "xl/workbook.xml"))!, /slicer|definedName/i);
	assert.doesNotMatch((await text(none, "xl/worksheets/sheet1.xml"))! + (await text(none, "xl/worksheets/_rels/sheet1.xml.rels"))!, /slicer/i);
	assert.equal((await readWorkbook(none, parseXml)).sheets.length, 3);
});

test("slicers move and delete", async () => {
	const book = await tableSlicerBook();
	const wb = await readWorkbook(book, parseXml);
	const slicer = (await readPictures(book, parseXml, wb)).find((p) => p.slicer);
	assert.ok(slicer);
	const target = { sheet: slicer.sheet, drawing: slicer.drawing!, index: slicer.index! };
	assert.equal((await readPictures(await deleteDrawing(book, target, parseXml, serialize), parseXml, wb)).filter((p) => p.slicer).length, 0);
	const moved = await placeDrawing(book, target, { dx: 64, dy: 0, dw: 0, dh: 0 }, parseXml, serialize);
	const [after] = (await readPictures(moved, parseXml, wb)).filter((p) => p.slicer);
	assert.equal(after!.from.col, slicer.from.col + 1);
});

test("a Strict file takes a picture, moves it and deletes it, and stays Strict", async () => {
	const strict = fixture("poi-strict.xlsx");
	const added = await insertPicture(strict, "Sheet1", { row: 2, col: 2 }, await png(), "logo.png", parseXml, serialize);
	const [pic] = await readPictures(added, parseXml);
	assert.deepEqual(pic!.from, { col: 2, row: 2, x: 0, y: 0 });
	assert.match((await text(added, "xl/drawings/drawing1.xml"))!, /purl\.oclc\.org\/ooxml\/drawingml\/spreadsheetDrawing/);
	assert.match((await text(added, "xl/worksheets/_rels/sheet1.xml.rels"))!, /purl\.oclc\.org\/ooxml\/officeDocument\/relationships\/drawing/);
	const target = { sheet: "Sheet1", drawing: pic!.drawing!, index: pic!.index! };
	const moved = await placeDrawing(added, target, { dx: 64, dy: 0, dw: 0, dh: 0 }, parseXml, serialize);
	assert.equal((await readPictures(moved, parseXml))[0]!.from.col, 3);
	const gone = await deleteDrawing(moved, target, parseXml, serialize);
	assert.equal((await JSZip.loadAsync(gone)).file("xl/drawings/drawing1.xml"), null);
	assert.doesNotMatch((await text(gone, "xl/worksheets/sheet1.xml"))!, /drawing/);
});

test("a chart in a group that doesn't say where its parts are isn't moved alone, and is deleted without the rest", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	const xml = await zip.file("xl/drawings/drawing1.xml")!.async("string");
	zip.file("xl/drawings/drawing1.xml", xml.replace(/<graphicFrame>[\s\S]*<\/graphicFrame>/, (g) => `<grpSp><nvGrpSpPr><cNvPr id="2" name="Group 1"/><cNvGrpSpPr/></nvGrpSpPr><grpSpPr/>${g}<sp><nvSpPr><cNvPr id="3" name="Box"/><cNvSpPr txBox="1"/></nvSpPr><spPr/></sp></grpSp>`));
	const grouped = await zip.generateAsync({ type: "uint8array" });
	const chart = { sheet: "Budget", chart: "xl/charts/chart1.xml" };
	const left = (await text(await deleteDrawing(grouped, chart, parseXml, serialize), "xl/drawings/drawing1.xml"))!;
	assert.match(left, /name="Box"/);
	assert.doesNotMatch(left, /graphicFrame/);
	await assert.rejects(placeDrawing(grouped, chart, { dx: 5, dy: 5, dw: 0, dh: 0 }, parseXml, serialize), DrawingError);
});

test("a picture is found again by what it draws after another is deleted, as a stale view still names it", async () => {
	let book = await insertPicture(fixture("openpyxl-budget.xlsx"), "Budget", { row: 10, col: 1 }, await png(), "a.png", parseXml, serialize);
	book = await insertPicture(book, "Budget", { row: 20, col: 1 }, await png(), "b.png", parseXml, serialize);
	const pics = (await readPictures(book, parseXml)).filter((p) => p.drawing);
	const a = pics.find((p) => p.name === "a.png")!, b = pics.find((p) => p.name === "b.png")!;
	const target = (p: typeof a) => ({ sheet: "Budget", drawing: p.drawing!, index: p.index!, key: p.key! });
	const noA = await deleteDrawing(book, target(a), parseXml, serialize);
	// The view still shows A and B as they were: A again is refused, and B (its index now stale) is still B.
	await assert.rejects(deleteDrawing(noA, target(a), parseXml, serialize), DrawingError);
	const none = await deleteDrawing(noA, target(b), parseXml, serialize);
	assert.deepEqual((await readPictures(none, parseXml)).filter((p) => p.drawing).map((p) => p.name), []);
	assert.deepEqual((await readPictures(noA, parseXml)).filter((p) => p.drawing).map((p) => p.name), ["b.png"]);
});

test("a photo that says it was taken turned is turned in its place, as Excel does, and moves and resizes in its box", async () => {
	const photo = new Uint8Array(readFileSync("tests/fixtures/photo-turned.jpg"));
	const says = (n: number) => { const b = photo.slice(); b[b.indexOf(0x45, 0) + 25] = n; return b; };
	const drawing = async (b: Uint8Array) => (await text(b, "xl/drawings/drawing1.xml"))!;
	const after = await insertPicture(await plain(), "Data", { row: 1, col: 1 }, photo, "photo.jpg", parseXml, serialize);
	// 300 by 150 as saved, and so 150 by 300 on the sheet, its own box about the same middle.
	assert.match(await drawing(after), new RegExp(`<a:xfrm rot="5400000"><a:off x="0" y="${75 * 9525}"/><a:ext cx="${300 * 9525}" cy="${150 * 9525}"/>`));
	const [pic] = await readPictures(after, parseXml);
	assert.deepEqual([pic!.width, pic!.height, pic!.turn], [150, 300, { rot: 90, flipH: false, flipV: false, width: 300, height: 150 }]);
	// What the photo said is reset, and nothing else in it changes.
	assert.deepEqual(pic!.data, says(1));
	const placed = await placeDrawing(after, { sheet: "Data", drawing: pic!.drawing!, index: 0 }, { dx: 0, dy: 0, dw: 50, dh: 0 }, parseXml, serialize);
	const [wider] = await readPictures(placed, parseXml);
	assert.deepEqual([wider!.width, wider!.height, wider!.turn!.width, wider!.turn!.height], [200, 300, 300, 200]);
	for (const [n, attrs] of [[1, ""], [2, ' flipH="1"'], [3, ' rot="10800000"'], [4, ' flipV="1"'], [5, ' rot="16200000" flipH="1"'], [7, ' rot="5400000" flipH="1"'], [8, ' rot="16200000"']] as const) {
		const one = await insertPicture(await plain(), "Data", { row: 1, col: 1 }, says(n), "photo.jpg", parseXml, serialize);
		assert.ok((await drawing(one)).includes(`<a:xfrm${attrs}><a:off`), `orientation ${n}`);
	}
});
