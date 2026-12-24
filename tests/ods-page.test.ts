import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { fodsToOds, odsToXlsx } from "../src/ods";
import { saveOds } from "../src/ods-write";
import type { Shift } from "../src/refs";
import { shiftStructure } from "../src/structure";
import { applyFormat, clearPartFonts, setColumnWidths, setRowHeights } from "../src/styles";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const copy = (bytes: Uint8Array) => odsToXlsx(bytes, parseXml);
const read = async (ods: Uint8Array) => readWorkbook(await copy(ods), parseXml);
const part = async (bytes: Uint8Array, name: string) => (await JSZip.loadAsync(bytes)).file(name)!.async("string");
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"';

interface Bits { layout?: string; heads?: string; master?: string; auto?: string; settings?: string; body?: string; table?: string }
const autoStyles = (auto = "") => '<style:style style:name="ta" style:family="table" style:master-page-name="Mine"/><style:style style:name="cut" style:family="table-row"><style:table-row-properties fo:break-before="page"/></style:style><style:style style:name="wide" style:family="table-column"><style:table-column-properties fo:break-before="page"/></style:style>'
	+ `<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold" fo:color="#ff0000"/></style:style><style:style style:name="T2" style:family="text"><style:text-properties style:text-position="super 58%"/></style:style>${auto}`;
const layoutXml = (b: Bits) => `<style:page-layout style:name="pm"><style:page-layout-properties ${b.layout ?? ""}/>${b.heads ?? ""}</style:page-layout>`;
const masterXml = (b: Bits) => `<style:master-page style:name="Mine" style:page-layout-name="pm">${b.master ?? ""}</style:master-page>`;
const settingsXml = (b: Bits) => `<office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>${b.settings ?? ""}</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings>`;
const bodyXml = (b: Bits) => `<office:body><office:spreadsheet><table:table table:name="My S" table:style-name="ta"${b.table ?? ""}>${b.body ?? row(num(1))}</table:table></office:spreadsheet></office:body>`;
const num = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
const row = (cells: string, more = "") => `<table:table-row${more}>${cells}</table:table-row>`;
const text = (inside: string) => `<table:table-cell office:value-type="string">${inside}</table:table-cell>`;

async function ods(b: Bits): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<office:document-content ${NS}><office:automatic-styles>${autoStyles(b.auto)}</office:automatic-styles>${bodyXml(b)}</office:document-content>`);
	// Its own T1 isn't the content's.
	zip.file("styles.xml", `<office:document-styles ${NS}><office:automatic-styles><style:style style:name="T1" style:family="text"><style:text-properties fo:font-style="italic" fo:font-size="14pt" style:text-underline-style="solid"/></style:style>${layoutXml(b)}</office:automatic-styles><office:master-styles>${masterXml(b)}</office:master-styles></office:document-styles>`);
	zip.file("settings.xml", `<office:document-settings ${NS}>${settingsXml(b)}</office:document-settings>`);
	zip.file("META-INF/manifest.xml", '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}
const first = async (b: Bits) => (await read(await ods(b))).sheets[0]!;
/** Saving without a change gives the file back as it is. */
const unchanged = async (f: Uint8Array) => assert.equal(await saveOds(f, await copy(f), parseXml, serialize), f);
const edit = async (f: Uint8Array, ref: string, value: string | number) => saveOds(f, await applyEdits(await copy(f), [{ sheet: "My S", ref, value }], parseXml, serialize), parseXml, serialize);
const shift = async (f: Uint8Array, s: Omit<Shift, "sheet">) => {
	const all = { sheet: "My S", ...s } as Shift;
	return saveOds(f, await shiftStructure(await copy(f), all, parseXml, serialize), parseXml, serialize, all);
};
const item = (name: string, value: string) => `<config:config-item config:name="${name}">${value}</config:config-item>`;

test("an .ods sheet's paper, margins, scale, centring and what prints with it are read", async () => {
	const { page } = await first({ layout: 'fo:page-width="29.7cm" fo:page-height="21cm" style:print-orientation="landscape" fo:margin="1in" fo:margin-left="0.5in" style:scale-to="85%" style:print="grid headers charts" style:table-centering="both" style:print-page-order="ltr" style:first-page-number="4"' });
	assert.deepEqual(page, { landscape: true, paper: 9, scale: 85, overThenDown: true, firstNumber: 4, margins: { left: 0.5, right: 1, top: 1, bottom: 1 }, gridLines: true, headings: true, centerH: true, centerV: true });
	// Its usual margins (2 cm), which LibreOffice leaves out, and a paper Excel has no number for.
	assert.deepEqual((await first({ layout: 'fo:page-width="3in" fo:page-height="20in" style:first-page-number="continue" style:scale-to="100%"' })).page, { margins: { left: 0.7874, right: 0.7874, top: 0.7874, bottom: 0.7874 } });
	const fit = async (layout: string) => { const p = (await first({ layout })).page!; return [p.fitWidth, p.fitHeight, p.scale]; };
	assert.deepEqual(await fit('style:scale-to-X="1" style:scale-to-Y="0"'), [1, 0, undefined]);
	assert.deepEqual(await fit('style:scale-to-Y="2"'), [0, 2, undefined]);
	assert.deepEqual(await fit('style:scale-to-pages="3"'), [1, 3, undefined]);
	assert.deepEqual(await fit('style:scale-to-X="0" style:scale-to-Y="0" style:scale-to="50%"'), [undefined, undefined, 50]);
});

test("an .ods sheet's headers and footers are read in Excel's codes, with those of the first and left pages", async () => {
	const master = '<style:header><style:region-left><text:p>R&amp;D <text:sheet-name>???</text:sheet-name></text:p></style:region-left><style:region-right><text:p><text:date>1</text:date> <text:time>2</text:time></text:p><text:p><text:title>x</text:title></text:p></style:region-right></style:header>'
		+ '<style:header-left style:display="false"><text:p>no</text:p></style:header-left><style:header-first><text:p>First</text:p></style:header-first>'
		+ '<style:footer><text:p>Page <text:page-number>1</text:page-number>+1<text:s/>of <text:page-count>9</text:page-count></text:p></style:footer><style:footer-left><text:p><text:span text:style-name="T1">2026</text:span> end</text:p></style:footer-left>';
	const heads = '<style:header-style><style:header-footer-properties fo:min-height="0.25in" fo:margin-bottom="0.1in"/></style:header-style><style:footer-style><style:header-footer-properties svg:height="0.5in"/></style:footer-style>';
	const { page } = await first({ layout: 'fo:margin="1in"', heads, master });
	const odd = { header: "&LR&&D &A&R&D &T\n&F", footer: "&CPage &P&B&B+1 of &N" };
	assert.deepEqual(page!.headerFooter, {
		odd, first: { header: "&CFirst", footer: odd.footer }, header: 1, footer: 1,
		even: { header: odd.header, footer: '&C&U&14&"-,Italic"2026&U&10&"-,Regular" end' },
	});
	assert.deepEqual(page!.margins, { left: 1, right: 1, top: 1.25, bottom: 1.5 });
	// Turned off, they and their room are gone.
	const off = (await first({ layout: 'fo:margin="1in"', heads, master: '<style:header style:display="false"><text:p>x</text:p></style:header><style:header-first><text:p>y</text:p></style:header-first>' })).page!;
	assert.equal(off.headerFooter, undefined);
	assert.equal(off.margins!.top, 1);
	// Longer than Excel takes: without its fonts, then not at all.
	const long = (n: number) => first({ master: `<style:header><text:p><text:span text:style-name="T1">${"a".repeat(n)}</text:span></text:p></style:header>` }).then((s) => s.page!.headerFooter?.odd.header);
	assert.equal(await long(250), `&C${"a".repeat(250)}`);
	assert.equal(await long(300), undefined);
});

const PAGED = {
	table: ` table:print-ranges="'My S'.A1:'My S'.C6 'My S'.$E$2:.$F$3 Other.A1:Other.B2"`,
	body: '<table:table-header-columns><table:table-column/></table:table-header-columns><table:table-column/><table:table-column table:style-name="wide"/><table:table-column table:number-columns-repeated="3"/>'
		+ `<table:table-header-rows>${row(num(1) + num(1) + num(1))}${row(num(2))}</table:table-header-rows>${row(num(3))}<table:table-row-group>${row(num(4), ' table:style-name="cut"')}</table:table-row-group>${row(num(5))}${row(num(6), ' table:style-name="cut" table:number-rows-repeated="2"')}`,
};
const paged = async (f: Uint8Array) => { const s = (await read(f)).sheets[0]!; return [s.printArea, s.printTitles, s.page?.rowBreaks, s.page?.colBreaks]; };

test("an .ods sheet's print ranges, repeated rows and columns and page breaks are read, and follow inserted and deleted rows", async () => {
	const f = await ods(PAGED);
	assert.deepEqual(await paged(f), ["'My S'!$A$1:$C$6,'My S'!$E$2:$F$3", "'My S'!$A:$A,'My S'!$1:$2", [3, 5, 6], [2]]);
	await unchanged(f);
	assert.deepEqual(await paged(await edit(f, "A3", 30)), await paged(f));
	assert.deepEqual(await paged(await shift(f, { axis: "row", at: 3, count: 2 })), ["'My S'!$A$1:$C$8,'My S'!$E$2:$F$5", "'My S'!$A:$A,'My S'!$1:$2", [5, 7, 8], [2]]);
	assert.deepEqual(await paged(await shift(f, { axis: "row", at: 1, count: -1 })), ["'My S'!$A$1:$C$5,'My S'!$E$1:$F$2", "'My S'!$A:$A,'My S'!$1:$1", [2, 4, 5], [2]]);
	assert.deepEqual(await paged(await shift(f, { axis: "col", at: 2, count: 1 })), ["'My S'!$A$1:$D$6,'My S'!$F$2:$G$3", "'My S'!$A:$A,'My S'!$1:$2", [3, 5, 6], [3]]);
	assert.deepEqual(await paged(await shift(f, { axis: "col", at: 2, count: -1 })), ["'My S'!$A$1:$B$6,'My S'!$D$2:$E$3", "'My S'!$A:$A,'My S'!$1:$2", [3, 5, 6], [1]]);
});

test("an .ods sheet's hidden gridlines, headings and zeros, and its zoom, are read: its own, or else the window's", async () => {
	const own = (inside: string) => `<config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="My S">${inside}</config:config-item-map-entry></config:config-item-map-named>`;
	const view = async (settings: string) => /<sheetView\b[^>]*>/.exec(await part(await copy(await ods({ settings })), "xl/worksheets/sheet1.xml"))?.[0];
	assert.equal(await view(own(item("ShowGrid", "false") + item("ZoomType", "0") + item("ZoomValue", "150")) + item("HasColumnRowHeaders", "false") + item("ShowZeroValues", "false")),
		'<sheetView showGridLines="0" showRowColHeaders="0" showZeros="0" zoomScale="150" zoomScaleNormal="150" workbookViewId="0"/>');
	assert.equal(await view(own(item("ShowGrid", "true")) + item("ShowGrid", "false") + item("ZoomValue", "100")), undefined);
	const settings = own(item("ShowGrid", "false") + item("VerticalSplitMode", "2") + item("VerticalSplitPosition", "1")) + item("ShowZeroValues", "false");
	const f = await ods({ settings }), s = (await read(f)).sheets[0]!;
	assert.deepEqual([s.hides, s.frozen], [{ grid: true, zeros: true }, { rows: 1, cols: 0 }]);
	await unchanged(f);
	assert.equal(await part(await edit(f, "A1", 2), "settings.xml"), await part(f, "settings.xml"));
});

test("a flat .fods file's page, view and headers are read too", async () => {
	const b: Bits = { ...PAGED, layout: 'fo:page-width="8.5in" fo:page-height="11in"', master: "<style:header><text:p>Top</text:p></style:header>", settings: item("ShowGrid", "false") };
	const flat = `<?xml version="1.0"?><office:document ${NS}>${settingsXml(b)}<office:automatic-styles>${autoStyles()}${layoutXml(b)}</office:automatic-styles><office:master-styles>${masterXml(b)}</office:master-styles>${bodyXml(b)}</office:document>`;
	const f = await fodsToOds(new TextEncoder().encode(flat)), s = (await read(f)).sheets[0]!;
	assert.deepEqual([s.page!.paper, s.page!.headerFooter!.odd.header, s.page!.rowBreaks, s.hides?.grid], [1, "&CTop", [3, 5, 6], true]);
	await unchanged(f);
});

test("text formatted part by part in an .ods cell is read, and stays when something else is saved", async () => {
	const auto = '<style:style style:name="ce" style:family="table-cell"><style:text-properties fo:font-style="italic" fo:font-size="12pt"/></style:style>';
	const cells = text('<text:p>a <text:span text:style-name="T1">red<text:s/></text:span>&lt;b<text:span text:style-name="T2">2</text:span></text:p>') + text("<text:p>plain</text:p>") + text('<text:p>x</text:p><text:p><text:span text:style-name="T1">y</text:span></text:p>').replace("<table:table-cell", '<table:table-cell table:style-name="ce"');
	const f = await ods({ auto, body: row(cells) }), s = (await read(f)).sheets[0]!;
	const [a, b, c] = ["A1", "B1", "C1"].map((r) => s.cells.get(r)!);
	assert.deepEqual([a!.value, b!.value, c!.value], ["a red <b2", "plain", "x\ny"]);
	assert.deepEqual(a!.rich, [{ text: "a " }, { text: "red ", own: true, bold: true, color: "#FF0000", size: 10, font: "Arial" }, { text: "<b" }, { text: "2", own: true, size: 10, font: "Arial", vert: "superscript" }]
		.map((r) => ("color" in r ? { ...r, color: a!.rich![1]!.color } : r)));
	assert.match(a!.rich![1]!.color!, /^#ff0000$/i);
	assert.equal(b!.rich, undefined);
	// A part keeps what the cell's own style sets.
	assert.deepEqual([c!.rich![1]!.italic, c!.rich![1]!.bold, c!.rich![1]!.size], [true, true, 12]);
	await unchanged(f);
	const spans = async (x: Uint8Array) => (await part(x, "content.xml")).match(/<text:span[^>]*>/g)?.length ?? 0;
	assert.equal(await spans(await edit(f, "B1", "other")), 3);
	const after = await edit(f, "A1", "new");
	assert.equal(await spans(after), 1);
	assert.equal((await read(after)).sheets[0]!.cells.get("A1")!.rich, undefined);
	assert.equal(await spans(await shift(f, { axis: "row", at: 1, count: 1 })), 3);
});

test("damaged page settings in an .ods file don't stop it opening", async () => {
	const s = await first({ layout: 'fo:page-width="wide" fo:margin-top="-4cm" fo:margin-left="x" style:scale-to="big" style:scale-to-X="-1" style:first-page-number="0"', table: ' table:print-ranges="nonsense \'My S" ', settings: item("ZoomValue", "x") });
	assert.deepEqual([s.page, s.printArea], [{ margins: { left: 0.7874, right: 0.7874, top: 0.7874, bottom: 0.7874 } }, undefined]);
	// A page style that isn't there.
	const f = await ods({}), zip = await JSZip.loadAsync(f);
	zip.remove("styles.xml");
	assert.equal((await read(await zip.generateAsync({ type: "uint8array" }))).sheets[0]!.page, undefined);
});

test("page breaks in an .ods file stay when their row or column is resized, and aren't repeated by columns put in after them", async () => {
	const f = await ods(PAGED), save = async (x: Uint8Array) => (await paged(await saveOds(f, x, parseXml, serialize))).slice(2);
	assert.deepEqual(await save(await setRowHeights(await copy(f), "My S", [4, 7], 40, parseXml, serialize)), [[3, 5, 6], [2]]);
	assert.deepEqual(await save(await setColumnWidths(await copy(f), "My S", [3], 140, parseXml, serialize)), [[3, 5, 6], [2]]);
	assert.deepEqual((await paged(await shift(f, { axis: "col", at: 4, count: 2 }))).slice(2), [[3, 5, 6], [2]]);
});

test("text formatted part by part keeps its parts when it's moved or copied in an .ods file", async () => {
	const f = await ods({ body: row(text('<text:p>a <text:span text:style-name="T1"><text:s/>b</text:span></text:p><text:p><text:span text:style-name="T2">c</text:span></text:p>')) });
	const { value, rich } = (await read(f)).sheets[0]!.cells.get("A1")!;
	assert.equal(value, "a  b\nc");
	const moved = await saveOds(f, await applyEdits(await copy(f), [{ sheet: "My S", ref: "A1", value: null }, { sheet: "My S", ref: "B2", value: value!, rich }], parseXml, serialize), parseXml, serialize);
	const cells = (await read(moved)).sheets[0]!.cells;
	assert.deepEqual([cells.get("A1")?.value ?? null, cells.get("B2")!.value, cells.get("B2")!.rich], [null, value, rich]);
	await unchanged(moved);
});

test("formatting a whole cell changes the parts of its text, whose links stay", async () => {
	const link = '<text:a xlink:href="https://example.com" xmlns:xlink="http://www.w3.org/1999/xlink">site</text:a>';
	const f = await ods({ body: row(text(`<text:p>a <text:span text:style-name="T1">red ${link}</text:span> z<text:span text:style-name="T2">2</text:span></text:p>`) + text('<text:p><text:span text:style-name="T1">red</text:span></text:p>')) });
	const format = async (change: Parameters<typeof applyFormat>[3]) => saveOds(f, await applyFormat(await copy(f), "My S", { r1: 1, c1: 1, r2: 1, c2: 1 }, change, parseXml, serialize), parseXml, serialize);
	const own = async (b: Uint8Array, ref = "A1") => (await read(b)).sheets[0]!.cells.get(ref)!.rich!.filter((r) => r.own);
	const blue = await format({ color: "#0000ff" });
	assert.deepEqual((await own(blue)).map((r) => [r.bold, r.color, r.vert]), [[true, "#0000ff", undefined], [undefined, "#0000ff", "superscript"]]);
	assert.match(await part(blue, "content.xml"), /example\.com/);
	assert.deepEqual((await own(blue, "B1")).map((r) => r.color), ["#ff0000"], "the other cell with that style stays");
	assert.deepEqual((await own(await format({ bold: false, italic: true, size: 20, font: "Georgia" })))[0], { text: "red site", own: true, italic: true, color: "#ff0000", size: 20, font: "Georgia" });
	assert.deepEqual((await own(await format({ underline: true, strike: true }))).map((r) => [r.underline, r.strike]), [[true, true], [true, true]]);
	// The cell isn't bold already, so only its part changes.
	assert.deepEqual((await own(await format({ bold: false }))).map((r) => r.bold), [undefined, undefined]);
	assert.deepEqual((await read(await format({ clear: true }))).sheets[0]!.cells.get("A1")!.rich, undefined);
	// Only a format pasted: the parts take the cell's font, and the link stays.
	const pasted = await saveOds(f, await clearPartFonts(await copy(f), "My S", ["A1"], parseXml, serialize), parseXml, serialize), cells = (await read(pasted)).sheets[0]!.cells;
	assert.deepEqual([cells.get("A1")!.value, cells.get("A1")!.rich, cells.get("B1")!.rich?.length], ["a red site z2", undefined, 1]);
	assert.match(await part(pasted, "content.xml"), /example\.com/);
});

test("a cell whose whole text is one span keeps the span's look when it's moved", async () => {
	const f = await ods({ body: row(text('<text:p><text:span text:style-name="T1">all</text:span></text:p>')) });
	const { value, rich } = (await read(f)).sheets[0]!.cells.get("A1")!;
	assert.deepEqual([rich!.length, rich![0]!.bold, rich![0]!.color?.toLowerCase()], [1, true, "#ff0000"]);
	const moved = await saveOds(f, await applyEdits(await copy(f), [{ sheet: "My S", ref: "A1", value: null }, { sheet: "My S", ref: "B2", value: value!, rich }], parseXml, serialize), parseXml, serialize);
	assert.deepEqual((await read(moved)).sheets[0]!.cells.get("B2")!.rich, rich);
	await unchanged(f);
});
