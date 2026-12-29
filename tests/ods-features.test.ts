// .ods files: inserting and deleting rows and columns past LibreOffice's scenarios, consolidation, label ranges,
// sparklines, detective arrows and links; setting a password; filters by colour and date; changing a chart the file has.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { odsToXlsx } from "../src/ods";
import { saveOds, shiftOdsFile } from "../src/ods-write";
import { decryptOds, isEncryptedOds, lockOds, newOdsKey, unlockOds } from "../src/crypt/odf";
import { WrongPassword } from "../src/crypt/office";
import { saveFilter } from "../src/filter";
import type { ColumnFilter, FilterLooks } from "../src/filter";
import { odsFilterProblem } from "../src/ods-filter";
import { chartFactsIn, editChart } from "../src/chart-edit";
import { shiftStructure } from "../src/structure";
import { changeSheets } from "../src/sheets";
import { applyEdits } from "../src/xlsx-write";
import { isDateFormat } from "../src/format";
import { indexToCol, readWorkbook } from "../src/xlsx";
import type { Workbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);

const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0"';

async function ods(body: string, styles = "", ns = NS): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${ns}><office:automatic-styles>${styles}</office:automatic-styles><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`);
	zip.file("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}
const content = async (bytes: Uint8Array, part = "content.xml") => (await JSZip.loadAsync(bytes)).file(part)!.async("string");
const num = (v: number) => `<table:table-cell office:value-type="float" office:value="${v}"><text:p>${v}</text:p></table:table-cell>`;
const grid = (base: number, rows = 6) => Array.from({ length: rows }, (_, r) => `<table:table-row>${[0, 1, 2, 3].map((c) => num(base + r * 10 + c)).join("")}</table:table-row>`).join("");

test("an .ods file's scenario, consolidation, label ranges, sparklines and detective arrows move with inserted and deleted rows; only a link's block refuses", async () => {
	// Sheet1 with a sparkline and a detective's arrows; its scenario's sheet after it; Two with a link to another file's cells.
	const sheet1 = `<table:table table:name="Sheet1">${grid(0).replace("</table:table-row>", `<table:table-cell table:formula="of:=[.A2]+[.B3]" office:value-type="float" office:value="31"><table:detective><table:highlighted-range table:cell-range-address="Sheet1.A2:Sheet1.A2" table:direction="from-same-table"/><table:highlighted-range table:cell-range-address="Sheet1.B3:Sheet1.B3" table:direction="from-same-table"/><table:operation table:name="trace-precedents" table:index="0"/></table:detective><text:p>31</text:p></table:table-cell></table:table-row>`)}`
		+ '<calcext:sparkline-groups><calcext:sparkline-group calcext:id="{1}" calcext:type="line"><calcext:sparklines><calcext:sparkline calcext:cell-address="Sheet1.G2" calcext:data-range="Sheet1.A2:Sheet1.D2"/><calcext:sparkline calcext:cell-address="Sheet1.G3" calcext:data-range="Sheet1.A3:Sheet1.D3"/></calcext:sparklines></calcext:sparkline-group></calcext:sparkline-groups></table:table>';
	const scen = `<table:table table:name="Scen"><table:scenario table:is-active="true" table:scenario-ranges="Scen.B2:Scen.C4" table:protected="true"/><table:table-row><table:table-cell/></table:table-row><table:table-row><table:table-cell/>${num(11)}${num(12)}</table:table-row><table:table-row><table:table-cell/>${num(21)}${num(22)}</table:table-row></table:table>`;
	const two = `<table:table table:name="Two">${grid(100, 2)}<table:table-row><table:table-cell table:number-columns-repeated="4"/><table:table-cell office:value-type="string"><table:cell-range-source table:name="A1:B3" xlink:href="../other.ods" xlink:type="simple" table:filter-name="calc8" table:last-column-spanned="2" table:last-row-spanned="3"/><text:p>x</text:p></table:table-cell></table:table-row></table:table>`;
	const extras = '<table:label-ranges><table:label-range table:label-cell-range-address="Sheet1.A3:Sheet1.A6" table:data-cell-range-address="Sheet1.B3:Sheet1.D6" table:orientation="row"/><table:label-range table:label-cell-range-address="Two.A1:Two.D1" table:data-cell-range-address="Two.A2:Two.D2" table:orientation="column"/></table:label-ranges>'
		+ '<table:consolidation table:function="sum" table:source-cell-range-addresses="Sheet1.A1:Sheet1.B3 Two.A1:Two.B2" table:target-cell-address="Sheet1.H4"/>';
	const original = await ods(sheet1 + scen + two + extras);
	const shift = async (sheet: string, axis: "row" | "col", at: number, count: number) => content(await shiftOdsFile(original, { sheet, axis, at, count }, parseXml, serialize));

	// Two rows inserted at row 2 of Sheet1: its references move, and so does its scenario's sheet, as LibreOffice moves it.
	let x = await shift("Sheet1", "row", 2, 2);
	assert.match(x, /table:formula="of:=\[\.A4\]\+\[\.B5\]"/);
	assert.match(x, /table:cell-range-address="Sheet1\.A4:Sheet1\.A4"[^>]*\/><table:highlighted-range table:cell-range-address="Sheet1\.B5:Sheet1\.B5"/);
	assert.match(x, /calcext:cell-address="Sheet1\.G4" calcext:data-range="Sheet1\.A4:Sheet1\.D4"/);
	assert.match(x, /calcext:cell-address="Sheet1\.G5" calcext:data-range="Sheet1\.A5:Sheet1\.D5"/);
	assert.match(x, /table:label-cell-range-address="Sheet1\.A5:Sheet1\.A8" table:data-cell-range-address="Sheet1\.B5:Sheet1\.D8"/);
	assert.match(x, /table:label-cell-range-address="Two\.A1:Two\.D1" table:data-cell-range-address="Two\.A2:Two\.D2"/);
	assert.match(x, /table:source-cell-range-addresses="Sheet1\.A1:Sheet1\.B5 Two\.A1:Two\.B2" table:target-cell-address="Sheet1\.H6"/);
	assert.match(x, /table:scenario-ranges="Scen\.B4:Scen\.C6"/);
	const scenRows = (xml: string) => /<table:table table:name="Scen">[\s\S]*?<\/table:table>/.exec(xml)![0].match(/<table:table-row[^>]*>/g)!;
	assert.deepEqual(scenRows(x), ["<table:table-row>", '<table:table-row table:number-rows-repeated="2">', "<table:table-row>", "<table:table-row>"]);

	// Column A of Sheet1 deleted: a label range whose labels went goes, the rest shrink; the arrow to A2 goes.
	x = await shift("Sheet1", "col", 1, -1);
	assert.doesNotMatch(x, /Sheet1\.A3:Sheet1\.A6/);
	assert.match(x, /table:label-cell-range-address="Two\.A1:Two\.D1"/);
	assert.doesNotMatch(x, /Sheet1\.A2:Sheet1\.A2/);
	assert.match(x, /table:cell-range-address="Sheet1\.A3:Sheet1\.A3"/);
	assert.match(x, /calcext:cell-address="Sheet1\.F2" calcext:data-range="Sheet1\.A2:Sheet1\.C2"/);
	assert.match(x, /table:source-cell-range-addresses="Sheet1\.A1:Sheet1\.A3 Two\.A1:Two\.B2" table:target-cell-address="Sheet1\.G4"/);
	assert.match(x, /table:scenario-ranges="Scen\.A2:Scen\.B4"/);

	// Rows 2 and 3 deleted: the sparklines' cells went, so they go too, and their group with them.
	x = await shift("Sheet1", "row", 2, -2);
	assert.doesNotMatch(x, /sparkline/);
	assert.match(x, /table:scenario-ranges="Scen\.B2:Scen\.C2"/);

	// A change to Two leaves the other sheets' things where they are; one that cuts through its link refuses.
	x = await shift("Two", "row", 1, 1);
	assert.match(x, /table:scenario-ranges="Scen\.B2:Scen\.C4"/);
	assert.match(x, /table:label-cell-range-address="Two\.A2:Two\.D2" table:data-cell-range-address="Two\.A3:Two\.D3"/);
	assert.match(x, /table:source-cell-range-addresses="Sheet1\.A1:Sheet1\.B3 Two\.A2:Two\.B3"/);
	await shift("Two", "row", 3, 2);
	await assert.rejects(shift("Two", "row", 4, 1), /link to another file's cells/);
	await assert.rejects(shift("Two", "row", 4, -1), /link to another file's cells/);
	await shift("Two", "row", 3, -3);
	await assert.rejects(shift("Two", "col", 6, 1), /link to another file's cells/);
	// A scenario's own sheet changes only with the sheet it's for; deleting all of a scenario's cells refuses.
	await assert.rejects(shift("Scen", "row", 1, 1), /scenario's sheet/);
	await assert.rejects(shift("Sheet1", "col", 2, -2), /all the cells of a scenario/);
});

test("a password set on an .ods file is saved as LibreOffice saves one, and opens with it", async () => {
	const plain = new Uint8Array(readFileSync("tests/fixtures/budget.ods"));
	const key = await newOdsKey("first pw");
	const locked = await lockOds(plain, key);
	assert.equal(await isEncryptedOds(locked), true);
	const zip = await JSZip.loadAsync(locked);
	assert.deepEqual(Object.keys(zip.files).sort(), ["META-INF/manifest.xml", "encrypted-package", "mimetype"]);
	const manifest = await zip.file("META-INF/manifest.xml")!.async("string");
	assert.match(manifest, /manifest:algorithm-name="http:\/\/www\.w3\.org\/2009\/xmlenc11#aes256-gcm"/);
	assert.match(manifest, /manifest:start-key-generation-name="http:\/\/www\.w3\.org\/2001\/04\/xmlenc#sha256"/);
	assert.match(manifest, /manifest:key-derivation-name="urn:org:documentfoundation:names:experimental:office:manifest:argon2id" loext:argon2-iterations="3" loext:argon2-memory="65536" loext:argon2-lanes="4"/);
	assert.match(manifest, new RegExp(`manifest:size="${plain.length}"`));
	assert.deepEqual(await decryptOds(locked, key), plain);
	// A new password: the old one no longer opens the file, but its key still reads the version saved before (for undo).
	const key2 = await newOdsKey("second pw", key);
	const relocked = await lockOds(plain, key2);
	await assert.rejects(unlockOds(relocked, "first pw"), WrongPassword);
	assert.deepEqual(await decryptOds(relocked, await unlockOds(relocked, "second pw")), plain);
	assert.deepEqual(await decryptOds(locked, key2), plain);
	const wb = await readWorkbook(await odsToXlsx(await decryptOds(relocked, key2), parseXml), parseXml);
	assert.equal(wb.sheets[0]!.cells.get("A2")?.text, "Rent");
});

/** Looks for a filter by colour: each cell's fill and font colour from its format. */
const looksOf = (wb: Workbook, sheet: number): FilterLooks => ({
	at: (row, col) => {
		const st = wb.styles?.[wb.sheets[sheet]!.cells.get(`${indexToCol(col)}${row}`)?.style ?? 0];
		return { fill: st?.fill, color: st?.color };
	},
	dxf: (id) => {
		const d = wb.dxfs?.[id];
		return d && { fill: d.solidFill ?? d.fill, color: d.solidFill ?? d.color };
	},
});

test("an .ods filter by cell or font colour is read as LibreOffice saves it, and saved the same way", async () => {
	const styles = '<style:style style:name="red" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff0000"/><style:text-properties fo:color="#0000ff"/></style:style>'
		+ '<style:style style:name="green" style:family="table-cell"><style:table-cell-properties fo:background-color="#00ff00"/></style:style>';
	const cell = (v: string, style: string) => `<table:table-cell table:style-name="${style}" office:value-type="string"><text:p>${v}</text:p></table:table-cell>`;
	const rows = [["Name", ""], ["a", "red"], ["b", "green"], ["c", "red"], ["d", "green"]];
	const body = `<table:table table:name="S"><table:table-column/>${rows.map(([v, st], i) => `<table:table-row${i === 2 || i === 4 ? ' table:visibility="filter"' : ""}>${st ? cell(v!, st) : cell(v!, "Default")}</table:table-row>`).join("")}</table:table>`;
	const filter = (cond: string) => `<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="S.A1:S.A5" table:display-filter-buttons="true"><table:filter>${cond}</table:filter></table:database-range></table:database-ranges>`;
	const LO = ' xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"';
	const original = await ods(body + filter('<table:filter-and><table:filter-condition loext:data-type="background-color" table:value="#ff0000" table:operator="=" table:field-number="0"/></table:filter-and>'), styles, NS + LO);
	let x = await odsToXlsx(original, parseXml);
	let wb = await readWorkbook(x, parseXml);
	let af = wb.sheets[0]!.autoFilters![0]!;
	const f = af.columns.get(1) as Extract<ColumnFilter, { color: unknown }>;
	assert.equal(f.color.cell, true);
	assert.equal(looksOf(wb, 0).dxf(f.color.dxf!)?.fill, "#ff0000");
	assert.deepEqual([...wb.sheets[0]!.hiddenRows ?? []], [3, 5]);
	// No fill is "transparent", automatic text "window-font-color"; a second colour on the column isn't Excel's.
	for (const [cond, want] of [
		['<table:filter-condition loext:data-type="background-color" table:value="transparent" table:operator="=" table:field-number="0"/>', { color: { cell: true, css: null, dxf: 0 } }],
		['<table:filter-condition loext:data-type="text-color" table:value="window-font-color" table:operator="=" table:field-number="0"/>', { color: { cell: false, css: null, dxf: 0 } }],
		['<table:filter-or><table:filter-condition loext:data-type="text-color" table:value="#ff0000" table:operator="=" table:field-number="0"/><table:filter-condition loext:data-type="text-color" table:value="#00ff00" table:operator="=" table:field-number="0"/></table:filter-or>', { other: true }],
	] as const) {
		const back = await readWorkbook(await odsToXlsx(await ods(body + filter(cond), styles, NS + LO), parseXml), parseXml);
		const got = back.sheets[0]!.autoFilters![0]!.columns.get(1)!;
		assert.deepEqual("color" in got ? { color: { ...got.color, css: null } } : got, want);
	}
	// Filtering by blue text: saved as LibreOffice's text colour condition, in a file that didn't declare its namespace.
	const plain = await ods(body + filter('<table:filter-condition table:value="a" table:operator="=" table:field-number="0"/>'), styles);
	x = await odsToXlsx(plain, parseXml);
	wb = await readWorkbook(x, parseXml);
	af = wb.sheets[0]!.autoFilters![0]!;
	x = await saveFilter(x, wb.sheets[0]!, af, { columns: new Map([[1, { color: { cell: false, css: "#0000ff" } }]]) }, parseXml, serialize, false, () => false, looksOf(wb, 0));
	const saved = await saveOds(plain, x, parseXml, serialize);
	const xml = await content(saved);
	assert.match(xml, /<table:filter><table:filter-condition table:field-number="0" table:value="#0000ff" table:operator="=" loext:data-type="text-color"[^>]*\/><\/table:filter>/);
	assert.ok(parseXml(xml).getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:table:1.0", "filter-condition")[0]!.getAttributeNS("urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0", "data-type"));
	const back = await readWorkbook(await odsToXlsx(saved, parseXml), parseXml);
	assert.deepEqual([...back.sheets[0]!.hiddenRows ?? []], [3, 5]);
	// What OpenDocument has no form for is still refused.
	for (const [g, why] of [[{ dynamic: "aboveAverage" }, /average/], [{ period: "thisMonth" }, /period/], [{ icon: { set: "3Arrows", id: 0 } }, /icon/]] as const) {
		assert.match(odsFilterProblem({ range: af.range, columns: new Map([[1, g as ColumnFilter]]) }) ?? "", why);
	}
	assert.equal(odsFilterProblem({ range: af.range, columns: new Map([[1, { color: { cell: true, css: "#ff0000" } }]]) }), null);
});

test("dates ticked in an .ods filter are saved as the days LibreOffice compares with, and read back as date groups", async () => {
	const styles = '<number:date-style style:name="N37"><number:month number:style="long"/><number:text>/</number:text><number:day number:style="long"/><number:text>/</number:text><number:year/></number:date-style><style:style style:name="d" style:family="table-cell" style:data-style-name="N37"/>';
	const date = (iso: string, i: number) => `<table:table-row${i === 1 || i === 2 ? ' table:visibility="filter"' : ""}><table:table-cell table:style-name="d" office:value-type="date" office:date-value="${iso}"><text:p>${iso}</text:p></table:table-cell></table:table-row>`;
	const days = ["2024-01-15", "2024-02-20", "2025-01-03", "2024-01-28"];
	const body = `<table:table table:name="S"><table:table-column/><table:table-row><table:table-cell office:value-type="string"><text:p>When</text:p></table:table-cell></table:table-row>${days.map(date).join("")}</table:table>`
		+ '<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="S.A1:S.A5" table:display-filter-buttons="true"><table:filter><table:filter-condition table:value="2024-01-15" table:operator="=" table:field-number="0"><table:filter-set-item table:value="2024-01-15"/><table:filter-set-item table:value="2024-01-28"/></table:filter-condition></table:filter></table:database-range></table:database-ranges>';
	const original = await ods(body, styles);
	let x = await odsToXlsx(original, parseXml);
	let wb = await readWorkbook(x, parseXml);
	const af = wb.sheets[0]!.autoFilters![0]!;
	// The days stay values too, for a text cell that reads "2024-01-15".
	assert.deepEqual(af.columns.get(1), { values: ["2024-01-15", "2024-01-28"], blank: false, dates: [{ grouping: "day", year: 2024, month: 1, day: 15 }, { grouping: "day", year: 2024, month: 1, day: 28 }] });
	assert.deepEqual([...wb.sheets[0]!.hiddenRows ?? []], [3, 4]);
	const isDate = (c: { style?: number }) => isDateFormat(wb.styles?.[c.style ?? 0]?.fmt ?? "");
	const shown = (ref: string) => wb.sheets[0]!.cells.get(ref)!.text;
	// Ticking two dates as they show, and a year's group: saved as their days.
	x = await saveFilter(x, wb.sheets[0]!, af, { columns: new Map([[1, { values: [shown("A2"), shown("A4")], blank: false }]]) }, parseXml, serialize, false, isDate);
	let saved = await saveOds(original, x, parseXml, serialize);
	assert.match(await content(saved), /<table:filter-condition table:field-number="0" table:value="2024-01-15" table:operator="="><table:filter-set-item table:value="2024-01-15"\/><table:filter-set-item table:value="2025-01-03"\/><\/table:filter-condition>/);
	wb = await readWorkbook(await odsToXlsx(saved, parseXml), parseXml);
	assert.deepEqual([...wb.sheets[0]!.hiddenRows ?? []], [3, 5]);
	x = await odsToXlsx(saved, parseXml);
	wb = await readWorkbook(x, parseXml);
	x = await saveFilter(x, wb.sheets[0]!, wb.sheets[0]!.autoFilters![0]!, { columns: new Map([[1, { values: [], blank: false, dates: [{ grouping: "year", year: 2024 }] }]]) }, parseXml, serialize, false, isDate);
	saved = await saveOds(saved, x, parseXml, serialize);
	assert.match(await content(saved), /<table:filter-set-item table:value="2024-01-15"\/><table:filter-set-item table:value="2024-02-20"\/><table:filter-set-item table:value="2024-01-28"\/>/);
});

test("changing an .ods file's chart keeps LibreOffice's look and changes its title, kind, legend and cells", async () => {
	const original = new Uint8Array(readFileSync("tests/fixtures/libreoffice-pictures-charts.ods"));
	const x = await odsToXlsx(original, parseXml);
	const parts = Object.keys((await JSZip.loadAsync(x)).files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n));
	let bars = "";
	for (const p of parts) if ((await chartFactsIn(x, p, parseXml)).title === "Sales and costs") bars = p;
	assert.ok(bars);
	const facts = await chartFactsIn(x, bars, parseXml);
	const edit = async (change: Parameters<typeof editChart>[2]) => saveOds(original, await editChart(x, bars, change, await readWorkbook(x, parseXml), parseXml, serialize), parseXml, serialize);
	const chartXml = async (bytes: Uint8Array) => content(bytes, "Bars/content.xml");
	const was = await chartXml(original);

	// Title, legend and kind: the object's own elements change; its styles stay.
	let saved = await edit({ title: "Sales & costs", legend: "bottom", kind: "bar" });
	let xml = await chartXml(saved);
	assert.match(xml, /<chart:title svg:x="[^"]+" svg:y="[^"]+" chart:style-name="ch2"><text:p>Sales &amp; costs<\/text:p><\/chart:title>/);
	assert.match(xml, /<chart:legend[^>]*chart:legend-position="bottom"/);
	assert.match(xml, /chart:class="chart:bar"/);
	const plotStyle = /<chart:plot-area chart:style-name="([^"]+)"/.exec(xml)![1]!;
	assert.match(xml, new RegExp(`<style:style style:name="${plotStyle}" style:family="chart"><style:chart-properties[^>]*chart:vertical="true"`));
	assert.equal((xml.match(/<style:style /g) ?? []).length, (was.match(/<style:style /g) ?? []).length);
	let facts2 = await chartFactsIn(await odsToXlsx(saved, parseXml), bars, parseXml);
	assert.deepEqual([facts2.title, facts2.kind, facts2.look?.legend, facts2.data], ["Sales & costs", "bar", "bottom", facts.data]);

	// A doughnut: LibreOffice's ring of circle series; no title, no legend.
	saved = await edit({ kind: "doughnut", title: "", legend: "none" });
	xml = await chartXml(saved);
	assert.match(xml, /<chart:chart [^>]*chart:class="chart:ring"/);
	assert.doesNotMatch(xml, /<chart:title|<chart:legend|<chart:series[^>]*chart:class="chart:(?:ring|bar)"/);

	// Fewer cells: one series left; the frame's list of cells follows.
	const sheet = facts.data.split("!")[0]!;
	saved = await edit({ data: `${sheet}!A1:B3` });
	xml = await chartXml(saved);
	assert.equal((xml.match(/<chart:series /g) ?? []).length, 1);
	assert.match(xml, /chart:values-cell-range-address="Data\.\$B\$2:\.\$B\$3" chart:label-cell-address="Data\.\$B\$1"/);
	assert.match(await content(saved), /draw:notify-on-update-of-ranges="Data\.\$A\$2:\.\$A\$3 Data\.\$B\$2:\.\$B\$3 Data\.\$B\$1" xlink:href="\.\/Bars"/);
	facts2 = await chartFactsIn(await odsToXlsx(saved, parseXml), bars, parseXml);
	assert.equal(facts2.data, `${sheet}!A1:B3`);
	// The other charts are untouched.
	for (const other of ["Pie/content.xml", "Lines/content.xml"]) assert.equal(await content(saved, other), await content(original, other));
});

test("series added to an .ods chart keep their order", async () => {
	const { changeOdsChart } = await import("../src/ods-chart");
	const d = new DOMParser().parseFromString(`<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:chart="urn:oasis:names:tc:opendocument:xmlns:chart:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:chart><chart:chart chart:class="chart:bar"><chart:plot-area><chart:series chart:values-cell-range-address="S.B1:.B3"/><chart:wall/></chart:plot-area></chart:chart></office:chart></office:body></office:document-content>`, "text/xml") as unknown as Document;
	changeOdsChart(d, { series: ["B", "C", "D", "E"].map((c) => ({ values: `S.${c}1:.${c}3`, label: null })), cats: null } as never);
	const got = Array.from(d.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:chart:1.0", "series")).map((s) => s.getAttributeNS("urn:oasis:names:tc:opendocument:xmlns:chart:1.0", "values-cell-range-address"));
	assert.deepEqual(got, ["S.B1:.B3", "S.C1:.C3", "S.D1:.D3", "S.E1:.E3"]);
	const plot = d.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:chart:1.0", "plot-area")[0]!;
	assert.equal(plot.lastChild && (plot.lastChild as Element).localName, "wall");
});

test("text that looks like a date, ticked in an .ods filter, is kept when the filter is saved again", async () => {
	const row = (v: string, hidden: boolean) => `<table:table-row${hidden ? ' table:visibility="filter"' : ""}><table:table-cell office:value-type="string"><text:p>${v}</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>x</text:p></table:table-cell></table:table-row>`;
	const body = `<table:table table:name="S"><table:table-column table:number-columns-repeated="2"/><table:table-row><table:table-cell office:value-type="string"><text:p>Id</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>B</text:p></table:table-cell></table:table-row>${row("2024-01-15", false)}${row("X1", false)}${row("X2", true)}</table:table>`
		+ '<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="S.A1:S.B4" table:display-filter-buttons="true"><table:filter><table:filter-condition table:value="X1" table:operator="=" table:field-number="0"><table:filter-set-item table:value="2024-01-15"/><table:filter-set-item table:value="X1"/></table:filter-condition></table:filter></table:database-range></table:database-ranges>';
	const original = await ods(body, "");
	let x = await odsToXlsx(original, parseXml);
	const wb = await readWorkbook(x, parseXml);
	const af = wb.sheets[0]!.autoFilters![0]!;
	// Another column's filter changes; column A's stays as it was.
	x = await saveFilter(x, wb.sheets[0]!, af, { columns: new Map([...af.columns, [2, { values: ["x"], blank: false }]]) }, parseXml, serialize, false, () => false);
	const saved = await saveOds(original, x, parseXml, serialize);
	assert.match(await content(saved), /table:field-number="0"[^>]*>(?=[^]*?table:value="2024-01-15")(?=[^]*?table:value="X1")/);
});

test("an .ods file's checks follow the sheet whose cells use them, whichever sheet LibreOffice wrote as their base", async () => {
	const T = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
	const original = new Uint8Array(readFileSync("tests/fixtures/libreoffice-cond.ods"));
	const checks = async (bytes: Uint8Array, name = "Budget") => ((await readWorkbook(await odsToXlsx(bytes, parseXml), parseXml)).sheets.find((s) => s.name === name)?.validations ?? []).map((v) => [v.formula1, v.ranges[0]!.r1, v.ranges[0]!.c1]);
	const shifted = async (bytes: Uint8Array, sheet: string, axis: "row" | "col") => {
		const shift = { sheet, axis, at: 1, count: 1 };
		return saveOds(bytes, await shiftStructure(await odsToXlsx(bytes, parseXml), shift, parseXml, serialize), parseXml, serialize, shift);
	};
	const list = async (bytes: Uint8Array) => (await checks(bytes)).find((c) => c[0] !== '"Yes,No"');
	assert.deepEqual(await list(original), ["$A$2:$A$4", 2, 6]);
	assert.deepEqual(await list(await shifted(original, "Budget", "row")), ["$A$3:$A$5", 3, 6]);
	assert.deepEqual(await list(await shifted(original, "Budget", "col")), ["$B$2:$B$4", 2, 7]);
	assert.deepEqual(await list(await shifted(original, "Summary", "row")), ["$A$2:$A$4", 2, 6]);
	const deleted = await saveOds(original, await changeSheets(await odsToXlsx(original, parseXml), { kind: "delete", sheet: "Summary" }, parseXml, serialize), parseXml, serialize);
	assert.deepEqual(await checks(deleted), await checks(original));

	// One used on two sheets moves only on the one that changed.
	const cell = (v: number) => num(v).replace("<table:table-cell ", '<table:table-cell table:content-validation-name="val1" ');
	const sheet = (name: string) => `<table:table table:name="${name}"><table:table-row>${num(1)}${cell(1)}</table:table-row><table:table-row>${num(2)}</table:table-row></table:table>`;
	const both = await ods(`<table:content-validations><table:content-validation table:name="val1" table:condition="of:cell-content-is-in-list([.$A$1:.$A$2])" table:base-cell-address="A.B1"/></table:content-validations>${sheet("A")}${sheet("B")}`);
	const moved = await shifted(both, "B", "row");
	assert.deepEqual([await checks(moved, "A"), await checks(moved, "B")], [[["$A$1:$A$2", 1, 2]], [["$A$2:$A$3", 2, 2]]]);
	assert.equal(parseXml(await content(moved)).getElementsByTagNameNS(T, "content-validation").length, 2);
});

test("deleting the column or sheet an .ods chart draws adds no other chart", async () => {
	const original = new Uint8Array(readFileSync("tests/fixtures/libreoffice-pictures-charts.ods"));
	const objects = async (bytes: Uint8Array) => (await content(bytes)).match(/<draw:object /g)?.length ?? 0;
	const wb = await readWorkbook(await odsToXlsx(original, parseXml), parseXml);
	const had = await objects(original);
	assert.ok(had > 1);
	for (const s of wb.sheets) for (let at = 1; at <= Math.min(s.cols, 4); at++) {
		const shift = { sheet: s.name, axis: "col" as const, at, count: -1 };
		const out = await saveOds(original, await shiftStructure(await odsToXlsx(original, parseXml), shift, parseXml, serialize), parseXml, serialize, shift);
		assert.ok(await objects(out) <= had, `${s.name} column ${at}`);
	}
});

test("Shrink to fit goes with a cell's format in an .ods file, and comes off with it", async () => {
	const style = '<style:style style:name="s1" style:family="table-cell"><style:table-cell-properties style:shrink-to-fit="true"/></style:style>';
	const original = await ods(`<table:table table:name="S"><table:table-row>${num(1).replace("<table:table-cell ", '<table:table-cell table:style-name="s1" ')}${num(2)}</table:table-row></table:table>`, style);
	const x = await odsToXlsx(original, parseXml), wb = await readWorkbook(x, parseXml);
	const shrunk = wb.sheets[0]!.cells.get("A1")!.style!;
	assert.equal(wb.styles![shrunk]!.shrink, true);
	const saved = await saveOds(original, await applyEdits(x, [{ sheet: "S", ref: "A1", value: 1, style: 0 }, { sheet: "S", ref: "B1", value: 2, style: shrunk }], parseXml, serialize), parseXml, serialize);
	const now = await readWorkbook(await odsToXlsx(saved, parseXml), parseXml);
	assert.deepEqual(["A1", "B1"].map((r) => !!now.styles![now.sheets[0]!.cells.get(r)!.style ?? 0]!.shrink), [false, true]);
});

test("text and blank conditions in an .ods filter use LibreOffice's own words, both ways, and Ingot's old words still read", async () => {
	const table = `<table:table table:name="S"><table:table-column/>${["Name", "50% off", "a*b", "off"].map((t) => `<table:table-row><table:table-cell office:value-type="string"><text:p>${t}</text:p></table:table-cell></table:table-row>`).join("")}</table:table>`;
	const book = (op: string, value: string) => ods(`${table}<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="S.A1:S.A4" table:display-filter-buttons="true"><table:filter><table:filter-condition table:field-number="0" table:value="${value}" table:operator="${op}"/></table:filter></table:database-range></table:database-ranges>`);
	const columns = async (file: Uint8Array) => (await readWorkbook(await odsToXlsx(file, parseXml), parseXml)).sheets[0]!.autoFilters![0]!.columns.get(1);
	const cases = [
		["contains", "a*b", "equal", "*a~*b*"], ["does-not-contain", "off", "notEqual", "*off*"], ["begins-with", "50", "equal", "50*"], ["does-not-begin-with", "50", "notEqual", "50*"],
		["ends-with", "off", "equal", "*off"], ["does-not-end-with", "a~", "notEqual", "*a~~"], ["!empty", "", "notEqual", " "], ["!=", "a*b", "notEqual", "a~*b"],
	] as const;
	const plain = await ods(table + '<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="S.A1:S.A4" table:display-filter-buttons="true"/></table:database-ranges>');
	for (const [word, value, op, val] of cases) {
		const want = { custom: [{ op, val }], and: true };
		assert.deepEqual(await columns(await book(word, value)), { ...want, and: false }, word);
		const x = await odsToXlsx(plain, parseXml), sheet = (await readWorkbook(x, parseXml)).sheets[0]!;
		const saved = await saveOds(plain, await saveFilter(x, sheet, sheet.autoFilters![0]!, { columns: new Map([[1, want]]) }, parseXml, serialize), parseXml, serialize);
		assert.ok((await content(saved)).includes(`table:value="${value}" table:operator="${word}"/>`), word);
	}
	for (const [old, op, val] of [["!contains", "notEqual", "*x*"], ["begins", "equal", "x*"], ["!begins", "notEqual", "x*"], ["ends", "equal", "*x"], ["!ends", "notEqual", "*x"]] as const) assert.deepEqual(await columns(await book(old, "x")), { custom: [{ op, val }], and: false }, old);
});

test("a filter LibreOffice can't have the wildcards of is refused, and one of many tildes doesn't take long", () => {
	const range = { r1: 1, c1: 1, r2: 5, c2: 1 }, problem = (op: "equal" | "notEqual" | "greaterThan", val: string) => odsFilterProblem({ range, columns: new Map([[1, { custom: [{ op, val }], and: false }]]) });
	for (const val of ["a*b", "a?b", "*", "*a*b*", "?", "~~*b"]) assert.ok(problem("notEqual", val), val);
	for (const val of ["a", "*a*", "a*", "*a", "a~*b", "~~*", "a~", "", " "]) assert.equal(problem("equal", val), null, val);
	assert.equal(problem("greaterThan", "a*b"), null);
	const start = performance.now();
	problem("notEqual", `${"~".repeat(5000)}*x*`);
	assert.ok(performance.now() - start < 500);
});
