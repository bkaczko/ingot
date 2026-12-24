import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { insertChart } from "../src/chart-insert";
import { odsToXlsx } from "../src/ods";
import { copyDrawings } from "../src/ods-drawings";
import { OdsSaveError, saveOds } from "../src/ods-write";
import { duplicateSheet } from "../src/sheet-copy";
import { changeSheets } from "../src/sheets";
import { readWorkbook } from "../src/xlsx";
import type { Workbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const copy = (bytes: Uint8Array) => odsToXlsx(bytes, parseXml);
const save = (from: Uint8Array, edited: Uint8Array) => saveOds(from, edited, parseXml, serialize);
const read = async (xlsx: Uint8Array) => readWorkbook(xlsx, parseXml);
const part = async (bytes: Uint8Array, name = "content.xml") => (await JSZip.loadAsync(bytes)).file(name)!.async("string");
const addSheet = (x: Uint8Array, name: string, after: string, p: typeof parseXml, z: typeof serialize) => changeSheets(x, { kind: "add", name, after }, p, z);
const deleteSheet = (x: Uint8Array, sheet: string, p: typeof parseXml, z: typeof serialize) => changeSheets(x, { kind: "delete", sheet }, p, z);
const moveSheet = (x: Uint8Array, sheet: string, to: number, p: typeof parseXml, z: typeof serialize) => changeSheets(x, { kind: "move", sheet, to }, p, z);
const renameSheet = (x: Uint8Array, sheet: string, name: string, p: typeof parseXml, z: typeof serialize) => changeSheets(x, { kind: "rename", sheet, name }, p, z);
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:xlink="http://www.w3.org/1999/xlink" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2" xmlns:dc="http://purl.org/dc/elements/1.1/"';

async function ods(body: string): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles/><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`);
	zip.file("settings.xml", '<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:ooo="http://openoffice.org/2004/office"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item-map-named config:name="Tables"><config:config-item-map-entry config:name="Data"><config:config-item config:name="VerticalSplitMode" config:type="short">2</config:config-item><config:config-item config:name="VerticalSplitPosition" config:type="int">1</config:config-item></config:config-item-map-entry></config:config-item-map-named><config:config-item config:name="ActiveTable" config:type="string">Data</config:config-item></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>');
	zip.file("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}
const num = (v: number, more = "") => `<table:table-cell office:value-type="float" office:value="${v}"${more}><text:p>${v}</text:p></table:table-cell>`;
const row = (...cells: string[]) => `<table:table-row>${cells.join("")}</table:table-row>`;

/** What a sheet holds, its own name taken out of what it says. */
const holds = (wb: Workbook, name: string) => {
	const i = wb.sheets.findIndex((s) => s.name === name), s = wb.sheets[i]!;
	const own = (x: unknown) => JSON.stringify(x ?? null).split(name).join("@").replace(/'@'/g, "@");
	return {
		cells: [...s.cells].map(([r, c]) => [r, c.value, own(c.formula)]), frozen: s.frozen ?? null, merges: s.merges ?? [], widths: [...s.widths ?? []], filters: own(s.autoFilters?.map((f) => [f.range, [...f.columns]])),
		rules: own(s.conditions?.map((b) => [b.ranges, b.rules.map(({ priority: _p, dxf: _d, ...r }) => r)])), checks: own(s.validations), sparks: own(s.sparklines), names: own(wb.names.filter((n) => n.scope === i).map((n) => [n.name, n.formula]).sort()),
	};
};

/** Duplicates a sheet, saves, and checks the copy is the sheet again, and that a second edit on it stays on it. */
async function twice(file: Uint8Array, sheet: string): Promise<Uint8Array> {
	const { bytes: edited, name } = await duplicateSheet(await copy(file), sheet, parseXml, serialize);
	const saved = await save(file, edited), back = await copy(saved), a = await read(edited), b = await read(back);
	assert.deepEqual(b.sheets.map((s) => s.name), a.sheets.map((s) => s.name));
	for (const s of a.sheets) assert.deepEqual(holds(b, s.name), holds(a, s.name), s.name);
	assert.equal(await save(saved, back), saved);
	const again = await read(await copy(await save(saved, await applyEdits(back, [{ sheet: name, ref: "A1", value: "new words" }], parseXml, serialize))));
	assert.equal(again.sheets.find((s) => s.name === name)!.cells.get("A1")!.value, "new words");
	assert.deepEqual(holds(again, sheet).cells, holds(b, sheet).cells);
	return saved;
}

const RICH = `<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-in-list([$Data.$B$1:.$B$2])" table:base-cell-address="Data.A3"/></table:content-validations>`
	+ `<table:table table:name="Data" table:print-ranges="Data.A1:Data.B2"><table:table-column table:number-columns-repeated="3"/>${row(num(1), num(2), '<table:table-cell office:value-type="float" office:value="3" table:formula="of:=SUM([.A1:.B1])+[$Data.A1]+[$Other.A1]"/>')}${row(num(4), num(5))}${row(num(6, ' table:content-validation-name="v"'), '<table:table-cell><draw:control draw:control="c1" draw:id="s1" xml:id="s1"/></table:table-cell>')}`
	+ `<table:named-expressions><table:named-range table:name="Mine" table:base-cell-address="$Data.$A$1" table:cell-range-address="$Data.$A$1:.$A$2"/></table:named-expressions>`
	+ `<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Data.A1:Data.A3"><calcext:condition calcext:apply-style-name="Default" calcext:value="&gt;[$Data.$B$1]" calcext:base-cell-address="Data.A1"/></calcext:conditional-format></calcext:conditional-formats>`
	+ `<calcext:sparkline-groups><calcext:sparkline-group calcext:id="{1A2B3C4D-0000-0000-0000-000000000001}" calcext:type="line" calcext:color-series="#376092"><calcext:sparklines><calcext:sparkline calcext:cell-address="Data.D1" calcext:data-range="Data.A1:Data.C1"/></calcext:sparklines></calcext:sparkline-group></calcext:sparkline-groups></table:table>`
	+ `<table:table table:name="Other"><table:table-column/>${row(num(9), '<table:table-cell office:value-type="float" office:value="1" table:formula="of:=[$Data.A1]"/>')}</table:table>`
	+ `<table:database-ranges><table:database-range table:name="__Anonymous_Sheet_DB__0" table:target-range-address="Data.A1:Data.B3" table:display-filter-buttons="true"/></table:database-ranges>`
	+ `<table:data-pilot-tables><table:data-pilot-table table:name="DataPilot1" table:target-range-address="Data.F1:Data.G4" table:buttons="Data.F1"><table:source-cell-range table:cell-range-address="Data.A1:Data.B3"/></table:data-pilot-table></table:data-pilot-tables>`;

test("a sheet duplicated, with what's its own and what it says of itself about the copy", async () => {
	const saved = await twice(await ods(RICH), "Data"), xml = await part(saved);
	assert.match(xml, /<table:table table:name="Data \(2\)" table:print-ranges="'Data \(2\)'\.A1:'Data \(2\)'\.B2"/);
	assert.match(xml, /table:formula="of:=SUM\(\[\.A1:\.B1\]\)\+\[\$'Data \(2\)'\.A1\]\+\[\$Other\.A1\]"/);
	assert.match(xml, /table:condition="of:cell-content-is-in-list\(\[\$'Data \(2\)'\.\$B\$1:\.\$B\$2\]\)" table:base-cell-address="'Data \(2\)'\.A3"/);
	assert.match(xml, /table:name="__Anonymous_Sheet_DB__1" table:target-range-address="'Data \(2\)'\.A1:'Data \(2\)'\.B3"/);
	assert.match(xml, /table:name="DataPilot2" table:target-range-address="'Data \(2\)'\.F1:'Data \(2\)'\.G4" table:buttons="'Data \(2\)'\.F1"><table:source-cell-range table:cell-range-address="Data\.A1:Data\.B3"/);
	assert.match(xml, /draw:id="s1-2" xml:id="s1-2"/);
	assert.match(xml, /calcext:cell-address="'Data \(2\)'\.D1" calcext:data-range="'Data \(2\)'\.A1:'Data \(2\)'\.C1"/);
	assert.equal(new Set([...xml.matchAll(/sparkline-group calcext:id="([^"]+)"/g)].map((m) => m[1])).size, 2);
	assert.match(await part(saved, "settings.xml"), /config:name="Data \(2\)"/);
	// The copy of a copy.
	await twice(saved, "Data (2)");
});

test("a duplicated sheet's charts are its own and draw its cells", async () => {
	const file = await ods(`<table:table table:name="Data"><table:table-column table:number-columns-repeated="2"/>${[1, 2, 3].map((n) => row(num(n), num(n * 2))).join("")}</table:table><table:table table:name="Last"><table:table-column table:number-columns-repeated="2"/>${[1, 2, 3].map((n) => row(num(n), num(n * 2))).join("")}</table:table>`);
	const chart = async (f: Uint8Array, s: string) => { const x = await copy(f); return save(f, (await insertChart(x, s, `${s}!A1:B3`, "column", "T", await read(x), parseXml, serialize)).bytes); };
	const both = await chart(await chart(file, "Data"), "Last");
	const saved = await twice(both, "Data"), zip = await JSZip.loadAsync(saved);
	assert.deepEqual((await copyDrawings(await JSZip.loadAsync(await copy(saved)), parseXml)).map((l) => l.length), [1, 1, 1]);
	assert.match(await zip.file("Object 3/content.xml")!.async("string"), /'Data \(2\)'\.\$B/);
	assert.match(await zip.file("META-INF/manifest.xml")!.async("string"), /full-path="Object 3\/content\.xml"/);
	assert.match(await part(saved), /notify-on-update-of-ranges="'Data \(2\)'/);
});

test("LibreOffice's own files with a sheet duplicated", async () => {
	for (const f of ["libreoffice-cond.ods", "libreoffice-props.ods", "libreoffice-pictures-charts.ods"]) {
		const file = new Uint8Array(readFileSync(`tests/fixtures/${f}`));
		for (const s of (await read(await copy(file))).sheets) await twice(file, s.name);
	}
});

test("a blank sheet added with a copy's name is a blank sheet", async () => {
	const file = await ods(RICH), saved = await save(file, await addSheet(await copy(file), "Data (2)", "Data", parseXml, serialize));
	const wb = await read(await copy(saved));
	assert.deepEqual(wb.sheets.map((s) => [s.name, s.cells.size]), [["Data", 6], ["Data (2)", 0], ["Other", 2]]);
});

test("a renamed or deleted sheet's sparklines, scenarios, labels and consolidation follow", async () => {
	const more = `<table:label-ranges><table:label-range table:label-cell-range-address="Data.A1:Data.B1" table:data-cell-range-address="Data.A2:Data.B2" table:orientation="column"/></table:label-ranges>`;
	const tail = `<table:consolidation table:function="sum" table:source-cell-range-addresses="Data.A1:Data.B1 Other.A1:Other.B1" table:target-cell-address="Other.D1"/>`;
	const file = await ods(RICH.replace("</table:content-validations>", `</table:content-validations>${more}`) + tail);
	const renamed = await save(file, await renameSheet(await copy(file), "Data", "Data 2027", parseXml, serialize)), xml = await part(renamed);
	assert.doesNotMatch(xml, /"Data\.|\$Data\.| Data\./);
	assert.match(xml, /calcext:cell-address="'Data 2027'\.D1" calcext:data-range="'Data 2027'\.A1:'Data 2027'\.C1"/);
	assert.match(xml, /label-cell-range-address="'Data 2027'\.A1:'Data 2027'\.B1"/);
	assert.match(xml, /source-cell-range-addresses="'Data 2027'\.A1:'Data 2027'\.B1 Other\.A1:Other\.B1"/);
	const nopivot = await ods(RICH.replace("</table:content-validations>", `</table:content-validations>${more}`).replace(/<table:data-pilot-tables>.*<\/table:data-pilot-tables>/, "") + tail);
	const gone = await part(await save(nopivot, await deleteSheet(await copy(nopivot), "Data", parseXml, serialize)));
	assert.doesNotMatch(gone, /label-range|sparkline|Data\./);
	assert.match(gone, /source-cell-range-addresses="Other\.A1:Other\.B1"/);
});

const SCENARIOS = ["Base", "Best", "Worst", "After"].map((n) => `<table:table table:name="${n}">${/st$/.test(n) ? `<table:scenario table:is-active="false" table:scenario-ranges="${n}.A1:${n}.A1"/>` : ""}<table:table-column/>${row(num(n.length))}</table:table>`).join("");
const order = async (f: Uint8Array) => (await read(await copy(f))).sheets.map((s) => s.name);

test("a sheet's scenarios stay with it", async () => {
	const file = await ods(SCENARIOS), x = await copy(file);
	assert.deepEqual(await order(file), ["Base", "Best", "Worst", "After"]);
	assert.deepEqual(await order(await save(file, await addSheet(x, "New", "Base", parseXml, serialize))), ["Base", "Best", "Worst", "New", "After"]);
	assert.deepEqual(await order(await save(file, await moveSheet(x, "Base", 3, parseXml, serialize))), ["After", "Base", "Best", "Worst"]);
	assert.deepEqual(await order(await save(file, await deleteSheet(x, "Base", parseXml, serialize))), ["After"]);
	const renamed = await save(file, await renameSheet(x, "Best", "Good one", parseXml, serialize));
	assert.match(await part(renamed), /scenario-ranges="'Good one'\.A1:'Good one'\.A1"/);
	assert.deepEqual(await order(await save(file, (await duplicateSheet(x, "Base", parseXml, serialize)).bytes)), ["Base", "Best", "Worst", "Base (2)", "After"]);
	for (const edited of [(await duplicateSheet(x, "Best", parseXml, serialize)).bytes, await moveSheet(x, "Best", 3, parseXml, serialize)]) {
		await assert.rejects(save(file, edited), (e: Error) => e instanceof OdsSaveError && /scenario/.test(e.message));
	}
});

test("LibreOffice's record of changes goes on naming the right sheets", async () => {
	const change = (id: number, t: number) => `<table:cell-content-change table:id="ct${id}"><table:cell-address table:column="0" table:row="0" table:table="${t}"/><office:change-info><dc:creator>x</dc:creator><dc:date>2026-01-01T00:00:00</dc:date></office:change-info><table:previous><table:change-track-table-cell/></table:previous></table:cell-content-change>`;
	const file = await ods(`<table:tracked-changes table:track-changes="false">${change(1, 0)}${change(2, 1)}</table:tracked-changes><table:table table:name="A"><table:table-column/>${row(num(1))}</table:table><table:table table:name="B"><table:table-column/>${row(num(2))}</table:table>`);
	const at = async (f: Uint8Array) => [...(await part(f)).matchAll(/table:id="(ct\d)"><table:cell-address[^>]*table:table="(\d)"/g)].map((m) => `${m[1]}:${m[2]}`).join(" ");
	const x = await copy(file);
	assert.equal(await at(await save(file, (await duplicateSheet(x, "A", parseXml, serialize)).bytes)), "ct1:0 ct2:2");
	assert.equal(await at(await save(file, await moveSheet(x, "A", 1, parseXml, serialize))), "ct1:1 ct2:0");
	assert.equal(await at(await save(file, await deleteSheet(x, "A", parseXml, serialize))), "ct2:0");
});
