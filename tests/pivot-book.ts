// Pivot tables made by Ingot, then given what Excel adds to them (a calculated field, a value filter), for the unit
// tests and the files checked in Excel.
import JSZip from "jszip";
import { readFileSync } from "fs";
import { applyEdits } from "../src/xlsx-write";
import type { SerializeXml } from "../src/xlsx-write";
import type { ParseXml } from "../src/xlsx";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";

export const SALES_ROWS: (string | number)[][] = [["Region", "Kind", "Year", "Amt", "Qty"], ["North", "A", 2024, 5, 1], ["South", "B", 2024, 12, 2], ["North", "B", 2025, 8, 3], ["East", "A", 2025, 3, 4], ["South", "A", 2024, 1, 5], ["North", "A", 2025, 2, 6]];

/** Region, Kind, Year, Amt, Qty on Net Worth (J1:N7) of the budget fixture. */
export async function salesBook(parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), SALES_ROWS.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKLMN"[j]}${i + 1}`, value }))), parseXml, serialize);
}
export const SALES = { r1: 1, c1: 10, r2: 7, c2: 14 };

export async function salesPivot(spec: Omit<PivotSpec, "sheet" | "rect">, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; sheet: string }> {
	return createPivot(await salesBook(parseXml, serialize), { sheet: "Net Worth", rect: SALES, ...spec }, parseXml, serialize);
}

const DEF = "xl/pivotTables/pivotTable1.xml", CACHE = "xl/pivotCache/pivotCacheDefinition1.xml";
async function patch(bytes: Uint8Array, fn: (def: string, cache: string) => [string, string]): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	const [def, cache] = fn(await zip.file(DEF)!.async("string"), await zip.file(CACHE)!.async("string"));
	zip.file(DEF, def);
	zip.file(CACHE, cache);
	return zip.generateAsync({ type: "uint8array" });
}
const bump = (xml: string, tag: string, by = 1) => xml.replace(new RegExp(`<${tag} count="(\\d+)"`), (_, n: string) => `<${tag} count="${Number(n) + by}"`);

/**
 * Adds a calculated field to a pivot table Ingot made with its values across (two or more, no column field), as Excel
 * saves one: a cache field with its formula, a field with no items, and a value of its sum in a column of its own.
 */
export async function withCalcField(bytes: Uint8Array, name: string, formula: string, header: { sheet: string; ref: string }, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/'/g, "&apos;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
	const out = await patch(bytes, (def, cache) => {
		const fld = Number(/<cacheFields count="(\d+)"/.exec(cache)![1]);
		cache = bump(cache, "cacheFields").replace("</cacheFields>", `<cacheField name="${esc(name)}" numFmtId="0" formula="${esc(formula)}" databaseField="0"/></cacheFields>`);
		const values = Number(/<dataFields count="(\d+)"/.exec(def)![1]);
		def = bump(def, "pivotFields").replace("</pivotFields>", `<pivotField dataField="1" dragToRow="0" dragToCol="0" dragToPage="0" showAll="0" defaultSubtotal="0"/></pivotFields>`);
		def = bump(def, "colItems").replace("</colItems>", `<i i="${values}"><x v="${values}"/></i></colItems>`);
		def = bump(def, "dataFields").replace("</dataFields>", `<dataField name="Sum of ${esc(name)}" fld="${fld}" baseField="0" baseItem="0"/></dataFields>`);
		def = def.replace(/(<location ref="[A-Z]+\d+:)([A-Z]+)/, (_, a: string, col: string) => `${a}${String.fromCharCode(col.charCodeAt(0) + 1)}`);
		return [def, cache];
	});
	return applyEdits(out, [{ sheet: header.sheet, ref: header.ref, value: `Sum of ${name}` }], parseXml, serialize);
}

/** Adds a filter (Excel's <filter> element, without its id) to a pivot table Ingot made. */
export async function withFilter(bytes: Uint8Array, filter: string): Promise<Uint8Array> {
	return patch(bytes, (def, cache) => [def.replace("</pivotTableDefinition>", `<filters count="1">${filter.replace("<filter ", `<filter id="1" evalOrder="-1" `)}</filters></pivotTableDefinition>`), cache]);
}

/** A value filter's or top-10 filter's XML, as Excel saves it. */
export const valueFilterXml = (fld: number, type: string, measure: number, inner: string) =>
	`<filter fld="${fld}" type="${type}" iMeasureFld="${measure}"><autoFilter ref="A1"><filterColumn colId="0">${inner}</filterColumn></autoFilter></filter>`;

/** The sales' pivot table by region (East 3, North 15, South 13), with its regions grouped by hand as Excel saves them, in
 *  a field that isn't in the table yet: Coast (East and South), and North by itself. */
export async function pickedGroups(parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; sheet: string; group: string }> {
	const { bytes, sheet } = await salesPivot({ rows: [0], cols: [], values: [{ field: 3, fn: "sum" }] }, parseXml, serialize), zip = await JSZip.loadAsync(bytes);
	const CACHE = "xl/pivotCache/pivotCacheDefinition1.xml", DEF = "xl/pivotTables/pivotTable1.xml";
	const cache = await zip.file(CACHE)!.async("string"), def = await zip.file(DEF)!.async("string");
	const items = [.../<cacheField name="Region"[\s\S]*?<\/cacheField>/.exec(cache)![0].matchAll(/<s v="(\w+)"/g)].map((m) => m[1]!);
	const group = `<cacheField name="Region2" numFmtId="0" databaseField="0"><fieldGroup base="0"><discretePr count="${items.length}">${items.map((v) => `<x v="${v === "North" ? 0 : 1}"/>`).join("")}</discretePr><groupItems count="2"><s v="North"/><s v="Coast"/></groupItems></fieldGroup></cacheField>`;
	zip.file(CACHE, cache.replace(/(<cacheField name="Region"[\s\S]*?<\/sharedItems>)/, '$1<fieldGroup par="5"/>').replace("</cacheFields>", `${group}</cacheFields>`).replace('<cacheFields count="5">', '<cacheFields count="6">'));
	zip.file(DEF, def.replace("</pivotFields>", '<pivotField showAll="0" defaultSubtotal="0"/></pivotFields>').replace('<pivotFields count="5">', '<pivotFields count="6">'));
	return { bytes: await zip.generateAsync({ type: "uint8array" }), sheet, group };
}

/** The sales by region and kind (Amt and Qty), with three rules kept with the pivot table as Excel saves them: yellow for
 *  all of Sum of Amt, green for Sum of Qty by region, and red text for East's kinds. `only`: the cells they're on in the
 *  sheet, instead of their own. */
export async function ruledPivot(parseXml: ParseXml, serialize: SerializeXml, only?: string, more: Partial<PivotSpec> = {}): Promise<{ bytes: Uint8Array; sheet: string }> {
	const { bytes, sheet, path } = await createPivot(await salesBook(parseXml, serialize), { sheet: "Net Worth", rect: SALES, rows: [0, 1], cols: [], values: [{ field: 3, fn: "sum" }, { field: 4, fn: "sum" }], ...more }, parseXml, serialize), zip = await JSZip.loadAsync(bytes);
	const value = (d: number) => `<reference field="4294967294" count="1" selected="0"><x v="${d}"/></reference>`, ref = (f: number, x = "") => `<reference field="${f}" count="${x ? 1 : 0}"${x ? ` selected="0">${x}</reference>` : ' selected="0"/>'}`;
	const area = (...refs: string[]) => `<pivotArea collapsedLevelsAreSubtotals="1" fieldPosition="0"><references count="${refs.length}">${refs.join("")}</references></pivotArea>`;
	const RULES = [["data", area(value(0)).replace("<pivotArea ", '<pivotArea outline="0" ')], ["field", area(value(1), ref(0))], ["selection", area(value(0), ref(0, "<x v=\"0\"/>"), ref(1))]];
	const def = await zip.file(path)!.async("string");
	zip.file(path, def.replace("</dataFields>", `</dataFields><conditionalFormats count="3">${RULES.map(([scope, a], i) => `<conditionalFormat scope="${scope!}" priority="${i + 1}"><pivotAreas count="1">${a!}</pivotAreas></conditionalFormat>`).join("")}</conditionalFormats>`));
	const styles = await zip.file("xl/styles.xml")!.async("string"), dxfs = ['<fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill>', '<fill><patternFill><bgColor rgb="FF92D050"/></patternFill></fill>', '<font><color rgb="FFFF0000"/></font>'].map((x) => `<dxf>${x}</dxf>`).join("");
	const had = Number(/<dxfs count="(\d+)"/.exec(styles)?.[1] ?? 0);
	zip.file("xl/styles.xml", /<dxfs[^>]*\/>/.test(styles) ? styles.replace(/<dxfs[^>]*\/>/, `<dxfs count="3">${dxfs}</dxfs>`) : /<dxfs/.test(styles) ? styles.replace(/<dxfs count="\d+"/, `<dxfs count="${had + 3}"`).replace("</dxfs>", `${dxfs}</dxfs>`) : styles.replace("</cellStyles>", `</cellStyles><dxfs count="3">${dxfs}</dxfs>`));
	const rels = await zip.file("xl/_rels/workbook.xml.rels")!.async("string"), wb = await zip.file("xl/workbook.xml")!.async("string");
	const tag = [...wb.matchAll(/<sheet [^>]*>/g)].map((m) => m[0]).find((t) => t.includes(`name="${sheet}"`))!, id = /r:id="([^"]*)"/.exec(tag)![1]!;
	const target = [...rels.matchAll(/<Relationship [^>]*>/g)].map((m) => m[0]).find((t) => t.includes(`Id="${id}"`))!, part = `xl/${/Target="(?:\/xl\/)?([^"]*)"/.exec(target)![1]!}`;
	const at = ["B5:B13", "C5 C7 C10", "B6"], blocks = at.map((sqref, i) => `<conditionalFormatting pivot="1" sqref="${only ?? sqref}"><cfRule type="cellIs" dxfId="${had + i}" priority="${i + 1}" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>`).join("");
	zip.file(part, (await zip.file(part)!.async("string")).replace("</sheetData>", `</sheetData>${blocks}`));
	return { bytes: await zip.generateAsync({ type: "uint8array" }), sheet };
}

/** The book with its pivot table's data in another workbook, as Excel saves one, with a copy of the data in the file. */
export async function movedAway(data: Uint8Array, rows: (string | number)[][], from: string, parseXml: (s: string) => Document): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data), path = Object.keys(zip.files).find((n) => /pivotCacheDefinition\d+\.xml$/.test(n))!, xml = await zip.file(path)!.async("string"), records = path.replace("Definition", "Records");
	const lists = Array.from(parseXml(xml).getElementsByTagNameNS("*", "sharedItems")).map((l) => Array.from(l.childNodes).map((e) => (e as Element).getAttribute("v")));
	const of = (v: string | number, f: number) => (lists[f]!.length ? `<x v="${lists[f]!.indexOf(String(v))}"/>` : typeof v === "number" ? `<n v="${v}"/>` : `<s v="${v}"/>`);
	zip.file(path, xml.replace(/ saveData="0"| refreshOnLoad="1"/g, "").replace("<pivotCacheDefinition ", '<pivotCacheDefinition r:id="rId1" ').replace(/<worksheetSource[^>]*>/, `<worksheetSource ref="A1:E${rows.length + 1}" sheet="Sales" r:id="rId2"/>`));
	const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file(path.replace(/([^/]+)$/, "_rels/$1.rels"), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${REL}/externalLinkPath" Target="${from}" TargetMode="External"/><Relationship Id="rId1" Type="${REL}/pivotCacheRecords" Target="${records.split("/").pop()}"/></Relationships>`);
	zip.file(records, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${rows.length}">${rows.map((r) => `<r>${r.map(of).join("")}</r>`).join("")}</pivotCacheRecords>`);
	zip.file("[Content_Types].xml", (await zip.file("[Content_Types].xml")!.async("string")).replace("</Types>", `<Override PartName="/${records}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/></Types>`));
	return zip.generateAsync({ type: "uint8array" });
}
