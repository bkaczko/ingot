// Pivot tables made by Ingot, then given what Excel adds to them (a calculated field, a value filter), for the unit
// tests and the files checked in Excel.
import JSZip from "jszip";
import { readFileSync } from "fs";
import { applyEdits } from "../src/xlsx-write";
import type { SerializeXml } from "../src/xlsx-write";
import type { ParseXml } from "../src/xlsx";
import { createPivot } from "../src/pivot-create";
import type { PivotSpec } from "../src/pivot-create";

/** Region, Kind, Year, Amt, Qty on Net Worth (J1:N7) of the budget fixture. */
export async function salesBook(parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const rows: (string | number)[][] = [["Region", "Kind", "Year", "Amt", "Qty"], ["North", "A", 2024, 5, 1], ["South", "B", 2024, 12, 2], ["North", "B", 2025, 8, 3], ["East", "A", 2025, 3, 4], ["South", "A", 2024, 1, 5], ["North", "A", 2025, 2, 6]];
	return applyEdits(readFileSync("tests/fixtures/openpyxl-budget.xlsx"), rows.flatMap((row, i) => row.map((value, j) => ({ sheet: "Net Worth", ref: `${"JKLMN"[j]}${i + 1}`, value }))), parseXml, serialize);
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
