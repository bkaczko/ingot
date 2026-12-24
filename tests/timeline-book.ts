// A workbook with a pivot table and a timeline on it, filtered to March 2024, for the unit and e2e tests. There's no
// Excel-made one among the fixtures: its parts are written as [MS-XLSX] describes them.
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { createPivot } from "../src/pivot-create";
import { pickTimeline } from "../src/pivot-refresh";
import { tableSlicerBook } from "./slicer-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main", XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", TIME = "http://schemas.microsoft.com/office/2011/relationships";

/** Sheet S: When, Fruit and Qty for four days of 2024; Sheet1: Qty by Fruit, with a timeline on When (`both`: two). */
export async function timelineBook(both = false): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await tableSlicerBook());
	const read = (n: string) => zip.file(n)!.async("string");
	const swap = async (n: string, f: (s: string) => string) => { zip.file(n, f(await read(n))); };
	for (const n of ["xl/slicers/slicer1.xml", "xl/slicerCaches/slicerCache1.xml", "xl/drawings/drawing1.xml", "xl/tables/table1.xml", "xl/worksheets/_rels/sheet1.xml.rels"]) zip.remove(n);
	await swap("xl/_rels/workbook.xml.rels", (s) => s.replace(/<Relationship [^>]*slicerCache1[^>]*>/, ""));
	// 15 January, 10 March, 20 March and 5 June 2024.
	const rows: [number, string, number][] = [[45306, "Apple", 1], [45361, "Pear", 2], [45371, "Apple", 3], [45448, "Pear", 4]];
	const t = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
	zip.file("xl/worksheets/sheet1.xml", `<worksheet xmlns="${MAIN}"><sheetData><row r="1">${t("A1", "When")}${t("B1", "Fruit")}${t("C1", "Qty")}</row>${rows.map(([d, f, q], i) => `<row r="${i + 2}"><c r="A${i + 2}"><v>${d}</v></c>${t(`B${i + 2}`, f)}<c r="C${i + 2}"><v>${q}</v></c></row>`).join("")}</sheetData></worksheet>`);
	const made = await createPivot(await zip.generateAsync({ type: "uint8array" }), { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 3 }, rows: [1], cols: [], values: [{ field: 2, fn: "sum" }] }, parseXml, serialize);
	const z = await JSZip.loadAsync(made.bytes);
	const change = async (n: string, f: (s: string) => string) => { z.file(n, f(await z.file(n)!.async("string"))); };
	const wb = await z.file("xl/workbook.xml")!.async("string");
	const tab = new RegExp(`name="${made.sheet}" sheetId="(\\d+)"`).exec(wb)![1]!;
	const names = both ? ["When", "When 1"] : ["When"];
	z.file("xl/timelines/timeline1.xml", `<timelines xmlns="${X15}">${names.map((n) => `<timeline name="${n}" cache="NativeTimeline_When" caption="When" level="2" selectionLevel="2"/>`).join("")}</timelines>`);
	z.file("xl/timelineCaches/timelineCache1.xml", `<timelineCacheDefinition xmlns="${X15}" name="NativeTimeline_When" sourceName="When"><pivotTables><pivotTable tabId="${tab}" name="PivotTable1"/></pivotTables><state minimalRefreshVersion="6" lastRefreshVersion="6" pivotCacheId="1"><bounds startDate="2024-01-01T00:00:00" endDate="2025-01-01T00:00:00"/></state></timelineCacheDefinition>`);
	z.file("xl/drawings/drawing1.xml", `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${names.map((n, i) => `<xdr:twoCellAnchor editAs="absolute"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${i * 9}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${i * 9 + 7}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:tsle="http://schemas.microsoft.com/office/drawing/2012/timeslicer" Requires="tsle"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="${n}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2012/timeslicer"><tsle:timeslicer name="${n}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>`).join("")}</xdr:wsDr>`);
	const link = (id: string, type: string, to: string) => `<Relationship Id="${id}" Type="${type}" Target="${to}"/>`;
	const sheet = Object.keys(z.files).filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).sort().at(-1)!, rels = sheet.replace("worksheets/", "worksheets/_rels/") + ".rels";
	await change(rels, (s) => s.replace("</Relationships>", `${link("rId81", `${REL}/drawing`, "../drawings/drawing1.xml")}${link("rId82", `${TIME}/timeline`, "../timelines/timeline1.xml")}</Relationships>`));
	await change(sheet, (s) => s.replace("</worksheet>", `<drawing xmlns:r="${REL}" r:id="rId81"/><extLst><ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="${X15}"><x15:timelineRefs><x15:timelineRef xmlns:r="${REL}" r:id="rId82"/></x15:timelineRefs></ext></extLst></worksheet>`));
	await change("xl/_rels/workbook.xml.rels", (s) => s.replace("</Relationships>", `${link("rId91", `${TIME}/timelineCache`, "timelineCaches/timelineCache1.xml")}</Relationships>`));
	await change("xl/workbook.xml", (s) => s.replace("</sheets>", `</sheets><definedNames><definedName name="NativeTimeline_When">#N/A</definedName></definedNames>`).replace("</workbook>", `<extLst><ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${X15}"><x15:timelineCacheRefs><x15:timelineCacheRef xmlns:r="${REL}" r:id="rId91"/></x15:timelineCacheRefs></ext></extLst></workbook>`));
	return (await pickTimeline(await z.generateAsync({ type: "uint8array" }), "NativeTimeline_When", "2024-03-01", "2024-03-31", parseXml, serialize)).bytes;
}
