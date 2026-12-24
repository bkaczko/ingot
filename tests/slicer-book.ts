// A workbook with a table and a slicer on it, for the unit and e2e tests.
import JSZip from "jszip";
import { toStrict } from "../src/strict";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main", REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/** Table T (Fruit, Qty) on S, filtered to Apple, with a slicer on Fruit. */
export async function tableSlicerBook(): Promise<Uint8Array> {
	const zip = new JSZip();
	const rels = (list: [string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([t, to], i) => `<Relationship Id="rId${i + 1}" Type="${t.startsWith("http") ? t : `${REL}/${t}`}" Target="${to}"/>`).join("")}</Relationships>`;
	zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`);
	zip.file("_rels/.rels", rels([["officeDocument", "xl/workbook.xml"]]));
	zip.file("xl/workbook.xml", `<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Slicer_Fruit">#N/A</definedName></definedNames><extLst><ext uri="{46BE6895-7355-4a93-B00E-2C351335B9C9}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:slicerCaches xmlns:x14="${X14}"><x14:slicerCache r:id="rId2"/></x15:slicerCaches></ext></extLst></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", rels([["worksheet", "worksheets/sheet1.xml"], ["http://schemas.microsoft.com/office/2007/relationships/slicerCache", "slicerCaches/slicerCache1.xml"]]));
	zip.file("xl/worksheets/_rels/sheet1.xml.rels", rels([["table", "../tables/table1.xml"], ["drawing", "../drawings/drawing1.xml"], ["http://schemas.microsoft.com/office/2007/relationships/slicer", "../slicers/slicer1.xml"]]));
	const t = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`;
	const rows = [["Fruit", "Qty"], ["Apple", "1"], ["Pear", "2"], ["Apple", "3"], ["Plum", "4"]];
	const hidden = new Set([3, 5]);
	zip.file("xl/worksheets/sheet1.xml", `<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${rows.map((r, i) => `<row r="${i + 1}"${hidden.has(i + 1) ? ' hidden="1"' : ""}>${t(`A${i + 1}`, r[0]!)}${i ? `<c r="B${i + 1}"><v>${r[1]}</v></c>` : t("B1", r[1]!)}</row>`).join("")}</sheetData><drawing r:id="rId2"/><extLst><ext uri="{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x14:slicerList xmlns:x14="${X14}"><x14:slicer r:id="rId3"/></x14:slicerList></ext></extLst></worksheet>`);
	zip.file("xl/tables/table1.xml", `<table xmlns="${MAIN}" id="7" name="T" displayName="T" ref="A1:B5"><autoFilter ref="A1:B5"><filterColumn colId="0"><filters><filter val="Apple"/></filters></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="Fruit"/><tableColumn id="2" name="Qty"/></tableColumns></table>`);
	zip.file("xl/drawings/drawing1.xml", `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" Requires="sle15"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Fruit"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="Fruit"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="0" name=""/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>This shape represents a table slicer.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
	zip.file("xl/slicers/slicer1.xml", `<slicers xmlns="${X14}"><slicer name="Fruit" cache="Slicer_Fruit" caption="Fruit" columnCount="2" rowHeight="241300"/></slicers>`);
	zip.file("xl/slicerCaches/slicerCache1.xml", `<slicerCacheDefinition xmlns="${X14}" xmlns:x="${MAIN}" name="Slicer_Fruit" sourceName="Fruit"><extLst><x:ext uri="{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:tableSlicerCache tableId="7" column="1"/></x:ext></extLst></slicerCacheDefinition>`);
	return zip.generateAsync({ type: "uint8array" });
}


/** The workbook as Excel's "Strict Open XML Spreadsheet" names its parts. */
export async function strictly(bytes: Uint8Array): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	for (const f of Object.values(zip.files)) if (!f.dir) zip.file(f.name, toStrict(await f.async("string"), f.name.includes("/drawings/")));
	return zip.generateAsync({ type: "uint8array" });
}
