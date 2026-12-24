// Small workbooks written out by hand, for tests that need a part no fixture has.
import JSZip from "jszip";

export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const NS = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"`;
type Rel = [id: string, type: string, target: string];

const relsXml = (list: Rel[]) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join("")}</Relationships>`;

/** A workbook from each sheet's XML, with more in its workbook part, relationships by part, and other parts. */
export async function smallBook(sheets: Record<string, string>, more: { wb?: string; wbRels?: Rel[]; rels?: Record<string, Rel[]>; parts?: Record<string, string>; types?: string } = {}): Promise<Uint8Array> {
	const zip = new JSZip(), names = Object.keys(sheets);
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${more.types ?? ""}</Types>`);
	zip.file("_rels/.rels", relsXml([["r1", "officeDocument", "xl/workbook.xml"]]));
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${NS}><sheets>${names.map((n, i) => `<sheet name="${n}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("")}</sheets>${more.wb ?? ""}</workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", relsXml([...names.map((_, i): Rel => [`rId${i + 1}`, "worksheet", `worksheets/sheet${i + 1}.xml`]), ...(more.wbRels ?? [])]));
	names.forEach((n, i) => zip.file(`xl/worksheets/sheet${i + 1}.xml`, `<?xml version="1.0"?><worksheet ${NS}>${sheets[n]}</worksheet>`));
	for (const [path, list] of Object.entries(more.rels ?? {})) zip.file(path, relsXml(list));
	for (const [path, xml] of Object.entries(more.parts ?? {})) zip.file(path, xml);
	return zip.generateAsync({ type: "uint8array" });
}

/** A sheet's rows, by number: each cell is a value, or [formula, saved result]. */
export function rowsXml(rows: Record<number, Record<string, string | number | [formula: string, value: number]>>, attrs: Record<number, string> = {}): string {
	return `<sheetData>${Object.entries(rows).map(([r, cells]) => `<row r="${r}"${attrs[Number(r)] ?? ""}>${Object.entries(cells).map(([col, v]) => (Array.isArray(v) ? `<c r="${col}${r}"><f>${v[0]}</f><v>${v[1]}</v></c>` : typeof v === "string" ? `<c r="${col}${r}" t="inlineStr"><is><t>${v}</t></is></c>` : `<c r="${col}${r}"><v>${v}</v></c>`)).join("")}</row>`).join("")}</sheetData>`;
}

/** A calculation chain and what names it, for smallBook. */
export const chain = (cells: string) => ({
	wbRels: [["rId9", "calcChain", "calcChain.xml"]] as Rel[],
	parts: { "xl/calcChain.xml": `<calcChain ${NS}>${cells}</calcChain>` },
	types: '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>',
});

/** The table Sales as sheet 1's, for smallBook (the sheet's XML needs TABLE_PART). */
export const TABLE_PART = '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>';
export const salesTable = (ref: string, cols: string[], calculated: Record<string, string> = {}) => ({
	rels: { "xl/worksheets/_rels/sheet1.xml.rels": [["rId1", "table", "../tables/table1.xml"]] as Rel[] },
	parts: { "xl/tables/table1.xml": `<table ${NS} id="1" name="Sales" displayName="Sales" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns count="${cols.length}">${cols.map((n, i) => `<tableColumn id="${i + 1}" name="${n}">${calculated[n] ? `<calculatedColumnFormula>${calculated[n]}</calculatedColumnFormula>` : ""}</tableColumn>`).join("")}</tableColumns></table>` },
});

/** Sheet S with everything that keeps a reference to A5 outside a formula: a data bar's end, a scenario, a text box, a
 *  form control (and its old drawing), and a filtered chart's whole range. */
export const linkedBook = () => smallBook({
	S: `${rowsXml({ 1: { A: 1 }, 2: { A: 2 }, 3: { A: 3 }, 4: { A: 4 }, 5: { A: 5 } })}<scenarios current="0"><scenario name="x" count="1"><inputCells r="A5" val="9"/></scenario></scenarios><conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="num" val="0"/><cfvo type="formula" val="S!$A$5"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting><drawing r:id="rId1"/><legacyDrawing r:id="rId3"/>`,
	T: "<sheetData/>",
}, {
	rels: {
		"xl/worksheets/_rels/sheet1.xml.rels": [["rId1", "drawing", "../drawings/drawing1.xml"], ["rId2", "ctrlProp", "../ctrlProps/ctrlProp1.xml"], ["rId3", "vmlDrawing", "../drawings/vmlDrawing1.vml"]],
		"xl/drawings/_rels/drawing1.xml.rels": [["rId1", "chart", "../charts/chart1.xml"]],
	},
	parts: {
		"xl/drawings/drawing1.xml": '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:row>1</xdr:row></xdr:to><xdr:sp macro="" textlink="S!$A$5"/><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
		"xl/drawings/vmlDrawing1.vml": '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="s1"><x:ClientData ObjectType="Checkbox"><x:FmlaLink>S!$A$5</x:FmlaLink></x:ClientData></v:shape></xml>',
		"xl/ctrlProps/ctrlProp1.xml": '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" objectType="CheckBox" fmlaLink="S!$A$5"/>',
		"xl/charts/chart1.xml": '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:val><c:numRef><c:extLst><c:ext><c15:fullRef><c15:sqref>S!$A$1:$A$5</c15:sqref></c15:fullRef></c:ext></c:extLst><c:f>S!$A$1:$A$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
	},
});

/** What each of linkedBook's references to A5 says, in the parts of one copy of S (`n` is 1 for S itself). */
export async function linkedRefs(bytes: Uint8Array, n = 1, sheet = 1): Promise<Record<string, string | undefined>> {
	const zip = await JSZip.loadAsync(bytes);
	const find = async (path: string, re: RegExp) => re.exec((await zip.file(path)?.async("string")) ?? "")?.[1]?.replace(/&apos;/g, "'");
	const s = `xl/worksheets/sheet${sheet}.xml`;
	return {
		bar: await find(s, /type="formula" val="([^"]*)"/),
		scenario: await find(s, /inputCells r="([^"]*)"/),
		textBox: await find(`xl/drawings/drawing${n}.xml`, /textlink="([^"]*)"/),
		control: await find(`xl/ctrlProps/ctrlProp${n}.xml`, /fmlaLink="([^"]*)"/),
		vml: await find(`xl/drawings/vmlDrawing${n}.vml`, /<x:FmlaLink>([^<]*)/),
		chart: await find(`xl/charts/chart${n}.xml`, /<c15:sqref>([^<]*)/),
	};
}
