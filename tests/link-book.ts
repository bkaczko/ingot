// Two workbooks for Update links: A's Report sheet links to B's Data sheet ([1]Data!B2, [1]!Rate), with the values Excel
// last kept of B in A's external link part. B has since changed: B2 is 11, not 10; Rate (E1) is 2, not 0.5; C5 is "new";
// and B6's SUM, saved as 61, was 60. Both are complete enough for Excel to open.
import JSZip from "jszip";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const STYLES = `${DECL}<styleSheet xmlns="${MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>`
	+ '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
	+ '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
	+ '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
	+ '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
	+ '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

function book(sheet: string, rows: string, extra: { workbook?: string; types?: string; rels?: string; parts?: Record<string, string> } = {}): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
		+ '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
		+ '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
		+ '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
		+ '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
		+ `${extra.types ?? ""}</Types>`);
	zip.file("_rels/.rels", `${DECL}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="${sheet}" sheetId="1" r:id="rId1"/></sheets>${extra.workbook ?? ""}<calcPr calcId="191029"/></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `${DECL}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/>`
		+ `<Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/>${extra.rels ?? ""}</Relationships>`);
	zip.file("xl/worksheets/sheet1.xml", `${DECL}<worksheet xmlns="${MAIN}" xmlns:r="${REL}"><sheetData>${rows}</sheetData></worksheet>`);
	zip.file("xl/styles.xml", STYLES);
	for (const [name, xml] of Object.entries(extra.parts ?? {})) zip.file(name, xml);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}

/** Book B, as it is now. */
export function linkedBook(): Promise<Uint8Array> {
	const n = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`;
	return book("Data", `<row r="1">${n("E1", 2)}</row><row r="2">${n("B2", 11)}</row><row r="3">${n("B3", 20)}</row><row r="4">${n("B4", 30)}</row>`
		+ '<row r="5"><c r="C5" t="inlineStr"><is><t>new</t></is></c></row><row r="6"><c r="B6"><f>SUM(B2:B4)</f><v>61</v></c></row>',
	{ workbook: '<definedNames><definedName name="Rate">Data!$E$1</definedName></definedNames>' });
}

/** Book A, linking to B at `target` (as Excel saves it: "LinkBookB.xlsx", "../Data/B.xlsx"). */
export function linkingBook(target: string): Promise<Uint8Array> {
	const f = (ref: string, formula: string, v: number) => `<c r="${ref}"><f>${formula.replace(/&/g, "&amp;")}</f><v>${v}</v></c>`;
	const rows = [
		f("A1", "[1]Data!$B$2", 10), f("A2", "SUM([1]Data!$B$2:$B$4)", 60), f("A3", "[1]!Rate*2", 1),
		f("A4", "[1]Data!$C$5", 0), f("A5", "[1]Data!$B$6", 60), f("A6", "A2*2", 120),
	].map((c, i) => `<row r="${i + 1}">${c}</row>`).join("");
	const link = `${DECL}<externalLink xmlns="${MAIN}"><externalBook xmlns:r="${REL}" r:id="rId1"><sheetNames><sheetName val="Data"/></sheetNames>`
		+ '<definedNames><definedName name="Rate" refersTo="=Data!$E$1"/></definedNames><sheetDataSet><sheetData sheetId="0">'
		+ '<row r="1"><cell r="E1"><v>0.5</v></cell></row><row r="2"><cell r="B2"><v>10</v></cell></row><row r="3"><cell r="B3"><v>20</v></cell></row>'
		+ '<row r="4"><cell r="B4"><v>30</v></cell></row><row r="6"><cell r="B6"><v>60</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>';
	return book("Report", rows, {
		workbook: '<externalReferences><externalReference r:id="rId3"/></externalReferences>',
		types: '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>',
		rels: `<Relationship Id="rId3" Type="${REL}/externalLink" Target="externalLinks/externalLink1.xml"/>`,
		parts: {
			"xl/externalLinks/externalLink1.xml": link,
			"xl/externalLinks/_rels/externalLink1.xml.rels": `${DECL}<Relationships xmlns="${PKG}"><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="${target.replace(/&/g, "&amp;").replace(/"/g, "&quot;")}" TargetMode="External"/></Relationships>`,
		},
	});
}
