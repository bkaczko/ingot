import JSZip from "jszip";

/** A blank workbook with one sheet, in the same minimal form Excel accepts and LibreOffice and Numbers open. */
export function blankWorkbook(sheetName = "Sheet1"): Promise<Uint8Array> {
	const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
	const zip = new JSZip();
	const decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("[Content_Types].xml", `${decl}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
		+ '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
		+ '<Default Extension="xml" ContentType="application/xml"/>'
		+ '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
		+ '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
		+ '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
		+ "</Types>");
	zip.file("_rels/.rels", `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
		+ `<Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `${decl}<workbook xmlns="${main}" xmlns:r="${rel}">`
		+ `<sheets><sheet name="${esc(sheetName)}" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `${decl}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
		+ `<Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/>`
		+ `<Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/worksheets/sheet1.xml", `${decl}<worksheet xmlns="${main}" xmlns:r="${rel}"><dimension ref="A1"/><sheetData/></worksheet>`);
	zip.file("xl/styles.xml", `${decl}<styleSheet xmlns="${main}">`
		+ '<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>'
		+ '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
		+ '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
		+ '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
		+ '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
		+ '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
		+ "</styleSheet>");
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
}
