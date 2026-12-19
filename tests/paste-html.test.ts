import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser } from "@xmldom/xmldom";
import { cssColor, readPastedHtml } from "../src/paste-html";

const html = (s: string) => new DOMParser().parseFromString(s, "text/html") as unknown as Document;

test("reads Excel's clipboard table: class styles, exact numbers, number formats, borders and merges", () => {
	const grid = readPastedHtml(html(`<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>
td {font-size:11.0pt; font-family:Calibri, sans-serif; mso-number-format:General; color:black;}
.xl65 {font-weight:700; background:#FFFF00; mso-number-format:"\\0022$\\0022\\#\\,\\#\\#0\\.00"; border-bottom:1.0pt solid windowtext;}
.xl66 {font-style:italic; text-align:center; color:red;}
</style></head><body><table>
<tr><td class="xl65" x:num="1234.5">$1,234.50</td><td class="xl66" colspan="2">Notes</td></tr>
<tr><td>plain</td><td style="text-decoration:underline">u</td><td><b>bold</b></td></tr>
</table></body></html>`))!;
	assert.equal(grid.length, 2);
	const a = grid[0]![0]!;
	assert.equal(a.num, 1234.5);
	assert.deepEqual(a.format, { change: { bold: true, fill: "#ffff00", numFmt: '"$"#,##0.00' }, sides: { bottom: { style: "medium" } } });
	assert.deepEqual(grid[0]![1], { text: "Notes", format: { change: { italic: true, color: "#ff0000", align: "center" } }, span: { rows: 1, cols: 2 } });
	assert.equal(grid[0]![2], null);
	assert.deepEqual(grid[1]![0], { text: "plain" });
	assert.deepEqual(grid[1]![1]!.format, { change: { underline: true } });
	assert.deepEqual(grid[1]![2]!.format, { change: { bold: true } });
});

test("reads Google Sheets' inline styles, and keeps line breaks in a cell", () => {
	const grid = readPastedHtml(html(`<google-sheets-html-origin><table><tbody><tr>
<td style="font-family:Arial;font-size:10pt;font-weight:bold;background-color:rgb(201,218,248);">Q1</td>
<td style="font-size:14px;color:#0000ff;">line one<br/>line two</td>
</tr></tbody></table>`))!;
	assert.deepEqual(grid[0]![0]!.format, { change: { bold: true, fill: "#c9daf8", size: 10, font: "Arial" } });
	assert.equal(grid[0]![1]!.text, "line one\nline two");
	assert.deepEqual(grid[0]![1]!.format, { change: { color: "#0000ff", size: 10.5 } });
	assert.equal(readPastedHtml(html("<p>no table</p>")), null);
	assert.equal(cssColor("transparent"), null);
	assert.equal(cssColor("#abc"), "#aabbcc");
});
