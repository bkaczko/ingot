import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { drawingColor, presetPath, shapeSvg } from "../src/shapes";
import { readPictures } from "../src/pictures";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const NS = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
const theme = { lt1: "FFFFFF", dk1: "000000", accent1: "4472C4", accent2: "ED7D31" };
const sp = (inner: string) => parseXml(`<xdr:sp ${NS}>${inner}</xdr:sp>`).documentElement;

test("theme colours with their changes", () => {
	const el = parseXml(`<a:schemeClr ${NS} val="accent1"><a:shade val="50000"/></a:schemeClr>`).documentElement;
	assert.equal(drawingColor(el, theme), "#223962");
	assert.equal(drawingColor(parseXml(`<a:srgbClr ${NS} val="FF0000"><a:alpha val="50000"/></a:srgbClr>`).documentElement, theme), "rgba(255,0,0,0.5)");
	assert.match(presetPath("rightArrow", 100, 40, new Map())!, /^M0,10L80,10L80,0L100,20L80,40L80,30L0,30Z$/);
});

test("a shape's fill, line and text; its style's colours when it has none of its own", () => {
	const svg = shapeSvg(sp(`<xdr:spPr><a:prstGeom prst="ellipse"/><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></xdr:spPr>
		<xdr:txBody><a:bodyPr anchor="ctr"/><a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400" b="1"/><a:t>Hello</a:t></a:r></a:p></xdr:txBody>`), 120, 60, { theme, measure: (t) => t.length * 8 })!;
	assert.match(svg, /<path d="M0,30A60,30[^"]*" fill="#ffff00" stroke="#ff0000" stroke-width="2"\/>/);
	assert.match(svg, /text-anchor="middle"[^>]*><tspan[^>]*font-size="18.67" font-weight="bold" fill="#000000">Hello<\/tspan>/);
	const styled = shapeSvg(sp(`<xdr:spPr><a:prstGeom prst="rect"/></xdr:spPr><xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>`), 50, 20, { theme })!;
	assert.match(styled, /fill="#4472c4" stroke="#223962"/);
	assert.equal(shapeSvg(sp(`<xdr:spPr><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></xdr:spPr>`), 50, 20, { theme }), null);
});

test("an arrow line gets its arrowhead", () => {
	const line = parseXml(`<xdr:cxnSp ${NS}><xdr:spPr><a:prstGeom prst="straightConnector1"/><a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:tailEnd type="triangle"/></a:ln></xdr:spPr></xdr:cxnSp>`).documentElement;
	const svg = shapeSvg(line, 100, 50, { theme })!;
	assert.match(svg, /<marker id="t"/);
	assert.match(svg, /marker-end="url\(#t\)"/);
});

test("a group's shapes are drawn together as one picture", async () => {
	const pics = await readPictures(new Uint8Array(readFileSync("tests/fixtures/group-shape.xlsx")), parseXml);
	const shapes = pics.filter((p) => p.mime === "image/svg+xml");
	assert.equal(shapes.length, 1);
	const svg = new TextDecoder().decode(shapes[0]!.data);
	// Three shapes, one of them in a group of its own inside: four boxes.
	assert.equal((svg.match(/<svg x=/g) ?? []).length, 4);
	assert.equal((svg.match(/<path /g) ?? []).length, 3);
});
