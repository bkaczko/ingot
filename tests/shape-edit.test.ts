import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { drawingKey, readPictures } from "../src/pictures";
import { editShape, shapeFacts } from "../src/shape-edit";
import type { ShapeChange } from "../src/shape-edit";
import { insertShape, shapeColors } from "../src/shape-insert";
import type { ShapeKind } from "../src/shape-insert";
import { strictly } from "./slicer-book";
import { rowsXml, smallBook } from "./small-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const DRAWING = "xl/drawings/drawing1.xml";
const part = async (b: Uint8Array, name = DRAWING) => (await JSZip.loadAsync(b)).file(name)?.async("string") ?? "";
const at = (index = 0, sheet = "S") => ({ sheet, drawing: DRAWING, index });
const facts = (b: Uint8Array, t = at()) => shapeFacts(b, t, parseXml, serialize);
const edit = async (b: Uint8Array, change: ShapeChange, which = 0, t = at()) => editShape(b, t, (await facts(b, t))[which]!.key, change, parseXml, serialize);
const svg = async (b: Uint8Array, i = 0) => new TextDecoder().decode((await readPictures(b, parseXml))[i]!.data);
const book = () => smallBook({ S: rowsXml({ 1: { A: 1 } }) });
const add = (b: Uint8Array, kind: ShapeKind, text = "") => insertShape(b, "S", { row: 3, col: 2 }, { kind, text, ...shapeColors(kind) }, parseXml, serialize);

const XDR = `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
const MC = `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"`;
const PR = `<a:xfrm rot="600000"><a:off x="609600" y="190500"/><a:ext cx="1828800" cy="952500"/></a:xfrm><a:prstGeom prst="wedgeRectCallout"><a:avLst><a:gd name="adj1" fmla="val -20000"/></a:avLst></a:prstGeom>`;
const STYLE = `<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>`;
const shape = (o: { id?: number; pr?: string; body?: string; attrs?: string; label?: string } = {}) => `<xdr:sp macro="[0]!Go" textlink=""${o.attrs ?? ""}><xdr:nvSpPr><xdr:cNvPr id="${o.id ?? 2}" name="Callout ${o.id ?? 2}" descr="Alt &amp; text">${o.label ?? ""}</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr>${PR}${o.pr ?? ""}</xdr:spPr>${STYLE}${o.body === undefined ? "" : `<xdr:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${o.body}</xdr:txBody>`}</xdr:sp>`;
const anchor = (inner: string) => `<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${inner}<xdr:clientData/></xdr:twoCellAnchor>`;
/** Sheet S with a drawing of its own. */
const drawn = (inner: string, rels: [string, string, string][] = [], parts: Record<string, string> = {}) => smallBook({ S: `${rowsXml({ 1: { A: "Hi" } })}<drawing r:id="rId1"/>` }, {
	rels: { "xl/worksheets/_rels/sheet1.xml.rels": [["rId1", "drawing", "../drawings/drawing1.xml"]], ...(rels.length ? { "xl/drawings/_rels/drawing1.xml.rels": rels } : {}) },
	parts: { [DRAWING]: `<xdr:wsDr ${XDR}>${inner}</xdr:wsDr>`, ...parts },
	types: '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>',
});
const texts = (xml: string) => [...xml.matchAll(/<a:p>(.*?)<\/a:p>/g)].map((m) => m[1]!.replace(/<a:pPr[^>]*\/>/, ""));

test("a new shape's text and colours change, and nothing else in it does", async () => {
	const b = await add(await book(), "rect", "One\nTwo"), was = await part(b);
	assert.deepEqual((await facts(b)).map(({ key: _, ...f }) => f), [{ name: "Rectangle 1", line: false, text: "One\nTwo", fill: "#4472c4", outline: "#2f528f" }]);
	const xml = await part(await edit(b, { fill: "#ffff00", outline: null, text: "One\nTwo & <3>\nThree" }));
	assert.equal(xml.replace(/ xmlns:\w+="[^"]*"/g, ""), was.replace(/ xmlns:\w+="[^"]*"/g, "")
		.replace('</a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="2F528F"/></a:solidFill>', '</a:prstGeom><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill><a:ln w="12700"><a:noFill/>')
		.replace(/(<a:p>(?:(?!<a:p>).)*<a:t>)Two(<\/a:t><\/a:r><\/a:p>)/, "$1Two &amp; &lt;3&gt;$2$1Three$2"));
	// Nothing asked for, nothing changed.
	assert.equal(await part(await edit(b, {})), was);
	assert.equal(await part(await edit(b, { text: "One\nTwo" })), was);
});

test("lines keep their own runs; a changed one takes its first run's formatting and its paragraph's", async () => {
	const run = (t: string, pr: string) => `<a:r><a:rPr lang="en-US" ${pr}/><a:t>${t}</a:t></a:r>`;
	const body = `<a:p><a:pPr algn="r"/>${run("Big ", 'sz="2000" b="1"')}${run("small", 'sz="900"')}</a:p><a:p><a:pPr algn="ctr"/>${run("Mid", 'sz="1200" i="1"')}${run("dle", 'sz="800"')}</a:p><a:p>${run("One", 'sz="1000"')}<a:br><a:rPr lang="en-US" sz="1000"/></a:br>${run("Two", 'sz="1400" u="sng"')}<a:endParaRPr lang="en-US" sz="1400"/></a:p>`;
	const b = await drawn(anchor(shape({ body })));
	assert.equal((await facts(b))[0]!.text, "Big small\nMiddle\nOne\nTwo");
	const now = async (text: string) => texts(await part(await edit(b, { text })));
	const [p1, p2, p3] = texts(body);
	assert.deepEqual(await now("Big small\nMeddle\nOne\nTwo"), [p1, run("Meddle", 'sz="1200" i="1"'), p3]);
	assert.match(await part(await edit(b, { text: "Big small\nMeddle\nOne\nTwo" })), /<a:pPr algn="ctr"\/><a:r><a:rPr lang="en-US" sz="1200" i="1"\/><a:t>Meddle/);
	// Lines taken out or added leave the rest, and a line break stays one.
	assert.deepEqual(await now("Middle\nOne\nTwo"), [p2, p3]);
	assert.deepEqual(await now("Big small\nMiddle\nOne\nThree"), [p1, p2, p3!.replace("Two", "Three")]);
	assert.deepEqual(await now("Big small\nMiddle\nTwo"), [p1, p2, `${run("Two", 'sz="1400" u="sng"')}<a:endParaRPr lang="en-US" sz="1400"/>`]);
	assert.equal((await now("Big small\nMiddle\nOne\nTwo\nMore")).length, 3);
	assert.deepEqual((await now("Big small\nnew\nMiddle\nOne\nTwo")).slice(0, 3), [p1, run("new", 'sz="2000" b="1"'), p2]);
	// None left: an empty paragraph that keeps the formatting to type in, and typing again gets it.
	const none = await edit(b, { text: "" });
	assert.deepEqual(texts(await part(none)), ['<a:endParaRPr lang="en-US" sz="2000" b="1"/>']);
	assert.match(texts(await part(await edit(none, { text: "Back" })))[0]!, /^<a:r><a:rPr lang="en-US" sz="2000" b="1"\/><a:t>Back<\/a:t><\/a:r>/);
	for (const t of ["Big small\nMeddle\nOne\nTwo", "a", "\n\na\n", "Two\nOne", "Big small\n\nMiddle\nOne\n\nTwo"]) assert.equal((await facts(await edit(b, { text: t })))[0]!.text, t);
});

test("a shape with only its style's colours, and no text part, gets its own", async () => {
	const b = await drawn(anchor(shape({ pr: "<a:effectLst/>" })));
	assert.deepEqual([(await facts(b))[0]!.fill, (await facts(b))[0]!.outline, (await facts(b))[0]!.text], ["#4472c4", "#223962", ""]);
	const e = await edit(b, { fill: "#00ff00", outline: "#ff0000", text: "Hello" }), xml = await part(e);
	assert.match(xml, /<\/a:prstGeom><a:solidFill><a:srgbClr val="00FF00"\/><\/a:solidFill><a:ln><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><\/a:ln><a:effectLst\/><\/xdr:spPr><xdr:style>/);
	assert.match(xml, /<\/xdr:style><xdr:txBody><a:bodyPr [^>]*anchor="ctr"\/><a:lstStyle\/><a:p><a:pPr algn="ctr"\/><a:r><a:rPr lang="en-US" sz="1100"\/><a:t>Hello<\/a:t><\/a:r>/);
	assert.match(xml, /macro="\[0\]!Go".*descr="Alt &amp; text".*rot="600000".*fmla="val -20000"/);
	// Its text is drawn in its style's colour, white here.
	assert.match(await svg(e), /fill="#ffffff">Hello/);
});

test("a gradient, a see-through fill and Excel's note of a hidden one", async () => {
	const grad = `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="112233"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst></a:gradFill><a:ln w="9525"><a:prstDash val="dash"/><a:tailEnd/></a:ln><a:effectLst><a:glow rad="100"><a:srgbClr val="000000"/></a:glow></a:effectLst>`;
	let b = await drawn(anchor(shape({ pr: grad })));
	assert.equal((await facts(b))[0]!.fill, "#112233");
	assert.match(await part(await edit(b, { text: "x" })), /<a:gradFill>/);
	assert.match(await part(await edit(b, { fill: null, outline: "#123456" })), /<a:noFill\/><a:ln w="9525"><a:solidFill><a:srgbClr val="123456"\/><\/a:solidFill><a:prstDash val="dash"\/><a:tailEnd\/><\/a:ln><a:effectLst><a:glow/);
	b = await drawn(anchor(shape({ pr: `<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="50000"/><a:alpha val="40000"/></a:schemeClr></a:solidFill>` })));
	assert.match(await part(await edit(b, { fill: "#010203" })), /<a:solidFill><a:srgbClr val="010203"><a:alpha val="40000"\/><\/a:srgbClr><\/a:solidFill>/);
	const ext = (n: string, uri: string) => `<a:ext uri="${uri}"><a14:${n} xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a14:${n}></a:ext>`;
	b = await drawn(anchor(shape({ pr: `<a:noFill/><a:ln><a:noFill/></a:ln><a:extLst>${ext("hiddenFill", "{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}")}${ext("hiddenLine", "{91240B29-F687-4F45-9708-019B960494DF}")}</a:extLst>`, body: "<a:p><a:r><a:t>t</a:t></a:r></a:p>" })));
	const one = await part(await edit(b, { fill: "#ffffff" }));
	assert.ok(!one.includes("hiddenFill") && one.includes("hiddenLine"));
	assert.doesNotMatch(await part(await edit(b, { fill: "#ffffff", outline: "#000000" })), /extLst/);
});

test("a picture that filled only that shape goes with it", async () => {
	const fill = `<a:blipFill><a:blip r:embed="rId5"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;
	const b = await drawn(anchor(shape({ pr: fill })) + anchor(shape({ id: 3, pr: fill })), [["rId5", "image", "../media/image1.png"]], { "xl/media/image1.png": "x" });
	const one = await edit(b, { fill: "#ffffff" });
	assert.equal(await part(one, "xl/media/image1.png"), "x");
	const two = await edit(one, { fill: "#ffffff" }, 0, at(1));
	assert.equal(await part(two, "xl/media/image1.png"), "");
	assert.doesNotMatch(await part(two, "xl/drawings/_rels/drawing1.xml.rels"), /image/);
});

test("a stand-in for an older Excel gets the same change, whether it's round the anchor or in it", async () => {
	const body = "<a:p><a:r><a:rPr sz=\"1000\"/><a:t>Old</a:t></a:r></a:p>";
	for (const inner of [
		anchor(`<mc:AlternateContent ${MC}><mc:Choice Requires="a14">${shape({ body })}</mc:Choice><mc:Fallback>${shape({ body })}</mc:Fallback></mc:AlternateContent>`),
		`<mc:AlternateContent ${MC}><mc:Choice Requires="a14">${anchor(shape({ body }))}</mc:Choice><mc:Fallback>${anchor(shape({ id: 0, body }))}</mc:Fallback></mc:AlternateContent>`,
	]) {
		const b = await drawn(inner);
		assert.equal((await facts(b)).length, 1);
		const xml = await part(await edit(b, { text: "New", fill: "#abcdef", outline: "#fedcba" }));
		assert.deepEqual(["<a:t>New</a:t>", 'val="ABCDEF"', 'val="FEDCBA"', "Old"].map((s) => xml.split(s).length - 1), [2, 2, 2, 0]);
	}
	// An equation's stand-in is a picture of it, which couldn't follow.
	const eq = await drawn(anchor(`<mc:AlternateContent ${MC}><mc:Choice Requires="a14">${shape({ body: `<a:p><a14:m/></a:p>` })}</mc:Choice><mc:Fallback>${shape({ pr: `<a:blipFill><a:blip/></a:blipFill>`, body })}</mc:Fallback></mc:AlternateContent>`));
	await assert.rejects(facts(eq), /picture of itself/);
	await assert.rejects(facts(await drawn(anchor(shape({ label: `<a:extLst><a:ext uri="{63B3BB69-23CF-44E3-9099-C40C66FF867C}"><a14:compatExt ${MC} spid="_x0000_s1025"/></a:ext></a:extLst>` })))), /form control/);
});

test("text from a cell, or with an equation, is refused, and its colours still change", async () => {
	const b = await drawn(anchor(shape({ body: `<a:p><a:fld id="{B8ADDEFE-BF52-4FD4-8C5D-6B85EF6FF707}" type="TxLink"><a:rPr sz="1100"/><a:pPr/><a:t>Hi</a:t></a:fld></a:p>` }).replace('textlink=""', 'textlink="S!$A$1"')));
	assert.match((await facts(b))[0]!.textWhy!, /comes from S!A1/);
	await assert.rejects(edit(b, { text: "Other" }), /comes from S!A1/);
	const xml = await part(await edit(b, { fill: "#ffffff" }));
	assert.match(xml, /textlink="S!\$A\$1".*val="FFFFFF".*type="TxLink".*<a:t>Hi<\/a:t>/);
	const m = await drawn(anchor(shape({ body: `<a:p><mc:AlternateContent ${MC}><mc:Choice Requires="a14"><a14:m/></mc:Choice></mc:AlternateContent></a:p>` })));
	await assert.rejects(edit(m, { text: "Other" }), /equation/);
	assert.match(await part(await edit(m, { outline: "#ffffff" })), /<a14:m/);
});

test("lines and arrows change colour, keeping their arrowheads", async () => {
	const b = await add(await book(), "arrow");
	assert.deepEqual((await facts(b)).map((f) => [f.line, f.fill, f.outline]), [[true, null, "#4472c4"]]);
	const e = await edit(b, { outline: "#ff0000", fill: "#00ff00", text: "no" });
	assert.match(await part(e), /<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><a:tailEnd type="triangle"\/><\/a:ln><\/xdr:spPr><xdr:style>/);
	assert.doesNotMatch(await part(e), /00FF00|txBody/);
	assert.match(await svg(e), /stroke="#ff0000"/);
	await assert.rejects(edit(b, { outline: null }), /nothing to see/);
});

test("one of a group's shapes changes alone; the group stays where it was", async () => {
	const b = new Uint8Array(readFileSync("tests/fixtures/group-shape.xlsx"));
	const p = (await readPictures(b, parseXml)).find((x) => x.shape)!, t = { sheet: p.sheet, drawing: p.drawing!, index: p.index!, key: p.key! };
	const list = await facts(b, t);
	assert.ok(list.length > 1, String(list.length));
	const e = await edit(b, { text: "Second", fill: "#ff00ff" }, 1, t), now = await facts(e, t);
	assert.deepEqual(now.map((f, i) => (i === 1 ? [f.text, f.fill] : f)), list.map((f, i) => (i === 1 ? ["Second", "#ff00ff"] : f)));
	const q = (await readPictures(e, parseXml)).find((x) => x.shape)!;
	assert.deepEqual([q.from, q.width, q.height, q.key], [p.from, p.width, p.height, p.key]);
	assert.match(new TextDecoder().decode(q.data), /#ff00ff.*Second/s);
});

test("a Strict file stays Strict, and a shape gone since is said so", async () => {
	const b = await strictly(await add(await book(), "ellipse", "Hi")), e = await edit(b, { fill: "#ffffff", text: "Yo" });
	assert.match(await part(e), /purl\.oclc\.org\/ooxml\/drawingml\/main.*val="FFFFFF".*<a:t>Yo/s);
	assert.doesNotMatch(await part(e), /schemas\.openxmlformats\.org\/drawingml/);
	const two = await add(await add(await book(), "rect", "a"), "rect", "b"), top = parseXml(await part(two)).documentElement.childNodes[1] as unknown as Element;
	const t = { ...at(1), key: drawingKey(top) }, key = (await facts(two, t))[0]!.key;
	await assert.rejects(editShape(await add(await book(), "rect", "a"), t, key, { text: "x" }, parseXml, serialize), /Try again/);
	await assert.rejects(editShape(two, at(), key, { text: "x" }, parseXml, serialize), /Try again/);
	await assert.rejects(edit(two, { fill: `red"/>` }), /Pick a colour/);
	await assert.rejects(edit(two, { fill: null, outline: null, text: " " }), /nothing to see/);
	assert.match(await part(await edit(two, { text: "a\u0001\r\nb" })), /<a:t>a<\/a:t>.*<a:t>b<\/a:t>/);
});
