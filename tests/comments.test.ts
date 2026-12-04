import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { setComment } from "../src/comments";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const fixture = (name: string) => readFileSync(`tests/fixtures/${name}`);

async function parts(data: Uint8Array | Buffer): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(data);
	const out = new Map<string, string>();
	for (const [name, f] of Object.entries(zip.files)) if (!f.dir) out.set(name, await f.async("string"));
	return out;
}

const comments = async (data: Uint8Array) => findSheet(await readWorkbook(data, parseXml), "Budget")!.comments;

test("adds a note to a sheet without any: text, its box, and the parts that list them", async () => {
	const before = fixture("ironcalc-budget.xlsx");
	const data = await setComment(before, "Budget", "b3", "Check with the landlord\nbefore March", parseXml, serialize);
	assert.deepEqual((await comments(data))?.get("B3"), { text: "Check with the landlord\nbefore March" });
	const p = await parts(data), p0 = await parts(before);
	assert.match(p.get("xl/comments1.xml")!, /<comment ref="B3" authorId="0"><text><t xml:space="preserve">Check with the landlord\nbefore March<\/t><\/text><\/comment>/);
	const vml = p.get("xl/drawings/vmlDrawing1.vml")!;
	assert.match(vml, /<x:Row>2<\/x:Row><x:Column>1<\/x:Column>/, "the box is at B3, counted from 0");
	assert.match(vml, /o:spt="202"/);
	assert.match(p.get("[Content_Types].xml")!, /Extension="vml"/);
	assert.match(p.get("[Content_Types].xml")!, /PartName="\/xl\/comments1.xml" ContentType="[^"]*comments\+xml"/);
	const rels = p.get("xl/worksheets/_rels/sheet1.xml.rels")!;
	assert.match(rels, /Target="..\/comments1.xml"/);
	assert.match(rels, /Target="..\/drawings\/vmlDrawing1.vml"/);
	assert.match(p.get("xl/worksheets/sheet1.xml")!, /<legacyDrawing [^>]*r:id="rId\d+"\/>/);
	const changed = [...p0.keys()].filter((k) => p0.get(k) !== p.get(k)).sort();
	assert.deepEqual(changed, ["[Content_Types].xml", "xl/worksheets/sheet1.xml", ...(p0.has("xl/worksheets/_rels/sheet1.xml.rels") ? ["xl/worksheets/_rels/sheet1.xml.rels"] : [])].sort(), "nothing else changes");
});

test("changes, adds beside and deletes notes, keeping one box per note", async () => {
	let data = await setComment(fixture("ironcalc-budget.xlsx"), "Budget", "A2", "first", parseXml, serialize);
	data = await setComment(data, "Budget", "A2", "changed <&> _x0041_", parseXml, serialize);
	data = await setComment(data, "Budget", "C4", "second", parseXml, serialize);
	let c = await comments(data);
	assert.equal(c?.get("A2")?.text, "changed <&> _x0041_", "markup and Excel's escapes are kept as typed");
	assert.equal(c?.get("C4")?.text, "second");
	let vml = (await parts(data)).get("xl/drawings/vmlDrawing1.vml")!;
	assert.equal(vml.match(/ObjectType="Note"/g)?.length, 2);
	assert.equal(new Set(vml.match(/_x0000_s\d+/g)).size, 2, "each box has its own id");
	data = await setComment(data, "Budget", "A2", null, parseXml, serialize);
	c = await comments(data);
	assert.equal(c?.has("A2"), false);
	assert.equal(c?.get("C4")?.text, "second");
	vml = (await parts(data)).get("xl/drawings/vmlDrawing1.vml")!;
	assert.equal(vml.match(/ObjectType="Note"/g)?.length, 1);
	assert.match(vml, /<x:Row>3<\/x:Row><x:Column>2<\/x:Column>/);
	const p = await parts(data);
	assert.equal(p.get("xl/worksheets/sheet1.xml")!.match(/<legacyDrawing/g)?.length, 1);
	assert.equal([...p.keys()].filter((k) => k.endsWith(".vml")).length, 1);
	const same = await setComment(fixture("ironcalc-budget.xlsx"), "Budget", "A2", null, parseXml, serialize);
	assert.deepEqual([...same], [...fixture("ironcalc-budget.xlsx")], "deleting a note that isn't there changes nothing");
});

/** The budget fixture with a threaded comment and a reply on B2, and Excel's note copy of it. */
async function withThread(): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("xl/threadedComments/threadedComment1.xml", `<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">
		<threadedComment ref="B2" dT="2026-01-01T00:00:00" personId="{P1}" id="{T1}"><text>Is this right?</text></threadedComment>
		<threadedComment ref="B2" dT="2026-01-02T00:00:00" personId="{P2}" id="{T2}" parentId="{T1}"><text>Yes</text></threadedComment></ThreadedComments>`);
	zip.file("xl/persons/person.xml", `<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Ana" id="{P1}"/><person displayName="Ben" id="{P2}"/></personList>`);
	zip.file("xl/comments1.xml", `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc={T1}</author></authors><commentList><comment ref="B2" authorId="0"><text><t>[Threaded comment] Is this right?</t></text></comment></commentList></comments>`);
	zip.file("xl/worksheets/_rels/sheet1.xml.rels", `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${NS}/comments" Target="../comments1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>`);
	const wbRels = (await zip.file("xl/_rels/workbook.xml.rels")!.async("string")).replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>');
	zip.file("xl/_rels/workbook.xml.rels", wbRels);
	return zip.generateAsync({ type: "uint8array" });
}

test("reads a threaded comment with its replies, and leaves it to Excel to change", async () => {
	const data = await withThread();
	assert.deepEqual((await comments(data))?.get("B2"), { text: "Is this right?", author: "Ana", thread: [{ text: "Is this right?", author: "Ana" }, { text: "Yes", author: "Ben" }] });
	await assert.rejects(setComment(data, "Budget", "B2", "x", parseXml, serialize), /threaded comment/);
	const other = await setComment(data, "Budget", "C2", "a note", parseXml, serialize);
	assert.equal((await comments(other))?.get("C2")?.text, "a note", "other cells can still have notes");
});
