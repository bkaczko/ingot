import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { findSheet, readWorkbook } from "../src/xlsx";
import { changeThread, newThread, replyToThread, setComment } from "../src/comments";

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

test("a note's links are typed in a file that types each part by name, as LibreOffice does", async () => {
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const ct = await zip.file("[Content_Types].xml")!.async("string");
	zip.file("[Content_Types].xml", ct.replace(/<Default\b[^>]*Extension="rels"[^>]*\/>/, ""));
	const out = await JSZip.loadAsync(await setComment(await zip.generateAsync({ type: "uint8array" }), "Budget", "B2", "hi", parseXml, serialize));
	assert.match(await out.file("[Content_Types].xml")!.async("string"), /<Default[^>]*Extension="rels"/);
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

test("reads a threaded comment with its replies, and keeps its note copy from being changed alone", async () => {
	const data = await withThread();
	assert.deepEqual((await comments(data))?.get("B2"), { text: "Is this right?", author: "Ana", thread: [{ id: "{T1}", text: "Is this right?", author: "Ana" }, { id: "{T2}", text: "Yes", author: "Ben" }] });
	await assert.rejects(setComment(data, "Budget", "B2", "x", parseXml, serialize), /threaded comment/);
	const other = await setComment(data, "Budget", "C2", "a note", parseXml, serialize);
	assert.equal((await comments(other))?.get("C2")?.text, "a note", "other cells can still have notes");
});

/** The budget fixture with a threaded comment on B2 (and its note copy), as Excel 365 saves one, written by `person`. */
async function threaded(person: string, done = ""): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(fixture("ironcalc-budget.xlsx"));
	const top = "{FB8EA27E-C1B6-4481-B034-193455CC7425}", pid = "{4A73A60B-EAFA-41CF-BAF3-B061059D7A5C}";
	const NS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
	zip.file("xl/threadedComments/threadedComment1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="${NS}"><threadedComment ref="B2" dT="2026-03-24T09:25:49.80" personId="${pid}" id="${top}"${done}><text>Is this right?</text></threadedComment></ThreadedComments>`);
	if (person) zip.file("xl/persons/person.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="${NS}"><person displayName="${person}" id="${pid}" userId="5008b16217855fa4" providerId="Windows Live"/></personList>`);
	zip.file("xl/comments1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc=${top}</author></authors><commentList><comment ref="B2" authorId="0" shapeId="0"><text><t>[Threaded comment]</t></text></comment></commentList></comments>`);
	const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	zip.file("xl/worksheets/_rels/sheet1.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/><Relationship Id="rId2" Type="${R}/comments" Target="../comments1.xml"/></Relationships>`);
	if (person) {
		const rels = await zip.file("xl/_rels/workbook.xml.rels")!.async("string");
		zip.file("xl/_rels/workbook.xml.rels", rels.replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>'));
	}
	return zip.generateAsync({ type: "uint8array" });
}

test("replies to a threaded comment: the reply, a person without an account, and the note copy for older Excel", async () => {
	const when = new Date("2026-12-05T16:09:32.853Z");
	const data = await replyToThread(await threaded("Mike"), "Budget", "b2", "Yes, checked.", "Brogan", parseXml, serialize, when);
	assert.deepEqual((await comments(data))?.get("B2")?.thread?.map(({ author, text }) => ({ author, text })), [{ author: "Mike", text: "Is this right?" }, { author: "Brogan", text: "Yes, checked." }]);
	const p = await parts(data);
	assert.match(p.get("xl/threadedComments/threadedComment1.xml")!, /<threadedComment ref="B2" dT="2026-12-05T16:09:32.85" personId="(\{[0-9A-F-]{36}\})" id="\{[0-9A-F-]{36}\}" parentId="\{FB8EA27E-C1B6-4481-B034-193455CC7425\}"><text>Yes, checked.<\/text><\/threadedComment><\/ThreadedComments>$/);
	const people = p.get("xl/persons/person.xml")!;
	assert.match(people, /<person displayName="Brogan" id="\{[0-9A-F-]{36}\}" userId="Brogan" providerId="None"\/>/);
	assert.match(p.get("xl/comments1.xml")!, /Comment:\n {4}Is this right\?\nReply:\n {4}Yes, checked\.<\/t>/);
	// The same name is reused, not added again.
	const again = await replyToThread(data, "Budget", "B2", "One more.", "Brogan", parseXml, serialize);
	assert.equal([...(await parts(again)).get("xl/persons/person.xml")!.matchAll(/<person /g)].length, 2);
	assert.equal((await comments(again))?.get("B2")?.thread?.length, 3);
});

test("a reply creates the list of people when the workbook has none, and refuses resolved threads and cells without one", async () => {
	const data = await replyToThread(await threaded(""), "Budget", "B2", "Hi", "Ann", parseXml, serialize);
	const p = await parts(data);
	assert.match(p.get("xl/persons/person.xml")!, /displayName="Ann"/);
	assert.match(p.get("xl/_rels/workbook.xml.rels")!, /relationships\/person" Target="persons\/person.xml"/);
	assert.match(p.get("[Content_Types].xml")!, /PartName="\/xl\/persons\/person.xml" ContentType="application\/vnd.ms-excel.person\+xml"/);
	await assert.rejects(replyToThread(await threaded("Mike", ' done="1"'), "Budget", "B2", "Hi", "Ann", parseXml, serialize), /resolved/);
	await assert.rejects(replyToThread(await threaded("Mike"), "Budget", "C2", "Hi", "Ann", parseXml, serialize), /no threaded comment/);
});

test("edits, deletes and resolves a threaded comment, keeping the note copy in step", async () => {
	const base = await replyToThread(await threaded("Mike"), "Budget", "B2", "Yes.", "Brogan", parseXml, serialize);
	const [top, reply] = (await comments(base))!.get("B2")!.thread!.map((t) => t.id!);
	const edited = await changeThread(base, "Budget", "b2", { edit: reply!, text: "Yes, checked twice." }, parseXml, serialize);
	assert.deepEqual((await comments(edited))!.get("B2")!.thread!.map((t) => t.text), ["Is this right?", "Yes, checked twice."]);
	assert.match((await parts(edited)).get("xl/comments1.xml")!, /Reply:\n {4}Yes, checked twice\.<\/t>/);

	const resolved = await changeThread(edited, "Budget", "B2", { resolve: true }, parseXml, serialize);
	assert.equal((await comments(resolved))!.get("B2")!.resolved, true);
	assert.match((await parts(resolved)).get("xl/threadedComments/threadedComment1.xml")!, /id="\{FB8EA27E-C1B6-4481-B034-193455CC7425\}" done="1"/);
	await assert.rejects(changeThread(resolved, "Budget", "B2", { edit: top!, text: "x" }, parseXml, serialize), /resolved/);
	const reopened = await changeThread(resolved, "Budget", "B2", { resolve: false }, parseXml, serialize);
	assert.equal((await comments(reopened))!.get("B2")!.resolved, undefined);

	const noReply = await changeThread(reopened, "Budget", "B2", { delete: reply! }, parseXml, serialize);
	assert.deepEqual((await comments(noReply))!.get("B2")!.thread!.map((t) => t.text), ["Is this right?"]);
	assert.doesNotMatch((await parts(noReply)).get("xl/comments1.xml")!, /Reply:/);

	// Deleting the first comment deletes the thread and its note copy.
	const gone = await changeThread(reopened, "Budget", "B2", { delete: top! }, parseXml, serialize);
	assert.equal((await comments(gone))?.get("B2"), undefined);
	const p = await parts(gone);
	assert.doesNotMatch(p.get("xl/threadedComments/threadedComment1.xml")!, /<threadedComment /);
	assert.doesNotMatch(p.get("xl/comments1.xml")!, /ref="B2"/);
	assert.equal((await comments(await setComment(gone, "Budget", "B2", "a note", parseXml, serialize)))?.get("B2")?.text, "a note", "the cell can take a note again");

	await assert.rejects(changeThread(base, "Budget", "B2", { edit: "{NOPE}", text: "x" }, parseXml, serialize), /isn't in the thread/);
	await assert.rejects(changeThread(base, "Budget", "C2", { resolve: true }, parseXml, serialize), /no threaded comment/);
});

test("an edited comment's @mentions stay on their names, and go with them", async () => {
	const zip = await JSZip.loadAsync(await threaded("Mike"));
	const path = "xl/threadedComments/threadedComment1.xml";
	zip.file(path, (await zip.file(path)!.async("string")).replace("<text>Is this right?</text>", '<text>@Mike is this right?</text><mentions><mention mentionpersonId="{4A73A60B-EAFA-41CF-BAF3-B061059D7A5C}" mentionId="{00000000-0000-0000-0000-000000000001}" startIndex="0" length="5"/></mentions>'));
	const data = await zip.generateAsync({ type: "uint8array" });
	const edited = async (text: string) => (await parts(await changeThread(data, "Budget", "B2", { edit: "{FB8EA27E-C1B6-4481-B034-193455CC7425}", text }, parseXml, serialize))).get(path)!;
	assert.match(await edited("Hi @Mike, right?"), /<text>Hi @Mike, right\?<\/text><mentions><mention [^>]*startIndex="3" length="5"/);
	assert.doesNotMatch(await edited("Never mind"), /mention/);
});

test("a note added to a drawing that names its namespaces ns0, ns1, ns2 (openpyxl) uses prefixes the drawing declares", async () => {
	const before = fixture("openpyxl-budget.xlsx");
	assert.match((await parts(before)).get("xl/drawings/commentsDrawing1.vml")!, /<ns1:shape\b/, "the fixture uses openpyxl's prefixes");
	let data = await setComment(before, "Budget", "C4", "second", parseXml, serialize);
	const vml = (await parts(data)).get("xl/drawings/commentsDrawing1.vml")!;
	const doc = new DOMParser().parseFromString(vml, "text/xml") as unknown as Document;
	const VML = "urn:schemas-microsoft-com:vml", EXCEL = "urn:schemas-microsoft-com:office:excel";
	const shapes = Array.from(doc.getElementsByTagNameNS(VML, "shape"));
	assert.equal(shapes.length, 2, "both boxes are VML shapes Excel can read");
	assert.deepEqual(shapes.map((s) => [s.getElementsByTagNameNS(EXCEL, "Row")[0]?.textContent, s.getElementsByTagNameNS(EXCEL, "Column")[0]?.textContent]), [["1", "0"], ["3", "2"]]);
	assert.equal(doc.getElementsByTagNameNS(VML, "shapetype").length, 1, "the note shape type isn't added twice");
	assert.doesNotMatch(vml, /<\/?ns\d:/);
	data = await setComment(data, "Budget", "A2", null, parseXml, serialize);
	const after = new DOMParser().parseFromString((await parts(data)).get("xl/drawings/commentsDrawing1.vml")!, "text/xml") as unknown as Document;
	assert.equal(after.getElementsByTagNameNS(VML, "shape").length, 1, "deleting the openpyxl note removes its box");
});

test("starts a threaded comment as Excel 365 does: the thread, its person, and the note copy with its box", async () => {
	const before = fixture("ironcalc-budget.xlsx");
	const at = new Date("2026-12-20T10:11:12.345Z");
	const data = await newThread(before, "Budget", "c4", "Is this the final rent?", "Sam", parseXml, serialize, at);
	const c = (await comments(data))?.get("C4");
	assert.equal(c?.thread?.length, 1);
	assert.deepEqual({ author: c!.thread![0]!.author, text: c!.thread![0]!.text }, { author: "Sam", text: "Is this the final rent?" });
	const p = await parts(data);
	const tc = p.get("xl/threadedComments/threadedComment1.xml")!;
	const m = /<threadedComment ref="C4" dT="2026-12-20T10:11:12.34" personId="(\{[0-9A-F-]{36}\})" id="(\{[0-9A-F-]{36}\})"><text>Is this the final rent\?<\/text><\/threadedComment>/.exec(tc);
	assert.ok(m, tc);
	assert.match(p.get("xl/persons/person.xml")!, new RegExp(`<person displayName="Sam" id="${m[1]!.replace(/[{}]/g, "\\$&")}" userId="Sam" providerId="None"/>`));
	const notes = p.get("xl/comments1.xml")!;
	assert.match(notes, new RegExp(`<authors><author>tc=${m[2]!.replace(/[{}]/g, "\\$&")}</author></authors>`), "the blank author goes when nothing uses it");
	assert.match(notes, /<comment ref="C4" authorId="0" shapeId="0"><text><t xml:space="preserve">\[Threaded comment\]\n\nYour version of Excel[^<]*\n\nComment:\n {4}Is this the final rent\?<\/t><\/text><\/comment>/);
	assert.match(p.get("xl/drawings/vmlDrawing1.vml")!, /<x:Row>3<\/x:Row><x:Column>2<\/x:Column>/);
	const types = p.get("[Content_Types].xml")!;
	assert.match(types, /PartName="\/xl\/threadedComments\/threadedComment1.xml" ContentType="application\/vnd.ms-excel.threadedcomments\+xml"/);
	assert.match(types, /PartName="\/xl\/persons\/person.xml" ContentType="application\/vnd.ms-excel.person\+xml"/);
	assert.match(p.get("xl/worksheets/_rels/sheet1.xml.rels")!, /Type="http:\/\/schemas.microsoft.com\/office\/2017\/10\/relationships\/threadedComment" Target="..\/threadedComments\/threadedComment1.xml"/);
	assert.match(p.get("xl/_rels/workbook.xml.rels")!, /relationships\/person" Target="persons\/person.xml"/);

	// A second thread goes in the same parts, by the same person; a reply rewrites its note as Excel does.
	const two = await newThread(data, "Budget", "D5", "Ask Alex", "Sam", parseXml, serialize, at);
	const p2 = await parts(two);
	assert.equal((p2.get("xl/threadedComments/threadedComment1.xml")!.match(/<threadedComment /g) ?? []).length, 2);
	assert.equal((p2.get("xl/persons/person.xml")!.match(/<person /g) ?? []).length, 1);
	assert.equal((p2.get("xl/comments1.xml")!.match(/<author>tc=/g) ?? []).length, 2);
	const replied = await replyToThread(two, "Budget", "C4", "Yes", "Alex", parseXml, serialize, at);
	assert.match((await parts(replied)).get("xl/comments1.xml")!, /Comment:\n {4}Is this the final rent\?\nReply:\n {4}Yes<\/t>/);
	assert.deepEqual((await comments(replied))?.get("C4")?.thread?.map((t) => t.author), ["Sam", "Alex"]);

	// Not on a cell with a note, or one that has a thread already.
	await assert.rejects(newThread(two, "Budget", "C4", "Again", "Sam", parseXml, serialize), /already has a comment/);
	const noted = await setComment(before, "Budget", "B2", "A note", parseXml, serialize);
	await assert.rejects(newThread(noted, "Budget", "B2", "Hi", "Sam", parseXml, serialize), /has a note/);
	await assert.rejects(newThread(before, "Budget", "B2", " ", "Sam", parseXml, serialize), /needs some text/);
	// Beside a note, the note keeps its blank author.
	const beside = await newThread(noted, "Budget", "C3", "Hi", "Sam", parseXml, serialize);
	const bn = (await parts(beside)).get("xl/comments1.xml")!;
	assert.match(bn, /<authors><author\/><author>tc=\{[^}]+\}<\/author><\/authors>/);
	assert.match(bn, /<comment ref="C3" authorId="1" shapeId="0">/);
	assert.equal(findSheet(await readWorkbook(beside, parseXml), "Budget")!.comments?.get("B2")?.text, "A note");
});
