import { test } from "node:test";
import assert from "node:assert/strict";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { readPictures } from "../src/pictures";
import { deleteTimeline } from "../src/timeline-delete";
import { readWorkbook } from "../src/xlsx";
import { timelineBook } from "./timeline-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const totals = async (b: Uint8Array) => { const s = (await readWorkbook(b, parseXml)).sheets.find((x) => x.name !== "S")!; return [4, 5, 6].map((r) => s.cells.get(`B${r}`)?.value ?? null); };
const pictures = async (b: Uint8Array) => (await readPictures(b, parseXml, await readWorkbook(b, parseXml))).filter((p) => p.slicer?.timeline);
const remove = async (b: Uint8Array) => { const p = (await pictures(b))[0]!; return deleteTimeline(b, { sheet: p.sheet, drawing: p.drawing!, index: p.index!, key: p.key }, p.slicer!.timeline!, parseXml, serialize); };

test("deleting a timeline lets its dates go and takes every part of it", async () => {
	const b = await timelineBook();
	assert.deepEqual(await totals(b), [3, 2, 5], "March only");
	const { bytes, report } = await remove(b);
	assert.deepEqual(report!.skipped, []);
	assert.deepEqual(await totals(bytes), [4, 6, 10]);
	const zip = await JSZip.loadAsync(bytes);
	assert.deepEqual(Object.values(zip.files).filter((f) => !f.dir && /timeline|drawing/i.test(f.name)).map((f) => f.name), []);
	for (const f of Object.values(zip.files)) if (!f.dir && /\.(xml|rels)$/.test(f.name)) assert.doesNotMatch(await f.async("string"), /imeline|imeslicer|<filters|drawing/, f.name);
});

test("one of two timelines on the same dates goes alone, and they stay picked", async () => {
	const { bytes, report } = await remove(await timelineBook(true));
	assert.equal(report, null);
	assert.deepEqual(await totals(bytes), [3, 2, 5]);
	assert.equal((await pictures(bytes)).length, 1);
	assert.deepEqual(await totals((await remove(bytes)).bytes), [4, 6, 10]);
});

test("a timeline whose field has gone from its pivot table is deleted all the same", async () => {
	const zip = await JSZip.loadAsync(await timelineBook()), path = "xl/timelineCaches/timelineCache1.xml";
	zip.file(path, (await zip.file(path)!.async("string")).replace('sourceName="When"', 'sourceName="Gone"'));
	const { bytes, report } = await remove(await zip.generateAsync({ type: "uint8array" }));
	assert.equal(report, null);
	assert.equal((await JSZip.loadAsync(bytes)).file(path), null);
});
