import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { odsToXlsx } from "../src/ods";
import { saveOds } from "../src/ods-write";
import { applyEdits } from "../src/xlsx-write";
import { argon2id, blake2b } from "../src/crypt/argon2";
import { decryptOds, encryptOds, isEncryptedOds, unlockOds } from "../src/crypt/odf";
import { WrongPassword } from "../src/crypt/office";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const hex = (b: Uint8Array) => Buffer.from(b).toString("hex");

test("BLAKE2b and Argon2id give the RFCs' test values", () => {
	assert.equal(hex(blake2b(new TextEncoder().encode("abc"))).slice(0, 32), "ba80a53f981c4d0d6a2797b69f12f6e9");
	const tag = argon2id(new Uint8Array(32).fill(1), new Uint8Array(16).fill(2), { t: 3, m: 32, p: 4, length: 32, secret: new Uint8Array(8).fill(3), data: new Uint8Array(12).fill(4) });
	assert.equal(hex(tag), "0d640df58d78766c08c037a34a8b53c9d01ef0452d75b65eb52520e96b01e659");
});

for (const name of ["libreoffice-password.ods", "libreoffice-password-odf13.ods"]) {
	test(`a password-protected .ods file opens with its password, and saves with it (${name})`, async () => {
		const bytes = readFileSync(`tests/fixtures/${name}`);
		assert.equal(await isEncryptedOds(bytes), true);
		await assert.rejects(unlockOds(bytes, "Ingot-test"), WrongPassword);
		const key = await unlockOds(bytes, "ingot-test");
		const plain = await decryptOds(bytes, key);
		const xlsx = await odsToXlsx(plain, parseXml);
		const wb = await readWorkbook(xlsx, parseXml);
		const s = wb.sheets[0]!;
		assert.equal(s.cells.get("B1")?.value, 42);
		assert.equal(s.cells.get("C1")?.formula, "B1*2");
		const saved = await encryptOds(await saveOds(plain, await applyEdits(xlsx, [{ sheet: s.name, ref: "B1", value: 7 }], parseXml, serialize), parseXml, serialize), bytes, key);
		assert.equal(await isEncryptedOds(saved), true);
		await assert.rejects(unlockOds(saved, "wrong"), WrongPassword);
		const back = await readWorkbook(await odsToXlsx(await decryptOds(saved, await unlockOds(saved, "ingot-test")), parseXml), parseXml);
		assert.equal(back.sheets[0]!.cells.get("B1")?.value, 7);
		assert.equal(back.sheets[0]!.cells.get("A1")?.text, s.cells.get("A1")?.text);
	});
}

test("a picture put in a password-protected .ods file is encrypted too", async () => {
	const bytes = readFileSync("tests/fixtures/libreoffice-password-odf13.ods"), key = await unlockOds(bytes, "ingot-test");
	const zip = await JSZip.loadAsync(await decryptOds(bytes, key)), picture = new TextEncoder().encode("not really a picture ".repeat(20));
	zip.file("Pictures/new.png", picture);
	zip.file("META-INF/manifest.xml", (await zip.file("META-INF/manifest.xml")!.async("string")).replace("</manifest:manifest>", '<manifest:file-entry manifest:full-path="Pictures/new.png" manifest:media-type="image/png"/></manifest:manifest>'));
	const saved = await encryptOds(await zip.generateAsync({ type: "uint8array" }), bytes, key), out = await JSZip.loadAsync(saved);
	assert.ok(!Buffer.from(await out.file("Pictures/new.png")!.async("uint8array")).includes("not really"));
	const back = await JSZip.loadAsync(await decryptOds(saved, await unlockOds(saved, "ingot-test")));
	assert.deepEqual(await back.file("Pictures/new.png")!.async("uint8array"), picture);
});
