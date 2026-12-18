import { test } from "node:test";
import assert from "node:assert/strict";
import { createHash, randomBytes } from "crypto";
import { existsSync, readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { sha1, sha256, sha384, sha512 } from "../src/crypt/sha";
import { DamagedFile, readCompound, writeCompound } from "../src/crypt/cfb";
import { DEFAULT_PASSWORD, UnsupportedEncryption, WrongPassword, decryptWorkbook, encryptWorkbook, isEncryptedWorkbook, newKey, withDataSpaces } from "../src/crypt/office";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const fixture = (name: string) => new Uint8Array(readFileSync(`tests/fixtures/${name}`));
// openpyxl-budget.xlsx encrypted with this password: by LibreOffice, which encrypts as Excel 2007 did ("standard"
// encryption), and by Ingot, which encrypts as Excel 2010 and later do ("agile"; LibreOffice opens it).
const PASSWORD = "s3cret pässword";
const STANDARD = "encrypted-budget.xlsx", AGILE = "encrypted-budget-agile.xlsx";

test("SHA-1 and SHA-512 match Node's", () => {
	for (let n = 0; n < 400; n++) {
		const data = randomBytes((n * 7) % 700);
		assert.equal(Buffer.from(sha1(data)).toString("hex"), createHash("sha1").update(data).digest("hex"));
		assert.equal(Buffer.from(sha512(data)).toString("hex"), createHash("sha512").update(data).digest("hex"));
		assert.equal(Buffer.from(sha256(data)).toString("hex"), createHash("sha256").update(data).digest("hex"));
		assert.equal(Buffer.from(sha384(data)).toString("hex"), createHash("sha384").update(data).digest("hex"));
	}
});

test("a compound file reads back the streams it was written with", () => {
	const streams = new Map<string, Uint8Array>();
	for (const n of [0, 1, 63, 64, 65, 4095, 4096, 4097, 70000]) streams.set(`s${n}`, randomBytes(n));
	streams.set("\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary", randomBytes(200));
	streams.set("\u0006DataSpaces/Version", randomBytes(76));
	for (let i = 0; i < 40; i++) streams.set(`many/entry ${i}`, randomBytes(i * 13));
	const back = readCompound(writeCompound(streams));
	assert.equal(back.size, streams.size);
	for (const [k, v] of streams) assert.deepEqual(back.get(k), new Uint8Array(v), k);
});

test("a compound file over 7 MB, which needs more than the header's list of FAT sectors", () => {
	const big = randomBytes(9_000_000);
	const back = readCompound(writeCompound(new Map([["EncryptedPackage", big], ["EncryptionInfo", randomBytes(300)]])));
	assert.ok(Buffer.from(back.get("EncryptedPackage")!).equals(big));
});

test("a damaged compound file is refused, not read wrongly", () => {
	const file = writeCompound(new Map([["a", randomBytes(5000)], ["b", randomBytes(100)]]));
	const cut = file.slice(0, 1024);
	assert.throws(() => readCompound(cut), DamagedFile);
	const loop = file.slice();
	// Points the FAT's first chain at itself.
	new DataView(loop.buffer).setUint32(512 + 4 * 3, 3, true);
	assert.throws(() => readCompound(loop), DamagedFile);
});

test("opens a workbook LibreOffice encrypted, only with its password", async () => {
	const { xlsx } = await decryptWorkbook(fixture("encrypted-budget.xlsx"), PASSWORD);
	const wb = await readWorkbook(xlsx, parseXml);
	assert.deepEqual(wb.sheets.map((s) => s.name), ["Budget", "Net Worth"]);
	assert.equal(wb.sheets[0]!.cells.get("A2")?.text, "Rent");
	await assert.rejects(decryptWorkbook(fixture("encrypted-budget.xlsx"), "s3cret password"), WrongPassword);
	await assert.rejects(decryptWorkbook(fixture("encrypted-budget.xlsx"), ""), WrongPassword);
});

test("saves encrypted again: it opens with the same password, or the key, and not without", async () => {
	const { xlsx, key } = await decryptWorkbook(fixture("encrypted-budget.xlsx"), PASSWORD);
	const saved = await encryptWorkbook(xlsx, key);
	assert.ok(!Buffer.from(saved).includes(Buffer.from("Rent")), "the contents aren't readable");
	assert.deepEqual((await decryptWorkbook(saved, PASSWORD)).xlsx, xlsx);
	assert.deepEqual((await decryptWorkbook(saved, key)).xlsx, xlsx);
	await assert.rejects(decryptWorkbook(saved, "nope"), WrongPassword);
	// The file's own streams are kept, and the ones Excel needs to open it, which LibreOffice leaves out, are added.
	assert.deepEqual([...readCompound(saved).keys()].sort(), [...withDataSpaces(readCompound(fixture("encrypted-budget.xlsx"))).keys()].sort());
	// Each save encrypts with a fresh key.
	assert.notDeepEqual(saved, await encryptWorkbook(xlsx, key));
});

test("an encrypted workbook that was changed or cut short is refused", async () => {
	const { xlsx, key } = await decryptWorkbook(fixture("encrypted-budget.xlsx"), PASSWORD);
	const streams = readCompound(await encryptWorkbook(xlsx, key));
	const pkg = streams.get("EncryptedPackage")!.slice();
	pkg[pkg.length - 40]! ^= 1;
	streams.set("EncryptedPackage", pkg);
	await assert.rejects(decryptWorkbook(writeCompound(streams), PASSWORD), DamagedFile);
});

test("a key opens only the file it came from", async () => {
	const { xlsx, key } = await decryptWorkbook(fixture("encrypted-budget.xlsx"), PASSWORD);
	const other = await encryptWorkbook(xlsx, { ...key, salt: randomBytes(16) });
	await assert.rejects(decryptWorkbook(other, key), WrongPassword);
});

// Files from other projects' tests, when the corpus is downloaded (npm run eval).
const corpus = [
	{ file: "corpus/calamine/tests/password_protected.xlsx", password: "123", kind: "agile" },
	{ file: "corpus/poi/test-data/spreadsheet/protected_passtika.xlsx", password: "tika", kind: "Excel 2007" },
	{ file: "corpus/poi/test-data/spreadsheet/58616.xlsx", password: DEFAULT_PASSWORD, kind: "Excel 2007, no password" },
];
for (const c of corpus) {
	test(`opens ${c.kind} encryption (${c.file.split("/").pop()})`, { skip: !existsSync(c.file) }, async () => {
		const bytes = new Uint8Array(readFileSync(c.file));
		const { xlsx, key } = await decryptWorkbook(bytes, c.password);
		assert.ok((await readWorkbook(xlsx, parseXml)).sheets.length > 0);
		await assert.rejects(decryptWorkbook(bytes, `${c.password}!`), WrongPassword);
		// Saved with agile encryption, the same password opens it; so does the key, without hashing the password again.
		const saved = await encryptWorkbook(xlsx, key);
		assert.deepEqual((await decryptWorkbook(saved, c.password)).xlsx, xlsx);
		assert.deepEqual((await decryptWorkbook(bytes, key)).xlsx, xlsx);
	});
}

// ---------- edge cases ----------

const plainBudget = async () => (await decryptWorkbook(fixture("encrypted-budget.xlsx"), PASSWORD)).xlsx;
const otherStreams = () => new Map([...readCompound(fixture("encrypted-budget.xlsx"))].filter(([k]) => k !== "EncryptionInfo" && k !== "EncryptedPackage"));

test("passwords with accents, emoji, other scripts, spaces and Excel's 255-character limit", async () => {
	const xlsx = await plainBudget();
	for (const pw of ["é", "😀 two emoji 🔒", "日本語のパスワード", "   ", "a".repeat(255), "MiXeD", "\"quoted\" & <tagged>"]) {
		const saved = await encryptWorkbook(xlsx, newKey(pw, otherStreams(), "SHA-512", 1000));
		assert.deepEqual((await decryptWorkbook(saved, pw)).xlsx, xlsx, pw);
		await assert.rejects(decryptWorkbook(saved, pw.toUpperCase() === pw ? pw.toLowerCase() + "x" : pw.toUpperCase()), WrongPassword, pw);
	}
});

test("other hashes some programs encrypt with: SHA-1, SHA-256, SHA-384", async () => {
	const xlsx = await plainBudget();
	for (const h of ["SHA-1", "SHA-256", "SHA-384"] as const) {
		const saved = await encryptWorkbook(xlsx, newKey("pw", otherStreams(), h, 2000));
		const info = new TextDecoder().decode(readCompound(saved).get("EncryptionInfo")!.subarray(8));
		assert.match(info, new RegExp(`hashAlgorithm="${h.replace("-", "")}"`));
		const { xlsx: back, key } = await decryptWorkbook(saved, "pw");
		assert.deepEqual(back, xlsx, h);
		assert.equal(key.hash, h);
		// Saved again, it keeps that hash and the password still opens it.
		assert.deepEqual((await decryptWorkbook(await encryptWorkbook(back, key), "pw")).xlsx, xlsx, h);
	}
});

/** The fixture with its encryption description rewritten. */
function withInfo(change: (xml: string) => string, version = [4, 4]): Uint8Array {
	const streams = readCompound(fixture(AGILE));
	const info = streams.get("EncryptionInfo")!;
	const xml = change(new TextDecoder().decode(info.subarray(8)));
	const text = new TextEncoder().encode(xml);
	const out = new Uint8Array(8 + text.length);
	out.set(info.subarray(0, 8));
	out[0] = version[0]!;
	out[2] = version[1]!;
	out.set(text, 8);
	streams.set("EncryptionInfo", out);
	return writeCompound(streams);
}

test("reads the encryption description with other namespace prefixes and single quotes", async () => {
	const file = withInfo((x) => x.replace(/xmlns:p=/, "xmlns:pw=").replace(/<p:encryptedKey/g, "<pw:encryptedKey").replace(/saltSize="16"/g, "saltSize='16'"));
	assert.ok(new TextDecoder().decode(readCompound(file).get("EncryptionInfo")!).includes("<pw:encryptedKey"));
	assert.equal((await readWorkbook((await decryptWorkbook(file, PASSWORD)).xlsx, parseXml)).sheets.length, 2);
});

test("a file without the integrity check still opens; one whose check is garbled is refused", async () => {
	const file = withInfo((x) => x.replace(/<dataIntegrity[^>]*\/>/, ""));
	assert.equal((await readWorkbook((await decryptWorkbook(file, PASSWORD)).xlsx, parseXml)).sheets.length, 2);
	// A damaged byte in the check's own name used to skip the check, so other damage then opened as wrong contents.
	await assert.rejects(decryptWorkbook(withInfo((x) => x.replace("<dataIntegrity", "<dataIntegrjty")), PASSWORD), DamagedFile);
});

test("says plainly when a workbook is encrypted in a way Ingot can't open", async () => {
	await assert.rejects(decryptWorkbook(withInfo((x) => x, [4, 3]), PASSWORD), UnsupportedEncryption, "extensible");
	await assert.rejects(decryptWorkbook(withInfo((x) => x, [5, 5]), PASSWORD), UnsupportedEncryption, "unknown version");
	const cert = withInfo((x) => x.replace(/uri="http:\/\/schemas.microsoft.com\/office\/2006\/keyEncryptor\/password"/, 'uri="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"'));
	await assert.rejects(decryptWorkbook(cert, PASSWORD), /certificate/);
	await assert.rejects(decryptWorkbook(withInfo((x) => x.replace(/cipherAlgorithm="AES"/g, 'cipherAlgorithm="RC2"')), PASSWORD), /RC2/);
	await assert.rejects(decryptWorkbook(withInfo((x) => x.replace(/hashAlgorithm="SHA512"/g, 'hashAlgorithm="MD5"')), PASSWORD), /MD5/);
});

test("damaged encrypted workbooks are refused, never opened wrongly", async () => {
	const good = fixture(AGILE);
	const streams = () => readCompound(good);
	const cut = streams();
	cut.set("EncryptedPackage", cut.get("EncryptedPackage")!.subarray(0, 1000));
	await assert.rejects(decryptWorkbook(writeCompound(cut), PASSWORD), DamagedFile, "cut short");
	const noInfo = streams();
	noInfo.delete("EncryptionInfo");
	await assert.rejects(decryptWorkbook(writeCompound(noInfo), PASSWORD), DamagedFile, "no description");
	await assert.rejects(decryptWorkbook(withInfo(() => "<not xml"), PASSWORD), DamagedFile, "garbled description");
	await assert.rejects(decryptWorkbook(withInfo((x) => x.replace(/spinCount="\d+"/, 'spinCount="999999999"')), PASSWORD), DamagedFile, "absurd spin count");
	await assert.rejects(decryptWorkbook(withInfo((x) => x.replace(/encryptedKeyValue="[^"]*"/, 'encryptedKeyValue="!!!"')), PASSWORD), /damaged|isn't right/, "bad base64");
	await assert.rejects(decryptWorkbook(good.subarray(0, 600), PASSWORD), DamagedFile, "file cut short");
	for (let n = 0; n < 30; n++) {
		// Random bytes flipped anywhere: refused one way or another, never a crash or wrong contents.
		const bad = good.slice();
		for (let k = 0; k < 4; k++) bad[512 + Math.floor(Math.random() * (bad.length - 512))]! ^= 1 + Math.floor(Math.random() * 255);
		try {
			const { xlsx } = await decryptWorkbook(bad, PASSWORD);
			assert.deepEqual(xlsx, await plainBudget(), "only bytes nothing reads were flipped");
		} catch (e) {
			assert.ok(e instanceof DamagedFile || e instanceof WrongPassword || e instanceof UnsupportedEncryption, `${String(e)}\n${(e as Error).stack}`);
		}
	}
});

test("Excel 2007's encryption has no integrity check: a damaged file is refused, or opens as a damaged workbook", async () => {
	const good = fixture(STANDARD);
	for (let n = 0; n < 20; n++) {
		const bad = good.slice();
		for (let k = 0; k < 4; k++) bad[512 + Math.floor(Math.random() * (bad.length - 512))]! ^= 1 + Math.floor(Math.random() * 255);
		try {
			const { xlsx } = await decryptWorkbook(bad, PASSWORD);
			try {
				await readWorkbook(xlsx, parseXml);
			} catch {
				continue; // the zip's own checks catch it
			}
		} catch (e) {
			assert.ok(e instanceof DamagedFile || e instanceof WrongPassword || e instanceof UnsupportedEncryption, String(e));
		}
	}
});

test("opens Ingot's own agile encryption, and LibreOffice's Excel 2007 kind", async () => {
	for (const f of [STANDARD, AGILE]) {
		const info = readCompound(fixture(f)).get("EncryptionInfo")!;
		assert.deepEqual([info[0], info[2]], f === AGILE ? [4, 4] : [3, 2], f);
		assert.deepEqual((await decryptWorkbook(fixture(f), PASSWORD)).xlsx, await plainBudget(), f);
	}
});

test("an old .xls file is told apart from an encrypted workbook", () => {
	const xls = writeCompound(new Map([["Workbook", randomBytes(5000)], ["\u0005SummaryInformation", randomBytes(200)]]));
	assert.equal(isEncryptedWorkbook(readCompound(xls)), false);
	assert.equal(isEncryptedWorkbook(readCompound(fixture("encrypted-budget.xlsx"))), true);
});

test("tiny and empty contents encrypt and decrypt", async () => {
	for (const n of [0, 1, 15, 16, 17, 4095, 4096, 4097, 8192]) {
		const data = randomBytes(n);
		const saved = await encryptWorkbook(data, newKey("x", new Map(), "SHA-512", 10));
		assert.deepEqual((await decryptWorkbook(saved, "x")).xlsx, new Uint8Array(data), String(n));
	}
});

test("a workbook with no password gets one as Excel writes it, and can have it changed", async () => {
	const plain = fixture("openpyxl-budget.xlsx");
	const saved = await encryptWorkbook(plain, newKey("new pw", withDataSpaces(new Map())));
	assert.deepEqual((await decryptWorkbook(saved, "new pw")).xlsx, plain);
	await assert.rejects(decryptWorkbook(saved, ""), WrongPassword);
	// The data-space streams Excel won't open an encrypted workbook without, byte for byte as in one Excel saved.
	const excel = "corpus/calamine/tests/password_protected.xlsx";
	const ours = readCompound(saved);
	if (existsSync(excel)) {
		for (const [name, bytes] of readCompound(new Uint8Array(readFileSync(excel)))) {
			if (name.startsWith("\u0006DataSpaces/")) assert.deepEqual(ours.get(name), bytes, name);
		}
	}
	assert.equal([...ours.keys()].filter((k) => k.startsWith("\u0006DataSpaces/")).length, 4);
	// A file that has them keeps its own; changing the password keeps the contents.
	const { xlsx, key } = await decryptWorkbook(saved, "new pw");
	const changed = await encryptWorkbook(xlsx, newKey("other", withDataSpaces(key.streams)));
	assert.deepEqual((await decryptWorkbook(changed, "other")).xlsx, plain);
	await assert.rejects(decryptWorkbook(changed, "new pw"), WrongPassword);
	assert.deepEqual([...readCompound(changed).keys()].sort(), [...ours.keys()].sort());
});

test("each storage's entries form a valid red-black tree, as the format requires", () => {
	for (let n = 0; n <= 40; n++) {
		const streams = new Map<string, Uint8Array>();
		for (let i = 0; i < n; i++) streams.set(`s${i}`, new Uint8Array(1));
		const file = writeCompound(streams);
		const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
		const dir = (view.getUint32(48, true) + 1) * 512;
		const entry = (i: number) => ({ red: file[dir + i * 128 + 67] === 0, left: view.getUint32(dir + i * 128 + 68, true), right: view.getUint32(dir + i * 128 + 72, true) });
		// The number of black entries on every path down; -1 if two paths differ or a red entry has a red child.
		const black = (i: number, parentRed: boolean): number => {
			if (i === 0xffffffff) return 0;
			const e = entry(i);
			if (e.red && parentRed) return -1;
			const l = black(e.left, e.red), r = black(e.right, e.red);
			return l < 0 || l !== r ? -1 : l + (e.red ? 0 : 1);
		};
		const root = view.getUint32(dir + 76, true);
		if (n) assert.ok(!entry(root).red, `${n}: the root is black`);
		assert.ok(black(root, false) >= 0, `${n} entries`);
	}
});
