// Opening and saving password-protected workbooks, as Office encrypts them (MS-OFFCRYPTO): the workbook's .xlsx
// bytes, encrypted with AES, inside a compound file beside a description of how the key was made from the password.
// Office 2010 and later use "agile" encryption (SHA-512, AES-256, an XML description); Excel 2007 used "standard"
// encryption (SHA-1, AES-128). Both are read; a workbook is always saved with agile encryption, as Excel saves it.
import { DamagedFile, readCompound, writeCompound } from "./cfb";
import { sha1, sha256, sha384, sha512 } from "./sha";

export class WrongPassword extends Error {
	constructor() {
		super("That password isn't right.");
	}
}

export class UnsupportedEncryption extends Error {
	constructor(what: string) {
		super(`This workbook is encrypted in a way Ingot can't open (${what}).`);
	}
}

/** Excel's password for a workbook that's encrypted but asks for no password (one that's only protected from changes). */
export const DEFAULT_PASSWORD = "VelvetSweatshop";

/** What saving the workbook encrypted again needs: the key made from the password, never the password itself. */
export interface WorkbookKey {
	hash: "SHA-512" | "SHA-1" | "SHA-256" | "SHA-384";
	spinCount: number;
	/** The salt the password was hashed with, and the result after spinning. */
	salt: Uint8Array;
	spun: Uint8Array;
	/** The file's other streams (how it's encrypted, for Excel), kept as they were. */
	streams: Map<string, Uint8Array>;
	/** For a workbook still encrypted as Excel 2007 encrypted it: its salt, and the AES key that opens it. */
	standard?: { salt: Uint8Array; secret: Uint8Array };
}

type HashName = WorkbookKey["hash"];
const HASH_SIZE: Record<HashName, number> = { "SHA-1": 20, "SHA-256": 32, "SHA-384": 48, "SHA-512": 64 };

const KEY_VERIFIER_INPUT = bytes("fea7d2763b4b9e79");
const KEY_VERIFIER_VALUE = bytes("d7aa0f6d3061344e");
const KEY_ENCRYPTED_KEY = bytes("146e0be7abacd0d6");
const KEY_HMAC_KEY = bytes("5fb2ad010cb9e1f6");
const KEY_HMAC_VALUE = bytes("a0677f02b22c8433");
const SEGMENT = 4096;

/** Whether these streams are an encrypted workbook (rather than an old .xls file, say). */
export const isEncryptedWorkbook = (streams: Map<string, Uint8Array>): boolean => streams.has("EncryptionInfo") && streams.has("EncryptedPackage");

/**
 * The workbook's .xlsx bytes, and the key to save it with. Opens it with a password, or with the key it was opened
 * with before; throws WrongPassword if that doesn't open it.
 */
export async function decryptWorkbook(file: Uint8Array, password: string | WorkbookKey): Promise<{ xlsx: Uint8Array; key: WorkbookKey }> {
	try {
		return await decrypt(file, password);
	} catch (e) {
		// Sizes and keys a damaged file gets wrong surface as the browser's own errors.
		if (e instanceof WrongPassword || e instanceof UnsupportedEncryption || e instanceof DamagedFile) throw e;
		throw new DamagedFile();
	}
}

async function decrypt(file: Uint8Array, password: string | WorkbookKey): Promise<{ xlsx: Uint8Array; key: WorkbookKey }> {
	const streams = readCompound(file);
	const info = streams.get("EncryptionInfo"), pkg = streams.get("EncryptedPackage");
	if (!info || !pkg || info.length < 8 || pkg.length < 8) throw new DamagedFile();
	const major = u16(info, 0), minor = u16(info, 2);
	const others = new Map([...streams].filter(([k]) => k !== "EncryptionInfo" && k !== "EncryptedPackage"));
	if (major === 4 && minor === 4) return agileDecrypt(info, pkg, password, others);
	if ((major === 2 || major === 3 || major === 4) && minor === 2) return standardDecrypt(info, pkg, password, others);
	throw new UnsupportedEncryption(minor === 3 ? "extensible encryption" : `version ${major}.${minor}`);
}

/** The workbook encrypted with the key it was opened with, as a compound file ready to save. */
export async function encryptWorkbook(xlsx: Uint8Array, key: WorkbookKey): Promise<Uint8Array> {
	const keyBytes = 32, block = 16, hashSize = HASH_SIZE[key.hash];
	// A fresh key and salt for the contents every save; the password's own salt and hash stay as they were.
	const secret = random(keyBytes), keySalt = random(16);
	const aes = await aesKey(secret);
	const pkg = new Uint8Array(8 + Math.ceil(xlsx.length / block) * block);
	setU64(pkg, 0, xlsx.length);
	for (let i = 0, seg = 0; i < xlsx.length; i += SEGMENT, seg++) {
		const piece = padTo(xlsx.subarray(i, i + SEGMENT), block);
		pkg.set(await cbcEncrypt(aes, segmentIv(key.hash, keySalt, seg, block), piece), 8 + i);
	}
	const hmacKey = random(hashSize);
	const hmac = await hmacOf(key.hash, hmacKey, pkg);
	const encryptedHmacKey = await cbcEncrypt(aes, fit(hash(key.hash, concat(keySalt, KEY_HMAC_KEY)), block, 0x36), padTo(hmacKey, block));
	const encryptedHmacValue = await cbcEncrypt(aes, fit(hash(key.hash, concat(keySalt, KEY_HMAC_VALUE)), block, 0x36), padTo(hmac, block));

	const verifierInput = random(16);
	const iv = fit(key.salt, block, 0x36);
	const wrap = async (blockKey: Uint8Array, data: Uint8Array) =>
		cbcEncrypt(await aesKey(fit(hash(key.hash, concat(key.spun, blockKey)), keyBytes, 0x36)), iv, padTo(data, block));
	const encVerifierInput = await wrap(KEY_VERIFIER_INPUT, verifierInput);
	const encVerifierValue = await wrap(KEY_VERIFIER_VALUE, hash(key.hash, verifierInput));
	const encKey = await wrap(KEY_ENCRYPTED_KEY, secret);

	const b64 = base64;
	const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n`
		+ `<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">`
		+ `<keyData saltSize="16" blockSize="16" keyBits="256" hashSize="${hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${hashAttr(key.hash)}" saltValue="${b64(keySalt)}"/>`
		+ `<dataIntegrity encryptedHmacKey="${b64(encryptedHmacKey)}" encryptedHmacValue="${b64(encryptedHmacValue)}"/>`
		+ `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">`
		+ `<p:encryptedKey spinCount="${key.spinCount}" saltSize="${key.salt.length}" blockSize="16" keyBits="256" hashSize="${hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${hashAttr(key.hash)}" saltValue="${b64(key.salt)}" encryptedVerifierHashInput="${b64(encVerifierInput)}" encryptedVerifierHashValue="${b64(encVerifierValue)}" encryptedKeyValue="${b64(encKey)}"/>`
		+ `</keyEncryptor></keyEncryptors></encryption>`;
	const text = new TextEncoder().encode(xml);
	const info = new Uint8Array(8 + text.length);
	info.set([4, 0, 4, 0, 0x40, 0, 0, 0]);
	info.set(text, 8);

	// With the storages Excel needs to open it, which a workbook LibreOffice encrypted doesn't have.
	const streams = withDataSpaces(key.streams);
	streams.set("EncryptionInfo", info);
	streams.set("EncryptedPackage", pkg);
	return writeCompound(streams);
}

// The storages Excel writes beside an encrypted workbook to say how it's encrypted, byte for byte as Excel writes them.
// Excel won't open an encrypted workbook without them.
const DATA_SPACES: [string, string][] = [
	["\u0006DataSpaces/Version", "3c0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e004400610074006100530070006100630065007300010000000100000001000000"],
	["\u0006DataSpaces/DataSpaceMap", "08000000010000006800000001000000000000002000000045006e0063007200790070007400650064005000610063006b00610067006500320000005300740072006f006e00670045006e006300720079007000740069006f006e004400610074006100530070006100630065000000"],
	["\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace", "0800000001000000320000005300740072006f006e00670045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d000000"],
	["\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary", "58000000010000004c0000007b00460046003900410033004600300033002d0035003600450046002d0034003600310033002d0042004400440035002d003500410034003100430031004400300037003200340036007d004e0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e0045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d00000001000000010000000100000000000000000000000000000004000000"],
];

/** The streams, with Excel's data-space storages added if there are none (LibreOffice leaves them out). */
export function withDataSpaces(streams: Map<string, Uint8Array>): Map<string, Uint8Array> {
	if ([...streams.keys()].some((k) => k.startsWith("\u0006DataSpaces/"))) return new Map(streams);
	const out = new Map(streams);
	for (const [name, hex] of DATA_SPACES) out.set(name, Uint8Array.from(hex.match(/../g)!, (b) => parseInt(b, 16)));
	return out;
}

/** A key for saving with agile encryption, for a workbook that was opened with standard encryption. */
export function newKey(password: string, streams: Map<string, Uint8Array>, h: HashName = "SHA-512", spinCount = 100000): WorkbookKey {
	const salt = random(16);
	return { hash: h, spinCount, salt, spun: spin(h, salt, password, spinCount), streams };
}

// ---------- agile ----------

async function agileDecrypt(info: Uint8Array, pkg: Uint8Array, password: string | WorkbookKey, others: Map<string, Uint8Array>): Promise<{ xlsx: Uint8Array; key: WorkbookKey }> {
	const xml = new TextDecoder().decode(info.subarray(8));
	const keyData = attrs(xml, "keyData");
	// The password's key encryptor; a workbook can also have one for a certificate.
	const forPassword = /<(?:[\w.-]+:)?keyEncryptor\b[^>]*uri\s*=\s*["'][^"']*keyEncryptor\/password["'][^>]*>([\s\S]*?)<\/(?:[\w.-]+:)?keyEncryptor>/.exec(xml);
	const encryptor = forPassword ? attrs(forPassword[1] ?? "", "encryptedKey") : null;
	if (!keyData || !encryptor) {
		if (/keyEncryptor[^>]*certificate/.test(xml)) throw new UnsupportedEncryption("a certificate instead of a password");
		throw new DamagedFile();
	}
	for (const a of [keyData, encryptor]) {
		const keyBits = Number(need(a, "keyBits")), saltSize = Number(need(a, "saltSize"));
		if (Number(need(a, "blockSize")) !== 16 || ![128, 192, 256].includes(keyBits) || !(saltSize >= 1 && saltSize <= 65536)) throw new DamagedFile();
		if (need(a, "cipherAlgorithm") !== "AES") throw new UnsupportedEncryption(`${need(a, "cipherAlgorithm")} encryption`);
		if (need(a, "cipherChaining") !== "ChainingModeCBC") throw new UnsupportedEncryption(need(a, "cipherChaining"));
	}
	const hashOf = (a: Record<string, string>) => {
		const h = hashName(need(a, "hashAlgorithm"));
		if (!h) throw new UnsupportedEncryption(`${need(a, "hashAlgorithm")} hashing`);
		return h;
	};
	const pHash = hashOf(encryptor), dHash = hashOf(keyData);
	const spinCount = Number(need(encryptor, "spinCount"));
	if (!Number.isInteger(spinCount) || spinCount < 0 || spinCount > 10_000_000) throw new DamagedFile();
	const salt = unbase64(need(encryptor, "saltValue"));
	const pBlock = Number(need(encryptor, "blockSize")), pKeyBytes = Number(need(encryptor, "keyBits")) / 8;
	let spun: Uint8Array;
	if (typeof password === "string") spun = spin(pHash, salt, password, spinCount);
	else if (password.hash === pHash && password.spinCount === spinCount && same(password.salt, salt)) spun = password.spun;
	else throw new WrongPassword();
	const iv = fit(salt, pBlock, 0x36);
	const unwrap = async (blockKey: Uint8Array, data: string) =>
		cbcDecrypt(await aesKey(fit(hash(pHash, concat(spun, blockKey)), pKeyBytes, 0x36)), iv, unbase64(data));
	const verifierInput = (await unwrap(KEY_VERIFIER_INPUT, need(encryptor, "encryptedVerifierHashInput"))).subarray(0, Number(need(encryptor, "saltSize")));
	const verifierValue = (await unwrap(KEY_VERIFIER_VALUE, need(encryptor, "encryptedVerifierHashValue"))).subarray(0, HASH_SIZE[pHash]);
	if (!same(hash(pHash, verifierInput), verifierValue)) throw new WrongPassword();
	const secret = (await unwrap(KEY_ENCRYPTED_KEY, need(encryptor, "encryptedKeyValue"))).subarray(0, Number(need(keyData, "keyBits")) / 8);

	const aes = await aesKey(secret);
	const block = Number(need(keyData, "blockSize"));
	const keySalt = unbase64(need(keyData, "saltValue"));
	const length = u64(pkg, 0);
	const data = pkg.subarray(8);
	if (length > data.length || data.length % block) throw new DamagedFile();
	const xlsx = new Uint8Array(length);
	for (let i = 0, seg = 0; i < length; i += SEGMENT, seg++) {
		const piece = data.subarray(i, Math.min(i + SEGMENT, data.length));
		const plain = await cbcDecrypt(aes, segmentIv(dHash, keySalt, seg, block), piece);
		xlsx.set(plain.subarray(0, Math.min(plain.length, length - i)), i);
	}
	// The file's check that its encrypted contents weren't changed or cut short.
	// It's optional, but a file whose check is there and can't be read is damaged: its name garbled, say.
	const integrity = attrs(xml, "dataIntegrity");
	if (!integrity && /encryptedHmac(Key|Value)/.test(xml)) throw new DamagedFile();
	if (integrity) {
		const hmacKey = (await cbcDecrypt(aes, fit(hash(dHash, concat(keySalt, KEY_HMAC_KEY)), block, 0x36), unbase64(need(integrity, "encryptedHmacKey")))).subarray(0, HASH_SIZE[dHash]);
		const expected = (await cbcDecrypt(aes, fit(hash(dHash, concat(keySalt, KEY_HMAC_VALUE)), block, 0x36), unbase64(need(integrity, "encryptedHmacValue")))).subarray(0, HASH_SIZE[dHash]);
		if (!same(await hmacOf(dHash, hmacKey, pkg), expected)) throw new DamagedFile();
	}
	// Saving keeps the password's salt and hash; anything other than AES-256 is saved as AES-256.
	return { xlsx, key: { hash: pHash, spinCount, salt, spun, streams: others } };
}

function segmentIv(h: HashName, keySalt: Uint8Array, segment: number, block: number): Uint8Array {
	const n = new Uint8Array(4);
	new DataView(n.buffer).setUint32(0, segment, true);
	return fit(hash(h, concat(keySalt, n)), block, 0x36);
}

// ---------- standard (Excel 2007) ----------

async function standardDecrypt(info: Uint8Array, pkg: Uint8Array, password: string | WorkbookKey, others: Map<string, Uint8Array>): Promise<{ xlsx: Uint8Array; key: WorkbookKey }> {
	const headerSize = u32(info, 8);
	const header = 12;
	if (header + headerSize + 4 > info.length) throw new DamagedFile();
	const algId = u32(info, header + 8), algHash = u32(info, header + 12), keyBits = u32(info, header + 16);
	if (algId !== 0x660e && algId !== 0x660f && algId !== 0x6610) throw new UnsupportedEncryption(algId === 0x6801 ? "RC4 encryption" : "an unknown cipher");
	if (algHash !== 0x8004 && algHash !== 0) throw new UnsupportedEncryption("an unknown hash");
	const v = header + headerSize;
	const saltSize = u32(info, v);
	if (saltSize !== 16 || v + 4 + 16 + 16 + 4 + 32 > info.length) throw new DamagedFile();
	const salt = info.subarray(v + 4, v + 20);
	const encVerifier = info.subarray(v + 20, v + 36);
	const encVerifierHash = info.subarray(v + 40, v + 72);

	let secret: Uint8Array;
	if (typeof password === "string") {
		const h = sha1(concat(spin("SHA-1", salt, password, 50000), new Uint8Array(4)));
		const derive = (fill: number) => {
			const buf = new Uint8Array(64).fill(fill);
			h.forEach((x, i) => (buf[i]! ^= x));
			return sha1(buf);
		};
		secret = concat(derive(0x36), derive(0x5c)).slice(0, keyBits / 8);
	} else if (password.standard && same(password.standard.salt, salt)) secret = password.standard.secret;
	else throw new WrongPassword();
	const aes = await aesKey(secret);
	const verifier = await ecbDecrypt(aes, encVerifier);
	const verifierHash = await ecbDecrypt(aes, encVerifierHash);
	if (!same(sha1(verifier), verifierHash.subarray(0, 20))) throw new WrongPassword();

	const length = u64(pkg, 0);
	const data = pkg.subarray(8, 8 + Math.floor((pkg.length - 8) / 16) * 16);
	if (length > data.length) throw new DamagedFile();
	const xlsx = (await ecbDecrypt(aes, data)).subarray(0, length);
	// Saved with agile encryption, which needs the password hashed again Excel 2010's way.
	const key = typeof password === "string" ? newKey(password, others) : { ...password, streams: others };
	return { xlsx, key: { ...key, standard: { salt: salt.slice(), secret } } };
}

// ---------- hashing ----------

/** The password hashed with its salt, then hashed again with a counter `count` times. */
function spin(h: HashName, salt: Uint8Array, password: string, count: number): Uint8Array {
	const pw = new Uint8Array(password.length * 2);
	for (let i = 0; i < password.length; i++) {
		pw[i * 2] = password.charCodeAt(i) & 0xff;
		pw[i * 2 + 1] = password.charCodeAt(i) >> 8;
	}
	let out = hash(h, concat(salt, pw));
	const buf = new Uint8Array(4 + out.length);
	const view = new DataView(buf.buffer);
	for (let i = 0; i < count; i++) {
		view.setUint32(0, i, true);
		buf.set(out, 4);
		out = hash(h, buf);
	}
	return out;
}

function hash(h: HashName, data: Uint8Array): Uint8Array {
	return h === "SHA-512" ? sha512(data) : h === "SHA-1" ? sha1(data) : h === "SHA-256" ? sha256(data) : sha384(data);
}

function hashName(attr: string): HashName | null {
	const n = attr?.toUpperCase().replace("-", "");
	return n === "SHA512" ? "SHA-512" : n === "SHA1" ? "SHA-1" : n === "SHA256" ? "SHA-256" : n === "SHA384" ? "SHA-384" : null;
}
const hashAttr = (h: HashName) => h.replace("-", "");

async function hmacOf(h: HashName, key: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
	const k = await subtle().importKey("raw", bs(key), { name: "HMAC", hash: h }, false, ["sign"]);
	return new Uint8Array(await subtle().sign("HMAC", k, bs(data)));
}

// ---------- AES ----------
// The browser's AES-CBC always pads with PKCS#7, and the workbook's blocks have no padding: an extra block, made to
// decrypt to a full block of padding, is added before decrypting, and the padding block encrypting adds is cut off.

const subtle = () => crypto.subtle;
/** TypeScript's name for bytes the browser's crypto takes. */
const bs = (b: Uint8Array) => b as Uint8Array<ArrayBuffer>;
const aesKey = (raw: Uint8Array) => subtle().importKey("raw", bs(raw), "AES-CBC", false, ["encrypt", "decrypt"]);

async function cbcEncrypt(key: CryptoKey, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
	const out = new Uint8Array(await subtle().encrypt({ name: "AES-CBC", iv: bs(iv) }, key, bs(data)));
	return out.subarray(0, data.length);
}

export async function cbcDecrypt(key: CryptoKey, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
	if (!data.length) return data;
	if (data.length % 16) throw new DamagedFile();
	// Encrypting nothing, chained from the last block, gives the block that decrypts to padding there.
	const tail = new Uint8Array(await subtle().encrypt({ name: "AES-CBC", iv: bs(data.subarray(data.length - 16)) }, key, new Uint8Array(0)));
	return new Uint8Array(await subtle().decrypt({ name: "AES-CBC", iv: bs(iv) }, key, bs(concat(data, tail))));
}

/** ECB, which the browser doesn't offer: decrypting as CBC from a zero IV, then undoing the chaining. */
async function ecbDecrypt(key: CryptoKey, data: Uint8Array): Promise<Uint8Array> {
	const out = await cbcDecrypt(key, new Uint8Array(16), data);
	for (let i = 16; i < out.length; i++) out[i]! ^= data[i - 16]!;
	return out;
}

// ---------- bytes ----------

/** An attribute the file has to have. */
function need(a: Record<string, string>, name: string): string {
	const v = a[name];
	if (v === undefined) throw new DamagedFile();
	return v;
}

function attrs(xml: string, tag: string): Record<string, string> | null {
	// With any namespace prefix, and either kind of quotes.
	const m = new RegExp(`<(?:[\\w.-]+:)?${tag}\\s([^>]*?)/?>`).exec(xml);
	if (!m) return null;
	const out: Record<string, string> = {};
	for (const a of (m[1] ?? "").matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) out[a[1]!] = a[2] ?? a[3] ?? "";
	return out;
}

/** Cut to `length` bytes, or padded to it with `fill`. */
function fit(b: Uint8Array, length: number, fill: number): Uint8Array {
	if (b.length >= length) return b.slice(0, length);
	const out = new Uint8Array(length).fill(fill);
	out.set(b);
	return out;
}

function padTo(b: Uint8Array, block: number): Uint8Array {
	if (b.length % block === 0) return b;
	const out = new Uint8Array(Math.ceil(b.length / block) * block);
	out.set(b);
	return out;
}

function concat(...parts: Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
	let at = 0;
	for (const p of parts) {
		out.set(p, at);
		at += p.length;
	}
	return out;
}

function same(a: Uint8Array, b: Uint8Array): boolean {
	if (a.length !== b.length) return false;
	let diff = 0;
	for (let i = 0; i < a.length; i++) diff |= a[i]! ^ b[i]!;
	return diff === 0;
}

const random = (n: number) => crypto.getRandomValues(new Uint8Array(n));
const u16 = (b: Uint8Array, at: number) => (b[at] ?? 0) | ((b[at + 1] ?? 0) << 8);
const u32 = (b: Uint8Array, at: number) => {
	if (at + 4 > b.length) throw new DamagedFile();
	return new DataView(b.buffer, b.byteOffset).getUint32(at, true);
};
function u64(b: Uint8Array, at: number): number {
	const v = new DataView(b.buffer, b.byteOffset);
	return v.getUint32(at, true) + v.getUint32(at + 4, true) * 0x100000000;
}
function setU64(b: Uint8Array, at: number, n: number): void {
	const v = new DataView(b.buffer, b.byteOffset);
	v.setUint32(at, n >>> 0, true);
	v.setUint32(at + 4, Math.floor(n / 0x100000000), true);
}

function bytes(hex: string): Uint8Array {
	return new Uint8Array(hex.match(/../g)!.map((h) => parseInt(h, 16)));
}

function base64(b: Uint8Array): string {
	let s = "";
	for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000));
	return btoa(s);
}

function unbase64(s: string | undefined): Uint8Array {
	if (!s) throw new DamagedFile();
	try {
		return Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
	} catch {
		throw new DamagedFile();
	}
}
