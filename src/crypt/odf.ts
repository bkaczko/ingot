// Password-protected OpenDocument files (LibreOffice's File › Save As › Save with password). LibreOffice 24.2 and
// later encrypt the whole package as one part, "encrypted-package", with AES-256-GCM and a key made with Argon2id;
// older versions (and other apps) encrypt each part on its own with AES-256-CBC and a key made with PBKDF2. A part is
// compressed (deflated) before it's encrypted. Both are opened, and a file is saved encrypted as it was.
import JSZip from "jszip";
import { deflateRaw } from "pako/lib/deflate";
import { Inflate } from "pako/lib/inflate";
import { argon2id } from "./argon2";
import { UnsupportedEncryption, WrongPassword, cbcDecrypt } from "./office";
import { sha1, sha256 } from "./sha";

const subtle = () => crypto.subtle;
const bs = (b: Uint8Array) => b as Uint8Array<ArrayBuffer>;
const b64 = (bytes: Uint8Array) => {
	let s = "";
	for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
	return btoa(s);
};
const unb64 = (s: string) => Uint8Array.from(atob(s.trim()), (c) => c.charCodeAt(0));
const random = (n: number) => crypto.getRandomValues(new Uint8Array(n));

/** How one encrypted part was encrypted, from the manifest. */
interface Encryption {
	/** The manifest's file-entry element, as text. */
	entry: string;
	path: string;
	algorithm: "cbc" | "gcm";
	iv: Uint8Array;
	startKey: "SHA-256" | "SHA-1";
	derivation: { kind: "pbkdf2"; iterations: number } | { kind: "argon2id"; t: number; m: number; p: number };
	salt: Uint8Array;
	keySize: number;
	checksum?: { type: "SHA-256" | "SHA-1"; value: string };
}

/** The key(s) a password-protected .ods file was unlocked with, by the salt they were made with. */
export interface OdsKey {
	keys: Map<string, Uint8Array>;
	/** The salt (base64) of a key Ingot made for a new password, which the file is saved with as LibreOffice saves one. */
	fresh?: string;
}

/** The Argon2id settings LibreOffice 24.2 and later make a document's key with. */
const ARGON2 = { t: 3, m: 65536, p: 4 };

const attr = (src: string, name: string) => new RegExp(`\\b${name}\\s*=\\s*"([^"]*)"`).exec(src)?.[1];

function encryptions(manifest: string): Encryption[] {
	const out: Encryption[] = [];
	for (const m of manifest.matchAll(/<manifest:file-entry\b[^>]*?(?:\/>|>[\s\S]*?<\/manifest:file-entry>)/g)) {
		const entry = m[0];
		if (!/encryption-data/.test(entry)) continue;
		const path = attr(/<manifest:file-entry\b[^>]*>/.exec(entry)![0], "manifest:full-path") ?? "";
		const alg = /<manifest:algorithm\b([^>]*)>/.exec(entry)?.[1] ?? "";
		const start = /<manifest:start-key-generation\b([^>]*)>/.exec(entry)?.[1];
		const derive = /<manifest:key-derivation\b([^>]*)>/.exec(entry)?.[1] ?? "";
		const algName = attr(alg, "manifest:algorithm-name") ?? "";
		const algorithm = /aes256-cbc$/.test(algName) ? "cbc" : /aes256-gcm$/.test(algName) ? "gcm" : undefined;
		if (!algorithm) throw new UnsupportedEncryption(/blowfish/i.test(algName) ? "Blowfish encryption (OpenOffice 3.1 and older)" : `${algName} encryption`);
		const startName = start ? attr(start, "manifest:start-key-generation-name") ?? "" : "SHA1";
		const startKey = /sha256$/i.test(startName) ? "SHA-256" : /sha1$/i.test(startName) ? "SHA-1" : undefined;
		if (!startKey) throw new UnsupportedEncryption(`${startName} keys`);
		const deriveName = attr(derive, "manifest:key-derivation-name") ?? "";
		const derivation = /pbkdf2$/i.test(deriveName)
			? { kind: "pbkdf2" as const, iterations: Number(attr(derive, "manifest:iteration-count")) }
			: /argon2id$/i.test(deriveName)
				? { kind: "argon2id" as const, t: Number(attr(derive, "loext:argon2-iterations")), m: Number(attr(derive, "loext:argon2-memory")), p: Number(attr(derive, "loext:argon2-lanes")) }
				: undefined;
		if (!derivation) throw new UnsupportedEncryption(`${deriveName} keys`);
		const checksumType = attr(alg, "manifest:checksum-type") ?? attr(/<manifest:encryption-data\b([^>]*)>/.exec(entry)?.[1] ?? "", "manifest:checksum-type");
		const checksum = attr(/<manifest:encryption-data\b([^>]*)>/.exec(entry)?.[1] ?? "", "manifest:checksum");
		out.push({
			entry, path, algorithm, startKey, derivation,
			iv: unb64(attr(alg, "manifest:initialisation-vector") ?? ""),
			salt: unb64(attr(derive, "manifest:salt") ?? ""),
			keySize: Number(attr(derive, "manifest:key-size") ?? 16),
			checksum: checksumType && checksum ? { type: /sha256/i.test(checksumType) ? "SHA-256" : "SHA-1", value: checksum } : undefined,
		});
	}
	return out;
}

/** Whether these .ods bytes are password-protected. */
export async function isEncryptedOds(bytes: Uint8Array): Promise<boolean> {
	try {
		const manifest = await (await JSZip.loadAsync(bytes)).file("META-INF/manifest.xml")?.async("string");
		return !!manifest && /encryption-data/.test(manifest);
	} catch {
		return false;
	}
}

async function deriveKey(password: string, e: Encryption): Promise<Uint8Array> {
	const utf8 = new TextEncoder().encode(password);
	const start = e.startKey === "SHA-256" ? sha256(utf8) : sha1(utf8);
	if (e.derivation.kind === "argon2id") return argon2id(start, e.salt, { t: e.derivation.t, m: e.derivation.m, p: e.derivation.p, length: e.keySize });
	const iterations = e.derivation.iterations;
	if (!(iterations > 0 && iterations <= 10_000_000)) throw new UnsupportedEncryption("these key settings");
	const base = await subtle().importKey("raw", bs(start), "PBKDF2", false, ["deriveBits"]);
	return new Uint8Array(await subtle().deriveBits({ name: "PBKDF2", hash: "SHA-1", salt: bs(e.salt), iterations }, base, e.keySize * 8));
}

/** One part decrypted (still compressed). Throws WrongPassword if the key doesn't open it. */
async function decryptPart(e: Encryption, key: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
	if (e.algorithm === "gcm") {
		const k = await subtle().importKey("raw", bs(key), "AES-GCM", false, ["decrypt"]);
		try {
			// As XML Encryption 1.1 has it: the IV, then the ciphertext and its tag.
			return new Uint8Array(await subtle().decrypt({ name: "AES-GCM", iv: bs(data.subarray(0, 12)), tagLength: 128 }, k, bs(data.subarray(12))));
		} catch {
			throw new WrongPassword();
		}
	}
	const k = await subtle().importKey("raw", bs(key), "AES-CBC", false, ["encrypt", "decrypt"]);
	if (!data.length || data.length % 16) throw new Error("The file is damaged.");
	const padded = await cbcDecrypt(k, e.iv, data);
	const pad = padded[padded.length - 1]!;
	if (e.checksum) {
		const first = padded.subarray(0, Math.min(1024, padded.length - (pad >= 1 && pad <= 16 ? pad : 0)));
		if (b64(e.checksum.type === "SHA-256" ? sha256(first) : sha1(first)) !== e.checksum.value) throw new WrongPassword();
	}
	if (pad < 1 || pad > 16) throw new WrongPassword();
	return padded.subarray(0, padded.length - pad);
}

/** Most a part may inflate to, so a forged one can't fill the memory. */
const MAX_PART = 512 * 1024 * 1024;

/** A decrypted part, inflated (or as it is, if it was stored without compression). */
function inflate(data: Uint8Array): Uint8Array {
	const chunks: Uint8Array[] = [];
	let size = 0;
	const z = new Inflate({ raw: true });
	z.onData = (chunk) => {
		size += chunk.length;
		if (size > MAX_PART) throw new Error("The file is too big for Ingot to open.");
		chunks.push(chunk);
	};
	z.push(data, true);
	if (z.err || !z.ended) return data;
	const out = new Uint8Array(size);
	let at = 0;
	for (const c of chunks) {
		out.set(c, at);
		at += c.length;
	}
	return out;
}

/** Unlocks a password-protected .ods file: its key(s), or WrongPassword. */
export async function unlockOds(bytes: Uint8Array, password: string): Promise<OdsKey> {
	const zip = await JSZip.loadAsync(bytes);
	const parts = encryptions(await zip.file("META-INF/manifest.xml")!.async("string"));
	const keys = new Map<string, Uint8Array>();
	// Checking the smallest part is enough: the same password made every key.
	const first = [...parts].sort((a, b) => (/content\.xml$|encrypted-package$/.test(b.path) ? 1 : 0) - (/content\.xml$|encrypted-package$/.test(a.path) ? 1 : 0))[0];
	if (!first) throw new WrongPassword();
	for (const e of parts) {
		const id = b64(e.salt);
		if (!keys.has(id)) keys.set(id, await deriveKey(password, e));
	}
	const data = await zip.file(first.path)?.async("uint8array");
	if (!data) throw new Error("The file is damaged.");
	await decryptPart(first, keys.get(b64(first.salt))!, data);
	return { keys };
}

/** A password-protected .ods file as a plain one, with the key it was unlocked with. */
export async function decryptOds(bytes: Uint8Array, key: OdsKey): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(bytes);
	let manifest = await zip.file("META-INF/manifest.xml")!.async("string");
	const parts = encryptions(manifest);
	const keyOf = (e: Encryption) => {
		const k = key.keys.get(b64(e.salt));
		if (!k) throw new WrongPassword();
		return k;
	};
	const whole = parts.find((e) => e.path === "encrypted-package");
	if (whole) return inflate(await decryptPart(whole, keyOf(whole), await zip.file(whole.path)!.async("uint8array")));
	for (const e of parts) {
		const file = zip.file(e.path);
		if (!file) continue;
		zip.file(e.path, inflate(await decryptPart(e, keyOf(e), await file.async("uint8array"))));
		manifest = manifest.replace(e.entry, e.entry.replace(/<manifest:encryption-data\b[\s\S]*?<\/manifest:encryption-data>/, "").replace(/\s+manifest:size="\d+"/, ""));
	}
	zip.file("META-INF/manifest.xml", manifest);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** A plain .ods file encrypted again as `like` (the file as it was) is, with the key it was unlocked with: new IVs. */
export async function encryptOds(plain: Uint8Array, like: Uint8Array, key: OdsKey): Promise<Uint8Array> {
	const was = await JSZip.loadAsync(like);
	const wasManifest = await was.file("META-INF/manifest.xml")!.async("string");
	const parts = encryptions(wasManifest);
	const whole = parts.find((e) => e.path === "encrypted-package");
	const keyOf = (e: Encryption) => {
		const k = key.keys.get(b64(e.salt));
		if (!k) throw new WrongPassword();
		return k;
	};
	if (whole) {
		const iv = random(12);
		const k = await subtle().importKey("raw", bs(keyOf(whole)), "AES-GCM", false, ["encrypt"]);
		const sealed = new Uint8Array(await subtle().encrypt({ name: "AES-GCM", iv: bs(iv), tagLength: 128 }, k, bs(deflateRaw(plain))));
		const data = new Uint8Array(12 + sealed.length);
		data.set(iv);
		data.set(sealed, 12);
		const entry = whole.entry.replace(/(manifest:initialisation-vector=")[^"]*"/, `$1${b64(iv)}"`).replace(/(manifest:size=")\d+"/, `$1${plain.length}"`);
		const out = new JSZip();
		out.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
		out.file("encrypted-package", data, { compression: "STORE" });
		out.file("META-INF/manifest.xml", wasManifest.replace(whole.entry, entry));
		return out.generateAsync({ type: "uint8array", compression: "DEFLATE" });
	}
	// Each part that was encrypted is encrypted again; the plain file's manifest gets the encryption data back.
	const zip = await JSZip.loadAsync(plain);
	let manifest = await zip.file("META-INF/manifest.xml")!.async("string");
	const template = parts.find((e) => /content\.xml$/.test(e.path)) ?? parts[0];
	if (!template) return plain;
	const encrypt = new Set(parts.map((e) => e.path));
	const open = new Set([...wasManifest.matchAll(/manifest:full-path="([^"]*)"/g)].map((m) => m[1]!).filter((p) => !encrypt.has(p) && !/\.xml$/.test(p)));
	for (const m of manifest.matchAll(/<manifest:file-entry\b[^>]*?(?:\/>|>[\s\S]*?<\/manifest:file-entry>)/g)) {
		const path = attr(m[0], "manifest:full-path") ?? "";
		// Everything else that's new too, such as a picture put in; what the file itself left unencrypted stays so.
		if (!path.startsWith("META-INF/") && path !== "mimetype" && !open.has(path) && zip.file(path)) encrypt.add(path);
	}
	for (const path of encrypt) {
		const file = zip.file(path);
		if (!file) continue;
		const e = parts.find((p) => p.path === path) ?? template;
		const raw = await file.async("uint8array");
		const compressed = deflateRaw(raw);
		const iv = random(16);
		const k = await subtle().importKey("raw", bs(keyOf(e)), "AES-CBC", false, ["encrypt"]);
		const data = new Uint8Array(await subtle().encrypt({ name: "AES-CBC", iv: bs(iv) }, k, bs(compressed)));
		const first = compressed.subarray(0, 1024);
		const checksum = e.checksum ? b64(e.checksum.type === "SHA-256" ? sha256(first) : sha1(first)) : "";
		const data0 = /<manifest:encryption-data\b[\s\S]*?<\/manifest:encryption-data>/.exec(e.entry)![0]
			.replace(/(manifest:initialisation-vector=")[^"]*"/, `$1${b64(iv)}"`)
			.replace(/(manifest:checksum=")[^"]*"/, `$1${checksum}"`);
		zip.file(path, data, { compression: "STORE" });
		const at = new RegExp(`<manifest:file-entry\\b[^>]*manifest:full-path="${path.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}"[^>]*?(?:/>|>[\\s\\S]*?</manifest:file-entry>)`).exec(manifest);
		if (!at) continue;
		const open = /<manifest:file-entry\b[^>]*?(?=\/?>)/.exec(at[0])![0].replace(/\s+manifest:size="\d+"/, "");
		manifest = manifest.replace(at[0], `${open} manifest:size="${raw.length}">${data0}</manifest:file-entry>`);
	}
	zip.file("META-INF/manifest.xml", manifest);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/**
 * A key for a new password, made as LibreOffice 24.2 and later make one (Argon2id from the password's SHA-256). The
 * keys the file had are kept with it, so a version saved before (put back by undo) can still be read.
 */
export async function newOdsKey(password: string, old?: OdsKey): Promise<OdsKey> {
	const salt = random(16);
	const key = argon2id(sha256(new TextEncoder().encode(password)), salt, { ...ARGON2, length: 32 });
	const keys = new Map(old?.keys);
	keys.set(b64(salt), key);
	return { keys, fresh: b64(salt) };
}

/**
 * A plain .ods file encrypted with a key from newOdsKey, as LibreOffice 24.2 and later save one with a password: the
 * whole package deflated and sealed with AES-256-GCM as one part, "encrypted-package", beside the mimetype and a
 * manifest saying how.
 */
export async function lockOds(plain: Uint8Array, key: OdsKey): Promise<Uint8Array> {
	const salt = key.fresh;
	const k = salt ? key.keys.get(salt) : undefined;
	if (!salt || !k) throw new WrongPassword();
	const iv = random(12);
	const aes = await subtle().importKey("raw", bs(k), "AES-GCM", false, ["encrypt"]);
	const sealed = new Uint8Array(await subtle().encrypt({ name: "AES-GCM", iv: bs(iv), tagLength: 128 }, aes, bs(deflateRaw(plain))));
	const data = new Uint8Array(12 + sealed.length);
	data.set(iv);
	data.set(sealed, 12);
	const manifest = '<?xml version="1.0" encoding="UTF-8"?>\n'
		+ '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.4" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0">\n'
		+ ` <manifest:file-entry manifest:full-path="encrypted-package" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet" manifest:size="${plain.length}">\n`
		+ "  <manifest:encryption-data>\n"
		+ `   <manifest:algorithm manifest:algorithm-name="http://www.w3.org/2009/xmlenc11#aes256-gcm" manifest:initialisation-vector="${b64(iv)}"/>\n`
		+ '   <manifest:start-key-generation manifest:start-key-generation-name="http://www.w3.org/2001/04/xmlenc#sha256" manifest:key-size="32"/>\n'
		+ `   <manifest:key-derivation manifest:key-derivation-name="urn:org:documentfoundation:names:experimental:office:manifest:argon2id" loext:argon2-iterations="${ARGON2.t}" loext:argon2-memory="${ARGON2.m}" loext:argon2-lanes="${ARGON2.p}" manifest:salt="${salt}" manifest:key-size="32"/>\n`
		+ "  </manifest:encryption-data>\n"
		+ " </manifest:file-entry>\n"
		+ "</manifest:manifest>\n";
	const out = new JSZip();
	out.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	out.file("encrypted-package", data, { compression: "STORE" });
	out.file("META-INF/manifest.xml", manifest, { createFolders: false });
	return out.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
