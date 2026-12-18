// Password-protected old Excel workbooks (.xls): Excel 97-2003 encrypted the records of the workbook stream with RC4,
// keyed from the password with MD5 ("RC4") or, from Excel 2002, SHA-1 ("RC4 CryptoAPI"). Older files, and Excel's
// "weak" option, use XOR obfuscation. [MS-XLS] 2.2.10, [MS-OFFCRYPTO] 2.3.5-2.3.7.
import { sha1 } from "./sha";
import { WrongPassword, UnsupportedEncryption } from "./office";

/** What opens an encrypted .xls workbook again: the key made from its password, never the password itself. */
export type XlsKey =
	| { kind: "rc4"; hash: Uint8Array }
	| { kind: "cryptoapi"; hash: Uint8Array; keyBytes: number }
	| { kind: "xor"; array: Uint8Array };

const FILEPASS = 0x002f;
/** Records Excel leaves unencrypted: BOF, FILEPASS, UsrExcl, FileLock, InterfaceHdr, RRDInfo, RRDHead. */
const PLAIN = new Set([0x0809, 0x0209, 0x0409, 0x0009, FILEPASS, 0x0194, 0x0195, 0x00e1, 0x0196, 0x0138]);
const BOUNDSHEET = 0x0085;
const BLOCK = 1024;

/** Where the workbook stream's FILEPASS record is, if it has one. */
export function filePass(stream: Uint8Array): { at: number; length: number } | null {
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	for (let at = 0; at + 4 <= stream.length;) {
		const type = view.getUint16(at, true), length = view.getUint16(at + 2, true);
		if (type === FILEPASS) return { at, length };
		// FILEPASS comes straight after the workbook's BOF and a few records; past the sheets list it isn't there.
		if (type === BOUNDSHEET || at + 4 + length > stream.length) return null;
		at += 4 + length;
	}
	return null;
}

/** The key for the workbook stream's encryption, from its password; throws WrongPassword if it isn't the one. */
export function xlsKey(stream: Uint8Array, password: string): XlsKey {
	const fp = filePass(stream);
	if (!fp) throw new UnsupportedEncryption("no encryption");
	const d = stream.subarray(fp.at + 4, fp.at + 4 + fp.length);
	const view = new DataView(d.buffer, d.byteOffset, d.byteLength);
	if (d.length < 4) throw new UnsupportedEncryption("a damaged encryption record");
	// XOR: in Excel 95 and earlier the record is just a key and a check of the password; later it starts with a 0.
	const xorCheck = d.length === 4 ? 2 : view.getUint16(0, true) === 0 && d.length >= 6 ? 4 : -1;
	if (xorCheck >= 0) {
		// Only the first 15 characters count, each as one byte.
		const bytes = Array.from(password.slice(0, 15), (c) => c.charCodeAt(0) & 255);
		if (!bytes.length || xorVerifier(bytes) !== view.getUint16(xorCheck, true)) throw new WrongPassword();
		return { kind: "xor", array: xorArray(bytes) };
	}
	if (d.length < 6) throw new UnsupportedEncryption("a damaged encryption record");
	const major = view.getUint16(2, true), minor = view.getUint16(4, true);
	const pw = utf16(password.slice(0, 255));
	if (major === 1 && minor === 1) {
		if (d.length < 54) throw new UnsupportedEncryption("a damaged encryption record");
		const salt = d.subarray(6, 22), verifier = d.subarray(22, 38), verifierHash = d.subarray(38, 54);
		const h0 = md5(pw).subarray(0, 5);
		const buffer = new Uint8Array(21 * 16);
		for (let i = 0; i < 16; i++) {
			buffer.set(h0, i * 21);
			buffer.set(salt, i * 21 + 5);
		}
		const key: XlsKey = { kind: "rc4", hash: md5(buffer).subarray(0, 5) };
		const plain = rc4(blockKey(key, 0), concat(verifier, verifierHash));
		if (!same(md5(plain.subarray(0, 16)), plain.subarray(16, 32))) throw new WrongPassword();
		return key;
	}
	if ((major === 2 || major === 3 || major === 4) && minor === 2) {
		const headerSize = d.length >= 14 ? view.getUint32(10, true) : 0;
		const header = 14;
		if (headerSize < 32 || d.length < header + headerSize + 4) throw new UnsupportedEncryption("a damaged encryption record");
		const algId = view.getUint32(header + 8, true), bits = view.getUint32(header + 16, true) || 40;
		// RC4 (0x6801), the only cipher Excel used here; 40 to 128 bits in steps of 8.
		if (algId !== 0x6801 && algId !== 0) throw new UnsupportedEncryption(`cipher ${algId.toString(16)}`);
		if (bits < 40 || bits > 128 || bits % 8) throw new UnsupportedEncryption(`a ${bits}-bit key`);
		const v = header + headerSize;
		const saltSize = view.getUint32(v, true);
		if (saltSize !== 16 || d.length < v + 4 + 16 + 16 + 4 + 20) throw new UnsupportedEncryption("a damaged encryption record");
		const salt = d.subarray(v + 4, v + 20), verifier = d.subarray(v + 20, v + 36), verifierHash = d.subarray(v + 40, v + 60);
		const key: XlsKey = { kind: "cryptoapi", hash: sha1(concat(salt, pw)), keyBytes: bits / 8 };
		const plain = rc4(blockKey(key, 0), concat(verifier, verifierHash));
		if (!same(sha1(plain.subarray(0, 16)), plain.subarray(16, 36))) throw new WrongPassword();
		return key;
	}
	throw new UnsupportedEncryption(`version ${major}.${minor}`);
}

/**
 * The workbook stream with its records decrypted and its FILEPASS record made one SheetJS passes over, so it reads as a
 * workbook that was never encrypted. Records keep their places, so offsets to sheets still hold.
 */
export function decryptXlsStream(stream: Uint8Array, key: XlsKey): Uint8Array {
	const out = stream.slice();
	const view = new DataView(out.buffer, out.byteOffset, out.byteLength);
	let block = -1, pad: Uint8Array = new Uint8Array(0);
	// The key stream runs over the whole stream from its start, record headers included, and starts again every 1024 bytes.
	const at = (p: number) => {
		const b = Math.floor(p / BLOCK);
		if (b !== block && key.kind !== "xor") {
			block = b;
			pad = rc4(blockKey(key, b), new Uint8Array(BLOCK));
		}
		return pad[p % BLOCK]!;
	};
	let after = false;
	for (let r = 0; r + 4 <= out.length;) {
		const type = view.getUint16(r, true), length = view.getUint16(r + 2, true);
		const end = Math.min(r + 4 + length, out.length);
		if (after && !PLAIN.has(type)) {
			// A sheet's place in the stream stays as it is.
			for (let p = r + 4 + (type === BOUNDSHEET ? 4 : 0); p < end; p++) {
				if (key.kind !== "xor") out[p] = out[p]! ^ at(p);
				else {
					// XOR: the array's place runs on from the record's end, and each byte's bits were turned.
					const x = out[p]! ^ key.array[(p + length) % 16]!;
					out[p] = ((x << 3) | (x >> 5)) & 255;
				}
			}
		}
		if (type === FILEPASS && !after) {
			after = true;
			// InterfaceEnd, which SheetJS reads and ignores, whatever it holds.
			view.setUint16(r, 0x00e2, true);
		}
		r = end;
	}
	return out;
}

function blockKey(key: Exclude<XlsKey, { kind: "xor" }>, block: number): Uint8Array {
	const n = new Uint8Array(4);
	new DataView(n.buffer).setUint32(0, block, true);
	if (key.kind === "rc4") return md5(concat(key.hash, n));
	const k = sha1(concat(key.hash, n)).subarray(0, key.keyBytes);
	// A 40-bit key is used as 128 bits, the rest zeros.
	if (key.keyBytes === 5) {
		const padded = new Uint8Array(16);
		padded.set(k);
		return padded;
	}
	return k;
}

// ---------- XOR obfuscation ([MS-OFFCRYPTO] 2.3.7; SheetJS's own copy of this gets the padding and index wrong) ----------

const PAD = [0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00];
const INITIAL = [0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9, 0x280c, 0xa96a, 0x4ec3];
const MATRIX = [0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09, 0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7, 0x9dcf, 0x2bbf, 0x4563, 0x8ac6,
	0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0, 0x0375, 0x06ea, 0x0dd4, 0x1ba8, 0x3750, 0x6ea0, 0xdd40, 0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a,
	0x44d5, 0x6f45, 0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a, 0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc, 0x5fd9, 0x47d3, 0x8fa6, 0x0f6d,
	0x1eda, 0x3db4, 0x7b68, 0xf6d0, 0xb861, 0x60e3, 0xc1c6, 0x93ad, 0x377b, 0x6ef6, 0xddec, 0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10,
	0xaa51, 0x4483, 0x8906, 0x022d, 0x045a, 0x08b4, 0x1168, 0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c, 0x3730, 0x6e60, 0xdcc0, 0xa9a1,
	0x4363, 0x86c6, 0x1dad, 0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373, 0x06e6, 0x0dcc, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4];

/** The two bytes Excel keeps to check an XOR password. */
function xorVerifier(password: number[]): number {
	let v = 0;
	for (const b of [password.length, ...password].reverse()) v = ((((v & 0x4000) ? 1 : 0) | ((v << 1) & 0x7fff)) ^ b);
	return v ^ 0xce4b;
}

function xorArray(password: number[]): Uint8Array {
	let key = INITIAL[password.length - 1]!, at = 0x68;
	for (let i = password.length - 1; i >= 0; i--) {
		let ch = password[i]!;
		for (let j = 0; j < 7; j++, ch *= 2, at--) if (ch & 0x40) key ^= MATRIX[at]!;
	}
	const ror = (b: number) => ((b >> 1) | (b << 7)) & 255;
	const high = key >> 8, low = key & 255;
	const out = new Uint8Array(16);
	let i = password.length;
	if (i & 1) {
		out[i] = ror(PAD[0]! ^ high);
		i--;
		out[i] = ror(password[password.length - 1]! ^ low);
	}
	while (i > 0) {
		i--;
		out[i] = ror(password[i]! ^ high);
		i--;
		out[i] = ror(password[i]! ^ low);
	}
	for (let n = 15, pad = 15 - password.length; pad > 0;) {
		out[n--] = ror(PAD[pad--]! ^ high);
		out[n--] = ror(PAD[pad--]! ^ low);
	}
	return out;
}

function rc4(key: Uint8Array, data: Uint8Array): Uint8Array {
	const s = new Uint8Array(256);
	for (let i = 0; i < 256; i++) s[i] = i;
	for (let i = 0, j = 0; i < 256; i++) {
		j = (j + s[i]! + key[i % key.length]!) & 255;
		[s[i], s[j]] = [s[j]!, s[i]!];
	}
	const out = new Uint8Array(data.length);
	for (let n = 0, i = 0, j = 0; n < data.length; n++) {
		i = (i + 1) & 255;
		j = (j + s[i]!) & 255;
		[s[i], s[j]] = [s[j]!, s[i]!];
		out[n] = data[n]! ^ s[(s[i]! + s[j]!) & 255]!;
	}
	return out;
}

const utf16 = (text: string) => {
	const out = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i++) {
		out[i * 2] = text.charCodeAt(i) & 255;
		out[i * 2 + 1] = text.charCodeAt(i) >> 8;
	}
	return out;
};

const concat = (a: Uint8Array, b: Uint8Array) => {
	const out = new Uint8Array(a.length + b.length);
	out.set(a);
	out.set(b, a.length);
	return out;
};

const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i]);

const S = [7, 12, 17, 22, 5, 9, 14, 20, 4, 11, 16, 23, 6, 10, 15, 21];
const K = Array.from({ length: 64 }, (_, i) => Math.floor(Math.abs(Math.sin(i + 1)) * 2 ** 32) | 0);

/** MD5, which only this old encryption uses (the browser's own hashing has none). */
export function md5(data: Uint8Array): Uint8Array {
	const length = ((data.length + 8) >> 6) * 64 + 64;
	const bytes = new Uint8Array(length);
	bytes.set(data);
	bytes[data.length] = 0x80;
	const bits = data.length * 8;
	const view = new DataView(bytes.buffer);
	view.setUint32(length - 8, bits >>> 0, true);
	view.setUint32(length - 4, Math.floor(bits / 2 ** 32), true);
	let a0 = 0x67452301, b0 = 0xefcdab89 | 0, c0 = 0x98badcfe | 0, d0 = 0x10325476;
	const m = new Int32Array(16);
	for (let o = 0; o < length; o += 64) {
		for (let i = 0; i < 16; i++) m[i] = view.getInt32(o + i * 4, true);
		let a = a0, b = b0, c = c0, d = d0;
		for (let i = 0; i < 64; i++) {
			let f: number, g: number;
			if (i < 16) {
				f = (b & c) | (~b & d);
				g = i;
			} else if (i < 32) {
				f = (d & b) | (~d & c);
				g = (5 * i + 1) % 16;
			} else if (i < 48) {
				f = b ^ c ^ d;
				g = (3 * i + 5) % 16;
			} else {
				f = c ^ (b | ~d);
				g = (7 * i) % 16;
			}
			const sum = (a + f + K[i]! + m[g]!) | 0;
			const s = S[(i >> 4) * 4 + (i % 4)]!;
			a = d;
			d = c;
			c = b;
			b = (b + ((sum << s) | (sum >>> (32 - s)))) | 0;
		}
		a0 = (a0 + a) | 0;
		b0 = (b0 + b) | 0;
		c0 = (c0 + c) | 0;
		d0 = (d0 + d) | 0;
	}
	const out = new Uint8Array(16);
	const ov = new DataView(out.buffer);
	[a0, b0, c0, d0].forEach((w, i) => ov.setInt32(i * 4, w, true));
	return out;
}
