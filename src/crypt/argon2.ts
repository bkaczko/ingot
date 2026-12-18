// Argon2id (RFC 9106), the password hash LibreOffice 24.2 and later encrypt documents with, and BLAKE2b (RFC 7693),
// which it's built on. 64-bit words are held as pairs of 32-bit halves (low, high), as in sha.ts.

const IV = new Uint32Array([
	0xf3bcc908, 0x6a09e667, 0x84caa73b, 0xbb67ae85, 0xfe94f82b, 0x3c6ef372, 0x5f1d36f1, 0xa54ff53a,
	0xade682d1, 0x510e527f, 0x2b3e6c1f, 0x9b05688c, 0xfb41bd6b, 0x1f83d9ab, 0x137e2179, 0x5be0cd19,
]);

const SIGMA = [
	[0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15], [14, 10, 4, 8, 9, 15, 13, 6, 1, 12, 0, 2, 11, 7, 5, 3],
	[11, 8, 12, 0, 5, 2, 15, 13, 10, 14, 3, 6, 7, 1, 9, 4], [7, 9, 3, 1, 13, 12, 11, 14, 2, 6, 5, 10, 4, 0, 15, 8],
	[9, 0, 5, 7, 2, 4, 10, 15, 14, 1, 11, 12, 6, 8, 3, 13], [2, 12, 6, 10, 0, 11, 8, 3, 4, 13, 7, 5, 15, 14, 1, 9],
	[12, 5, 1, 15, 14, 13, 4, 10, 0, 7, 6, 3, 9, 2, 8, 11], [13, 11, 7, 14, 12, 1, 3, 9, 5, 0, 15, 4, 8, 6, 2, 10],
	[6, 15, 14, 9, 11, 3, 0, 8, 12, 2, 13, 7, 1, 4, 10, 5], [10, 2, 8, 4, 7, 6, 1, 5, 15, 11, 9, 14, 3, 12, 13, 0],
	[0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15], [14, 10, 4, 8, 9, 15, 13, 6, 1, 12, 0, 2, 11, 7, 5, 3],
];

/** v[a] += v[b] (64-bit words at word indexes a and b). */
function add(v: Uint32Array, a: number, b: number): void {
	const lo = v[2 * a]! + v[2 * b]!;
	v[2 * a + 1] = v[2 * a + 1]! + v[2 * b + 1]! + (lo >= 0x100000000 ? 1 : 0);
	v[2 * a] = lo;
}

/** v[a] = (v[a] ^ v[b]) rotated right by n. */
function xorRotr(v: Uint32Array, a: number, b: number, n: number): void {
	const lo = v[2 * a]! ^ v[2 * b]!, hi = v[2 * a + 1]! ^ v[2 * b + 1]!;
	if (n === 32) {
		v[2 * a] = hi;
		v[2 * a + 1] = lo;
	} else if (n < 32) {
		v[2 * a] = (lo >>> n) | (hi << (32 - n));
		v[2 * a + 1] = (hi >>> n) | (lo << (32 - n));
	} else {
		n -= 32;
		v[2 * a] = (hi >>> n) | (lo << (32 - n));
		v[2 * a + 1] = (lo >>> n) | (hi << (32 - n));
	}
}

class Blake2b {
	private h = new Uint32Array(16);
	private buf = new Uint8Array(128);
	private fill = 0;
	private t = 0;
	private v = new Uint32Array(32);
	private m = new Uint32Array(32);

	constructor(private outLen: number) {
		this.h.set(IV);
		this.h[0]! ^= 0x01010000 ^ outLen;
	}

	update(data: Uint8Array): this {
		for (const byte of data) {
			if (this.fill === 128) {
				this.t += 128;
				this.compress(false);
				this.fill = 0;
			}
			this.buf[this.fill++] = byte;
		}
		return this;
	}

	digest(): Uint8Array {
		this.t += this.fill;
		this.buf.fill(0, this.fill);
		this.compress(true);
		const out = new Uint8Array(this.outLen);
		for (let i = 0; i < this.outLen; i++) out[i] = this.h[i >> 2]! >>> (8 * (i & 3));
		return out;
	}

	private compress(last: boolean): void {
		const { v, m, h, buf } = this;
		for (let i = 0; i < 32; i++) m[i] = buf[4 * i]! | (buf[4 * i + 1]! << 8) | (buf[4 * i + 2]! << 16) | (buf[4 * i + 3]! << 24);
		v.set(h);
		v.set(IV, 16);
		v[24]! ^= this.t >>> 0;
		v[25]! ^= Math.floor(this.t / 0x100000000);
		if (last) {
			v[28] = ~v[28]!;
			v[29] = ~v[29]!;
		}
		const mix = (a: number, b: number, c: number, d: number, i: number, j: number) => {
			add(v, a, b);
			addWord(v, a, m[2 * i]!, m[2 * i + 1]!);
			xorRotr(v, d, a, 32);
			add(v, c, d);
			xorRotr(v, b, c, 24);
			add(v, a, b);
			addWord(v, a, m[2 * j]!, m[2 * j + 1]!);
			xorRotr(v, d, a, 16);
			add(v, c, d);
			xorRotr(v, b, c, 63);
		};
		for (const s of SIGMA) {
			mix(0, 4, 8, 12, s[0]!, s[1]!);
			mix(1, 5, 9, 13, s[2]!, s[3]!);
			mix(2, 6, 10, 14, s[4]!, s[5]!);
			mix(3, 7, 11, 15, s[6]!, s[7]!);
			mix(0, 5, 10, 15, s[8]!, s[9]!);
			mix(1, 6, 11, 12, s[10]!, s[11]!);
			mix(2, 7, 8, 13, s[12]!, s[13]!);
			mix(3, 4, 9, 14, s[14]!, s[15]!);
		}
		for (let i = 0; i < 16; i++) h[i]! ^= v[i]! ^ v[i + 16]!;
	}
}

/** v[a] += the 64-bit word (lo, hi). */
function addWord(v: Uint32Array, a: number, lo: number, hi: number): void {
	const sum = v[2 * a]! + lo;
	v[2 * a + 1] = v[2 * a + 1]! + hi + (sum >= 0x100000000 ? 1 : 0);
	v[2 * a] = sum;
}

export const blake2b = (data: Uint8Array, outLen = 64): Uint8Array => new Blake2b(outLen).update(data).digest();

const le32 = (n: number) => new Uint8Array([n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff]);

function concat(...parts: Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
	let at = 0;
	for (const p of parts) {
		out.set(p, at);
		at += p.length;
	}
	return out;
}

/** Argon2's variable-length hash H'. */
function hPrime(x: Uint8Array, outLen: number): Uint8Array {
	const input = concat(le32(outLen), x);
	if (outLen <= 64) return blake2b(input, outLen);
	const out = new Uint8Array(outLen);
	let v = blake2b(input);
	let at = 0;
	while (outLen - at > 64) {
		out.set(v.subarray(0, 32), at);
		at += 32;
		if (outLen - at > 64) v = blake2b(v);
	}
	out.set(blake2b(v, outLen - at), at);
	return out;
}

// ---------- the block function ----------

/** a = a + b + 2·lo(a)·lo(b) (64-bit, words at indexes a and b of v). */
function blaMka(v: Uint32Array, a: number, b: number): void {
	const x = v[2 * a]!, y = v[2 * b]!;
	const x0 = x & 0xffff, x1 = x >>> 16, y0 = y & 0xffff, y1 = y >>> 16;
	const p0 = x0 * y0, p1 = x0 * y1, p2 = x1 * y0, p3 = x1 * y1;
	const mid = (p0 >>> 16) + (p1 & 0xffff) + (p2 & 0xffff);
	let hi = p3 + (p1 >>> 16) + (p2 >>> 16) + (mid >>> 16);
	let lo = (((mid & 0xffff) << 16) | (p0 & 0xffff)) >>> 0;
	hi = ((hi << 1) | (lo >>> 31)) >>> 0;
	lo = (lo << 1) >>> 0;
	let sumLo = x + v[2 * b]!;
	let sumHi = v[2 * a + 1]! + v[2 * b + 1]! + (sumLo >= 0x100000000 ? 1 : 0);
	sumLo >>>= 0;
	const outLo = sumLo + lo;
	sumHi = sumHi + hi + (outLo >= 0x100000000 ? 1 : 0);
	v[2 * a] = outLo;
	v[2 * a + 1] = sumHi;
}

/** Scratch: the 16 words one round works on. */
const r = new Uint32Array(32);

function gb(a: number, b: number, c: number, d: number): void {
	blaMka(r, a, b);
	xorRotr(r, d, a, 32);
	blaMka(r, c, d);
	xorRotr(r, b, c, 24);
	blaMka(r, a, b);
	xorRotr(r, d, a, 16);
	blaMka(r, c, d);
	xorRotr(r, b, c, 63);
}

/** The BLAKE2 round, without a message, on the 16 words of `block` at the given word indexes. */
function round(block: Uint32Array, at: number[]): void {
	for (let i = 0; i < 16; i++) {
		r[2 * i] = block[2 * at[i]!]!;
		r[2 * i + 1] = block[2 * at[i]! + 1]!;
	}
	gb(0, 4, 8, 12);
	gb(1, 5, 9, 13);
	gb(2, 6, 10, 14);
	gb(3, 7, 11, 15);
	gb(0, 5, 10, 15);
	gb(1, 6, 11, 12);
	gb(2, 7, 8, 13);
	gb(3, 4, 9, 14);
	for (let i = 0; i < 16; i++) {
		block[2 * at[i]!] = r[2 * i]!;
		block[2 * at[i]! + 1] = r[2 * i + 1]!;
	}
}

const ROWS = Array.from({ length: 8 }, (_, i) => Array.from({ length: 16 }, (_, j) => 16 * i + j));
const COLS = Array.from({ length: 8 }, (_, i) => Array.from({ length: 16 }, (_, j) => 2 * i + (j & 1) + 16 * (j >> 1)));

const R = new Uint32Array(256), T = new Uint32Array(256);

/** next = G(prev, ref), XORed into what's at next already when `xor` (passes after the first). Blocks are 256 words. */
function fillBlock(mem: Uint32Array, prev: number, ref: number, next: number, xor: boolean, refMem = mem, nextMem = mem): void {
	for (let i = 0; i < 256; i++) R[i] = mem[prev + i]! ^ refMem[ref + i]!;
	T.set(R);
	if (xor) for (let i = 0; i < 256; i++) T[i]! ^= nextMem[next + i]!;
	for (const row of ROWS) round(R, row);
	for (const col of COLS) round(R, col);
	for (let i = 0; i < 256; i++) nextMem[next + i] = T[i]! ^ R[i]!;
}

/** The high 32 bits of a·b, both 32-bit. */
function mulHi(a: number, b: number): number {
	const a0 = a & 0xffff, a1 = a >>> 16, b0 = b & 0xffff, b1 = b >>> 16;
	const p0 = a0 * b0, p1 = a0 * b1, p2 = a1 * b0, p3 = a1 * b1;
	const mid = (p0 >>> 16) + (p1 & 0xffff) + (p2 & 0xffff);
	return (p3 + (p1 >>> 16) + (p2 >>> 16) + (mid >>> 16)) >>> 0;
}

export interface Argon2Options {
	/** Passes over the memory. */
	t: number;
	/** Memory, in KiB. */
	m: number;
	/** Lanes. */
	p: number;
	length: number;
	secret?: Uint8Array;
	data?: Uint8Array;
}

/** Most memory Ingot spends on it: LibreOffice uses 64 MiB. */
const MAX_MEMORY_KIB = 1024 * 1024;

/** Argon2id (version 1.3). */
export function argon2id(password: Uint8Array, salt: Uint8Array, o: Argon2Options): Uint8Array {
	if (o.p < 1 || o.t < 1 || o.m < 8 * o.p || o.m > MAX_MEMORY_KIB || o.length < 4) throw new Error("Argon2 settings Ingot can't use.");
	const secret = o.secret ?? new Uint8Array(0), data = o.data ?? new Uint8Array(0);
	const h0 = blake2b(concat(
		le32(o.p), le32(o.length), le32(o.m), le32(o.t), le32(0x13), le32(2),
		le32(password.length), password, le32(salt.length), salt, le32(secret.length), secret, le32(data.length), data,
	));
	const lanes = o.p;
	const blocks = 4 * lanes * Math.floor(o.m / (4 * lanes));
	const q = blocks / lanes, segment = q / 4;
	const mem = new Uint32Array(blocks * 256);
	const at = (lane: number, col: number) => (lane * q + col) * 256;
	const load = (bytes: Uint8Array, offset: number) => {
		for (let i = 0; i < 256; i++) mem[offset + i] = bytes[4 * i]! | (bytes[4 * i + 1]! << 8) | (bytes[4 * i + 2]! << 16) | (bytes[4 * i + 3]! << 24);
	};
	for (let l = 0; l < lanes; l++) {
		load(hPrime(concat(h0, le32(0), le32(l)), 1024), at(l, 0));
		load(hPrime(concat(h0, le32(1), le32(l)), 1024), at(l, 1));
	}
	const zero = new Uint32Array(256), input = new Uint32Array(256), address = new Uint32Array(256);
	const nextAddresses = () => {
		input[12] = input[12]! + 1;
		fillBlock(zero, 0, 0, 0, false, input, address);
		fillBlock(zero, 0, 0, 0, false, address, address);
	};
	for (let pass = 0; pass < o.t; pass++) {
		for (let slice = 0; slice < 4; slice++) {
			for (let lane = 0; lane < lanes; lane++) {
				const independent = pass === 0 && slice < 2;
				if (independent) {
					input.fill(0);
					input[0] = pass;
					input[2] = lane;
					input[4] = slice;
					input[6] = blocks;
					input[8] = o.t;
					input[10] = 2;
				}
				let start = 0;
				if (pass === 0 && slice === 0) {
					start = 2;
					if (independent) nextAddresses();
				}
				for (let index = start; index < segment; index++) {
					const col = slice * segment + index;
					const prev = at(lane, col === 0 ? q - 1 : col - 1);
					let j1: number, j2: number;
					if (independent) {
						if (index % 128 === 0) nextAddresses();
						j1 = address[2 * (index % 128)]!;
						j2 = address[2 * (index % 128) + 1]!;
					} else {
						j1 = mem[prev]!;
						j2 = mem[prev + 1]!;
					}
					const refLane = pass === 0 && slice === 0 ? lane : j2 % lanes;
					const same = refLane === lane;
					let area: number;
					if (pass === 0) area = slice === 0 ? index - 1 : same ? slice * segment + index - 1 : slice * segment - (index === 0 ? 1 : 0);
					else area = same ? q - segment + index - 1 : q - segment - (index === 0 ? 1 : 0);
					const x = mulHi(j1, j1);
					const rel = area - 1 - mulHi(area, x);
					const begin = pass !== 0 && slice !== 3 ? (slice + 1) * segment : 0;
					const refCol = (begin + rel) % q;
					fillBlock(mem, prev, at(refLane, refCol), at(lane, col), pass !== 0);
				}
			}
		}
	}
	const final = new Uint32Array(256);
	for (let l = 0; l < lanes; l++) for (let i = 0; i < 256; i++) final[i]! ^= mem[at(l, q - 1) + i]!;
	const bytes = new Uint8Array(1024);
	for (let i = 0; i < 1024; i++) bytes[i] = final[i >> 2]! >>> (8 * (i & 3));
	return hPrime(bytes, o.length);
}
