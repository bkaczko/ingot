// Compound files, the container Excel keeps a password-protected workbook in (and old .xls files are): a small file
// system of named streams inside one file. Reading takes every stream out by its path ("EncryptedPackage",
// "\u0006DataSpaces/Version"); writing puts streams back into a new one.

const FREE = 0xffffffff, END = 0xfffffffe, FAT_SECTOR = 0xfffffffd, DIFAT_SECTOR = 0xfffffffc;
const NONE = 0xffffffff;
const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const MINI_CUTOFF = 4096;

export const isCompoundFile = (b: Uint8Array): boolean => b.length >= 512 && SIGNATURE.every((x, i) => b[i] === x);

export class DamagedFile extends Error {
	constructor() {
		super("The file is damaged: its contents couldn't be read.");
	}
}

/** One whose list of parts goes round in a circle: a reader that follows it never gets to the end. */
export class EndlessFile extends DamagedFile {}

/** Every stream in the file by its path, storages joined with "/". */
export function readCompound(bytes: Uint8Array): Map<string, Uint8Array> {
	if (!isCompoundFile(bytes)) throw new DamagedFile();
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const u32 = (at: number) => {
		if (at < 0 || at + 4 > bytes.length) throw new DamagedFile();
		return view.getUint32(at, true);
	};
	const shift = view.getUint16(30, true);
	if (shift !== 9 && shift !== 12) throw new DamagedFile();
	const size = 1 << shift;
	const sectors = Math.floor((bytes.length - size) / size);
	const at = (n: number) => (n + 1) * size;

	// The FAT: where each sector's chain goes next. Its sectors are listed in the header, then in DIFAT sectors.
	const fatSectors: number[] = [];
	for (let i = 0; i < 109; i++) fatSectors.push(u32(76 + i * 4));
	for (let d = u32(68), n = 0; d !== END && d !== FREE && n <= sectors; n++) {
		for (let i = 0; i < size / 4 - 1; i++) fatSectors.push(u32(at(d) + i * 4));
		d = u32(at(d) + size - 4);
	}
	const fat: number[] = [];
	const fatCount = u32(44);
	for (const s of fatSectors.slice(0, fatCount)) {
		if (s >= sectors) throw new DamagedFile();
		for (let i = 0; i < size / 4; i++) fat.push(u32(at(s) + i * 4));
	}
	const chain = (start: number, next: number[], limit: number): number[] => {
		const out: number[] = [];
		for (let s: number | undefined = start; s !== END; s = next[s]) {
			if (out.length > limit) throw new EndlessFile();
			if (s === undefined || s >= limit) throw new DamagedFile();
			out.push(s);
		}
		return out;
	};
	const read = (start: number, length: number): Uint8Array => {
		const out = new Uint8Array(length);
		let pos = 0;
		for (const s of chain(start, fat, sectors)) {
			if (pos >= length) break;
			const n = Math.min(size, length - pos);
			out.set(bytes.subarray(at(s), at(s) + n), pos);
			pos += n;
		}
		if (pos < length) throw new DamagedFile();
		return out;
	};

	const dirChain = chain(u32(48), fat, sectors);
	const dir = new Uint8Array(dirChain.length * size);
	dirChain.forEach((s, i) => dir.set(bytes.subarray(at(s), at(s) + size), i * size));
	const dv = new DataView(dir.buffer);
	const entries = dir.length / 128;
	const entry = (i: number) => {
		const o = i * 128;
		const nameLength = Math.min(64, dv.getUint16(o + 64, true));
		let name = "";
		for (let c = 0; c + 2 < nameLength + 1 && c < 62; c += 2) {
			const ch = dv.getUint16(o + c, true);
			if (!ch) break;
			name += String.fromCharCode(ch);
		}
		return {
			name, type: dir[o + 66], left: dv.getUint32(o + 68, true), right: dv.getUint32(o + 72, true),
			child: dv.getUint32(o + 76, true), start: dv.getUint32(o + 116, true), size: dv.getUint32(o + 120, true),
		};
	};
	const root = entry(0);
	if (root.type !== 5) throw new DamagedFile();
	const ministream = root.start === END ? new Uint8Array(0) : read(root.start, root.size);
	const miniFat: number[] = [];
	if (u32(64)) {
		const raw = read(u32(60), u32(64) * size);
		const mv = new DataView(raw.buffer);
		for (let i = 0; i < raw.length; i += 4) miniFat.push(mv.getUint32(i, true));
	}
	const readMini = (start: number, length: number): Uint8Array => {
		const out = new Uint8Array(length);
		let pos = 0;
		for (const s of chain(start, miniFat, ministream.length / 64)) {
			if (pos >= length) break;
			const n = Math.min(64, length - pos);
			out.set(ministream.subarray(s * 64, s * 64 + n), pos);
			pos += n;
		}
		if (pos < length) throw new DamagedFile();
		return out;
	};

	const streams = new Map<string, Uint8Array>();
	const seen = new Set<number>();
	const walk = (i: number, prefix: string) => {
		if (i === NONE) return;
		if (i >= entries || seen.has(i)) throw new DamagedFile();
		seen.add(i);
		const e = entry(i);
		walk(e.left, prefix);
		walk(e.right, prefix);
		if (e.type === 1) walk(e.child, `${prefix}${e.name}/`);
		else if (e.type === 2) streams.set(prefix + e.name, e.size < MINI_CUTOFF ? readMini(e.start, e.size) : read(e.start, e.size));
	};
	walk(root.child, "");
	return streams;
}

interface Node {
	name: string;
	type: 1 | 2 | 5;
	data?: Uint8Array;
	children: Node[];
	start: number;
	left: number;
	right: number;
	child: number;
	red: boolean;
}

/** A compound file holding these streams, by path as readCompound gives them. */
export function writeCompound(streams: Map<string, Uint8Array>): Uint8Array {
	const size = 512;
	const root: Node = { name: "Root Entry", type: 5, children: [], start: END, left: NONE, right: NONE, child: NONE, red: false };
	for (const [path, data] of streams) {
		let at = root;
		const parts = path.split("/");
		parts.forEach((name, i) => {
			const last = i === parts.length - 1;
			let next = at.children.find((c) => c.name === name);
			if (!next) {
				next = { name, type: last ? 2 : 1, data: last ? data : undefined, children: [], start: END, left: NONE, right: NONE, child: NONE, red: false };
				at.children.push(next);
			}
			at = next;
		});
	}
	const nodes: Node[] = [];
	const number = (n: Node) => {
		nodes.push(n);
		n.children.forEach(number);
	};
	number(root);
	const index = new Map(nodes.map((n, i) => [n, i]));
	// Each storage's children as a balanced binary tree in the order the format sorts names, coloured so it's a valid
	// red-black tree: the nodes on its deepest level red, the rest black.
	for (const n of nodes) {
		const sorted = [...n.children].sort((a, b) => compareNames(a.name, b.name));
		// The middle rounds up, so the left side is never the smaller one and its leftmost path is the deepest.
		const depthOf = (lo: number, hi: number): number => (lo > hi ? -1 : 1 + depthOf(lo, Math.ceil((lo + hi) / 2) - 1));
		const deepest = depthOf(0, sorted.length - 1);
		const build = (lo: number, hi: number, depth: number): number => {
			if (lo > hi) return NONE;
			const mid = Math.ceil((lo + hi) / 2);
			const node = sorted[mid]!;
			node.left = build(lo, mid - 1, depth + 1);
			node.right = build(mid + 1, hi, depth + 1);
			node.red = depth === deepest && depth > 0;
			return index.get(node)!;
		};
		n.child = build(0, sorted.length - 1, 0);
	}

	// The mini stream: small streams packed in 64-byte pieces, kept as the root's own stream.
	const small = nodes.filter((n) => n.type === 2 && n.data!.length < MINI_CUTOFF);
	const big = nodes.filter((n) => n.type === 2 && n.data!.length >= MINI_CUTOFF);
	const miniFat: number[] = [];
	const miniParts: Uint8Array[] = [];
	for (const n of small) {
		const count = Math.ceil(n.data!.length / 64);
		if (!count) continue;
		n.start = miniFat.length;
		for (let i = 0; i < count; i++) miniFat.push(i === count - 1 ? END : miniFat.length + 1);
		const padded = new Uint8Array(count * 64);
		padded.set(n.data!);
		miniParts.push(padded);
	}
	const ministream = concat(miniParts);

	const sectorsFor = (length: number) => Math.ceil(length / size);
	const dirSectors = sectorsFor(nodes.length * 128);
	const miniFatSectors = sectorsFor(miniFat.length * 4);
	const miniSectors = sectorsFor(ministream.length);
	const bigSectors = big.reduce((sum, n) => sum + sectorsFor(n.data!.length), 0);
	const content = dirSectors + miniFatSectors + miniSectors + bigSectors;
	let fatCount = 1, difatCount = 0;
	for (;;) {
		difatCount = Math.max(0, Math.ceil((fatCount - 109) / 127));
		const needed = Math.ceil((content + fatCount + difatCount) / 128);
		if (needed <= fatCount) break;
		fatCount = needed;
	}

	const fat: number[] = [];
	const run = (count: number, mark?: number): number => {
		const first = fat.length;
		for (let i = 0; i < count; i++) fat.push(mark ?? (i === count - 1 ? END : fat.length + 1));
		return count ? first : END;
	};
	const fatStart = run(fatCount, FAT_SECTOR);
	const difatStart = run(difatCount, DIFAT_SECTOR);
	const dirStart = run(dirSectors);
	const miniFatStart = run(miniFatSectors);
	root.start = run(miniSectors);
	for (const n of big) n.start = run(sectorsFor(n.data!.length));
	const total = fat.length;
	while (fat.length < fatCount * 128) fat.push(FREE);

	const out = new Uint8Array((total + 1) * size);
	const view = new DataView(out.buffer);
	const sector = (n: number) => (n + 1) * size;
	out.set(SIGNATURE);
	view.setUint16(24, 0x3e, true);
	view.setUint16(26, 3, true);
	view.setUint16(28, 0xfffe, true);
	view.setUint16(30, 9, true);
	view.setUint16(32, 6, true);
	view.setUint32(44, fatCount, true);
	view.setUint32(48, dirStart, true);
	view.setUint32(56, MINI_CUTOFF, true);
	view.setUint32(60, miniFatSectors ? miniFatStart : END, true);
	view.setUint32(64, miniFatSectors, true);
	view.setUint32(68, difatCount ? difatStart : END, true);
	view.setUint32(72, difatCount, true);
	for (let i = 0; i < 109; i++) view.setUint32(76 + i * 4, i < fatCount ? fatStart + i : FREE, true);
	for (let d = 0; d < difatCount; d++) {
		const base = sector(difatStart + d);
		for (let i = 0; i < 127; i++) {
			const f = 109 + d * 127 + i;
			view.setUint32(base + i * 4, f < fatCount ? fatStart + f : FREE, true);
		}
		view.setUint32(base + 508, d === difatCount - 1 ? END : difatStart + d + 1, true);
	}
	fat.forEach((v, i) => view.setUint32(sector(fatStart) + i * 4, v, true));
	miniFat.forEach((v, i) => view.setUint32(sector(miniFatStart) + i * 4, v, true));
	for (let i = miniFat.length; i < miniFatSectors * 128; i++) view.setUint32(sector(miniFatStart) + i * 4, FREE, true);
	if (miniSectors) out.set(ministream, sector(root.start));
	for (const n of big) out.set(n.data!, sector(n.start));

	const dirBase = sector(dirStart);
	for (let i = 0; i < dirSectors * 4; i++) {
		const o = dirBase + i * 128;
		const n = nodes[i];
		if (!n) {
			view.setUint32(o + 68, NONE, true);
			view.setUint32(o + 72, NONE, true);
			view.setUint32(o + 76, NONE, true);
			continue;
		}
		for (let c = 0; c < n.name.length; c++) view.setUint16(o + c * 2, n.name.charCodeAt(c), true);
		view.setUint16(o + 64, (n.name.length + 1) * 2, true);
		out[o + 66] = n.type;
		out[o + 67] = n.red ? 0 : 1;
		view.setUint32(o + 68, n.left, true);
		view.setUint32(o + 72, n.right, true);
		view.setUint32(o + 76, n.type === 2 ? NONE : n.child, true);
		const length = n.type === 5 ? ministream.length : n.data?.length ?? 0;
		view.setUint32(o + 116, n.type === 1 || !length ? (n.type === 1 ? 0 : END) : n.start, true);
		view.setUint32(o + 120, length, true);
	}
	return out;
}

/** The order compound files keep names in: shorter first, then by their upper-case letters. */
function compareNames(a: string, b: string): number {
	if (a.length !== b.length) return a.length - b.length;
	const x = a.toUpperCase(), y = b.toUpperCase();
	return x < y ? -1 : x > y ? 1 : 0;
}

function concat(parts: Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
	let at = 0;
	for (const p of parts) {
		out.set(p, at);
		at += p.length;
	}
	return out;
}
