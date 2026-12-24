// A protected sheet (Excel: Review › Protect Sheet): what it lets people change, as Excel decides it.
import { sha1, sha256, sha384, sha512 } from "./crypt/sha";

/** Changes a protected sheet can allow. */
export type Allowance = "formatCells" | "formatColumns" | "formatRows" | "insertColumns" | "insertRows" | "deleteColumns" | "deleteRows" | "objects" | "sort" | "autoFilter" | "pivotTables" | "insertHyperlinks";

/** The formats a sheet gives whole columns and rows, which their empty cells show and new ones take. */
export interface LineFormats {
	/** Column formats (<col style>), as [first, last, format]. */
	cols: [number, number, number][];
	/** Row formats (<row s customFormat="1">), by row number. */
	rows: Map<number, number>;
}

export interface Protection extends LineFormats {
	/** The changes this sheet allows. */
	allowed: Set<Allowance>;
	/** Its password, to unprotect it. */
	password: SheetPassword;
}

// In <sheetProtection>, an attribute that's true protects that thing. Most are protected unless the file says otherwise;
// objects (comments, pictures) is the exception, though Excel always writes it.
const PROTECTED_BY_DEFAULT: Allowance[] = ["formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "deleteColumns", "deleteRows", "insertHyperlinks", "sort", "autoFilter", "pivotTables"];

const attr = (src: string, n: string) => new RegExp(`\\b${n}\\s*=\\s*["']([^"']*)["']`).exec(src)?.[1];
const truthy = (v: string | undefined) => v === "1" || v === "true";

/** The formats of a sheet's whole columns and rows, from its XML. */
export function lineFormats(xml: string): LineFormats {
	const cols: [number, number, number][] = [];
	const data = xml.search(/<(?:\w+:)?sheetData[\s>/]/);
	for (const m of (data < 0 ? xml : xml.slice(0, data)).matchAll(/<(?:\w+:)?col\b([^>]*)>/g)) {
		const min = Number(attr(m[1]!, "min")), max = Number(attr(m[1]!, "max")), style = attr(m[1]!, "style");
		if (min && max && style !== undefined) cols.push([min, max, Number(style)]);
	}
	const rows = new Map<number, number>();
	if (xml.includes("customFormat")) for (const m of xml.matchAll(/<(?:\w+:)?row\b([^>]*)>/g)) {
		const r = Number(attr(m[1]!, "r")), s = attr(m[1]!, "s");
		if (r && s !== undefined && truthy(attr(m[1]!, "customFormat"))) rows.set(r, Number(s));
	}
	return { cols, rows };
}

/** The sheet's protection, or undefined when it isn't protected. */
export function readProtection(xml: string, lines: LineFormats = lineFormats(xml)): Protection | undefined {
	const el = /<(?:\w+:)?sheetProtection\b([^>]*)>/.exec(xml)?.[1];
	if (el === undefined || !truthy(attr(el, "sheet"))) return undefined;
	const allowed = new Set<Allowance>();
	for (const a of PROTECTED_BY_DEFAULT) {
		const v = attr(el, a);
		if (v !== undefined && !truthy(v)) allowed.add(a);
	}
	if (!truthy(attr(el, "objects"))) allowed.add("objects");
	return { allowed, ...lines, password: sheetPassword(xml) };
}

/** The format an empty cell takes: its row's, else its column's, else the default. */
export function emptyCellStyle(p: LineFormats, row: number, col: number): number {
	const r = p.rows.get(row);
	if (r !== undefined) return r;
	for (const [min, max, style] of p.cols) if (col >= min && col <= max) return style;
	return 0;
}

/** Whether every cell of a whole row (or column) is unlocked, which Excel needs before deleting it from a protected sheet.
 *  `cells` are the formats of the cells the file lists in it. */
export function wholeLineUnlocked(p: Protection, axis: "row" | "col", n: number, cells: number[], unlocked: (style: number) => boolean): boolean {
	if (!cells.every(unlocked)) return false;
	if (axis === "row") {
		const r = p.rows.get(n);
		if (r !== undefined) return unlocked(r);
		// Each column's empty cells take the column's format; columns with none take the default.
		let next = 1;
		for (const [min, max, style] of [...p.cols].sort((a, b) => a[0] - b[0])) {
			if (min > next && !unlocked(0)) return false;
			if (!unlocked(style)) return false;
			next = Math.max(next, max + 1);
		}
		return next > 16384 || unlocked(0);
	}
	const c = emptyCellStyle({ ...p, rows: new Map() }, 1, n);
	if (!unlocked(c)) return false;
	// Rows with their own format override the column's.
	return [...p.rows.values()].every(unlocked);
}

/** How a protected sheet's password is kept, if it has one. */
export type SheetPassword =
	| { kind: "none" }
	| { kind: "legacy"; hash: string }
	| { kind: "hashed"; algorithm: string; hash: string; salt: string; spin: number };

/** The password on a sheet's <sheetProtection>. */
export function sheetPassword(xml: string): SheetPassword {
	const el = /<(?:\w+:)?sheetProtection\b([^>]*)>/.exec(xml)?.[1] ?? "";
	const hash = attr(el, "hashValue"), salt = attr(el, "saltValue"), algorithm = attr(el, "algorithmName");
	if (hash && salt !== undefined && algorithm) return { kind: "hashed", algorithm, hash, salt, spin: Number(attr(el, "spinCount") ?? 100000) };
	const legacy = attr(el, "password");
	return legacy ? { kind: "legacy", hash: legacy.toUpperCase() } : { kind: "none" };
}

/** Excel's old 16-bit password hash (as hex), from before 2010, over the password's bytes. */
function hash16(bytes: number[]): string {
	let h = 0;
	for (let i = bytes.length - 1; i >= 0; i--) {
		h = ((h >> 14) & 1) | ((h << 1) & 0x7fff);
		h = (h ^ bytes[i]!) & 0xffff;
	}
	h = ((h >> 14) & 1) | ((h << 1) & 0x7fff);
	h ^= bytes.length;
	h ^= 0xce4b;
	return h.toString(16).toUpperCase().padStart(4, "0");
}

/**
 * The old hash as Excel works it out (each character as one byte: its low byte, or its high one if that's 0) and as
 * LibreOffice does (the password's UTF-8 bytes, each taken as a signed number). For ASCII passwords they're the same.
 */
export function legacyHashes(password: string): string[] {
	const excel = [...password].map((c) => (c.charCodeAt(0) & 0xff) || c.charCodeAt(0) >> 8);
	const libre = [...new TextEncoder().encode(password)].map((b) => (b >= 128 ? b - 256 : b));
	return [hash16(excel), hash16(libre)];
}

const DIGESTS: Record<string, (d: Uint8Array) => Uint8Array> = { "SHA-512": sha512, "SHA-384": sha384, "SHA-256": sha256, "SHA-1": sha1, SHA512: sha512, SHA384: sha384, SHA256: sha256, SHA1: sha1 };

const b64 = (bytes: Uint8Array) => btoa(String.fromCharCode(...bytes));
const unb64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

/** Whether Ingot can check a sheet's password (it knows the hash it was kept with). */
export function checkablePassword(p: SheetPassword): boolean {
	return p.kind !== "hashed" || !!(DIGESTS[p.algorithm.replace(/^ODF-/, "").toUpperCase()] ?? DIGESTS[p.algorithm.replace(/^ODF-/, "")]);
}

/** Whether a password opens a protected sheet, as Excel checks it. Undefined when its hash is one Ingot can't work out. */
export function sheetPasswordMatches(p: SheetPassword, password: string): boolean | undefined {
	if (p.kind === "none") return true;
	if (p.kind === "legacy") return legacyHashes(password).includes(p.hash.padStart(4, "0"));
	// LibreOffice's: one hash of the password, no salt.
	if (p.kind === "hashed" && p.algorithm.startsWith("ODF-")) {
		const digest = DIGESTS[p.algorithm.slice(4)];
		if (!digest) return undefined;
		// LibreOffice hashes the password's UTF-16 (as Excel's own files do); the OpenDocument standard says UTF-8.
		return [utf16le(password), new TextEncoder().encode(password)].some((bytes) => b64(digest(bytes)) === p.hash);
	}
	const digest = DIGESTS[p.algorithm.toUpperCase()] ?? DIGESTS[p.algorithm];
	if (!digest) return undefined;
	return spunHash(digest, password, unb64(p.salt), p.spin) === p.hash;
}

const utf16le = (password: string) => {
	const bytes = new Uint8Array(password.length * 2);
	for (let i = 0; i < password.length; i++) {
		bytes[i * 2] = password.charCodeAt(i) & 0xff;
		bytes[i * 2 + 1] = password.charCodeAt(i) >> 8;
	}
	return bytes;
};

/** Excel 2010 and later: the salt and the password's UTF-16 hashed, then hashed again with a counter, `spin` times. */
function spunHash(digest: (d: Uint8Array) => Uint8Array, password: string, salt: Uint8Array, spin: number): string {
	const utf16 = utf16le(password);
	const first = new Uint8Array(salt.length + utf16.length);
	first.set(salt);
	first.set(utf16, salt.length);
	let h = digest(first);
	const buf = new Uint8Array(h.length + 4);
	for (let i = 0; i < Math.min(spin, 10_000_000); i++) {
		buf.set(h);
		buf[h.length] = i & 0xff;
		buf[h.length + 1] = (i >>> 8) & 0xff;
		buf[h.length + 2] = (i >>> 16) & 0xff;
		buf[h.length + 3] = (i >>> 24) & 0xff;
		h = digest(buf);
	}
	return b64(h);
}

/**
 * The <sheetProtection> attributes for a new password, as Excel's Protect Sheet keeps it (SHA-512, a random salt, spun
 * 100,000 times), or for an .ods file as LibreOffice keeps it (one SHA-1 of the password's UTF-16, which is how it
 * reads back through readProtection). No password gives none.
 */
export function newPasswordAttrs(password: string, odf: boolean, salt = crypto.getRandomValues(new Uint8Array(16))): Record<string, string> {
	if (!password) return {};
	if (odf) return { algorithmName: "ODF-SHA-1", hashValue: b64(sha1(utf16le(password))), saltValue: "", spinCount: "0" };
	return { algorithmName: "SHA-512", hashValue: spunHash(sha512, password, salt, 100_000), saltValue: b64(salt), spinCount: "100000" };
}
