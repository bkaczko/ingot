// Excel's Data › Edit Links › Update Values: the values a workbook keeps of the workbooks its formulas link to
// ([1]Sheet1!A1), read again from those workbooks when they're in the vault.
import { relink } from "./file-formula";
import { openPackage, save } from "./styles";
import { indexToCol, parseA1, readWorkbook, relsPath, resolveTarget } from "./xlsx";
import type { CellValue, ParseXml, Workbook } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAX_ROWS = 1048576, MAX_COLS = 16384;

interface Rect { r1: number; c1: number; r2: number; c2: number }

/** A link's target as a path: "%20" decoded, backslashes as slashes, and "file://" or a web site's address left off. */
export function linkPath(target: string): string {
	let t = target.trim();
	try {
		t = decodeURIComponent(t);
	} catch {
		// Not percent-encoded.
	}
	return t.replace(/\\/g, "/").replace(/^file:\/*/i, "/").replace(/^[a-z][\w+.-]*:\/\/[^/]*/i, "");
}

/** The file name a link points at: "Book2.xlsx". */
export function linkFileName(target: string): string {
	return linkPath(target).split("/").filter(Boolean).pop() ?? "";
}

/**
 * The vault files a link may mean, best first: the file at its path from the workbook's folder, else the files with its
 * name anywhere in the vault. One when it's clear which; several when the user has to choose; none when it isn't there.
 */
export function resolveLink(target: string, from: string, files: string[]): string[] {
	const path = linkPath(target);
	if (!path) return [];
	if (!/^\/|^[A-Za-z]:\//.test(path)) {
		const parts = from.split("/").slice(0, -1);
		for (const seg of path.split("/")) {
			if (seg === "..") parts.pop();
			else if (seg && seg !== ".") parts.push(seg);
		}
		const joined = parts.join("/");
		const hit = files.find((f) => f === joined) ?? files.find((f) => f.toLowerCase() === joined.toLowerCase());
		if (hit) return [hit];
	}
	const segs = path.toLowerCase().split("/").filter(Boolean);
	const name = segs[segs.length - 1];
	const same = files.filter((f) => f.toLowerCase().split("/").pop() === name);
	if (same.length < 2) return same;
	// Folders the link names too ("Data/Book2.xlsx" for "C:\Work\Data\Book2.xlsx") pick one, when only one has them.
	const score = (f: string) => {
		const own = f.toLowerCase().split("/");
		let n = 0;
		while (n < own.length && n < segs.length && own[own.length - 1 - n] === segs[segs.length - 1 - n]) n++;
		return n;
	};
	const ranked = same.map((f) => ({ f, s: score(f) })).sort((a, b) => b.s - a.s || a.f.localeCompare(b.f));
	if (ranked[0]!.s > 1 && ranked[1]!.s < ranked[0]!.s) return [ranked[0]!.f];
	return ranked.map((r) => r.f);
}

/** What a workbook's formulas use of each linked workbook (by its number, [1] first): cell ranges by sheet, and names. */
export interface LinkUse {
	ranges: Map<string, Rect[]>;
	/** "rate" for a workbook-wide name, "sheet1!rate" for a sheet's, in lower case. */
	names: Set<string>;
}

/** A reference's end, A1, A or 1, as row and column bounds. */
function end(s: string): { r1: number; r2: number; c1: number; c2: number } | null {
	const t = s.replace(/\$/g, "");
	const cell = parseA1(t);
	if (cell) return { r1: cell.row, r2: cell.row, c1: cell.col, c2: cell.col };
	if (/^[A-Za-z]{1,3}$/.test(t)) {
		const c = parseA1(`${t}1`)!.col;
		return { r1: 1, r2: MAX_ROWS, c1: c, c2: c };
	}
	if (/^\d+$/.test(t)) return { r1: Number(t), r2: Number(t), c1: 1, c2: MAX_COLS };
	return null;
}

/** A1, A1:B5, A:C or 2:4 as a rectangle. */
export function refRect(ref: string): Rect | null {
	const [a, b] = ref.split(":");
	const p = end(a ?? ""), q = end(b ?? a ?? "");
	if (!p || !q) return null;
	return { r1: Math.min(p.r1, q.r1), r2: Math.max(p.r2, q.r2), c1: Math.min(p.c1, q.c1), c2: Math.max(p.c2, q.c2) };
}

const REF_AFTER = /^(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}|\$?\d+))?(?![\w(])/;

/** The cells and names of linked workbooks that the workbook's formulas (in cells and in names) use. */
export function linkUses(wb: Workbook): Map<number, LinkUse> {
	const out = new Map<number, LinkUse>();
	const use = (book: number) => {
		let u = out.get(book);
		if (!u) out.set(book, (u = { ranges: new Map(), names: new Set() }));
		return u;
	};
	const seen = new Set<string>();
	const scan = (formula: string) => {
		if (!formula.includes("[") || seen.has(formula)) return;
		seen.add(formula);
		const sheets: { book: number; sheet: string }[] = [];
		const marked = relink(formula, (book, sheet) => {
			sheets.push({ book, sheet });
			return `\uE000${sheets.length - 1}\uE001`;
		}, (book, name, sheet) => {
			use(book).names.add((sheet ? `${sheet}!${name}` : name).toLowerCase());
			return null;
		});
		for (const m of marked.matchAll(/\uE000(\d+)\uE001!/g)) {
			const at = sheets[Number(m[1])]!;
			const ref = REF_AFTER.exec(marked.slice(m.index + m[0].length));
			const rect = ref ? refRect(ref[0]) : null;
			if (!rect) continue;
			const ranges = use(at.book).ranges;
			const key = at.sheet.toLowerCase();
			ranges.set(key, [...ranges.get(key) ?? [], rect]);
		}
	};
	for (const s of wb.sheets) for (const c of s.cells.values()) if (c.formula) scan(c.formula);
	for (const n of wb.names) scan(n.formula);
	return out;
}

export interface LinkReport {
	/** How many links were read again. */
	updated: number;
	/** How many kept values changed. */
	changed: number;
	/** Sheets a linked workbook no longer has, by link ([1] is 1). Their values stay as they were. */
	missingSheets: { link: number; sheet: string }[];
}

/** A cell's value as an external link part keeps it: its type and text. */
function keptValue(value: CellValue, error?: boolean): { t?: string; v: string } | null {
	if (value === null) return null;
	if (error) return { t: "e", v: String(value) };
	if (typeof value === "boolean") return { t: "b", v: value ? "1" : "0" };
	if (typeof value === "number") return Number.isFinite(value) ? { v: String(value) } : null;
	return { t: "str", v: value };
}

/**
 * The workbook with the values it keeps of each linked workbook read again from `sources` (by link, [1] first; null or
 * missing for one not found): the cells it had and the cells its formulas now use, and its names. Formulas that use
 * them aren't worked out again here.
 */
export async function updateLinks(bytes: Uint8Array, sources: (Workbook | null | undefined)[], parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; report: LinkReport }> {
	const report: LinkReport = { updated: 0, changed: 0, missingSheets: [] };
	const pkg = await openPackage(bytes, parseXml);
	const wbXml = await pkg.read(pkg.wbPath);
	const relsXml = await pkg.read(relsPath(pkg.wbPath));
	if (!wbXml || !relsXml) return { bytes, report };
	const rels = new Map(Array.from(parseXml(relsXml).getElementsByTagNameNS("*", "Relationship")).map((r) => [r.getAttribute("Id") ?? "", r.getAttribute("Target") ?? ""]));
	const refs = Array.from(parseXml(wbXml).getElementsByTagNameNS("*", "externalReference"));
	const uses = linkUses(await readWorkbook(bytes, parseXml));
	let dirty = false;
	for (let b = 0; b < refs.length; b++) {
		const source = sources[b];
		const rid = refs[b]!.getAttributeNS(NS_REL, "id") ?? refs[b]!.getAttribute("r:id") ?? "";
		const target = rels.get(rid);
		const part = source && target ? pkg.find(resolveTarget(pkg.wbPath, target.replace(/\\/g, "/"))) : undefined;
		if (!source || !part) continue;
		const doc = parseXml((await pkg.zip.file(part)!.async("string")).replace(/^\uFEFF/, ""));
		const book = doc.getElementsByTagNameNS("*", "externalBook")[0];
		if (!book) continue;
		const ns = book.namespaceURI, prefix = book.prefix;
		const make = (name: string) => doc.createElementNS(ns, prefix ? `${prefix}:${name}` : name);
		const kid = (el: Element, name: string) => Array.from(el.childNodes).find((c): c is Element => c.nodeType === 1 && (c as Element).localName === name);
		const kids = (el: Element, name: string) => Array.from(el.childNodes).filter((c): c is Element => c.nodeType === 1 && (c as Element).localName === name);
		/** Adds `el` to the book after the parts that come before it (sheetNames, definedNames, sheetDataSet). */
		const place = (el: Element) => {
			const order = ["sheetNames", "definedNames", "sheetDataSet"];
			const next = Array.from(book.childNodes).find((c) => c.nodeType === 1 && order.indexOf((c as Element).localName) > order.indexOf(el.localName));
			book.insertBefore(el, next ?? null);
		};
		const sheetNames = kid(book, "sheetNames");
		const names = sheetNames ? kids(sheetNames, "sheetName").map((n) => n.getAttribute("val") ?? "") : [];
		const sourceSheet = (name: string) => source.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
		const use = uses.get(b + 1) ?? { ranges: new Map<string, Rect[]>(), names: new Set<string>() };
		const ranges = new Map(use.ranges);
		const addRanges = (sheet: string, rect: Rect) => ranges.set(sheet.toLowerCase(), [...ranges.get(sheet.toLowerCase()) ?? [], rect]);

		// Names: what each refers to now, and the cells that is.
		let defined = kid(book, "definedNames");
		const have = new Set<string>();
		const nameKey = (name: string, sheet?: number) => (sheet === undefined ? name : `${names[sheet] ?? ""}!${name}`).toLowerCase();
		const fromSource = (name: string, sheet?: number) => {
			const scope = sheet === undefined ? undefined : source.sheets.findIndex((s) => s.name.toLowerCase() === (names[sheet] ?? "").toLowerCase());
			if (scope === -1) return undefined;
			return source.names.find((n) => n.name.toLowerCase() === name.toLowerCase() && n.scope === scope && !n.formula.includes("["));
		};
		const refersTo = (el: Element, formula: string) => {
			if (el.getAttribute("refersTo") !== `=${formula}`) {
				el.setAttribute("refersTo", `=${formula}`);
				dirty = true;
			}
			for (const m of formula.matchAll(/(?:'((?:[^']|'')+)'|([^\s!'[\](),;:+\-*/^&=<>"{}]+))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)/g)) {
				const rect = refRect(m[3]!);
				if (rect) addRanges(m[1] ? m[1].replace(/''/g, "'") : m[2]!, rect);
			}
		};
		for (const d of defined ? kids(defined, "definedName") : []) {
			const name = d.getAttribute("name") ?? "", at = d.getAttribute("sheetId");
			const sheet = at === null ? undefined : Number(at);
			have.add(nameKey(name, sheet));
			const n = fromSource(name, sheet);
			if (n) refersTo(d, n.formula);
		}
		for (const key of use.names) {
			if (have.has(key)) continue;
			const [a, b2] = key.includes("!") ? [key.slice(0, key.lastIndexOf("!")), key.slice(key.lastIndexOf("!") + 1)] : [undefined, key];
			const sheet = a === undefined ? undefined : names.findIndex((n) => n.toLowerCase() === a);
			if (sheet === -1) continue;
			const n = fromSource(b2, sheet);
			if (!n) continue;
			if (!defined) place((defined = make("definedNames")));
			const d = make("definedName");
			d.setAttribute("name", n.name);
			refersTo(d, n.formula);
			if (sheet !== undefined) d.setAttribute("sheetId", String(sheet));
			defined.appendChild(d);
			have.add(key);
		}

		// Cells: those it kept and those formulas use, with their values now.
		let dataSet = kid(book, "sheetDataSet");
		const existing = new Map((dataSet ? kids(dataSet, "sheetData") : []).map((d) => [Number(d.getAttribute("sheetId")), d]));
		names.forEach((name, k) => {
			const own = sourceSheet(name);
			let data = existing.get(k);
			if (!own) {
				report.missingSheets.push({ link: b + 1, sheet: name });
				return;
			}
			const old = new Map<string, string>();
			for (const c of data ? Array.from(data.getElementsByTagNameNS("*", "cell")) : []) {
				const ref = c.getAttribute("r")?.toUpperCase();
				if (ref) old.set(ref, `${c.getAttribute("t") ?? "n"}|${kid(c, "v")?.textContent ?? ""}`);
			}
			const want = new Set(old.keys());
			const rects = ranges.get(name.toLowerCase()) ?? [];
			if (rects.length) {
				for (const ref of own.cells.keys()) {
					const p = parseA1(ref);
					if (p && rects.some((r) => p.row >= r.r1 && p.row <= r.r2 && p.col >= r.c1 && p.col <= r.c2)) want.add(ref);
				}
			}
			const cells = new Map<string, { t?: string; v: string }>();
			for (const ref of want) {
				const c = own.cells.get(ref);
				const kept = c ? keptValue(c.value, c.error) : null;
				if (kept) cells.set(ref, kept);
			}
			const now = new Map([...cells].map(([ref, c]) => [ref, `${c.t ?? "n"}|${c.v}`]));
			for (const ref of new Set([...old.keys(), ...now.keys()])) if (old.get(ref) !== now.get(ref)) report.changed++;
			if (!data && !cells.size) return;
			if (!dataSet) place((dataSet = make("sheetDataSet")));
			if (!data) {
				data = make("sheetData");
				data.setAttribute("sheetId", String(k));
				const next = kids(dataSet, "sheetData").find((d) => Number(d.getAttribute("sheetId")) > k);
				dataSet.insertBefore(data, next ?? null);
			}
			const before = serialize(data as unknown as Document);
			data.removeAttribute("refreshError");
			while (data.firstChild) data.removeChild(data.firstChild);
			const byRow = new Map<number, { col: number; ref: string; c: { t?: string; v: string } }[]>();
			for (const [ref, c] of cells) {
				const p = parseA1(ref)!;
				byRow.set(p.row, [...byRow.get(p.row) ?? [], { col: p.col, ref: `${indexToCol(p.col)}${p.row}`, c }]);
			}
			for (const r of [...byRow.keys()].sort((x, y) => x - y)) {
				const row = make("row");
				row.setAttribute("r", String(r));
				for (const { ref, c } of byRow.get(r)!.sort((x, y) => x.col - y.col)) {
					const cell = make("cell");
					cell.setAttribute("r", ref);
					if (c.t) cell.setAttribute("t", c.t);
					const v = make("v");
					v.textContent = c.v;
					cell.appendChild(v);
					row.appendChild(cell);
				}
				data.appendChild(row);
			}
			if (serialize(data as unknown as Document) !== before) dirty = true;
		});
		report.updated++;
		pkg.zip.file(part, serialize(doc));
	}
	return { bytes: dirty ? await save(pkg.zip) : bytes, report };
}
