// Saves changes to an .ods file. Ingot edits every workbook as .xlsx (ods.ts turns an .ods file into one), so a save
// compares the edited copy with the file as it was read and writes each difference into the file's own XML: cell values
// and formulas, cell formats, column widths and row heights. Everything else in the file stays exactly as it was.

import JSZip from "jszip";
import { Cell, ParseXml, Sheet, Workbook, parseA1, readWorkbook } from "./xlsx";
import { BorderLine, CellStyle } from "./styles";
import { odsToXlsx, sheetNames } from "./ods";
import { MAX_COL, MAX_ROW, mapRefs, shiftSpan } from "./refs";
import type { Shift } from "./refs";
import { anchorSheet, shiftAnchor, shiftList, shiftOdfFormula, shiftRange } from "./ods-shift";
import { isDateFormat } from "./format";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
const NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
const CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
const OF = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";
const DC = "http://purl.org/dc/elements/1.1/";
const CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
const OOO = "http://openoffice.org/2004/office";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const PREFIXES: [string, string][] = [["table", TABLE], ["office", OFFICE], ["text", TEXT], ["style", STYLE], ["fo", FO], ["number", NUMBER], ["of", OF], ["dc", DC]];

/** A change Ingot can't save in an .ods file. */
export class OdsSaveError extends Error {}

const refuse = (what: string): never => {
	throw new OdsSaveError(`Ingot can't save ${what} in an .ods file. Convert it to .xlsx (in the file's menu) for that.`);
};

const children = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const attr = (el: Element, ns: string, name: string): string | null => el.getAttributeNS(ns, name) || null;
/** A repeat count: a whole number, at least 1. */
const count = (value: string | null): number => Math.max(1, Math.floor(Number(value ?? "1")) || 1);

/** The .ods file `original` with the changes made to its .xlsx copy (`edited`, which began as odsToXlsx(original)). */
export async function saveOds(original: Uint8Array, edited: Uint8Array, parseXml: ParseXml, serialize: (doc: Document) => string, shift?: Shift): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(original);
	const content = await zip.file("content.xml")?.async("string");
	if (!content) throw new OdsSaveError("The file is damaged: it has no content.xml.");
	const doc = parseXml(content.replace(/^\uFEFF/, ""));
	const stylesXml = await zip.file("styles.xml")?.async("string");
	const stylesDoc = stylesXml ? parseXml(stylesXml.replace(/^\uFEFF/, "")) : null;
	const now = await readWorkbook(edited, parseXml);
	let was: Workbook;
	if (shift) {
		// Rows or columns inserted or deleted: the file's own move first, then what's left to save is compared with it.
		const tablesNow = sheetTables(doc);
		const names = sheetNames(tablesNow.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`));
		const k = names.findIndex((n) => n.toLowerCase() === shift.sheet.toLowerCase());
		if (k < 0) throw new OdsSaveError(`No sheet named "${shift.sheet}".`);
		const charts = await chartDocs(zip, doc, parseXml);
		shiftOds(doc, stylesDoc, [...charts.values()], tablesNow[k]!, { ...shift, sheet: attr(tablesNow[k]!, TABLE, "name") ?? names[k]! });
		zip.file("content.xml", serialize(doc));
		if (stylesDoc) zip.file("styles.xml", serialize(stylesDoc));
		for (const [path, d] of charts) zip.file(path, serialize(d));
		was = await readWorkbook(await odsToXlsx(await zip.generateAsync({ type: "uint8array" }), parseXml), parseXml);
	} else was = await readWorkbook(await odsToXlsx(original, parseXml), parseXml);

	if (was.sheets.length !== now.sheets.length || was.sheets.some((s, i) => s.name !== now.sheets[i]!.name)) refuse("added, removed or renamed sheets");
	// A name whose cells were all deleted reads as #REF! on its own, or after its sheet's name: the same.
	const names = (wb: Workbook) => JSON.stringify(wb.names).replace(/(?:'(?:[^']|'')*'|[^"!'(),;:]+)!#REF!/g, "#REF!");
	if (names(was) !== names(now)) refuse("changed names");
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	const tables = body ? children(body).filter((t) => t.namespaceURI === TABLE && t.localName === "table") : [];
	if (tables.length !== was.sheets.length) throw new OdsSaveError("The file changed while it was being saved. Try again.");
	// Sheet names Excel doesn't allow were changed in the copy (ods.ts); formulas name the file's own.
	const odsNames = tables.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`);
	const sheetName = new Map(sheetNames(odsNames).map((n, i) => [n.toLowerCase(), odsNames[i]!] as const));

	const out = new OdsDoc(doc, stylesDoc, now.date1904, sheetName);
	for (const [i, sheet] of now.sheets.entries()) out.sheet(tables[i]!, was.sheets[i]!, sheet, was, now);
	const frozen = now.sheets.map((s, i) => [odsNames[i]!, s.frozen, was.sheets[i]!.frozen] as const)
		.filter(([, a, b]) => (a?.rows ?? 0) !== (b?.rows ?? 0) || (a?.cols ?? 0) !== (b?.cols ?? 0));
	if (!out.changed && !frozen.length && !shift) return original;
	if (out.changed || shift) zip.file("content.xml", serialize(doc));
	if (frozen.length) await freeze(zip, frozen.map(([name, f]) => [name, f ?? { rows: 0, cols: 0 }]), parseXml, serialize);
	// The first entry, stored as it is: how an app tells an OpenDocument file's kind.
	const mimetype = (await zip.file("mimetype")?.async("string")) ?? "application/vnd.oasis.opendocument.spreadsheet";
	zip.file("mimetype", mimetype, { compression: "STORE" });
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/**
 * Sets sheets' frozen rows and columns in settings.xml, where LibreOffice keeps each sheet's view: split mode 2 is
 * frozen, at the first row or column past the frozen part. A file without view settings gets them.
 */
async function freeze(zip: JSZip, sheets: [string, { rows: number; cols: number }][], parseXml: ParseXml, serialize: (doc: Document) => string): Promise<void> {
	const text = await zip.file("settings.xml")?.async("string");
	let doc: Document | null = null;
	try {
		doc = text ? parseXml(text.replace(/^\uFEFF/, "")) : null;
	} catch {
		doc = null;
	}
	if (!doc?.documentElement || doc.documentElement.localName !== "document-settings") {
		doc = parseXml(`<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="${OFFICE}" xmlns:config="${CONFIG}" office:version="1.2"><office:settings/></office:document-settings>`);
		const manifest = await zip.file("META-INF/manifest.xml")?.async("string");
		if (manifest && !/full-path="settings\.xml"/.test(manifest)) {
			const m = parseXml(manifest.replace(/^\uFEFF/, ""));
			const top = m.documentElement, ns = top.namespaceURI ?? "";
			const prefix = top.prefix ? `${top.prefix}:` : "";
			const entry = m.createElementNS(ns, `${prefix}file-entry`);
			entry.setAttributeNS(ns, `${prefix}full-path`, "settings.xml");
			entry.setAttributeNS(ns, `${prefix}media-type`, "text/xml");
			top.appendChild(entry);
			zip.file("META-INF/manifest.xml", serialize(m));
		}
	}
	const root = doc.documentElement;
	const make = (ns: string, local: string): Element => {
		const prefix = root.lookupPrefix(ns) ?? (ns === CONFIG ? "config" : "office");
		if (!root.lookupPrefix(ns)) root.setAttributeNS(XMLNS, `xmlns:${prefix}`, ns);
		return doc.createElementNS(ns, `${prefix}:${local}`);
	};
	const find = (parent: Element, local: string, name?: string): Element | undefined => children(parent).find((c) => c.localName === local
		&& (c.namespaceURI === CONFIG || c.namespaceURI === OFFICE) && (name === undefined || attr(c, CONFIG, "name") === name));
	const named = (parent: Element, local: string, name: string): Element => {
		let el = find(parent, local, name);
		if (!el) {
			el = parent.appendChild(make(CONFIG, local));
			el.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:name`, name);
		}
		return el;
	};
	const settings = find(root, "settings") ?? root.appendChild(make(OFFICE, "settings"));
	// The set's name is a qualified name: LibreOffice reads its prefix by the namespace it's declared for.
	let ooo = root.lookupPrefix(OOO);
	if (!ooo) root.setAttributeNS(XMLNS, `xmlns:${ooo = root.lookupNamespaceURI("ooo") ? "ingot-ooo" : "ooo"}`, OOO);
	const set = named(settings, "config-item-set", `${ooo}:view-settings`);
	const views = named(set, "config-item-map-indexed", "Views");
	let view = find(views, "config-item-map-entry");
	if (!view) {
		view = views.appendChild(make(CONFIG, "config-item-map-entry"));
		item(view, "ViewId", "string", "view1");
	}
	const tables = named(view, "config-item-map-named", "Tables");
	for (const [name, f] of sheets) {
		const entry = find(tables, "config-item-map-entry", name) ?? tables.appendChild(make(CONFIG, "config-item-map-entry"));
		entry.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:name`, name);
		item(entry, "HorizontalSplitMode", "short", f.cols ? "2" : "0");
		item(entry, "VerticalSplitMode", "short", f.rows ? "2" : "0");
		item(entry, "HorizontalSplitPosition", "int", String(f.cols));
		item(entry, "VerticalSplitPosition", "int", String(f.rows));
		// The pane the cursor is in: bottom right, bottom left or top right (as Excel's activePane).
		item(entry, "ActiveSplitRange", "short", f.rows ? (f.cols ? "3" : "2") : f.cols ? "1" : "2");
		item(entry, "PositionLeft", "int", "0");
		item(entry, "PositionRight", "int", String(f.cols));
		item(entry, "PositionTop", "int", "0");
		item(entry, "PositionBottom", "int", String(f.rows));
	}
	zip.file("settings.xml", serialize(doc));

	function item(parent: Element, name: string, type: string, value: string): void {
		let el = find(parent, "config-item", name);
		if (!el) {
			el = parent.appendChild(make(CONFIG, "config-item"));
			el.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:name`, name);
		}
		el.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:type`, type);
		while (el.firstChild) el.removeChild(el.firstChild);
		el.appendChild(doc!.createTextNode(value));
	}
}

// ---------- comparing ----------

/** The parts of a cell's format compared; a change to any other part isn't saved. */
const LOOK: (keyof CellStyle)[] = ["fmt", "bold", "italic", "underline", "strike", "color", "fill", "align", "wrap", "size", "font", "border", "diagonal", "unlocked"];

const styleAt = (wb: Workbook, sheet: Sheet, ref: string): CellStyle | undefined => wb.styles?.[sheet.cells.get(ref)?.style ?? sheet.blank?.get(ref) ?? 0];

const content = (c: Cell | undefined) => JSON.stringify([c?.value === "" ? null : c?.value ?? null, c?.formula ?? "", !!c?.error, c?.spill ?? ""]);

// ---------- the file ----------

interface Run { el: Element; start: number; n: number }

/** A row's or a sheet's run of elements, each covering `n` rows or columns, that can be split to reach one. */
class Runs {
	constructor(
		private runs: Run[],
		private make: (n: number) => Element,
		/** Where the first element goes when there are none. */
		private where: () => [Element, Node | null],
		private setCount: (el: Element, n: number) => void,
	) {}

	/** The element for position `at` alone, splitting a repeated one or adding one past the end. */
	at(at: number): Element {
		let lo = 0, hi = this.runs.length - 1;
		while (lo <= hi) {
			const mid = (lo + hi) >> 1, r = this.runs[mid]!;
			if (at < r.start) hi = mid - 1;
			else if (at >= r.start + r.n) lo = mid + 1;
			else return this.split(mid, at);
		}
		const last = this.runs[this.runs.length - 1];
		const [parent, next] = last ? [last.el.parentNode as Element, last.el.nextSibling] : this.where();
		const end = last ? last.start + last.n : 1;
		if (at > end) {
			const gap = this.make(at - end);
			parent.insertBefore(gap, next);
			this.runs.push({ el: gap, start: end, n: at - end });
		}
		const el = this.make(1);
		parent.insertBefore(el, next);
		this.runs.push({ el, start: at, n: 1 });
		return el;
	}

	private split(i: number, at: number): Element {
		const r = this.runs[i]!;
		if (r.n === 1) return r.el;
		const parts: Run[] = [];
		const before = at - r.start, after = r.start + r.n - at - 1;
		const copy = (n: number) => {
			const el = r.el.cloneNode(true) as Element;
			this.setCount(el, n);
			return el;
		};
		const parent = r.el.parentNode as Element;
		if (before) parts.push({ el: copy(before), start: r.start, n: before });
		const one = copy(1);
		parts.push({ el: one, start: at, n: 1 });
		if (after) parts.push({ el: copy(after), start: at + 1, n: after });
		for (const p of parts) parent.insertBefore(p.el, r.el);
		parent.removeChild(r.el);
		this.runs.splice(i, 1, ...parts);
		return one;
	}
}

/** Elements under `el` of the given names, looking inside groups (header rows, row groups). */
function walk(el: Element, own: string, groups: RegExp, out: Element[] = []): Element[] {
	for (const c of children(el)) {
		if (c.namespaceURI !== TABLE) continue;
		if (c.localName === own) out.push(c);
		else if (groups.test(c.localName)) walk(c, own, groups, out);
	}
	return out;
}

function runsOf(els: Element[], name: string): Run[] {
	const runs: Run[] = [];
	let at = 1;
	for (const el of els) {
		const n = count(attr(el, TABLE, name));
		runs.push({ el, start: at, n });
		at += n;
	}
	return runs;
}

class OdsDoc {
	changed = false;
	private auto: Element;
	private styles = new Map<string, Element>();
	private dataStyles = new Set<string>();
	private made = new Map<string, string>();
	private names = new Set<string>();
	private calcext: string | null;

	constructor(private doc: Document, stylesDoc: Document | null, private date1904: boolean, private sheetName: Map<string, string>) {
		const root = doc.documentElement;
		for (const [prefix, ns] of PREFIXES) if (!root.lookupPrefix(ns)) root.setAttributeNS(XMLNS, `xmlns:${prefix}`, ns);
		this.calcext = root.lookupPrefix(CALCEXT);
		let auto = children(root).find((c) => c.namespaceURI === OFFICE && c.localName === "automatic-styles");
		if (!auto) {
			auto = this.el(OFFICE, "automatic-styles");
			root.insertBefore(auto, children(root).find((c) => c.namespaceURI === OFFICE && c.localName === "body") ?? null);
		}
		this.auto = auto;
		for (const d of [stylesDoc, doc]) {
			if (!d) continue;
			for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "style"))) {
				const n = attr(el, STYLE, "name");
				if (n) {
					this.names.add(n);
					if (attr(el, STYLE, "family") === "table-cell") this.styles.set(n, el);
				}
			}
			for (const el of Array.from(d.getElementsByTagNameNS(NUMBER, "*"))) {
				const n = /-style$/.test(el.localName) ? attr(el, STYLE, "name") : null;
				if (n) {
					this.names.add(n);
					this.dataStyles.add(n);
				}
			}
		}
	}

	private el(ns: string, local: string): Element {
		const prefix = this.doc.documentElement.lookupPrefix(ns);
		return this.doc.createElementNS(ns, prefix ? `${prefix}:${local}` : local);
	}

	private set(el: Element, ns: string, local: string, value: string): void {
		const prefix = ns === CALCEXT ? this.calcext : this.doc.documentElement.lookupPrefix(ns);
		if (ns === CALCEXT && !prefix) return;
		el.setAttributeNS(ns, prefix ? `${prefix}:${local}` : local, value);
	}

	private fresh(base: string): string {
		let n = 1;
		while (this.names.has(`${base}${n}`)) n++;
		this.names.add(`${base}${n}`);
		return `${base}${n}`;
	}

	sheet(table: Element, was: Sheet, now: Sheet, wbWas: Workbook, wbNow: Workbook): void {
		// Unprotect Sheet: the protection and its password go, as LibreOffice's Tools › Protect Sheet unticked.
		if (was.protection && !now.protection) {
			for (const a of ["protected", "protection-key", "protection-key-digest-algorithm", "protection-key-digest-algorithm-2"]) table.removeAttributeNS(TABLE, a);
			for (const c of Array.from(table.childNodes)) if (c.nodeType === 1 && (c as Element).localName === "table-protection") table.removeChild(c);
			this.changed = true;
		} else if (JSON.stringify(was.protection ?? null) !== JSON.stringify(now.protection ?? null)) refuse("sheet protection");

		const counter = (local: string) => (el: Element, n: number) => {
			if (n === 1) el.removeAttributeNS(TABLE, local);
			else this.set(el, TABLE, local, String(n));
		};
		const isRows = (c: Element) => c.namespaceURI === TABLE && /^table-(?:header-)?rows$|^table-row(?:-group)?$/.test(c.localName);
		const rowRuns = new Runs(runsOf(walk(table, "table-row", /^table-(?:header-)?rows$|^table-row-group$/), "number-rows-repeated"), (n) => {
			const row = this.el(TABLE, "table-row");
			if (n > 1) this.set(row, TABLE, "number-rows-repeated", String(n));
			row.appendChild(this.el(TABLE, "table-cell"));
			return row;
		}, () => [table, children(table).find((c) => c.namespaceURI === TABLE && c.localName === "named-expressions") ?? null], counter("number-rows-repeated"));
		const cellRuns = new Map<Element, Runs>();
		const columns = walk(table, "table-column", /^table-(?:header-)?columns$|^table-column-group$/);
		const colRuns = new Runs(runsOf(columns, "number-columns-repeated"), (n) => {
			const col = this.el(TABLE, "table-column");
			if (n > 1) this.set(col, TABLE, "number-columns-repeated", String(n));
			return col;
		}, () => [table, children(table).find(isRows) ?? null], counter("number-columns-repeated"));
		// A cell's format, when it has none of its own: its column's.
		const colDefault = (c: number): string | null => {
			let at = 1;
			for (const col of columns) {
				const n = count(attr(col, TABLE, "number-columns-repeated"));
				if (c < at + n) return attr(col, TABLE, "default-cell-style-name");
				at += n;
			}
			return null;
		};
		const cellAt = (row: number, col: number): Element => {
			const r = rowRuns.at(row);
			let runs = cellRuns.get(r);
			if (!runs) {
				runs = new Runs(runsOf(children(r).filter((c) => c.namespaceURI === TABLE && (c.localName === "table-cell" || c.localName === "covered-table-cell")), "number-columns-repeated"), (n) => {
					const cell = this.el(TABLE, "table-cell");
					if (n > 1) this.set(cell, TABLE, "number-columns-repeated", String(n));
					return cell;
				}, () => [r, null], counter("number-columns-repeated"));
				cellRuns.set(r, runs);
			}
			return runs.at(col);
		};

		const refs = new Set([...was.cells.keys(), ...now.cells.keys(), ...was.blank?.keys() ?? [], ...now.blank?.keys() ?? []]);
		for (const ref of refs) {
			const before = was.cells.get(ref), after = now.cells.get(ref);
			const lookWas = styleAt(wbWas, was, ref), lookNow = styleAt(wbNow, now, ref);
			const looks = LOOK.filter((k) => JSON.stringify(lookWas?.[k] ?? null) !== JSON.stringify(lookNow?.[k] ?? null));
			const values = content(before) !== content(after);
			if (!values && !looks.length) continue;
			const at = parseA1(ref)!;
			const cell = cellAt(at.row, at.col);
			this.changed = true;
			if (looks.length) this.restyle(cell, attr(cell, TABLE, "style-name") ?? colDefault(at.col), looks, lookNow ?? wbNow.styles?.[0]);
			if (values) {
				// A formula that only has a new result keeps the file's own text for it, which Ingot may have read loosely.
				const same = !!before?.formula && before.formula === after?.formula && (before.spill ?? "") === (after?.spill ?? "");
				const kept = same ? (["formula", "number-matrix-columns-spanned", "number-matrix-rows-spanned"] as const).map((n) => [n, attr(cell, TABLE, n)] as const) : [];
				this.fill(cell, after, lookNow?.fmt ?? "General");
				for (const [n, v] of kept) if (v !== null) this.set(cell, TABLE, n, v);
			}
		}

		for (const ref of new Set([...was.comments?.keys() ?? [], ...now.comments?.keys() ?? []])) {
			const before = was.comments?.get(ref), after = now.comments?.get(ref);
			if ((before?.text ?? null) === (after?.text ?? null) && (before?.author ?? null) === (after?.author ?? null)) continue;
			const at = parseA1(ref)!;
			this.changed = true;
			this.note(cellAt(at.row, at.col), after);
		}

		for (const c of new Set([...was.widths?.keys() ?? [], ...now.widths?.keys() ?? []])) {
			const w = now.widths?.get(c);
			if (w === was.widths?.get(c)) continue;
			this.changed = true;
			// A size of 0 is kept as one (as Ingot reads an .xlsx file's), not as a hidden column.
			const col = colRuns.at(c);
			col.removeAttributeNS(TABLE, "visibility");
			this.set(col, TABLE, "style-name", this.sized("table-column", w ?? now.defaultWidth ?? 64));
		}
		// Hidden rows and columns (Hide, Unhide).
		for (const c of new Set([...was.hiddenCols ?? [], ...now.hiddenCols ?? []])) {
			const hide = !!now.hiddenCols?.has(c);
			if (hide === !!was.hiddenCols?.has(c)) continue;
			this.changed = true;
			const col = colRuns.at(c);
			if (hide) this.set(col, TABLE, "visibility", "collapse");
			else col.removeAttributeNS(TABLE, "visibility");
		}
		for (const r of new Set([...was.hiddenRows ?? [], ...now.hiddenRows ?? []])) {
			const hide = !!now.hiddenRows?.has(r);
			if (hide === !!was.hiddenRows?.has(r)) continue;
			this.changed = true;
			const row = rowRuns.at(r);
			if (hide) this.set(row, TABLE, "visibility", "collapse");
			else row.removeAttributeNS(TABLE, "visibility");
		}
		for (const r of new Set([...was.heights?.keys() ?? [], ...now.heights?.keys() ?? []])) {
			const h = now.heights?.get(r);
			if (h === was.heights?.get(r)) continue;
			this.changed = true;
			const row = rowRuns.at(r);
			row.removeAttributeNS(TABLE, "visibility");
			this.set(row, TABLE, "style-name", this.sized("table-row", h));
		}
	}

	/** Sets or removes a cell's note, keeping the size and place LibreOffice gave its box. */
	private note(cell: Element, comment: { text: string; author?: string } | undefined): void {
		const old = children(cell).find((c) => c.namespaceURI === OFFICE && c.localName === "annotation");
		if (!comment) {
			if (!old) return;
			// A note on a range of text ends at its own mark.
			const name = attr(old, OFFICE, "name");
			if (name) for (const end of Array.from(this.doc.getElementsByTagNameNS(OFFICE, "annotation-end"))) if (attr(end, OFFICE, "name") === name) end.parentNode?.removeChild(end);
			cell.removeChild(old);
			return;
		}
		const note = old ?? this.el(OFFICE, "annotation");
		if (!old) cell.insertBefore(note, cell.firstChild);
		for (const c of children(note)) if (c.namespaceURI === TEXT || (c.namespaceURI === DC && c.localName === "creator")) note.removeChild(c);
		if (comment.author) {
			const creator = this.el(DC, "creator");
			creator.appendChild(this.doc.createTextNode(comment.author));
			note.insertBefore(creator, note.firstChild);
		}
		for (const line of comment.text.split(/\r?\n/)) note.appendChild(this.paragraph(line));
	}

	/** A column or row style of the given size in pixels; a row without one fits its contents. */
	private sized(family: "table-column" | "table-row", px: number | undefined): string {
		const key = `${family}|${px ?? ""}`;
		const known = this.made.get(key);
		if (known) return known;
		const style = this.el(STYLE, "style");
		const name = this.fresh(family === "table-column" ? "ingot-co" : "ingot-ro");
		this.set(style, STYLE, "name", name);
		this.set(style, STYLE, "family", family);
		const props = this.el(STYLE, `${family}-properties`);
		const length = `${((px ?? 17) / 96).toFixed(4)}in`;
		if (family === "table-column") this.set(props, STYLE, "column-width", length);
		else {
			this.set(props, STYLE, "row-height", length);
			this.set(props, STYLE, "use-optimal-row-height", px === undefined ? "true" : "false");
		}
		this.set(props, FO, "break-before", "auto");
		style.appendChild(props);
		this.auto.appendChild(style);
		this.made.set(key, name);
		return name;
	}

	// ---------- values ----------

	private fill(cell: Element, c: Cell | undefined, fmt: string): void {
		for (const [ns, local] of [[OFFICE, "value-type"], [OFFICE, "value"], [OFFICE, "date-value"], [OFFICE, "time-value"], [OFFICE, "boolean-value"], [OFFICE, "string-value"], [OFFICE, "currency"], [CALCEXT, "value-type"], [TABLE, "formula"], [TABLE, "number-matrix-columns-spanned"], [TABLE, "number-matrix-rows-spanned"]] as const) cell.removeAttributeNS(ns, local);
		for (const p of children(cell)) if (p.namespaceURI === TEXT) cell.removeChild(p);
		const value = c?.value === "" ? null : c?.value ?? null;
		if (!c || (value === null && !c.formula)) return;
		if (c.formula) {
			// "of" names OpenDocument's formula syntax, by the prefix the file gives it.
			this.set(cell, TABLE, "formula", `${this.doc.documentElement.lookupPrefix(OF) ?? "of"}:=${odfFormula(c.formula, this.sheetName)}`);
			const spill = c.spill?.split(":");
			const end = spill?.[1] ? parseA1(spill[1]) : null, start = spill?.[0] ? parseA1(spill[0]) : null;
			if (start && end) {
				this.set(cell, TABLE, "number-matrix-columns-spanned", String(end.col - start.col + 1));
				this.set(cell, TABLE, "number-matrix-rows-spanned", String(end.row - start.row + 1));
			}
		}
		const type = (t: string) => {
			this.set(cell, OFFICE, "value-type", t);
			this.set(cell, CALCEXT, "value-type", t);
		};
		let shown = c.text || (value === null ? "" : String(value));
		if (c.error) {
			// A formula's error, as LibreOffice writes one; a file without its extensions holds it as text.
			if (this.calcext) {
				this.set(cell, OFFICE, "value-type", "float");
				this.set(cell, OFFICE, "value", "0");
				this.set(cell, CALCEXT, "value-type", "error");
			} else this.set(cell, OFFICE, "value-type", "string");
		} else if (typeof value === "boolean") {
			type("boolean");
			this.set(cell, OFFICE, "boolean-value", String(value));
			shown = value ? "TRUE" : "FALSE";
		} else if (typeof value === "number") {
			const plain = fmt.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]|am\/pm|a\/p/gi, "").replace(/[[\]]/g, "");
			// A date has a year, a month or a day; "m" next to hours or seconds is minutes.
			const dated = /[dy]/i.test(plain) || /m/i.test(plain.replace(/h+[^a-z]*m+|m+[^a-z]*s+/gi, ""));
			if (isDateFormat(fmt) && dated && value >= 0) {
				type("date");
				this.set(cell, OFFICE, "date-value", isoDate(value, this.date1904));
			} else if (isDateFormat(fmt) && value >= 0) {
				type("time");
				this.set(cell, OFFICE, "time-value", isoTime(value));
			} else {
				type(/%/.test(plain) ? "percentage" : "float");
				this.set(cell, OFFICE, "value", String(value));
			}
		} else {
			type("string");
			if (c.formula) this.set(cell, OFFICE, "string-value", String(value ?? ""));
		}
		for (const line of shown.split(/\r?\n/)) cell.appendChild(this.paragraph(line));
	}

	/** A line of text as a paragraph: runs of spaces and tabs written as OpenDocument keeps them. */
	private paragraph(line: string): Element {
		const p = this.el(TEXT, "p");
		let run = "";
		const flush = () => {
			if (run) p.appendChild(this.doc.createTextNode(run));
			run = "";
		};
		for (let i = 0; i < line.length;) {
			const ch = line[i]!;
			if (ch === "\t") {
				flush();
				p.appendChild(this.el(TEXT, "tab"));
				i++;
			} else if (ch === " " && (i === 0 || line[i - 1] === " " || line[i - 1] === "\t")) {
				let j = i;
				while (line[j] === " ") j++;
				flush();
				const s = this.el(TEXT, "s");
				if (j - i > 1) this.set(s, TEXT, "c", String(j - i));
				p.appendChild(s);
				i = j;
			} else {
				run += ch;
				i++;
			}
		}
		flush();
		return p;
	}

	// ---------- formats ----------

	private restyle(cell: Element, was: string | null, parts: (keyof CellStyle)[], look: CellStyle | undefined): void {
		if (parts.includes("unlocked")) refuse("cells' locking");
		const change: Partial<Record<keyof CellStyle, unknown>> = {};
		for (const k of parts) change[k] = look?.[k];
		const key = `${was ?? ""}|${JSON.stringify(change)}|${parts.join()}`;
		let name = this.made.get(key);
		if (!name) {
			const own = was ? this.styles.get(was) : undefined;
			// One of the file's automatic styles is copied; a named style (Default, Heading) is built on.
			const style = own && own.parentNode === this.auto ? own.cloneNode(true) as Element : this.el(STYLE, "style");
			name = this.fresh("ingot-ce");
			this.set(style, STYLE, "name", name);
			this.set(style, STYLE, "family", "table-cell");
			if (!(own && own.parentNode === this.auto)) {
				const parent = was && this.styles.has(was) ? was : this.styles.has("Default") ? "Default" : null;
				if (parent) this.set(style, STYLE, "parent-style-name", parent);
			}
			this.apply(style, parts, look);
			this.auto.appendChild(style);
			this.styles.set(name, style);
			this.made.set(key, name);
		}
		this.set(cell, TABLE, "style-name", name);
	}

	/** A style's properties element of a kind, added in the order OpenDocument wants them if it isn't there. */
	private props(style: Element, kind: "table-cell" | "paragraph" | "text"): Element {
		const local = `${kind}-properties`;
		const found = children(style).find((c) => c.namespaceURI === STYLE && c.localName === local);
		if (found) return found;
		const order = ["table-cell-properties", "paragraph-properties", "text-properties"];
		const el = this.el(STYLE, local);
		const next = children(style).find((c) => !(c.namespaceURI === STYLE && order.indexOf(c.localName) !== -1 && order.indexOf(c.localName) < order.indexOf(local)));
		style.insertBefore(el, next ?? null);
		return el;
	}

	private apply(style: Element, parts: (keyof CellStyle)[], look: CellStyle | undefined): void {
		const text = () => this.props(style, "text"), cellProps = () => this.props(style, "table-cell");
		const three = (el: Element, ns: string, local: string, value: string | null) => {
			for (const [n, l] of [[ns, local], [STYLE, `${local}-asian`], [STYLE, `${local}-complex`]] as const) {
				if (value === null) el.removeAttributeNS(n, l);
				else this.set(el, n, l, value);
			}
		};
		for (const part of parts) {
			switch (part) {
				case "bold": three(text(), FO, "font-weight", look?.bold ? "bold" : "normal"); break;
				case "italic": three(text(), FO, "font-style", look?.italic ? "italic" : "normal"); break;
				case "underline":
					this.set(text(), STYLE, "text-underline-style", look?.underline ? "solid" : "none");
					if (look?.underline) {
						this.set(text(), STYLE, "text-underline-width", "auto");
						this.set(text(), STYLE, "text-underline-color", "font-color");
					}
					break;
				case "strike":
					this.set(text(), STYLE, "text-line-through-style", look?.strike ? "solid" : "none");
					if (look?.strike) this.set(text(), STYLE, "text-line-through-type", "single");
					break;
				case "color":
					if (look?.color) {
						this.set(text(), FO, "color", look.color);
						text().removeAttributeNS(STYLE, "use-window-font-color");
					} else {
						text().removeAttributeNS(FO, "color");
						this.set(text(), STYLE, "use-window-font-color", "true");
					}
					break;
				case "fill": this.set(cellProps(), FO, "background-color", look?.fill ?? "transparent"); break;
				case "align":
					if (look?.align) {
						this.set(this.props(style, "paragraph"), FO, "text-align", look.align === "left" ? "start" : look.align === "right" ? "end" : "center");
						this.set(cellProps(), STYLE, "text-align-source", "fix");
					} else {
						this.props(style, "paragraph").removeAttributeNS(FO, "text-align");
						this.set(cellProps(), STYLE, "text-align-source", "value-type");
					}
					break;
				case "wrap": this.set(cellProps(), FO, "wrap-option", look?.wrap ? "wrap" : "no-wrap"); break;
				case "size": three(text(), FO, "font-size", look?.size ? `${look.size}pt` : null); break;
				case "font":
					for (const n of ["font-name", "font-name-asian", "font-name-complex"]) text().removeAttributeNS(STYLE, n);
					if (look?.font) this.set(text(), FO, "font-family", /^[\w-]+$/.test(look.font) ? look.font : `'${look.font.replace(/'/g, "")}'`);
					else text().removeAttributeNS(FO, "font-family");
					break;
				case "border": {
					const p = cellProps();
					const all = attr(p, FO, "border");
					if (all !== null) {
						p.removeAttributeNS(FO, "border");
						for (const side of ["top", "right", "bottom", "left"]) if (!attr(p, FO, `border-${side}`)) this.set(p, FO, `border-${side}`, all);
					}
					for (const side of ["top", "right", "bottom", "left"] as const) this.set(p, FO, `border-${side}`, odfLine(look?.border?.[side]));
					break;
				}
				case "diagonal":
					this.set(cellProps(), STYLE, "diagonal-tl-br", odfLine(look?.diagonal?.down ? look.diagonal.line : undefined));
					this.set(cellProps(), STYLE, "diagonal-bl-tr", odfLine(look?.diagonal?.up ? look.diagonal.line : undefined));
					break;
				case "fmt":
					if (!look?.fmt || look.fmt === "General") style.removeAttributeNS(STYLE, "data-style-name");
					else this.set(style, STYLE, "data-style-name", this.numberStyle(look.fmt));
					break;
			}
		}
	}

	/** The name of a number style for an Excel format code, added to the file. */
	private numberStyle(fmt: string): string {
		const key = `number|${fmt}`;
		const known = this.made.get(key);
		if (known) return known;
		const sections = splitSections(fmt);
		if (sections.length > 2 || !sections[0]) refuse(`the number format ${fmt}`);
		const name = this.fresh("ingot-N");
		const parts = sections.map((s) => numberParts(s, fmt));
		if (parts.length === 2) {
			// The first section is for numbers 0 and up, the style's own for the rest.
			const first = this.dataStyle(parts[0]!, `${name}P0`);
			this.names.add(`${name}P0`);
			const main = this.dataStyle(parts[1]!, name);
			const map = this.el(STYLE, "map");
			this.set(map, STYLE, "condition", "value()>=0");
			this.set(map, STYLE, "apply-style-name", `${name}P0`);
			main.appendChild(map);
			this.auto.appendChild(first);
			this.auto.appendChild(main);
		} else this.auto.appendChild(this.dataStyle(parts[0]!, name));
		this.made.set(key, name);
		return name;
	}

	private dataStyle(p: NumberParts, name: string): Element {
		const style = this.el(NUMBER, p.kind);
		this.set(style, STYLE, "name", name);
		if (p.elapsed) this.set(style, NUMBER, "truncate-on-overflow", "false");
		if (p.color) {
			const t = this.el(STYLE, "text-properties");
			this.set(t, FO, "color", p.color);
			style.appendChild(t);
		}
		for (const part of p.parts) {
			const el = this.el(NUMBER, part.el);
			for (const [k, v] of Object.entries(part.attrs ?? {})) this.set(el, NUMBER, k, v);
			if (part.text !== undefined) el.appendChild(this.doc.createTextNode(part.text));
			style.appendChild(el);
		}
		return style;
	}
}

/** An Excel border line as OpenDocument writes it. */
function odfLine(line: BorderLine | undefined): string {
	if (!line) return "none";
	// Without a colour, the line is automatic: black.
	const color = line.color ? ` ${line.color}` : "";
	const looks: Record<string, string> = {
		hair: "0.06pt solid", thin: "0.74pt solid", medium: "1.76pt solid", thick: "2.49pt solid", double: "2.01pt double",
		dotted: "0.74pt dotted", dashed: "0.74pt dashed", mediumDashed: "1.76pt dashed", dashDot: "0.74pt dash-dot",
		mediumDashDot: "1.76pt dash-dot", dashDotDot: "0.74pt dash-dot-dot", mediumDashDotDot: "1.76pt dash-dot-dot", slantDashDot: "1.76pt dash-dot",
	};
	return `${looks[line.style] ?? "0.74pt solid"}${color}`;
}

function isoDate(serial: number, date1904: boolean): string {
	const ms = Math.round(serial * 86400000) + (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30));
	return new Date(ms).toISOString().replace(/\.000Z$|Z$/, "");
}

function isoTime(serial: number): string {
	const total = Math.round(serial * 86400000);
	const h = Math.floor(total / 3600000), m = Math.floor((total % 3600000) / 60000), s = (total % 60000) / 1000;
	return `PT${String(h).padStart(2, "0")}H${String(m).padStart(2, "0")}M${s.toFixed(3).padStart(6, "0").replace(/\.000$/, "")}S`;
}

// ---------- number formats ----------

interface NumberParts {
	kind: "number-style" | "percentage-style" | "currency-style" | "date-style" | "time-style" | "text-style";
	color?: string;
	elapsed?: boolean;
	parts: { el: string; attrs?: Record<string, string>; text?: string }[];
}

function splitSections(fmt: string): string[] {
	const out: string[] = [];
	let cur = "";
	for (let i = 0; i < fmt.length; i++) {
		const ch = fmt[i]!;
		if (ch === '"') {
			const j = fmt.indexOf('"', i + 1);
			const end = j === -1 ? fmt.length : j;
			cur += fmt.slice(i, end + 1);
			i = end;
		} else if (ch === "\\") {
			cur += fmt.slice(i, i + 2);
			i++;
		} else if (ch === ";") {
			out.push(cur);
			cur = "";
		} else cur += ch;
	}
	out.push(cur);
	return out;
}

const COLORS: Record<string, string> = { black: "#000000", blue: "#0000ff", cyan: "#00ffff", green: "#00ff00", magenta: "#ff00ff", red: "#ff0000", white: "#ffffff", yellow: "#ffff00" };

/** One section of an Excel format code as the parts of an OpenDocument number style. */
function numberParts(section: string, whole: string): NumberParts {
	const no = (): never => refuse(`the number format ${whole}`);
	const p: NumberParts = { kind: "number-style", parts: [] };
	const text = (t: string) => {
		const last = p.parts[p.parts.length - 1];
		if (last?.el === "text") last.text += t;
		else p.parts.push({ el: "text", text: t });
	};
	const dated = /[dy]|[hs]|am\/pm|a\/p/i.test(section.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi, ""));
	const tokens: string[] = [];
	for (let i = 0; i < section.length;) {
		const rest = section.slice(i);
		const m = /^(?:"[^"]*"?|\\.|\[[^\]]*\]|_.|\*.|AM\/PM|A\/P|y+|m+|d+|h+|s+(?:\.0+)?|[0#?,.]+(?:E[+-][0#]+)?|@|%|.)/i.exec(rest)!;
		tokens.push(m[0]);
		i += m[0].length;
	}
	let hasNumber = false;
	/** The nearest date or time letter before (step -1) or after (step 1) token `from`. */
	const near = (from: number, step: number): string => {
		for (let j = from; j >= 0 && j < tokens.length; j += step) {
			const m = /^\[?([ydmhs])/i.exec(tokens[j]!);
			if (m) return m[1]!.toLowerCase();
		}
		return "";
	};
	for (const [i, t] of tokens.entries()) {
		const lower = t.toLowerCase();
		const quoted = t.startsWith('"') ? t.replace(/^"|"$/g, "") : null;
		if ((quoted === "$" || t === "$") && !dated) {
			// A currency symbol, as LibreOffice writes "$".
			p.kind = "currency-style";
			p.parts.push({ el: "currency-symbol", text: "$" });
		} else if (quoted !== null) text(quoted);
		else if (t.startsWith("\\")) text(t.slice(1));
		else if (t.startsWith("_")) text(" ");
		else if (t.startsWith("*")) continue;
		else if (t.startsWith("[")) {
			const inner = t.slice(1, -1).toLowerCase();
			if (COLORS[inner]) p.color = COLORS[inner];
			else if (/^h+$|^m+$|^s+$/.test(inner)) {
				p.elapsed = true;
				p.parts.push({ el: inner[0] === "h" ? "hours" : inner[0] === "m" ? "minutes" : "seconds", attrs: inner.length > 1 || inner[0] !== "h" ? { style: "long" } : {} });
			} else if (/^\$[^-]*(-[0-9a-f]+)?$/i.test(inner)) {
				const symbol = t.slice(2, -1).split("-")[0]!;
				if (symbol) {
					p.kind = "currency-style";
					p.parts.push({ el: "currency-symbol", text: symbol });
				}
			} else no();
		} else if (dated && /^(?:y+|m+|d+|h+|s+(?:\.0+)?|am\/pm|a\/p)$/i.test(t)) {
			const long: Record<string, string> = t.length > 1 ? { style: "long" } : {};
			if (lower.startsWith("y")) p.parts.push({ el: "year", attrs: t.length > 2 ? { style: "long" } : {} });
			else if (lower.startsWith("d")) p.parts.push(t.length >= 3 ? { el: "day-of-week", attrs: t.length > 3 ? { style: "long" } : {} } : { el: "day", attrs: long });
			else if (lower.startsWith("h")) p.parts.push({ el: "hours", attrs: long });
			else if (lower.startsWith("s")) {
				const [secs, dec = ""] = t.split(".") as [string, string?];
				p.parts.push({ el: "seconds", attrs: { ...(secs.length > 1 ? { style: "long" } : {}), ...(dec ? { "decimal-places": String(dec.length) } : {}) } });
			} else if (lower.startsWith("a")) p.parts.push({ el: "am-pm" });
			// "m" is minutes just after hours or just before seconds, otherwise the month.
			else if (t.length <= 2 && (near(i - 1, -1) === "h" || near(i + 1, 1) === "s")) p.parts.push({ el: "minutes", attrs: long });
			else p.parts.push({ el: "month", attrs: t.length >= 3 ? { textual: "true", ...(t.length > 3 ? { style: "long" } : {}) } : long });
		} else if (/^[0#?,.]+(?:E[+-][0#]+)?$/i.test(t) && /[0#?]/.test(t)) {
			if (hasNumber) no();
			hasNumber = true;
			const [mant, exp] = t.toUpperCase().split(/E[+-]/) as [string, string?];
			const [ints, decs = ""] = mant.split(".") as [string, string?];
			if (/,$/.test(ints) || /\?/.test(ints + decs)) no();
			const attrs: Record<string, string> = { "decimal-places": String(decs.replace(/,/g, "").length), "min-integer-digits": String((ints.match(/0/g) ?? []).length) };
			if (/[0#],[0#]/.test(ints)) attrs.grouping = "true";
			if (exp !== undefined) p.parts.push({ el: "scientific-number", attrs: { ...attrs, "min-exponent-digits": String(exp.length) } });
			else {
				attrs["min-decimal-places"] = attrs["decimal-places"]!;
				p.parts.push({ el: "number", attrs });
			}
		} else if (t === "@") {
			p.kind = "text-style";
			p.parts.push({ el: "text-content" });
		} else if (t === "%") {
			p.kind = "percentage-style";
			text("%");
		} else if (/^[a-z]$/i.test(t) && !/^[eE]$/.test(t)) no();
		else text(t);
	}
	if (dated) {
		if (hasNumber) no();
		p.kind = p.parts.some((x) => ["year", "month", "day", "day-of-week"].includes(x.el)) ? "date-style" : "time-style";
	}
	if (p.kind === "text-style" && hasNumber) no();
	if (!p.parts.length) no();
	return p;
}

// ---------- formulas ----------

/** Excel's functions LibreOffice names its own way in OpenDocument formulas (its own list). */
const MICROSOFT = new Set(["AGGREGATE", "BAHTTEXT", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.INV", "CEILING", "CEILING.MATH", "CEILING.PRECISE",
	"CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T",
	"COVARIANCE.P", "COVARIANCE.S", "DROP", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND", "EXPON.DIST", "F.DIST.RT", "F.INV.RT", "F.TEST",
	"FILTER", "FILTERXML", "FLOOR", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT",
	"FORECAST.LINEAR", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "HSTACK", "HYPGEOM.DIST", "IFS", "ISO.CEILING", "LET", "LOGNORM.DIST", "LOGNORM.INV",
	"MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
	"PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC", "PERCENTRANK.INC", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG",
	"RANK.EQ", "SEQUENCE", "SORT", "SORTBY", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE",
	"TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "UNIQUE", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST",
	"WORKDAY.INTL", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "Z.TEST"]);
const LEGACY = new Set(["CHIDIST", "CHIINV", "CHITEST", "FDIST", "FINV", "NORMSDIST", "NORMSINV", "TDIST"]);
const RENAMED: Record<string, string> = { "ERROR.TYPE": "ERRORTYPE", FORMULATEXT: "FORMULA" };

/** A function's name as OpenDocument formulas write it. */
function odfName(name: string): string {
	const upper = name.toUpperCase();
	if (upper === "ANCHORARRAY" || upper === "SINGLE") refuse("a formula with # or @");
	if (MICROSOFT.has(upper)) return `COM.MICROSOFT.${upper}`;
	if (LEGACY.has(upper)) return `LEGACY.${upper}`;
	return RENAMED[upper] ?? name;
}

/** A formula as Excel stores it in a file ("SUM(Data!A1:B2,3)") in OpenDocument's form ("SUM([$Data.A1:.B2];3)"), without "of:=". */
export function odfFormula(formula: string, sheetName: ReadonlyMap<string, string> = new Map()): string {
	// A reference to another sheet's deleted cells (Sheet1!#REF!) is just #REF!, as LibreOffice writes it.
	formula = formula.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part : part.replace(/(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!#REF!/giu, "#REF!")).join("");
	const refs: string[] = [];
	const marked = mapRefs(formula, (t) => {
		if (t.sheet?.includes(":") || t.sheet?.startsWith("[")) refuse("a formula that refers to several sheets or to another file");
		const own = t.sheet === undefined ? null : sheetName.get(t.sheet.toLowerCase()) ?? t.sheet;
		const sheet = own === null ? "" : /^[\p{L}_][\p{L}\p{N}_]*$/u.test(own) ? `$${own}` : `$'${own.replace(/'/g, "''")}'`;
		const [a, b] = t.body.toUpperCase().split(":") as [string, string?];
		refs.push(`[${sheet}.${a}${b === undefined ? "" : `:.${b}`}]`);
		return `\uE000${refs.length - 1}\uE001`;
	});
	let out = "";
	let braces = 0;
	for (let i = 0; i < marked.length;) {
		const ch = marked[i]!;
		if (ch === '"') {
			let j = i + 1;
			while (j < marked.length && !(marked[j] === '"' && marked[j + 1] !== '"')) j += marked[j] === '"' ? 2 : 1;
			out += marked.slice(i, j + 1);
			i = j + 1;
			continue;
		}
		if (ch === "[" || ch === "'") refuse("a formula that refers to a table or another file");
		if (ch === "{") braces++;
		else if (ch === "}") braces--;
		if (ch === ",") out += ";";
		else if (ch === ";" && braces > 0) out += "|";
		else out += ch;
		i++;
	}
	// Function names, outside text in quotes.
	out = out.split(/("(?:[^"]|"")*")/).map((part, k) => k % 2 ? part : part
		.replace(/(^|[^\p{L}\p{N}_.])(?:_xlfn\.|_xlws\.)*([A-Za-z][A-Za-z0-9.]*)(?=\s*\()/gu, (_m, before: string, name: string) => before + odfName(name))
		.replace(/_xlpm\./g, "")).join("");
	// Excel's intersection of two ranges is a space between them; OpenDocument's is "!".
	out = out.replace(/(\uE000\d+\uE001)\s+(?=\uE000)/g, "$1!");
	return out.replace(/\uE000(\d+)\uE001/g, (_m, n: string) => refs[Number(n)]!);
}

// ---------- inserting and deleting rows and columns ----------

const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const CHART = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
const XLINK = "http://www.w3.org/1999/xlink";
const ROW_GROUPS = /^table-(?:header-)?rows$|^table-row-group$/;
const COL_GROUPS = /^table-(?:header-)?columns$|^table-column-group$/;

function sheetTables(doc: Document): Element[] {
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	return body ? children(body).filter((t) => t.namespaceURI === TABLE && t.localName === "table") : [];
}

/** The content of each chart (and other object) the file embeds, by its path in the file. */
async function chartDocs(zip: JSZip, doc: Document, parseXml: ParseXml): Promise<Map<string, Document>> {
	const out = new Map<string, Document>();
	for (const obj of Array.from(doc.getElementsByTagNameNS(DRAW, "object"))) {
		const href = (obj.getAttributeNS(XLINK, "href") ?? "").replace(/^\.\//, "").replace(/\/$/, "");
		if (!href || /^[a-z]+:/i.test(href) || out.has(`${href}/content.xml`)) continue;
		const xml = await zip.file(`${href}/content.xml`)?.async("string");
		if (xml) out.set(`${href}/content.xml`, parseXml(xml.replace(/^\uFEFF/, "")));
	}
	return out;
}

const cellEls = (row: Element): Element[] => children(row).filter((c) => c.namespaceURI === TABLE && (c.localName === "table-cell" || c.localName === "covered-table-cell"));

/** The element named `local` in place of `el`, with its attributes and contents. */
function rename(el: Element, local: string): Element {
	const doc = el.ownerDocument;
	const out = doc.createElementNS(TABLE, el.prefix ? `${el.prefix}:${local}` : local);
	for (const a of Array.from(el.attributes)) {
		if (a.namespaceURI) out.setAttributeNS(a.namespaceURI, a.name, a.value);
		else out.setAttribute(a.name, a.value);
	}
	while (el.firstChild) out.appendChild(el.firstChild);
	el.parentNode!.replaceChild(out, el);
	return out;
}

/**
 * Inserts or deletes rows or columns of `table` in the .ods file, and moves every reference to them across the file:
 * formulas, named ranges, validations, conditional formats, filters and sorts, print ranges, drawings' anchors and
 * charts' data. What it can't move (pivot tables reading or on the sheet, tracked changes, scenarios and the like) is
 * refused, before anything changes.
 */
function shiftOds(doc: Document, stylesDoc: Document | null, charts: Document[], table: Element, s: Shift): void {
	const name = s.sheet;
	const row = s.axis === "row";
	const max = row ? MAX_ROW : MAX_COL;
	const end = s.at - s.count - 1;
	const onSheet = (text: string | null) => !!text && text.split(/\s+/).some((r) => anchorSheet(r.split(":")[0]!)?.toLowerCase() === name.toLowerCase());
	const all = (d: Document, ns: string, local: string) => Array.from(d.getElementsByTagNameNS(ns, local));
	const docs = [doc, ...stylesDoc ? [stylesDoc] : [], ...charts];

	// What can't be moved.
	for (const local of ["tracked-changes", "scenario", "consolidation", "label-ranges", "cell-range-source", "detective", "dde-links"]) {
		if (all(doc, TABLE, local).length) refuse(`inserted or deleted rows or columns in a file with ${local === "tracked-changes" ? "tracked changes" : local.replace(/-/g, " ")}`);
	}
	if (Array.from(doc.getElementsByTagNameNS("*", "sparkline-groups")).length) refuse("inserted or deleted rows or columns in a file with sparklines");
	// A pivot table moves with its sheet, but can't be cut through or lose what it reads, as in Excel.
	for (const p of all(doc, TABLE, "data-pilot-table")) {
		const target = attr(p, TABLE, "target-range-address");
		if (target && onSheet(target)) {
			const at = parseSpan(target, row);
			if (at && (s.count > 0 ? at[0] < s.at && at[1] >= s.at : !(at[1] < s.at || at[0] > end))) refuse("inserted or deleted rows or columns through a pivot table");
		}
		for (const src of all(doc, TABLE, "source-cell-range").filter((x) => p.contains(x))) {
			const range = attr(src, TABLE, "cell-range-address");
			if (range && onSheet(range) && shiftList(range, null, s) === null) refuse("deleted all the cells a pivot table reads");
		}
	}
	for (const t of sheetTables(doc)) {
		for (const c of all(doc, TABLE, "table-cell").filter((x) => t.contains(x))) {
			if (/^msoxl:/i.test(attr(c, TABLE, "formula") ?? "")) refuse("inserted or deleted rows or columns in a file with formulas in Excel's own form");
		}
	}

	// A protected sheet's rows and columns stay put, as LibreOffice and Excel keep them.
	if (attr(table, TABLE, "protected") === "true") refuse("inserted or deleted rows or columns on a protected sheet");
	// Old (Ctrl+Shift+Enter) array formulas fill a block that can't be split, as in Excel.
	{
		let rr = 1;
		for (const el of walk(table, "table-row", ROW_GROUPS)) {
			const rep = count(attr(el, TABLE, "number-rows-repeated"));
			let cc = 1;
			for (const cell of cellEls(el)) {
				const n = count(attr(cell, TABLE, "number-columns-repeated"));
				const mc = attr(cell, TABLE, "number-matrix-columns-spanned"), mr = attr(cell, TABLE, "number-matrix-rows-spanned");
				if (mc || mr) {
					const [lo, hi] = row ? [rr, rr + count(mr) - 1] : [cc, cc + count(mc) - 1];
					const split = s.count < 0 ? (lo < s.at && hi >= s.at) || (lo <= end && hi > end) : lo < s.at && hi >= s.at;
					if (split) refuse("inserted or deleted rows or columns through an array formula");
				}
				cc += n;
			}
			rr += rep;
		}
	}

	// Merged cells on the sheet, which grow and shrink with it as in Excel; one gone, or down to one cell, is no more.
	const merges: { r1: number; c1: number; r2: number; c2: number }[] = [];
	let r = 1;
	for (const el of walk(table, "table-row", ROW_GROUPS)) {
		const rep = count(attr(el, TABLE, "number-rows-repeated"));
		let c = 1;
		for (const cell of cellEls(el)) {
			const n = count(attr(cell, TABLE, "number-columns-repeated"));
			const cs = count(attr(cell, TABLE, "number-columns-spanned")), rs = count(attr(cell, TABLE, "number-rows-spanned"));
			if (cell.localName === "table-cell" && rep === 1 && n === 1 && (cs > 1 || rs > 1)) {
				const [lo, hi] = row ? [r, r + rs - 1] : [c, c + cs - 1];
				const moved = shiftSpan(lo, hi, s.at, s.count);
				if (moved && moved[0] <= max) {
					const m = row ? { r1: moved[0], r2: Math.min(moved[1], max), c1: c, c2: c + cs - 1 } : { r1: r, r2: r + rs - 1, c1: moved[0], c2: Math.min(moved[1], max) };
					if (m.r2 > m.r1 || m.c2 > m.c1) merges.push(m);
				}
			}
			c += n;
		}
		r += rep;
	}
	if (merges.reduce((n, m) => n + (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1), 0) > 200_000) refuse("inserted or deleted rows or columns through merged cells that large");

	// Filters and sorts name their columns by place in their range, which moves when a column inside it does.
	if (!row) {
		for (const db of all(doc, TABLE, "database-range")) {
			const range = attr(db, TABLE, "target-range-address");
			if (!range || !onSheet(range)) continue;
			const before = parseCols(range);
			const after = shiftRange(range, null, s);
			if (!before || !after) continue;
			const now = parseCols(after)!;
			// A condition, sort key or subtotal on a deleted column goes, as Excel drops a deleted column's filter.
			const gone: Element[] = [];
			for (const el of Array.from(db.getElementsByTagNameNS(TABLE, "*"))) {
				for (const key of ["field-number", "group-by-field-number"]) {
					const v = attr(el, TABLE, key);
					if (v === null) continue;
					const moved = shiftSpan(before[0] + Number(v), before[0] + Number(v), s.at, s.count);
					if (moved) el.setAttributeNS(TABLE, attrName(el, TABLE, key), String(moved[0] - now[0]));
					else gone.push(el);
				}
			}
			for (const el of gone) {
				let parent = el.parentNode as Element | null;
				parent?.removeChild(el);
				// Empty and/or groups, filters, sorts and subtotal rules left behind go too.
				while (parent && parent !== db && !Array.from(parent.childNodes).some((n) => n.nodeType === 1)
					&& ["filter", "filter-and", "filter-or", "sort", "subtotal-rule", "subtotal-rules"].includes(parent.localName)) {
					const up = parent.parentNode as Element | null;
					up?.removeChild(parent);
					parent = up;
				}
			}
		}
	}

	// The rows or columns themselves.
	const counter = (local: string) => (el: Element, n: number) => {
		if (n === 1) el.removeAttributeNS(TABLE, local);
		else el.setAttributeNS(TABLE, attrName(el, TABLE, local), String(n));
	};
	const make = (local: string, rep: string) => (n: number): Element => {
		const el = doc.createElementNS(TABLE, `${doc.documentElement.lookupPrefix(TABLE) ?? "table"}:${local}`);
		if (n > 1) el.setAttributeNS(TABLE, attrName(el, TABLE, rep), String(n));
		if (local === "table-row") el.appendChild(make("table-cell", "number-columns-repeated")(1));
		return el;
	};
	/** Inserts or deletes in a line of elements each covering `rep` places. */
	const line = (els: () => Element[], local: string, rep: string, limit: number) => {
		const total = els().reduce((n, el) => n + count(attr(el, TABLE, rep)), 0);
		if (s.at > total) return;
		const runs = new Runs(runsOf(els(), rep), make(local, rep), () => { throw new Error("no line"); }, counter(rep));
		if (s.count > 0) {
			const at = runs.at(s.at);
			at.parentNode!.insertBefore(make(local, rep)(s.count), at);
			// What's pushed past the end of the sheet drops off (Ingot has already refused it if anything there had data).
			let over = total + s.count - limit;
			for (const el of els().reverse()) {
				if (over <= 0) break;
				const n = count(attr(el, TABLE, rep));
				if (n > over) {
					counter(rep)(el, n - over);
					over = 0;
				} else {
					el.parentNode!.removeChild(el);
					over -= n;
				}
			}
		} else {
			const last = Math.min(end, total);
			runs.at(s.at);
			runs.at(last);
			let at = 1;
			for (const el of els()) {
				const n = count(attr(el, TABLE, rep));
				if (at >= s.at && at <= last) el.parentNode!.removeChild(el);
				at += n;
			}
		}
	};
	if (row) line(() => walk(table, "table-row", ROW_GROUPS), "table-row", "number-rows-repeated", MAX_ROW);
	else {
		line(() => walk(table, "table-column", COL_GROUPS), "table-column", "number-columns-repeated", MAX_COL);
		for (const el of walk(table, "table-row", ROW_GROUPS)) line(() => cellEls(el), "table-cell", "number-columns-repeated", MAX_COL);
	}
	// A group left with nothing in it goes.
	for (const g of Array.from(table.getElementsByTagNameNS(TABLE, "*")).reverse()) {
		if ((ROW_GROUPS.test(g.localName) || COL_GROUPS.test(g.localName)) && !children(g).some((c) => c.namespaceURI === TABLE)) g.parentNode?.removeChild(g);
	}
	if (!walk(table, "table-row", ROW_GROUPS).length) table.appendChild(make("table-row", "number-rows-repeated")(1));

	// The merges, where they are now.
	const rowRuns = new Runs(runsOf(walk(table, "table-row", ROW_GROUPS), "number-rows-repeated"), make("table-row", "number-rows-repeated"), () => [table, null], counter("number-rows-repeated"));
	const cellRuns = new Map<Element, Runs>();
	const cellAt = (rr: number, cc: number): Element => {
		const el = rowRuns.at(rr);
		let runs = cellRuns.get(el);
		if (!runs) cellRuns.set(el, runs = new Runs(runsOf(cellEls(el), "number-columns-repeated"), make("table-cell", "number-columns-repeated"), () => [el, null], counter("number-columns-repeated")));
		return runs.at(cc);
	};
	/** A cell as the other kind (covered or not); the row's cells are counted afresh after. */
	const swap = (el: Element, local: string): Element => {
		cellRuns.delete(el.parentNode as Element);
		return rename(el, local);
	};
	for (const c of all(doc, TABLE, "table-cell").filter((x) => table.contains(x))) {
		c.removeAttributeNS(TABLE, "number-columns-spanned");
		c.removeAttributeNS(TABLE, "number-rows-spanned");
	}
	const inMerge = (rr: number, cc: number) => merges.some((m) => rr >= m.r1 && rr <= m.r2 && cc >= m.c1 && cc <= m.c2);
	for (const m of merges) {
		for (let rr = m.r1; rr <= m.r2; rr++) {
			for (let cc = m.c1; cc <= m.c2; cc++) {
				let el = cellAt(rr, cc);
				const anchor = rr === m.r1 && cc === m.c1;
				if (anchor && el.localName !== "table-cell") el = swap(el, "table-cell");
				if (!anchor && el.localName !== "covered-table-cell") swap(el, "covered-table-cell");
				if (anchor) {
					if (m.c2 > m.c1) el.setAttributeNS(TABLE, attrName(el, TABLE, "number-columns-spanned"), String(m.c2 - m.c1 + 1));
					if (m.r2 > m.r1) el.setAttributeNS(TABLE, attrName(el, TABLE, "number-rows-spanned"), String(m.r2 - m.r1 + 1));
				}
			}
		}
	}
	// A covered cell outside every merge now shows.
	r = 1;
	for (const el of walk(table, "table-row", ROW_GROUPS)) {
		const rep = count(attr(el, TABLE, "number-rows-repeated"));
		let c = 1;
		for (const cell of cellEls(el)) {
			const n = count(attr(cell, TABLE, "number-columns-repeated"));
			if (cell.localName === "covered-table-cell") {
				let inside = false;
				for (let k = 0; k < Math.min(rep, 2000) && !inside; k++) for (let j = 0; j < Math.min(n, 2000) && !inside; j++) inside = inMerge(r + k, c + j);
				if (!inside) swap(cell, "table-cell");
				else if (rep > 1 || n > 1) {
					// Partly inside: one cell at a time.
					for (let k = 0; k < rep; k++) for (let j = 0; j < n; j++) if (!inMerge(r + k, c + j)) {
						const one = cellAt(r + k, c + j);
						if (one.localName === "covered-table-cell") swap(one, "table-cell");
					}
				}
			}
			c += n;
		}
		r += rep;
	}

	// References across the file.
	const ownTable = (el: Element): string | null => {
		for (let p: Node | null = el; p; p = p.parentNode) {
			const e = p as Element;
			if (e.namespaceURI === TABLE && e.localName === "table") return attr(e, TABLE, "name");
		}
		return null;
	};
	for (const d of docs) {
		for (const el of Array.from(d.getElementsByTagNameNS("*", "*"))) {
			if (!el.attributes.length) continue;
			const own = d === doc ? ownTable(el) : null;
			const base = attr(el, TABLE, "base-cell-address") ?? attr(el, CALCEXT, "base-cell-address") ?? attr(el, STYLE, "base-cell-address");
			const near = base ? anchorSheet(base) ?? own : own;
			for (const a of Array.from(el.attributes)) {
				const ns = a.namespaceURI, local = a.localName ?? a.name;
				const set = (v: string) => el.setAttributeNS(ns, a.name, v);
				if (ns === TABLE && local === "formula") set(shiftOdfFormula(a.value, own, s));
				else if ((ns === TABLE && (local === "expression" || local === "condition")) || (ns === CALCEXT && local === "value") || (ns === STYLE && local === "condition")) set(shiftOdfFormula(a.value, near, s));
				else if (local === "base-cell-address" && (ns === TABLE || ns === CALCEXT || ns === STYLE)) set(shiftAnchor(a.value, own, s));
				else if (ns === TABLE && local === "end-cell-address") set(shiftAnchor(a.value, own, s));
				else if (ns === TABLE && local === "print-ranges") {
					const v = shiftList(a.value, own, s);
					if (v === null) el.removeAttributeNS(ns, local);
					else set(v);
				} else if ((ns === TABLE && local === "target-range-address") || (ns === CALCEXT && local === "target-range-address")) {
					const v = shiftList(a.value, own, s);
					// A conditional format or database range whose cells all went goes with them.
					if (v === null) el.parentNode?.removeChild(el);
					else set(v);
				} else if (ns === TABLE && local === "cell-range-address" && el.localName === "named-range") {
					const v = shiftList(a.value, own, s);
					// A named range whose cells all went is #REF!, as LibreOffice and Excel leave it.
					set(v ?? "#REF!");
				} else if ((ns === TABLE && (local === "cell-range-address" || local === "condition-source-range-address")) || (ns === DRAW && local === "notify-on-update-of-ranges") || (ns === CHART && (local === "values-cell-range-address" || local === "label-cell-address"))) {
					const v = shiftList(a.value, own, s);
					if (v !== null) set(v);
					// A chart series whose cells all went goes too; a label, categories or the like without cells is left out.
					else if (ns === CHART && local === "values-cell-range-address" && el.localName === "series") el.parentNode?.removeChild(el);
					else el.removeAttributeNS(ns, local);
				}
			}
		}
	}
}

/** The first and last row (or column) of a range address, or null. */
function parseSpan(range: string, rows: boolean): [number, number] | null {
	const m = /\.\$?([A-Za-z]{1,3})\$?(\d+)(?::(?:[^.]*)\.\$?([A-Za-z]{1,3})\$?(\d+))?/.exec(range);
	if (!m) return null;
	if (!rows) return parseCols(range);
	return [Number(m[2]), Number(m[4] ?? m[2])];
}

/** The first and last column of a range address, or null. */
function parseCols(range: string): [number, number] | null {
	const m = /\.\$?([A-Za-z]{1,3})\$?\d*(?::(?:[^.]*)\.\$?([A-Za-z]{1,3}))?/.exec(range);
	if (!m) return null;
	const toIndex = (c: string) => [...c.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
	return [toIndex(m[1]!), toIndex(m[2] ?? m[1]!)];
}

/** An attribute's qualified name as the element's document writes the namespace. */
function attrName(el: Element, ns: string, local: string): string {
	const prefix = el.ownerDocument.documentElement.lookupPrefix(ns) ?? el.lookupPrefix(ns);
	return prefix ? `${prefix}:${local}` : local;
}

/** The .ods file with only the rows or columns in `shift` inserted or deleted (for tests: what saveOds compares with). */
export async function shiftOdsFile(original: Uint8Array, shift: Shift, parseXml: ParseXml, serialize: (doc: Document) => string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(original);
	const doc = parseXml((await zip.file("content.xml")!.async("string")).replace(/^\uFEFF/, ""));
	const stylesXml = await zip.file("styles.xml")?.async("string");
	const stylesDoc = stylesXml ? parseXml(stylesXml.replace(/^\uFEFF/, "")) : null;
	const tables = sheetTables(doc);
	const names = sheetNames(tables.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`));
	const k = names.findIndex((n) => n.toLowerCase() === shift.sheet.toLowerCase());
	const charts = await chartDocs(zip, doc, parseXml);
	shiftOds(doc, stylesDoc, [...charts.values()], tables[k]!, { ...shift, sheet: attr(tables[k]!, TABLE, "name") ?? names[k]! });
	zip.file("content.xml", serialize(doc));
	if (stylesDoc) zip.file("styles.xml", serialize(stylesDoc));
	for (const [path, d] of charts) zip.file(path, serialize(d));
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
