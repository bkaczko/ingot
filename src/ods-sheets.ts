// Adds, renames, deletes, moves, hides and unhides sheets in an .ods file, as sheets.ts does in an .xlsx file and
// LibreOffice does in its own: a renamed sheet's references follow it (formulas, named ranges, validations, conditional
// formats, charts, filters, print ranges, pivot tables), and references to a deleted sheet become #REF!.
import { sheetOf } from "./ods-shift";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const CHART = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
const CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
const XLINK = "http://www.w3.org/1999/xlink";

export type OdsSheetChange =
	| { kind: "rename"; from: string; to: string }
	| { kind: "delete"; name: string }
	| { kind: "add"; name: string; at: number }
	| { kind: "move"; order: string[] }
	| { kind: "hide" | "unhide"; name: string };

export class OdsSheetError extends Error {}

const children = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const attr = (el: Element, ns: string, name: string): string | null => el.getAttributeNS(ns, name) || null;
const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
const qname = (el: Element, ns: string, local: string): string => {
	const prefix = el.ownerDocument.documentElement.lookupPrefix(ns);
	return prefix ? `${prefix}:${local}` : local;
};

/** A sheet's name as OpenDocument writes it in a reference: quoted unless it's a plain word. */
export function odfSheet(name: string): string {
	return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export function sheetTables(doc: Document): Element[] {
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	return body ? children(body).filter((t) => t.namespaceURI === TABLE && t.localName === "table") : [];
}

/** Splits at `sep` outside quotes. */
function split(text: string, sep: string): string[] {
	const out: string[] = [];
	let cur = "", quoted = false;
	for (const ch of text) {
		if (ch === "'") quoted = !quoted;
		if (!quoted && ch === sep) {
			out.push(cur);
			cur = "";
		} else cur += ch;
	}
	out.push(cur);
	return out;
}

const POINT = /^(\$?)('(?:[^']|'')+'|[^.'[\]:\s#]*)?(\..*)$/;

/**
 * One reference ("$Sheet2.A1:.A5", "Sheet1.B1:Sheet3.B1") with its sheets renamed, or null when it points into the
 * deleted sheet. `order` is the sheets' order before the change, for a run of sheets that ends on the deleted one.
 */
function mapRange(text: string, change: OdsSheetChange, order: string[]): string | null {
	const parts = split(text, ":");
	if (parts.length > 2) return text;
	const points = parts.map((p) => POINT.exec(p));
	if (points.some((m) => !m)) return text;
	const ms = points as RegExpExecArray[];
	const sheets = ms.map((m) => (m[2] ? sheetOf(m[2]) : null));
	if (!sheets.some((s) => s !== null)) return text;
	const write = (k: number, name: string) => `${ms[k]![1]}${odfSheet(name)}${ms[k]![3]}`;
	if (change.kind === "rename") {
		return ms.map((m, k) => (sheets[k] !== null && same(sheets[k]!, change.from) ? write(k, change.to) : m[0])).join(":");
	}
	if (change.kind !== "delete") return text;
	const a = sheets[0] ?? null, b = sheets[1] ?? null;
	// One sheet's cells.
	if (a === null || b === null || same(a, b)) return [a, b].some((s) => s !== null && same(s, change.name)) ? null : text;
	// A run of sheets: an end on the deleted sheet moves in to the next one, as in Excel.
	const lower = order.map((s) => s.toLowerCase());
	let lo = lower.indexOf(a.toLowerCase()), hi = lower.indexOf(b.toLowerCase());
	const gone = lower.indexOf(change.name.toLowerCase());
	if (lo < 0 || hi < 0 || (lo !== gone && hi !== gone)) return text;
	const flip = lo > hi;
	if (flip) [lo, hi] = [hi, lo];
	if (lo === gone) lo++;
	if (hi === gone) hi--;
	if (lo > hi) return null;
	const [first, last] = flip ? [hi, lo] : [lo, hi];
	return `${write(0, order[first]!)}:${write(1, order[last]!)}`;
}

/** A space-separated list of references with the change made; those into a deleted sheet are left out. */
function mapList(list: string, change: OdsSheetChange, order: string[]): string | null {
	const items = split(list.trim(), " ").filter(Boolean);
	if (!items.length) return list;
	const kept = items.map((r) => mapRange(r, change, order)).filter((r): r is string => r !== null);
	return kept.length ? kept.join(" ") : null;
}

/** A formula with the change made to its references (inside brackets); text in quotes is left alone. */
export function mapOdfFormula(f: string, change: OdsSheetChange, order: string[]): string {
	let out = "";
	for (let i = 0; i < f.length;) {
		const ch = f[i]!;
		if (ch === '"') {
			let j = i + 1;
			while (j < f.length && !(f[j] === '"' && f[j + 1] !== '"')) j += f[j] === '"' ? 2 : 1;
			out += f.slice(i, j + 1);
			i = j + 1;
			continue;
		}
		if (ch === "[") {
			let j = i + 1, quoted = false;
			for (; j < f.length; j++) {
				if (f[j] === "'") quoted = !quoted;
				else if (f[j] === "]" && !quoted) break;
			}
			if (j >= f.length) j = f.indexOf("]", i + 1);
			if (j < 0) {
				out += f.slice(i);
				break;
			}
			const inner = f.slice(i + 1, j);
			// Another file's cells ('file:///…'#$Sheet1.A1) aren't this file's sheets.
			const moved = split(inner, "#").length > 1 ? inner : mapRange(inner, change, order);
			out += moved === null ? "[#REF!]" : `[${moved}]`;
			i = j + 1;
			continue;
		}
		out += ch;
		i++;
	}
	return out;
}

/** The sheet a single cell reference names ("$Sheet1.$A$1" → "Sheet1"), or null. */
function sheetAt(text: string | null): string | null {
	const m = text ? POINT.exec(split(text.trim(), ":")[0]!) : null;
	return m?.[2] ? sheetOf(m[2]) : null;
}

/**
 * Makes the change in the file's content, styles, charts and view settings. The new name has been checked already;
 * `order` is the sheets' names (as the file has them) before the change.
 */
export function changeOdsSheets(doc: Document, stylesDoc: Document | null, charts: Document[], settings: Document | null, change: OdsSheetChange): void {
	const tables = sheetTables(doc);
	const order = tables.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`);
	const index = (name: string) => {
		const i = order.findIndex((n) => same(n, name));
		if (i < 0) throw new OdsSheetError(`No sheet named "${name}".`);
		return i;
	};
	const all = (d: Document, ns: string, local: string) => Array.from(d.getElementsByTagNameNS(ns, local));

	if (change.kind === "rename" || change.kind === "delete") {
		const name = change.kind === "rename" ? change.from : change.name;
		const i = index(name);
		if (change.kind === "delete") {
			// A pivot table reading the sheet, or on it, as in Excel and sheets.ts.
			for (const p of all(doc, TABLE, "data-pilot-table")) {
				const target = sheetAt(attr(p, TABLE, "target-range-address"));
				const sources = Array.from(p.getElementsByTagNameNS(TABLE, "source-cell-range")).map((s) => sheetAt(attr(s, TABLE, "cell-range-address")));
				if (sources.some((s) => s !== null && same(s, name))) throw new OdsSheetError(`A pivot table reads ${name}. Change the pivot table's source in LibreOffice before deleting the sheet.`);
				if (target && same(target, name)) throw new OdsSheetError(`${name} has a pivot table. Delete it in LibreOffice.`);
			}
		}
		for (const d of [doc, ...stylesDoc ? [stylesDoc] : [], ...charts]) {
			for (const el of Array.from(d.getElementsByTagNameNS("*", "*"))) {
				if (!el.attributes.length) continue;
				for (const a of Array.from(el.attributes)) {
					const ns = a.namespaceURI, local = a.localName ?? a.name;
					const set = (v: string) => el.setAttributeNS(ns, a.name, v);
					if ((ns === TABLE && (local === "formula" || local === "expression" || local === "condition")) || (ns === CALCEXT && local === "value") || (ns === STYLE && local === "condition")) {
						const v = mapOdfFormula(a.value, change, order);
						if (v !== a.value) set(v);
						continue;
					}
					// A link to a place on a renamed sheet follows it; one to a deleted sheet stays, as in Excel.
					if (ns === XLINK && local === "href" && a.value.startsWith("#")) {
						const v = mapList(a.value.slice(1), change, order);
						if (v && v !== a.value.slice(1)) set(`#${v}`);
						continue;
					}
					const isRef = (ns === TABLE && ["base-cell-address", "end-cell-address", "print-ranges", "target-range-address", "cell-range-address", "condition-source-range-address", "cell-address"].includes(local))
						|| ((ns === CALCEXT || ns === STYLE) && (local === "base-cell-address" || local === "target-range-address"))
						|| (ns === DRAW && local === "notify-on-update-of-ranges")
						|| (ns === CHART && (local === "values-cell-range-address" || local === "label-cell-address"));
					if (!isRef) continue;
					const v = mapList(a.value, change, order);
					if (v === a.value) continue;
					if (v !== null) set(v);
					else if (el.localName === "named-range" || el.localName === "named-expression") set("#REF!");
					// What was only on the deleted sheet (a validation, filter, conditional format, a chart's series) goes with it.
					else if (["content-validation", "database-range", "conditional-format", "series"].includes(el.localName) && (local !== "label-cell-address")) el.parentNode?.removeChild(el);
					else el.removeAttributeNS(ns, local);
				}
			}
		}
		if (change.kind === "rename") tables[i]!.setAttributeNS(TABLE, qname(tables[i]!, TABLE, "name"), change.to);
		else tables[i]!.parentNode!.removeChild(tables[i]!);
	} else if (change.kind === "add") {
		// Built on a showing sheet's style (its page), shown.
		const look = tables.find((t) => !hiddenTable(doc, stylesDoc, t)) ?? tables[0];
		const el = doc.createElementNS(TABLE, qname(tables[0]!, TABLE, "table"));
		el.setAttributeNS(TABLE, qname(tables[0]!, TABLE, "name"), change.name);
		const style = look && attr(look, TABLE, "style-name");
		if (style) el.setAttributeNS(TABLE, qname(tables[0]!, TABLE, "style-name"), look && hiddenTable(doc, stylesDoc, look) ? tableStyle(doc, stylesDoc, style, true) : style);
		const col = el.appendChild(doc.createElementNS(TABLE, qname(tables[0]!, TABLE, "table-column")));
		void col;
		const row = el.appendChild(doc.createElementNS(TABLE, qname(tables[0]!, TABLE, "table-row")));
		row.appendChild(doc.createElementNS(TABLE, qname(tables[0]!, TABLE, "table-cell")));
		const after = tables[Math.min(change.at, tables.length) - 1];
		const parent = tables[0]!.parentNode!;
		parent.insertBefore(el, after ? after.nextSibling : tables[0]!);
	} else if (change.kind === "move") {
		const moved = change.order.map((n) => tables[index(n)]!);
		const parent = tables[0]!.parentNode!;
		const anchor = tables[tables.length - 1]!.nextSibling;
		for (const t of moved) parent.insertBefore(t, anchor);
	} else {
		const t = tables[index(change.name)]!;
		const style = attr(t, TABLE, "style-name");
		t.setAttributeNS(TABLE, qname(t, TABLE, "style-name"), tableStyle(doc, stylesDoc, style, change.kind === "unhide"));
	}
	if (settings) viewSettings(settings, change, order);
}

/** Whether a sheet's table style hides it. */
function hiddenTable(doc: Document, stylesDoc: Document | null, t: Element): boolean {
	const style = attr(t, TABLE, "style-name");
	const el = style ? findStyle(doc, stylesDoc, style) : undefined;
	const props = el && children(el).find((c) => c.localName === "table-properties");
	return !!props && attr(props, TABLE, "display") === "false";
}

function findStyle(doc: Document, stylesDoc: Document | null, name: string): Element | undefined {
	for (const d of [doc, stylesDoc]) {
		const el = d && Array.from(d.getElementsByTagNameNS(STYLE, "style")).find((s) => attr(s, STYLE, "name") === name && attr(s, STYLE, "family") === "table");
		if (el) return el;
	}
	return undefined;
}

/** The name of a table style like `base` (its page and the rest), shown or hidden, added to the file's automatic styles if need be. */
function tableStyle(doc: Document, stylesDoc: Document | null, base: string | null, shown: boolean): string {
	const own = base ? findStyle(doc, stylesDoc, base) : undefined;
	const style = own ? own.cloneNode(true) as Element : doc.createElementNS(STYLE, qname(doc.documentElement, STYLE, "style"));
	const taken = new Set(Array.from(doc.getElementsByTagNameNS(STYLE, "style")).map((s) => attr(s, STYLE, "name")));
	let n = 1;
	while (taken.has(`ingot-ta${n}`)) n++;
	const name = `ingot-ta${n}`;
	style.setAttributeNS(STYLE, qname(doc.documentElement, STYLE, "name"), name);
	style.setAttributeNS(STYLE, qname(doc.documentElement, STYLE, "family"), "table");
	style.removeAttributeNS(STYLE, "display-name");
	let props = children(style).find((c) => c.localName === "table-properties");
	if (!props) props = style.appendChild(doc.createElementNS(STYLE, qname(doc.documentElement, STYLE, "table-properties")));
	props.setAttributeNS(TABLE, qname(doc.documentElement, TABLE, "display"), shown ? "true" : "false");
	let auto = doc.getElementsByTagNameNS(OFFICE, "automatic-styles")[0];
	if (!auto) {
		auto = doc.createElementNS(OFFICE, qname(doc.documentElement, OFFICE, "automatic-styles"));
		const body = doc.getElementsByTagNameNS(OFFICE, "body")[0];
		doc.documentElement.insertBefore(auto, body ?? null);
	}
	auto.appendChild(style);
	return name;
}

/** LibreOffice's view of each sheet (frozen panes, scroll) is kept by name, and so is the sheet it opens on. */
function viewSettings(settings: Document, change: OdsSheetChange, order: string[]): void {
	const items = Array.from(settings.getElementsByTagNameNS(CONFIG, "*"));
	if (change.kind === "rename") {
		for (const el of items) {
			if (el.localName === "config-item-map-entry" && el.parentNode && (el.parentNode as Element).localName === "config-item-map-named"
				&& attr(el.parentNode as Element, CONFIG, "name") === "Tables" && same(attr(el, CONFIG, "name") ?? "", change.from)) {
				el.setAttributeNS(CONFIG, qname(el, CONFIG, "name"), change.to);
			}
			if (el.localName === "config-item" && attr(el, CONFIG, "name") === "ActiveTable" && same(el.textContent ?? "", change.from)) el.textContent = change.to;
		}
	} else if (change.kind === "delete") {
		const rest = order.filter((n) => !same(n, change.name));
		for (const el of items) {
			if (el.localName === "config-item-map-entry" && (el.parentNode as Element | null)?.localName === "config-item-map-named"
				&& attr(el.parentNode as Element, CONFIG, "name") === "Tables" && same(attr(el, CONFIG, "name") ?? "", change.name)) el.parentNode!.removeChild(el);
			if (el.localName === "config-item" && attr(el, CONFIG, "name") === "ActiveTable" && same(el.textContent ?? "", change.name)) el.textContent = rest[Math.min(order.findIndex((n) => same(n, change.name)), rest.length - 1)] ?? "";
		}
	} else if (change.kind === "add") {
		for (const el of items) if (el.localName === "config-item" && attr(el, CONFIG, "name") === "ActiveTable") el.textContent = change.name;
	}
}
