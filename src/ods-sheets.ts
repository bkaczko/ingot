// Adds, renames, deletes, moves, hides and unhides sheets in an .ods file, as sheets.ts does in an .xlsx file and
// LibreOffice does in its own: a renamed sheet's references follow it (formulas, named ranges, validations, conditional
// formats, charts, filters, print ranges, pivot tables), and references to a deleted sheet become #REF!. A sheet can be
// duplicated too, with what's its own (notes, pictures, charts, filters, pivot tables), as Excel's Create a copy does.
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
	/** `own`: only what names the sheet alone, not a run of sheets it's in (for the copy of a sheet). */
	| { kind: "rename"; from: string; to: string; own?: boolean }
	/** A copy of `from` after it, named `name`. */
	| { kind: "copy"; from: string; name: string }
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
		if (change.own && sheets[0] && sheets[1] && !same(sheets[0], sheets[1])) return text;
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

/** Makes the change in every reference the elements hold in their attributes. */
function changeRefs(els: Element[], change: OdsSheetChange, order: string[]): void {
	for (const el of els) {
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
				// In the copy of a sheet, links go where they did, as in Excel.
				if (change.kind === "rename" && change.own) continue;
				const v = mapList(a.value.slice(1), change, order);
				if (v && v !== a.value.slice(1)) set(`#${v}`);
				continue;
			}
			const isRef = (ns === TABLE && ["base-cell-address", "end-cell-address", "print-ranges", "target-range-address", "cell-range-address", "condition-source-range-address", "cell-address", "scenario-ranges", "label-cell-range-address", "data-cell-range-address", "source-cell-range-addresses", "target-cell-address", "buttons"].includes(local))
				|| ((ns === CALCEXT || ns === STYLE) && (local === "base-cell-address" || local === "target-range-address"))
				|| (ns === CALCEXT && el.localName === "sparkline" && (local === "cell-address" || local === "data-range"))
				|| (ns === DRAW && local === "notify-on-update-of-ranges")
				|| (ns === CHART && (local === "values-cell-range-address" || local === "label-cell-address"));
			if (!isRef) continue;
			const v = mapList(a.value, change, order);
			if (v === a.value) continue;
			if (v !== null) set(v);
			else if (el.localName === "named-range" || el.localName === "named-expression") set("#REF!");
			// What was only on the deleted sheet (a validation, filter, conditional format, a chart's series) goes with it.
			else if (["content-validation", "database-range", "conditional-format", "series", "sparkline", "label-range", "consolidation"].includes(el.localName) && (local !== "label-cell-address")) el.parentNode?.removeChild(el);
			else el.removeAttributeNS(ns, local);
		}
	}
}

/** Makes a chart that was copied with its sheet read the copy. */
export function chartToCopy(chart: Document, from: string, to: string): void {
	changeRefs(Array.from(chart.getElementsByTagNameNS("*", "*")), { kind: "rename", from, to, own: true }, []);
}

/** Takes out the lists a change left with nothing in them: sparklines and label ranges. */
function dropEmptied(doc: Document): void {
	for (const [ns, local] of [[CALCEXT, "sparklines"], [CALCEXT, "sparkline-group"], [CALCEXT, "sparkline-groups"], [TABLE, "label-ranges"]] as const) {
		for (const el of Array.from(doc.getElementsByTagNameNS(ns, local))) {
			if (!children(el).length || (local === "sparkline-group" && !children(el).some((c) => c.localName === "sparklines"))) el.parentNode?.removeChild(el);
		}
	}
}

/** Whether a sheet is a scenario's (Tools › Scenarios): its cells for the sheet before it, or before other scenarios of that. */
const isScenario = (t: Element | undefined): boolean => !!t && children(t).some((c) => c.namespaceURI === TABLE && c.localName === "scenario");

/** The scenarios' sheets of the sheet at `i`, which follow it. */
function scenariosOf(tables: Element[], i: number): Element[] {
	const out: Element[] = [];
	if (!isScenario(tables[i])) for (let k = i + 1; isScenario(tables[k]); k++) out.push(tables[k]!);
	return out;
}

/**
 * The record of changes (Edit › Track Changes) names its sheets by number: each given its new one. What was recorded on
 * a deleted sheet goes with it.
 */
function renumberChanges(doc: Document, before: Element[]): void {
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	const list = body && children(body).find((c) => c.namespaceURI === TABLE && c.localName === "tracked-changes");
	if (!list) return;
	const after = sheetTables(doc), to = before.map((t) => after.indexOf(t));
	if (to.every((n, i) => n === i)) return;
	const gone = new Set<string>();
	for (const change of children(list)) {
		for (const el of [change, ...Array.from(change.getElementsByTagNameNS(TABLE, "*"))]) {
			for (const key of ["table", "start-table", "end-table"]) {
				const v = attr(el, TABLE, key), n = v === null ? undefined : to[Number(v)];
				if (n === undefined) continue;
				if (n >= 0) el.setAttributeNS(TABLE, qname(el, TABLE, key), String(n));
				else if (change.parentNode) {
					gone.add(attr(change, TABLE, "id") ?? "");
					list.removeChild(change);
				}
			}
		}
	}
	for (const el of gone.size ? [...Array.from(list.getElementsByTagNameNS(TABLE, "dependency")), ...Array.from(list.getElementsByTagNameNS(TABLE, "change-deletion"))] : []) {
		if (gone.has(attr(el, TABLE, "id") ?? "")) el.parentNode?.removeChild(el);
	}
}

/**
 * Copies a sheet, as Excel's Create a copy and LibreOffice's Duplicate Sheet do: the copy goes after it, what it says of
 * its own sheet is about the copy, and it has its own checks, names, filter, pivot tables, charts and sparklines.
 * `free` gives an embedded object's copy a folder of its own; returned is which folder each was copied to.
 */
export function copyOdsSheet(doc: Document, settings: Document | null, from: string, name: string, free: () => string): [string, string][] {
	const before = sheetTables(doc), order = before.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`);
	const i = order.findIndex((n) => same(n, from)), table = before[i];
	if (!table) throw new OdsSheetError(`No sheet named "${from}".`);
	if (isScenario(table)) throw new OdsSheetError(`${from} is a scenario of the sheet before it. Copy it in LibreOffice.`);
	const change: OdsSheetChange = { kind: "rename", from, to: name, own: true };
	const mapped = (el: Element) => changeRefs([el, ...Array.from(el.getElementsByTagNameNS("*", "*"))], change, order);
	homeValidations(doc);
	const copy = table.cloneNode(true) as Element;
	mapped(copy);
	copy.setAttributeNS(TABLE, qname(copy, TABLE, "name"), name);
	table.parentNode!.insertBefore(copy, (scenariosOf(before, i).pop() ?? table).nextSibling);
	// Its checks become its own, and a formula of theirs that names the sheet reads the copy.
	homeValidations(doc);
	for (const v of Array.from(doc.getElementsByTagNameNS(TABLE, "content-validation"))) if (same(sheetAt(attr(v, TABLE, "base-cell-address")) ?? "", name)) changeRefs([v], change, order);

	const inCopy = [copy, ...Array.from(copy.getElementsByTagNameNS("*", "*"))];
	// Ids (a form's controls, shapes joined by a line) are given once in a file: the copy's are new, and point at each other.
	const ids = new Map<string, string>(), taken = new Set<string>();
	const isId = (a: Attr) => /^(?:xml|form|draw|text):id$/.test(a.name);
	for (const el of Array.from(doc.getElementsByTagNameNS("*", "*"))) for (const a of Array.from(el.attributes)) if (isId(a)) taken.add(a.value);
	for (const el of inCopy) for (const a of Array.from(el.attributes)) {
		if (!isId(a) || ids.has(a.value)) continue;
		let n = 2;
		while (taken.has(`${a.value}-${n}`)) n++;
		taken.add(`${a.value}-${n}`);
		ids.set(a.value, `${a.value}-${n}`);
	}
	for (const el of ids.size ? inCopy : []) for (const a of Array.from(el.attributes)) {
		if ((isId(a) || ["control", "start-shape", "end-shape", "caption-id", "for", "shape-id"].includes(a.localName)) && ids.has(a.value)) el.setAttributeNS(a.namespaceURI, a.name, ids.get(a.value)!);
	}
	for (const el of inCopy) if (el.namespaceURI === CALCEXT && el.localName === "sparkline-group" && attr(el, CALCEXT, "id")) el.setAttributeNS(CALCEXT, qname(el, CALCEXT, "id"), `{${crypto.randomUUID().toUpperCase()}}`);
	// Charts and other embedded objects, with the picture of each LibreOffice keeps.
	const folders = new Map<string, string>();
	for (const el of inCopy) {
		if (el.namespaceURI !== DRAW || !/^object(?:-ole)?$/.test(el.localName)) continue;
		const href = attr(el, XLINK, "href")?.replace(/^\.\//, "").replace(/\/$/, "");
		if (href && !/^[a-z][a-z0-9+.-]*:|^#|^\.\./i.test(href) && !folders.has(href)) folders.set(href, free());
	}
	for (const el of folders.size ? inCopy : []) {
		const href = attr(el, XLINK, "href"), m = href ? /^(\.\/)?(ObjectReplacements\/)?(.*?)\/?$/.exec(href) : null;
		if (m && folders.has(m[3]!)) el.setAttributeNS(XLINK, qname(el, XLINK, "href"), `${m[1] ?? ""}${m[2] ?? ""}${folders.get(m[3]!)!}`);
	}

	// The sheet's filter, and its pivot tables (which go on reading what they did).
	const names = (local: string) => new Set(Array.from(doc.getElementsByTagNameNS(TABLE, local)).map((e) => attr(e, TABLE, "name")));
	const on = (el: Element) => same(sheetAt(attr(el, TABLE, "target-range-address")) ?? "", from);
	const dbNames = names("database-range");
	for (const db of Array.from(doc.getElementsByTagNameNS(TABLE, "database-range"))) {
		if (!on(db) || attr(db, TABLE, "display-filter-buttons") !== "true") continue;
		const own = db.cloneNode(true) as Element;
		mapped(own);
		own.setAttributeNS(TABLE, qname(own, TABLE, "name"), freeRangeName(dbNames));
		db.parentNode!.insertBefore(own, null);
	}
	const pivots = names("data-pilot-table");
	for (const p of Array.from(doc.getElementsByTagNameNS(TABLE, "data-pilot-table"))) {
		if (!on(p)) continue;
		const own = p.cloneNode(true) as Element;
		// Only where it is, not what it reads: Excel's copy reads the same cells too.
		changeRefs([own], change, order);
		const stem = (attr(p, TABLE, "name") ?? "DataPilot").replace(/\d+$/, "");
		let n = 1;
		while (pivots.has(`${stem}${n}`)) n++;
		pivots.add(`${stem}${n}`);
		own.setAttributeNS(TABLE, qname(own, TABLE, "name"), `${stem}${n}`);
		p.parentNode!.insertBefore(own, null);
	}
	renumberChanges(doc, before);
	if (settings) viewSettings(settings, { kind: "copy", from, name }, order);
	return [...folders];
}

/** A name for a sheet's own database range that no other has. */
export function freeRangeName(taken: Set<string | null>): string {
	let n = 0;
	while (taken.has(`__Anonymous_Sheet_DB__${n}`)) n++;
	taken.add(`__Anonymous_Sheet_DB__${n}`);
	return `__Anonymous_Sheet_DB__${n}`;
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

	if (change.kind === "copy") throw new OdsSheetError("A sheet is copied by copyOdsSheet.");
	if (change.kind === "delete") {
		// A sheet's scenarios are nothing without it.
		const along = scenariosOf(tables, index(change.name));
		if (along.length + 1 >= tables.length) throw new OdsSheetError("A workbook needs a sheet besides a sheet's scenarios.");
		for (const t of along) changeOdsSheets(doc, stylesDoc, charts, settings, { kind: "delete", name: attr(t, TABLE, "name") ?? "" });
		if (along.length) return changeOdsSheets(doc, stylesDoc, charts, settings, change);
	}
	if (change.kind === "rename" || change.kind === "delete") {
		const name = change.kind === "rename" ? change.from : change.name;
		const i = index(name);
		if (change.kind === "delete") {
			homeValidations(doc);
			// A pivot table reading the sheet, or on it, as in Excel and sheets.ts.
			for (const p of all(doc, TABLE, "data-pilot-table")) {
				const target = sheetAt(attr(p, TABLE, "target-range-address"));
				const sources = Array.from(p.getElementsByTagNameNS(TABLE, "source-cell-range")).map((s) => sheetAt(attr(s, TABLE, "cell-range-address")));
				if (sources.some((s) => s !== null && same(s, name))) throw new OdsSheetError(`A pivot table reads ${name}. Change the pivot table's source in LibreOffice before deleting the sheet.`);
				if (target && same(target, name)) throw new OdsSheetError(`${name} has a pivot table. Delete it in LibreOffice.`);
			}
		}
		for (const d of [doc, ...stylesDoc ? [stylesDoc] : [], ...charts]) changeRefs(Array.from(d.getElementsByTagNameNS("*", "*")), change, order);
		dropEmptied(doc);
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
		// After the scenarios of the sheet before it, which stay with their sheet.
		let at = Math.min(change.at, tables.length);
		while (isScenario(tables[at])) at++;
		const after = tables[at - 1];
		const parent = tables[0]!.parentNode!;
		parent.insertBefore(el, after ? after.nextSibling : tables[0]!);
	} else if (change.kind === "move") {
		// A sheet's scenarios go where it goes.
		const own = (t: Element) => !isScenario(t), bases = change.order.map((n) => tables[index(n)]!).filter(own);
		if (tables.some((t) => !own(t)) && tables.filter(own).every((t, i) => t === bases[i])) throw new OdsSheetError("A scenario stays with the sheet it's for. Move that sheet instead.");
		const moved = [...tables.slice(0, tables.findIndex(own)), ...bases.flatMap((t) => [t, ...scenariosOf(tables, tables.indexOf(t))])];
		const parent = tables[0]!.parentNode!;
		const anchor = tables[tables.length - 1]!.nextSibling;
		for (const t of moved) parent.insertBefore(t, anchor);
	} else {
		const t = tables[index(change.name)]!;
		const style = attr(t, TABLE, "style-name");
		t.setAttributeNS(TABLE, qname(t, TABLE, "style-name"), tableStyle(doc, stylesDoc, style, change.kind === "unhide"));
	}
	renumberChanges(doc, tables);
	if (settings) viewSettings(settings, change, order);
}

/**
 * Gives each data validation a base cell on the sheet whose cells use it: LibreOffice can write any sheet's there, and
 * what its formula reads without naming a sheet is on the cells' own. One used on several sheets becomes one for each.
 */
export function homeValidations(doc: Document): void {
	const checks = new Map(Array.from(doc.getElementsByTagNameNS(TABLE, "content-validation")).map((el) => [attr(el, TABLE, "name"), el]));
	if (!checks.size) return;
	const taken = new Set(checks.keys());
	const users = new Map<Element, { sheet: string; cells: Element[] }[]>();
	for (const t of sheetTables(doc)) {
		const sheet = attr(t, TABLE, "name") ?? "", on = new Map<Element, Element[]>();
		for (const kind of ["table-cell", "covered-table-cell"]) for (const cell of Array.from(t.getElementsByTagNameNS(TABLE, kind))) {
			const el = checks.get(attr(cell, TABLE, "content-validation-name"));
			if (!el) continue;
			if (on.has(el)) on.get(el)!.push(cell);
			else on.set(el, [cell]);
		}
		for (const [el, cells] of on) users.set(el, [...(users.get(el) ?? []), { sheet, cells }]);
	}
	for (const [el, list] of users) {
		const base = attr(el, TABLE, "base-cell-address");
		const at = sheetAt(base), cell = /\.(\$?[A-Z]+\$?\d+)$/i.exec(base ?? "")?.[1] ?? "A1";
		const own = list.find((u) => at !== null && same(u.sheet, at)) ?? list[0]!;
		const home = (check: Element, sheet: string) => check.setAttributeNS(TABLE, qname(check, TABLE, "base-cell-address"), `${/^[\p{L}_][\p{L}\p{N}_]*$/u.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`}.${cell}`);
		for (const u of list) {
			if (u === own) continue;
			const copy = el.cloneNode(true) as Element;
			let n = 1;
			while (taken.has(`val${n}`)) n++;
			taken.add(`val${n}`);
			copy.setAttributeNS(TABLE, qname(copy, TABLE, "name"), `val${n}`);
			home(copy, u.sheet);
			el.parentNode!.insertBefore(copy, el.nextSibling);
			for (const c of u.cells) c.setAttributeNS(TABLE, qname(c, TABLE, "content-validation-name"), `val${n}`);
		}
		if (at === null || !same(own.sheet, at)) home(el, own.sheet);
	}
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
	} else if (change.kind === "add" || change.kind === "copy") {
		const from = change.kind === "copy" ? change.from : null;
		for (const el of from !== null ? items : []) {
			if (el.localName !== "config-item-map-entry" || (el.parentNode as Element | null)?.localName !== "config-item-map-named"
				|| attr(el.parentNode as Element, CONFIG, "name") !== "Tables" || !same(attr(el, CONFIG, "name") ?? "", from!)) continue;
			const own = el.cloneNode(true) as Element;
			own.setAttributeNS(CONFIG, qname(el, CONFIG, "name"), change.name);
			el.parentNode!.insertBefore(own, el.nextSibling);
		}
		for (const el of items) if (el.localName === "config-item" && attr(el, CONFIG, "name") === "ActiveTable") el.textContent = change.name;
	}
}
