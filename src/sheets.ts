// Adds, renames, deletes, moves, hides and unhides sheets in an .xlsx file, as Excel does. A renamed sheet's references
// follow it everywhere a formula can name it (cells, defined names, conditional formats, validations, sparklines, charts,
// hyperlinks and pivot table sources); references to a deleted sheet become #REF!, as in Excel. Sheet-scoped names keep
// their sheet when sheets move. A workbook whose structure is protected is refused, as in Excel.
import JSZip from "jszip";
import { WORKBOOK_ORDER, insertInOrder } from "./xlsx-write";
import { newElement, relsPath, resolveTarget } from "./xlsx";
import { mapRefs } from "./refs";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;

export class SheetError extends Error {}

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const WORKSHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export type SheetChange =
	| { kind: "add"; name: string; after: string }
	| { kind: "rename"; sheet: string; name: string }
	| { kind: "delete"; sheet: string }
	| { kind: "move"; sheet: string; to: number }
	| { kind: "hide"; sheet: string }
	| { kind: "unhide"; sheet: string };

/** Why Excel wouldn't take `name` as a sheet's name, or null when it would. `others` are the other sheets' names. */
export function badSheetName(name: string, others: string[]): string | null {
	if (!name.trim()) return "A sheet needs a name.";
	if (name.length > 31) return "A sheet's name can be 31 characters at most.";
	if (/[:\\/?*[\]]/.test(name)) return "A sheet's name can't have any of : \\ / ? * [ ].";
	if (name.startsWith("'") || name.endsWith("'")) return "A sheet's name can't start or end with an apostrophe.";
	if (name.toLowerCase() === "history") return "Excel keeps the name History for itself.";
	if (others.some((o) => o.toLowerCase() === name.toLowerCase())) return `There's already a sheet named "${name}".`;
	return null;
}

/** A sheet's name as a formula writes it: in quotes when it isn't a plain word. */
export function sheetPrefix(name: string): string {
	const plain = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(?:R\d*C?\d*|C\d*)$/i.test(name) && !/^(?:TRUE|FALSE)$/i.test(name);
	return `${plain ? name : `'${name.split("'").join("''")}'`}!`;
}

/** A 3-D reference's run of sheets as a formula writes it: Jan:Dec! or 'Jan 1:Dec 31'!. */
function runPrefix(a: string, b: string): string {
	return sheetPrefix(a) === `${a}!` && sheetPrefix(b) === `${b}!` ? `${a}:${b}!` : `'${`${a}:${b}`.split("'").join("''")}'!`;
}

/** A name for a new sheet that no sheet has: Sheet2, Sheet3… */
export function newSheetName(names: string[]): string {
	const taken = new Set(names.map((n) => n.toLowerCase()));
	for (let i = names.length + 1; ; i++) if (!taken.has(`sheet${i}`)) return `Sheet${i}`;
}

interface Rel { el: Element; id: string; type: string; external: boolean; target: string }

export async function changeSheets(data: ArrayBuffer | Uint8Array, change: SheetChange, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name, entry) => entry.dir || names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
	const find = (path: string) => names.get(path.toLowerCase());
	const docs = new Map<string, Document>();
	const load = async (path: string): Promise<Document | null> => {
		const key = path.toLowerCase();
		if (docs.has(key)) return docs.get(key)!;
		const name = find(path);
		if (!name) return null;
		const doc = parseXml((await zip.file(name)!.async("string")).replace(/^\uFEFF/, ""));
		docs.set(key, doc);
		return doc;
	};
	const rels = async (part: string): Promise<Rel[]> => {
		const doc = await load(relsPath(part));
		return doc ? Array.from(doc.getElementsByTagNameNS("*", "Relationship")).map((r) => ({
			el: r,
			id: r.getAttribute("Id") ?? "",
			type: r.getAttribute("Type") ?? "",
			external: r.getAttribute("TargetMode") === "External",
			target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")),
		})) : [];
	};

	const wbPath = (await rels("")).find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wb = await load(wbPath);
	if (!wb) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	const protection = wb.getElementsByTagNameNS("*", "workbookProtection")[0];
	if (protection && /^(?:1|true)$/.test(protection.getAttribute("lockStructure") ?? "")) {
		throw new SheetError("The workbook's structure is protected, so its sheets can't be added, renamed, moved, hidden or deleted. Unprotect it in Excel first.");
	}
	const wbRels = await rels(wbPath);
	const sheetsEl = wb.getElementsByTagNameNS("*", "sheets")[0];
	if (!sheetsEl) throw new Error("Not a valid .xlsx file: the workbook lists no sheets.");
	const sheetEls = Array.from(sheetsEl.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === "sheet");
	const list = sheetEls.map((el) => {
		const rid = el.getAttributeNS(NS_REL, "id") ?? el.getAttribute("r:id") ?? "";
		const rel = wbRels.find((r) => r.id === rid);
		return { el, name: el.getAttribute("name") ?? "", path: rel?.target ?? "", rel, state: el.getAttribute("state") ?? "visible" };
	});
	const indexOf = (name: string) => {
		const i = list.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
		if (i < 0) throw new SheetError(`No sheet named "${name}".`);
		return i;
	};
	const visible = (s: (typeof list)[number]) => s.state !== "hidden" && s.state !== "veryHidden";
	const bookView = wb.getElementsByTagNameNS("*", "workbookView")[0];
	const activeIndex = Math.min(Number(bookView?.getAttribute("activeTab") ?? 0) || 0, list.length - 1);

	/** Every formula in the workbook, put through `fn` (on the sheet named `own`, or "" outside sheets). */
	const eachFormula = async (fn: (formula: string, own: string) => string) => {
		const set = (el: Element, own: string) => {
			if (!el.textContent || Array.from(el.childNodes).some((n) => n.nodeType === 1)) return;
			const out = fn(el.textContent, own);
			if (out !== el.textContent) el.textContent = out;
		};
		for (const s of list) {
			const doc = s.rel?.type.endsWith("/worksheet") ? await load(s.path) : null;
			if (!doc) continue;
			for (const n of ["f", "formula", "formula1", "formula2"]) for (const el of Array.from(doc.getElementsByTagNameNS("*", n))) set(el, s.name);
			// Hyperlinks to a place in the workbook name it as a reference.
			for (const h of Array.from(doc.getElementsByTagNameNS("*", "hyperlink"))) {
				const loc = h.getAttribute("location");
				if (loc) {
					const out = fn(loc, s.name);
					if (out !== loc) h.setAttribute("location", out);
				}
			}
			for (const r of (await rels(s.path)).filter((x) => x.type.endsWith("/table"))) {
				const t = await load(r.target);
				for (const n of ["calculatedColumnFormula", "totalsRowFormula"]) for (const el of t ? Array.from(t.getElementsByTagNameNS("*", n)) : []) set(el, s.name);
			}
		}
		for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) set(el, "");
		for (const [path, name] of names) {
			if (!/^xl\/(charts\/chart(ex)?\d*|chartsheets\/[^/]*)\.xml$/.test(path)) continue;
			const doc = await load(name);
			for (const el of doc ? Array.from(doc.getElementsByTagNameNS("*", "f")) : []) set(el, "");
		}
	};
	/** Pivot caches' sources on a sheet, by name. */
	const pivotSources = async (fn: (sheet: string) => string | null) => {
		for (const [path, name] of names) {
			if (!/^xl\/pivotcache\/pivotcachedefinition[^/]*\.xml$/.test(path)) continue;
			const doc = await load(name);
			for (const src of doc ? Array.from(doc.getElementsByTagNameNS("*", "worksheetSource")) : []) {
				const sheet = src.getAttribute("sheet");
				if (sheet === null) continue;
				const to = fn(sheet);
				if (to !== null) src.setAttribute("sheet", to);
			}
		}
	};
	/** Sheet-scoped names and the workbook's view, after the sheets move: `from` gives each old index's new one, or -1. */
	const reindex = (from: (i: number) => number, active: number) => {
		for (const el of Array.from(wb.getElementsByTagNameNS("*", "definedName"))) {
			const id = el.getAttribute("localSheetId");
			if (id === null) continue;
			const to = from(Number(id));
			if (to < 0) el.parentNode?.removeChild(el);
			else el.setAttribute("localSheetId", String(to));
		}
		if (bookView) {
			bookView.setAttribute("activeTab", String(active));
			if (bookView.getAttribute("firstSheet")) bookView.setAttribute("firstSheet", "0");
		}
	};
	/** Makes the sheet at `index` (in the new order) the selected one, and no other. */
	const select = async (order: typeof list, index: number) => {
		for (const [i, s] of order.entries()) {
			const doc = s.path ? await load(s.path) : null;
			for (const v of doc ? Array.from(doc.getElementsByTagNameNS("*", "sheetView")) : []) {
				if (i === index) v.setAttribute("tabSelected", "1");
				else v.removeAttribute("tabSelected");
			}
		}
	};

	if (change.kind === "rename") {
		const i = indexOf(change.sheet);
		const old = list[i]!.name;
		const name = change.name.trim();
		if (name === old) return new Uint8Array(data);
		const bad = badSheetName(name, list.filter((_, k) => k !== i).map((s) => s.name));
		if (bad) throw new SheetError(bad);
		list[i]!.el.setAttribute("name", name);
		const same = (s: string) => s.toLowerCase() === old.toLowerCase();
		await eachFormula((f) => mapRefs(f, (t) => {
			if (t.sheet === undefined || t.prefix.startsWith("[")) return t.prefix + t.body;
			const ends = t.sheet.split(":");
			if (!ends.some(same)) return t.prefix + t.body;
			const run = ends.map((e) => (same(e) ? name : e));
			return (run.length === 2 ? runPrefix(run[0]!, run[1]!) : sheetPrefix(name)) + t.body;
		}));
		await pivotSources((s) => (same(s) ? name : null));
		for (const t of titles(await load("docProps/app.xml"))) if (t.textContent === old) t.textContent = name;
	} else if (change.kind === "add") {
		const name = change.name.trim();
		const bad = badSheetName(name, list.map((s) => s.name));
		if (bad) throw new SheetError(bad);
		const after = indexOf(change.after);
		// The new part, its relationship and its content type.
		let n = 1;
		while (find(`xl/worksheets/sheet${n}.xml`)) n++;
		const part = `xl/worksheets/sheet${n}.xml`;
		zip.file(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`);
		names.set(part, part);
		const relsDoc = await load(relsPath(wbPath));
		if (!relsDoc) throw new Error("Not a valid .xlsx file: the workbook's relationships are missing.");
		let k = 1;
		const ids = new Set(wbRels.map((r) => r.id));
		while (ids.has(`rId${k}`)) k++;
		const rel = relsDoc.createElementNS(relsDoc.documentElement.namespaceURI, "Relationship");
		rel.setAttribute("Id", `rId${k}`);
		rel.setAttribute("Type", WORKSHEET_REL);
		rel.setAttribute("Target", relativeTo(wbPath, part));
		relsDoc.documentElement.appendChild(rel);
		const ct = await load("[Content_Types].xml");
		if (ct) {
			const o = ct.createElementNS(ct.documentElement.namespaceURI, "Override");
			o.setAttribute("PartName", `/${part}`);
			o.setAttribute("ContentType", WORKSHEET_TYPE);
			ct.documentElement.appendChild(o);
		}
		const el = newElement(wb, "sheet");
		el.setAttribute("name", name);
		el.setAttribute("sheetId", String(Math.max(0, ...list.map((s) => Number(s.el.getAttribute("sheetId")) || 0)) + 1));
		el.setAttributeNS(NS_REL, `${wb.documentElement.lookupPrefix(NS_REL) ?? "r"}:id`, `rId${k}`);
		sheetsEl.insertBefore(el, list[after + 1]?.el ?? null);
		const order = [...list.slice(0, after + 1), { el, name, path: part, rel: undefined, state: "visible" }, ...list.slice(after + 1)];
		reindex((x) => (x > after ? x + 1 : x), after + 1);
		await select(order, after + 1);
		dropAppTitles(await load("docProps/app.xml"));
	} else if (change.kind === "delete") {
		const i = indexOf(change.sheet);
		const gone = list[i]!;
		if (!list.some((s, k) => k !== i && visible(s))) throw new SheetError("A workbook needs at least one visible sheet.");
		const same = (s: string) => s.toLowerCase() === gone.name.toLowerCase();
		const sourcing = new Set<string>();
		await pivotSources((s) => (same(s) && sourcing.add(s), null));
		if (sourcing.size) throw new SheetError(`A pivot table reads ${gone.name}. Change the pivot table's source in Excel before deleting the sheet.`);
		const own = gone.path ? await rels(gone.path) : [];
		if (own.some((r) => r.type.endsWith("/pivotTable"))) throw new SheetError(`${gone.name} has a pivot table. Delete it in Excel.`);
		// Excel tables on it: formulas reading them by name would need rewriting too.
		for (const r of own.filter((x) => x.type.endsWith("/table"))) {
			const t = await load(r.target);
			const tname = t?.documentElement.getAttribute("name") ?? "";
			throw new SheetError(`${gone.name} has the table ${tname}. Delete the sheet in Excel, which also rewrites what reads the table.`);
		}
		// References into it become #REF!; a 3-D run that ends on it ends on the sheet next to it, as in Excel.
		const names2 = list.map((s) => s.name.toLowerCase());
		await eachFormula((f) => mapRefs(f, (t) => {
			if (t.sheet === undefined || t.prefix.startsWith("[")) return t.prefix + t.body;
			const ends = t.sheet.split(":");
			if (ends.length === 1) return same(ends[0]!) ? "#REF!" : t.prefix + t.body;
			const [a, b] = ends.map((e) => names2.indexOf(e.toLowerCase()));
			if (a === undefined || b === undefined || a < 0 || b < 0) return t.prefix + t.body;
			let lo = Math.min(a, b), hi = Math.max(a, b);
			if (lo === i && hi === i) return "#REF!";
			if (lo === i) lo++;
			if (hi === i) hi--;
			if (lo === hi) return sheetPrefix(list[lo]!.name) + t.body;
			if (!same(ends[0]!) && !same(ends[1]!)) return t.prefix + t.body;
			return runPrefix(list[lo]!.name, list[hi]!.name) + t.body;
		}));
		// The cells that showed a result now show #REF!, until something recalculates them.
		for (const s of list) {
			if (s === gone || !s.path) continue;
			const doc = await load(s.path);
			for (const f of doc ? Array.from(doc.getElementsByTagNameNS("*", "f")) : []) {
				const c = f.parentNode as Element | null;
				if (c?.localName !== "c" || !/#REF!/.test((f.textContent ?? "").split('"').filter((_, k) => k % 2 === 0).join(""))) continue;
				c.setAttribute("t", "e");
				let v = Array.from(c.childNodes).find((x): x is Element => x.nodeType === 1 && (x as Element).localName === "v");
				if (!v) {
					v = c.ownerDocument.createElementNS(c.namespaceURI, `${c.prefix ? `${c.prefix}:` : ""}v`);
					c.appendChild(v);
				}
				v.textContent = "#REF!";
			}
		}
		gone.el.parentNode?.removeChild(gone.el);
		gone.rel?.el.parentNode?.removeChild(gone.rel.el);
		const order = list.filter((_, k) => k !== i);
		let active = activeIndex === i ? Math.min(i, order.length - 1) : activeIndex > i ? activeIndex - 1 : activeIndex;
		while (!visible(order[active]!) && active > 0) active--;
		if (!visible(order[active]!)) active = order.findIndex(visible);
		reindex((x) => (x === i ? -1 : x > i ? x - 1 : x), active);
		await select(order, active);
		dropAppTitles(await load("docProps/app.xml"));
		// Its part, and the parts only it used (drawings, comments, charts, pictures).
		if (gone.path) await removePart(gone.path, zip, names, find, load, docs);
		calcOnLoad(wb);
	} else if (change.kind === "move") {
		const i = indexOf(change.sheet);
		const to = Math.max(0, Math.min(change.to, list.length - 1));
		if (to === i) return new Uint8Array(data);
		const order = [...list];
		const [moved] = order.splice(i, 1);
		order.splice(to, 0, moved!);
		for (const s of order) sheetsEl.appendChild(s.el);
		const newIndex = (x: number) => order.indexOf(list[x]!);
		reindex(newIndex, newIndex(activeIndex));
		dropAppTitles(await load("docProps/app.xml"));
		calcOnLoad(wb);
	} else {
		const i = indexOf(change.sheet);
		const s = list[i]!;
		if (change.kind === "hide") {
			if (!visible(s)) return new Uint8Array(data);
			if (!list.some((x, k) => k !== i && visible(x))) throw new SheetError("A workbook needs at least one visible sheet.");
			s.el.setAttribute("state", "hidden");
			if (activeIndex === i) {
				const next = list.findIndex((x, k) => k > i && visible(x));
				const active = next >= 0 ? next : list.findIndex((x, k) => k !== i && visible(x));
				bookView?.setAttribute("activeTab", String(active));
				await select(list, active);
			} else {
				const doc = s.path ? await load(s.path) : null;
				for (const v of doc ? Array.from(doc.getElementsByTagNameNS("*", "sheetView")) : []) v.removeAttribute("tabSelected");
			}
		} else {
			if (visible(s)) return new Uint8Array(data);
			s.el.removeAttribute("state");
		}
	}

	for (const [key, doc] of docs) {
		const name = find(key) ?? key;
		if (zip.file(name)) zip.file(name, serialize(doc));
	}
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: XLSX_MIME });
}

/** Asks Excel to recalculate on open: formulas that read across sheets (3-D references) may read others now. */
function calcOnLoad(wb: Document): void {
	let calcPr = wb.getElementsByTagNameNS("*", "calcPr")[0];
	if (!calcPr) {
		calcPr = newElement(wb, "calcPr");
		insertInOrder(wb.documentElement, calcPr, WORKBOOK_ORDER);
	}
	calcPr.setAttribute("fullCalcOnLoad", "1");
}

/** A part's path as a relationship from `from` writes it. */
function relativeTo(from: string, to: string): string {
	const a = from.split("/").slice(0, -1), b = to.split("/");
	let k = 0;
	while (k < a.length && k < b.length - 1 && a[k] === b[k]) k++;
	return [...a.slice(k).map(() => ".."), ...b.slice(k)].join("/");
}

/**
 * Removes a part, its relationships, its content type, and the parts it alone points to, in turn. A part another part
 * still points to stays.
 */
async function removePart(part: string, zip: JSZip, names: Map<string, string>, find: (p: string) => string | undefined, load: (p: string) => Promise<Document | null>, docs: Map<string, Document>): Promise<void> {
	const all = async () => {
		const out: { from: string; to: string }[] = [];
		for (const [path] of names) {
			if (!path.endsWith(".rels")) continue;
			const owner = path.replace(/_rels\/([^/]*)\.rels$/, "$1");
			const doc = await load(path);
			for (const r of doc ? Array.from(doc.getElementsByTagNameNS("*", "Relationship")) : []) {
				if (r.getAttribute("TargetMode") === "External") continue;
				out.push({ from: owner.toLowerCase(), to: resolveTarget(owner, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase() });
			}
		}
		return out;
	};
	const queue = [part.toLowerCase()];
	const removed = new Set<string>();
	while (queue.length) {
		const p = queue.shift()!;
		if (removed.has(p) || !find(p)) continue;
		removed.add(p);
		const links = await all();
		const children = links.filter((l) => l.from === p).map((l) => l.to);
		for (const key of [p, relsPath(p).toLowerCase()]) {
			const name = find(key);
			if (name) zip.remove(name);
			names.delete(key);
			docs.delete(key);
		}
		const ct = await load("[Content_Types].xml");
		for (const o of ct ? Array.from(ct.getElementsByTagNameNS("*", "Override")) : []) {
			if ((o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === p) o.parentNode?.removeChild(o);
		}
		const left = await all();
		for (const c of children) if (!left.some((l) => l.to === c)) queue.push(c);
	}
}

// docProps/app.xml lists the sheets' names for file browsers; Excel rewrites it on save and doesn't read it.
function titles(app: Document | null): Element[] {
	const vector = app ? Array.from(app.getElementsByTagNameNS("*", "TitlesOfParts"))[0]?.getElementsByTagNameNS("*", "lpstr") : undefined;
	return vector ? Array.from(vector) : [];
}
/** Drops the sheet list from app.xml when it no longer matches, rather than keep it wrong. */
function dropAppTitles(app: Document | null): void {
	if (!app) return;
	for (const n of ["HeadingPairs", "TitlesOfParts"]) for (const el of Array.from(app.getElementsByTagNameNS("*", n))) el.parentNode?.removeChild(el);
}
