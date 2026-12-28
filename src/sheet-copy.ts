// Duplicates a worksheet in an .xlsx file, as Excel's Move or Copy › Create a copy does: the copy goes right after the
// sheet, named "Budget (2)", with its own copies of what the sheet owns (drawings and charts, notes, threaded comments,
// tables, pivot tables, printer settings). Pictures and pivot caches are shared, as Excel shares them. References in
// the copy to its own sheet point to the copy, and its tables get new names, which its formulas follow. Names that
// belong to the sheet are copied for the new one, and its slicers and timelines filter the copy's tables and pivot tables.
import JSZip from "jszip";
import { SheetError, badSheetName, sheetPrefix } from "./sheets";
import { renameNames } from "./file-formula";
import { mapAttrRefs, mapRefs, mapSheetNames, mapVmlRefs, parseRefBody } from "./refs";
import { transitionally } from "./strict";
import { WORKBOOK_ORDER, insertInOrder } from "./xlsx-write";
import { newElement, relsPath, resolveTarget } from "./xlsx";

type ParseXml = (xml: string) => Document;
type SerializeXml = (doc: Document) => string;

const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const WORKSHEET_REL = `${NS_REL}/worksheet`;
const CHARTSHEET_REL = `${NS_REL}/chartsheet`;
const WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

/** Parts a copied sheet gets its own copy of, by the end of their relationship's type. The rest (pictures, pivot
 *  caches, embedded files, people) are shared with the sheet, as Excel shares them. */
const OWN = ["/drawing", "/chart", "/chartUserShapes", "/chartStyle", "/chartColorStyle", "/chartEx", "/vmlDrawing", "/comments",
	"/threadedComment", "/table", "/pivotTable", "/printerSettings", "/ctrlProp", "/customProperty", "/queryTable", "/slicer", "/timeline"];
const owned = (type: string) => OWN.some((k) => type.endsWith(k));

/** The name Excel gives a copy of `name`: "Budget (2)", or the next number free, cut to fit 31 characters. */
export function copyName(name: string, others: string[]): string {
	const base = name.replace(/ \(\d+\)$/, "");
	for (let n = 2; ; n++) {
		const end = ` (${n})`;
		const out = `${base.slice(0, 31 - end.length)}${end}`;
		if (!others.some((o) => o.toLowerCase() === out.toLowerCase())) return out;
	}
}

/** `base` with a number after it, for a table or name: "Sales3", but "Tax_3", since Excel takes no name that reads as a cell. */
const numbered = (base: string, n: number) => (parseRefBody(`${base}${n}`) ? `${base}_${n}` : `${base}${n}`);

/** A new id as Excel writes them: upper case, in braces. */
const guid = () => `{${crypto.randomUUID().toUpperCase()}}`;
/** Fresh revision ids (xr:uid, xr3:uid), so the copy's don't repeat the sheet's. */
const freshUids = (xml: string) => xml.replace(/(\bxr\d*:uid=")\{[0-9A-Fa-f-]+\}"/g, (_m, a: string) => `${a}${guid()}"`);

/** A part's path as a relationship from `from` writes it. */
function relativeTo(from: string, to: string): string {
	const a = from.split("/").slice(0, -1), b = to.split("/");
	let k = 0;
	while (k < a.length && k < b.length - 1 && a[k] === b[k]) k++;
	return [...a.slice(k).map(() => ".."), ...b.slice(k)].join("/");
}

/** Copies the worksheet `sheet` and returns the file with the copy, and the copy's name. */
export async function duplicateSheet(data: ArrayBuffer | Uint8Array, sheet: string, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; name: string }> {
	const zip = await JSZip.loadAsync(data);
	const names = new Map<string, string>();
	zip.forEach((name, entry) => entry.dir || names.set(name.replace(/\\/g, "/").replace(/^\//, "").toLowerCase(), name));
	const find = (path: string) => names.get(path.toLowerCase());
	const text = async (path: string) => {
		const n = find(path);
		return n ? (await zip.file(n)!.async("string")).replace(/^\uFEFF/, "") : null;
	};
	const docs = new Map<string, Document>();
	const load = async (path: string): Promise<Document | null> => {
		const key = path.toLowerCase();
		if (docs.has(key)) return docs.get(key)!;
		const xml = await text(path);
		if (xml === null) return null;
		const doc = parseXml(xml);
		docs.set(key, doc);
		return doc;
	};
	const put = (path: string, content: string | Uint8Array) => {
		zip.file(path, content);
		names.set(path.toLowerCase(), path);
	};
	const relsOf = async (part: string) => {
		const doc = await load(relsPath(part));
		return doc ? Array.from(doc.getElementsByTagNameNS("*", "Relationship")).map((r) => ({
			el: r,
			id: r.getAttribute("Id") ?? "",
			type: r.getAttribute("Type") ?? "",
			external: r.getAttribute("TargetMode") === "External",
			target: resolveTarget(part, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")),
		})) : [];
	};

	const wbPath = (await relsOf("")).find((r) => r.type.endsWith("/officeDocument"))?.target ?? "xl/workbook.xml";
	const wb = await load(wbPath);
	if (!wb) throw new Error("Not a valid .xlsx file: the workbook part is missing.");
	if (/purl\.oclc\.org\/ooxml/.test((await text(wbPath)) ?? "")) {
		// A Strict file is copied in the usual form, whose names for relationships the copy is written with, and kept Strict.
		let name = "";
		const bytes = await transitionally(data instanceof Uint8Array ? data : new Uint8Array(data), async (plain) => {
			const made = await duplicateSheet(plain, sheet, parseXml, serialize);
			name = made.name;
			return made.bytes;
		});
		return { bytes, name };
	}
	const protection = wb.getElementsByTagNameNS("*", "workbookProtection")[0];
	if (protection && /^(?:1|true)$/.test(protection.getAttribute("lockStructure") ?? "")) {
		throw new SheetError("The workbook's structure is protected, so its sheets can't be copied. Unprotect it in Excel first.");
	}
	const wbRels = await relsOf(wbPath);
	const sheetsEl = wb.getElementsByTagNameNS("*", "sheets")[0];
	if (!sheetsEl) throw new Error("Not a valid .xlsx file: the workbook lists no sheets.");
	const list = Array.from(sheetsEl.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === "sheet").map((el) => {
		const rid = el.getAttributeNS(NS_REL, "id") ?? el.getAttribute("r:id") ?? "";
		return { el, name: el.getAttribute("name") ?? "", rel: wbRels.find((r) => r.id === rid) };
	});
	const i = list.findIndex((s) => s.name.toLowerCase() === sheet.toLowerCase());
	if (i < 0) throw new SheetError(`No sheet named "${sheet}".`);
	const src = list[i]!;
	const isChart = !!src.rel?.type.endsWith("/chartsheet");
	if ((!isChart && !src.rel?.type.endsWith("/worksheet")) || !src.rel || !find(src.rel.target)) throw new SheetError(`${src.name} isn't a worksheet or a chart sheet. Copy it in Excel.`);
	const kind = isChart ? CHARTSHEET_REL : WORKSHEET_REL;
	const srcPath = find(src.rel.target)!;
	const name = copyName(src.name, list.map((s) => s.name));
	if (badSheetName(name, list.map((s) => s.name))) throw new SheetError(`Can't name the copy of ${src.name}.`);

	// References to the sheet itself, in the copy, are to the copy.
	const same = (s: string) => s.toLowerCase() === src.name.toLowerCase();
	const ownRefs = (f: string) => mapSheetNames(
		mapRefs(f, (t) => (t.sheet !== undefined && !t.prefix.startsWith("[") && !t.sheet.includes(":") && same(t.sheet) ? sheetPrefix(name) + t.body : t.prefix + t.body)),
		(s, n) => (same(s) ? sheetPrefix(name) + n : null),
	);

	// Content types: a copied part gets the same type as its original.
	const ct = await load("[Content_Types].xml");
	const overrides = ct ? Array.from(ct.getElementsByTagNameNS("*", "Override")) : [];
	// LibreOffice lists each list of links by name, which leaves out the copies'.
	if (ct && !Array.from(ct.getElementsByTagNameNS("*", "Default")).some((d) => d.getAttribute("Extension")?.toLowerCase() === "rels")) {
		const d = ct.createElementNS(ct.documentElement.namespaceURI ?? NS_CT, "Default");
		d.setAttribute("Extension", "rels");
		d.setAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml");
		ct.documentElement.insertBefore(d, ct.documentElement.firstChild);
	}
	const typeOf = (path: string) => overrides.find((o) => (o.getAttribute("PartName") ?? "").replace(/^\//, "").toLowerCase() === path.toLowerCase())?.getAttribute("ContentType") ?? null;
	const addType = (path: string, type: string | null) => {
		if (!ct || !type) return;
		// A file can say what a part it doesn't have is; twice over, Excel won't open it.
		for (const o of Array.from(ct.getElementsByTagNameNS("*", "Override"))) if ((o.getAttribute("PartName") ?? "").toLowerCase() === `/${path}`.toLowerCase()) o.parentNode?.removeChild(o);
		const o = ct.createElementNS(ct.documentElement.namespaceURI ?? NS_CT, "Override");
		o.setAttribute("PartName", `/${path}`);
		o.setAttribute("ContentType", type);
		ct.documentElement.appendChild(o);
	};
	/** A free name beside a part: xl/charts/chart1.xml gives xl/charts/chart2.xml, or the next number free. */
	const freeBeside = (path: string) => {
		const m = /^(.*?)(\d*)(\.[^./]*)?$/.exec(path)!;
		for (let n = 1; ; n++) if (!find(`${m[1]}${n}${m[3] ?? ""}`)) return `${m[1]}${n}${m[3] ?? ""}`;
	};

	// Every part the sheet owns, copied (in turn, what those own), with each copy's kind.
	const copies = new Map<string, { to: string; type: string }>();
	const copyPart = async (from: string, type: string): Promise<string> => {
		const key = from.toLowerCase();
		const done = copies.get(key);
		if (done) return done.to;
		const to = type === WORKSHEET_REL || type === CHARTSHEET_REL ? freeBeside(`${from.replace(/[^/]*$/, "")}sheet.xml`) : freeBeside(from);
		copies.set(key, { to, type });
		put(to, await zip.file(find(from)!)!.async("uint8array"));
		addType(to, typeOf(from) ?? (type === WORKSHEET_REL ? WORKSHEET_TYPE : null));
		const rels = await relsOf(from);
		if (rels.length) {
			const doc = parseXml((await text(relsPath(from)))!);
			for (const r of Array.from(doc.getElementsByTagNameNS("*", "Relationship"))) {
				if (r.getAttribute("TargetMode") === "External") continue;
				const target = resolveTarget(from, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
				const t = r.getAttribute("Type") ?? "";
				const child = owned(t) && find(target) ? await copyPart(target, t) : target;
				r.setAttribute("Target", relativeTo(to, child));
			}
			put(relsPath(to), serialize(doc));
		}
		return to;
	};
	const newPath = await copyPart(srcPath, kind);
	const copied = (kind: string) => [...copies.values()].filter((c) => c.type.endsWith(kind)).map((c) => c.to);
	const editXml = async (path: string, fn: (xml: string) => string) => put(path, fn((await text(path))!));
	const editDoc = async (path: string, fn: (doc: Document) => void) => {
		const doc = parseXml((await text(path))!);
		fn(doc);
		put(path, serialize(doc));
	};
	const eachFormula = (doc: Document, fn: (f: string) => string) => {
		for (const n of ["f", "formula", "formula1", "formula2", "calculatedColumnFormula", "totalsRowFormula"]) {
			for (const el of Array.from(doc.getElementsByTagNameNS("*", n))) {
				if (!el.textContent || Array.from(el.childNodes).some((c) => c.nodeType === 1)) continue;
				const out = fn(el.textContent);
				if (out !== el.textContent) el.textContent = out;
			}
		}
	};

	// Tables: new ids and names, as Excel gives them: the old name with a number after it (Table1 becomes Table13).
	const tables: { name: string; id: number }[] = [];
	for (const s of list) {
		const path = s.rel?.type.endsWith("/worksheet") ? find(s.rel.target) : undefined;
		for (const r of path ? await relsOf(path) : []) {
			if (!r.type.endsWith("/table")) continue;
			const xml = await text(r.target);
			const root = xml ? parseXml(xml).documentElement : null;
			if (root) tables.push({ name: root.getAttribute("displayName") ?? root.getAttribute("name") ?? "", id: Number(root.getAttribute("id")) || 0 });
		}
	}
	const taken = new Set([...tables.map((t) => t.name.toLowerCase()), ...Array.from(wb.getElementsByTagNameNS("*", "definedName")).map((d) => (d.getAttribute("name") ?? "").toLowerCase())]);
	let nextId = Math.max(0, ...tables.map((t) => t.id)) + 1;
	const renamed = new Map<string, string>();
	const tableIds: [string, number, string][] = [];
	const newIds = new Map<string, number>();
	for (const path of copied("/table")) {
		const root = parseXml((await text(path))!).documentElement;
		const old = root.getAttribute("displayName") ?? root.getAttribute("name") ?? "";
		const id = nextId++;
		let n = id + 1, to = numbered(old, n);
		while (taken.has(to.toLowerCase()) || to.length > 255) to = numbered(to.length > 255 ? old.slice(0, 250) : old, ++n);
		taken.add(to.toLowerCase());
		renamed.set(old.toLowerCase(), to);
		tableIds.push([path, id, to]);
		newIds.set(root.getAttribute("id") ?? "", id);
	}
	const tableNames = (f: string) => (renamed.size ? renameNames(f, (n, s) => (s === null ? renamed.get(n.toLowerCase()) ?? null : null)) : f);
	for (const [path, id, to] of tableIds) {
		await editDoc(path, (doc) => {
			const root = doc.documentElement;
			root.setAttribute("id", String(id));
			root.setAttribute("name", to);
			root.setAttribute("displayName", to);
			eachFormula(doc, (f) => tableNames(ownRefs(f)));
		});
		await editXml(path, freshUids);
	}

	// The sheet: its formulas, a fresh id, and no code name (Excel gives the copy one, with a VBA module for it).
	await editDoc(newPath, (doc) => {
		eachFormula(doc, (f) => tableNames(ownRefs(f)));
		mapAttrRefs(doc, ownRefs);
		for (const p of Array.from(doc.getElementsByTagNameNS("*", "sheetPr"))) p.removeAttribute("codeName");
	});
	await editXml(newPath, freshUids);
	for (const path of [...copied("/chart"), ...copied("/chartEx")]) await editDoc(path, (doc) => {
		eachFormula(doc, ownRefs);
		// A chart with series or categories filtered out keeps all its cells in a c15:sqref.
		for (const el of Array.from(doc.getElementsByTagNameNS("*", "sqref"))) if (el.textContent) el.textContent = ownRefs(el.textContent);
	});
	// Form controls' linked cells, and text boxes that show a cell.
	for (const path of [...copied("/drawing"), ...copied("/ctrlProp")]) await editDoc(path, (doc) => mapAttrRefs(doc, ownRefs));
	for (const path of copied("/vmlDrawing")) await editXml(path, (xml) => mapVmlRefs(xml, ownRefs));
	for (const path of copied("/pivotTable")) await editXml(path, freshUids);

	// Threaded comments get new ids; the note copies for older Excel name their thread by id ("tc={…}").
	const ids = new Map<string, string>();
	for (const path of copied("/threadedComment")) {
		const xml = (await text(path))!;
		for (const m of xml.matchAll(/<(?:\w+:)?threadedComment\b[^>]*?\bid="(\{[0-9A-Fa-f-]+\})"/g)) ids.set(m[1]!.toUpperCase(), guid());
		put(path, xml.replace(/\{[0-9A-Fa-f-]+\}/g, (id) => ids.get(id.toUpperCase()) ?? id));
	}
	if (ids.size) for (const path of copied("/comments")) await editXml(path, (xml) => xml.replace(/tc=(\{[0-9A-Fa-f-]+\})/g, (m, id: string) => (ids.has(id.toUpperCase()) ? `tc=${ids.get(id.toUpperCase())!}` : m)));

	// A VML drawing's shapes are numbered in blocks of 1024 the drawing claims (o:idmap): the copy claims a new block.
	const vmls = copied("/vmlDrawing");
	if (vmls.length) {
		let block = 0;
		for (const [key] of names) {
			if (!key.endsWith(".vml")) continue;
			for (const m of ((await text(key)) ?? "").matchAll(/<o:idmap\b[^>]*\bdata="([\d,\s]+)"/g)) for (const d of m[1]!.split(/[,\s]+/)) block = Math.max(block, Number(d) || 0);
		}
		const shapeIds = new Map<number, number>();
		for (const path of vmls) {
			const xml = (await text(path))!;
			const old = Number(/<o:idmap\b[^>]*\bdata="(\d+)/.exec(xml)?.[1] ?? 1);
			const to = ++block;
			put(path, xml.replace(/(<o:idmap\b[^>]*\bdata=")[\d,\s]+"/, `$1${to}"`).replace(/_x0000_s(\d+)/g, (_m, n: string) => {
				const id = Number(n) - old * 1024 + to * 1024;
				shapeIds.set(Number(n), id);
				return `_x0000_s${id}`;
			}));
		}
		// Form controls and embedded objects name their shape by number.
		if (shapeIds.size) await editXml(newPath, (xml) => xml.replace(/\bshapeId="(\d+)"/g, (m, n: string) => (shapeIds.has(Number(n)) ? `shapeId="${shapeIds.get(Number(n))!}"` : m)));
		// Their drawn copies in the copied drawing (a14:compatExt spid="_x0000_s1025") name the same shapes.
		if (shapeIds.size) for (const path of copied("/drawing")) await editXml(path, (xml) => xml.replace(/\bspid="_x0000_s(\d+)"/g, (m, n: string) => (shapeIds.has(Number(n)) ? `spid="_x0000_s${shapeIds.get(Number(n))!}"` : m)));
	}

	// The workbook: the sheet after the original, its relationship, and copies of the names that belong to the sheet.
	const wbRelsDoc = await load(relsPath(wbPath));
	if (!wbRelsDoc) throw new Error("Not a valid .xlsx file: the workbook's relationships are missing.");
	const used = new Set(wbRels.map((r) => r.id));
	let k = 1;
	while (used.has(`rId${k}`)) k++;
	const rel = wbRelsDoc.createElementNS(wbRelsDoc.documentElement.namespaceURI ?? NS_PKG_REL, "Relationship");
	rel.setAttribute("Id", `rId${k}`);
	rel.setAttribute("Type", src.rel.el.getAttribute("Type") ?? WORKSHEET_REL);
	rel.setAttribute("Target", relativeTo(wbPath, newPath));
	wbRelsDoc.documentElement.appendChild(rel);
	const el = newElement(wb, "sheet");
	el.setAttribute("name", name);
	el.setAttribute("sheetId", String(Math.max(0, ...list.map((s) => Number(s.el.getAttribute("sheetId")) || 0)) + 1));
	el.setAttributeNS(NS_REL, `${wb.documentElement.lookupPrefix(NS_REL) ?? "r"}:id`, `rId${k}`);
	sheetsEl.insertBefore(el, list[i + 1]?.el ?? null);
	const sheetIds = [src.el.getAttribute("sheetId") ?? "", el.getAttribute("sheetId")!] as const;
	const allNames = Array.from(wb.getElementsByTagNameNS("*", "definedName"));
	const nameOf = (d: Element) => (d.getAttribute("name") ?? "").toLowerCase();
	const kept = new Set(allNames.filter((d) => d.getAttribute("localSheetId") === String(i)).map(nameOf));
	for (const d of allNames) {
		const id = d.getAttribute("localSheetId");
		if (id === null) {
			// A name for the whole workbook that reads the sheet: the copy gets one of its own that reads the copy, as Excel
			// gives it, unless the sheet's own name of that name is copied. Excel's hidden names (_xlchart, _xlnm) aren't.
			const text = d.textContent ?? "", own = tableNames(ownRefs(text));
			if (own === text || kept.has(nameOf(d)) || nameOf(d).startsWith("_xl")) continue;
			const copy = d.cloneNode(true) as Element;
			copy.setAttribute("localSheetId", String(i + 1));
			copy.textContent = own;
			d.parentNode!.insertBefore(copy, d.nextSibling);
			continue;
		}
		const n = Number(id);
		if (n > i) d.setAttribute("localSheetId", String(n + 1));
		else if (n === i) {
			const copy = d.cloneNode(true) as Element;
			copy.setAttribute("localSheetId", String(i + 1));
			if (copy.textContent) copy.textContent = tableNames(ownRefs(copy.textContent));
			d.parentNode!.insertBefore(copy, d.nextSibling);
		}
	}
	// Slicers and timelines: names of their own, and for those that filter a table or pivot table of the sheet, a cache that filters the
	// copy's. One that filters another sheet's shares its cache, as two slicers on one column do.
	const filters = [
		{ parts: copied("/slicer"), caches: /^xl\/slicercaches\/[^/]+\.xml$/, entry: "slicerCache", frame: "slicer" },
		{ parts: copied("/timeline"), caches: /^xl\/timelinecaches\/[^/]+\.xml$/, entry: "timelineCacheRef", frame: "timeslicer" },
	].filter((k) => k.parts.length);
	if (filters.length) {
		const roots = async (folder: RegExp) => Promise.all([...names.keys()].filter((n) => folder.test(n)).map(async (n) => ({ path: n, root: parseXml((await text(n))!).documentElement })));
		const own = new Set(filters.flatMap((k) => k.parts).map((p) => p.toLowerCase()));
		const kidsOf = (e: Element) => Array.from(e.childNodes).filter((x): x is Element => x.nodeType === 1);
		const takenNames = new Set((await roots(/^xl\/(?:slicers|timelines)\/[^/]+\.xml$/)).filter((r) => !own.has(r.path)).flatMap((r) => kidsOf(r.root)).map((s) => (s.getAttribute("name") ?? "").toLowerCase()));
		const cacheParts = (await Promise.all(filters.map(async (k) => (await roots(k.caches)).map((c) => ({ ...c, entry: k.entry }))))).flat();
		const takenCaches = new Set([...allNames.map(nameOf), ...cacheParts.map((c) => (c.root.getAttribute("name") ?? "").toLowerCase())]);
		const free = (base: string, set: Set<string>, gap: string) => {
			let to = base;
			for (let n = 1; set.has(to.toLowerCase()); n++) to = gap ? `${base}${gap}${n}` : numbered(base, n);
			set.add(to.toLowerCase());
			return to;
		};
		const newNames = new Map<string, string>(), newCaches = new Map<string, string>();
		for (const path of own) await editDoc(find(path)!, (doc) => {
			for (const s of kidsOf(doc.documentElement)) {
				const was = s.getAttribute("name") ?? "", to = free(was, takenNames, " ");
				newNames.set(was, to);
				s.setAttribute("name", to);
				newCaches.set(s.getAttribute("cache") ?? "", "");
			}
		});
		for (const { path, root, entry: listed } of cacheParts) {
			const was = root.getAttribute("name") ?? "";
			if (!newCaches.has(was)) continue;
			const tables = Array.from(root.getElementsByTagNameNS("*", "tableSlicerCache")), pivots = Array.from(root.getElementsByTagNameNS("*", "pivotTable"));
			const here = pivots.filter((p) => p.getAttribute("tabId") === sheetIds[0]);
			if (!here.length && !tables.some((t) => newIds.has(t.getAttribute("tableId") ?? ""))) continue;
			const cacheRel = wbRels.find((r) => r.target.toLowerCase() === path);
			const entry = cacheRel && Array.from(wb.getElementsByTagNameNS("*", listed)).find((c) => (c.getAttributeNS(NS_REL, "id") || c.getAttribute("r:id")) === cacheRel.id);
			if (!cacheRel || !entry) continue;
			const to = free(was, takenCaches, "");
			newCaches.set(was, to);
			root.setAttribute("name", to);
			for (const t of tables) t.setAttribute("tableId", String(newIds.get(t.getAttribute("tableId") ?? "") ?? t.getAttribute("tableId")));
			for (const p of pivots) if (here.includes(p)) p.setAttribute("tabId", sheetIds[1]);
			else p.parentNode!.removeChild(p);
			const part = freeBeside(find(path)!);
			put(part, freshUids(serialize(root.ownerDocument)));
			addType(part, typeOf(path));
			const ids = new Set(Array.from(wbRelsDoc.getElementsByTagNameNS("*", "Relationship")).map((r) => r.getAttribute("Id")));
			let n = 1;
			while (ids.has(`rId${n}`)) n++;
			const r = cacheRel.el.cloneNode(true) as Element;
			r.setAttribute("Id", `rId${n}`);
			r.setAttribute("Target", relativeTo(wbPath, part));
			wbRelsDoc.documentElement.appendChild(r);
			const e = entry.cloneNode(true) as Element;
			e.setAttributeNS(NS_REL, entry.getAttributeNodeNS(NS_REL, "id")?.name ?? "r:id", `rId${n}`);
			entry.parentNode!.insertBefore(e, entry.nextSibling);
			// Excel names each one's cache in the workbook's names, so nothing else takes its name.
			const d = allNames.find((x) => x.getAttribute("name") === was && !x.hasAttribute("localSheetId"));
			if (d) {
				const copy = d.cloneNode(true) as Element;
				copy.setAttribute("name", to);
				d.parentNode!.insertBefore(copy, d.nextSibling);
			}
		}
		for (const path of own) await editDoc(find(path)!, (doc) => {
			for (const s of kidsOf(doc.documentElement)) s.setAttribute("cache", newCaches.get(s.getAttribute("cache") ?? "") || s.getAttribute("cache")!);
		});
		for (const path of own) await editXml(find(path)!, freshUids);
		for (const path of copied("/drawing")) await editDoc(path, (doc) => {
			for (const s of filters.flatMap((k) => Array.from(doc.getElementsByTagNameNS("*", k.frame)))) {
				const was = s.getAttribute("name") ?? "", to = newNames.get(was);
				if (to === undefined) continue;
				s.setAttribute("name", to);
				let frame: Element | null = s;
				while (frame && frame.localName !== "graphicFrame") frame = frame.parentNode as Element | null;
				for (const c of frame ? Array.from(frame.getElementsByTagNameNS("*", "cNvPr")) : []) if (c.getAttribute("name") === was) c.setAttribute("name", to);
			}
		});
	}
	// Newer charts (treemap, waterfall and the rest) name their cells through hidden workbook names (_xlchart.v1.0):
	// the copy's charts get names of their own, reading the copy.
	const xlNames = Array.from(wb.getElementsByTagNameNS("*", "definedName")).filter((d) => /^_xlchart\.v\d+\.\d+$/i.test(d.getAttribute("name") ?? "") && d.getAttribute("localSheetId") === null);
	let nextXl = Math.max(-1, ...xlNames.map((d) => Number(/\.(\d+)$/.exec(d.getAttribute("name")!)![1]))) + 1;
	for (const path of copied("/chartEx")) {
		await editDoc(path, (doc) => {
			const own = new Map<string, string>();
			for (const f of Array.from(doc.getElementsByTagNameNS("*", "f"))) {
				const ref = (f.textContent ?? "").trim();
				const orig = xlNames.find((d) => d.getAttribute("name")!.toLowerCase() === ref.toLowerCase());
				if (!orig) continue;
				let to = own.get(ref.toLowerCase());
				if (!to) {
					const copy = orig.cloneNode(true) as Element;
					to = orig.getAttribute("name")!.replace(/\.\d+$/, `.${nextXl++}`);
					copy.setAttribute("name", to);
					copy.textContent = tableNames(ownRefs(orig.textContent ?? ""));
					orig.parentNode!.appendChild(copy);
					own.set(ref.toLowerCase(), to);
				}
				f.textContent = to;
			}
		});
	}
	// The copy is the sheet showing, and the only one selected.
	const view = wb.getElementsByTagNameNS("*", "workbookView")[0];
	if (view) {
		view.setAttribute("activeTab", String(i + 1));
		const first = Number(view.getAttribute("firstSheet") ?? 0);
		if (first > i + 1) view.setAttribute("firstSheet", String(i + 1));
	}
	for (const s of list) {
		const path = s.rel && /\/(?:work|chart)sheet$/.test(s.rel.type) ? find(s.rel.target) : undefined;
		const doc = path ? await load(path) : null;
		for (const v of doc ? Array.from(doc.getElementsByTagNameNS("*", "sheetView")) : []) v.removeAttribute("tabSelected");
	}
	await editDoc(newPath, (d) => {
		for (const v of Array.from(d.getElementsByTagNameNS("*", "sheetView"))) v.setAttribute("tabSelected", "1");
	});
	// Formulas that read across a run of sheets (3-D references) may read the copy too.
	let calcPr = wb.getElementsByTagNameNS("*", "calcPr")[0];
	if (!calcPr) {
		calcPr = newElement(wb, "calcPr");
		insertInOrder(wb.documentElement, calcPr, WORKBOOK_ORDER);
	}
	calcPr.setAttribute("fullCalcOnLoad", "1");
	// docProps/app.xml's list of sheets no longer matches; Excel rewrites it on save.
	const app = await load("docProps/app.xml");
	for (const n of ["HeadingPairs", "TitlesOfParts"]) for (const x of app ? Array.from(app.getElementsByTagNameNS("*", n)) : []) x.parentNode?.removeChild(x);

	const made = new Set([...copies.values()].map((c) => c.to.toLowerCase()));
	for (const [key, doc] of docs) {
		const n = find(key) ?? key;
		if (zip.file(n) && !made.has(key)) zip.file(n, serialize(doc));
	}
	return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: XLSX_MIME }), name };
}
