// Adds, changes and deletes a cell's note (Excel's "New Note"). A note is stored twice: its text in the sheet's
// comments part, and the box Excel draws for it in the sheet's legacy VML drawing. Threaded comments (Excel 365) take
// new threads, replies, edits, deletes and resolving (newThread, replyToThread, changeThread). Every other part of the
// file is copied as it was.
import { escapeText, indexToCol, parseA1, relsPath, resolveTarget, unescapeText } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { insertInOrder, openPackage, save } from "./styles";
import type { Pkg } from "./styles";
import { standardVmlPrefixes } from "./xml";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
// A workbook saved as "Strict Open XML" names its parts and their relationships in these namespaces instead.
const STRICT_MAIN = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const STRICT_REL = "http://purl.oclc.org/ooxml/officeDocument/relationships";
/** Whether a relationship is of a kind ("comments", "vmlDrawing"), in either form. */
const REL_VML = `${NS_REL}/vmlDrawing`;
const relIs = (r: Element, kind: string) => [NS_REL, STRICT_REL].some((ns) => r.getAttribute("Type") === `${ns}/${kind}`);
const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
const CT_VML = "application/vnd.openxmlformats-officedocument.vmlDrawing";

/** The order of a worksheet's parts, to put <legacyDrawing> where Excel expects it. */
export const SHEET_ORDER = ["sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
	"protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
	"conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
	"colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
	"drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst"];

/** Sets a cell's note to `text`, or deletes it when `text` is null. */
export async function setComment(data: ArrayBuffer | Uint8Array, sheetName: string, ref: string, text: string | null, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	return setComments(data, sheetName, [{ ref, text }], parseXml, serialize);
}

/** A note copied: its <text>, fonts and all, and whose it is. */
export interface NoteLike { text: Element; author: string }

/** Adds, changes or (null) deletes several cells' notes at once. */
export async function setComments(data: ArrayBuffer | Uint8Array, sheetName: string, notes: { ref: string; text: string | null; like?: NoteLike }[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const changes = new Map(notes.map((n) => {
		const at = parseA1(n.ref);
		if (!at) throw new Error(`Not a cell: ${n.ref}`);
		return [n.ref.toUpperCase(), { ...n, at }] as const;
	}));
	const adds = [...changes.values()].some((n) => n.text !== null);
	const pkg = await openPackage(data, parseXml);
	const [main, relNs] = pkg.strict ? [STRICT_MAIN, STRICT_REL] : [NS_MAIN, NS_REL];
	const sheetZip = await pkg.sheetPath(sheetName);
	const sheetPart = sheetZip.replace(/\\/g, "/").replace(/^\//, "");
	const relsName = relsPath(sheetPart);
	const relsXml = await pkg.read(relsName);
	const rels = parseXml(relsXml ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
	const relList = Array.from(rels.getElementsByTagNameNS("*", "Relationship")).filter((r) => r.getAttribute("TargetMode") !== "External");
	const target = (r: Element) => resolveTarget(sheetPart, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
	let relsChanged = false;

	// A threaded comment's note is only a copy for older Excel; changing it would part it from the thread.
	for (const r of relList.filter((x) => (x.getAttribute("Type") ?? "").endsWith("/threadedComment"))) {
		const xml = await pkg.read(target(r));
		if (xml && Array.from(parseXml(xml).getElementsByTagNameNS("*", "threadedComment")).some((c) => changes.has(c.getAttribute("ref")?.toUpperCase() ?? ""))) {
			throw new Error("This cell has a threaded comment. Change it from its thread.");
		}
	}

	// The text.
	const commentsRel = relList.find((r) => relIs(r, "comments"));
	const commentsPath = commentsRel ? target(commentsRel) : freePath(pkg, "xl/comments", ".xml");
	let commentsXml = commentsRel ? await pkg.read(commentsPath) : null;
	if (!commentsXml) {
		if (!adds) return data instanceof Uint8Array ? data : new Uint8Array(data);
		commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="${main}"><authors/><commentList/></comments>`;
		if (!commentsRel) {
			addRel(rels, `${relNs}/comments`, relativeTarget(sheetPart, commentsPath));
			relsChanged = true;
		}
		await addContentType(pkg, parseXml, serialize, commentsPath, CT_COMMENTS);
	}
	const doc = parseXml(commentsXml);
	const root = doc.documentElement;
	const ns = root.namespaceURI ?? main;
	const list = child(root, "commentList") ?? root.appendChild(doc.createElementNS(ns, "commentList"));
	const there = new Map(children(list, "comment").map((c) => [c.getAttribute("ref")?.toUpperCase() ?? "", c] as const));
	for (const [ref, { text, like }] of changes) {
		const existing = there.get(ref);
		if (text === null) {
			if (existing) list.removeChild(existing);
			continue;
		}
		const comment = existing ?? list.appendChild(doc.createElementNS(ns, "comment"));
		if (!existing) {
			comment.setAttribute("ref", ref);
			comment.setAttribute("authorId", String(authorId(doc, root, like?.author)));
		}
		if (like) {
			comment.setAttribute("authorId", String(authorId(doc, root, like.author)));
			for (const c of children(comment, "text")) comment.removeChild(c);
			comment.insertBefore(doc.importNode(like.text, true), comment.firstChild);
			continue;
		}
		// What's still there of its text keeps its fonts (the author's name in bold), and the rest takes those it had there.
		const runs = children(comment, "text").flatMap((c) => children(c, "r")).map((r) => ({ props: child(r, "rPr"), text: unescapeText(lines(children(r, "t").map((t) => t.textContent ?? "").join(""))) }));
		for (const c of children(comment, "text")) comment.removeChild(c);
		const body = doc.createElementNS(ns, "text");
		const add = (to: Element, s: string) => {
			const t = doc.createElementNS(ns, "t");
			t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
			t.textContent = escapeText(s);
			to.appendChild(t);
		};
		let rest = lines(text), kept = 0;
		const run = (props: Element | undefined, s: string) => {
			const r = doc.createElementNS(ns, "r");
			if (props) r.appendChild(props.cloneNode(true));
			add(r, s);
			body.appendChild(r);
		};
		// The last run is written with what was typed after it.
		for (; kept < runs.length - 1 && rest.startsWith(runs[kept]!.text); kept++) {
			run(runs[kept]!.props, runs[kept]!.text);
			rest = rest.slice(runs[kept]!.text.length);
		}
		if (!runs.length) add(body, rest);
		else if (rest || !kept) run((kept ? runs[kept]! : runs.at(-1)!).props, rest);
		comment.insertBefore(body, comment.firstChild);
	}
	pkg.zip.file(pkg.find(commentsPath) ?? commentsPath, serialize(doc));

	// The box Excel draws, in the drawing <legacyDrawing> names (a header or footer picture has a VML drawing too).
	const sheetDoc = parseXml((await pkg.read(sheetZip))!);
	const sheetRoot = sheetDoc.documentElement;
	const legacy = child(sheetRoot, "legacyDrawing");
	const legacyId = legacy?.getAttributeNS(relNs, "id") || legacy?.getAttribute("r:id");
	const vmlRel = relList.find((r) => r.getAttribute("Id") === legacyId && relIs(r, "vmlDrawing"));
	const vmlPath = vmlRel ? target(vmlRel) : freePath(pkg, "xl/drawings/vmlDrawing", ".vml");
	let vml = standardVmlPrefixes((vmlRel ? await pkg.read(vmlPath) : null) ?? VML_EMPTY);
	// A box that's there keeps its place, size and colours.
	const boxed = new Set<string>();
	vml = vml.replace(/<v:shape\b[\s\S]*?<\/v:shape>/g, (shape) => {
		const at = noteAt(shape), change = at ? changes.get(at) : undefined;
		if (!at || !change) return shape;
		if (change.text === null || boxed.has(at)) return "";
		boxed.add(at);
		return shape;
	});
	const fresh = [...changes].filter(([ref, n]) => n.text !== null && !boxed.has(ref));
	if (fresh.length) {
		const type = /o:spt="202"/.test(vml) ? "" : VML_SHAPETYPE, first = nextShape(vml);
		const shapes = fresh.map(([, { at }], i) => noteShape(first + i, at.row - 1, at.col - 1)).join("");
		vml = vml.replace(/<\/xml>\s*$/, () => `${type}${shapes}</xml>`);
	}
	if (vmlRel || adds) pkg.zip.file(pkg.find(vmlPath) ?? vmlPath, vml);
	if (!vmlRel && adds) {
		// VML isn't part of Strict Open XML: its relationship keeps the usual name even there, as Excel writes it.
		const id = addRel(rels, REL_VML, relativeTarget(sheetPart, vmlPath));
		relsChanged = true;
		await addContentType(pkg, parseXml, serialize, vmlPath, CT_VML, "vml");
		for (const old of children(sheetRoot, "legacyDrawing")) sheetRoot.removeChild(old);
		const ld = sheetDoc.createElementNS(sheetRoot.namespaceURI ?? main, "legacyDrawing");
		ld.setAttributeNS(relNs, `${sheetRoot.lookupPrefix(relNs) ?? "r"}:id`, id);
		insertInOrder(sheetRoot, ld, SHEET_ORDER);
		pkg.zip.file(sheetZip, serialize(sheetDoc));
	}
	if (relsChanged) pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
	return save(pkg.zip);
}

/** An author's id, added if it isn't listed; without a name, the empty one Ingot's notes use (Obsidian has none to give). */
function authorId(doc: Document, root: Element, name = ""): number {
	let authors = child(root, "authors");
	if (!authors) {
		authors = doc.createElementNS(root.namespaceURI ?? NS_MAIN, "authors");
		root.insertBefore(authors, root.firstChild);
	}
	const list = children(authors, "author");
	const i = list.findIndex((a) => (a.textContent ?? "") === name);
	if (i >= 0) return i;
	authors.appendChild(doc.createElementNS(root.namespaceURI ?? NS_MAIN, "author")).textContent = name;
	return list.length;
}

/** The cell a VML shape is the note box of, if it is one. */
function noteAt(shape: string): string | null {
	const row = /<x:Row>\s*(\d+)\s*<\/x:Row>/.exec(shape), col = /<x:Column>\s*(\d+)\s*<\/x:Column>/.exec(shape);
	return row && col && /ObjectType="Note"/.test(shape) ? `${indexToCol(Number(col[1]) + 1)}${Number(row[1]) + 1}` : null;
}

/** The number for the next shape in a drawing, after its others. */
function nextShape(vml: string): number {
	let max = 1024;
	for (const m of vml.matchAll(/_x0000_s(\d+)/g)) max = Math.max(max, Number(m[1]));
	return max + 1;
}

/** The notes of a sheet by cell, as they're written: for copying them, fonts and author too. */
export async function notesOn(data: Uint8Array, sheetName: string, parseXml: ParseXml): Promise<Map<string, NoteLike>> {
	const pkg = await openPackage(data, parseXml), out = new Map<string, NoteLike>();
	const sheetPart = (await pkg.sheetPath(sheetName)).replace(/\\/g, "/").replace(/^\//, ""), rels = await pkg.read(relsPath(sheetPart));
	const rel = rels ? Array.from(parseXml(rels).getElementsByTagNameNS("*", "Relationship")).find((r) => relIs(r, "comments")) : undefined;
	const xml = rel ? await pkg.read(resolveTarget(sheetPart, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/"))) : null;
	const root = xml ? parseXml(xml).documentElement : null;
	if (!root) return out;
	const authors = children(child(root, "authors") ?? root, "author").map((a) => a.textContent ?? "");
	for (const c of children(child(root, "commentList") ?? root, "comment")) {
		const text = child(c, "text");
		if (text) out.set(c.getAttribute("ref")?.toUpperCase() ?? "", { text, author: authors[Number(c.getAttribute("authorId"))] ?? "" });
	}
	return out;
}

/** A hidden note box beside the cell, as Excel draws a new note. `id` is its number in the drawing. */
function noteShape(id: number, row: number, col: number): string {
	return `<v:shape id="_x0000_s${id}" type="#_x0000_t202" style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto">`
		+ '<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>'
		+ '<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>'
		+ `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${col + 1}, 15, ${Math.max(0, row - 1)}, 10, ${col + 3}, 15, ${row + 3}, 4</x:Anchor>`
		+ `<x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`;
}

const VML_SHAPETYPE = '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">'
	+ '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>';

const VML_EMPTY = '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">'
	+ '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout></xml>';

/** A new sheet's VML drawing with a hidden note box at each cell (1-based row and column). */
export function notesVml(cells: { row: number; col: number }[]): string {
	const vml = VML_EMPTY.replace(/<\/xml>$/, `${VML_SHAPETYPE}</xml>`);
	const shapes = cells.map((c, k) => noteShape(1025 + k, c.row - 1, c.col - 1));
	return vml.replace(/<\/xml>$/, `${shapes.join("")}</xml>`);
}

const lines = (s: string) => s.replace(/\r\n?/g, "\n");

/** "xl/comments1.xml", or the next number not taken. */
export function freePath(pkg: Pkg, stem: string, ext: string): string {
	for (let n = 1; ; n++) if (!pkg.find(`${stem}${n}${ext}`)) return `${stem}${n}${ext}`;
}

/** A target relative to the part that names it: "../comments1.xml" from "xl/worksheets/sheet1.xml". */
export function relativeTarget(from: string, to: string): string {
	const a = from.split("/").slice(0, -1), b = to.split("/");
	let i = 0;
	while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
	return [...Array<string>(a.length - i).fill(".."), ...b.slice(i)].join("/");
}

/** Adds a relationship and returns its id. */
export function addRel(rels: Document, type: string, target: string): string {
	const ids = new Set(Array.from(rels.getElementsByTagNameNS("*", "Relationship")).map((r) => r.getAttribute("Id")));
	let n = 1;
	while (ids.has(`rId${n}`)) n++;
	const rel = rels.createElementNS(NS_PKG_REL, "Relationship");
	rel.setAttribute("Id", `rId${n}`);
	rel.setAttribute("Type", type);
	rel.setAttribute("Target", target);
	rels.documentElement.appendChild(rel);
	return `rId${n}`;
}

/** Lists a new part's type in [Content_Types].xml: by its extension when given (VML), else by its name. */
export async function addContentType(pkg: Pkg, parseXml: ParseXml, serialize: SerializeXml, path: string, type: string, extension?: string): Promise<void> {
	const name = pkg.find("[Content_Types].xml");
	const xml = await pkg.read("[Content_Types].xml");
	if (!name || !xml) return;
	const doc = parseXml(xml);
	const addDefault = (ext: string, contentType: string): boolean => {
		if (Array.from(doc.getElementsByTagNameNS("*", "Default")).some((d) => d.getAttribute("Extension")?.toLowerCase() === ext)) return false;
		const d = doc.createElementNS(NS_CT, "Default");
		d.setAttribute("Extension", ext);
		d.setAttribute("ContentType", contentType);
		doc.documentElement.insertBefore(d, doc.documentElement.firstChild);
		return true;
	};
	// LibreOffice lists each list of links by name, which leaves out the one a new part brings.
	let changed = addDefault("rels", "application/vnd.openxmlformats-package.relationships+xml");
	const part = `/${path}`;
	if (extension) changed = addDefault(extension, type) || changed;
	else if (!Array.from(doc.getElementsByTagNameNS("*", "Override")).some((o) => o.getAttribute("PartName")?.toLowerCase() === part.toLowerCase())) {
		const o = doc.createElementNS(NS_CT, "Override");
		o.setAttribute("PartName", part);
		o.setAttribute("ContentType", type);
		doc.documentElement.appendChild(o);
		changed = true;
	}
	if (changed) pkg.zip.file(name, serialize(doc));
}

function children(el: Element, name: string): Element[] {
	const out: Element[] = [];
	for (let n = el.firstChild; n; n = n.nextSibling) if (n.nodeType === 1 && (n as Element).localName === name) out.push(n as Element);
	return out;
}

const child = (el: Element, name: string): Element | undefined => children(el, name)[0];

const NS_THREADED = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
const REL_PERSON = "http://schemas.microsoft.com/office/2017/10/relationships/person";
const CT_PERSON = "application/vnd.ms-excel.person+xml";
const LEGACY_INTRO = "[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\n";

/** A cell's threaded comment as it stands in the file: the part it's in, the first comment and its replies. */
interface Thread {
	pkg: Pkg;
	path: string;
	doc: Document;
	top: Element;
	entries: Element[];
	/** The sheet's note copy for older Excel, if it has one. */
	notePath: string | null;
}

async function openThread(data: ArrayBuffer | Uint8Array, sheetName: string, ref: string, parseXml: ParseXml): Promise<Thread> {
	const pkg = await openPackage(data, parseXml);
	const sheetZip = await pkg.sheetPath(sheetName);
	const sheetPart = sheetZip.replace(/\\/g, "/").replace(/^\//, "");
	const relsXml = await pkg.read(relsPath(sheetPart));
	const relList = relsXml ? Array.from(parseXml(relsXml).getElementsByTagNameNS("*", "Relationship")).filter((r) => r.getAttribute("TargetMode") !== "External") : [];
	const target = (r: Element) => resolveTarget(sheetPart, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
	const commentsRel = relList.find((r) => relIs(r, "comments"));
	// The first comment has no parent, and its replies name that comment.
	for (const r of relList.filter((x) => (x.getAttribute("Type") ?? "").endsWith("/threadedComment"))) {
		const xml = await pkg.read(target(r));
		if (!xml) continue;
		const doc = parseXml(xml);
		const all = Array.from(doc.getElementsByTagNameNS("*", "threadedComment"));
		const top = all.find((c) => !c.getAttribute("parentId") && c.getAttribute("ref")?.toUpperCase() === ref);
		if (!top) continue;
		const topId = top.getAttribute("id") ?? "";
		return { pkg, path: target(r), doc, top, entries: all.filter((c) => c === top || c.getAttribute("parentId") === topId), notePath: commentsRel ? target(commentsRel) : null };
	}
	throw new Error(`${ref} has no threaded comment.`);
}

const isDone = (top: Element) => ["1", "true"].includes(top.getAttribute("done") ?? "");

/** Rewrites the note copy older Excel shows, as Excel does: the comment and each reply under a heading. */
async function rewriteNote(t: Thread, ref: string, parseXml: ParseXml, serialize: SerializeXml): Promise<void> {
	const xml = t.notePath ? await t.pkg.read(t.notePath) : null;
	if (!t.notePath || !xml) return;
	const cdoc = parseXml(xml);
	const note = Array.from(cdoc.getElementsByTagNameNS("*", "comment")).find((c) => c.getAttribute("ref")?.toUpperCase() === ref);
	if (!note) return;
	const texts = t.entries.map((c) => children(c, "text")[0]?.textContent ?? "");
	for (const c of children(note, "text")) note.removeChild(c);
	const tb = cdoc.createElementNS(cdoc.documentElement.namespaceURI ?? NS_MAIN, "text");
	const el = cdoc.createElementNS(cdoc.documentElement.namespaceURI ?? NS_MAIN, "t");
	el.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
	el.textContent = LEGACY_INTRO + texts.map((s, i) => `${i ? "Reply:" : "Comment:"}\n    ${s}`).join("\n");
	tb.appendChild(el);
	note.insertBefore(tb, note.firstChild);
	t.pkg.zip.file(t.pkg.find(t.notePath) ?? t.notePath, serialize(cdoc));
}

/** Adds a reply by `author` to the threaded comment (Excel 365) on a cell. Excel keeps three things in step: the reply in
 *  the sheet's threaded comments, its author in the workbook's list of people (Ingot's, with no Microsoft account, are
 *  providerId "None"), and the note copy older Excel versions show, rewritten with the reply. */
export async function replyToThread(data: ArrayBuffer | Uint8Array, sheetName: string, ref: string, text: string, author: string, parseXml: ParseXml, serialize: SerializeXml, now = new Date()): Promise<Uint8Array> {
	ref = ref.toUpperCase();
	if (!text.trim()) throw new Error("A reply needs some text.");
	if (!author.trim()) throw new Error("A reply needs your name.");
	const t = await openThread(data, sheetName, ref, parseXml);
	if (isDone(t.top)) throw new Error("This thread is resolved. Reopen it to reply.");
	const ns = t.top.namespaceURI ?? NS_THREADED;
	const reply = t.doc.createElementNS(ns, "threadedComment");
	reply.setAttribute("ref", t.top.getAttribute("ref") ?? ref);
	// Excel writes the time in UTC to hundredths of a second, without a zone.
	reply.setAttribute("dT", now.toISOString().replace(/(\.\d\d)\dZ$/, "$1"));
	reply.setAttribute("personId", await person(t.pkg, parseXml, serialize, author.trim()));
	reply.setAttribute("id", guid());
	reply.setAttribute("parentId", t.top.getAttribute("id") ?? "");
	const body = t.doc.createElementNS(ns, "text");
	body.textContent = escapeText(lines(text));
	reply.appendChild(body);
	const last = t.entries[t.entries.length - 1]!;
	last.parentNode!.insertBefore(reply, last.nextSibling);
	t.entries.push(reply);
	t.pkg.zip.file(t.pkg.find(t.path) ?? t.path, serialize(t.doc));
	await rewriteNote(t, ref, parseXml, serialize);
	return save(t.pkg.zip);
}

/** A change to a cell's threaded comment: new text for one of its comments (by id), deleting one (the first deletes the
 *  whole thread, as Excel's Delete Thread does), or resolving or reopening the thread. */
export type ThreadChange = { edit: string; text: string } | { delete: string } | { resolve: boolean };

/** Changes the threaded comment on a cell, keeping the note copy for older Excel in step. */
export async function changeThread(data: ArrayBuffer | Uint8Array, sheetName: string, ref: string, change: ThreadChange, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	ref = ref.toUpperCase();
	const t = await openThread(data, sheetName, ref, parseXml);
	const byId = (id: string) => {
		const c = t.entries.find((e) => e.getAttribute("id") === id);
		if (!c) throw new Error("That comment isn't in the thread any more.");
		return c;
	};
	if ("resolve" in change) {
		if (change.resolve) t.top.setAttribute("done", "1");
		else t.top.removeAttribute("done");
		t.pkg.zip.file(t.pkg.find(t.path) ?? t.path, serialize(t.doc));
		return save(t.pkg.zip);
	}
	if ("edit" in change) {
		if (!change.text.trim()) throw new Error("A comment needs some text.");
		if (isDone(t.top)) throw new Error("This thread is resolved. Reopen it to edit it.");
		const c = byId(change.edit);
		const now = lines(change.text), was = unescapeText(children(c, "text")[0]?.textContent ?? "");
		// An @mention is a place in the text: it moves to where its name is in the new text, and goes if that's gone.
		let from = 0;
		for (const list of children(c, "mentions")) {
			const each = children(list, "mention").sort((a, b) => Number(a.getAttribute("startIndex")) - Number(b.getAttribute("startIndex")));
			for (const m of each) {
				const start = Number(m.getAttribute("startIndex")), name = was.slice(start, start + Number(m.getAttribute("length")));
				const at = name ? now.indexOf(name, from) : -1;
				if (at < 0) {
					list.removeChild(m);
					continue;
				}
				m.setAttribute("startIndex", String(at));
				from = at + name.length;
			}
			if (!children(list, "mention").length) c.removeChild(list);
		}
		for (const old of children(c, "text")) c.removeChild(old);
		const body = t.doc.createElementNS(t.top.namespaceURI ?? NS_THREADED, "text");
		body.textContent = escapeText(now);
		c.insertBefore(body, c.firstChild);
		t.pkg.zip.file(t.pkg.find(t.path) ?? t.path, serialize(t.doc));
		await rewriteNote(t, ref, parseXml, serialize);
		return save(t.pkg.zip);
	}
	const c = byId(change.delete);
	if (c !== t.top) {
		c.parentNode!.removeChild(c);
		t.entries = t.entries.filter((e) => e !== c);
		t.pkg.zip.file(t.pkg.find(t.path) ?? t.path, serialize(t.doc));
		await rewriteNote(t, ref, parseXml, serialize);
		return save(t.pkg.zip);
	}
	// The whole thread, then its note copy and the box Excel draws for it.
	for (const e of t.entries) e.parentNode!.removeChild(e);
	t.pkg.zip.file(t.pkg.find(t.path) ?? t.path, serialize(t.doc));
	return setComment(await save(t.pkg.zip), sheetName, ref, null, parseXml, serialize);
}

/** The id of the person called `name` in the workbook's list of people, added (with that list, if it's missing) when
 *  there's none without an account by that name. */
async function person(pkg: Pkg, parseXml: ParseXml, serialize: SerializeXml, name: string): Promise<string> {
	const wbRelsName = relsPath(pkg.wbPath);
	const wbRels = parseXml((await pkg.read(wbRelsName)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
	const rel = Array.from(wbRels.getElementsByTagNameNS("*", "Relationship")).find((r) => r.getAttribute("Type") === REL_PERSON);
	const path = rel ? resolveTarget(pkg.wbPath, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : "xl/persons/person.xml";
	const doc = parseXml((rel ? await pkg.read(path) : null) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="${NS_THREADED}" xmlns:x="${NS_MAIN}"/>`);
	const found = Array.from(doc.getElementsByTagNameNS("*", "person")).find((p) => p.getAttribute("displayName") === name && (p.getAttribute("providerId") ?? "None") === "None");
	if (found?.getAttribute("id")) return found.getAttribute("id")!;
	const p = doc.createElementNS(doc.documentElement.namespaceURI ?? NS_THREADED, "person");
	const id = guid();
	p.setAttribute("displayName", name);
	p.setAttribute("id", id);
	p.setAttribute("userId", name);
	p.setAttribute("providerId", "None");
	// People come before any extension list.
	const ext = child(doc.documentElement, "extLst");
	doc.documentElement.insertBefore(p, ext ?? null);
	pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	if (!rel) {
		addRel(wbRels, REL_PERSON, relativeTarget(pkg.wbPath, path));
		pkg.zip.file(pkg.find(wbRelsName) ?? wbRelsName, serialize(wbRels));
		await addContentType(pkg, parseXml, serialize, path, CT_PERSON);
	}
	return id;
}

/** A new id as Excel writes them: upper case, in braces. */
function guid(): string {
	return `{${crypto.randomUUID().toUpperCase()}}`;
}

const REL_THREADED = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const CT_THREADED = "application/vnd.ms-excel.threadedcomments+xml";

/** A sheet's threaded comments, the part for them made if it has none. The sheet has a note already, so its relationships are there. */
async function threadPart(pkg: Pkg, sheetPart: string, parseXml: ParseXml, serialize: SerializeXml): Promise<{ rels: Document; path: string; doc: Document }> {
	const relsName = relsPath(sheetPart);
	const rels = parseXml((await pkg.read(relsName))!);
	const rel = Array.from(rels.getElementsByTagNameNS("*", "Relationship")).find((r) => (r.getAttribute("Type") ?? "").endsWith("/threadedComment"));
	const path = rel ? resolveTarget(sheetPart, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : freePath(pkg, "xl/threadedComments/threadedComment", ".xml");
	const doc = parseXml((rel ? await pkg.read(path) : null) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<ThreadedComments xmlns="${NS_THREADED}" xmlns:x="${NS_MAIN}"/>`);
	if (!rel) {
		addRel(rels, REL_THREADED, relativeTarget(sheetPart, path));
		pkg.zip.file(pkg.find(relsName) ?? relsName, serialize(rels));
		await addContentType(pkg, parseXml, serialize, path, CT_THREADED);
	}
	return { rels, path, doc };
}

/** Puts a threaded comment from another sheet, with its replies, on a cell whose note is already its copy. */
export async function addThread(data: Uint8Array, sheetName: string, ref: string, thread: Element[], parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	const pkg = await openPackage(data, parseXml);
	const { path, doc } = await threadPart(pkg, (await pkg.sheetPath(sheetName)).replace(/\\/g, "/").replace(/^\//, ""), parseXml, serialize);
	const root = doc.documentElement;
	for (const c of thread) {
		const copy = doc.importNode(c, true);
		copy.setAttribute("ref", ref);
		root.insertBefore(copy, child(root, "extLst") ?? null);
	}
	pkg.zip.file(pkg.find(path) ?? path, serialize(doc));
	return save(pkg.zip);
}

/** Starts a threaded comment (Excel 365's New Comment) on a cell, by `author`. As Excel does, it goes in the sheet's
 *  threaded comments (made if the sheet has none), its author in the workbook's list of people, and a note copy for
 *  older Excel versions in the sheet's notes, with the box they draw for it. */
export async function newThread(data: ArrayBuffer | Uint8Array, sheetName: string, ref: string, text: string, author: string, parseXml: ParseXml, serialize: SerializeXml, now = new Date()): Promise<Uint8Array> {
	ref = ref.toUpperCase();
	if (!parseA1(ref)) throw new Error(`Not a cell: ${ref}`);
	if (!text.trim()) throw new Error("A comment needs some text.");
	if (!author.trim()) throw new Error("A comment needs your name.");
	let pkg = await openPackage(data, parseXml);
	const sheetPart = (await pkg.sheetPath(sheetName)).replace(/\\/g, "/").replace(/^\//, "");
	const relsName = relsPath(sheetPart);
	const relList = async () => {
		const xml = await pkg.read(relsName);
		return xml ? Array.from(parseXml(xml).getElementsByTagNameNS("*", "Relationship")).filter((r) => r.getAttribute("TargetMode") !== "External") : [];
	};
	const target = (r: Element) => resolveTarget(sheetPart, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
	const threadedFirst = (await relList()).sort((x, y) => Number(relIs(x, "comments")) - Number(relIs(y, "comments")));
	for (const r of threadedFirst) {
		const xml = relIs(r, "comments") || (r.getAttribute("Type") ?? "").endsWith("/threadedComment") ? await pkg.read(target(r)) : null;
		if (!xml) continue;
		const threaded = !relIs(r, "comments");
		if (Array.from(parseXml(xml).getElementsByTagNameNS("*", threaded ? "threadedComment" : "comment")).some((c) => c.getAttribute("ref")?.toUpperCase() === ref)) {
			throw new Error(threaded ? `${ref} already has a comment. Reply to it instead.` : `${ref} has a note. A cell can have a note or a comment, not both: delete the note first.`);
		}
	}
	// The note copy and its box first, as a note; then the thread, and the note made the thread's copy.
	pkg = await openPackage(await setComment(data, sheetName, ref, "x", parseXml, serialize), parseXml);
	const id = guid();
	const { rels, path, doc } = await threadPart(pkg, sheetPart, parseXml, serialize);
	const root = doc.documentElement;
	const c = doc.createElementNS(root.namespaceURI ?? NS_THREADED, "threadedComment");
	c.setAttribute("ref", ref);
	c.setAttribute("dT", now.toISOString().replace(/(\.\d\d)\dZ$/, "$1"));
	c.setAttribute("personId", await person(pkg, parseXml, serialize, author.trim()));
	c.setAttribute("id", id);
	const body = doc.createElementNS(root.namespaceURI ?? NS_THREADED, "text");
	body.textContent = escapeText(lines(text));
	c.appendChild(body);
	root.insertBefore(c, child(root, "extLst") ?? null);
	pkg.zip.file(pkg.find(path) ?? path, serialize(doc));

	// The note: by the thread's author "tc={id}", with Excel's text for older versions.
	const commentsRel = Array.from(rels.getElementsByTagNameNS("*", "Relationship")).find((r) => relIs(r, "comments"))!;
	const notePath = target(commentsRel);
	const cdoc = parseXml((await pkg.read(notePath))!);
	const croot = cdoc.documentElement;
	const ns = croot.namespaceURI ?? NS_MAIN;
	const note = children(child(croot, "commentList")!, "comment").find((x) => x.getAttribute("ref")?.toUpperCase() === ref)!;
	const authors = child(croot, "authors")!;
	const was = Number(note.getAttribute("authorId"));
	const a = cdoc.createElementNS(ns, "author");
	a.textContent = `tc=${id}`;
	authors.appendChild(a);
	note.setAttribute("authorId", String(children(authors, "author").length - 1));
	note.setAttribute("shapeId", "0");
	// The blank author setComment may have added, if nothing else uses it and it's last.
	const list = children(authors, "author");
	if (was === list.length - 2 && !list[was]!.textContent && !Array.from(cdoc.getElementsByTagNameNS("*", "comment")).some((x) => Number(x.getAttribute("authorId")) === was)) {
		authors.removeChild(list[was]!);
		note.setAttribute("authorId", String(was));
	}
	for (const t of children(note, "text")) note.removeChild(t);
	const tb = cdoc.createElementNS(ns, "text");
	const t = cdoc.createElementNS(ns, "t");
	t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
	t.textContent = escapeText(`${LEGACY_INTRO}Comment:\n    ${lines(text)}`);
	tb.appendChild(t);
	note.insertBefore(tb, note.firstChild);
	pkg.zip.file(pkg.find(notePath) ?? notePath, serialize(cdoc));
	return save(pkg.zip);
}
