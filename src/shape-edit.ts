// Edit shape: the text, fill and outline of a text box, shape, line or arrow already on a sheet, Ingot's own or Excel's.
// Only what's changed is written, in the shape's own XML; its geometry, effects, name, alt text and formatting stay. A
// shape in mc:AlternateContent has a stand-in for an older Excel, which gets the same change.
import { DrawingError, editDrawing } from "./drawings";
import type { DrawingTarget } from "./drawings";
import { themeMap } from "./pictures";
import { plainText } from "./shape-insert";
import { shapePaint } from "./shapes";
import type { Pkg } from "./styles";
import { relsPath, resolveTarget } from "./xlsx";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** A shape as the window shows it; one in a group is one of several. */
export interface ShapeFacts {
	/** Its place among the shapes drawn there, its id and its name. */
	key: string;
	name: string;
	/** A line or arrow, with no text or fill. */
	line: boolean;
	text: string;
	/** Why its text can't be changed here. */
	textWhy?: string;
	/** Colours as "#rrggbb"; null for none. */
	fill: string | null;
	outline: string | null;
}

/** What to change; what isn't in it stays as it is. Colours are "#rrggbb", or null for none. */
export interface ShapeChange { text?: string; fill?: string | null; outline?: string | null }

const elements = (el: Element | null | undefined): Element[] => (el ? Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1) : []);
const kids = (el: Element | null | undefined, name: string): Element[] => elements(el).filter((e) => e.localName === name);
const kid = (el: Element | null | undefined, name: string): Element | null => kids(el, name)[0] ?? null;
const all = (el: Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));
const isShape = (el: Element) => el.localName === "sp" || el.localName === "cxnSp";
const labelOf = (sp: Element) => all(sp, "cNvPr")[0];
const keyOf = (sp: Element, i: number) => `${i}:${labelOf(sp)?.getAttribute("id") ?? ""}:${labelOf(sp)?.getAttribute("name") ?? ""}`;

/** The shapes an anchor draws, those in its groups too: the first choice of an mc:AlternateContent, and none that's hidden. */
function shapesIn(el: Element): Element[] {
	return elements(el).flatMap((e) => {
		if (e.localName === "AlternateContent") return shapesIn(e);
		if (e.localName === "Choice") return kids(el, "Choice")[0] === e ? shapesIn(e) : [];
		if (/Anchor$/.test(e.localName)) return shapesIn(e);
		if (!isShape(e) && e.localName !== "grpSp") return [];
		if (["1", "true"].includes(labelOf(e)?.getAttribute("hidden") ?? "")) return [];
		return isShape(e) ? [e] : shapesIn(e);
	});
}

/** The same shape in the other branches of the mc:AlternateContent round it, or null when one draws it another way. */
function standIns(sp: Element): Element[] | null {
	const out: Element[] = [];
	for (let branch = sp, p = sp.parentNode as Element | null; p && p.nodeType === 1; branch = p, p = p.parentNode as Element | null) {
		if (p.localName !== "AlternateContent") continue;
		const shapes = (el: Element) => all(el, "*").filter(isShape);
		const own = shapes(branch), id = labelOf(sp)?.getAttribute("id") ?? "0";
		for (const other of elements(p).filter((e) => e !== branch && elements(e).length)) {
			const there = shapes(other);
			const twin = (id !== "0" ? there.find((e) => labelOf(e)?.getAttribute("id") === id) : undefined) ?? (there.length === own.length ? there[own.indexOf(sp)] : undefined);
			// An equation's is a picture of it.
			if (!twin || (kid(kid(twin, "spPr"), "blipFill") && !kid(kid(sp, "spPr"), "blipFill"))) return null;
			out.push(twin);
		}
	}
	return out;
}

/** Why a shape can't be changed here at all, or null. */
function whyNot(sp: Element): string | null {
	const label = labelOf(sp);
	if (label && all(label, "compatExt").length) return "This is a form control. Change it in Excel.";
	return standIns(sp) ? null : "This shape has a picture of itself for older versions of Excel, which would no longer match. Change it in Excel.";
}

/** A line of a shape's text: a paragraph, or a part of one between line breaks (`br`, the one before it). */
interface Line { p: Element | null; br: Element | null; runs: Element[]; text: string }

function linesOf(body: Element | null): Line[] {
	const out: Line[] = [];
	for (const p of kids(body, "p")) {
		let line: Line = { p, br: null, runs: [], text: "" };
		for (const el of elements(p)) {
			if (el.localName === "br") {
				out.push(line);
				line = { p, br: el, runs: [], text: "" };
			} else if (el.localName === "r" || el.localName === "fld") {
				line.runs.push(el);
				line.text += (kid(el, "t")?.textContent ?? "").replace(/[\r\n]+/g, " ");
			}
		}
		out.push(line);
	}
	return out;
}

/** Why a shape's text can't be changed here, or null. */
function textWhy(sp: Element): string | null {
	const link = sp.getAttribute("textlink");
	if (link) return `Its text comes from ${link.replace(/^=/, "").replace(/\$/g, "")}, so change it there.`;
	if (kids(kid(sp, "txBody"), "p").some((p) => elements(p).some((e) => !["pPr", "r", "br", "fld", "endParaRPr"].includes(e.localName)))) return "Its text has an equation, which is changed in Excel.";
	return null;
}

/** A colour as CSS, for a colour picker, which has no transparency. */
const hexOf = (css: string | null): string | null => {
	const m = css ? /^rgba\((\d+),(\d+),(\d+)/.exec(css) : null;
	return m ? `#${m.slice(1).map((n) => Number(n).toString(16).padStart(2, "0")).join("")}` : css;
};

function factsOf(sp: Element, i: number, theme: Record<string, string>): ShapeFacts {
	const { line, fill, stroke } = shapePaint(sp, theme), why = textWhy(sp);
	return { key: keyOf(sp, i), name: labelOf(sp)?.getAttribute("name") || "Shape", line, text: line ? "" : linesOf(kid(sp, "txBody")).map((l) => l.text).join("\n"), ...(why ? { textWhy: why } : {}), fill: hexOf(fill), outline: hexOf(stroke) };
}

async function themeOf(pkg: Pkg, parseXml: ParseXml): Promise<Record<string, string>> {
	const rels = await pkg.read(relsPath(pkg.wbPath));
	const rel = rels ? all(parseXml(rels).documentElement, "Relationship").find((r) => (r.getAttribute("Type") ?? "").endsWith("/theme")) : undefined;
	const xml = rel ? await pkg.read(resolveTarget(pkg.wbPath, (rel.getAttribute("Target") ?? "").replace(/\\/g, "/"))) : null;
	return themeMap(xml ? parseXml(xml) : null);
}

/** The shapes a drawing holds that can be changed: one, or a group's; refused with why when there's none. */
export async function shapeFacts(data: Uint8Array, target: DrawingTarget, parseXml: ParseXml, serialize: SerializeXml): Promise<ShapeFacts[]> {
	let out: ShapeFacts[] = [];
	await editDrawing(data, target, async (top, pkg) => {
		const theme = await themeOf(pkg, parseXml), shapes = shapesIn(top);
		out = shapes.flatMap((sp, i) => (whyNot(sp) ? [] : [factsOf(sp, i, theme)]));
		if (!out.length) throw new DrawingError((shapes[0] && whyNot(shapes[0])) ?? "There's no shape here that Ingot can change.");
		return false;
	}, parseXml, serialize);
	return out;
}

/** An element of DrawingML's own, named with the prefix the shape uses. */
function make(near: Element, name: string, attrs: Record<string, string> = {}): Element {
	const prefix = all(near, "*").find((e) => e.namespaceURI === NS_A)?.prefix ?? near.ownerDocument.documentElement.lookupPrefix?.(NS_A) ?? "a";
	const el = near.ownerDocument.createElementNS(NS_A, `${prefix}:${name}`);
	for (const [k, v] of Object.entries(attrs)) el.setAttribute(k, v);
	return el;
}

const FILLS = ["noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"];

/** Puts a fill in a shape's or line's properties, in place of the one there, or before what the file format has after it. */
function setFill(parent: Element, color: string | null, before: string[], hidden: string): void {
	const old = elements(parent).find((e) => FILLS.includes(e.localName));
	const fill = make(parent, color ? "solidFill" : "noFill");
	if (color) {
		const c = make(parent, "srgbClr", { val: color.slice(1).toUpperCase() });
		fill.appendChild(c);
		// As see-through as it was.
		const alpha = old?.localName === "solidFill" ? all(old, "alpha")[0] : undefined;
		if (alpha) c.appendChild(alpha.cloneNode(true));
	}
	if (old) parent.replaceChild(fill, old);
	else parent.insertBefore(fill, elements(parent).find((e) => before.includes(e.localName)) ?? null);
	// Excel keeps what a shape with none would have had; it has one now.
	const spPr = parent.localName === "ln" ? parent.parentNode as Element : parent, exts = kid(spPr, "extLst");
	if (!color || !exts) return;
	for (const ext of kids(exts, "ext")) if (kid(ext, hidden)) exts.removeChild(ext);
	if (!elements(exts).length) spPr.removeChild(exts);
}

const AFTER_LINE = ["effectLst", "effectDag", "scene3d", "sp3d", "extLst"];

function setOutline(sp: Element, spPr: Element, color: string | null): void {
	let ln = kid(spPr, "ln");
	if (!ln) spPr.insertBefore(ln = make(sp, "ln"), elements(spPr).find((e) => AFTER_LINE.includes(e.localName)) ?? null);
	setFill(ln, color, ["prstDash", "custDash", "round", "bevel", "miter", "headEnd", "tailEnd", "extLst"], "hiddenLine");
}

/** Writes a shape's text: the lines that are as they were keep their runs, and a new or changed one takes the formatting
 *  of the first run of the line it's in place of (or after), and that line's paragraph. */
function setText(sp: Element, text: string): void {
	let body = kid(sp, "txBody");
	if (!body) {
		const box = all(sp, "cNvSpPr")[0]?.getAttribute("txBox") === "1";
		body = sp.ownerDocument.createElementNS(sp.namespaceURI, sp.prefix ? `${sp.prefix}:txBody` : "txBody");
		body.appendChild(make(sp, "bodyPr", { vertOverflow: "clip", horzOverflow: "clip", rtlCol: "0", anchor: box ? "t" : "ctr" }));
		body.appendChild(make(sp, "lstStyle"));
		const p = make(sp, "p");
		if (!box) p.appendChild(make(sp, "pPr", { algn: "ctr" }));
		p.appendChild(make(sp, "endParaRPr", { lang: "en-US", sz: "1100" }));
		body.appendChild(p);
		sp.insertBefore(body, kid(sp, "extLst"));
	}
	const old = linesOf(body), want = text.split("\n");
	if (!old.length) old.push({ p: null, br: null, runs: [], text: "" });
	const most = Math.min(old.length, want.length);
	let first = 0, last = 0;
	while (first < most && old[first]!.text === want[first]) first++;
	while (last < most - first && old[old.length - 1 - last]!.text === want[want.length - 1 - last]) last++;
	const changed = old.slice(first, old.length - last);
	// Each line now: the old one it is or follows, whether it's in that one's own place, and its runs.
	const props = (l: Line) => kid(l.runs[0], "rPr") ?? kid(l.br, "rPr") ?? kid(l.p, "endParaRPr") ?? (l.p ? all(l.p, "rPr")[0] : undefined);
	const as = (name: string, from: Element) => {
		const el = make(sp, name);
		for (const a of Array.from(from.attributes)) if (a.name !== "err") el.setAttribute(a.name, a.value);
		for (const n of elements(from)) el.appendChild(n.cloneNode(true));
		return el;
	};
	const lines = [
		...old.slice(0, first).map((from) => ({ from, own: true, runs: from.runs })),
		...want.slice(first, want.length - last).map((t, k) => {
			const from = changed[Math.min(k, changed.length - 1)] ?? old[first - 1] ?? old[first]!, rPr = props(from);
			if (!t) return { from, own: k < changed.length, runs: [] };
			const r = make(sp, "r");
			if (rPr) r.appendChild(as("rPr", rPr));
			r.appendChild(make(sp, "t")).textContent = t;
			return { from, own: k < changed.length, runs: [r] };
		}),
		...old.slice(old.length - last).map((from) => ({ from, own: true, runs: from.runs })),
	];
	const out: Element[] = [];
	let p: Element | null = null, of: Element | null = null;
	const end = () => {
		if (!p) return;
		const was = kid(of, "endParaRPr"), first = of ? all(of, "rPr")[0] : undefined;
		if (was) p.appendChild(was.cloneNode(true));
		// An empty line is as tall as its text was.
		else if (first && !kids(p, "r").length && !kids(p, "fld").length) p.appendChild(as("endParaRPr", first));
	};
	for (const l of lines) {
		const src = l.from.p, br = l.own ? l.from.br : kid(src, "br");
		if (!p || src !== of || !br) {
			end();
			of = src;
			p = src ? src.cloneNode(false) as Element : make(sp, "p");
			const pPr = kid(src, "pPr");
			if (pPr) p.appendChild(pPr.cloneNode(true));
			out.push(p);
		} else p.appendChild(br.cloneNode(true));
		for (const r of l.runs) p.appendChild(r.cloneNode(true));
	}
	end();
	for (const was of kids(body, "p")) body.removeChild(was);
	for (const now of out) body.appendChild(now);
}

/** Changes the shape `key` of a drawing (one of `shapeFacts`), as Excel's Shape Fill, Shape Outline and typing in it do. */
export function editShape(data: Uint8Array, target: DrawingTarget, key: string, change: ShapeChange, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	for (const c of [change.fill, change.outline]) if (c && !/^#[0-9a-f]{6}$/i.test(c)) return Promise.reject(new DrawingError("Pick a colour like #1f77b4."));
	return editDrawing(data, target, async (top, pkg) => {
		const sp = shapesIn(top).find((s, i) => keyOf(s, i) === key);
		if (!sp) throw new DrawingError("The shape changed since it was shown. Try again.");
		const why = whyNot(sp);
		if (why) throw new DrawingError(why);
		const theme = await themeOf(pkg, parseXml), was = factsOf(sp, 0, theme);
		const text = change.text === undefined || was.line ? undefined : plainText(change.text.replace(/\r\n?/g, "\n"));
		if (text !== undefined && text !== was.text && was.textWhy) throw new DrawingError(was.textWhy);
		for (const el of [sp, ...standIns(sp)!]) {
			const spPr = kid(el, "spPr");
			if (!spPr) throw new DrawingError("This shape can't be changed in Ingot. Change it in Excel.");
			if (change.fill !== undefined && !was.line) setFill(spPr, change.fill, ["ln", ...AFTER_LINE], "hiddenFill");
			if (change.outline !== undefined) setOutline(el, spPr, change.outline);
			if (text !== undefined && text !== was.text) setText(el, text);
		}
		const now = factsOf(sp, 0, theme);
		if (!now.outline && (now.line || (!now.fill && !now.text.trim()))) throw new DrawingError(now.line ? "Give it a colour, or there's nothing to see." : "Give it text, a fill or an outline, or there's nothing to see.");
		return true;
	}, parseXml, serialize);
}
