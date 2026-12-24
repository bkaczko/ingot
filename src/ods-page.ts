// What an OpenDocument sheet (.ods) says of its page and view, as the worksheet XML of its .xlsx copy: paper, margins,
// scale, headers and footers, print ranges, repeated rows and columns, page breaks, hidden gridlines and headings, zoom;
// and text formatted part by part. All of it is only read: saving an .ods (ods-write.ts) compares none of it, so what the
// file has stays as it is.
import { OFFICE_FONTS, argb, attr, children, count, escText } from "./ods";
import { odsRange } from "./ods-filter";
import { paperSize } from "./print-page";
import { indexToCol } from "./xlsx";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";

/** A font, as far as a cell, a part of its text or a header sets one. */
export interface Font {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	/** "FFRRGGBB". */
	color?: string;
	/** Points. */
	size?: number;
	font?: string;
	vert?: "superscript" | "subscript";
}

/** Puts what a style's text properties say into `look`. */
export function readFont(p: Element, look: Font, fontFaces: ReadonlyMap<string, string>): void {
	const w = attr(p, FO, "font-weight");
	if (w) look.bold = w === "bold" || Number(w) >= 600;
	const st = attr(p, FO, "font-style");
	if (st) look.italic = st === "italic" || st === "oblique";
	const u = attr(p, STYLE, "text-underline-style");
	if (u) look.underline = u !== "none";
	const s = attr(p, STYLE, "text-line-through-style");
	if (s) look.strike = s !== "none";
	const c = argb(attr(p, FO, "color"));
	if (c) look.color = c;
	const size = /^([\d.]+)pt$/.exec(attr(p, FO, "font-size") ?? "");
	if (size) look.size = Number(size[1]);
	const face = attr(p, STYLE, "font-name");
	const family = (face && fontFaces.get(face)) ?? face ?? attr(p, FO, "font-family")?.replace(/^['"]|['"]$/g, "");
	if (family) look.font = OFFICE_FONTS[family] ?? family;
}

/** Part of a text, and what it changes of the font around it. */
export interface TextRun { text: string; font: Font }

/** What a sheet's page and view say, as parts of its worksheet. */
export interface OdsPage {
	/** The sheet view's attributes. */
	view: string;
	/** Fits to pages rather than printing at a scale. */
	fit: boolean;
	/** From <printOptions> to <colBreaks>. */
	print: string;
	/** What prints, and what repeats on every page, as Excel's own names for them. */
	names: { name: string; formula: string }[];
}

/** A length in inches, or undefined for none (or a percentage). */
function inches(length: string | null): number | undefined {
	const m = /^([\d.]+)(cm|mm|in|pt|pc|px)$/.exec(length?.trim() ?? "");
	const n = m ? Number(m[1]) / { cm: 2.54, mm: 25.4, in: 1, pt: 72, pc: 6, px: 96 }[m[2] as "cm"] : NaN;
	return n >= 0 && n < 200 ? n : undefined;
}

const kid = (el: Element | undefined, local: string) => (el ? children(el).find((c) => c.localName === local) : undefined);
const shown = (el: Element | undefined): el is Element => !!el && attr(el, STYLE, "display") !== "false";
/** An attribute LibreOffice wrote in a namespace of its own before OpenDocument had it. */
const either = (el: Element, local: string) => Array.from(el.attributes).find((a) => a.localName === local || a.name.endsWith(`:${local}`))?.value ?? null;

/** Excel's own number for the paper, whichever way up; undefined for a size it has none for. */
function paperNumber(width: number, height: number): number | undefined {
	const [w, h] = [Math.min(width, height), Math.max(width, height)];
	for (let n = 1; n <= 70; n++) {
		const [pw, ph] = paperSize(n, false);
		if (Math.abs(pw - w) < 0.04 && Math.abs(ph - h) < 0.04) return n;
	}
	return undefined;
}

/** The most page breaks Excel keeps on a sheet each way. */
const MOST_BREAKS = 1026;
const breaksXml = (tag: string, at: Set<number>, max: number, last: number) => {
	const ids = [...at].filter((n) => n > 0 && n < last).sort((a, b) => a - b).slice(0, MOST_BREAKS);
	return ids.length ? `<${tag} count="${ids.length}" manualBreakCount="${ids.length}">${ids.map((id) => `<brk id="${id}" max="${max}" man="1"/>`).join("")}</${tag}>` : "";
};

/** Reads the pages of a file's sheets, and the parts of its cells' texts. */
export class OdsPages {
	/** Styles by family and name: the content's own, then the file's; the other way round for headers, which are kept with the file's. */
	private readonly styles: Map<string, Element>[];
	private readonly masters = new Map<string, Element>();
	private readonly layouts = new Map<string, Element>();

	constructor(doc: Document, stylesDoc: Document | null, private readonly fontFaces: ReadonlyMap<string, string>, private readonly settings: Document | null) {
		const docs = stylesDoc ? [doc, stylesDoc] : [doc];
		this.styles = docs.map((d) => {
			const own = new Map<string, Element>();
			for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "style"))) own.set(`${attr(el, STYLE, "family")}|${attr(el, STYLE, "name")}`, el);
			for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "master-page"))) this.masters.set(attr(el, STYLE, "name") ?? "", el);
			for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "page-layout"))) this.layouts.set(attr(el, STYLE, "name") ?? "", el);
			return own;
		});
	}

	/** A style and those it's based on, the furthest first. */
	private chain(family: string, name: string | null, fromFile = false): Element[] {
		const out: Element[] = [], maps = fromFile ? [...this.styles].reverse() : this.styles;
		for (let n = name; n && out.length < 10;) {
			const key = `${family}|${n}`, el = maps.find((m) => m.has(key))?.get(key);
			if (!el) break;
			out.unshift(el);
			n = attr(el, STYLE, "parent-style-name");
		}
		return out;
	}

	/** The parts of a cell's (or a header's) paragraphs, with fields as `field` gives them. */
	private runs(holder: Element, fromFile: boolean, field?: (el: Element) => string | null): TextRun[] {
		const out: TextRun[] = [];
		const add = (text: string, font: Font) => {
			const last = out[out.length - 1];
			if (!text) return;
			if (last && JSON.stringify(last.font) === JSON.stringify(font)) last.text += text;
			else out.push({ text, font });
		};
		const walk = (el: Element, around: Font) => {
			let font = around;
			if (el.namespaceURI === TEXT && (el.localName === "span" || (fromFile && el.localName === "p"))) {
				font = { ...around };
				for (const s of this.chain(el.localName === "p" ? "paragraph" : "text", attr(el, TEXT, "style-name"), fromFile)) {
					const p = kid(s, "text-properties");
					if (!p) continue;
					readFont(p, font, this.fontFaces);
					if (attr(p, STYLE, "use-window-font-color") === "true") font.color = "";
					const place = /^\s*(super|sub|-?[\d.]+)/.exec(attr(p, STYLE, "text-position") ?? "")?.[1];
					if (place) font.vert = place === "super" || Number(place) > 0 ? "superscript" : place === "sub" || Number(place) < 0 ? "subscript" : undefined;
				}
			}
			for (const n of Array.from(el.childNodes)) {
				if (n.nodeType === 3) add(n.nodeValue ?? "", font);
				if (n.nodeType !== 1) continue;
				const e = n as Element, own = field?.(e) ?? null;
				if (own !== null) add(own, font);
				else if (e.namespaceURI === TEXT && e.localName === "s") add(" ".repeat(Math.min(1000, Number(attr(e, TEXT, "c") ?? "1") || 1)), font);
				else if (e.namespaceURI === TEXT && e.localName === "tab") add("\t", font);
				else if (e.namespaceURI === TEXT && e.localName === "line-break") add("\n", font);
				else if (e.namespaceURI !== OFFICE || e.localName !== "annotation") walk(e, font);
			}
		};
		children(holder).filter((p) => p.namespaceURI === TEXT && (p.localName === "p" || p.localName === "h")).forEach((p, i) => {
			if (i) add("\n", out[out.length - 1]?.font ?? {});
			walk(p, {});
		});
		return out;
	}

	/** A cell's text part by part, when some of it has a font of its own. */
	rich(cell: Element, value: string | undefined): TextRun[] | undefined {
		if (!value || !cell.getElementsByTagNameNS(TEXT, "span").length) return undefined;
		const runs = this.runs(cell, false);
		if (!runs.some((r) => Object.keys(r.font).length)) return undefined;
		// Only when they spell out the cell's value, however its characters are escaped.
		return runs.map((r) => escText(r.text)).join("") === escText(value) ? runs : undefined;
	}

	/** One header or footer in Excel's codes. */
	private codes(el: Element | undefined): string {
		if (!shown(el)) return "";
		const regions = (["left", "center", "right"] as const).map((k) => [k === "left" ? "&L" : k === "center" ? "&C" : "&R", kid(el, `region-${k}`)] as const).filter(([, r]) => r);
		// Without regions, it's all in the middle, as LibreOffice puts it.
		const parts = (regions.length ? regions : [["&C", el]] as const).map(([at, r]) => [at, this.runs(r!, true, (e) => {
			if (e.namespaceURI !== TEXT) return null;
			switch (e.localName) {
				case "page-number": {
					const by = Math.trunc(Number(attr(e, TEXT, "page-adjust") ?? 0)) || 0;
					return `\ue000P${by ? (by > 0 ? "+" : "") + by : ""}`;
				}
				case "page-count": return "\ue000N";
				case "date": return "\ue000D";
				case "time": return "\ue000T";
				case "sheet-name": return "\ue000A";
				// The title of the document isn't one of Excel's codes: the file's name stands for it.
				case "title": case "file-name": return "\ue000F";
				default: return null;
			}
		})] as const).filter(([, runs]) => runs.length);
		// A page number is kept apart from digits after it ("+1"), which would be read as more of its code.
		const text = (s: string) => s.replace(/&/g, "&&").replace(/\ue000P(?:(?=[+-]\d)|[+-]\d+(?=\d))/g, (m) => `${m}&B&B`).replace(/\ue000/g, "&");
		const write = (styled: boolean) => parts.map(([at, runs]) => {
			let was: Font = {};
			return at + runs.map((r) => {
				let codes = "";
				if (styled) {
					const now = r.font, face = (f: Font) => `&"${(f.font ?? "-").replace(/[",]/g, "")},${f.bold ? (f.italic ? "Bold Italic" : "Bold") : f.italic ? "Italic" : "Regular"}"`;
					if (now.color !== was.color) codes += `&K${now.color?.slice(2) || "000000"}`;
					for (const [k, code] of [["underline", "&U"], ["strike", "&S"], ["superscript", "&X"], ["subscript", "&Y"]] as const) {
						const on = (f: Font) => (k === "underline" || k === "strike" ? !!f[k] : f.vert === k);
						if (on(now) !== on(was)) codes += code;
					}
					const size = now.size !== was.size ? `&${Math.round(now.size ?? 10)}` : "";
					// The font comes last: digits in the text after a size would be read as more of it.
					if (size || face(now) !== face(was)) codes += size + face(now);
					was = now;
				}
				return codes + text(r.text);
			}).join("");
		}).join("");
		// Excel takes 255 characters: a longer one goes without its fonts, and one still too long is left out.
		return [write(true), write(false)].find((s) => s.length <= 255) ?? "";
	}

	private headerFooter(master: Element): string {
		const [header, footer] = [kid(master, "header"), kid(master, "footer")];
		const out: string[] = [], put = (tag: string, el: Element | undefined) => {
			const codes = this.codes(el);
			if (codes) out.push(`<${tag}>${escText(codes)}</${tag}>`);
		};
		put("oddHeader", header);
		put("oddFooter", footer);
		let attrs = "";
		for (const [suffix, kind, flag] of [["left", "even", "differentOddEven"], ["first", "first", "differentFirst"]] as const) {
			const own = [kid(master, `header-${suffix}`), kid(master, `footer-${suffix}`)];
			// One that isn't shown is the same as on the other pages.
			const differs = (shown(header) && shown(own[0])) || (shown(footer) && shown(own[1]));
			if (!differs) continue;
			attrs += ` ${flag}="1"`;
			put(`${kind}Header`, shown(header) && shown(own[0]) ? own[0] : header);
			put(`${kind}Footer`, shown(footer) && shown(own[1]) ? own[1] : footer);
		}
		return out.length ? `<headerFooter${attrs}>${out.join("")}</headerFooter>` : "";
	}

	/** The page style's settings: what goes in <printOptions>, <pageMargins>, <pageSetup> and <headerFooter>. */
	private setup(table: Element): { fit: boolean; print: string } {
		const styles = this.chain("table", attr(table, TABLE, "style-name")).map((s) => attr(s, STYLE, "master-page-name")).filter((n) => n);
		const master = this.masters.get(styles[styles.length - 1] ?? "Default");
		const layout = master && this.layouts.get(attr(master, STYLE, "page-layout-name") ?? ""), p = kid(layout, "page-layout-properties");
		if (!master || !p) return { fit: false, print: "" };
		const tokens = new Set((attr(p, STYLE, "print") ?? "").split(/\s+/)), middle = attr(p, STYLE, "table-centering") ?? "";
		const options = (/^(?:horizontal|both)$/.test(middle) ? ' horizontalCentered="1"' : "") + (/^(?:vertical|both)$/.test(middle) ? ' verticalCentered="1"' : "")
			+ (tokens.has("headers") ? ' headings="1"' : "") + (tokens.has("grid") ? ' gridLines="1"' : "");

		// LibreOffice leaves out margins that are its usual 2 cm. A header is inside them there, and between them and the cells.
		const margin = (side: string) => inches(attr(p, FO, `margin-${side}`)) ?? inches(attr(p, FO, "margin")) ?? 2 / 2.54;
		const tall = (part: "header" | "footer") => {
			const own = kid(kid(layout, `${part}-style`), "header-footer-properties");
			return own && shown(kid(master, part)) ? inches(attr(own, SVG, "height")) ?? inches(attr(own, FO, "min-height")) ?? 0 : 0;
		};
		const top = margin("top"), bottom = margin("bottom");
		const margins = { left: margin("left"), right: margin("right"), top: top + tall("header"), bottom: bottom + tall("footer"), header: top, footer: bottom };

		const w = inches(attr(p, FO, "page-width")), h = inches(attr(p, FO, "page-height"));
		const paper = w && h ? paperNumber(w, h) : undefined;
		const orientation = w && h && w !== h ? (w > h ? "landscape" : "portrait") : /^(?:landscape|portrait)$/.exec(attr(p, STYLE, "print-orientation") ?? "")?.[0];
		const whole = (v: string | null, most: number) => (v && /^\d+$/.test(v) ? Math.min(Number(v), most) : 0);
		const wide = whole(either(p, "scale-to-X"), 32767), high = whole(either(p, "scale-to-Y"), 32767), pages = whole(attr(p, STYLE, "scale-to-pages"), 32767);
		// Fit to a number of pages in all: Excel has only so many wide and tall.
		const fit = wide || high ? [wide, high] : pages ? [1, pages] : null;
		const scale = Math.round(Number(/^([\d.]+)%$/.exec(attr(p, STYLE, "scale-to") ?? "")?.[1] ?? 100));
		const first = whole(attr(p, STYLE, "first-page-number"), 32767);
		const setup = (paper ? ` paperSize="${paper}"` : "")
			+ (!fit && scale !== 100 && scale > 0 ? ` scale="${Math.max(10, Math.min(400, scale))}"` : "")
			+ (first ? ` firstPageNumber="${first}"` : "")
			+ (fit ? ` fitToWidth="${fit[0]}" fitToHeight="${fit[1]}"` : "")
			+ (attr(p, STYLE, "print-page-order") === "ltr" ? ' pageOrder="overThenDown"' : "")
			+ (orientation ? ` orientation="${orientation}"` : "")
			+ (first ? ' useFirstPageNumber="1"' : "");
		return {
			fit: !!fit,
			print: (options ? `<printOptions${options}/>` : "")
				+ `<pageMargins${Object.entries(margins).map(([k, v]) => ` ${k}="${Number(v.toFixed(4))}"`).join("")}/>`
				+ (setup ? `<pageSetup${setup}/>` : "") + this.headerFooter(master),
		};
	}

	/** Whether a row's or column's style starts a page before it, or after it. */
	private broken(family: "table-row" | "table-column", name: string | null): { before: boolean; after: boolean } {
		const out = { before: false, after: false };
		for (const s of this.chain(family, name)) {
			const p = kid(s, `${family}-properties`);
			for (const side of ["before", "after"] as const) {
				const v = p && attr(p, FO, `break-${side}`);
				if (v) out[side] = v === "page";
			}
		}
		return out;
	}

	/** The breaks among a table's rows or columns (each after the line it's numbered), and the first run of those that print on every page. */
	private lines(table: Element, line: "row" | "column"): { breaks: Set<number>; repeat: [number, number] | null } {
		const breaks = new Set<number>(), known = new Map<string, { before: boolean; after: boolean }>();
		let at = 1, repeat: [number, number] | null = null;
		const walk = (el: Element, header: boolean) => {
			for (const c of children(el)) {
				if (c.namespaceURI !== TABLE) continue;
				if (c.localName === `table-${line}`) {
					const n = count(attr(c, TABLE, `number-${line}s-repeated`)), name = attr(c, TABLE, "style-name") ?? "";
					let b = known.get(name);
					if (!b) known.set(name, b = this.broken(`table-${line}`, name));
					// A longer run is the rest of the sheet.
					if (n <= MOST_BREAKS) for (let k = 0; k < n; k++) {
						if (b.before) breaks.add(at + k - 1);
						if (b.after) breaks.add(at + k);
					}
					if (header && (!repeat || repeat[1] === at - 1)) repeat = [repeat ? repeat[0] : at, at + n - 1];
					at += n;
				} else if (c.localName === `table-header-${line}s`) walk(c, true);
				else if (c.localName === `table-${line}s` || c.localName === `table-${line}-group`) walk(c, header);
			}
		};
		walk(table, false);
		return { breaks, repeat };
	}

	/** What the sheet's view leaves out, and its zoom: its own, or else the window's. */
	private view(sheet: string): string {
		const named = (el: Element | undefined, name: string) => (el ? children(el).find((c) => attr(c, CONFIG, "name") === name) : undefined);
		const views = this.settings && Array.from(this.settings.getElementsByTagNameNS(CONFIG, "config-item-map-indexed")).find((e) => attr(e, CONFIG, "name") === "Views");
		const view = views ? kid(views, "config-item-map-entry") : undefined, own = named(named(view, "Tables"), sheet);
		const item = (name: string) => (named(own, name) ?? named(view, name))?.textContent?.trim();
		const zoom = Number(item("ZoomType") ?? 0) === 0 ? Math.round(Number(item("ZoomValue") ?? 100)) : 100;
		const percent = zoom > 0 ? Math.max(10, Math.min(400, zoom)) : 100;
		return ([["ShowGrid", "showGridLines"], ["HasColumnRowHeaders", "showRowColHeaders"], ["ShowZeroValues", "showZeros"]] as const).map(([k, to]) => (item(k) === "false" ? ` ${to}="0"` : "")).join("")
			+ (percent === 100 ? "" : ` zoomScale="${percent}" zoomScaleNormal="${percent}"`);
	}

	/** A sheet's page and view, by its name in the file. */
	page(table: Element, sheet: string): OdsPage {
		const rows = this.lines(table, "row"), cols = this.lines(table, "column"), quoted = `'${sheet.replace(/'/g, "''")}'!`;
		const names: OdsPage["names"] = [];
		// Ranges are apart by spaces outside a sheet's quoted name.
		const areas = ((attr(table, TABLE, "print-ranges") ?? "").match(/(?:'(?:[^']|'')*'|[^\s'])+/g) ?? []).map((r) => odsRange(r) ?? odsRange(`${r}:${r}`))
			.filter((r) => r && r.sheet.toLowerCase() === sheet.toLowerCase() && r.rect.r2 <= 1048576 && r.rect.c2 <= 16384)
			.map((r) => `${quoted}$${indexToCol(r!.rect.c1)}$${r!.rect.r1}:$${indexToCol(r!.rect.c2)}$${r!.rect.r2}`);
		if (areas.length) names.push({ name: "_xlnm.Print_Area", formula: areas.join(",") });
		const titles: string[] = [];
		if (cols.repeat && cols.repeat[1] <= 16384) titles.push(`${quoted}$${indexToCol(cols.repeat[0])}:$${indexToCol(cols.repeat[1])}`);
		if (rows.repeat && rows.repeat[1] <= 1048576) titles.push(`${quoted}$${rows.repeat[0]}:$${rows.repeat[1]}`);
		if (titles.length) names.push({ name: "_xlnm.Print_Titles", formula: titles.join(",") });
		const { fit, print } = this.setup(table);
		return {
			view: this.view(sheet), fit, names,
			print: print + breaksXml("rowBreaks", rows.breaks, 16383, 1048576) + breaksXml("colBreaks", cols.breaks, 1048575, 16384),
		};
	}
}

/** A cell's text in parts, each with its whole font as Excel wants it: `cell` is the cell's own, `base` the file's usual one. */
export function richXml(runs: TextRun[], cell: Font, base: Font): string {
	return runs.map(({ text, font }) => {
		let pr = "";
		if (Object.keys(font).length) {
			const f = { ...cell, ...font };
			pr = `<rPr><rFont val="${escText(f.font ?? base.font ?? "Arial")}"/>${f.bold ? "<b/>" : ""}${f.italic ? "<i/>" : ""}${f.strike ? "<strike/>" : ""}${f.color ? `<color rgb="${f.color}"/>` : ""}<sz val="${f.size ?? base.size ?? 10}"/>${f.underline ? "<u/>" : ""}${f.vert ? `<vertAlign val="${f.vert}"/>` : ""}</rPr>`;
		}
		return `<r>${pr}<t xml:space="preserve">${escText(text)}</t></r>`;
	}).join("");
}
