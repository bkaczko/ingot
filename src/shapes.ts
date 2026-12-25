// Shapes, text boxes, lines and arrows on a sheet (Insert › Shapes), drawn as SVG: the outline Excel gives a preset
// shape or the path it stores for a freeform one, its fill and line (or the theme's, from the shape's style), and its
// text. Rotation turns the drawing; 3-D effects, shadows, glows and gradients beyond their first colour aren't drawn.

const EMU_PER_PX = 9525;

const ALIAS: Record<string, string> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };
const PRESET_COLORS: Record<string, string> = { black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00", gray: "808080", orange: "FFA500", purple: "800080" };

const kids = (el: Element | null | undefined, name: string): Element[] => (el ? Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1 && (n as Element).localName === name) : []);
const kid = (el: Element | null | undefined, name: string): Element | null => kids(el, name)[0] ?? null;
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

function hls(r: number, g: number, b: number): [number, number, number] {
	const max = Math.max(r, g, b), min = Math.min(r, g, b), l = (max + min) / 2;
	if (max === min) return [0, l, 0];
	const d = max - min, s = l <= 0.5 ? d / (max + min) : d / (2 - max - min);
	const h = (max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4) / 6;
	return [h, l, s];
}
function rgb(h: number, l: number, s: number): [number, number, number] {
	if (!s) return [l, l, l];
	const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
	const f = (t: number) => {
		t = ((t % 1) + 1) % 1;
		return t < 1 / 6 ? p + (q - p) * 6 * t : t < 0.5 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p;
	};
	return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
}

/** A DrawingML colour element (srgbClr, schemeClr…) with its changes (lumMod, tint, alpha…) as CSS. */
export function drawingColor(el: Element | null, theme: Record<string, string>): string | null {
	if (!el) return null;
	const val = el.getAttribute("val") ?? "";
	const hex = el.localName === "srgbClr" ? val
		: el.localName === "schemeClr" ? theme[ALIAS[val] ?? val]
		: el.localName === "sysClr" ? el.getAttribute("lastClr") ?? (val === "windowText" ? "000000" : "FFFFFF")
		: el.localName === "prstClr" ? PRESET_COLORS[val] ?? "000000"
		: undefined;
	if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
	let [r, g, b] = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255) as [number, number, number];
	let alpha = 1;
	for (const mod of Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1)) {
		const v = Number(mod.getAttribute("val") ?? 0) / 100000;
		if (mod.localName === "lumMod" || mod.localName === "lumOff") {
			const [h, l, s] = hls(r, g, b);
			[r, g, b] = rgb(h, Math.max(0, Math.min(1, mod.localName === "lumMod" ? l * v : l + v)), s);
		} else if (mod.localName === "tint") [r, g, b] = [r, g, b].map((c) => c + (1 - c) * (1 - v)) as [number, number, number];
		else if (mod.localName === "shade") [r, g, b] = [r, g, b].map((c) => c * v) as [number, number, number];
		else if (mod.localName === "alpha") alpha = v;
	}
	const to = (c: number) => Math.round(Math.max(0, Math.min(1, c)) * 255);
	if (alpha < 0.999) return `rgba(${to(r)},${to(g)},${to(b)},${Math.round(alpha * 1000) / 1000})`;
	return `#${[r, g, b].map((c) => to(c).toString(16).padStart(2, "0")).join("")}`;
}

/** The colour of a fill element (solidFill, or a gradient's first stop); null for noFill, undefined when there's none. */
function fillOf(parent: Element | null, theme: Record<string, string>): string | null | undefined {
	if (!parent) return undefined;
	if (kid(parent, "noFill")) return null;
	const solid = kid(parent, "solidFill");
	if (solid) return drawingColor(Array.from(solid.childNodes).find((n): n is Element => n.nodeType === 1) ?? null, theme);
	const grad = kid(parent, "gradFill");
	const stop = grad ? kid(kid(grad, "gsLst"), "gs") : null;
	if (stop) return drawingColor(Array.from(stop.childNodes).find((n): n is Element => n.nodeType === 1) ?? null, theme);
	if (kid(parent, "pattFill")) return drawingColor(kid(kid(kid(parent, "pattFill"), "fgClr"), "srgbClr") ?? kid(kid(kid(parent, "pattFill"), "fgClr"), "schemeClr"), theme);
	return undefined;
}

/** A preset shape's outline, w by h, as an SVG path; null for one Ingot doesn't know (drawn as a rectangle). */
export function presetPath(prst: string, w: number, h: number, adj: Map<string, number>): string | null {
	const a = (name: string, def: number) => (adj.get(name) ?? def) / 100000;
	const m = Math.min(w, h);
	const poly = (pts: [number, number][]) => `M${pts.map(([x, y]) => `${r(x)},${r(y)}`).join("L")}Z`;
	const r = (n: number) => Math.round(n * 100) / 100;
	switch (prst) {
		case "rect": case "flowChartProcess": case "textBox": case "wedgeRectCallout": return poly([[0, 0], [w, 0], [w, h], [0, h]]);
		case "roundRect": case "flowChartAlternateProcess": case "flowChartTerminator": {
			const k = prst === "flowChartTerminator" ? m / 2 : m * a("adj", 16667);
			return `M${r(k)},0H${r(w - k)}A${r(k)},${r(k)} 0 0 1 ${r(w)},${r(k)}V${r(h - k)}A${r(k)},${r(k)} 0 0 1 ${r(w - k)},${r(h)}H${r(k)}A${r(k)},${r(k)} 0 0 1 0,${r(h - k)}V${r(k)}A${r(k)},${r(k)} 0 0 1 ${r(k)},0Z`;
		}
		case "ellipse": case "flowChartConnector": return `M0,${r(h / 2)}A${r(w / 2)},${r(h / 2)} 0 1 0 ${r(w)},${r(h / 2)}A${r(w / 2)},${r(h / 2)} 0 1 0 0,${r(h / 2)}Z`;
		case "triangle": { const x = w * a("adj", 50000); return poly([[x, 0], [w, h], [0, h]]); }
		case "rtTriangle": return poly([[0, 0], [w, h], [0, h]]);
		case "diamond": case "flowChartDecision": return poly([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]]);
		case "parallelogram": case "flowChartInputOutput": { const k = prst === "parallelogram" ? m * a("adj", 25000) : w / 5; return poly([[k, 0], [w, 0], [w - k, h], [0, h]]); }
		case "trapezoid": { const k = m * a("adj", 25000); return poly([[k, 0], [w - k, 0], [w, h], [0, h]]); }
		case "pentagon": return poly([[w / 2, 0], [w, h * 0.38], [w * 0.81, h], [w * 0.19, h], [0, h * 0.38]]);
		case "hexagon": { const k = m * a("adj", 25000); return poly([[k, 0], [w - k, 0], [w, h / 2], [w - k, h], [k, h], [0, h / 2]]); }
		case "octagon": { const k = m * a("adj", 29289); return poly([[k, 0], [w - k, 0], [w, k], [w, h - k], [w - k, h], [k, h], [0, h - k], [0, k]]); }
		case "homePlate": { const k = m * a("adj", 50000); return poly([[0, 0], [w - k, 0], [w, h / 2], [w - k, h], [0, h]]); }
		case "chevron": { const k = m * a("adj", 50000); return poly([[0, 0], [w - k, 0], [w, h / 2], [w - k, h], [0, h], [k, h / 2]]); }
		case "plus": case "flowChartSummingJunction": { const k = m * a("adj", 25000); return poly([[k, 0], [w - k, 0], [w - k, k], [w, k], [w, h - k], [w - k, h - k], [w - k, h], [k, h], [k, h - k], [0, h - k], [0, k], [k, k]]); }
		case "rightArrow": case "leftArrow": case "upArrow": case "downArrow": {
			const horizontal = prst === "rightArrow" || prst === "leftArrow";
			const L = horizontal ? w : h, T = horizontal ? h : w;
			const shaft = T * a("adj1", 50000), head = Math.min(L, m * a("adj2", 50000));
			const s1 = (T - shaft) / 2, s2 = s1 + shaft;
			let pts: [number, number][] = [[0, s1], [L - head, s1], [L - head, 0], [L, T / 2], [L - head, T], [L - head, s2], [0, s2]];
			if (prst === "leftArrow" || prst === "upArrow") pts = pts.map(([x, y]) => [L - x, y]);
			if (!horizontal) pts = pts.map(([x, y]) => [y, x]);
			return poly(pts);
		}
		case "star5": {
			const pts: [number, number][] = [];
			for (let i = 0; i < 10; i++) {
				const ang = -Math.PI / 2 + (i * Math.PI) / 5, rad = i % 2 ? 0.382 : 1;
				pts.push([w / 2 + (w / 2) * rad * Math.cos(ang), h / 2 + (h / 2) * rad * Math.sin(ang) + h * 0.05]);
			}
			return poly(pts);
		}
		case "can": case "flowChartMagneticDisk": { const k = h * 0.1; return `M0,${r(k)}A${r(w / 2)},${r(k)} 0 0 1 ${r(w)},${r(k)}V${r(h - k)}A${r(w / 2)},${r(k)} 0 0 1 0,${r(h - k)}ZM0,${r(k)}A${r(w / 2)},${r(k)} 0 0 0 ${r(w)},${r(k)}`; }
		case "flowChartDocument": return `M0,0H${r(w)}V${r(h * 0.83)}C${r(w * 0.73)},${r(h * 0.64)} ${r(w * 0.36)},${r(h * 1.06)} 0,${r(h * 0.9)}Z`;
		case "cloud": case "cloudCallout": return `M${r(w * 0.25)},${r(h * 0.85)}C${r(-w * 0.05)},${r(h * 0.85)} ${r(-w * 0.02)},${r(h * 0.4)} ${r(w * 0.2)},${r(h * 0.4)}C${r(w * 0.2)},${r(h * 0.05)} ${r(w * 0.55)},0 ${r(w * 0.6)},${r(h * 0.2)}C${r(w * 0.75)},${r(h * 0.02)} ${r(w)},${r(h * 0.15)} ${r(w * 0.9)},${r(h * 0.45)}C${r(w * 1.05)},${r(h * 0.6)} ${r(w * 0.95)},${r(h * 0.9)} ${r(w * 0.75)},${r(h * 0.85)}Z`;
		case "heart": return `M${r(w / 2)},${r(h * 0.25)}C${r(w / 2)},0 0,0 0,${r(h * 0.3)}C0,${r(h * 0.6)} ${r(w / 2)},${r(h * 0.8)} ${r(w / 2)},${r(h)}C${r(w / 2)},${r(h * 0.8)} ${r(w)},${r(h * 0.6)} ${r(w)},${r(h * 0.3)}C${r(w)},0 ${r(w / 2)},0 ${r(w / 2)},${r(h * 0.25)}Z`;
		default: return null;
	}
}

/** A freeform shape's paths (custGeom), scaled from their own size to w by h. */
function customPath(geom: Element, w: number, h: number): string {
	const out: string[] = [];
	for (const path of kids(kid(geom, "pathLst"), "path")) {
		const pw = Number(path.getAttribute("w") ?? 0) || w * EMU_PER_PX, ph = Number(path.getAttribute("h") ?? 0) || h * EMU_PER_PX;
		const sx = w / pw, sy = h / ph;
		const pt = (el: Element | null) => (el ? `${Math.round(Number(el.getAttribute("x")) * sx * 100) / 100},${Math.round(Number(el.getAttribute("y")) * sy * 100) / 100}` : "0,0");
		for (const step of Array.from(path.childNodes).filter((n): n is Element => n.nodeType === 1)) {
			const pts = kids(step, "pt");
			if (step.localName === "moveTo") out.push(`M${pt(pts[0] ?? null)}`);
			else if (step.localName === "lnTo") out.push(`L${pt(pts[0] ?? null)}`);
			else if (step.localName === "cubicBezTo") out.push(`C${pts.map(pt).join(" ")}`);
			else if (step.localName === "quadBezTo") out.push(`Q${pts.map(pt).join(" ")}`);
			else if (step.localName === "close") out.push("Z");
		}
	}
	return out.join("");
}

/** Text as a shape shows it: paragraphs of runs, wrapped to the shape's width. */
interface Run { text: string; size: number; bold: boolean; italic: boolean; underline: boolean; color: string; font: string }

type Measure = (text: string, font: string) => number;

let canvas: CanvasRenderingContext2D | null | undefined;
const defaultMeasure: Measure = (text, font) => {
	if (canvas === undefined) canvas = typeof createEl !== "undefined" ? createEl("canvas").getContext("2d") : null;
	if (canvas) {
		canvas.font = font;
		return canvas.measureText(text).width;
	}
	const size = Number(/(\d+(?:\.\d+)?)px/.exec(font)?.[1] ?? 14);
	return text.length * size * 0.55;
};

function textSvg(body: Element, w: number, h: number, theme: Record<string, string>, fontColor: string, measure: Measure): string {
	const pr = kid(body, "bodyPr");
	const ins = (n: string, def: number) => Number(pr?.getAttribute(n) ?? def) / EMU_PER_PX;
	const left = ins("lIns", 91440), right = ins("rIns", 91440), top = ins("tIns", 45720), bottom = ins("bIns", 45720);
	const wrap = pr?.getAttribute("wrap") !== "none";
	const anchor = pr?.getAttribute("anchor") ?? "t";
	const vert = pr?.getAttribute("vert");
	if (vert && vert !== "horz") return ""; // vertical text isn't drawn
	const lines: { runs: Run[]; align: string; height: number; width: number }[] = [];
	const room = Math.max(10, w - left - right);
	for (const p of kids(body, "p")) {
		const ppr = kid(p, "pPr");
		const align = ppr?.getAttribute("algn") ?? "l";
		const defaults = kid(ppr, "defRPr") ?? kid(p, "endParaRPr");
		const runs: Run[] = [];
		for (const el of Array.from(p.childNodes).filter((n): n is Element => n.nodeType === 1)) {
			if (el.localName === "br") { runs.push({ text: "\n", size: 0, bold: false, italic: false, underline: false, color: "", font: "" }); continue; }
			if (el.localName !== "r" && el.localName !== "fld") continue;
			const rpr = kid(el, "rPr");
			const get = (n: string) => rpr?.getAttribute(n) ?? defaults?.getAttribute(n) ?? null;
			const size = Number(get("sz") ?? 1100) / 100 * (4 / 3);
			const color = fillOf(rpr, theme) ?? fillOf(defaults, theme) ?? fontColor;
			const latin = kid(rpr, "latin")?.getAttribute("typeface") ?? kid(defaults, "latin")?.getAttribute("typeface");
			runs.push({
				text: kid(el, "t")?.textContent ?? "", size,
				bold: get("b") === "1", italic: get("i") === "1", underline: !!get("u") && get("u") !== "none",
				color: color ?? fontColor, font: latin && !latin.startsWith("+") ? latin : "Calibri",
			});
		}
		const endSize = Number(kid(p, "endParaRPr")?.getAttribute("sz") ?? defaults?.getAttribute("sz") ?? 1100) / 100 * (4 / 3);
		// Lay the runs out in lines, word by word.
		let line: Run[] = [], width = 0, height = 0;
		const flush = () => {
			lines.push({ runs: line, align, height: height || endSize * 1.2, width });
			line = []; width = 0; height = 0;
		};
		for (const run of runs) {
			if (run.text === "\n") { flush(); continue; }
			const css = `${run.italic ? "italic " : ""}${run.bold ? "bold " : ""}${run.size}px "${run.font}", sans-serif`;
			for (const word of run.text.match(/\S*\s*/g)?.filter(Boolean) ?? []) {
				const ww = measure(word, css);
				if (wrap && width + ww > room && width > 0 && word.trim()) flush();
				const last = line[line.length - 1];
				if (last && last.size === run.size && last.bold === run.bold && last.italic === run.italic && last.color === run.color && last.font === run.font && last.underline === run.underline) last.text += word;
				else line.push({ ...run, text: word });
				width += ww;
				height = Math.max(height, run.size * 1.2);
			}
		}
		flush();
	}
	const total = lines.reduce((n, l) => n + l.height, 0);
	let y = anchor === "ctr" ? top + (h - top - bottom - total) / 2 : anchor === "b" ? h - bottom - total : top;
	const out: string[] = [];
	for (const l of lines) {
		y += l.height;
		if (!l.runs.some((r) => r.text.trim())) continue;
		const x = l.align === "ctr" ? left + room / 2 : l.align === "r" ? w - right : left;
		const anchorAttr = l.align === "ctr" ? "middle" : l.align === "r" ? "end" : "start";
		const spans = l.runs.map((r) => `<tspan font-family="${esc(r.font)}, sans-serif" font-size="${Math.round(r.size * 100) / 100}"${r.bold ? ' font-weight="bold"' : ""}${r.italic ? ' font-style="italic"' : ""}${r.underline ? ' text-decoration="underline"' : ""} fill="${r.color}">${esc(r.text.replace(/\s+$/, (s) => s.replace(/\s/g, "\u00a0")))}</tspan>`).join("");
		out.push(`<text x="${Math.round(x * 100) / 100}" y="${Math.round((y - l.height * 0.22) * 100) / 100}" text-anchor="${anchorAttr}" xml:space="preserve">${spans}</text>`);
	}
	return out.join("");
}

/** Line widths for a shape's style (lnRef idx 1-3), as Office's theme gives them, in pixels. */
const STYLE_LINE = [0, 0.75, 1.5, 2.25].map((pt) => pt * (4 / 3));

/** An arrowhead at a line's end (headEnd or tailEnd), as an SVG marker. */
function marker(id: string, end: Element | null, color: string): { def: string; ref: string } | null {
	const type = end?.getAttribute("type");
	if (!type || type === "none") return null;
	const shape = type === "oval" ? '<circle cx="5" cy="5" r="4"/>' : type === "diamond" ? '<path d="M0,5L5,0L10,5L5,10Z"/>' : type === "arrow" ? '<path d="M0,0L10,5L0,10" fill="none" stroke-width="1.5" stroke="' + color + '"/>' : '<path d="M0,0L10,5L0,10Z"/>';
	return { def: `<marker id="${id}" viewBox="0 0 10 10" refX="${type === "arrow" ? 9 : 5}" refY="5" markerWidth="5" markerHeight="5" orient="auto-start-reverse" fill="${color}">${shape}</marker>`, ref: `url(#${id})` };
}

export interface ShapeOptions {
	theme: Record<string, string>;
	measure?: Measure;
	/** The box w by h holds the shape as turned (its anchor's cells); the shape's own size, before turning, when known. */
	inner?: { w: number; h: number };
	/** Room to leave round the box on every side, for a line's thickness and arrowheads. */
	bleed?: number;
}

const isLinePreset = (prst: string) => /^(line|straightConnector1|bentConnector\d|curvedConnector\d)$/.test(prst);

/** The room a line or connector needs round its box for its thickness and arrowheads, in pixels; null for other shapes. */
export function lineBleed(sp: Element): number | null {
	const spPr = kid(sp, "spPr");
	if (sp.localName !== "cxnSp" && !(sp.localName === "sp" && isLinePreset(kid(spPr, "prstGeom")?.getAttribute("prst") ?? ""))) return null;
	return Math.max(8, Math.ceil((Number(kid(spPr, "ln")?.getAttribute("w") ?? 0) / EMU_PER_PX || 2) * 4));
}

/** A shape's colours as CSS, its own or else its style's (null for none): `line` when it's only a line, with no inside. */
export function shapePaint(sp: Element, theme: Record<string, string>): { line: boolean; fill: string | null; stroke: string | null; font: string | null } {
	const spPr = kid(sp, "spPr"), style = kid(sp, "style"), ln = kid(spPr, "ln");
	const line = sp.localName === "cxnSp" || isLinePreset(kid(spPr, "prstGeom")?.getAttribute("prst") ?? "");
	const refColor = (name: string) => {
		const ref = kid(style, name);
		// A font's is "major" or "minor"; the others count from 1.
		return ref && (name === "fontRef" ? ref.getAttribute("idx") !== "none" : Number(ref.getAttribute("idx") ?? 0) > 0) ? drawingColor(Array.from(ref.childNodes).find((n): n is Element => n.nodeType === 1) ?? null, theme) : null;
	};
	// Filled as its group is.
	let filled = spPr;
	for (let g = sp.parentNode as Element | null; g && kid(filled, "grpFill"); g = g.parentNode as Element | null) if (g.localName === "grpSp") filled = kid(g, "grpSpPr");
	const own = fillOf(filled, theme), edge = fillOf(ln, theme);
	return { line, fill: line || own === null ? null : own ?? refColor("fillRef"), stroke: edge === null ? null : edge ?? refColor("lnRef"), font: refColor("fontRef") };
}

/**
 * A shape (xdr:sp) or connector (xdr:cxnSp) as an SVG document w by h pixels; null when there's nothing to draw. Excel
 * slicers and timelines are drawn elsewhere, so their stand-in text boxes aren't passed here.
 */
export function shapeSvg(sp: Element, boxW: number, boxH: number, opts: ShapeOptions): string | null {
	const { theme } = opts;
	// Turned a quarter, a shape's own width runs down its box.
	const quarter = (() => { const d = ((Number(kid(kid(sp, "spPr"), "xfrm")?.getAttribute("rot") ?? 0) / 60000) % 180 + 180) % 180; return d >= 45 && d < 135; })();
	const own = opts.inner && opts.inner.w > 0 && opts.inner.h > 0 ? opts.inner : quarter ? { w: boxH, h: boxW } : { w: boxW, h: boxH };
	const w = own.w, h = own.h;
	const measure = opts.measure ?? defaultMeasure;
	const spPr = kid(sp, "spPr");
	const style = kid(sp, "style");
	const xfrm = kid(spPr, "xfrm");
	const flipH = xfrm?.getAttribute("flipH") === "1", flipV = xfrm?.getAttribute("flipV") === "1";
	const rot = Number(xfrm?.getAttribute("rot") ?? 0) / 60000;
	const geom = kid(spPr, "prstGeom"), cust = kid(spPr, "custGeom");
	const prst = geom?.getAttribute("prst") ?? (cust ? "" : "rect");
	const { line, fill, stroke, font } = shapePaint(sp, theme);
	const ln = kid(spPr, "ln");
	const lnRefIdx = Number(kid(style, "lnRef")?.getAttribute("idx") ?? 0);
	const width = ln?.getAttribute("w") ? Number(ln.getAttribute("w")) / EMU_PER_PX : stroke ? STYLE_LINE[Math.min(3, lnRefIdx)] || 1 : 0;
	const dashVal = kid(ln, "prstDash")?.getAttribute("val");
	const dash = !dashVal || dashVal === "solid" ? "" : /dot/i.test(dashVal) && !/dash/i.test(dashVal) ? ` stroke-dasharray="${width},${width * 2}"` : ` stroke-dasharray="${width * 4},${width * 3}"`;
	const fontColor = font ?? `#${theme.dk1 ?? "000000"}`;
	const defs: string[] = [];
	const parts: string[] = [];
	if (line) {
		if (!stroke) return null;
		const head = marker("h", kid(ln, "headEnd"), stroke), tail = marker("t", kid(ln, "tailEnd"), stroke);
		if (head) defs.push(head.def);
		if (tail) defs.push(tail.def);
		const pad = opts.bleed ? 0 : width / 2;
		const d = prst.startsWith("bentConnector") ? `M${pad},${pad}H${w / 2}V${h - pad}H${w - pad}` : `M${pad},${pad}L${Math.max(pad, w - pad)},${Math.max(pad, h - pad)}`;
		parts.push(`<path d="${d}" fill="none" stroke="${stroke}" stroke-width="${width}"${dash}${head ? ` marker-start="${head.ref}"` : ""}${tail ? ` marker-end="${tail.ref}"` : ""}/>`);
	} else {
		const adj = new Map(kids(kid(geom, "avLst"), "gd").map((g) => [g.getAttribute("name") ?? "", Number(/^val\s+(-?\d+)/.exec(g.getAttribute("fmla") ?? "")?.[1] ?? NaN)] as [string, number]).filter(([, v]) => Number.isFinite(v)));
		const d = cust ? customPath(cust, w, h) : presetPath(prst, w, h, adj) ?? presetPath("rect", w, h, adj)!;
		if (fill || stroke) parts.push(`<path d="${d}" fill="${fill ?? "none"}"${stroke ? ` stroke="${stroke}" stroke-width="${width}"${dash}` : ""}/>`);
	}
	const body = kid(sp, "txBody");
	const text = body ? textSvg(body, w, h, theme, fontColor, measure) : "";
	if (!parts.length && !text) return null;
	// A flip mirrors the outline, not the words; turning turns both.
	const flip = flipH || flipV ? ` transform="translate(${flipH ? w : 0} ${flipV ? h : 0}) scale(${flipH ? -1 : 1} ${flipV ? -1 : 1})"` : "";
	const turn = rot ? ` transform="rotate(${rot} ${w / 2} ${h / 2})"` : "";
	const centre = w !== boxW || h !== boxH ? ` transform="translate(${Math.round(((boxW - w) / 2) * 100) / 100} ${Math.round(((boxH - h) / 2) * 100) / 100})"` : "";
	const b = opts.bleed ?? 0;
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${boxW + 2 * b}" height="${boxH + 2 * b}" viewBox="${-b} ${-b} ${boxW + 2 * b} ${boxH + 2 * b}" overflow="visible">${defs.length ? `<defs>${defs.join("")}</defs>` : ""}<g${centre}><g${turn}><g${flip}>${parts.join("")}</g>${text}</g></g></svg>`;
}
