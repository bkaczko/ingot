// A chart grouped with shapes (Arrange › Group): moved, resized, reordered or deleted alone, as Excel does with one picked
// inside its group. Its place is in the group's own coordinates (chOff and chExt, stretched to the group's box), so it's
// changed there, and the groups round it are fitted to what they hold, nothing else in them moving on the sheet.
const EMU_PER_PX = 9525;

interface Box { x: number; y: number; w: number; h: number }

const elements = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const kid = (el: Element | null | undefined, name: string): Element | null => (el ? elements(el).find((e) => e.localName === name) ?? null : null);
const DRAWN = ["sp", "cxnSp", "pic", "graphicFrame", "grpSp", "AlternateContent", "contentPart"];
const parts = (group: Element) => elements(group).filter((e) => DRAWN.includes(e.localName));

/** The groups round an element, the nearest first, up to its anchor. */
function groupsRound(el: Element): Element[] {
	const out: Element[] = [];
	for (let p = el.parentNode as Element | null; p && p.nodeType === 1 && !/Anchor$/.test(p.localName); p = p.parentNode as Element | null) if (p.localName === "grpSp") out.push(p);
	return out;
}

/** What a group holds that shows `inner`: its frame, or the mc:AlternateContent round it. Null when it's in no group. */
export function pieceOf(inner: Element): Element | null {
	const group = groupsRound(inner)[0];
	if (!group) return null;
	let el = inner;
	while (el.parentNode !== group) el = el.parentNode as Element;
	return el;
}

/** The xfrm that places a part of a group; for one with stand-ins, its first choice's. */
function xfrmOf(el: Element): Element | null {
	if (el.localName === "AlternateContent") return elements(el).flatMap((c) => elements(c)).map(xfrmOf).find(Boolean) ?? null;
	return el.localName === "graphicFrame" ? kid(el, "xfrm") : kid(kid(el, el.localName === "grpSp" ? "grpSpPr" : "spPr"), "xfrm");
}

function box(xfrm: Element | null, off = "off", ext = "ext"): Box | null {
	const o = kid(xfrm, off), e = kid(xfrm, ext);
	const n = (el: Element | null, a: string) => Number(el?.getAttribute(a) ?? NaN);
	const b = { x: n(o, "x"), y: n(o, "y"), w: n(e, "cx"), h: n(e, "cy") };
	return Number.isFinite(b.x + b.y + b.w + b.h) ? b : null;
}

function setBox(xfrm: Element, b: Box, off = "off", ext = "ext"): void {
	const o = kid(xfrm, off)!, e = kid(xfrm, ext)!;
	o.setAttribute("x", String(Math.round(b.x)));
	o.setAttribute("y", String(Math.round(b.y)));
	e.setAttribute("cx", String(Math.max(0, Math.round(b.w))));
	e.setAttribute("cy", String(Math.max(0, Math.round(b.h))));
}

const turned = (xfrm: Element | null) => (Number(xfrm?.getAttribute("rot") ?? 0) || 0) !== 0 || ["flipH", "flipV"].some((a) => ["1", "true"].includes(xfrm?.getAttribute(a) ?? ""));

/** The box round everything in a group, in its own coordinates. A part that's turned, or doesn't say where it is, can
 *  reach outside its own box: then never less than the group had. */
function around(group: Element, had: Box): Box {
	const boxes = parts(group).map((p) => { const x = xfrmOf(p); return turned(x) ? null : box(x); });
	const all = boxes.filter((b): b is Box => !!b);
	if (all.length < boxes.length || !all.length) all.push(had);
	const x = Math.min(...all.map((b) => b.x)), y = Math.min(...all.map((b) => b.y));
	return { x, y, w: Math.max(...all.map((b) => b.x + b.w)) - x, h: Math.max(...all.map((b) => b.y + b.h)) - y };
}

const same = (a: Box, b: Box) => [a.x - b.x, a.y - b.y, a.w - b.w, a.h - b.h].every((d) => Math.abs(d) < 1);

/** How a group turns its own coordinates into those round it: its box there, and the space inside it. */
interface Level { xfrm: Element; own: Box; space: Box }

/** Each group round a part, nearest first; the outermost one's box is its anchor's, `size` in pixels. Null when one
 *  doesn't say, or is turned, which would turn a move with it. */
function levelsOf(piece: Element, size: { w: number; h: number }): Level[] | null {
	const out: Level[] = [];
	const groups = groupsRound(piece);
	for (const [i, g] of groups.entries()) {
		const xfrm = xfrmOf(g), space = box(xfrm, "chOff", "chExt");
		const own = i === groups.length - 1 ? { x: 0, y: 0, w: size.w * EMU_PER_PX, h: size.h * EMU_PER_PX } : box(xfrm);
		if (!xfrm || !own || !space || turned(xfrm) || !(own.w > 0 && own.h > 0 && space.w > 0 && space.h > 0)) return null;
		out.push({ xfrm, own, space });
	}
	return out;
}

/** Fits the groups round a changed part to what they hold, and says how the outermost one's place changes, in pixels. */
function fit(groups: Element[], levels: Level[]): { dx: number; dy: number; dw: number; dh: number } {
	for (const [i, l] of levels.entries()) {
		const now = around(groups[i]!, l.space);
		if (same(now, l.space)) break;
		const kx = l.own.w / l.space.w, ky = l.own.h / l.space.h;
		const moved = { x: l.own.x + (now.x - l.space.x) * kx, y: l.own.y + (now.y - l.space.y) * ky, w: now.w * kx, h: now.h * ky };
		setBox(l.xfrm, now, "chOff", "chExt");
		if (i === levels.length - 1) return { dx: moved.x / EMU_PER_PX, dy: moved.y / EMU_PER_PX, dw: (moved.w - l.own.w) / EMU_PER_PX, dh: (moved.h - l.own.h) / EMU_PER_PX };
		setBox(l.xfrm, moved);
	}
	return { dx: 0, dy: 0, dw: 0, dh: 0 };
}

/**
 * Moves and resizes a part of a group by `p` pixels on the sheet. `at` is the outermost group's place on the sheet, and
 * what's returned is how that changes, for its anchor. Null when it can't be done: a turned group, or one that doesn't
 * say where its parts are.
 */
export function placeInGroup(piece: Element, p: { dx: number; dy: number; dw: number; dh: number }, at: Box): { dx: number; dy: number; dw: number; dh: number } | null {
	const xfrm = xfrmOf(piece), was = box(xfrm), levels = levelsOf(piece, at);
	if (!was || !levels || turned(xfrm)) return null;
	const kx = levels.reduce((k, l) => (k * l.own.w) / l.space.w, 1) / EMU_PER_PX, ky = levels.reduce((k, l) => (k * l.own.h) / l.space.h, 1) / EMU_PER_PX;
	// Where it is on the sheet, so it isn't moved off the top or the left.
	let x = was.x, y = was.y;
	for (const l of levels) {
		x = l.own.x + ((x - l.space.x) * l.own.w) / l.space.w;
		y = l.own.y + ((y - l.space.y) * l.own.h) / l.space.h;
	}
	const dx = Math.max(p.dx, -(at.x + x / EMU_PER_PX)), dy = Math.max(p.dy, -(at.y + y / EMU_PER_PX));
	const now = { x: was.x + dx / kx, y: was.y + dy / ky, w: Math.max(1 / kx, was.w + p.dw / kx), h: Math.max(1 / ky, was.h + p.dh / ky) };
	// Its stand-in for an older Excel goes with it.
	const each = piece.localName === "AlternateContent" ? elements(piece).flatMap((c) => elements(c)) : [piece];
	for (const el of each) { const own = xfrmOf(el); if (own && box(own)) setBox(own, now); }
	return fit(groupsRound(piece), levels);
}

/**
 * Takes a part out of its group, and a group left with nothing out of its own. Returns what's to come off the sheet
 * instead when nothing's left in the outermost group, else how that group's place changes.
 */
export function dropFromGroup(piece: Element, at: Box): { empty: true } | { empty: false; by: { dx: number; dy: number; dw: number; dh: number } } {
	let el = piece;
	for (const g of groupsRound(piece)) {
		if (parts(g).length > 1) {
			const groups = groupsRound(el), levels = levelsOf(el, at);
			el.parentNode!.removeChild(el);
			return { empty: false, by: levels ? fit(groups, levels) : { dx: 0, dy: 0, dw: 0, dh: 0 } };
		}
		el = pieceOf(g) ?? g;
	}
	return { empty: true };
}

/** Brings a part in front of the others in its group, or sends it behind them. */
export function orderInGroup(piece: Element, to: "front" | "back"): void {
	const group = piece.parentNode as Element;
	const others = parts(group).filter((p) => p !== piece);
	if (!others.length) return;
	group.insertBefore(piece, to === "back" ? others[0]! : others.at(-1)!.nextSibling);
}
