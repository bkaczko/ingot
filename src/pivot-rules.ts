// Conditional formatting that belongs to a pivot table: its definition says which fields, items and values a rule is for,
// and the sheet has the rule with the cells that makes now. The two know each other by the rule's priority.
import { areaCells, carryRefs, refsIn } from "./pivot-formats";
import type { FieldTo, FormatArea, PivotShape, ValueTo } from "./pivot-formats";
import type { Rect } from "./styles";
import { indexToCol } from "./xlsx";

type El = Element;
const elements = (el: El | null | undefined): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1) : []);
const kids = (el: El | null | undefined, name: string): El[] => elements(el).filter((n) => n.localName === name);
const kid = (el: El | null | undefined, name: string): El | undefined => kids(el, name)[0];
const all = (doc: Document, name: string): El[] => Array.from(doc.getElementsByTagNameNS("*", name));

export interface PivotRule { el: El; priority: string; areas: Omit<FormatArea, "dxf">[] }

/** The rules kept with a pivot table, or null when one is of a kind Ingot doesn't know. */
export function pivotRules(root: El): PivotRule[] | null {
	const list = kids(kid(root, "conditionalFormats"), "conditionalFormat");
	// Rules only newer Excels know are kept apart from the others.
	if (Array.from(root.getElementsByTagNameNS("*", "conditionalFormat")).length > list.length) return null;
	const out: PivotRule[] = [];
	for (const el of list) {
		const areas: PivotRule["areas"] = [];
		for (const a of kids(kid(el, "pivotAreas"), "pivotArea")) {
			const refs = refsIn(a);
			if (!refs || !["normal", "data", "all"].includes(a.getAttribute("type") ?? "normal") || a.getAttribute("offset") !== null) return null;
			areas.push({ el: a, refs });
		}
		const priority = el.getAttribute("priority");
		if (!areas.length || !priority || out.some((r) => r.priority === priority)) return null;
		out.push({ el, priority, areas });
	}
	return out;
}

/** The cells ("r,c", from the table's top left) each rule is on, by its priority. */
const cellsOf = (rules: PivotRule[], s: PivotShape): Map<string, Set<string>> => new Map(rules.map((r) => [r.priority, new Set(r.areas.flatMap((a) => areaCells(a, s)))]));

/** Cells as the fewest ranges a row at a time gives: "B5:D9 B11:D11". */
function rangesOf(cells: Set<string>, where: Rect): string {
	const rows = new Map<number, number[]>();
	for (const at of cells) { const [r, c] = at.split(",").map(Number); (rows.get(r!) ?? rows.set(r!, []).get(r!)!).push(c!); }
	const open: { c1: number; c2: number; r1: number; r2: number }[] = [];
	for (const r of [...rows.keys()].sort((a, b) => a - b)) {
		const cs = rows.get(r)!.sort((a, b) => a - b);
		for (let i = 0; i < cs.length;) {
			let j = i;
			while (cs[j + 1] === cs[j]! + 1) j++;
			const over = open.find((o) => o.r2 === r - 1 && o.c1 === cs[i] && o.c2 === cs[j]);
			if (over) over.r2 = r;
			else open.push({ r1: r, r2: r, c1: cs[i]!, c2: cs[j]! });
			i = j + 1;
		}
	}
	const name = (r: number, c: number) => `${indexToCol(where.c1 + c - 1)}${where.r1 + r - 1}`;
	return open.map((o) => (o.r1 === o.r2 && o.c1 === o.c2 ? name(o.r1, o.c1) : `${name(o.r1, o.c1)}:${name(o.r2, o.c2)}`)).join(" ");
}

/** The sheet's blocks for a pivot table's rule: its own, and the one newer Excels read beside it. */
function blocksOf(sheet: Document, priority: string): El[] {
	const own = all(sheet, "conditionalFormatting").filter((b) => /^(1|true)$/.test(b.getAttribute("pivot") ?? "") && b.getAttribute("sqref") !== null && kids(b, "cfRule").some((r) => r.getAttribute("priority") === priority));
	const ids = new Set(own.flatMap((b) => Array.from(b.getElementsByTagNameNS("*", "id")).map((x) => x.textContent?.trim())));
	return [...own, ...all(sheet, "conditionalFormatting").filter((b) => b.getAttribute("sqref") === null && kids(b, "cfRule").some((r) => ids.has(r.getAttribute("id") ?? "")))];
}

/** Whether the sheet has each rule on just the cells Ingot takes its areas to be, in a form it can move. */
export function rulesFit(rules: PivotRule[], sheet: Document, s: PivotShape, where: Rect): boolean {
	const cells = cellsOf(rules, s);
	return rules.every((rule) => {
		const [own, ...more] = blocksOf(sheet, rule.priority), want = cells.get(rule.priority)!;
		if (!own || (!want.size && !s.emptied) || kids(own, "cfRule").length !== 1 || more.some((b) => b.getAttribute("sqref") !== null || kids(b, "cfRule").length !== 1)) return false;
		// A formula about other cells goes by the first one's place.
		if (Array.from(own.getElementsByTagNameNS("*", "formula")).some((f) => /\$?[A-Z]{1,3}\$?\d/i.test((f.textContent ?? "").replace(/"[^"]*"/g, "")))) return false;
		if (!want.size) return true;
		const has = new Set<string>();
		for (const part of (own.getAttribute("sqref") ?? "").trim().split(/\s+/)) {
			const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(part);
			if (!m) return false;
			const col = (x: string) => [...x].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0), r1 = Number(m[2]), c1 = col(m[1]!), r2 = Number(m[4] ?? r1), c2 = m[3] ? col(m[3]) : c1;
			if (r2 > where.r2 || c2 > where.c2 || r1 < where.r1 || c1 < where.c1) return false;
			for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) has.add(`${r - where.r1 + 1},${c - where.c1 + 1}`);
		}
		return has.size === want.size && [...has].every((x) => want.has(x));
	});
}

/** Where each rule goes now (nowhere: an empty text), by its priority. In a table its filters leave nothing, those with no
 *  cells aren't listed: they stay where they are until it has rows again. */
export const rulePlaces = (rules: PivotRule[], s: PivotShape, where: Rect): Map<string, string> => new Map([...cellsOf(rules, s)].flatMap(([p, cells]): [string, string][] => (s.emptied && !cells.size ? [] : [[p, rangesOf(cells, where)]])));

/** Puts the sheet's rules on their new cells, and takes away those with none. */
export function placeRules(sheet: Document, places: Map<string, string>): void {
	for (const [priority, sqref] of places) for (const block of blocksOf(sheet, priority)) {
		if (!sqref) { const list = block.parentNode; list?.removeChild(block); if ((list as El | null)?.localName === "conditionalFormattings" && !elements(list as El).length) dropExt(list as El); }
		else if (block.getAttribute("sqref") !== null) block.setAttribute("sqref", sqref);
		else { const at = kid(block, "sqref"); if (at) at.textContent = sqref; }
	}
}
/** An extension with nothing left in it goes, and their list when it was the last. */
function dropExt(el: El): void {
	const ext = el.parentNode as El | null, list = ext?.parentNode as El | null;
	if (ext?.localName !== "ext" || !list) return;
	list.removeChild(ext);
	if (!elements(list).length) list.parentNode?.removeChild(list);
}

/** Takes the rules with no cells left out of the pivot table's definition. */
export function dropRules(root: El, places: Map<string, string>): void {
	const list = kid(root, "conditionalFormats");
	if (!list) return;
	for (const el of kids(list, "conditionalFormat")) if (places.get(el.getAttribute("priority") ?? "") === "") list.removeChild(el);
	const left = kids(list, "conditionalFormat").length;
	if (left) list.setAttribute("count", String(left));
	else list.parentNode?.removeChild(list);
}

/** The rules as XML for the pivot table laid out again, by its fields', items' and values' new places. One for a field
 *  or value that's gone goes with it. */
export function carryRules(rules: PivotRule[], field: FieldTo, value: ValueTo): string {
	const attrs = (el: El, names: string[]) => names.flatMap((n) => { const v = el.getAttribute(n); return v === null ? [] : [` ${n}="${v}"`]; }).join("");
	const out = rules.flatMap((rule) => {
		const areas = rule.areas.flatMap((a) => {
			const refs = carryRefs(a, field, value);
			return refs === null ? [] : [`<pivotArea${attrs(a.el, ["type", "dataOnly", "labelOnly", "grandRow", "grandCol", "outline", "collapsedLevelsAreSubtotals", "fieldPosition"])}${refs ? `>${refs}</pivotArea>` : "/>"}`];
		});
		return areas.length ? [`<conditionalFormat${attrs(rule.el, ["scope", "type", "priority"])}><pivotAreas count="${areas.length}">${areas.join("")}</pivotAreas></conditionalFormat>`] : [];
	});
	return out.length ? `<conditionalFormats count="${out.length}">${out.join("")}</conditionalFormats>` : "";
}
