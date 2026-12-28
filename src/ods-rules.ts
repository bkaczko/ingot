// Data validation (dropdowns and checks on what's typed) and conditional formatting in an .ods file. LibreOffice keeps a
// check as one element (table:content-validation) that every cell with it names, and a sheet's rules in a list of their
// own after its rows (calcext:conditional-formats), each applying a named cell style. A save compares the .xlsx copy's
// checks and rules before and after, and writes only those that changed.
import type JSZip from "jszip";
import { fragment, originOf, sections, sqrefRects } from "./cond";
import type { Cfvo, CondRule, Rect } from "./cond";
import type { CellStyle } from "./styles";
import { MAX_COL, MAX_ROW, mapRefs, parseRefBody, rebase, settle } from "./refs";
import { rectMinus, rectText } from "./rules";
import { indexToCol, relsPath, resolveTarget } from "./xlsx";
import type { ParseXml, Sheet, Workbook } from "./xlsx";
import { odsRules } from "./ods";
import { odfSheet } from "./ods-sheets";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** A check or rule LibreOffice has no form for; its words say what ("a rule with …"). */
export class OdsRuleError extends Error {}

const children = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const kids = (el: Element, name: string): Element[] => children(el).filter((c) => c.localName === name);
const attr = (el: Element, ns: string, name: string): string | null => el.getAttributeNS(ns, name) || null;

/** Each sheet's XML in an .xlsx file, in the workbook's order. */
export async function sheetParts(zip: JSZip, parseXml: ParseXml): Promise<string[]> {
	const text = async (p: string) => (await zip.file(p)?.async("string"))?.replace(/^\uFEFF/, "") ?? "";
	const wb = await text("xl/workbook.xml"), rels = await text(relsPath("xl/workbook.xml"));
	if (!wb || !rels) return [];
	const targets = new Map(Array.from(parseXml(rels).getElementsByTagNameNS("*", "Relationship")).map((r) => [r.getAttribute("Id") ?? "", resolveTarget("xl/workbook.xml", r.getAttribute("Target") ?? "")]));
	return Promise.all(Array.from(parseXml(wb).getElementsByTagNameNS("*", "sheet")).map((s) => text(targets.get(s.getAttributeNS(NS_REL, "id") || s.getAttribute("r:id") || "") ?? "")));
}

/** A formula with its relative references counted from `origin`, so the same rule on other cells reads the same. */
function relative(formula: string, origin: { row: number; col: number }): string {
	return mapRefs(formula, (t) => {
		const p = parseRefBody(t.body);
		if (!p) return t.prefix + t.body;
		const at = (n: number | undefined, abs: boolean, from: number) => (n === undefined ? "" : abs ? `$${n}` : String(n - from));
		return `${t.prefix}\u2039${at(p.r1, p.abs.r1, origin.row)},${at(p.c1, p.abs.c1, origin.col)},${at(p.r2, p.abs.r2, origin.row)},${at(p.c2, p.abs.c2, origin.col)}\u203A`;
	});
}

/** The namespace's prefix in the file, declared on its root when it isn't there. */
function prefixOf(root: Element, prefix: string, ns: string): string {
	const has = root.lookupPrefix(ns);
	if (has) return has;
	root.setAttributeNS(XMLNS, `xmlns:${prefix}`, ns);
	return prefix;
}

// ---------- data validation ----------

/** A check in the .xlsx copy. */
interface Check {
	/** The same for two checks that ask the same of their cells. */
	key: string;
	ranges: Rect[];
	type: string;
	operator: string;
	blank: boolean;
	noArrow: boolean;
	style: string;
	shown: boolean;
	errorTitle: string;
	error: string;
	prompted: boolean;
	promptTitle: string;
	prompt: string;
	f1: string;
	f2: string;
}

/** The items of a list written out in a check (`"Yes,No"`), or null when it reads cells. */
function listItems(f: string): string[] | null {
	const m = /^"(.*)"$/s.exec(f.trim());
	return m ? m[1]!.replace(/""/g, '"').split(",").map((s) => s.trim()).filter((s) => s !== "") : null;
}

function readChecks(xml: string, parseXml: ParseXml): Check[] {
	const out: Check[] = [];
	for (const sec of sections(xml, "dataValidation")) {
		const el = fragment(parseXml, sec, "dataValidation");
		if (!el) continue;
		const on = (n: string) => ["1", "true"].includes(el.getAttribute(n) ?? "");
		const text = (n: string) => el.getAttribute(n) ?? "";
		const f = (n: string) => { const e = kids(el, n)[0]; return ((e && kids(e, "f")[0]) ?? e)?.textContent?.trim().replace(/^=/, "") ?? ""; };
		const type = text("type") || "none";
		const limits = !["none", "list", "custom"].includes(type);
		const c: Check = {
			key: "", ranges: sqrefRects(el.getAttribute("sqref") ?? kids(el, "sqref")[0]?.textContent ?? ""), type,
			operator: limits ? text("operator") || "between" : "", blank: on("allowBlank"), noArrow: type === "list" && on("showDropDown"),
			style: text("errorStyle") || "stop", shown: on("showErrorMessage"), errorTitle: text("errorTitle"), error: text("error"),
			prompted: on("showInputMessage"), promptTitle: text("promptTitle"), prompt: text("prompt"),
			f1: type === "none" ? "" : f("formula1"), f2: limits && /^(?:|between|notBetween)$/.test(text("operator")) ? f("formula2") : "",
		};
		// Any value, with nothing to say: no check at all.
		if (!c.ranges.length || (type === "none" && !c.promptTitle && !c.prompt)) {
			// Its place is kept, as the copy's checks are counted.
			out.push({ ...c, ranges: [] });
			continue;
		}
		const o = originOf(c.ranges), said = !!(c.promptTitle || c.prompt);
		const items = type === "list" ? listItems(c.f1) : null;
		c.key = JSON.stringify([type, c.operator, c.blank, c.noArrow, c.style, c.shown, c.errorTitle, c.error, said && c.prompted, c.promptTitle, c.prompt, items ?? relative(c.f1, o), relative(c.f2, o)]);
		out.push(c);
	}
	return out;
}

/** A check to put on cells, or (null) to take off them. */
export interface CheckArea { rect: Rect; name: string | null }

/** `rects` without the cells of `cut`. */
function without(rects: Rect[], cut: Rect[]): Rect[] {
	const same = new Set(cut.map(rectText));
	let left = rects.filter((r) => !same.has(rectText(r)));
	for (const c of left.length ? cut : []) left = left.flatMap((r) => (r.r1 <= c.r2 && r.r2 >= c.r1 && r.c1 <= c.c2 && r.c2 >= c.c1 ? rectMinus(r, c) : [r]));
	return left;
}

/** What the writers below need of the file. */
export interface OdsRuleFile {
	doc: Document;
	body: Element;
	tables: Element[];
	/** The sheets' own names. */
	names: string[];
	/** A formula in OpenDocument's form ("[.A1]+1"). */
	formula: (f: string) => string;
}

/**
 * The cells whose check changed on each sheet, with the name of the check each now has. A check the file doesn't have
 * yet is added to it. `links`: the names the file has for each sheet's checks in the copy as it was, in its order.
 */
export function changeOdsChecks(was: string[], now: string[], links: string[][], file: OdsRuleFile, parseXml: ParseXml): Map<number, CheckArea[]> {
	const out = new Map<number, CheckArea[]>();
	for (const [i, xml] of now.entries()) {
		const a = readChecks(was[i] ?? "", parseXml).map((c, k) => ({ ...c, name: links[i]?.[k] ?? "" })), b = readChecks(xml, parseXml);
		const areas: CheckArea[] = without(a.flatMap((c) => c.ranges), b.flatMap((c) => c.ranges)).map((rect) => ({ rect, name: null }));
		// The first check on a cell counts, so it's written last.
		for (const c of [...b].reverse()) {
			if (!c.ranges.length) continue;
			const same = a.filter((x) => x.key === c.key);
			const fresh = without(c.ranges, same.flatMap((x) => x.ranges));
			if (!fresh.length) continue;
			const name = same.find((x) => x.name)?.name ?? addCheck(file, c, i, a.filter((x) => x.name && meets(x.ranges, c.ranges)).map((x) => x.name));
			areas.push(...fresh.map((rect) => ({ rect, name })));
		}
		if (areas.length) out.set(i, areas);
	}
	return out;
}

const meets = (a: Rect[], b: Rect[]) => a.some((x) => b.some((y) => x.r1 <= y.r2 && x.r2 >= y.r1 && x.c1 <= y.c2 && x.c2 >= y.c1));

const split = (s: string) => s.split(",").map((x) => x.trim()).filter((x) => x !== "");

/** The items written out in the file's own check `name` ("a,b";"c"), or none. */
function ownItems(list: Element, name: string): string[] {
	const v = children(list).find((e) => attr(e, TABLE, "name") === name);
	const m = /cell-content-is-in-list\(\s*((?:"(?:[^"]|"")*"\s*;?\s*)+)\)$/.exec((v && attr(v, TABLE, "condition")) ?? "");
	return (m?.[1]!.match(/"(?:[^"]|"")*"/g) ?? []).map((s) => s.slice(1, -1).replace(/""/g, '"'));
}

/** A list's items, with those the file had as one item with a comma in it (`whole`) one again: Excel's form splits them. */
function joined(items: string[] | null, whole: string[][]): string[] | null {
	if (!items) return null;
	const out: string[] = [];
	for (let i = 0; i < items.length;) {
		const own = whole.flat().map((text) => ({ text, bits: split(text) })).filter((x) => x.bits.length && x.text.includes(",") && x.bits.every((b, k) => b === items[i + k])).sort((a, b) => b.bits.length - a.bits.length)[0];
		out.push(own?.text ?? items[i]!);
		i += own?.bits.length ?? 1;
	}
	return out;
}

/** What a check asks, as LibreOffice writes it: "cell-content-is-whole-number() and cell-content-is-between(1,10)". */
function checkCondition(c: Check, formula: (f: string) => string, whole: string[][]): string {
	if (c.type === "list") {
		const items = joined(listItems(c.f1), whole);
		if (items && !items.length) throw new OdsRuleError("an empty list");
		return `cell-content-is-in-list(${items ? items.map((s) => `"${s.replace(/"/g, '""')}"`).join(";") : formula(c.f1)})`;
	}
	if (c.type === "custom") return `is-true-formula(${formula(c.f1)})`;
	const kind = ({ whole: "cell-content-is-whole-number() and ", decimal: "cell-content-is-decimal-number() and ", date: "cell-content-is-date() and ", time: "cell-content-is-time() and ", textLength: "" } as Record<string, string>)[c.type];
	if (kind === undefined) throw new OdsRuleError("this kind of check");
	const what = c.type === "textLength" ? "cell-content-text-length" : "cell-content";
	if (c.operator === "between" || c.operator === "notBetween") return `${kind}${what}-is-${c.operator === "between" ? "" : "not-"}between(${formula(c.f1)},${formula(c.f2)})`;
	const op = OPERATORS[c.operator];
	if (!op) throw new OdsRuleError("this kind of check");
	return `${kind}${what}()${op}${formula(c.f1)}`;
}

const OPERATORS: Record<string, string> = { lessThan: "<", greaterThan: ">", lessThanOrEqual: "<=", greaterThanOrEqual: ">=", equal: "=", notEqual: "!=" };

/** The cell to write formulas for that are for `at` in the copy: that one, or one where they don't go round the sheet's edge. */
const homeOf = (formulas: string[], at: { row: number; col: number }) => settle(formulas, at, [at, { row: MAX_ROW / 2, col: at.col }, { row: at.row, col: MAX_COL / 2 }, { row: MAX_ROW / 2, col: MAX_COL / 2 }]);

/** Adds a check to the file as LibreOffice writes it, and returns its name. `had`: the file's checks its cells had. */
function addCheck(file: OdsRuleFile, c: Check, sheet: number, had: string[]): string {
	const { doc, body } = file, root = doc.documentElement;
	const t = prefixOf(root, "table", TABLE), x = prefixOf(root, "text", TEXT);
	const el = (local: string) => doc.createElementNS(TABLE, `${t}:${local}`);
	const set = (e: Element, local: string, value: string) => e.setAttributeNS(TABLE, `${t}:${local}`, value);
	let list = children(body).find((e) => e.namespaceURI === TABLE && e.localName === "content-validations");
	if (!list) {
		list = el("content-validations");
		body.insertBefore(list, children(body).find((e) => e.namespaceURI === TABLE && (e.localName === "label-ranges" || e.localName === "table")) ?? null);
	}
	const taken = new Set(children(list).map((e) => attr(e, TABLE, "name")));
	let n = 1;
	while (taken.has(`val${n}`)) n++;
	const v = el("content-validation"), at = originOf(c.ranges), o = homeOf([c.f1, c.f2], at), there = (f: string) => rebase(f, o.row - at.row, o.col - at.col);
	c = { ...c, f1: there(c.f1), f2: there(c.f2) };
	set(v, "name", `val${n}`);
	if (c.type !== "none") set(v, "condition", `of:${checkCondition(c, file.formula, had.map((n) => ownItems(list, n)))}`);
	set(v, "allow-empty-cell", String(c.blank));
	if (c.type === "list") set(v, "display-list", c.noArrow ? "no" : "unsorted");
	set(v, "base-cell-address", `${odfSheet(file.names[sheet]!)}.${indexToCol(o.col)}${o.row}`);
	const message = (local: string, title: string, text: string, shown: boolean, type?: string) => {
		const m = el(local);
		if (type) set(m, "message-type", type);
		if (title) set(m, "title", title);
		set(m, "display", String(shown));
		for (const line of text ? text.split(/\r\n|[\r\n]/) : []) {
			const p = doc.createElementNS(TEXT, `${x}:p`);
			p.appendChild(doc.createTextNode(line));
			m.appendChild(p);
		}
		v.appendChild(m);
	};
	message("help-message", c.promptTitle, c.prompt, c.prompted);
	message("error-message", c.errorTitle, c.error, c.shown, c.style);
	list.appendChild(v);
	return `val${n}`;
}

/** Takes the checks named in `names` out of the file when no cell has them any more. */
export function dropUnusedChecks(doc: Document, body: Element, names: Iterable<string>): void {
	const gone = new Set(names);
	for (const local of gone.size ? ["table-cell", "covered-table-cell"] : []) {
		for (const c of Array.from(doc.getElementsByTagNameNS(TABLE, local))) gone.delete(attr(c, TABLE, "content-validation-name") ?? "");
	}
	const list = children(body).find((e) => e.namespaceURI === TABLE && e.localName === "content-validations");
	if (!list || !gone.size) return;
	for (const v of children(list)) if (gone.has(attr(v, TABLE, "name") ?? "")) list.removeChild(v);
	if (!children(list).length) body.removeChild(list);
}

// ---------- conditional formatting ----------

type Look = Partial<CellStyle>;

/** A rule in the .xlsx copy, on its own. */
interface Rule { rule: CondRule; ranges: Rect[]; cells: string; look: Look; key: string; block: number }

function readRules(sheet: Sheet | undefined, wb: Workbook): Rule[] {
	const out: Rule[] = [];
	for (const [block, b] of (sheet?.conditions ?? []).entries()) {
		const o = originOf(b.ranges);
		for (const rule of b.rules) {
			// The half of a data bar Excel 2010 keeps apart, which has no place in the order.
			if (rule.priority === 1e9 && rule.type === "dataBar") continue;
			const look: Look = rule.look ?? (rule.dxf === undefined ? {} : wb.dxfs?.[rule.dxf]) ?? {};
			const { priority: _p, dxf: _d, look: _l, formulas, stopIfTrue: _s, operator, ...rest } = rule;
			// A rule that says its own comparison (text, blanks, dates) has its formula only for older readers.
			const own = rule.type === "cellIs" || rule.type === "expression" || (TEXT_RULES[rule.type] && rule.text === undefined);
			out.push({ rule, ranges: b.ranges, cells: b.ranges.map(rectText).join(" "), look, block, key: JSON.stringify([rule.type === "cellIs" ? operator : "", Object.entries(rest).sort(([a], [z]) => (a < z ? -1 : 1)), own ? formulas.map((f) => relative(f, o)) : [], lookKey(look)]) });
		}
	}
	return out.map((r, k) => ({ r, k })).sort((a, b) => a.r.rule.priority - b.r.rule.priority || a.k - b.k).map(({ r }) => r);
}

const lookKey = (l: Look) => JSON.stringify(Object.entries(l).filter(([, v]) => !!v).sort(([a], [z]) => (a < z ? -1 : 1)));

const TEXT_RULES: Record<string, string> = { containsText: "contains-text", notContainsText: "not-contains-text", beginsWith: "begins-with", endsWith: "ends-with" };
const PERIODS: Record<string, string> = { today: "today", yesterday: "yesterday", tomorrow: "tomorrow", last7Days: "last-7-days", thisWeek: "this-week", lastWeek: "last-week", nextWeek: "next-week", thisMonth: "this-month", lastMonth: "last-month", nextMonth: "next-month" };
/** The icon sets LibreOffice has: Excel's. */
const ICON_SETS = /^(?:3(?:Arrows(?:Gray)?|Flags|TrafficLights[12]|Signs|Symbols2?|Stars|Triangles|Smilies|ColorSmilies)|4(?:Arrows(?:Gray)?|RedToBlack|Rating|TrafficLights)|5(?:Arrows(?:Gray)?|Rating|Quarters|Boxes))$/;

/** What writing rules needs besides the file. */
export interface OdsRuleStyles {
	/** The cell styles the file's rules apply, with the copy's format for each. */
	styles: ReadonlyMap<string, number>;
	/** A style for a rule with the given look: `from` (a style's name) changed in `parts`, or a new one. */
	make: (from: string | null, parts: (keyof CellStyle)[], look: Look) => string;
	/** Whether a style holds only what a rule's window shows, so another rule can share it. */
	plain: (name: string) => boolean;
}

/** Writes the sheets' changed rules into the file. Returns whether any changed. */
export function changeOdsConditions(was: Workbook, now: Workbook, file: OdsRuleFile, styles: OdsRuleStyles): boolean {
	let changed = false;
	// Looks given a style in this save, which rules after it share.
	const made = new Map<string, string>();
	for (const [i, sheet] of now.sheets.entries()) {
		const a = readRules(was.sheets[i], was), b = readRules(sheet, now);
		const plan = (list: Rule[]) => JSON.stringify(list.map((r) => [r.key, r.cells]));
		if (plan(a) === plan(b)) continue;
		changed = true;
		writeRules(i, a, b);
	}
	return changed;

	function writeRules(i: number, a: Rule[], b: Rule[]): void {
		const { doc } = file, root = doc.documentElement, table = file.tables[i]!, sheet = file.names[i]!;
		const c = prefixOf(root, "calcext", CALCEXT);
		const el = (local: string) => doc.createElementNS(CALCEXT, `${c}:${local}`);
		const set = (e: Element, local: string, value: string) => e.setAttributeNS(CALCEXT, `${c}:${local}`, value);
		const list = children(table).find((x) => x.namespaceURI === CALCEXT && x.localName === "conditional-formats");
		const originals = new Map((list ? odsRules(list) : []).map((r) => [r.p, r.el]));

		// Which of the file's rules each one is: the same on the same cells, then the same on others, then one of its kind
		// on the same cells that was edited.
		const from = new Map<Rule, Rule>(), used = new Set<Rule>();
		for (const same of [(x: Rule, y: Rule) => x.key === y.key && x.cells === y.cells, (x: Rule, y: Rule) => x.key === y.key, (x: Rule, y: Rule) => x.cells === y.cells && x.rule.type === y.rule.type, (x: Rule, y: Rule) => x.cells === y.cells]) {
			for (const y of b) {
				if (from.has(y)) continue;
				const x = a.find((r) => !used.has(r) && same(r, y));
				if (x) { from.set(y, x); used.add(x); }
			}
		}
		const target = (ranges: Rect[]) => ranges.map((r) => { const s = odfSheet(sheet); return `${s}.${indexToCol(r.c1)}${r.r1}:${s}.${indexToCol(r.c2)}${r.r2}`; }).join(" ");
		interface Placed { el: Element; block: unknown; target: string; format?: Element }
		const placed: Placed[] = b.map((y) => {
			const x = from.get(y), old = x && originals.get(x.rule.priority);
			const same = !!x && !!old && x.key === y.key && x.cells === y.cells;
			const format = same ? old.parentNode as Element : undefined;
			return { el: same ? old.cloneNode(true) as Element : ruleElement(y, x, old), block: y.block, target: format ? attr(format, CALCEXT, "target-range-address")! : target(y.ranges), format };
		});
		// Rules Ingot can't read stay in the file, each after the one it followed.
		const known = new Set(a.map((r) => r.rule.priority)), mine = [...placed];
		let before: Placed | undefined;
		for (const [p, old] of originals) {
			if (known.has(p)) {
				const k = b.findIndex((y) => from.get(y)?.rule.priority === p);
				if (k >= 0) before = mine[k];
				continue;
			}
			const format = old.parentNode as Element;
			const sibling = placed.find((r) => r.format === format);
			const kept: Placed = { el: old.cloneNode(true) as Element, block: sibling?.block ?? format, target: attr(format, CALCEXT, "target-range-address") ?? "", format };
			placed.splice(before ? placed.indexOf(before) + 1 : 0, 0, kept);
			before = kept;
		}

		const fresh = el("conditional-formats");
		let last: Placed | undefined, group: Element | undefined;
		for (const r of placed) {
			if (!group || !last || last.block !== r.block || last.target !== r.target) {
				group = el("conditional-format");
				set(group, "target-range-address", r.target);
				fresh.appendChild(group);
			}
			group.appendChild(r.el);
			last = r;
		}
		if (list) table.replaceChild(fresh, list);
		else table.appendChild(fresh);
		if (!placed.length) table.removeChild(fresh);

		/** A rule as LibreOffice writes it. `x` and `old`: the rule of the file's it was, whose own settings stay. */
		function ruleElement(y: Rule, x: Rule | undefined, old: Element | undefined): Element {
			const { rule } = y, o = originOf(y.ranges);
			const start = (local: string): Element => {
				if (old?.localName !== local) return el(local);
				const e = old.cloneNode(true) as Element;
				while (e.firstChild) e.removeChild(e.firstChild);
				return e;
			};
			// A stop: a colour's, a bar's end or an icon's.
			const stop = (local: string, v: Cfvo, k: number, icons = false): Element => {
				const e = el(local), number = v.val !== undefined && v.val.trim() !== "" && Number.isFinite(Number(v.val));
				const type = STOPS[v.type] ?? "number", end = /min|max/.test(type);
				const had = old && children(old).filter((q) => q.localName === local)[k];
				set(e, "value", end ? "0" : type === "formula" || !number ? `=${file.formula((v.val ?? "0").replace(/^=/, ""))}` : v.val!);
				if (icons && !v.gte) set(e, "greater_equal", "false");
				// A bar's automatic end reads as its lowest or highest here, and stays automatic.
				const auto = had && end ? attr(had, CALCEXT, "type") : null;
				set(e, "type", auto === `auto-${type}` ? auto : end || type === "formula" || number ? type : "formula");
				return e;
			};
			if (rule.type === "colorScale" && rule.scale) {
				const e = start("color-scale");
				rule.scale.cfvo.forEach((v, k) => {
					const entry = stop("color-scale-entry", v, k);
					set(entry, "color", rule.scale!.colors[k] ?? "#ffffff");
					e.appendChild(entry);
				});
				return e;
			}
			if (rule.type === "dataBar" && rule.bar) {
				const e = start("data-bar"), bar = rule.bar;
				if (old?.localName !== "data-bar") for (const [k, v] of [["min-length", "10"], ["max-length", "90"], ["negative-color", "#ff0000"], ["axis-position", "none"], ["axis-color", "#000000"]] as const) set(e, k, v);
				set(e, "positive-color", bar.color);
				if (bar.showValue) e.removeAttributeNS(CALCEXT, "show-value");
				else set(e, "show-value", "false");
				bar.cfvo.forEach((v, k) => e.appendChild(stop("formatting-entry", v, k)));
				return e;
			}
			if (rule.type === "iconSet" && rule.icons) {
				const icons = rule.icons;
				if (icons.custom || !ICON_SETS.test(icons.set)) throw new OdsRuleError("a rule with icons picked one by one");
				if (icons.reverse) throw new OdsRuleError("a rule with its icons in reverse order");
				const e = start("icon-set");
				set(e, "icon-set-type", icons.set);
				e.removeAttributeNS(CALCEXT, "show-value");
				icons.cfvo.forEach((v, k) => {
					const entry = stop("formatting-entry", v, k, true);
					// LibreOffice looks for this on the first icon.
					if (!k && !icons.showValue) set(entry, "show-value", "false");
					e.appendChild(entry);
				});
				return e;
			}
			const style = styleOf(y, x, old);
			if (rule.type === "timePeriod" && rule.timePeriod && PERIODS[rule.timePeriod]) {
				const e = start("date-is");
				e.removeAttributeNS(CALCEXT, "apply-style-name");
				set(e, "style", style);
				set(e, "date", PERIODS[rule.timePeriod]!);
				return e;
			}
			const e = start("condition"), home = homeOf(rule.formulas, o), cell = `${indexToCol(home.col)}${home.row}`;
			set(e, "apply-style-name", style);
			set(e, "value", condition({ ...rule, formulas: rule.formulas.map((f) => rebase(f, home.row - o.row, home.col - o.col)) }, cell));
			set(e, "base-cell-address", `${odfSheet(sheet)}.${cell}`);
			return e;
		}

		/** The name of the cell style a rule applies. */
		function styleOf(y: Rule, x: Rule | undefined, old: Element | undefined): string {
			const own = old && (attr(old, CALCEXT, "apply-style-name") ?? attr(old, CALCEXT, "style")), look = lookKey(y.look);
			if (own && x && lookKey(x.look) === look) return own;
			// What the look changes: from the rule's own style, or from an ordinary cell.
			const before: Look = own && x ? x.look : {};
			const parts = ([...new Set([...Object.keys(before), ...Object.keys(y.look)])] as (keyof CellStyle)[]).filter((k) => JSON.stringify(before[k] ?? null) !== JSON.stringify(y.look[k] ?? null));
			if (parts.some((k) => !SHOWN.has(k))) throw new OdsRuleError("a rule with this format");
			const from = own && x && !styles.plain(own) ? own : null;
			if (!from) {
				const share = made.get(look) ?? [...styles.styles].find(([n, id]) => lookKey(was.dxfs?.[id] ?? {}) === look && styles.plain(n))?.[0];
				if (share) return share;
			}
			const name = from ? styles.make(from, parts, y.look) : styles.make(null, (Object.keys(y.look) as (keyof CellStyle)[]).filter((k) => SHOWN.has(k)), y.look);
			if (!from) made.set(look, name);
			return name;
		}

		/** What a rule asks, as LibreOffice writes it: ">1000", "contains-text("x")". */
		function condition(rule: CondRule, first: string): string {
			const f = (k: number) => file.formula((rule.formulas[k] ?? "0").replace(/^=/, ""));
			const text = TEXT_RULES[rule.type];
			if (text && rule.text !== undefined) return `${text}("${rule.text.replace(/"/g, '""')}")`;
			// Text that comes from a cell: the rule's own formula says the same.
			if (rule.type === "expression" || (text && rule.formulas.length)) return `formula-is(${f(0)})`;
			switch (rule.type) {
				case "cellIs": {
					if (rule.operator === "between" || rule.operator === "notBetween") return `${rule.operator === "between" ? "" : "not-"}between(${f(0)},${f(1)})`;
					const op = OPERATORS[rule.operator ?? ""];
					if (op) return `${op}${f(0)}`;
					break;
				}
				case "containsBlanks": return `formula-is(LEN(TRIM([.${first}]))=0)`;
				case "notContainsBlanks": return `formula-is(LEN(TRIM([.${first}]))>0)`;
				case "containsErrors": return "is-error";
				case "notContainsErrors": return "is-no-error";
				case "duplicateValues": return "duplicate";
				case "uniqueValues": return "unique";
				case "top10": return `${rule.bottom ? "bottom" : "top"}-${rule.percent ? "percent" : "elements"}(${rule.rank ?? 10})`;
				case "aboveAverage":
					if (rule.stdDev) throw new OdsRuleError("a rule for standard deviations above or below average");
					return `${rule.aboveAverage === false ? "below" : "above"}${rule.equalAverage ? "-equal" : ""}-average`;
			}
			throw new OdsRuleError("this kind of rule");
		}
	}
}

/** The parts of a look Ingot reads of a rule's style and can write into one. */
const SHOWN = new Set<string>(["bold", "italic", "underline", "strike", "color", "fill", "border"]);

const STOPS: Record<string, string> = { min: "minimum", max: "maximum", autoMin: "minimum", autoMax: "maximum", num: "number", percent: "percent", percentile: "percentile", formula: "formula" };
