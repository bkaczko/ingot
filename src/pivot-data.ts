// What GETPIVOTDATA reads: the values a pivot table shows, each with the field items and value field it shows them for.
// GETPIVOTDATA answers from the cells as they are, so it changes when the pivot table is refreshed.

import { NO_ITEM, carried } from "./pivot-layout";
import { unescapeText } from "./xlsx";

/** One pivot table's answers to GETPIVOTDATA, each the cell holding it. */
export interface PivotData {
	sheet: string;
	/** Where it sits, as "A3:C20": GETPIVOTDATA names it by any of its cells. */
	ref: string;
	/** Its value fields by name ("Sum of Score") and by the field they summarise ("Score"), lowercase, as each's name. */
	values: [string, string][];
	/** Its fields that can be asked about, lowercase. */
	fields: string[];
	/** pivotKey() of each value shown, and the cell showing it ("B9"). */
	cells: [string, string][];
}

/** How an answer is looked up: the value field, then each field and item, by field name. */
export function pivotKey(value: string, pairs: [string, string][]): string {
	return [value, ...pairs.map(([f, i]) => `${f}=${i}`).sort()].join("|").toLowerCase();
}

type El = Element;
const indexToCol = (n: number): string => (n > 26 ? indexToCol(Math.floor((n - 1) / 26)) : "") + String.fromCharCode(65 + ((n - 1) % 26));
const kids = (el: El | undefined, name: string): El[] => (el ? Array.from(el.childNodes).filter((n): n is El => n.nodeType === 1 && (n as El).localName === name) : []);
const kid = (el: El | undefined, name: string): El | undefined => kids(el, name)[0];
const num = (v: string | null, d = 0) => (v === null || v === "" ? d : Number(v));

/** An item of a cache field as GETPIVOTDATA's text would match it, or null for one Ingot can't match (a date). */
function itemText(el: El | undefined): string | null {
	if (!el) return null;
	const v = el.getAttribute("v");
	switch (el.localName) {
		case "s": case "e": return v === null ? null : unescapeText(v);
		// As IronCalc joins a number to text, so an item typed as a number finds it.
		case "n": return v === null ? null : String(Number(v));
		case "b": return v === "1" || v === "true" ? "TRUE" : "FALSE";
		case "m": return "(blank)";
		default: return null; // d (date)
	}
}

/**
 * A pivot table's answers, from its definition and its cache's. A field with items Ingot can't match (dates) can't be
 * asked about, and one whose layout can't be followed (an item list that doesn't match) has no answers: a formula that
 * asks keeps the value it has. null when it has no place or no values.
 */
export function pivotData(sheet: string, def: Document, cache: Document): PivotData | null {
	const root = def.documentElement;
	const loc = kid(root, "location");
	const ref = loc?.getAttribute("ref");
	const m = ref ? /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref) : null;
	if (!loc || !m) return null;
	const colIndex = (c: string) => [...c.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
	const top = Number(m[2]), left = colIndex(m[1]!);
	const dataRow = top + num(loc.getAttribute("firstDataRow")), dataCol = left + num(loc.getAttribute("firstDataCol"));

	const cacheFields = kids(kid(cache.documentElement, "cacheFields"), "cacheField");
	const names = cacheFields.map((f) => unescapeText(f.getAttribute("name") ?? ""));
	// Each cache field's items, by index: grouped fields name their groups instead.
	const shared = cacheFields.map((f) => {
		const group = kid(kid(f, "fieldGroup"), "groupItems");
		const list = group ?? kid(f, "sharedItems");
		return list ? Array.from(list.childNodes).filter((n): n is El => n.nodeType === 1) : [];
	});
	const pivotFields = kids(kid(root, "pivotFields"), "pivotField");
	// A pivot field's items (its `x`) as text.
	const items = pivotFields.map((pf, f) => kids(kid(pf, "items"), "item").map((it) => {
		const caption = it.getAttribute("n");
		if (caption) return unescapeText(caption);
		const x = it.getAttribute("x");
		return x === null ? null : itemText(shared[f]?.[Number(x)]);
	}));
	const dataFields = kids(kid(root, "dataFields"), "dataField").map((d) => ({ name: unescapeText(d.getAttribute("name") ?? ""), fld: num(d.getAttribute("fld")) }));
	if (!dataFields.length) return null;

	/** Fields with items that can't be matched. */
	const unasked = new Set<string>();
	const axis = (fieldsName: string, itemsName: string) => {
		const fields = kids(kid(root, fieldsName), "field").map((f) => num(f.getAttribute("x")));
		const lines: { pairs: [string, string][]; data: number }[] = [];
		const prev: number[] = [];
		const lineEls = kids(kid(root, itemsName), "i");
		for (const [n, i] of lineEls.entries()) {
			const t = i.getAttribute("t") ?? "data";
			const r = num(i.getAttribute("r"));
			const xs = kids(i, "x").map((x) => num(x.getAttribute("v")));
			const now = [...carried(prev, r), ...xs];
			prev.splice(0, prev.length, ...now);
			// A subtotal line covers the fields it names; a grand total none; a blank line nothing.
			const upto = t === "grand" ? 0 : t === "blank" ? -1 : now.length;
			// An outer item's own line, with inner fields under it, is empty when its subtotal is at the bottom or off.
			// (A collapsed item has no lines under it, and shows its total on its own line.)
			const deeper = num(lineEls[n + 1]?.getAttribute("r") ?? null) >= now.length;
			const heading = t === "data" && now.length < fields.length && deeper;
			const outer = heading ? pivotFields[fields[now.length - 1]!] : undefined;
			// The values themselves (-2) as an outer row or column have no subtotals: their heading line is always empty.
			const emptyHeading = heading && (now.length <= fields.indexOf(-2) + 1 || (!!outer && (outer.getAttribute("subtotalTop") === "0" || outer.getAttribute("defaultSubtotal") === "0")));
			if (upto < 0 || emptyHeading) { lines.push({ pairs: [], data: -1 }); continue; }
			let data = num(i.getAttribute("i"));
			const pairs: [string, string][] = [];
			for (let k = 0; k < upto; k++) {
				const f = fields[k];
				if (f === undefined) break;
				if (now[k] === NO_ITEM) continue;
				if (f === -2) { data = now[k]!; continue; } // the values themselves, when they're a row or column
				const text = items[f]?.[now[k]!];
				if (text === undefined) return null;
				if (text === null) { unasked.add(names[f]!.toLowerCase()); data = -1; break; }
				pairs.push([names[f]!, text]);
			}
			lines.push({ pairs, data });
		}
		// Fields without any lines: its filters left nothing to read.
		return lines.length || fields.length ? lines : [{ pairs: [] as [string, string][], data: 0 }];
	};
	const rows = axis("rowFields", "rowItems"), cols = axis("colFields", "colItems");
	if (!rows || !cols) return { sheet, ref: ref!, values: [], fields: [], cells: [] };

	const cells: [string, string][] = [];
	rows.forEach((r, ri) => cols.forEach((c, ci) => {
		if (r.data < 0 || c.data < 0) return;
		const data = dataFields[Math.max(r.data, c.data)] ?? dataFields[0]!;
		const ref = `${indexToCol(dataCol + ci)}${dataRow + ri}`;
		for (const v of [data.name, names[data.fld] ?? ""]) if (v) cells.push([pivotKey(v, [...r.pairs, ...c.pairs]), ref]);
	}));
	const values = dataFields.flatMap((d) => [[d.name.toLowerCase(), d.name], [(names[d.fld] ?? "").toLowerCase(), d.name]] as [string, string][]).filter(([k]) => k);
	const fields = [...new Set([...kids(kid(root, "rowFields"), "field"), ...kids(kid(root, "colFields"), "field")].map((f) => num(f.getAttribute("x"))).filter((x) => x >= 0).map((x) => names[x]!.toLowerCase()))].filter((f) => !unasked.has(f));
	// The same value under two names (a value field named as its source field) keeps the first.
	const seen = new Set<string>();
	return { sheet, ref: ref!, values, fields, cells: cells.filter(([k]) => !seen.has(k) && !!seen.add(k)) };
}
