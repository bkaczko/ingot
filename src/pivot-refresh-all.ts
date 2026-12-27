// Excel's Refresh All: every pivot table, those whose data is in another workbook of the vault too, and those another
// program wrote for Excel to lay out when it opens the file.
import { cacheHasCalcItems } from "./pivot-items";
import { awayLinks, bringHome } from "./pivot-away";
import { changePivot, neverLaid, pivotFieldsAt } from "./pivot-change";
import { awayRows, refreshPivots } from "./pivot-refresh";
import type { RefreshReport } from "./pivot-refresh";
import { openPackage } from "./styles";
import type { ParseXml, Workbook } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

/** Another workbook a pivot table's data is in: read, or why it can't be. */
export type AwayBook = { name: string; book: Workbook } | { why: string };

/** Excel's Refresh All: `refreshPivots`, with the pivot tables on other workbooks' data refreshed from `books`, by the
 *  link to each, and the copy of the data in the file with them. */
export async function refreshAll(bytes: Uint8Array, books: Map<string, AwayBook>, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; report: RefreshReport }> {
	const away = new Map<string, string | null>(), reports: RefreshReport[] = [];
	for (const { cache: path, target } of await awayLinks(bytes, parseXml)) {
		const from = books.get(target), key = path.toLowerCase();
		if (!from) continue;
		if ("why" in from) { away.set(key, from.why); continue; }
		const pkg = await openPackage(bytes, parseXml), date1904 = /<(?:\w+:)?workbookPr\b[^>]*\bdate1904="(1|true)"/.test((await pkg.read(pkg.wbPath)) ?? "");
		const cache = parseXml((await pkg.read(path))!);
		if (cacheHasCalcItems(cache)) { away.set(key, "it has calculated items and its data is in another workbook"); continue; }
		const rows = awayRows(cache, from.book, date1904);
		if (typeof rows === "string") { away.set(key, `in ${from.name}, ${rows.replace(/\. Change its source in Excel$/, "").replace("in the workbook", "there")}`); continue; }
		const home = await bringHome(bytes, path, parseXml, serialize, rows);
		if (!home) continue;
		const r = await refreshPivots(home.bytes, parseXml, serialize, { cache: path });
		// Never half done: one that couldn't follow keeps the copy it was laid out from.
		if (r.report.skipped.length || r.report.newItems.length) { away.set(key, r.report.skipped[0]?.replace(/^.*?: /, "") ?? "its new items need rows or columns that Ingot can't add"); continue; }
		try {
			if (!home.same || r.report.changed || r.report.relaid.length) bytes = await home.back(r.bytes);
		} catch (e) {
			away.set(key, (e as Error).message);
			continue;
		}
		away.set(key, null);
		reports.push(r.report);
	}
	const laid: string[] = [], charts: string[] = [], cant: { sheet: string; why: string }[] = [];
	for (const { sheet, row, col, name } of await neverLaid(bytes, parseXml)) {
		try {
			const f = await pivotFieldsAt(bytes, sheet, row, col, parseXml, serialize);
			if (typeof f === "string") throw new Error(f.replace(/^Ingot can't change this pivot table's fields: |\. Change them in Excel\.$/g, ""));
			// With nothing to total it stays as it is, as it does in Excel.
			if (!f.spec.values.length) continue;
			const m = await changePivot(bytes, sheet, row, col, f.spec, parseXml, serialize);
			bytes = m.bytes;
			charts.push(...m.charts);
			laid.push(name);
		} catch (e) {
			// A broken file's own error says nothing: the refresh gives its reason.
			if (!(e instanceof TypeError)) cant.push({ sheet, why: `${name}: ${(e as Error).message}` });
		}
	}
	const rest = await refreshPivots(bytes, parseXml, serialize, { away });
	// Why one can't be laid out says more than that it has no lines.
	for (const { sheet, why } of cant) {
		const at = rest.report.skipped.indexOf(`${sheet}: its rows or columns can't be read`);
		rest.report.skipped.splice(at < 0 ? rest.report.skipped.length : at, at < 0 ? 0 : 1, why);
	}
	rest.report.relaid.push(...laid);
	rest.report.charts.push(...charts);
	for (const r of reports) {
		rest.report.tables += r.tables;
		rest.report.changed += r.changed;
		for (const k of ["newItems", "skipped", "refiltered", "relaid", "charts"] as const) (rest.report[k] as unknown[]).unshift(...r[k]);
	}
	return rest;
}
