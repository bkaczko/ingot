// Formatting only some of a range's rows: with a filter on, Excel leaves the rows it hides as they are.
import { type FormatChange, type Rect, applyFormat, openPackage, save } from "./styles";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

type Runs = { r1: number; r2: number }[];

/** Each row element of a sheet by its number, which a file may leave out. */
function rowsOf(doc: Document): Map<number, Element> {
	const out = new Map<number, Element>();
	let n = 0;
	for (const el of Array.from(doc.getElementsByTagNameNS("*", "row"))) out.set((n = Number(el.getAttribute("r")) || n + 1), el);
	return out;
}

/** Formats the rows of `rect` in `runs`, leaving the rows between them as they were. */
export async function formatRows(before: Uint8Array, sheet: string, rect: Rect, runs: Runs, change: FormatChange, parseXml: ParseXml, serialize: SerializeXml): Promise<Uint8Array> {
	if (!runs.length) return before;
	// A few runs each on their own, so that an outline goes round each as Excel draws it.
	if (runs.length <= 8) {
		let out = before;
		for (const run of runs) out = await applyFormat(out, sheet, { ...rect, ...run }, change, parseXml, serialize);
		return out;
	}
	// Many would each read the whole sheet: it's formatted in one go, then the rows between are put back. Their formats
	// still mean the same, as new ones are only ever added after those there are.
	const after = await applyFormat(before, sheet, { ...rect, r1: runs[0]!.r1, r2: runs.at(-1)!.r2 }, change, parseXml, serialize);
	const was = await openPackage(before, parseXml), now = await openPackage(after, parseXml);
	const read = async (pkg: typeof was, path: string) => parseXml((await pkg.zip.file(path)!.async("string")).replace(/^\uFEFF/, ""));
	const path = await now.sheetPath(sheet);
	const doc = await read(now, path);
	const old = rowsOf(await read(was, await was.sheetPath(sheet))), rows = rowsOf(doc);
	runs.slice(1).forEach((run, i) => {
		for (let r = runs[i]!.r2 + 1; r < run.r1; r++) {
			const el = rows.get(r), had = old.get(r);
			if (!el) continue;
			if (had) {
				const copy = doc.importNode(had, true);
				copy.setAttribute("r", String(r));
				el.parentNode!.replaceChild(copy, el);
			} else el.parentNode!.removeChild(el);
		}
	});
	now.zip.file(path, serialize(doc));
	return save(now.zip);
}
