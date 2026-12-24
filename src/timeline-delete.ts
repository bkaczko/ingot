// Deleting a timeline: the dates it picked are let go in its pivot tables first, which are refreshed, unless another
// timeline still shows them; then its shape and its parts go (drawings.ts).
import JSZip from "jszip";
import { deleteDrawing } from "./drawings";
import type { DrawingTarget } from "./drawings";
import { pickTimeline } from "./pivot-refresh";
import type { RefreshReport } from "./pivot-refresh";
import type { ParseXml } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";

const all = (el: Document | Element, name: string): Element[] => Array.from(el.getElementsByTagNameNS("*", name));

/** The file without the timeline at `target`, whose settings are in the timeline cache `cache`; `report` says which of its
 *  pivot tables couldn't be refreshed, when it was filtering any. */
export async function deleteTimeline(data: Uint8Array, target: DrawingTarget, cache: string, parseXml: ParseXml, serialize: SerializeXml): Promise<{ bytes: Uint8Array; report: RefreshReport | null }> {
	const zip = await JSZip.loadAsync(data);
	const docs = async (folder: RegExp) => Promise.all(Object.keys(zip.files).filter((n) => folder.test(n)).map(async (n) => parseXml((await zip.file(n)!.async("string")).replace(/^\uFEFF/, ""))));
	const shown = (await docs(/^xl\/timelines\/[^/]+\.xml$/i)).flatMap((d) => all(d, "timeline")).filter((t) => t.getAttribute("cache") === cache).length;
	const own = (await docs(/^xl\/timelineCaches\/[^/]+\.xml$/i)).find((d) => d.documentElement.getAttribute("name") === cache);
	const tables = own ? all(own, "pivotTable").length : 0;
	const filtering = own ? all(own, "state").some((s) => (s.getAttribute("filterType") ?? "unknown") !== "unknown") : false;
	let bytes = data, report: RefreshReport | null = null;
	if (shown <= 1 && tables && filtering) {
		try {
			({ bytes, report } = await pickTimeline(data, cache, null, null, parseXml, serialize));
		} catch (e) {
			// Its pivot tables, or its field in them, have gone since: there's nothing it still filters.
			if (!/pivot table/.test((e as Error).message)) throw e;
		}
	}
	return { bytes: await deleteDrawing(bytes, target, parseXml, serialize), report };
}
