// The browser's XML parser, made strict: on a part that isn't well-formed XML, DOMParser returns a partial document with a
// <parsererror> in it rather than failing, and saving that back would lose what it dropped.

export function parseXml(xml: string): Document {
	const doc = new DOMParser().parseFromString(xml, "text/xml");
	if (doc.getElementsByTagName("parsererror").length) throw new Error("Part of the file isn't valid XML, so Ingot won't change it. Open and save it in Excel to repair it.");
	return doc;
}

export const serializeXml = (doc: Document): string => new XMLSerializer().serializeToString(doc);

const VML_PREFIX: Record<string, string> = {
	"urn:schemas-microsoft-com:vml": "v",
	"urn:schemas-microsoft-com:office:office": "o",
	"urn:schemas-microsoft-com:office:excel": "x",
};

/** A legacy (VML) drawing with its namespaces under Excel's usual prefixes (v, o, x), which Ingot's note code reads and
 *  writes. Some apps save the same namespaces under other names (openpyxl: ns0, ns1, ns2); left alone, a note box Ingot
 *  adds would use prefixes the drawing never declares, and Excel would repair the file. */
export function standardVmlPrefixes(xml: string): string {
	const rename = new Map<string, string>();
	const declared = new Map<string, string>();
	for (const m of xml.matchAll(/xmlns:([\w.-]+)\s*=\s*["']([^"']*)["']/g)) declared.set(m[1]!, m[2]!);
	for (const [prefix, uri] of declared) {
		const to = VML_PREFIX[uri];
		if (!to || prefix === to) continue;
		const taken = declared.get(to);
		if (taken !== undefined && taken !== uri) return xml;
		rename.set(prefix, to);
	}
	if (!rename.size) return xml;
	const kept = new Set<string>();
	return xml.replace(/<[^<>!?][^<>]*>/g, (tag) => tag
		.replace(/\sxmlns:([\w.-]+)\s*=\s*(["'])([^"']*)\2/g, (all, p: string, _q, uri: string) => {
			const to = rename.get(p) ?? (VML_PREFIX[uri] === p ? p : null);
			if (to === null) return all;
			if (kept.has(`${tag}\u0000${to}`)) return "";
			kept.add(`${tag}\u0000${to}`);
			return ` xmlns:${to}="${uri}"`;
		})
		.replace(/(^<\/?|\s)([\w.-]+):(?=[\w.-]+[\s=/>])/g, (all, pre: string, p: string) => rename.has(p) ? `${pre}${rename.get(p)}:` : all));
}
