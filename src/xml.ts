// The browser's XML parser, made strict: on a part that isn't well-formed XML, DOMParser returns a partial document with a
// <parsererror> in it rather than failing, and saving that back would lose what it dropped.

export function parseXml(xml: string): Document {
	const doc = new DOMParser().parseFromString(xml, "text/xml");
	if (doc.getElementsByTagName("parsererror").length) throw new Error("Part of the file isn't valid XML, so Ingot won't change it. Open and save it in Excel to repair it.");
	return doc;
}

export const serializeXml = (doc: Document): string => new XMLSerializer().serializeToString(doc);
