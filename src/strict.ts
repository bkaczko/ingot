// A workbook saved as "Strict Open XML" (ISO 29500 Strict) names its parts in other namespaces and writes some numbers
// as percentages ("75%" where the usual form has 75000). Chart changes are made on the usual (Transitional) form of
// the file, and every part they change or add is then written back in the Strict form; the rest stay byte for byte.
import JSZip from "jszip";

const NS: [string, string][] = [
	["http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main"],
	["http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships"],
	["http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"],
	["http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main"],
	["http://schemas.openxmlformats.org/drawingml/2006/chart", "http://purl.oclc.org/ooxml/drawingml/chart"],
	["http://schemas.openxmlformats.org/drawingml/2006/chartDrawing", "http://purl.oclc.org/ooxml/drawingml/chartDrawing"],
	["http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes", "http://purl.oclc.org/ooxml/officeDocument/sharedTypes"],
];

/** Chart settings a Strict file may write as "150%" (read either way), and DrawingML's in thousandths (lumMod 75000 is "75%"). */
const PERCENT = new Set(["gapWidth", "overlap", "holeSize", "secondPieSize", "bubbleScale", "lblOffset", "hPercent", "depthPercent", "gapDepth"]);
const THOUSANDTHS = new Set(["alpha", "alphaMod", "alphaOff", "lumMod", "lumOff", "tint", "shade", "sat", "satMod", "satOff", "hue", "hueMod", "hueOff", "lum",
	"red", "redMod", "redOff", "green", "greenMod", "greenOff", "blue", "blueMod", "blueOff"]);

/** Whether `local` holds a percentage in `name`, and in thousandths in the usual form. */
function percentage(local: string, name: string): "percent" | "thousandths" | null {
	if (name === "val" && PERCENT.has(local)) return "percent";
	if ((name === "val" && THOUSANDTHS.has(local)) || (name === "pos" && local === "gs")) return "thousandths";
	return null;
}

const NUMBERS = /<(\w+:)?(\w+)((?:\s[^>]*?)?\s)(val|pos)="([^"]*)"/g;

/** A part in the usual form, as Strict Open XML writes it. */
export function toStrict(xml: string, drawing: boolean): string {
	for (const [from, to] of NS) xml = xml.split(`"${from}"`).join(`"${to}"`).split(`"${from}/`).join(`"${to}/`);
	// VML isn't part of Strict: Excel keeps its relationship's usual name, and repairs a file that doesn't.
	xml = xml.split(`"${NS[1]![1]}/vmlDrawing"`).join(`"${NS[1]![0]}/vmlDrawing"`);
	// Likewise a drawing's link to one of the newer charts.
	xml = xml.replace(/<[^>]*\/office\/drawing\/2014\/chartex"[^>]*>/g, (tag) => tag.split(`"${NS[1]![1]}"`).join(`"${NS[1]![0]}"`));
	if (!drawing) return xml;
	return xml.replace(NUMBERS, (whole, prefix: string | undefined, local: string, between: string, name: string, v: string) => {
		const kind = percentage(local, name);
		// Excel writes a chart's gap and overlap as plain numbers even in Strict files, and repairs a file that has "150%".
		if (kind !== "thousandths" || !/^-?\d+(?:\.\d+)?$/.test(v)) return whole;
		return `<${prefix ?? ""}${local}${between}${name}="${String(Number(v) / 1000)}%"`;
	});
}

/** A Strict part in the usual form. */
export function fromStrict(xml: string, drawing: boolean): string {
	for (const [to, from] of NS) xml = xml.split(`"${from}"`).join(`"${to}"`).split(`"${from}/`).join(`"${to}/`);
	if (!drawing) return xml;
	return xml.replace(NUMBERS, (whole, prefix: string | undefined, local: string, between: string, name: string, v: string) => {
		const kind = percentage(local, name);
		const m = /^(-?\d+(?:\.\d+)?)%$/.exec(v);
		if (!kind || !m) return whole;
		return `<${prefix ?? ""}${local}${between}${name}="${kind === "percent" ? m[1] : String(Math.round(Number(m[1]) * 1000))}"`;
	});
}

/** Whether a package's workbook is Strict Open XML. */
export async function isStrict(data: Uint8Array): Promise<boolean> {
	const zip = await JSZip.loadAsync(data);
	const wb = Object.keys(zip.files).find((n) => /^xl\/workbook\d*\.xml$/i.test(n.replace(/^\//, "")));
	return !!wb && /purl\.oclc\.org\/ooxml/.test(await zip.file(wb)!.async("string"));
}

// Excel's newer charts (funnel, treemap…) and their colours and style are Microsoft's own parts, in the usual names even
// in a Strict file: Excel repairs one written otherwise.
const isXml = (name: string) => /^\/?xl\/.*\.(?:xml|rels|vml)$/i.test(name) && !/\/charts\/(?:chartEx|colors|style)\d*\.xml$/i.test(name);
const isDrawing = (name: string) => /^\/?xl\/(?:charts|drawings)\//i.test(name);

/**
 * Runs `change` on the usual form of a Strict workbook and gives back the result in the Strict form: the parts it
 * changed or added are converted back, and the ones it left alone are the file's own, as they were.
 */
export async function transitionally(data: Uint8Array, change: (plain: Uint8Array) => Promise<Uint8Array>): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(data);
	const own = new Map<string, string>(), plain = new Map<string, string>();
	for (const name of Object.keys(zip.files).filter((n) => !zip.files[n]!.dir && isXml(n))) {
		const text = await zip.file(name)!.async("string");
		const usual = fromStrict(text, isDrawing(name));
		own.set(name, text);
		plain.set(name, usual);
		zip.file(name, usual);
	}
	const changed = await JSZip.loadAsync(await change(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })));
	for (const name of Object.keys(changed.files).filter((n) => !changed.files[n]!.dir && isXml(n))) {
		const text = await changed.file(name)!.async("string");
		changed.file(name, plain.get(name) === text ? own.get(name)! : toStrict(text, isDrawing(name)));
	}
	return changed.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
