// Changing a chart to or from one of Excel's newer kinds (waterfall, funnel, histogram, Pareto, box and whisker,
// treemap, sunburst). Those are a different kind of part (chartex) from the older charts, so the chart is made again
// of the new kind from the same cells and title, in the same place, as Excel's Change Chart Type does.
import JSZip from "jszip";
import type { ParseXml, Workbook } from "./xlsx";
import { relsPath, resolveTarget } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import {
	AnyKind, CX, ChartEditError, NewerKind, WORKBOOK_PART, blockOf, carryLook, chartExRefs, chartFacts, chartNames, editChartXml, isNewerKind,
	setChartExData, setNames, setTitle,
} from "./chart-edit";
import { blankChart, scatterXml } from "./chart-insert";

const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types";
const REL_CHART = `${NS_REL}/chart`;
const REL_CHARTEX = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
const REL_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
const REL_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const CT_CHARTEX = "application/vnd.ms-office.chartex+xml";
const CT_STYLE = "application/vnd.ms-office.chartstyle+xml";
const CT_COLORS = "application/vnd.ms-office.chartcolorstyle+xml";

/** A newer chart's kind, from its series' layout; null for a map or one Ingot doesn't know. */
export function newerKindOf(doc: Document): NewerKind | null {
	const series = Array.from(doc.getElementsByTagNameNS(CX, "series"));
	const layouts = series.map((s) => s.getAttribute("layoutId") ?? "");
	if (layouts.includes("paretoLine")) return "pareto";
	const main = layouts[0];
	if (main === "clusteredColumn") return doc.getElementsByTagNameNS(CX, "binning").length || doc.getElementsByTagNameNS(CX, "aggregation").length ? "histogram" : null;
	return main === "waterfall" || main === "funnel" || main === "boxWhisker" || main === "treemap" || main === "sunburst" ? main : null;
}

const uid = () => `{${crypto.randomUUID().toUpperCase()}}`;
const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");

/** A newer chart of `kind` with one series and no cells yet, as Excel starts one; the cells are set after. */
function newerTemplate(kind: NewerKind, title: string): string {
	const layout = kind === "histogram" || kind === "pareto" ? "clusteredColumn" : kind;
	const size = kind === "treemap" || kind === "sunburst";
	const pr = kind === "histogram" || kind === "pareto" ? `<cx:layoutPr><cx:binning intervalClosed="r"/></cx:layoutPr>`
		: kind === "boxWhisker" ? `<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="1"/><cx:statistics quartileMethod="exclusive"/></cx:layoutPr>`
		: kind === "treemap" ? `<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>`
		: kind === "waterfall" ? `<cx:layoutPr><cx:subtotals/></cx:layoutPr>` : "";
	const labels = size || kind === "waterfall" || kind === "funnel" ? `<cx:dataLabels pos="${size ? "inEnd" : "outEnd"}"><cx:visibility seriesName="0" categoryName="${size ? 1 : 0}" value="${size ? 0 : 1}"/></cx:dataLabels>` : "";
	const series = `<cx:series layoutId="${layout}" uniqueId="${uid()}"><cx:tx><cx:txData><cx:f></cx:f><cx:v></cx:v></cx:txData></cx:tx>${labels}<cx:dataId val="0"/>${pr}${kind === "pareto" ? `<cx:axisId val="1"/>` : ""}</cx:series>`
		+ (kind === "pareto" ? `<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="${uid()}"><cx:axisId val="2"/></cx:series>` : "");
	const axes = size ? "" : kind === "funnel" ? `<cx:axis id="0"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>`
		: `<cx:axis id="0"><cx:catScaling gapWidth="${kind === "histogram" || kind === "pareto" ? 0 : 0.5}"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>`
			+ (kind === "pareto" ? `<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>` : "");
	const titleXml = title ? `<cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>${esc(title)}</cx:v></cx:txData></cx:tx><cx:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>${esc(title)}</a:t></a:r></a:p></cx:txPr></cx:title>` : "";
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cx:chartSpace xmlns:a="${NS_A}" xmlns:r="${NS_REL}" xmlns:cx="${CX}"><cx:chartData><cx:data id="0"><cx:strDim type="cat"><cx:f></cx:f></cx:strDim><cx:numDim type="${size ? "size" : "val"}"><cx:f></cx:f></cx:numDim></cx:data></cx:chartData><cx:chart>${titleXml}<cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion>${axes}</cx:plotArea><cx:legend pos="t" align="ctr" overlay="0"/></cx:chart></cx:chartSpace>`;
}

/** Excel's style and colour parts for a newer chart: it drops one without them. Its defaults (style 410): each point in
 *  the theme's next colour, grey axes, gridlines and text. */
const STYLE_XML = (() => {
	const text = (lum = "65000", off = "35000") => `<cs:fontRef idx="minor"><a:schemeClr val="tx1"><a:lumMod val="${lum}"/><a:lumOff val="${off}"/></a:schemeClr></cs:fontRef>`;
	const refs = (font = text(), fill = `<cs:fillRef idx="0"/>`) => `<cs:lnRef idx="0"/>${fill}<cs:effectRef idx="0"/>${font}`;
	const line = (lum: string, off: string, w = "9525") => `<cs:spPr><a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="${lum}"/><a:lumOff val="${off}"/></a:schemeClr></a:solidFill><a:round/></a:ln></cs:spPr>`;
	const auto = `<cs:fillRef idx="0"><cs:styleClr val="auto"/></cs:fillRef>`;
	const parts: Record<string, string> = {
		axisTitle: `${refs()}<cs:defRPr sz="1330" b="0" kern="1200"/>`,
		categoryAxis: `${refs()}${line("25000", "75000")}<cs:defRPr sz="1197" kern="1200"/>`,
		chartArea: `<cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="tx1"><a:lumMod val="15000"/><a:lumOff val="85000"/></a:schemeClr></a:solidFill><a:round/></a:ln></cs:spPr><cs:defRPr sz="1330" kern="1200"/>`,
		dataLabel: `${refs(text("75000", "25000"))}<cs:defRPr sz="1197" kern="1200"/>`,
		dataPoint: `<cs:lnRef idx="0"/>${auto}<cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></cs:spPr>`,
		dataPoint3D: `<cs:lnRef idx="0"/>${auto}<cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></cs:spPr>`,
		dataPointLine: `<cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln></cs:spPr>`,
		dataPointMarker: `<cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef>${auto}<cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></cs:spPr>`,
		dataPointWireframe: `<cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="9525" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:round/></a:ln></cs:spPr>`,
		dataTable: `${refs()}${line("15000", "85000")}<cs:defRPr sz="1197" kern="1200"/>`,
		downBar: `<cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="dk1"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr></a:solidFill></cs:spPr>`,
		dropLine: `${refs()}${line("35000", "65000")}`,
		errorBar: `${refs()}${line("65000", "35000")}`,
		floor: refs(),
		gridlineMajor: `${refs()}${line("15000", "85000")}`,
		gridlineMinor: `${refs()}${line("5000", "95000")}`,
		hiLoLine: `${refs()}${line("75000", "25000")}`,
		leaderLine: `${refs()}${line("35000", "65000")}`,
		legend: `${refs()}<cs:defRPr sz="1197" kern="1200"/>`,
		plotArea: refs(),
		plotArea3D: refs(),
		seriesAxis: `${refs()}<cs:defRPr sz="1197" kern="1200"/>`,
		seriesLine: `${refs()}${line("35000", "65000")}`,
		title: `${refs()}<cs:defRPr sz="1862" b="0" kern="1200" spc="0" baseline="0"/>`,
		trendline: `<cs:lnRef idx="0"><cs:styleClr val="auto"/></cs:lnRef><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:ln w="19050" cap="rnd"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="sysDash"/></a:ln></cs:spPr>`,
		trendlineLabel: `${refs()}<cs:defRPr sz="1197" kern="1200"/>`,
		upBar: `<cs:lnRef idx="0"/><cs:fillRef idx="0"/><cs:effectRef idx="0"/><cs:fontRef idx="minor"><a:schemeClr val="tx1"/></cs:fontRef><cs:spPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></cs:spPr>`,
		valueAxis: `${refs()}<cs:defRPr sz="1197" kern="1200"/>`,
		wall: refs(),
	};
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="${NS_A}" id="410">${Object.entries(parts).map(([k, v]) => `<cs:${k}>${v}</cs:${k}>`).join("")}</cs:chartStyle>`;
})();
const COLORS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="${NS_A}" meth="cycle" id="10">${[1, 2, 3, 4, 5, 6].map((i) => `<a:schemeClr val="accent${i}"/>`).join("")}<cs:variation/></cs:colorStyle>`;

const findIn = (zip: JSZip, path: string) => Object.keys(zip.files).find((n) => n.replace(/\\/g, "/").replace(/^\//, "").toLowerCase() === path.toLowerCase());
const free = (zip: JSZip, stem: string, ext: string) => { for (let n = 1; ; n++) if (!findIn(zip, `${stem}${n}${ext}`)) return `${stem}${n}${ext}`; };
const relTarget = (from: string, to: string) => {
	const a = from.split("/").slice(0, -1), b = to.split("/");
	let i = 0;
	while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
	return [...Array<string>(a.length - i).fill(".."), ...b.slice(i)].join("/");
};

/**
 * The file with the chart in `part` made again as `kind`, from `data` (or the cells it charts now) with `title` (or
 * its own). Returns the new file and the new chart's part.
 */
export async function remakeChart(bytes: Uint8Array, part: string, kind: AnyKind, wb: Workbook, parseXml: ParseXml, serialize: SerializeXml, opts: { data?: string; title?: string } = {}): Promise<{ bytes: Uint8Array; part: string }> {
	const zip = await JSZip.loadAsync(bytes);
	const oldName = findIn(zip, part);
	if (!oldName) throw new ChartEditError("The chart isn't in the file anymore.");
	const oldPath = oldName.replace(/^\//, "");
	const oldXml = (await zip.file(oldName)!.async("string")).replace(/^\uFEFF/, "");
	const oldDoc = parseXml(oldXml);
	const wasNewer = oldDoc.documentElement.namespaceURI === CX;
	if (wasNewer && Array.from(oldDoc.getElementsByTagNameNS(CX, "series")).some((s) => s.getAttribute("layoutId") === "regionMap")) {
		throw new ChartEditError("A map's kind can't be changed in Ingot: Excel finds its places online.");
	}
	const names = await chartNames(zip, parseXml);
	const facts = chartFacts(oldXml, parseXml);
	const data = opts.data ?? (wasNewer ? blockOf(chartExRefs(oldDoc).map((f) => names.get(f.toLowerCase())?.textContent?.trim() ?? f)) : facts.data);
	if (!data) throw new ChartEditError("This chart's cells aren't one block. Type the cells to chart in Data to change its kind.");
	const title = opts.title ?? facts.title;

	// The new part.
	let newPath: string, newXml: string;
	const wbName = findIn(zip, WORKBOOK_PART);
	if (isNewerKind(kind)) {
		const doc = parseXml(newerTemplate(kind, title));
		// Names other charts use stay theirs; the old chart's names go with it.
		const shared = new Set<string>();
		for (const other of Object.keys(zip.files).filter((n) => n !== oldName && /chartex\d*\.xml$/i.test(n))) {
			for (const f of chartExRefs(parseXml(await zip.file(other)!.async("string")))) shared.add(f.toLowerCase());
		}
		const set = setChartExData(doc, data, wb, names, shared);
		// A series without a name keeps none.
		for (const tx of Array.from(doc.getElementsByTagNameNS(CX, "tx"))) if ((tx.parentNode as Element | null)?.localName === "series" && !tx.getElementsByTagNameNS(CX, "f")[0]?.textContent) tx.parentNode?.removeChild(tx);
		if (!wbName) throw new ChartEditError("The workbook's part is missing.");
		zip.file(wbName, setNames(await zip.file(wbName)!.async("string"), set, parseXml, serialize));
		newPath = free(zip, "xl/charts/chartEx", ".xml");
		newXml = serialize(doc);
		const stylePath = free(zip, "xl/charts/style", ".xml");
		zip.file(stylePath, STYLE_XML);
		const colorsPath = free(zip, "xl/charts/colors", ".xml");
		zip.file(colorsPath, COLORS_XML);
		zip.file(relsPath(newPath), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG_REL}"><Relationship Id="rId1" Type="${REL_STYLE}" Target="${relTarget(newPath, stylePath)}"/><Relationship Id="rId2" Type="${REL_COLORS}" Target="${relTarget(newPath, colorsPath)}"/></Relationships>`);
		await contentTypes(zip, parseXml, serialize, [[newPath, CT_CHARTEX], [stylePath, CT_STYLE], [colorsPath, CT_COLORS]], []);
	} else {
		// A classic chart made again keeps its series running the way they did.
		const doc = scatterXml(editChartXml(blankChart(title, kind === "scatter"), kind === "scatter" ? { data } : { data, kind }, wb, parseXml, serialize, wasNewer ? undefined : oldXml), kind, parseXml, serialize);
		newPath = free(zip, "xl/charts/chart", ".xml");
		const fixed = parseXml(doc);
		if (title) setTitle(fixed, title);
		// Its colours, labels, legend and axes stay, between the older kinds.
		if (!wasNewer) carryLook(oldDoc, fixed);
		newXml = serialize(fixed);
		await contentTypes(zip, parseXml, serialize, [[newPath, CT_CHART]], []);
	}
	zip.file(newPath, newXml);

	// The drawing: the same place, pointed at the new part.
	let drawingPath: string | null = null, rid: string | null = null;
	for (const relsName of Object.keys(zip.files).filter((n) => /^xl\/drawings\/_rels\/[^/]+\.rels$/i.test(n))) {
		const from = relsName.replace(/_rels\/([^/]+)\.rels$/i, "$1");
		const rels = parseXml(await zip.file(relsName)!.async("string"));
		const rel = Array.from(rels.getElementsByTagNameNS("*", "Relationship")).find((r) => resolveTarget(from, (r.getAttribute("Target") ?? "").replace(/\\/g, "/")).toLowerCase() === oldPath.toLowerCase());
		if (!rel) continue;
		rel.setAttribute("Type", isNewerKind(kind) ? REL_CHARTEX : REL_CHART);
		rel.setAttribute("Target", relTarget(from, newPath));
		zip.file(relsName, serialize(rels));
		drawingPath = from;
		rid = rel.getAttribute("Id");
		break;
	}
	if (!drawingPath || !rid) throw new ChartEditError("Ingot couldn't find where this chart is placed.");
	const dname = findIn(zip, drawingPath)!;
	zip.file(dname, placeAs(await zip.file(dname)!.async("string"), rid, isNewerKind(kind), parseXml, serialize));

	// The old part, its own parts (style, colours, embedded data) and its names go.
	const oldRels = findIn(zip, relsPath(oldPath));
	const gone = [oldPath];
	if (oldRels) {
		for (const r of Array.from(parseXml(await zip.file(oldRels)!.async("string")).getElementsByTagNameNS("*", "Relationship"))) {
			if (r.getAttribute("TargetMode") === "External") continue;
			const t = resolveTarget(oldPath, (r.getAttribute("Target") ?? "").replace(/\\/g, "/"));
			if (/\/(style|colors)\d*\.xml$/i.test(t)) gone.push(t);
		}
		zip.remove(oldRels);
	}
	for (const g of gone) { const n = findIn(zip, g); if (n) zip.remove(n); }
	await contentTypes(zip, parseXml, serialize, [], gone);
	if (wasNewer && wbName) {
		const still = new Set<string>();
		for (const other of Object.keys(zip.files).filter((n) => /chartex\d*\.xml$/i.test(n))) for (const f of chartExRefs(parseXml(await zip.file(other)!.async("string")))) still.add(f.toLowerCase());
		const old = new Set(chartExRefs(oldDoc).map((f) => f.toLowerCase()).filter((f) => /^_xlchart\./.test(f) && !still.has(f)));
		if (old.size) {
			const wbDoc = parseXml(await zip.file(wbName)!.async("string"));
			for (const d of Array.from(wbDoc.getElementsByTagNameNS("*", "definedName"))) if (old.has((d.getAttribute("name") ?? "").toLowerCase())) d.parentNode?.removeChild(d);
			zip.file(wbName, serialize(wbDoc));
		}
	}
	return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), part: newPath };
}

/** The drawing with the frame that shows relationship `rid` made the kind a newer or older chart needs. */
function placeAs(xml: string, rid: string, newer: boolean, parseXml: ParseXml, serialize: SerializeXml): string {
	const doc = parseXml(xml);
	const chartEl = Array.from(doc.getElementsByTagNameNS("*", "chart")).find((c) => (c.getAttributeNS(NS_REL, "id") ?? c.getAttribute("r:id")) === rid && (c.namespaceURI === NS_C || c.namespaceURI === CX));
	const frame = chartEl?.parentNode?.parentNode?.parentNode as Element | undefined;
	if (!chartEl || !frame || frame.localName !== "graphicFrame") throw new ChartEditError("Ingot couldn't find where this chart is placed.");
	const XDR = frame.namespaceURI!;
	const label = Array.from(frame.getElementsByTagNameNS("*", "cNvPr"))[0];
	const id = label?.getAttribute("id") ?? "2", name = label?.getAttribute("name") ?? "Chart";
	// What wraps the frame now: an mc:AlternateContent (a newer chart) or nothing.
	const choice = frame.parentNode as Element;
	const holder = choice.localName === "Choice" ? choice.parentNode as Element : frame;
	const anchor = holder.parentNode as Element;
	// In a group, a frame's own xfrm places it, which a new frame doesn't know.
	if (anchor.localName === "grpSp") throw new ChartEditError("This chart is grouped with other shapes. Change its kind in Excel.");
	const frameXml = (ns: string, tag: string) => `<xdr:graphicFrame xmlns:xdr="${XDR}" xmlns:a="${NS_A}" macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${esc(name)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${ns}"><${tag}:chart xmlns:${tag}="${ns}" xmlns:r="${NS_REL}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
	const made = newer
		? `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">${frameXml(CX, "cx")}</mc:Choice><mc:Fallback><xdr:sp xmlns:xdr="${XDR}" xmlns:a="${NS_A}" macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${esc(name)}"/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>This chart isn't available in your version of Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`
		: frameXml(NS_C, "c");
	const el = doc.importNode(parseXml(made).documentElement, true);
	// The chart's name, alt text and link stay as they were.
	const put = Array.from(el.getElementsByTagNameNS(XDR, "cNvPr"))[0];
	if (label && put) put.parentNode!.replaceChild(label.cloneNode(true), put);
	anchor.replaceChild(el, holder);
	return serialize(doc);
}

/** Lists new parts' types, and drops gone parts', in [Content_Types].xml. */
async function contentTypes(zip: JSZip, parseXml: ParseXml, serialize: SerializeXml, add: [string, string][], remove: string[]): Promise<void> {
	const name = findIn(zip, "[Content_Types].xml");
	if (!name) return;
	const doc = parseXml(await zip.file(name)!.async("string"));
	const overrides = () => Array.from(doc.getElementsByTagNameNS("*", "Override"));
	for (const r of remove) for (const o of overrides()) if (o.getAttribute("PartName")?.toLowerCase() === `/${r}`.toLowerCase()) o.parentNode?.removeChild(o);
	// Some apps list each list of links by name, which leaves out the one a new part brings.
	if (add.length && !Array.from(doc.getElementsByTagNameNS("*", "Default")).some((d) => d.getAttribute("Extension")?.toLowerCase() === "rels")) {
		const d = doc.createElementNS(NS_CT, "Default");
		d.setAttribute("Extension", "rels");
		d.setAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml");
		doc.documentElement.insertBefore(d, doc.documentElement.firstChild);
	}
	for (const [path, type] of add) {
		if (overrides().some((o) => o.getAttribute("PartName")?.toLowerCase() === `/${path}`.toLowerCase())) continue;
		const o = doc.createElementNS(NS_CT, "Override");
		o.setAttribute("PartName", `/${path}`);
		o.setAttribute("ContentType", type);
		doc.documentElement.appendChild(o);
	}
	zip.file(name, serialize(doc));
}
