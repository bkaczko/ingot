// Insert › Chart: a new chart of the cells picked, placed beside them on the sheet, as Excel makes one (its default look:
// the theme's colours, gridlines, a legend), so Excel and Ingot then draw and change it like any other.
import type { ParseXml, Workbook } from "./xlsx";
import { parseA1, relsPath, resolveTarget } from "./xlsx";
import type { SerializeXml } from "./xlsx-write";
import { insertInOrder, openPackage, save } from "./styles";
import { SHEET_ORDER, addContentType, addRel, freePath, relativeTarget } from "./comments";
import { ChartEditError, editChartXml, markersOnly } from "./chart-edit";
import type { AnyKind } from "./chart-edit";
import { isNewerKind } from "./chart-edit";
import { remakeChart } from "./chart-kind";
import { transitionally } from "./strict";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const REL_DRAWING = `${NS_REL}/drawing`, REL_CHART = `${NS_REL}/chart`;
const CT_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml";
const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

/** Excel's new chart: 8 columns by 15 rows of the default size (5 by 3 inches). */
const SPAN = { cols: 8, rows: 15 };

/** A scatter chart's plot and its two value axes, X along the bottom, as Excel's Insert › Scatter makes them. */
const SCATTER_PLOT = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/><c:axId val="500000001"/><c:axId val="500000002"/></c:scatterChart><c:valAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx><c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;

/** A column chart (or a scatter chart) with no series yet, as Excel starts one; the data and kind are then set as Edit
 *  chart sets them. */
export function blankChart(title: string, scatter = false): string {
	const tx = title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:r><a:t>${title.replace(/&/g, "&amp;").replace(/</g, "&lt;")}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>` : `<c:autoTitleDeleted val="1"/>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_REL}"><c:roundedCorners val="0"/><c:chart>${tx}<c:plotArea><c:layout/>${scatter ? SCATTER_PLOT : `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/><c:gapWidth val="219"/><c:overlap val="-27"/><c:axId val="500000001"/><c:axId val="500000002"/></c:barChart><c:catAx><c:axId val="500000001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000002"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx><c:valAx><c:axId val="500000002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="500000001"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`}</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/><c:pageSetup/></c:printSettings></c:chartSpace>`;
}

/** The anchor that places a chart over the cells from (col, row), 0-based, SPAN in size. */
function anchorXml(id: number, name: string, rid: string, col: number, row: number): string {
	return `<xdr:twoCellAnchor xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"><xdr:from><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${col + SPAN.cols}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row + SPAN.rows}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_REL}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`;
}

export interface InsertedChart { bytes: Uint8Array; part: string }

/** A new scatter chart's series drawn as Excel draws them: markers, no lines. Other kinds as they are. */
export function scatterXml(xml: string, kind: AnyKind, parseXml: ParseXml, serialize: SerializeXml): string {
	if (kind !== "scatter") return xml;
	const doc = parseXml(xml);
	markersOnly(doc);
	return serialize(doc);
}

/**
 * The file with a new chart of `range` ("Sheet1!A1:C5", headings included) on `sheetName`, of `kind`, placed two
 * columns right of the cells it charts, level with their top.
 */
export async function insertChart(data: Uint8Array, sheetName: string, range: string, kind: AnyKind, title: string, wb: Workbook, parseXml: ParseXml, serialize: SerializeXml): Promise<InsertedChart> {
	const pkg = await openPackage(data, parseXml);
	if (pkg.strict) {
		// Made as in any workbook, then written in the Strict form (strict.ts).
		let part = "";
		const bytes = await transitionally(data, async (plain) => {
			const made = await insertChart(plain, sheetName, range, kind, title, wb, parseXml, serialize);
			part = made.part;
			return made.bytes;
		});
		return { bytes, part };
	}
	// The chart itself, made first so cells it can't chart are refused before anything changes.
	// One of the newer kinds is made as a column chart first, then made again as that kind.
	if (isNewerKind(kind)) {
		const made = await insertChart(data, sheetName, range, "column", title, wb, parseXml, serialize);
		return remakeChart(made.bytes, made.part, kind, wb, parseXml, serialize, { data: range, title });
	}
	const chartXml = scatterXml(editChartXml(blankChart(title, kind === "scatter"), kind === "scatter" ? { data: range } : { data: range, kind }, wb, parseXml, serialize), kind, parseXml, serialize);
	if (!/<(?:\w+:)?ser\b/.test(chartXml)) throw new ChartEditError("Pick cells with numbers to chart.");
	const chartPath = freePath(pkg, "xl/charts/chart", ".xml");

	const sheetZip = await pkg.sheetPath(sheetName);
	const sheetPart = sheetZip.replace(/\\/g, "/").replace(/^\//, "");
	const sheetRelsName = relsPath(sheetPart);
	const sheetRels = parseXml((await pkg.read(sheetRelsName)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);
	const sheetDoc = parseXml((await pkg.read(sheetZip))!);
	const root = sheetDoc.documentElement;
	const drawingEl = Array.from(root.childNodes).find((n): n is Element => n.nodeType === 1 && (n as Element).localName === "drawing");
	const drawingId = drawingEl?.getAttributeNS(NS_REL, "id") ?? drawingEl?.getAttribute("r:id");
	const drawingRel = Array.from(sheetRels.getElementsByTagNameNS("*", "Relationship")).find((r) => r.getAttribute("Id") === drawingId && r.getAttribute("Type") === REL_DRAWING);
	const drawingPath = drawingRel ? resolveTarget(sheetPart, (drawingRel.getAttribute("Target") ?? "").replace(/\\/g, "/")) : freePath(pkg, "xl/drawings/drawing", ".xml");
	const drawingDoc = parseXml((drawingRel ? await pkg.read(drawingPath) : null) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${NS_XDR}" xmlns:a="${NS_A}"/>`);
	const drawingRelsName = relsPath(drawingPath);
	const drawingRels = parseXml((await pkg.read(drawingRelsName)) ?? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_PKG_REL}"/>`);

	// Placed beside the cells it charts.
	const bang = range.lastIndexOf("!");
	const [a, b] = range.slice(bang + 1).replace(/\$/g, "").split(":");
	const start = parseA1(a ?? ""), end = parseA1(b ?? a ?? "");
	if (!start || !end) throw new ChartEditError("Pick the cells to chart.");
	const col = Math.max(start.col, end.col) + 1, row = Math.min(start.row, end.row) - 1;

	const rid = addRel(drawingRels, REL_CHART, relativeTarget(drawingPath, chartPath));
	const ids = Array.from(drawingDoc.getElementsByTagNameNS("*", "cNvPr")).map((e) => Number(e.getAttribute("id")) || 0);
	const id = Math.max(1, ...ids) + 1;
	const anchor = parseXml(anchorXml(id, `Chart ${id - 1}`, rid, col, row)).documentElement;
	drawingDoc.documentElement.appendChild(drawingDoc.importNode(anchor, true));

	pkg.zip.file(chartPath, chartXml);
	pkg.zip.file(pkg.find(drawingPath) ?? drawingPath, serialize(drawingDoc));
	pkg.zip.file(pkg.find(drawingRelsName) ?? drawingRelsName, serialize(drawingRels));
	await addContentType(pkg, parseXml, serialize, chartPath, CT_CHART);
	if (!drawingRel) {
		const newId = addRel(sheetRels, REL_DRAWING, relativeTarget(sheetPart, drawingPath));
		for (const old of drawingEl ? [drawingEl] : []) root.removeChild(old);
		const el = sheetDoc.createElementNS(NS_MAIN, "drawing");
		el.setAttributeNS(NS_REL, "r:id", newId);
		insertInOrder(root, el, SHEET_ORDER);
		pkg.zip.file(sheetZip, serialize(sheetDoc));
		pkg.zip.file(pkg.find(sheetRelsName) ?? sheetRelsName, serialize(sheetRels));
		await addContentType(pkg, parseXml, serialize, drawingPath, CT_DRAWING);
	}
	return { bytes: await save(pkg.zip), part: chartPath };
}
