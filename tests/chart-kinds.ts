// A test workbook with Excel 2016's newer chart kinds (treemap, sunburst, box and whisker) on the Budget sheet, and a
// chart sheet between Budget and Net Worth, made from tests/fixtures/openpyxl-budget.xlsx.
import JSZip from "jszip";

const CX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** The newer kinds, each with the cell its chart is placed at. */
export const NEWER_KINDS = [
	{ layout: "treemap", row: 19 },
	{ layout: "sunburst", row: 39 },
	{ layout: "boxWhisker", row: 59 },
] as const;

/** A chart of the Budget sheet's categories (A2:A4) by January's amounts (B2:B4). */
function chartEx(layout: string): string {
	const dims = layout === "boxWhisker"
		? `<cx:numDim type="val"><cx:f>_xlchart.v1.2</cx:f></cx:numDim>`
		: `<cx:strDim type="cat"><cx:f>_xlchart.v1.0</cx:f></cx:strDim><cx:numDim type="size"><cx:f>_xlchart.v1.2</cx:f></cx:numDim>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:cx="${CX}">`
		+ `<cx:chartData><cx:data id="0">${dims}</cx:data></cx:chartData><cx:chart><cx:plotArea><cx:plotAreaRegion>`
		+ `<cx:series layoutId="${layout}" uniqueId="{3C7D3A44-1B5E-4F0A-9D2C-0000000000AA}"><cx:tx><cx:txData><cx:f>_xlchart.v1.1</cx:f><cx:v>Jan</cx:v></cx:txData></cx:tx><cx:dataId val="0"/></cx:series>`
		+ `</cx:plotAreaRegion>${layout === "boxWhisker" ? `<cx:axis id="0"><cx:catScaling/></cx:axis><cx:axis id="1"><cx:valScaling/></cx:axis>` : ""}</cx:plotArea></cx:chart></cx:chartSpace>`;
}

/** Row the surface chart (a classic chart, of January and February by category) is placed at. */
export const SURFACE_ROW = 79;

export const C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";

/** A surface chart of literal values, one row per series, for edge cases. */
export function surfaceLiteral(o: { rows: (number | null)[][]; cats?: string[]; valAx?: string; bandFmts?: string; tag?: string; fmt?: string; wireframe?: boolean }): string {
	const tag = o.tag ?? "surfaceChart";
	const cats = o.cats ?? o.rows[0]!.map((_, k) => `C${k + 1}`);
	const lit = (vals: (number | null)[]) => `<c:numLit><c:formatCode>${o.fmt ?? "General"}</c:formatCode><c:ptCount val="${vals.length}"/>${vals.map((v, k) => (v === null ? "" : `<c:pt idx="${k}"><c:v>${v}</c:v></c:pt>`)).join("")}</c:numLit>`;
	const ser = o.rows.map((vals, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>S${i + 1}</c:v></c:tx>`
		+ `<c:cat><c:strLit><c:ptCount val="${cats.length}"/>${cats.map((c, k) => `<c:pt idx="${k}"><c:v>${c}</c:v></c:pt>`).join("")}</c:strLit></c:cat><c:val>${lit(vals)}</c:val></c:ser>`).join("");
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${C_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}">`
		+ `<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:${tag}><c:wireframe val="${o.wireframe ? 1 : 0}"/>${ser}<c:bandFmts>${o.bandFmts ?? ""}</c:bandFmts>`
		+ `<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:${tag}>`
		+ `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>`
		+ `<c:valAx><c:axId val="2"/>${o.valAx ?? `<c:scaling><c:orientation val="minMax"/></c:scaling>`}<c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
		+ `<c:serAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>`
		+ `</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}
function surfaceChart(): string {
	const ser = (i: number, col: string) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Budget!$${col}$1</c:f></c:strRef></c:tx>`
		+ `<c:cat><c:strRef><c:f>Budget!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Budget!$${col}$2:$${col}$4</c:f></c:numRef></c:val></c:ser>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${C_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}">`
		+ `<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/><c:surfaceChart><c:wireframe val="0"/>${ser(0, "B")}${ser(1, "C")}<c:bandFmts/>`
		+ `<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:surfaceChart>`
		+ `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="2"/></c:catAx>`
		+ `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="1"/><c:majorUnit val="500"/></c:valAx>`
		+ `<c:serAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="2"/></c:serAx>`
		+ `</c:plotArea><c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

/** A classic 3-D chart of the Budget sheet's January and February amounts by category: `kind` is bar, line, area, pie
 *  or surface, and `extra` goes first in its chart group (barDir, grouping and the like). */
export function solidChart(kind: string, extra = "", view = `<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="0"/></c:view3D>`): string {
	const ser = (i: number, col: string) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:strRef><c:f>Budget!$${col}$1</c:f></c:strRef></c:tx>`
		+ `<c:cat><c:strRef><c:f>Budget!$A$2:$A$4</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>Budget!$${col}$2:$${col}$4</c:f></c:numRef></c:val></c:ser>`;
	const pie = kind === "pie";
	const axes = pie ? "" : `<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/>`;
	const axisParts = pie ? "" : `<c:catAx><c:axId val="1"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling/><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx><c:serAx><c:axId val="3"/><c:scaling/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="${C_NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${view}<c:plotArea>`
		+ `<c:${kind}3DChart>${extra}${ser(0, "B")}${pie ? "" : ser(1, "C")}${axes}</c:${kind}3DChart>${axisParts}</c:plotArea><c:legend><c:legendPos val="r"/></c:legend></c:chart></c:chartSpace>`;
}

function anchor(row: number, rid: string, id: number): string {
	return `<oneCellAnchor><from><col>6</col><colOff>0</colOff><row>${row}</row><rowOff>0</rowOff></from><ext cx="4000000" cy="3000000" />`
		+ `<graphicFrame><nvGraphicFramePr><cNvPr id="${id}" name="Chart ${id}" /><cNvGraphicFramePr /></nvGraphicFramePr><xfrm /><a:graphic>`
		+ `<a:graphicData uri="${CX}"><cx:chart xmlns:cx="${CX}" r:id="${rid}" /></a:graphicData></a:graphic></graphicFrame><clientData /></oneCellAnchor>`;
}

export async function chartKindsBook(fixture: Uint8Array, surface = surfaceChart()): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(fixture);
	const text = (path: string) => zip.file(path)!.async("string");
	let types = await text("[Content_Types].xml");
	let drawing = await text("xl/drawings/drawing1.xml");
	let drawingRels = await text("xl/drawings/_rels/drawing1.xml.rels");
	NEWER_KINDS.forEach(({ layout, row }, i) => {
		const n = i + 1, rid = `rIdCx${n}`;
		zip.file(`xl/charts/chartEx${n}.xml`, chartEx(layout));
		types = types.replace("</Types>", `<Override PartName="/xl/charts/chartEx${n}.xml" ContentType="application/vnd.ms-office.chartex+xml" /></Types>`);
		drawing = drawing.replace("</wsDr>", `${anchor(row, rid, 10 + n)}</wsDr>`);
		drawingRels = drawingRels.replace("</Relationships>", `<Relationship Type="http://schemas.microsoft.com/office/2014/relationships/chartEx" Target="/xl/charts/chartEx${n}.xml" Id="${rid}" /></Relationships>`);
	});
	// A surface chart, which Ingot draws seen from above.
	zip.file("xl/charts/chart3.xml", surface);
	types = types.replace("</Types>", `<Override PartName="/xl/charts/chart3.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml" /></Types>`);
	drawing = drawing.replace("</wsDr>", `${anchor(SURFACE_ROW, "rIdSurface", 20).replace(/<a:graphicData uri="[^"]*"><cx:chart xmlns:cx="[^"]*" r:id="rIdSurface" \/>/, `<a:graphicData uri="${C_NS}"><c:chart xmlns:c="${C_NS}" r:id="rIdSurface" />`)}</wsDr>`);
	drawingRels = drawingRels.replace("</Relationships>", `<Relationship Type="${REL}/chart" Target="/xl/charts/chart3.xml" Id="rIdSurface" /></Relationships>`);
	zip.file("xl/drawings/drawing1.xml", drawing);
	zip.file("xl/drawings/_rels/drawing1.xml.rels", drawingRels);

	// The chart sheet: its own copy of the bar chart, drawn across the whole sheet.
	zip.file("xl/charts/chart2.xml", await text("xl/charts/chart1.xml"));
	zip.file("xl/chartsheets/sheet3.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><chartsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheetPr/><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`);
	zip.file("xl/chartsheets/_rels/sheet3.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/drawing" Target="../drawings/drawing2.xml"/></Relationships>`);
	zip.file("xl/drawings/drawing2.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9308969" cy="6078325"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="${REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`);
	zip.file("xl/drawings/_rels/drawing2.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/chart" Target="../charts/chart2.xml"/></Relationships>`);
	types = types.replace("</Types>", `<Override PartName="/xl/chartsheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml" /><Override PartName="/xl/drawings/drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml" /><Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml" /></Types>`);
	zip.file("[Content_Types].xml", types);
	let wbRels = await text("xl/_rels/workbook.xml.rels");
	wbRels = wbRels.replace("</Relationships>", `<Relationship Type="${REL}/chartsheet" Target="/xl/chartsheets/sheet3.xml" Id="rIdCs" /></Relationships>`);
	zip.file("xl/_rels/workbook.xml.rels", wbRels);
	let wb = await text("xl/workbook.xml");
	wb = wb.replace('<sheet name="Net Worth"', '<sheet name="Chart1" sheetId="3" state="visible" r:id="rIdCs" /><sheet name="Net Worth"')
		.replace("<definedNames />", "<definedNames><definedName name=\"_xlchart.v1.0\" hidden=\"1\">Budget!$A$2:$A$4</definedName><definedName name=\"_xlchart.v1.1\" hidden=\"1\">Budget!$B$1</definedName><definedName name=\"_xlchart.v1.2\" hidden=\"1\">Budget!$B$2:$B$4</definedName></definedNames>");
	zip.file("xl/workbook.xml", wb);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Spending by department, team and item: three levels of labels, as a treemap or sunburst charts them. */
export const TREE_ROWS: [string, string, string, number][] = [
	["HR", "Salary", "Recruiters", 50000], ["HR", "Salary", "Managers", 70000], ["HR", "Training", "Workshops", 15000],
	["IT", "Hardware", "Laptops", 40000], ["IT", "Software", "Licenses", 30000], ["Sales", "Travel", "Flights", 25000], ["Sales", "Travel", "Hotels", 20000],
];

/** A treemap or sunburst of TREE_ROWS, from the chart's own copy of the cells, with `extra` after its name. */
export function treeChartEx(layout: "treemap" | "sunburst", extra = ""): string {
	const lvl = (k: number) => `<cx:lvl ptCount="${TREE_ROWS.length}">${TREE_ROWS.map((r, i) => `<cx:pt idx="${i}">${r[k]}</cx:pt>`).join("")}</cx:lvl>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:cx="${CX}">`
		+ `<cx:chartData><cx:data id="0"><cx:strDim type="cat">${lvl(2)}${lvl(1)}${lvl(0)}</cx:strDim><cx:numDim type="size">${lvl(3).replace("<cx:lvl ", '<cx:lvl formatCode="General" ')}</cx:numDim></cx:data></cx:chartData>`
		+ `<cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="${layout}" uniqueId="{3C7D3A44-1B5E-4F0A-9D2C-0000000000BB}"><cx:tx><cx:txData><cx:v>Spend</cx:v></cx:txData></cx:tx>${extra}`
		+ `<cx:dataLabels pos="ctr"><cx:visibility seriesName="0" categoryName="1" value="0"/></cx:dataLabels><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart></cx:chartSpace>`;
}

/** A filled map of three countries, as Excel lays one out, with `series` and `chart` parts of its own. */
export function mapChartEx(o: { series?: string; layout?: string; legend?: string; cache?: string } = {}): string {
	const pts = (xs: (string | number)[]) => `<cx:lvl ptCount="${xs.length}">${xs.map((x, i) => `<cx:pt idx="${i}">${x}</cx:pt>`).join("")}</cx:lvl>`;
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cx:chartSpace xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL}" xmlns:cx="${CX}">`
		+ `<cx:chartData><cx:data id="0"><cx:strDim type="cat">${pts(["France", "Germany", "Spain"])}</cx:strDim><cx:numDim type="colorVal">${pts([10, 30, 20]).replace("<cx:lvl ", '<cx:lvl formatCode="General" ')}</cx:numDim>`
		+ `<cx:strDim type="entityId">${pts(["E0", "E1", "E2"])}</cx:strDim></cx:data></cx:chartData>`
		+ `<cx:chart><cx:title pos="t" align="ctr" overlay="0"><cx:tx><cx:txData><cx:v>Sales</cx:v></cx:txData></cx:tx></cx:title><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="regionMap" uniqueId="{3C7D3A44-1B5E-4F0A-9D2C-0000000000CC}"><cx:tx><cx:txData><cx:v>Sales</cx:v></cx:txData></cx:tx>${o.series ?? ""}<cx:dataId val="0"/>`
		+ `<cx:layoutPr>${o.layout ?? ""}<cx:geography cultureLanguage="en-US" cultureRegion="US" attribution="Powered by Bing">${o.cache ?? ""}</cx:geography></cx:layoutPr></cx:series></cx:plotAreaRegion></cx:plotArea>${o.legend ?? ""}</cx:chart></cx:chartSpace>`;
}

/** A book with one of its newer charts (chartEx1, the treemap) made another. */
export async function withChartEx(book: Uint8Array, xml: string, part = "xl/charts/chartEx1.xml"): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(book);
	zip.file(part, xml);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/** Bing's point compression of [longitude, latitude] points, written from its published description. */
export function encodeRing(points: number[][]): string {
	const SAFE = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_-";
	let x = 0, y = 0, out = "";
	for (const [lon, lat] of points) {
		const nx = Math.round(lon! * 1e5), ny = Math.round(lat! * 1e5);
		const dx = nx - x, dy = ny - y;
		x = nx;
		y = ny;
		const a = dx < 0 ? -2 * dx - 1 : 2 * dx, b = dy < 0 ? -2 * dy - 1 : 2 * dy;
		let n = ((a + b) * (a + b + 1)) / 2 + b;
		do {
			const digit = n % 32;
			n = Math.floor(n / 32);
			out += SAFE[digit + (n ? 32 : 0)];
		} while (n);
	}
	return out;
}

/** A map's saved outlines for its places E0, E1 and E2: three squares side by side. */
export function mapCache(): string {
	const square = (x: number) => [[x, 0], [x + 1, 0], [x + 1, 1], [x, 1], [x, 0]];
	return `<cx:geoCache provider="{E9337A44-BEBE-4D9F-B70C-5C5E7DAFC167}"><cx:clear><cx:geoDataEntityQueryResults>`
		+ ["France", "Germany", "Spain"].map((name, i) => `<cx:geoDataEntityQueryResult><cx:geoData entityId="E${i}" entityName="${name}" east="${i * 2 + 1}" west="${i * 2}" north="1" south="0"><cx:geoPolygons><cx:geoPolygon polygonId="1" numPoints="5" pcaRings="1,${encodeRing(square(i * 2))}"/></cx:geoPolygons></cx:geoData></cx:geoDataEntityQueryResult>`).join("")
		+ `</cx:geoDataEntityQueryResults></cx:clear></cx:geoCache>`;
}
