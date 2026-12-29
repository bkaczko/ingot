// Saves changes to an .ods file. Ingot edits every workbook as .xlsx (ods.ts turns an .ods file into one), so a save
// compares the edited copy with the file as it was read and writes each difference into the file's own XML: cell values
// and formulas, cell formats, column widths and row heights. Everything else in the file stays exactly as it was.

import JSZip from "jszip";
import { Cell, DefinedName, ParseXml, Sheet, Workbook, indexToCol, parseA1, readWorkbook, styleIndex } from "./xlsx";
import { BorderLine, CellStyle, RichRun } from "./styles";
import { odsChartObjects, odsCopy, sheetNames } from "./ods";
import type { OdsGrid, OdsLinks } from "./ods";
import { OdsDrawingError, changeOdsDrawings, copyDrawings, declareDrawing, listFiles, sheetFrames } from "./ods-drawings";
import { CheckArea, OdsRuleError, changeOdsChecks, changeOdsConditions, dropUnusedChecks, sheetParts } from "./ods-rules";
import { MAX_COL, MAX_ROW, mapRefs, rebase, settle, shiftSpan } from "./refs";
import type { Shift } from "./refs";
import { anchorLine, anchorSheet, mapBrackets, moveOdfFormula, shiftAnchor, shiftList, shiftOdfFormula, shiftRange } from "./ods-shift";
import { isDateFormat } from "./format";
import { copyName } from "./sheet-copy";
import { OdsSheetChange, OdsSheetError, changeOdsSheets, chartToCopy, copyOdsSheet, homeValidations } from "./ods-sheets";
import { odsFilterProblem, writeOdsFilter } from "./ods-filter";
import { ODS_COL_CM, ODS_ROW_CM, OdsChartChange, OdsChartError, changeOdsChart, endCell, newCharts, odfChart, odsChartChange } from "./ods-chart";

const TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
const OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0";
const TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const STYLE = "urn:oasis:names:tc:opendocument:xmlns:style:1.0";
const FO = "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0";
const NUMBER = "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0";
const CALCEXT = "urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0";
const OF = "urn:oasis:names:tc:opendocument:xmlns:of:1.2";
const DC = "http://purl.org/dc/elements/1.1/";
const CONFIG = "urn:oasis:names:tc:opendocument:xmlns:config:1.0";
const OOO = "http://openoffice.org/2004/office";
const XMLNS = "http://www.w3.org/2000/xmlns/";
const LOEXT = "urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0";
const XLINK = "http://www.w3.org/1999/xlink";
const DRAW = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";
const SVG = "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0";
const TABLEOOO = "http://openoffice.org/2009/table";
const PREFIXES: [string, string][] = [["table", TABLE], ["office", OFFICE], ["text", TEXT], ["style", STYLE], ["fo", FO], ["number", NUMBER], ["of", OF], ["dc", DC], ["loext", LOEXT], ["xlink", XLINK]];

/** A change Ingot can't save in an .ods file. */
export class OdsSaveError extends Error {}

const refuse = (what: string): never => {
	throw new OdsSaveError(`Ingot can't save ${what} in an .ods file. Convert it to .xlsx (in the file's menu) for that.`);
};

const children = (el: Element): Element[] => Array.from(el.childNodes).filter((n): n is Element => n.nodeType === 1);
const attr = (el: Element, ns: string, name: string): string | null => el.getAttributeNS(ns, name) || null;
/** A repeat count: a whole number, at least 1. */
const count = (value: string | null): number => Math.max(1, Math.floor(Number(value ?? "1")) || 1);

/** The .ods file `original` with the changes made to its .xlsx copy (`edited`, which began as odsToXlsx(original)). */
export async function saveOds(original: Uint8Array, edited: Uint8Array, parseXml: ParseXml, serialize: (doc: Document) => string, shift?: Shift): Promise<Uint8Array> {
	// Characters XML can't hold (Word's line break in a table cell, say) would leave a file nothing opens.
	const written = serialize;
	// eslint-disable-next-line no-control-regex -- these are the characters taken out
	serialize = (d) => written(d).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]/g, "");
	const zip = await JSZip.loadAsync(original);
	const content = await zip.file("content.xml")?.async("string");
	if (!content) throw new OdsSaveError("The file is damaged: it has no content.xml.");
	const doc = parseXml(content.replace(/^\uFEFF/, ""));
	const stylesXml = await zip.file("styles.xml")?.async("string");
	const stylesDoc = stylesXml ? parseXml(stylesXml.replace(/^\uFEFF/, "")) : null;
	let now = await readWorkbook(edited, parseXml);
	let was: Workbook;
	// The .xlsx copy of the file as it stands, before Ingot's changes.
	let base: Uint8Array;
	// What each part of that copy came from in the file.
	let links: OdsLinks;
	// The .ods file that copy was made from.
	let baseOds = original;
	if (shift) {
		// Rows or columns inserted or deleted: the file's own move first, then what's left to save is compared with it.
		const tablesNow = sheetTables(doc);
		const names = sheetNames(tablesNow.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`));
		const k = names.findIndex((n) => n.toLowerCase() === shift.sheet.toLowerCase());
		if (k < 0) throw new OdsSaveError(`No sheet named "${shift.sheet}".`);
		const charts = await chartDocs(zip, doc, parseXml);
		shiftOds(doc, stylesDoc, [...charts.values()], tablesNow[k]!, { ...shift, sheet: attr(tablesNow[k]!, TABLE, "name") ?? names[k]! });
		zip.file("content.xml", serialize(doc));
		if (stylesDoc) zip.file("styles.xml", serialize(stylesDoc));
		for (const [path, d] of charts) zip.file(path, serialize(d));
		baseOds = await zip.generateAsync({ type: "uint8array" });
		({ xlsx: base, links } = await odsCopy(baseOds, parseXml));
		was = await readWorkbook(base, parseXml);
	} else {
		({ xlsx: base, links } = await odsCopy(original, parseXml));
		was = await readWorkbook(base, parseXml);
	}

	// Sheets added, renamed, deleted, moved, hidden or shown: the file's own change first, as for rows above.
	const steps = sheetSteps(was, now);
	// A new sheet named as a copy of the one before it (Duplicate) that has something in it is that sheet's copy.
	const add = steps?.length === 1 && steps[0]!.kind === "add" ? steps[0] : undefined, source = add?.kind === "add" ? now.sheets[add.at - 1] : undefined;
	if (steps && add?.kind === "add" && source && add.name === copyName(source.name, was.sheets.map((s) => s.name))) {
		const s = now.sheets[add.at]!;
		const some = s.cells.size || s.blank?.size || s.widths?.size || s.heights?.size || s.merges?.length || s.conditions?.length || s.validations?.length || s.lines
			|| (await copyDrawings(await JSZip.loadAsync(edited), parseXml))[add.at]?.length;
		if (some) steps[0] = { kind: "copy", from: source.name, name: add.name };
	}
	if (steps?.length) {
		const odsNames0 = sheetTables(doc).map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`);
		const excel = sheetNames(odsNames0);
		const own = (n: string) => odsNames0[excel.findIndex((x) => x.toLowerCase() === n.toLowerCase())] ?? n;
		const charts = await chartDocs(zip, doc, parseXml);
		const settingsXml = await zip.file("settings.xml")?.async("string");
		let settings: Document | null = null;
		try {
			settings = settingsXml ? parseXml(settingsXml.replace(/^\uFEFF/, "")) : null;
		} catch {
			settings = null;
		}
		try {
			for (const step of steps) {
				if (step.kind === "copy") {
					await copySheet(zip, doc, settings, own(step.from), step.name, charts, parseXml, serialize);
					continue;
				}
				changeOdsSheets(doc, stylesDoc, [...charts.values()], settings, step.kind === "rename" ? { ...step, from: own(step.from) }
					: step.kind === "move" ? { kind: "move", order: step.order.map(own) } : step.kind === "add" ? step : { ...step, name: own(step.name) });
			}
		} catch (e) {
			if (e instanceof OdsSheetError) throw new OdsSaveError(e.message);
			throw e;
		}
		zip.file("content.xml", serialize(doc));
		if (stylesDoc) zip.file("styles.xml", serialize(stylesDoc));
		if (settings) zip.file("settings.xml", serialize(settings));
		for (const [path, d] of charts) zip.file(path, serialize(d));
		baseOds = await zip.generateAsync({ type: "uint8array" });
		({ xlsx: base, links } = await odsCopy(baseOds, parseXml));
		was = await readWorkbook(base, parseXml);
		now = inOrder(now, was.sheets.map((s) => s.name));
	}

	if (was.sheets.length !== now.sheets.length || was.sheets.some((s, i) => s.name !== now.sheets[i]!.name)) refuse("added, removed or renamed sheets");
	// Excel's newer charts (waterfall, treemap and the rest) have no form in an .ods file.
	const chartEx = async (d: Uint8Array) => Object.keys((await JSZip.loadAsync(d)).files).filter((n) => /chartEx\d*\.xml$/i.test(n)).length;
	if ((await chartEx(edited)) > (await chartEx(base))) throw new OdsSaveError("Ingot can save column, bar, line, area, pie and doughnut charts in .ods files. Pick one of those, or convert the file to .xlsx (in the file's menu).");
	// Their order doesn't matter: a name is found by its sheet and name.
	const names = (wb: Workbook) => refless(JSON.stringify([...wb.names].sort((a, b) => (nameKey(a) < nameKey(b) ? -1 : nameKey(a) > nameKey(b) ? 1 : 0))));
	const namesChanged = names(was) !== names(now);
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	const tables = body ? children(body).filter((t) => t.namespaceURI === TABLE && t.localName === "table") : [];
	if (tables.length !== was.sheets.length) throw new OdsSaveError("The file changed while it was being saved. Try again.");
	// Sheet names Excel doesn't allow were changed in the copy (ods.ts); formulas name the file's own.
	const odsNames = tables.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`);
	const sheetName = new Map(sheetNames(odsNames).map((n, i) => [n.toLowerCase(), odsNames[i]!] as const));

	const out = new OdsDoc(doc, stylesDoc, now.date1904, sheetName);
	// Names (Define name, Names…): each added, changed or deleted one, workbook-wide or a sheet's.
	if (namesChanged) {
		writeOdsNames(doc, body!, tables, was.names, now.names, sheetName, odsNames);
		out.changed = true;
	}
	// Checks, formatting rules, pictures and charts moved with their cells above when rows, columns or sheets did.
	const own = !shift && !steps?.length;
	const wasZip = await JSZip.loadAsync(base), nowZip = await JSZip.loadAsync(edited);
	// Pictures and charts inserted, moved, resized, reordered or deleted. A new chart is an embedded chart object.
	if (own) {
		const flat = doc.documentElement.localName === "document", frames = sheetFrames(tables);
		const drawnWas = await copyDrawings(wasZip, parseXml), drawnNow = await copyDrawings(nowZip, parseXml);
		for (const c of await newCharts(base, edited, parseXml)) {
			declareDrawing(doc);
			let n = 1;
			// A name no embedded object has, chart or not (LibreOffice keeps some as a plain file "Object 1").
			while (zip.file(`Object ${n}`) || Object.keys(zip.files).some((f) => f.startsWith(`Object ${n}/`))) n++;
			const width = (c.to.col - c.from.col) * ODS_COL_CM, height = (c.to.row - c.from.row) * ODS_ROW_CM;
			let made: { content: string; ranges: string[] };
			try {
				made = odfChart(c.xml, sheetName, { width, height }, parseXml);
			} catch (e) {
				if (e instanceof OdsChartError) throw new OdsSaveError(e.message);
				throw e;
			}
			const frame = doc.createElementNS(DRAW, "draw:frame");
			const drawn = Array.from(tables[c.sheet]!.getElementsByTagNameNS(DRAW, "*"));
			const depth = Math.max(-1, ...drawn.map((e) => Number(attr(e, DRAW, "z-index")) || 0), ...out.framesOn(c.sheet).map((f) => Number(attr(f, DRAW, "z-index")) || 0)) + 1;
			const names = new Set([...Array.from(doc.getElementsByTagNameNS(DRAW, "frame")), ...tables.flatMap((_, i) => out.framesOn(i))].map((f) => attr(f, DRAW, "name")));
			let k = n;
			while (names.has(`Chart ${k}`)) k++;
			frame.setAttributeNS(TABLE, "table:end-cell-address", endCell(odsNames[c.sheet] ?? "", c.to));
			frame.setAttributeNS(TABLE, "table:end-x", "0cm");
			frame.setAttributeNS(TABLE, "table:end-y", "0cm");
			frame.setAttributeNS(DRAW, "draw:z-index", String(depth));
			frame.setAttributeNS(DRAW, "draw:name", `Chart ${k}`);
			frame.setAttributeNS(SVG, "svg:width", `${width.toFixed(3)}cm`);
			frame.setAttributeNS(SVG, "svg:height", `${height.toFixed(3)}cm`);
			frame.setAttributeNS(SVG, "svg:x", "0cm");
			frame.setAttributeNS(SVG, "svg:y", "0cm");
			const object = doc.createElementNS(DRAW, "draw:object");
			object.setAttributeNS(DRAW, "draw:notify-on-update-of-ranges", made.ranges.join(" "));
			if (flat) {
				// A flat file has the chart's own document inside its frame.
				const chart = doc.createElementNS(OFFICE, `${doc.documentElement.lookupPrefix(OFFICE) ?? "office"}:document`);
				const from = parseXml(made.content).documentElement;
				for (const a of Array.from(from.attributes)) if (a.prefix === "xmlns") chart.setAttributeNS(XMLNS, a.name, a.value);
				setAttr(chart, OFFICE, "version", "1.3");
				setAttr(chart, OFFICE, "mimetype", "application/vnd.oasis.opendocument.chart");
				for (const e of children(from)) chart.appendChild(doc.importNode(e, true));
				object.appendChild(chart);
			} else {
				zip.file(`Object ${n}/content.xml`, made.content);
				await listFiles(zip, [[`Object ${n}/`, "application/vnd.oasis.opendocument.chart"], [`Object ${n}/content.xml`, "text/xml"]], parseXml, serialize);
				object.setAttributeNS(XLINK, "xlink:href", `./Object ${n}`);
				object.setAttributeNS(XLINK, "xlink:type", "simple");
				object.setAttributeNS(XLINK, "xlink:show", "embed");
				object.setAttributeNS(XLINK, "xlink:actuate", "onLoad");
			}
			frame.appendChild(object);
			out.frame(c.sheet, c.from.row, c.from.col, frame);
		}
		try {
			if (await changeOdsDrawings(drawnWas, drawnNow, { zip, doc, flat, tables, names: odsNames, frames, links: links.frames, grids: links.grids, edited: nowZip, anchor: (i, row, col, frame) => out.frame(i, row, col, frame), parseXml, serialize })) out.changed = true;
		} catch (e) {
			if (e instanceof OdsDrawingError) throw new OdsSaveError(e.message);
			throw e;
		}
	}
	// Charts the file has, changed in Ingot (Edit chart: the title, kind, legend or cells), each a change on its own.
	if (own && await changeCharts(zip, doc, base, edited, baseOds, sheetName, parseXml, serialize)) out.changed = true;
	const checkNames = links.checks.flat();
	if (own) {
		const file = { doc, body: body!, tables, names: odsNames, formula: (f: string) => odfFormula(f, sheetName) };
		try {
			for (const [i, areas] of changeOdsChecks(await sheetParts(wasZip, parseXml), await sheetParts(nowZip, parseXml), links.checks, file, parseXml)) out.checks.set(i, areas);
			if (changeOdsConditions(was, now, file, { styles: links.styles, make: (from, parts, look) => out.ruleStyle(from, parts, look), plain: (n) => out.plainStyle(n) })) out.changed = true;
		} catch (e) {
			if (e instanceof OdsRuleError) refuse(e.message);
			throw e;
		}
	}
	for (const [i, sheet] of now.sheets.entries()) out.sheet(tables[i]!, i, was.sheets[i]!, sheet, was, now, shift, links.grids[i]);
	if (out.checks.size) dropUnusedChecks(doc, body!, checkNames);
	// Filters (Data › AutoFilter): the sheet's database range with buttons.
	const filterKey = (sheet: Sheet) => {
		const af = sheet.autoFilters?.find((f) => !f.table);
		return af ? JSON.stringify([af.range, [...af.columns].sort(([a], [b]) => a - b)]) : "";
	};
	for (const [i, sheet] of now.sheets.entries()) {
		if (filterKey(sheet) === filterKey(was.sheets[i]!)) continue;
		const af = sheet.autoFilters?.find((f) => !f.table) ?? null;
		const problem = af && odsFilterProblem(af);
		if (problem) refuse(problem);
		writeOdsFilter(doc, body!, odsNames[i]!, i, af, {
			// The colour a filter by colour's format stands for, as the view compares it.
			color: (dxf, cell) => {
				const d = now.dxfs?.[dxf];
				return (cell ? d?.solidFill ?? d?.fill : d?.solidFill ?? d?.color)?.toLowerCase() ?? null;
			},
			sheet, date1904: !!now.date1904, isDate: (c) => isDateFormat(now.styles?.[c.style ?? 0]?.fmt ?? ""),
		});
		out.changed = true;
	}
	const frozen = now.sheets.map((s, i) => [odsNames[i]!, s.frozen, was.sheets[i]!.frozen] as const)
		.filter(([, a, b]) => (a?.rows ?? 0) !== (b?.rows ?? 0) || (a?.cols ?? 0) !== (b?.cols ?? 0));
	if (!out.changed && !frozen.length && !shift && !steps?.length) return original;
	if (out.changed || shift || steps?.length) zip.file("content.xml", serialize(doc));
	if (out.stylesChanged && stylesDoc) zip.file("styles.xml", serialize(stylesDoc));
	if (frozen.length) await freeze(zip, frozen.map(([name, f]) => [name, f ?? { rows: 0, cols: 0 }]), parseXml, serialize);
	// The first entry, stored as it is: how an app tells an OpenDocument file's kind.
	const mimetype = (await zip.file("mimetype")?.async("string")) ?? "application/vnd.oasis.opendocument.spreadsheet";
	zip.file("mimetype", mimetype, { compression: "STORE" });
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/**
 * Puts the changes made to the file's own charts in the .xlsx copy (`base` before, `edited` after) into their chart
 * objects, which keep the rest of LibreOffice's look. Returns whether any changed.
 */
async function changeCharts(zip: JSZip, doc: Document, base: Uint8Array, edited: Uint8Array, baseOds: Uint8Array, sheetName: ReadonlyMap<string, string>, parseXml: ParseXml, serialize: (doc: Document) => string): Promise<boolean> {
	const was = await JSZip.loadAsync(base), now = await JSZip.loadAsync(edited);
	const changed: [string, OdsChartChange][] = [];
	for (const part of Object.keys(was.files).filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n))) {
		const a = await was.file(part)!.async("string"), b = await now.file(part)?.async("string");
		if (b === undefined || a === b) continue;
		try {
			const change = odsChartChange(a, b, sheetName, parseXml);
			if (change) changed.push([part, change]);
		} catch (e) {
			if (e instanceof OdsChartError) throw new OdsSaveError(e.message);
			throw e;
		}
	}
	if (!changed.length) return false;
	const objects = await odsChartObjects(baseOds, parseXml);
	for (const [part, change] of changed) {
		const folder = objects.get(part);
		const path = folder ? `${folder}/content.xml` : "";
		const xml = path ? await zip.file(path)?.async("string") : undefined;
		if (!xml) throw new OdsSaveError("Ingot can't change this chart in this file. Change it in LibreOffice, or convert the file to .xlsx (in the file's menu).");
		const chart = parseXml(xml.replace(/^\uFEFF/, ""));
		let ranges: string[] | null;
		try {
			ranges = changeOdsChart(chart, change);
		} catch (e) {
			if (e instanceof OdsChartError) throw new OdsSaveError(e.message);
			throw e;
		}
		zip.file(path, serialize(chart));
		// The frame's list of the cells the chart reads, which LibreOffice redraws it for.
		if (ranges) {
			for (const obj of Array.from(doc.getElementsByTagNameNS("urn:oasis:names:tc:opendocument:xmlns:drawing:1.0", "object"))) {
				if ((obj.getAttributeNS(XLINK, "href") ?? "").replace(/^\.\//, "").replace(/\/$/, "") === folder) obj.setAttributeNS("urn:oasis:names:tc:opendocument:xmlns:drawing:1.0", attrName(obj, "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0", "notify-on-update-of-ranges"), ranges.join(" "));
			}
		}
	}
	return true;
}

/** Copies a sheet in the file, with the embedded objects (charts) and pictures of them its frames show. */
async function copySheet(zip: JSZip, doc: Document, settings: Document | null, from: string, name: string, charts: Map<string, Document>, parseXml: ParseXml, serialize: (doc: Document) => string): Promise<void> {
	const taken = new Set<string>();
	const folders = copyOdsSheet(doc, settings, from, name, () => {
		let n = 1;
		while (taken.has(`Object ${n}`) || zip.file(`Object ${n}`) || Object.keys(zip.files).some((f) => f.startsWith(`Object ${n}/`))) n++;
		taken.add(`Object ${n}`);
		return `Object ${n}`;
	});
	const types = new Map<string, string>(), manifest = await zip.file("META-INF/manifest.xml")?.async("string");
	for (const e of manifest ? Array.from(parseXml(manifest.replace(/^\uFEFF/, "")).getElementsByTagNameNS("*", "file-entry")) : []) {
		const at = (n: string) => Array.from(e.attributes).find((a) => a.localName === n)?.value ?? "";
		types.set(at("full-path"), at("media-type"));
	}
	const listed: [string, string][] = [];
	for (const [was, now] of folders) {
		const places = (path: string) => (path === was || path.startsWith(`${was}/`) ? now + path.slice(was.length) : path === `ObjectReplacements/${was}` ? `ObjectReplacements/${now}` : null);
		for (const [path, type] of types) { const to = places(path); if (to) listed.push([to, type]); }
		for (const f of Object.values(zip.files)) { const to = f.dir ? null : places(f.name); if (to) zip.file(to, await f.async("uint8array")); }
		// The copy's chart draws the copy's cells.
		const chart = charts.get(`${was}/content.xml`);
		if (chart) {
			const own = parseXml(serialize(chart));
			chartToCopy(own, from, name);
			charts.set(`${now}/content.xml`, own);
		}
	}
	if (listed.length) await listFiles(zip, listed, parseXml, serialize);
}

/**
 * The workbook with its sheets in the order of `names`, and without any it doesn't have: a sheet's scenarios go where it
 * goes in the file, which the copy, where they're sheets like any other, doesn't know.
 */
function inOrder(wb: Workbook, names: string[]): Workbook {
	const lower = wb.sheets.map((s) => s.name.toLowerCase()), at = names.map((n) => lower.indexOf(n.toLowerCase()));
	if (at.includes(-1) || (at.length === wb.sheets.length && at.every((n, i) => n === i))) return wb;
	return {
		...wb, sheets: at.map((k) => wb.sheets[k]!),
		names: wb.names.flatMap((n) => (n.scope === undefined || n.scope === null ? [n] : at.includes(n.scope) ? [{ ...n, scope: at.indexOf(n.scope) }] : [])),
	};
}

/**
 * The one change to the workbook's sheets (Ingot makes one at a time) that turns `was` into `now`, by their names
 * and whether each is hidden: [] when there's none, null when it isn't one Ingot makes.
 */
function sheetSteps(was: Workbook, now: Workbook): OdsSheetChange[] | null {
	const a = was.sheets.map((s) => s.name), b = now.sheets.map((s) => s.name);
	const lower = (x: string[]) => x.map((n) => n.toLowerCase());
	const eq = (x: string[], y: string[]) => x.length === y.length && x.every((n, i) => n === y[i]);
	if (eq(a, b)) {
		return now.sheets.flatMap((s, i): OdsSheetChange[] => (!!s.hidden === !!was.sheets[i]!.hidden ? [] : [{ kind: s.hidden ? "hide" : "unhide", name: s.name }]));
	}
	if (b.length === a.length + 1) {
		const k = b.findIndex((n) => !lower(a).includes(n.toLowerCase()));
		return k >= 0 && eq(a, b.filter((_, i) => i !== k)) ? [{ kind: "add", name: b[k]!, at: k }] : null;
	}
	if (b.length === a.length - 1) {
		const k = a.findIndex((n) => !lower(b).includes(n.toLowerCase()));
		return k >= 0 && eq(a.filter((_, i) => i !== k), b) ? [{ kind: "delete", name: a[k]! }] : null;
	}
	if (a.length !== b.length) return null;
	const diff = a.map((_, i) => i).filter((i) => a[i] !== b[i]);
	if (diff.length === 1) return [{ kind: "rename", from: a[diff[0]!]!, to: b[diff[0]!]! }];
	if (eq([...lower(a)].sort(), [...lower(b)].sort())) return [{ kind: "move", order: b.map((n) => a.find((x) => x.toLowerCase() === n.toLowerCase())!) }];
	return null;
}

/**
 * Sets sheets' frozen rows and columns in settings.xml, where LibreOffice keeps each sheet's view: split mode 2 is
 * frozen, at the first row or column past the frozen part. A file without view settings gets them.
 */
async function freeze(zip: JSZip, sheets: [string, { rows: number; cols: number }][], parseXml: ParseXml, serialize: (doc: Document) => string): Promise<void> {
	const text = await zip.file("settings.xml")?.async("string");
	let doc: Document | null = null;
	try {
		doc = text ? parseXml(text.replace(/^\uFEFF/, "")) : null;
	} catch {
		doc = null;
	}
	if (!doc?.documentElement || doc.documentElement.localName !== "document-settings") {
		// A flat file (.fods) has its settings in the document itself.
		const flat = doc?.documentElement?.localName === "document" ? doc.documentElement : null;
		const had = flat && Array.from(flat.childNodes).find((n) => n.nodeType === 1 && (n as Element).localName === "settings" && (n as Element).namespaceURI === OFFICE);
		doc = parseXml(`<?xml version="1.0" encoding="UTF-8"?><office:document-settings xmlns:office="${OFFICE}" xmlns:config="${CONFIG}" office:version="1.2"><office:settings/></office:document-settings>`);
		if (had) {
			const to = doc.documentElement;
			for (const a of Array.from(flat.attributes)) if (a.name.startsWith("xmlns:") && !to.hasAttribute(a.name)) to.setAttributeNS(XMLNS, a.name, a.value);
			to.replaceChild(doc.importNode(had, true), Array.from(to.childNodes).find((n) => n.nodeType === 1)!);
		}
		const manifest = await zip.file("META-INF/manifest.xml")?.async("string");
		if (manifest && !/full-path="settings\.xml"/.test(manifest)) {
			const m = parseXml(manifest.replace(/^\uFEFF/, ""));
			const top = m.documentElement, ns = top.namespaceURI ?? "";
			const prefix = top.prefix ? `${top.prefix}:` : "";
			const entry = m.createElementNS(ns, `${prefix}file-entry`);
			entry.setAttributeNS(ns, `${prefix}full-path`, "settings.xml");
			entry.setAttributeNS(ns, `${prefix}media-type`, "text/xml");
			top.appendChild(entry);
			zip.file("META-INF/manifest.xml", serialize(m));
		}
	}
	const root = doc.documentElement;
	const make = (ns: string, local: string): Element => {
		const prefix = root.lookupPrefix(ns) ?? (ns === CONFIG ? "config" : "office");
		if (!root.lookupPrefix(ns)) root.setAttributeNS(XMLNS, `xmlns:${prefix}`, ns);
		return doc.createElementNS(ns, `${prefix}:${local}`);
	};
	const find = (parent: Element, local: string, name?: string): Element | undefined => children(parent).find((c) => c.localName === local
		&& (c.namespaceURI === CONFIG || c.namespaceURI === OFFICE) && (name === undefined || attr(c, CONFIG, "name") === name));
	const named = (parent: Element, local: string, name: string): Element => {
		let el = find(parent, local, name);
		if (!el) {
			el = parent.appendChild(make(CONFIG, local));
			el.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:name`, name);
		}
		return el;
	};
	const settings = find(root, "settings") ?? root.appendChild(make(OFFICE, "settings"));
	// The set's name is a qualified name: LibreOffice reads its prefix by the namespace it's declared for.
	let ooo = root.lookupPrefix(OOO);
	if (!ooo) root.setAttributeNS(XMLNS, `xmlns:${ooo = root.lookupNamespaceURI("ooo") ? "ingot-ooo" : "ooo"}`, OOO);
	const set = named(settings, "config-item-set", `${ooo}:view-settings`);
	const views = named(set, "config-item-map-indexed", "Views");
	let view = find(views, "config-item-map-entry");
	if (!view) {
		view = views.appendChild(make(CONFIG, "config-item-map-entry"));
		item(view, "ViewId", "string", "view1");
	}
	const tables = named(view, "config-item-map-named", "Tables");
	for (const [name, f] of sheets) {
		const entry = find(tables, "config-item-map-entry", name) ?? tables.appendChild(make(CONFIG, "config-item-map-entry"));
		entry.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:name`, name);
		item(entry, "HorizontalSplitMode", "short", f.cols ? "2" : "0");
		item(entry, "VerticalSplitMode", "short", f.rows ? "2" : "0");
		item(entry, "HorizontalSplitPosition", "int", String(f.cols));
		item(entry, "VerticalSplitPosition", "int", String(f.rows));
		// The pane the cursor is in: bottom right, bottom left or top right (as Excel's activePane).
		item(entry, "ActiveSplitRange", "short", f.rows ? (f.cols ? "3" : "2") : f.cols ? "1" : "2");
		item(entry, "PositionLeft", "int", "0");
		item(entry, "PositionRight", "int", String(f.cols));
		item(entry, "PositionTop", "int", "0");
		item(entry, "PositionBottom", "int", String(f.rows));
	}
	zip.file("settings.xml", serialize(doc));

	function item(parent: Element, name: string, type: string, value: string): void {
		let el = find(parent, "config-item", name);
		if (!el) {
			el = parent.appendChild(make(CONFIG, "config-item"));
			el.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:name`, name);
		}
		el.setAttributeNS(CONFIG, `${root.lookupPrefix(CONFIG)}:type`, type);
		while (el.firstChild) el.removeChild(el.firstChild);
		el.appendChild(doc!.createTextNode(value));
	}
}

// ---------- comparing ----------

/** The parts of a cell's format compared; a change to any other part isn't saved. */
const LOOK: (keyof CellStyle)[] = ["fmt", "bold", "italic", "underline", "strike", "color", "fill", "align", "valign", "wrap", "shrink", "rotate", "indent", "size", "font", "border", "diagonal", "unlocked"];

const styleAt = (wb: Workbook, sheet: Sheet, ref: string): CellStyle | undefined => wb.styles?.[styleIndex(sheet, ref)];

const content = (c: Cell | undefined) => JSON.stringify([c?.value === "" ? null : c?.value ?? null, c?.formula ?? "", !!c?.error, c?.spill ?? ""]);

/** Where a text's lines end: Word and PowerPoint write a line break within a paragraph as \v. */
const LINES = /\r?\n|\v/;

/** A name's key: its sheet (none for the workbook's) and its name, which Excel matches whatever its case. */
const nameKey = (n: { scope?: number; name: string }) => `${n.scope ?? ""}|${n.name.toLowerCase()}`;
/** A reference to deleted cells reads as #REF! on its own, or after its sheet's name: the same. */
const refless = (s: string) => s.replace(/(?:'(?:[^']|'')*'|[^"!'(),;:]+)!#REF!/g, "#REF!");

/**
 * Puts the names that changed into the file: LibreOffice's named range for a reference to cells, a named expression
 * for anything else. The names the file has that Ingot doesn't show (print areas, several ranges at once) stay.
 */
function writeOdsNames(doc: Document, body: Element, tables: Element[], was: DefinedName[], now: DefinedName[], sheetName: ReadonlyMap<string, string>, odsNames: string[]): void {
	const wasBy = new Map(was.map((n) => [nameKey(n), n]));
	const nowBy = new Map(now.map((n) => [nameKey(n), n]));
	const prefix = doc.documentElement.lookupPrefix(TABLE) ?? "table";
	const make = (local: string) => doc.createElementNS(TABLE, `${prefix}:${local}`);
	const set = (el: Element, local: string, value: string) => el.setAttributeNS(TABLE, `${prefix}:${local}`, value);
	const listOf = (scope: number | undefined, create: boolean): Element | null => {
		const holder = scope === undefined ? body : tables[scope];
		if (!holder) return null;
		let list = children(holder).find((c) => c.namespaceURI === TABLE && c.localName === "named-expressions") ?? null;
		if (!list && create) {
			list = make("named-expressions");
			if (scope === undefined) {
				// After the sheets, before database ranges and the rest.
				const last = children(body).filter((c) => c.namespaceURI === TABLE && c.localName === "table").pop();
				body.insertBefore(list, last ? last.nextSibling : null);
			} else {
				// After the rows, before LibreOffice's own extensions (conditional formats and the like).
				holder.insertBefore(list, children(holder).find((c) => c.namespaceURI !== TABLE) ?? null);
			}
		}
		return list;
	};
	// The file's element for a name, as the reader named it (characters Excel doesn't allow become "_").
	const find = (n: DefinedName): Element | undefined => {
		const list = listOf(n.scope, false);
		return list ? children(list).filter((c) => c.namespaceURI === TABLE && /^named-(?:range|expression)$/.test(c.localName))
			.find((c) => (attr(c, TABLE, "name") ?? "").replace(/(?!^)[^\p{L}\p{N}_.]/gu, "_").toLowerCase() === n.name.toLowerCase()) : undefined;
	};
	const quote = (excel: string) => {
		const own = sheetName.get(excel.toLowerCase()) ?? excel;
		return /^[A-Za-z_][A-Za-z0-9_]*$/.test(own) ? own : `'${own.replace(/'/g, "''")}'`;
	};
	const element = (n: DefinedName, old?: Element): Element => {
		if (n.comment) refuse("a name's comment");
		const el0 = odsNames[n.scope ?? 0] ?? odsNames[0] ?? "";
		const base = `$${/^[A-Za-z_][A-Za-z0-9_]*$/.test(el0) ? el0 : `'${el0.replace(/'/g, "''")}'`}.$A$1`;
		// What's relative is kept for A1 here, where "the cell to the left" is the sheet's last column. LibreOffice doesn't
		// go round the edge, so the name is written for the cell it was, or for one in the middle.
		const had = old && attr(old, TABLE, "base-cell-address"), was = had && /\.\$?([A-Z]{1,3})\$?(\d+)$/i.exec(had), kept = was && parseA1(was[1]! + was[2]!);
		const tries = [...kept ? [{ row: kept.row, col: kept.col, base: had }] : [], { row: 1, col: 1, base }, { row: MAX_ROW / 2, col: MAX_COL / 2, base: base.replace(/\$A\$1$/, `$${indexToCol(MAX_COL / 2)}$${MAX_ROW / 2}`) }];
		const place = settle([n.formula], { row: 1, col: 1 }, tries);
		n = { ...n, formula: rebase(n.formula, place.row - 1, place.col - 1) };
		const m = /^('(?:[^']|'')+'|[\p{L}\p{N}_.]+)!(\$?[A-Za-z]{1,3}\$?\d+)(?::(\$?[A-Za-z]{1,3}\$?\d+))?$/u.exec(n.formula.trim());
		const el = make(m ? "named-range" : "named-expression");
		set(el, "name", n.name);
		set(el, "base-cell-address", place.base);
		if (m) {
			const q = `$${quote(m[1]!.startsWith("'") ? m[1]!.slice(1, -1).replace(/''/g, "'") : m[1]!)}`;
			set(el, "cell-range-address", `${q}.${m[2]!.toUpperCase()}${m[3] ? `:${q}.${m[3].toUpperCase()}` : ""}`);
		} else set(el, "expression", odfFormula(n.formula, sheetName));
		return el;
	};
	for (const [key, n] of wasBy) {
		const next = nowBy.get(key);
		if (next && refless(JSON.stringify(next)) === refless(JSON.stringify(n))) continue;
		const el = find(n);
		if (next) {
			const made = element(next, el);
			if (el) el.parentNode!.replaceChild(made, el);
			else listOf(next.scope, true)!.appendChild(made);
		} else if (el) {
			const list = el.parentNode as Element;
			list.removeChild(el);
			if (!children(list).length) list.parentNode!.removeChild(list);
		}
	}
	for (const [key, n] of nowBy) {
		if (wasBy.has(key)) continue;
		// A name the file has that Ingot didn't show (several ranges at once, say) is replaced, not doubled.
		const el = find(n);
		if (el) el.parentNode!.replaceChild(element(n), el);
		else listOf(n.scope, true)?.appendChild(element(n));
	}
}

/** A place in the workbook as Excel writes it ("'Sheet 2'!A1", or a name) as an .ods link writes it ("'Sheet 2'.A1"). */
export function odfPlace(location: string, sheetName: ReadonlyMap<string, string> = new Map()): string {
	const m = /^('(?:[^']|'')+'|[^!']+)!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(location.trim());
	if (!m) return location.trim();
	const excel = m[1]!.startsWith("'") ? m[1]!.slice(1, -1).replace(/''/g, "'") : m[1]!;
	const sheet = sheetName.get(excel.toLowerCase()) ?? excel;
	const q = /^[A-Za-z_][A-Za-z0-9_]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
	return `${q}.${m[2]!.toUpperCase()}${m[3]}${m[4] ? `:${q}.${m[4].toUpperCase()}${m[5]}` : ""}`;
}

// ---------- the file ----------

interface Run { el: Element; start: number; n: number }

/** A row's or a sheet's run of elements, each covering `n` rows or columns, that can be split to reach one. */
class Runs {
	constructor(
		private runs: Run[],
		private make: (n: number) => Element,
		/** Where the first element goes when there are none. */
		private where: () => [Element, Node | null],
		private setCount: (el: Element, n: number) => void,
	) {}

	/** Where one past the last goes: after its group or the rows and columns printed on every page, which don't grow. */
	private past(): [Element, Node | null] {
		const last = this.runs[this.runs.length - 1];
		if (!last) return this.where();
		let from = last.el;
		for (let p = from.parentNode as Element | null; p && /^table-(?:row|column|header|rows|columns)/.test(p.localName) && p.localName !== "table-row"; p = p.parentNode as Element | null) {
			if (/^table-(?:header-rows|header-columns|row-group|column-group)$/.test(p.localName)) from = p;
		}
		return [from.parentNode as Element, from.nextSibling];
	}

	/** The element for position `at` alone, splitting a repeated one or adding one past the end. */
	at(at: number): Element {
		let lo = 0, hi = this.runs.length - 1;
		while (lo <= hi) {
			const mid = (lo + hi) >> 1, r = this.runs[mid]!;
			if (at < r.start) hi = mid - 1;
			else if (at >= r.start + r.n) lo = mid + 1;
			else return this.split(mid, at);
		}
		const last = this.runs[this.runs.length - 1];
		const [parent, next] = this.past();
		const end = last ? last.start + last.n : 1;
		if (at > end) {
			const gap = this.make(at - end);
			parent.insertBefore(gap, next);
			this.runs.push({ el: gap, start: end, n: at - end });
		}
		const el = this.make(1);
		parent.insertBefore(el, next);
		this.runs.push({ el, start: at, n: 1 });
		return el;
	}

	/** The elements for positions `from` to `to`, a repeated one split only where they begin and end. */
	between(from: number, to: number): Element[] {
		// Both ends' elements are there first, then those between them.
		const last = this.runs[this.runs.length - 1], end = last ? last.start + last.n : 1;
		if (to >= end) {
			const [parent, next] = this.past();
			for (const [start, n] of [[end, from - end], [Math.max(end, from), to - Math.max(end, from) + 1]] as const) {
				if (n < 1) continue;
				const el = this.make(n);
				parent.insertBefore(el, next);
				this.runs.push({ el, start, n });
			}
		}
		this.cut(from);
		this.cut(to + 1);
		return this.runs.filter((r) => r.start >= from && r.start + r.n - 1 <= to).map((r) => r.el);
	}

	/** Splits a repeated element so one begins at `at`. */
	private cut(at: number): void {
		const i = this.runs.findIndex((r) => at > r.start && at < r.start + r.n);
		if (i < 0) return;
		const r = this.runs[i]!, rest = r.el.cloneNode(true) as Element, n = at - r.start;
		(r.el.parentNode as Element).insertBefore(rest, r.el.nextSibling);
		this.setCount(rest, r.n - n);
		this.setCount(r.el, n);
		this.runs.splice(i, 1, { el: r.el, start: r.start, n }, { el: rest, start: at, n: r.n - n });
	}

	/** Puts `now` in the place of `old`, an element this list holds that was replaced in the file. */
	swap(old: Element, now: Element): void {
		const r = this.runs.find((x) => x.el === old);
		if (r) r.el = now;
	}

	private split(i: number, at: number): Element {
		const r = this.runs[i]!;
		if (r.n === 1) return r.el;
		const parts: Run[] = [];
		const before = at - r.start, after = r.start + r.n - at - 1;
		const copy = (n: number) => {
			const el = r.el.cloneNode(true) as Element;
			this.setCount(el, n);
			return el;
		};
		const parent = r.el.parentNode as Element;
		if (before) parts.push({ el: copy(before), start: r.start, n: before });
		const one = copy(1);
		parts.push({ el: one, start: at, n: 1 });
		if (after) parts.push({ el: copy(after), start: at + 1, n: after });
		for (const p of parts) parent.insertBefore(p.el, r.el);
		parent.removeChild(r.el);
		this.runs.splice(i, 1, ...parts);
		return one;
	}
}

/** Elements under `el` of the given names, looking inside groups (header rows, row groups). */
function walk(el: Element, own: string, groups: RegExp, out: Element[] = []): Element[] {
	for (const c of children(el)) {
		if (c.namespaceURI !== TABLE) continue;
		if (c.localName === own) out.push(c);
		else if (groups.test(c.localName)) walk(c, own, groups, out);
	}
	return out;
}

function runsOf(els: Element[], name: string): Run[] {
	const runs: Run[] = [];
	let at = 1;
	for (const el of els) {
		const n = count(attr(el, TABLE, name));
		runs.push({ el, start: at, n });
		at += n;
	}
	return runs;
}

// ---------- LibreOffice's record of changes (Edit › Track Changes › Record Changes) ----------

function make(doc: Document, ns: string, local: string): Element {
	const prefix = doc.documentElement.lookupPrefix(ns);
	return doc.createElementNS(ns, prefix ? `${prefix}:${local}` : local);
}

function setAttr(el: Element, ns: string, local: string, value: string): void {
	el.setAttributeNS(ns, attrName(el, ns, local), value);
}

/** The record of changes, when the file has one; `recording` when LibreOffice is still adding to it. */
function trackedChanges(doc: Document): { el: Element; recording: boolean } | null {
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	const el = body && children(body).find((c) => c.namespaceURI === TABLE && c.localName === "tracked-changes");
	return el ? { el, recording: attr(el, TABLE, "track-changes") !== "false" } : null;
}

/** The number for the next change recorded: ct1, ct2… */
function nextChangeId(tracked: Element): number {
	let next = 1;
	for (const el of Array.from(tracked.getElementsByTagNameNS(TABLE, "*"))) {
		const m = /^ct(\d+)$/.exec(attr(el, TABLE, "id") ?? "");
		if (m) next = Math.max(next, Number(m[1]) + 1);
	}
	return next;
}

function cellAddress(doc: Document, table: number, row: number, col: number): Element {
	const address = make(doc, TABLE, "cell-address");
	setAttr(address, TABLE, "column", String(col));
	setAttr(address, TABLE, "row", String(row));
	setAttr(address, TABLE, "table", String(table));
	return address;
}

/** The last change recorded to a cell (0-based row and column), if any. */
function lastChangeAt(tracked: Element, table: number, row: number, col: number): Element | undefined {
	const at = [table, row, col].join();
	return children(tracked).filter((c) => c.namespaceURI === TABLE && c.localName === "cell-content-change"
		&& children(c).some((a) => a.namespaceURI === TABLE && a.localName === "cell-address" && [attr(a, TABLE, "table"), attr(a, TABLE, "row"), attr(a, TABLE, "column")].join() === at)).at(-1);
}

/** Who made a change and when: LibreOffice's own name for someone it doesn't know, and the time in UTC as it writes it. */
function changeInfo(doc: Document): Element {
	const info = make(doc, OFFICE, "change-info"), creator = make(doc, DC, "creator"), date = make(doc, DC, "date");
	creator.appendChild(doc.createTextNode("Unknown Author"));
	date.appendChild(doc.createTextNode(new Date().toISOString().replace(/Z$/, "")));
	info.appendChild(creator);
	info.appendChild(date);
	return info;
}

/** What a cell holds, as a change records it: its value, its formula and where that sat, and text's words. */
function trackedCell(doc: Document, cell: Element, sheet: string, row: number, col: number): Element {
	const old = make(doc, TABLE, "change-track-table-cell");
	const formula = attr(cell, TABLE, "formula");
	if (formula) {
		const name = /^[\p{L}\p{N}_]+$/u.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
		setAttr(old, TABLE, "cell-address", `${name}.${indexToCol(col + 1)}${row + 1}`);
		setAttr(old, TABLE, "formula", formula);
	}
	for (const a of ["value-type", "value", "date-value", "time-value", "boolean-value", "string-value", "currency"]) {
		const v = attr(cell, OFFICE, a);
		if (v !== null) setAttr(old, OFFICE, a, v);
	}
	// The words only of text (a number's is its value, shown as its format says).
	const type = attr(cell, OFFICE, "value-type");
	if (!formula && (type === null || type === "string")) for (const p of children(cell)) if (p.namespaceURI === TEXT && p.localName === "p") old.appendChild(p.cloneNode(true));
	return old;
}

const holds = (cell: Element): boolean => attr(cell, OFFICE, "value-type") !== null || attr(cell, TABLE, "formula") !== null
	|| children(cell).some((p) => p.namespaceURI === TEXT && p.localName === "p");

/**
 * Rows or columns inserted or deleted while LibreOffice records changes, recorded as it does, taken before they move:
 * an insertion, or a deletion of each line in turn holding what its cells held. `finish`, once they've moved, shifts
 * the changes recorded before and adds these. A record of changes no longer recording only has its changes shifted.
 */
function trackShift(doc: Document, table: Element, s: Shift): { finish: () => void } | null {
	const tracked = trackedChanges(doc);
	if (!tracked) return null;
	const index = sheetTables(doc).indexOf(table);
	const names = sheetTables(doc).map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`);
	const row = s.axis === "row", p0 = s.at - 1, n = Math.abs(s.count);
	const type = row ? "row" : "column";
	const records: Element[] = [];
	let id = nextChangeId(tracked.el);
	const record = (local: "insertion" | "deletion") => {
		const r = make(doc, TABLE, local);
		setAttr(r, TABLE, "id", `ct${id++}`);
		setAttr(r, TABLE, "type", type);
		setAttr(r, TABLE, "position", String(p0));
		return r;
	};
	if (tracked.recording && s.count > 0) {
		const r = record("insertion");
		if (n > 1) setAttr(r, TABLE, "count", String(n));
		setAttr(r, TABLE, "table", String(index));
		r.appendChild(changeInfo(doc));
		records.push(r);
	} else if (tracked.recording) {
		// The cells of each line deleted, by 0-based row and column.
		const lines: [number, number, Element][][] = Array.from({ length: n }, () => []);
		let r = 0, kept = 0;
		for (const el of walk(table, "table-row", ROW_GROUPS)) {
			const rep = count(attr(el, TABLE, "number-rows-repeated"));
			if (row && r > p0 + n - 1) break;
			let c = 0;
			for (const cell of cellEls(el)) {
				const cn = count(attr(cell, TABLE, "number-columns-repeated"));
				if (holds(cell)) {
					for (let y = r; y < r + rep; y++) for (let x = c; x < c + cn; x++) {
						const k = row ? y - p0 : x - p0;
						if (k < 0 || k >= n) continue;
						lines[k]!.push([y, x, cell]);
						if (++kept > 100_000) refuse("deleted that many cells while LibreOffice records changes");
					}
				}
				c += cn;
				if (!row && c > p0 + n - 1) break;
			}
			r += rep;
		}
		lines.forEach((cells, k) => {
			const del = record("deletion");
			setAttr(del, TABLE, "table", String(index));
			if (k === 0 && n > 1) setAttr(del, TABLE, "multi-deletion-spanned", String(n));
			del.appendChild(changeInfo(doc));
			const deletions = make(doc, TABLE, "deletions");
			// Each line after the first follows the one deleted before it.
			if (k > 0) {
				const link = make(doc, TABLE, "change-deletion");
				setAttr(link, TABLE, "id", attr(records[k - 1]!, TABLE, "id")!);
				deletions.appendChild(link);
			}
			for (const [y, x, cell] of cells) {
				const gone = make(doc, TABLE, "cell-content-deletion");
				// A cell with a change recorded points to it; any other says where it was, on the line deleted.
				const changed = lastChangeAt(tracked.el, index, y, x);
				const changedId = changed ? attr(changed, TABLE, "id") : null;
				if (changedId) setAttr(gone, TABLE, "id", changedId);
				else gone.appendChild(cellAddress(doc, index, row ? p0 : y, row ? x : p0));
				gone.appendChild(trackedCell(doc, cell, names[index]!, y, x));
				deletions.appendChild(gone);
			}
			del.appendChild(deletions);
			records.push(del);
		});
	}
	return {
		finish: () => {
			// A place on the sheet: moved past an insert, or back past a delete; one in what was deleted stays.
			const move = (v: number) => (s.count > 0 ? (v >= p0 ? v + n : v) : v > p0 + n - 1 ? v - n : v);
			const sheetOf = (el: Element): string | null => {
				for (let e: Element | null = el; e && e !== tracked.el; e = e.parentNode as Element | null) {
					const t = attr(e, TABLE, "table") ?? children(e).find((a) => a.localName === "cell-address" && a.namespaceURI === TABLE)?.getAttributeNS(TABLE, "table") ?? null;
					if (t !== null && t !== "") return names[Number(t)] ?? null;
				}
				return null;
			};
			for (const el of Array.from(tracked.el.getElementsByTagNameNS(TABLE, "*"))) {
				const t = attr(el, TABLE, "table");
				if (el.localName === "cell-address" && t === String(index)) {
					const key = row ? "row" : "column";
					setAttr(el, TABLE, key, String(move(Number(attr(el, TABLE, key) ?? 0))));
				} else if ((el.localName === "insertion" || el.localName === "deletion") && t === String(index) && attr(el, TABLE, "type") === type) {
					setAttr(el, TABLE, "position", String(move(Number(attr(el, TABLE, "position") ?? 0))));
				} else if (el.localName === "change-track-table-cell") {
					const own = sheetOf(el);
					const f = attr(el, TABLE, "formula");
					if (f) setAttr(el, TABLE, "formula", shiftOdfFormula(f, own, s));
					const at = attr(el, TABLE, "cell-address");
					if (at) setAttr(el, TABLE, "cell-address", shiftRange(at, own, s) ?? at);
				}
			}
			for (const r of records) tracked.el.appendChild(r);
		},
	};
}

class OdsDoc {
	changed = false;
	private auto: Element;
	private styles = new Map<string, Element>();
	private dataStyles = new Set<string>();
	private made = new Map<string, string>();
	private names = new Set<string>();
	private calcext: string | null;
	/** LibreOffice's record of changes, when it's recording them (Edit › Track Changes › Record Changes). */
	private tracked: Element | null = null;
	private nextChange = 1;

	/** Cells to give a check, or take it off, on each sheet (from 0), done when the sheet is saved. */
	readonly checks = new Map<number, CheckArea[]>();
	/** Whether a style was added to the file's own named ones, which are in styles.xml. */
	stylesChanged = false;

	constructor(private doc: Document, private stylesDoc: Document | null, private date1904: boolean, private sheetName: Map<string, string>) {
		const root = doc.documentElement;
		for (const [prefix, ns] of PREFIXES) if (!root.lookupPrefix(ns)) root.setAttributeNS(XMLNS, `xmlns:${prefix}`, ns);
		const tracked = trackedChanges(doc);
		this.tracked = tracked?.recording ? tracked.el : null;
		if (this.tracked) this.nextChange = nextChangeId(this.tracked);
		this.calcext = root.lookupPrefix(CALCEXT);
		let auto = children(root).find((c) => c.namespaceURI === OFFICE && c.localName === "automatic-styles");
		if (!auto) {
			auto = this.el(OFFICE, "automatic-styles");
			root.insertBefore(auto, children(root).find((c) => c.namespaceURI === OFFICE && c.localName === "body") ?? null);
		}
		this.auto = auto;
		for (const d of [stylesDoc, doc]) {
			if (!d) continue;
			for (const el of Array.from(d.getElementsByTagNameNS(STYLE, "style"))) {
				const n = attr(el, STYLE, "name");
				if (n) {
					this.names.add(n);
					if (attr(el, STYLE, "family") === "table-cell") this.styles.set(n, el);
				}
			}
			for (const el of Array.from(d.getElementsByTagNameNS(NUMBER, "*"))) {
				const n = /-style$/.test(el.localName) ? attr(el, STYLE, "name") : null;
				if (n) {
					this.names.add(n);
					this.dataStyles.add(n);
				}
			}
		}
	}

	/** Records a change to a cell as LibreOffice does while recording changes: where, by whom, when, and what it held. */
	private track(cell: Element, table: number, sheet: string, row: number, col: number): void {
		if (!this.tracked) return;
		const address = cellAddress(this.doc, table, row, col);
		// The cell's last recorded change, which this one follows.
		const prior = lastChangeAt(this.tracked, table, row, col);
		const change = make(this.doc, TABLE, "cell-content-change");
		setAttr(change, TABLE, "id", `ct${this.nextChange++}`);
		change.appendChild(address);
		change.appendChild(changeInfo(this.doc));
		const previous = make(this.doc, TABLE, "previous");
		const priorId = prior ? attr(prior, TABLE, "id") : null;
		if (priorId) setAttr(previous, TABLE, "id", priorId);
		previous.appendChild(trackedCell(this.doc, cell, sheet, row, col));
		change.appendChild(previous);
		this.tracked.appendChild(change);
	}

	private el(ns: string, local: string): Element {
		const prefix = this.doc.documentElement.lookupPrefix(ns);
		return this.doc.createElementNS(ns, prefix ? `${prefix}:${local}` : local);
	}

	private set(el: Element, ns: string, local: string, value: string): void {
		const prefix = ns === CALCEXT ? this.calcext : this.doc.documentElement.lookupPrefix(ns);
		if (ns === CALCEXT && !prefix) return;
		el.setAttributeNS(ns, prefix ? `${prefix}:${local}` : local, value);
	}

	private fresh(base: string): string {
		let n = 1;
		while (this.names.has(`${base}${n}`)) n++;
		this.names.add(`${base}${n}`);
		return `${base}${n}`;
	}

	private frames = new Map<number, { row: number; col: number; frame: Element }[]>();

	/** A drawing's frame to anchor at a cell of sheet `index` (from 0), placed when the sheet is saved. */
	frame(index: number, row: number, col: number, frame: Element): void {
		this.frames.set(index, [...(this.frames.get(index) ?? []), { row, col, frame }]);
	}

	/** The frames waiting to be placed on a sheet. */
	framesOn(index: number): Element[] {
		return (this.frames.get(index) ?? []).map((f) => f.frame);
	}

	sheet(table: Element, index: number, was: Sheet, now: Sheet, wbWas: Workbook, wbNow: Workbook, shift?: Shift, grid?: OdsGrid): void {
		// Unprotect Sheet: the protection and its password go, as LibreOffice's Tools › Protect Sheet unticked.
		if (was.protection && !now.protection) {
			for (const a of ["protected", "protection-key", "protection-key-digest-algorithm", "protection-key-digest-algorithm-2"]) table.removeAttributeNS(TABLE, a);
			for (const c of Array.from(table.childNodes)) if (c.nodeType === 1 && (c as Element).localName === "table-protection") table.removeChild(c);
			this.changed = true;
		} else if (!was.protection && now.protection) {
			// Protect Sheet, as LibreOffice's Tools › Protect Sheet writes it: a SHA-1 of the password's UTF-16.
			this.set(table, TABLE, "protected", "true");
			const pw = now.protection.password;
			if (pw.kind === "hashed" && pw.algorithm === "ODF-SHA-1") {
				this.set(table, TABLE, "protection-key", pw.hash);
				this.set(table, TABLE, "protection-key-digest-algorithm", "http://www.w3.org/2000/09/xmldsig#sha1");
			} else if (pw.kind !== "none") refuse("a sheet password kept this way");
			if (this.doc.documentElement.lookupPrefix(LOEXT)) {
				const p = this.el(LOEXT, "table-protection");
				this.set(p, LOEXT, "select-protected-cells", "true");
				this.set(p, LOEXT, "select-unprotected-cells", "true");
				table.insertBefore(p, table.firstChild);
			}
			this.changed = true;
		} else if (JSON.stringify(was.protection ?? null) !== JSON.stringify(now.protection ?? null)) refuse("sheet protection");

		const counter = (local: string) => (el: Element, n: number) => {
			if (n === 1) el.removeAttributeNS(TABLE, local);
			else this.set(el, TABLE, local, String(n));
		};
		const isRows = (c: Element) => c.namespaceURI === TABLE && /^table-(?:header-)?rows$|^table-row(?:-group)?$/.test(c.localName);
		const rowRuns = new Runs(runsOf(walk(table, "table-row", /^table-(?:header-)?rows$|^table-row-group$/), "number-rows-repeated"), (n) => {
			const row = this.el(TABLE, "table-row");
			if (n > 1) this.set(row, TABLE, "number-rows-repeated", String(n));
			row.appendChild(this.el(TABLE, "table-cell"));
			return row;
		}, () => [table, children(table).find((c) => c.namespaceURI === TABLE && c.localName === "named-expressions") ?? null], counter("number-rows-repeated"));
		const cellRuns = new Map<Element, Runs>();
		const columns = walk(table, "table-column", /^table-(?:header-)?columns$|^table-column-group$/);
		const colRuns = new Runs(runsOf(columns, "number-columns-repeated"), (n) => {
			const col = this.el(TABLE, "table-column");
			if (n > 1) this.set(col, TABLE, "number-columns-repeated", String(n));
			return col;
		}, () => [table, children(table).find(isRows) ?? null], counter("number-columns-repeated"));
		// A cell's format, when it has none of its own: its column's.
		const colDefault = (c: number): string | null => {
			let at = 1;
			for (const col of columns) {
				const n = count(attr(col, TABLE, "number-columns-repeated"));
				if (c < at + n) return attr(col, TABLE, "default-cell-style-name");
				at += n;
			}
			return null;
		};
		const cellsIn = (r: Element): Runs => {
			let runs = cellRuns.get(r);
			if (!runs) {
				runs = new Runs(runsOf(children(r).filter((c) => c.namespaceURI === TABLE && (c.localName === "table-cell" || c.localName === "covered-table-cell")), "number-columns-repeated"), (n) => {
					const cell = this.el(TABLE, "table-cell");
					if (n > 1) this.set(cell, TABLE, "number-columns-repeated", String(n));
					return cell;
				}, () => [r, null], counter("number-columns-repeated"));
				cellRuns.set(r, runs);
			}
			return runs;
		};
		const cellAt = (row: number, col: number): Element => cellsIn(rowRuns.at(row)).at(col);

		const refs = new Set([...was.cells.keys(), ...now.cells.keys(), ...was.blank?.keys() ?? [], ...now.blank?.keys() ?? []]);
		for (const ref of refs) {
			const before = was.cells.get(ref), after = now.cells.get(ref);
			const lookWas = styleAt(wbWas, was, ref), lookNow = styleAt(wbNow, now, ref);
			// Moved cells took their formats along; the two copies list only so many empty ones, each from its own first row.
			const at0 = shift && !before && !after ? parseA1(ref) : null, along = at0 && shift ? (shift.axis === "row" ? at0.row : at0.col) : 0;
			const moved = !!at0 && !(shift!.sheet.toLowerCase() === now.name.toLowerCase() && shift!.count > 0 && along >= shift!.at && along < shift!.at + shift!.count);
			const looks = moved ? [] : LOOK.filter((k) => JSON.stringify(lookWas?.[k] ?? null) !== JSON.stringify(lookNow?.[k] ?? null));
			const values = content(before) !== content(after);
			const recolored = !values && JSON.stringify(before?.rich ?? null) !== JSON.stringify(after?.rich ?? null);
			if (!values && !looks.length && !recolored) continue;
			const at = parseA1(ref)!;
			const cell = cellAt(at.row, at.col);
			this.changed = true;
			if (looks.length) this.restyle(cell, attr(cell, TABLE, "style-name") ?? colDefault(at.col), looks, lookNow ?? wbNow.styles?.[0]);
			if (recolored && !this.restyleParts(cell, before?.rich, after?.rich, lookNow)) this.fill(cell, after, lookNow?.fmt ?? "General");
			if (values) {
				// A formula that only has a new result keeps the file's own text for it, which Ingot may have read loosely.
				const same = !!before?.formula && before.formula === after?.formula && (before.spill ?? "") === (after?.spill ?? "");
				const kept = same ? (["formula", "number-matrix-columns-spanned", "number-matrix-rows-spanned"] as const).map((n) => [n, attr(cell, TABLE, n)] as const) : [];
				// A new result of the same formula isn't a change anyone made.
				if (!same) this.track(cell, index, attr(table, TABLE, "name") ?? `Sheet${index + 1}`, at.row - 1, at.col - 1);
				this.fill(cell, after, lookNow?.fmt ?? "General");
				for (const [n, v] of kept) if (v !== null) this.set(cell, TABLE, n, v);
			}
		}

		for (const ref of new Set([...was.comments?.keys() ?? [], ...now.comments?.keys() ?? []])) {
			const before = was.comments?.get(ref), after = now.comments?.get(ref);
			if ((before?.text ?? null) === (after?.text ?? null) && (before?.author ?? null) === (after?.author ?? null)) continue;
			const at = parseA1(ref)!;
			this.changed = true;
			this.note(cellAt(at.row, at.col), after);
		}

		// A hidden one's size isn't read, and stays; one shown again has the size it had, unless it was given another.
		const keeps = (axis: "row" | "col", n: number, size: number | undefined): boolean => {
			const [a, b] = axis === "col" ? [was.hiddenCols, now.hiddenCols] : [was.hiddenRows, now.hiddenRows];
			if (b?.has(n)) return true;
			if (!a?.has(n)) return false;
			const own = grid?.own(axis, n);
			return size === undefined || (own !== undefined && Math.abs(own - size) < 1.5);
		};
		for (const c of new Set([...was.widths?.keys() ?? [], ...now.widths?.keys() ?? []])) {
			const w = now.widths?.get(c);
			if ((w ?? now.defaultWidth) === (was.widths?.get(c) ?? was.defaultWidth) || keeps("col", c, w)) continue;
			this.changed = true;
			// A size of 0 is kept as one (as Ingot reads an .xlsx file's), not as a hidden column.
			const col = colRuns.at(c);
			this.set(col, TABLE, "style-name", this.sized("table-column", w ?? now.defaultWidth ?? 64, attr(col, TABLE, "style-name")));
		}
		// Hidden rows and columns (Hide, Unhide).
		for (const c of new Set([...was.hiddenCols ?? [], ...now.hiddenCols ?? []])) {
			const hide = !!now.hiddenCols?.has(c);
			if (hide === !!was.hiddenCols?.has(c)) continue;
			this.changed = true;
			const col = colRuns.at(c);
			if (hide) this.set(col, TABLE, "visibility", "collapse");
			else col.removeAttributeNS(TABLE, "visibility");
		}
		for (const r of new Set([...was.hiddenRows ?? [], ...now.hiddenRows ?? []])) {
			const hide = !!now.hiddenRows?.has(r);
			if (hide === !!was.hiddenRows?.has(r)) continue;
			this.changed = true;
			const row = rowRuns.at(r);
			// A row the sheet's filter hides is marked as one, so LibreOffice shows it again when the filter goes.
			const af = now.autoFilters?.find((f) => !f.table);
			const filtered = !!af?.columns.size && r > af.range.r1 && r <= af.range.r2;
			if (hide) this.set(row, TABLE, "visibility", filtered ? "filter" : "collapse");
			else row.removeAttributeNS(TABLE, "visibility");
		}
		for (const r of new Set([...was.heights?.keys() ?? [], ...now.heights?.keys() ?? []])) {
			const h = now.heights?.get(r);
			if (h === was.heights?.get(r) || keeps("row", r, h)) continue;
			this.changed = true;
			const row = rowRuns.at(r);
			this.set(row, TABLE, "style-name", this.sized("table-row", h, attr(row, TABLE, "style-name")));
		}

		for (const f of this.frames.get(index) ?? []) {
			this.changed = true;
			cellAt(f.row, f.col).appendChild(f.frame);
		}

		// Merged cells: the first cell spans the others, which become covered cells, as LibreOffice saves them.
		const key = (m: { r1: number; c1: number; r2: number; c2: number }) => `${m.r1},${m.c1},${m.r2},${m.c2}`;
		const mergesWas = new Map((was.merges ?? []).map((m) => [key(m), m]));
		const mergesNow = new Map((now.merges ?? []).map((m) => [key(m), m]));
		const gone = [...mergesWas].filter(([k]) => !mergesNow.has(k)).map(([, m]) => m);
		const added = [...mergesNow].filter(([k]) => !mergesWas.has(k)).map(([, m]) => m);
		if ([...gone, ...added].reduce((n, m) => n + (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1), 0) > 100_000) refuse("merged cells that large");
		const becomes = (row: number, col: number, local: "table-cell" | "covered-table-cell") => {
			const cell = cellAt(row, col);
			if (cell.localName === local) return;
			const out = rename(cell, local);
			cellRuns.get(rowRuns.at(row))?.swap(cell, out);
		};
		for (const [list, merge] of [[gone, false], [added, true]] as const) {
			for (const m of list) {
				this.changed = true;
				for (let r = m.r1; r <= m.r2; r++) for (let c = m.c1; c <= m.c2; c++) if (r !== m.r1 || c !== m.c1) becomes(r, c, merge ? "covered-table-cell" : "table-cell");
				const anchor = cellAt(m.r1, m.c1);
				for (const [n, span] of [["number-columns-spanned", m.c2 - m.c1 + 1], ["number-rows-spanned", m.r2 - m.r1 + 1]] as const) {
					if (merge && span > 1) this.set(anchor, TABLE, n, String(span));
					else anchor.removeAttributeNS(TABLE, n);
				}
			}
		}

		// Links (Insert › Hyperlink): the cell's text as a link. A cell whose text was written again gets its link back.
		const linkKey = (l: { url?: string; location?: string } | undefined) => (l ? JSON.stringify([l.url ?? "", l.location ?? ""]) : "");
		for (const ref of new Set([...was.hyperlinks?.keys() ?? [], ...now.hyperlinks?.keys() ?? []])) {
			const before = was.hyperlinks?.get(ref), after = now.hyperlinks?.get(ref);
			if (linkKey(before) === linkKey(after) && content(was.cells.get(ref)) === content(now.cells.get(ref))) continue;
			const at = parseA1(ref)!;
			this.changed = true;
			this.link(cellAt(at.row, at.col), after);
		}

		// The sheet tab's colour, in the sheet's own table style.
		if ((was.tabColor ?? "") !== (now.tabColor ?? "")) {
			if (now.tabColor && !/^#[0-9a-f]{6}$/i.test(now.tabColor)) refuse("that tab colour");
			this.changed = true;
			this.tabColor(table, now.tabColor ?? null);
		}

		// Groups (Data › Group and Outline): rows and columns in nested groups, a collapsed one marked as such.
		for (const axis of ["row", "col"] as const) {
			const levels = (o?: Sheet["outline"]) => JSON.stringify([...(axis === "row" ? o?.rows : o?.cols) ?? []].filter(([, n]) => n > 0).sort(([a], [b]) => a - b));
			const shut = (o?: Sheet["outline"]) => JSON.stringify([...(axis === "row" ? o?.collapsedRows : o?.collapsedCols) ?? []].sort((a, b) => a - b));
			if (levels(was.outline) === levels(now.outline) && shut(was.outline) === shut(now.outline)) continue;
			this.changed = true;
			this.groups(table, axis, axis === "row" ? rowRuns : colRuns, now.outline);
		}

		// Checks (Data Validation) last, when every cell is what it'll be: a repeated run of cells stays one where it can.
		for (const { rect, name } of this.checks.get(index) ?? []) {
			this.changed = true;
			for (const row of rowRuns.between(rect.r1, rect.r2)) {
				for (const cell of cellsIn(row).between(rect.c1, rect.c2)) {
					if (name === null) cell.removeAttributeNS(TABLE, "content-validation-name");
					else this.set(cell, TABLE, "content-validation-name", name);
				}
			}
		}
	}

	/** Makes the cell's text a link to `link`, or plain text again with none. */
	private link(cell: Element, link: { url?: string; location?: string } | undefined): void {
		const paras = children(cell).filter((p) => p.namespaceURI === TEXT && (p.localName === "p" || p.localName === "h"));
		// The old link goes, its text staying.
		for (const p of paras) {
			for (const a of Array.from(p.getElementsByTagNameNS(TEXT, "a"))) {
				while (a.firstChild) a.parentNode!.insertBefore(a.firstChild, a);
				a.parentNode!.removeChild(a);
			}
		}
		const href = link?.url ?? (link?.location ? `#${odfPlace(link.location, this.sheetName)}` : "");
		if (!href) return;
		// LibreOffice keeps a link only in text: on a number, a date or a formula it's dropped.
		if (attr(cell, TABLE, "formula") || (attr(cell, OFFICE, "value-type") ?? "string") !== "string") refuse("links on numbers, dates or formulas");
		let p = paras[0];
		if (!p) {
			p = this.el(TEXT, "p");
			cell.appendChild(p);
		}
		const a = this.el(TEXT, "a");
		this.set(a, XLINK, "href", href);
		this.set(a, XLINK, "type", "simple");
		while (p.firstChild) a.appendChild(p.firstChild);
		p.appendChild(a);
	}

	/** Sets the table's tab colour, in a table style of its own (another sheet sharing its style keeps the old one). */
	private tabColor(table: Element, color: string | null): void {
		const name = attr(table, TABLE, "style-name");
		const own = name ? children(this.auto).find((c) => c.namespaceURI === STYLE && c.localName === "style" && attr(c, STYLE, "name") === name && attr(c, STYLE, "family") === "table") : undefined;
		const shared = !!name && Array.from(this.doc.getElementsByTagNameNS(TABLE, "table")).filter((t) => attr(t, TABLE, "style-name") === name).length > 1;
		let style = own;
		if (!own || shared) {
			style = own ? own.cloneNode(true) as Element : this.el(STYLE, "style");
			const fresh = this.fresh("ingot-ta");
			this.set(style, STYLE, "name", fresh);
			this.set(style, STYLE, "family", "table");
			this.auto.appendChild(style);
			this.set(table, TABLE, "style-name", fresh);
		}
		let props = children(style!).find((c) => c.namespaceURI === STYLE && c.localName === "table-properties");
		if (!props) {
			props = this.el(STYLE, "table-properties");
			this.set(props, TABLE, "display", "true");
			style!.appendChild(props);
		}
		props.removeAttributeNS(TABLEOOO, "tab-color");
		if (color) this.set(props, TABLE, "tab-color", color.toLowerCase());
		else props.removeAttributeNS(TABLE, "tab-color");
	}

	/**
	 * Puts the sheet's rows (or columns) into groups as the outline has them: the file's own groups are taken apart, and
	 * each group at each level wraps its rows again, outside in. A group can't take in some of the header rows LibreOffice
	 * prints on each page and not the others.
	 */
	private groups(table: Element, axis: "row" | "col", runs: Runs, outline: Sheet["outline"]): void {
		const local = axis === "row" ? "table-row-group" : "table-column-group";
		const header = axis === "row" ? "table-header-rows" : "table-header-columns";
		for (const g of Array.from(table.getElementsByTagNameNS(TABLE, local)).reverse()) {
			while (g.firstChild) g.parentNode!.insertBefore(g.firstChild, g);
			g.parentNode!.removeChild(g);
		}
		const levels = (axis === "row" ? outline?.rows : outline?.cols) ?? new Map<number, number>();
		const collapsed = (axis === "row" ? outline?.collapsedRows : outline?.collapsedCols) ?? new Set<number>();
		const before = axis === "row" ? !!outline?.above : !!outline?.left;
		const max = Math.max(0, ...levels.values());
		for (let level = 1; level <= max; level++) {
			const lines = [...levels].filter(([, n]) => n >= level).map(([k]) => k).sort((a, b) => a - b);
			for (let i = 0; i < lines.length;) {
				let j = i;
				while (j + 1 < lines.length && lines[j + 1] === lines[j]! + 1) j++;
				const start = lines[i]!, end = lines[j]!;
				i = j + 1;
				const first = runs.at(start), last = runs.at(end);
				if (first.parentNode !== last.parentNode) {
					if ((first.parentNode as Element).localName === header || (last.parentNode as Element).localName === header) refuse(`a group that takes in some of the ${axis === "row" ? "rows" : "columns"} printed on every page`);
					throw new OdsSaveError("The file's groups couldn't be rebuilt. Try again.");
				}
				const group = this.el(TABLE, local);
				if (collapsed.has(before ? start - 1 : end + 1)) this.set(group, TABLE, "display", "false");
				first.parentNode!.insertBefore(group, first);
				for (let el: Node | null = first; el;) {
					const next: Node | null = el === last ? null : el.nextSibling;
					group.appendChild(el);
					el = next;
				}
			}
		}
	}

	/** Sets or removes a cell's note, keeping the size and place LibreOffice gave its box. */
	private note(cell: Element, comment: { text: string; author?: string } | undefined): void {
		const old = children(cell).find((c) => c.namespaceURI === OFFICE && c.localName === "annotation");
		if (!comment) {
			if (!old) return;
			// A note on a range of text ends at its own mark.
			const name = attr(old, OFFICE, "name");
			if (name) for (const end of Array.from(this.doc.getElementsByTagNameNS(OFFICE, "annotation-end"))) if (attr(end, OFFICE, "name") === name) end.parentNode?.removeChild(end);
			cell.removeChild(old);
			return;
		}
		const note = old ?? this.el(OFFICE, "annotation");
		if (!old) cell.insertBefore(note, cell.firstChild);
		for (const c of children(note)) if (c.namespaceURI === TEXT || (c.namespaceURI === DC && c.localName === "creator")) note.removeChild(c);
		if (comment.author) {
			const creator = this.el(DC, "creator");
			creator.appendChild(this.doc.createTextNode(comment.author));
			note.insertBefore(creator, note.firstChild);
		}
		for (const line of comment.text.split(LINES)) note.appendChild(this.paragraph(line));
	}

	/** A column or row style of the given size in pixels, with the page breaks of the one it had (`was`); a row without a size fits its contents. */
	private sized(family: "table-column" | "table-row", px: number | undefined, was: string | null): string {
		const breaks = pageBreaks([this.doc, this.stylesDoc], family, was);
		const key = `${family}|${px ?? ""}|${breaks.join()}`;
		const known = this.made.get(key);
		if (known) return known;
		const style = this.el(STYLE, "style");
		const name = this.fresh(family === "table-column" ? "ingot-co" : "ingot-ro");
		this.set(style, STYLE, "name", name);
		this.set(style, STYLE, "family", family);
		const props = this.el(STYLE, `${family}-properties`);
		const length = `${((px ?? 17) / 96).toFixed(4)}in`;
		if (family === "table-column") this.set(props, STYLE, "column-width", length);
		else {
			this.set(props, STYLE, "row-height", length);
			this.set(props, STYLE, "use-optimal-row-height", px === undefined ? "true" : "false");
		}
		this.set(props, FO, "break-before", breaks.includes("before") ? "page" : "auto");
		if (breaks.includes("after")) this.set(props, FO, "break-after", "page");
		style.appendChild(props);
		this.auto.appendChild(style);
		this.made.set(key, name);
		return name;
	}

	// ---------- values ----------

	private fill(cell: Element, c: Cell | undefined, fmt: string): void {
		for (const [ns, local] of [[OFFICE, "value-type"], [OFFICE, "value"], [OFFICE, "date-value"], [OFFICE, "time-value"], [OFFICE, "boolean-value"], [OFFICE, "string-value"], [OFFICE, "currency"], [CALCEXT, "value-type"], [TABLE, "formula"], [TABLE, "number-matrix-columns-spanned"], [TABLE, "number-matrix-rows-spanned"]] as const) cell.removeAttributeNS(ns, local);
		for (const p of children(cell)) if (p.namespaceURI === TEXT) cell.removeChild(p);
		const value = c?.value === "" ? null : c?.value ?? null;
		if (!c || (value === null && !c.formula)) return;
		if (c.formula) {
			// "of" names OpenDocument's formula syntax, by the prefix the file gives it.
			this.set(cell, TABLE, "formula", `${this.doc.documentElement.lookupPrefix(OF) ?? "of"}:=${odfFormula(c.formula, this.sheetName)}`);
			const spill = c.spill?.split(":");
			const start = spill?.[0] ? parseA1(spill[0]) : null, end = spill?.[1] ? parseA1(spill[1]) : start;
			if (start && end) {
				this.set(cell, TABLE, "number-matrix-columns-spanned", String(end.col - start.col + 1));
				this.set(cell, TABLE, "number-matrix-rows-spanned", String(end.row - start.row + 1));
			}
		}
		const type = (t: string) => {
			this.set(cell, OFFICE, "value-type", t);
			this.set(cell, CALCEXT, "value-type", t);
		};
		let shown = c.text || (value === null ? "" : String(value));
		if (c.error) {
			// A formula's error, as LibreOffice writes one; a file without its extensions holds it as text.
			if (this.calcext) {
				this.set(cell, OFFICE, "value-type", "float");
				this.set(cell, OFFICE, "value", "0");
				this.set(cell, CALCEXT, "value-type", "error");
			} else this.set(cell, OFFICE, "value-type", "string");
		} else if (typeof value === "boolean") {
			type("boolean");
			this.set(cell, OFFICE, "boolean-value", String(value));
			shown = value ? "TRUE" : "FALSE";
		} else if (typeof value === "number") {
			const plain = fmt.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]|am\/pm|a\/p/gi, "").replace(/[[\]]/g, "");
			// A date has a year, a month or a day; "m" next to hours or seconds is minutes.
			const dated = /[dy]/i.test(plain) || /m/i.test(plain.replace(/h+[^a-z]*m+|m+[^a-z]*s+/gi, ""));
			// Past the last day Excel has (31 December 9999) it's a number that shows as ####, which no date can hold.
			const day = value >= 0 && value < 2958466 - (this.date1904 ? 1462 : 0);
			if (isDateFormat(fmt) && dated && day) {
				type("date");
				this.set(cell, OFFICE, "date-value", isoDate(value, this.date1904));
			} else if (isDateFormat(fmt) && !dated && value >= 0) {
				type("time");
				this.set(cell, OFFICE, "time-value", isoTime(value));
			} else {
				type(/%/.test(plain) ? "percentage" : "float");
				this.set(cell, OFFICE, "value", String(value));
			}
		} else {
			type("string");
			if (c.formula) this.set(cell, OFFICE, "string-value", String(value ?? ""));
		}
		if (c.rich && typeof value === "string" && !c.formula && c.rich.map((r) => r.text).join("") === value) {
			this.parts(cell, c.rich);
			return;
		}
		for (const line of shown.split(LINES)) cell.appendChild(this.paragraph(line));
	}

	/** A text formatted part by part (moved or copied, or partly replaced), as paragraphs with a span for each part. */
	private parts(cell: Element, runs: RichRun[]): void {
		let p = this.el(TEXT, "p"), before = "";
		cell.appendChild(p);
		for (const run of runs) {
			run.text.split(LINES).forEach((line, i) => {
				if (i) {
					cell.appendChild(p = this.el(TEXT, "p"));
					before = "";
				}
				if (!line) return;
				let into = p;
				if (run.own) {
					into = p.appendChild(this.el(TEXT, "span"));
					this.set(into, TEXT, "style-name", this.textStyle(run));
				}
				for (const n of Array.from(this.paragraph(line, before).childNodes)) into.appendChild(n);
				before = line[line.length - 1]!;
			});
		}
	}

	/**
	 * Formats the parts of a cell's text along with the cell: what changed in their fonts is the cell's own now. Their
	 * links and fields stay. False when they changed some other way.
	 */
	private restyleParts(cell: Element, was: RichRun[] | undefined, now: RichRun[] | undefined, look: CellStyle | undefined): boolean {
		// A note's text isn't the cell's.
		const inText = (el: Element) => {
			let up = el.parentNode;
			while (up && up !== cell && (up as Element).localName !== "annotation") up = up.parentNode;
			return up === cell;
		};
		const spans = Array.from(cell.getElementsByTagNameNS(TEXT, "span")).filter(inText);
		// Back to the cell's own font: a pasted format, or Clear formats.
		if (was && !now?.some((r) => r.own)) {
			for (const span of spans) span.removeAttributeNS(TEXT, "style-name");
			return true;
		}
		if (!was || !now || was.length !== now.length || was.some((r, i) => r.text !== now[i]!.text || r.own !== now[i]!.own || r.vert !== now[i]!.vert)) return false;
		const parts = (["bold", "italic", "underline", "strike", "color", "size", "font"] as const).filter((k) => was.some((r, i) => r[k] !== now[i]![k]));
		const cells = { ...look, size: look?.size ?? look?.baseSize, font: look?.font ?? look?.baseFont };
		if (now.some((r) => r.own && parts.some((k) => (r[k] || undefined) !== (cells[k] || undefined)))) return false;
		for (const span of spans) {
			const old = attr(span, TEXT, "style-name"), key = `span|${old ?? ""}|${parts.join()}|${JSON.stringify(parts.map((k) => look?.[k] ?? null))}`;
			let name = this.made.get(key);
			if (!name) {
				const own = old ? children(this.auto).find((s) => attr(s, STYLE, "family") === "text" && attr(s, STYLE, "name") === old) : undefined;
				const style = own ? own.cloneNode(true) as Element : this.el(STYLE, "style");
				name = this.fresh("ingot-t");
				this.set(style, STYLE, "name", name);
				this.set(style, STYLE, "family", "text");
				// A named style (Emphasis) is built on.
				if (!own && old) this.set(style, STYLE, "parent-style-name", old);
				this.apply(style, [...parts], look);
				this.auto.appendChild(style);
				this.made.set(key, name);
			}
			this.set(span, TEXT, "style-name", name);
		}
		return true;
	}

	/** The name of a text style with a part's whole font. */
	private textStyle({ text: _, ...font }: RichRun): string {
		const key = `text|${JSON.stringify(font)}`, known = this.made.get(key);
		if (known) return known;
		const style = this.el(STYLE, "style"), props = this.el(STYLE, "text-properties"), name = this.fresh("ingot-t");
		this.set(style, STYLE, "name", name);
		this.set(style, STYLE, "family", "text");
		this.set(props, FO, "font-weight", font.bold ? "bold" : "normal");
		this.set(props, FO, "font-style", font.italic ? "italic" : "normal");
		this.set(props, STYLE, "text-underline-style", font.underline ? "solid" : "none");
		this.set(props, STYLE, "text-line-through-style", font.strike ? "solid" : "none");
		if (font.color) this.set(props, FO, "color", font.color.toLowerCase());
		else this.set(props, STYLE, "use-window-font-color", "true");
		if (font.size) this.set(props, FO, "font-size", `${font.size}pt`);
		if (font.font) this.set(props, FO, "font-family", `'${font.font.replace(/'/g, "")}'`);
		if (font.vert) this.set(props, STYLE, "text-position", `${font.vert === "subscript" ? "sub" : "super"} 58%`);
		style.appendChild(props);
		this.auto.appendChild(style);
		this.made.set(key, name);
		return name;
	}

	/** A line of text (after the character `before` it, if any) as a paragraph: runs of spaces and tabs written as OpenDocument keeps them. */
	private paragraph(line: string, before = ""): Element {
		const p = this.el(TEXT, "p");
		let run = "";
		const flush = () => {
			if (run) p.appendChild(this.doc.createTextNode(run));
			run = "";
		};
		for (let i = 0; i < line.length;) {
			const ch = line[i]!;
			if (ch === "\t") {
				flush();
				p.appendChild(this.el(TEXT, "tab"));
				i++;
			} else if (ch === " " && /^[ \t]?$/.test(line[i - 1] ?? before)) {
				let j = i;
				while (line[j] === " ") j++;
				flush();
				const s = this.el(TEXT, "s");
				if (j - i > 1) this.set(s, TEXT, "c", String(j - i));
				p.appendChild(s);
				i = j;
			} else {
				run += ch;
				i++;
			}
		}
		flush();
		return p;
	}

	// ---------- formats ----------

	private restyle(cell: Element, was: string | null, parts: (keyof CellStyle)[], look: CellStyle | undefined): void {
		const change: Partial<Record<keyof CellStyle, unknown>> = {};
		for (const k of parts) change[k] = look?.[k];
		const key = `${was ?? ""}|${JSON.stringify(change)}|${parts.join()}`;
		let name = this.made.get(key);
		if (!name) {
			const own = was ? this.styles.get(was) : undefined;
			// One of the file's automatic styles is copied; a named style (Default, Heading) is built on.
			const style = own && own.parentNode === this.auto ? own.cloneNode(true) as Element : this.el(STYLE, "style");
			name = this.fresh("ingot-ce");
			this.set(style, STYLE, "name", name);
			this.set(style, STYLE, "family", "table-cell");
			if (!(own && own.parentNode === this.auto)) {
				const parent = was && this.styles.has(was) ? was : this.styles.has("Default") ? "Default" : null;
				if (parent) this.set(style, STYLE, "parent-style-name", parent);
			}
			this.apply(style, parts, look);
			this.auto.appendChild(style);
			this.styles.set(name, style);
			this.made.set(key, name);
		}
		this.set(cell, TABLE, "style-name", name);
	}

	/** A style's properties element of a kind, added in the order OpenDocument wants them if it isn't there. */
	/** A cell style by the name LibreOffice shows for it, as rules name theirs. */
	private shownStyle(name: string): Element | undefined {
		return [...this.styles.values()].find((s) => attr(s, STYLE, "display-name") === name) ?? this.styles.get(name);
	}

	/** Whether a rule's style holds only a fill, a text colour, bold, italic, underline or strikethrough, on the usual look. */
	plainStyle(name: string): boolean {
		const s = this.shownStyle(name);
		if (!s || (attr(s, STYLE, "parent-style-name") ?? "Default") !== "Default" || attr(s, STYLE, "data-style-name") || name === "Default") return false;
		return children(s).every((p) => Array.from(p.attributes).every((a) => a.prefix === "xmlns" || /^(?:background-color|color|use-window-font-color|font-weight|font-style|text-underline|text-line-through)/.test(a.localName)) && !children(p).length);
	}

	/**
	 * A named style for a rule, as LibreOffice makes them (ConditionalStyle_1): the style `from` with `parts` changed, or
	 * a new one. They're in styles.xml with the file's other named styles; a flat file (.fods) has one XML for both.
	 */
	ruleStyle(from: string | null, parts: (keyof CellStyle)[], look: Partial<CellStyle>): string {
		const own = from ? this.shownStyle(from) : undefined;
		const style = own ? this.doc.importNode(own, true) : this.el(STYLE, "style");
		const shown = new Set([...this.styles.values()].map((s) => attr(s, STYLE, "display-name")));
		let n = 1;
		while (this.names.has(`ConditionalStyle_5f_${n}`) || this.names.has(`ConditionalStyle_${n}`) || shown.has(`ConditionalStyle_${n}`)) n++;
		const name = `ConditionalStyle_5f_${n}`;
		this.set(style, STYLE, "name", name);
		this.set(style, STYLE, "display-name", `ConditionalStyle_${n}`);
		this.set(style, STYLE, "family", "table-cell");
		if (!own && this.styles.has("Default")) this.set(style, STYLE, "parent-style-name", "Default");
		this.apply(style, parts, look as CellStyle);
		const home = this.doc.documentElement.localName === "document" || !this.stylesDoc ? this.doc : this.stylesDoc;
		const root = home.documentElement;
		let list = children(root).find((c) => c.namespaceURI === OFFICE && c.localName === "styles");
		if (!list) {
			const prefix = root.lookupPrefix(OFFICE);
			list = home.createElementNS(OFFICE, prefix ? `${prefix}:styles` : "styles");
			root.insertBefore(list, children(root).find((c) => c.namespaceURI === OFFICE && ["automatic-styles", "master-styles", "body"].includes(c.localName)) ?? null);
		}
		const added = home === this.doc ? style : home.importNode(style, true);
		list.appendChild(added);
		if (home !== this.doc) this.stylesChanged = true;
		this.names.add(name);
		this.styles.set(name, added);
		return `ConditionalStyle_${n}`;
	}

	private props(style: Element, kind: "table-cell" | "paragraph" | "text"): Element {
		const local = `${kind}-properties`;
		const found = children(style).find((c) => c.namespaceURI === STYLE && c.localName === local);
		if (found) return found;
		const order = ["table-cell-properties", "paragraph-properties", "text-properties"];
		const el = this.el(STYLE, local);
		const next = children(style).find((c) => !(c.namespaceURI === STYLE && order.indexOf(c.localName) !== -1 && order.indexOf(c.localName) < order.indexOf(local)));
		style.insertBefore(el, next ?? null);
		return el;
	}

	private apply(style: Element, parts: (keyof CellStyle)[], look: CellStyle | undefined): void {
		const text = () => this.props(style, "text"), cellProps = () => this.props(style, "table-cell");
		// An indent counts from the side the text is aligned to, as in Excel: the right for right-aligned text.
		const placeIndent = () => {
			const para = this.props(style, "paragraph");
			for (const side of ["margin-left", "margin-right"]) para.removeAttributeNS(FO, side);
			if (look?.indent) this.set(para, FO, look.align === "right" ? "margin-right" : "margin-left", `${look.indent * 7.5}pt`);
		};
		const three = (el: Element, ns: string, local: string, value: string | null) => {
			for (const [n, l] of [[ns, local], [STYLE, `${local}-asian`], [STYLE, `${local}-complex`]] as const) {
				if (value === null) el.removeAttributeNS(n, l);
				else this.set(el, n, l, value);
			}
		};
		for (const part of parts) {
			switch (part) {
				case "bold": three(text(), FO, "font-weight", look?.bold ? "bold" : "normal"); break;
				case "italic": three(text(), FO, "font-style", look?.italic ? "italic" : "normal"); break;
				case "underline":
					this.set(text(), STYLE, "text-underline-style", look?.underline ? "solid" : "none");
					if (look?.underline) {
						this.set(text(), STYLE, "text-underline-width", "auto");
						this.set(text(), STYLE, "text-underline-color", "font-color");
					}
					break;
				case "strike":
					this.set(text(), STYLE, "text-line-through-style", look?.strike ? "solid" : "none");
					if (look?.strike) this.set(text(), STYLE, "text-line-through-type", "single");
					break;
				case "color":
					if (look?.color) {
						this.set(text(), FO, "color", look.color);
						text().removeAttributeNS(STYLE, "use-window-font-color");
					} else {
						text().removeAttributeNS(FO, "color");
						this.set(text(), STYLE, "use-window-font-color", "true");
					}
					break;
				case "fill": this.set(cellProps(), FO, "background-color", look?.fill ?? "transparent"); break;
				case "align":
					if (look?.align) {
						this.set(this.props(style, "paragraph"), FO, "text-align", look.align === "left" ? "start" : look.align === "right" ? "end" : "center");
						this.set(cellProps(), STYLE, "text-align-source", "fix");
					} else {
						this.props(style, "paragraph").removeAttributeNS(FO, "text-align");
						this.set(cellProps(), STYLE, "text-align-source", "value-type");
					}
					if (look?.indent) placeIndent();
					break;
				case "wrap": this.set(cellProps(), FO, "wrap-option", look?.wrap ? "wrap" : "no-wrap"); break;
				case "shrink": this.set(cellProps(), STYLE, "shrink-to-fit", look?.shrink ? "true" : "false"); break;
				case "valign": this.set(cellProps(), STYLE, "vertical-align", look?.valign === "center" ? "middle" : look?.valign ?? "bottom"); break;
				case "rotate": {
					const r = look?.rotate ?? 0;
					if (r === 255) {
						this.set(cellProps(), STYLE, "direction", "ttb");
						cellProps().removeAttributeNS(STYLE, "rotation-angle");
					} else {
						cellProps().removeAttributeNS(STYLE, "direction");
						if (r) this.set(cellProps(), STYLE, "rotation-angle", String(r > 0 ? r : 360 + r));
						else cellProps().removeAttributeNS(STYLE, "rotation-angle");
					}
					break;
				}
				case "indent":
					placeIndent();
					break;
				// Locked (LibreOffice's "protected") unless unlocked, as in Excel: it matters once the sheet is protected.
				case "unlocked": this.set(cellProps(), STYLE, "cell-protect", look?.unlocked ? "none" : "protected"); break;
				case "size": three(text(), FO, "font-size", look?.size ? `${look.size}pt` : null); break;
				case "font":
					for (const n of ["font-name", "font-name-asian", "font-name-complex"]) text().removeAttributeNS(STYLE, n);
					if (look?.font) this.set(text(), FO, "font-family", /^[\w-]+$/.test(look.font) ? look.font : `'${look.font.replace(/'/g, "")}'`);
					else text().removeAttributeNS(FO, "font-family");
					break;
				case "border": {
					const p = cellProps();
					const all = attr(p, FO, "border");
					if (all !== null) {
						p.removeAttributeNS(FO, "border");
						for (const side of ["top", "right", "bottom", "left"]) if (!attr(p, FO, `border-${side}`)) this.set(p, FO, `border-${side}`, all);
					}
					for (const side of ["top", "right", "bottom", "left"] as const) this.set(p, FO, `border-${side}`, odfLine(look?.border?.[side]));
					break;
				}
				case "diagonal":
					this.set(cellProps(), STYLE, "diagonal-tl-br", odfLine(look?.diagonal?.down ? look.diagonal.line : undefined));
					this.set(cellProps(), STYLE, "diagonal-bl-tr", odfLine(look?.diagonal?.up ? look.diagonal.line : undefined));
					break;
				case "fmt":
					if (!look?.fmt || look.fmt === "General") style.removeAttributeNS(STYLE, "data-style-name");
					else this.set(style, STYLE, "data-style-name", this.numberStyle(look.fmt));
					break;
			}
		}
	}

	/**
	 * The name of a number style for an Excel format code, added to the file. Its sections are LibreOffice's: the style's
	 * own part is the last section (zero, or text), and the others are its conditions (> 0, < 0, = 0, or [<100] and so on).
	 */
	private numberStyle(fmt: string): string {
		const key = `number|${fmt}`;
		const known = this.made.get(key);
		if (known) return known;
		const no = (): never => refuse(`the number format ${fmt}`);
		const sections = splitSections(fmt);
		if (sections.length > 4 || !sections[0]) no();
		// A condition of the section's own ([<100]0), with its colour or currency left in.
		const conds: (string | null)[] = [];
		const bodies = sections.map((sec) => {
			let cond: string | null = null;
			const body = sec.replace(/\[(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)\]/, (_, op: string, n: string) => {
				cond = `value()${op === "<>" ? "!=" : op}${n}`;
				return "";
			});
			conds.push(cond);
			return body;
		});
		const parts = bodies.map((b) => numberParts(b, fmt));
		const n = parts.length;
		const conditional = conds.some((c) => c !== null);
		if (conditional && (n > 3 || conds[n - 1] !== null)) no();
		// Which section is the style's own, and the conditions for the rest.
		let maps: string[];
		if (conditional) maps = n === 2 ? [conds[0] ?? "value()>=0"] : [conds[0] ?? "value()>0", conds[1] ?? "value()<0"];
		else maps = n === 1 ? [] : n === 2 ? ["value()>=0"] : n === 3 ? ["value()>0", "value()<0"] : ["value()>0", "value()<0", "value()=0"];
		// Only the last of four sections, or the only one, is for text.
		for (const [i, p] of parts.entries()) {
			if (p.kind === "text-style" && !(i === n - 1 && (n === 1 || n === 4))) no();
			if (p.kind !== "text-style" && n === 4 && i === 3) no();
		}
		const name = this.fresh("ingot-N");
		const main = this.dataStyle(parts[n - 1]!, name);
		for (const [i, cond] of maps.entries()) {
			const sub = `${name}P${i}`;
			this.names.add(sub);
			this.auto.appendChild(this.dataStyle(parts[i]!, sub));
			const map = this.el(STYLE, "map");
			this.set(map, STYLE, "condition", cond);
			this.set(map, STYLE, "apply-style-name", sub);
			main.appendChild(map);
		}
		this.auto.appendChild(main);
		this.made.set(key, name);
		return name;
	}

	private dataStyle(p: NumberParts, name: string): Element {
		const style = this.el(NUMBER, p.kind);
		this.set(style, STYLE, "name", name);
		if (p.elapsed) this.set(style, NUMBER, "truncate-on-overflow", "false");
		if (p.color) {
			const t = this.el(STYLE, "text-properties");
			this.set(t, FO, "color", p.color);
			style.appendChild(t);
		}
		for (const part of p.parts) {
			const el = this.el(NUMBER, part.el);
			for (const [k, v] of Object.entries(part.attrs ?? {})) {
				if (k.startsWith("loext:")) this.set(el, LOEXT, k.slice(6), v);
				else this.set(el, NUMBER, k, v);
			}
			if (part.text !== undefined) el.appendChild(this.doc.createTextNode(part.text));
			style.appendChild(el);
		}
		return style;
	}
}

/** An Excel border line as OpenDocument writes it. */
function odfLine(line: BorderLine | undefined): string {
	if (!line) return "none";
	// Without a colour, the line is automatic: black.
	const color = line.color ? ` ${line.color}` : "";
	const looks: Record<string, string> = {
		hair: "0.06pt solid", thin: "0.74pt solid", medium: "1.76pt solid", thick: "2.49pt solid", double: "2.01pt double",
		dotted: "0.74pt dotted", dashed: "0.74pt dashed", mediumDashed: "1.76pt dashed", dashDot: "0.74pt dash-dot",
		mediumDashDot: "1.76pt dash-dot", dashDotDot: "0.74pt dash-dot-dot", mediumDashDotDot: "1.76pt dash-dot-dot", slantDashDot: "1.76pt dash-dot",
	};
	return `${looks[line.style] ?? "0.74pt solid"}${color}`;
}

function isoDate(serial: number, date1904: boolean): string {
	const ms = Math.round(serial * 86400000) + (date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30));
	return new Date(ms).toISOString().replace(/\.000Z$|Z$/, "");
}

function isoTime(serial: number): string {
	const total = Math.round(serial * 86400000);
	const h = Math.floor(total / 3600000), m = Math.floor((total % 3600000) / 60000), s = (total % 60000) / 1000;
	return `PT${String(h).padStart(2, "0")}H${String(m).padStart(2, "0")}M${s.toFixed(3).padStart(6, "0").replace(/\.000$/, "")}S`;
}

// ---------- number formats ----------

interface NumberParts {
	kind: "number-style" | "percentage-style" | "currency-style" | "date-style" | "time-style" | "text-style";
	color?: string;
	elapsed?: boolean;
	parts: { el: string; attrs?: Record<string, string>; text?: string }[];
}

function splitSections(fmt: string): string[] {
	const out: string[] = [];
	let cur = "";
	for (let i = 0; i < fmt.length; i++) {
		const ch = fmt[i]!;
		if (ch === '"') {
			const j = fmt.indexOf('"', i + 1);
			const end = j === -1 ? fmt.length : j;
			cur += fmt.slice(i, end + 1);
			i = end;
		} else if (ch === "\\") {
			cur += fmt.slice(i, i + 2);
			i++;
		} else if (ch === ";") {
			out.push(cur);
			cur = "";
		} else cur += ch;
	}
	out.push(cur);
	return out;
}

const COLORS: Record<string, string> = { black: "#000000", blue: "#0000ff", cyan: "#00ffff", green: "#00ff00", magenta: "#ff00ff", red: "#ff0000", white: "#ffffff", yellow: "#ffff00" };

/** One section of an Excel format code as the parts of an OpenDocument number style. */
function numberParts(section: string, whole: string): NumberParts {
	const no = (): never => refuse(`the number format ${whole}`);
	const p: NumberParts = { kind: "number-style", parts: [] };
	const text = (t: string) => {
		const last = p.parts[p.parts.length - 1];
		if (last?.el === "text") last.text += t;
		else p.parts.push({ el: "text", text: t });
	};
	const dated = /[dy]|[hs]|am\/pm|a\/p/i.test(section.replace(/"[^"]*"|\\.|\[(?![hms]+\])[^\]]*\]/gi, ""));
	const tokens: string[] = [];
	for (let i = 0; i < section.length;) {
		const rest = section.slice(i);
		const m = /^(?:"[^"]*"?|\\.|\[[^\]]*\]|_.|\*.|AM\/PM|A\/P|y+|m+|d+|h+|s+(?:\.0+)?|[0#?,.]+(?:E[+-][0#]+)?|@|%|.)/i.exec(rest)!;
		tokens.push(m[0]);
		i += m[0].length;
	}
	let hasNumber = false;
	/** The nearest date or time letter before (step -1) or after (step 1) token `from`. */
	const near = (from: number, step: number): string => {
		for (let j = from; j >= 0 && j < tokens.length; j += step) {
			const m = /^\[?([ydmhs])/i.exec(tokens[j]!);
			if (m) return m[1]!.toLowerCase();
		}
		return "";
	};
	let skip = 0;
	for (const [i, t] of tokens.entries()) {
		if (skip) {
			skip--;
			continue;
		}
		const lower = t.toLowerCase();
		const quoted = t.startsWith('"') ? t.replace(/^"|"$/g, "") : null;
		if ((quoted === "$" || t === "$") && !dated) {
			// A currency symbol, as LibreOffice writes "$".
			p.kind = "currency-style";
			p.parts.push({ el: "currency-symbol", text: "$" });
		} else if (quoted !== null) text(quoted);
		else if (t.startsWith("\\")) text(t.slice(1));
		else if (t.startsWith("_")) text(" ");
		else if (t.startsWith("*")) continue;
		else if (t.startsWith("[")) {
			const inner = t.slice(1, -1).toLowerCase();
			if (COLORS[inner]) p.color = COLORS[inner];
			else if (/^h+$|^m+$|^s+$/.test(inner)) {
				p.elapsed = true;
				p.parts.push({ el: inner[0] === "h" ? "hours" : inner[0] === "m" ? "minutes" : "seconds", attrs: inner.length > 1 || inner[0] !== "h" ? { style: "long" } : {} });
			} else if (/^\$[^-]*(-[0-9a-f]+)?$/i.test(inner)) {
				const symbol = t.slice(2, -1).split("-")[0]!;
				if (symbol) {
					p.kind = "currency-style";
					p.parts.push({ el: "currency-symbol", text: symbol });
				}
			} else no();
		} else if (dated && /^(?:y+|m+|d+|h+|s+(?:\.0+)?|am\/pm|a\/p)$/i.test(t)) {
			const long: Record<string, string> = t.length > 1 ? { style: "long" } : {};
			if (lower.startsWith("y")) p.parts.push({ el: "year", attrs: t.length > 2 ? { style: "long" } : {} });
			else if (lower.startsWith("d")) p.parts.push(t.length >= 3 ? { el: "day-of-week", attrs: t.length > 3 ? { style: "long" } : {} } : { el: "day", attrs: long });
			else if (lower.startsWith("h")) p.parts.push({ el: "hours", attrs: long });
			else if (lower.startsWith("s")) {
				const [secs, dec = ""] = t.split(".") as [string, string?];
				p.parts.push({ el: "seconds", attrs: { ...(secs.length > 1 ? { style: "long" } : {}), ...(dec ? { "decimal-places": String(dec.length) } : {}) } });
			} else if (lower.startsWith("a")) p.parts.push({ el: "am-pm" });
			// "m" is minutes just after hours or just before seconds, otherwise the month.
			else if (t.length <= 2 && (near(i - 1, -1) === "h" || near(i + 1, 1) === "s")) p.parts.push({ el: "minutes", attrs: long });
			else p.parts.push({ el: "month", attrs: t.length >= 3 ? { textual: "true", ...(t.length > 3 ? { style: "long" } : {}) } : long });
		} else if (/^[0#?,.]+(?:E[+-][0#]+)?$/i.test(t) && /[0#?]/.test(t)) {
			if (hasNumber) no();
			hasNumber = true;
			// A fraction: "# ?/?", "?/16", "0 ??/??".
			/** The denominator after a slash at token `k` ("?", "??", "16"), and how many tokens it took with the slash. */
			const frac = (k: number): [string, number] | null => {
				if (tokens[k] !== "/") return null;
				let den = "", j = k + 1;
				while (j < tokens.length && /^[0#?]+$|^\d$/.test(tokens[j]!)) den += tokens[j++];
				return den && (/^[0#?]+$/.test(den) || /^\d+$/.test(den)) ? [den, j - k] : null;
			};
			const whole = tokens[i + 1] === " " && /^[0#?]+$/.test(tokens[i + 2] ?? "") && frac(i + 3) !== null;
			const after = whole ? frac(i + 3) : frac(i + 1);
			if (/^[0#?]+$/.test(t) && after) {
				const num = whole ? tokens[i + 2]! : t, den = after[0];
				const attrs: Record<string, string> = {};
				if (whole) attrs["min-integer-digits"] = String((t.match(/0/g) ?? []).length);
				attrs["min-numerator-digits"] = String((num.match(/[0?]/g) ?? []).length || 1);
				attrs["loext:max-numerator-digits"] = String(num.length);
				if (/^\d+$/.test(den) && !/^0+$/.test(den)) attrs["denominator-value"] = String(Number(den));
				else {
					attrs["min-denominator-digits"] = String((den.match(/[0?]/g) ?? []).length || 1);
					attrs["max-denominator-value"] = String(10 ** den.length - 1);
				}
				p.parts.push({ el: "fraction", attrs });
				skip = (whole ? 2 : 0) + after[1];
				continue;
			}
			const [whole2, exp] = t.toUpperCase().split(/E[+-]/) as [string, string?];
			// Commas after the last digit divide by a thousand each ("0.0," shows thousands).
			const scale = /,+$/.exec(whole2)?.[0].length ?? 0;
			const mant = whole2.replace(/,+$/, "");
			const [ints, decs = ""] = mant.split(".") as [string, string?];
			const digits = decs.replace(/,/g, "");
			const attrs: Record<string, string> = { "decimal-places": String(digits.length), "min-integer-digits": String((ints.match(/[0?]/g) ?? []).length) };
			if (/[0#?],[0#?]/.test(ints)) attrs.grouping = "true";
			if (exp !== undefined) {
				if (/\?/.test(ints + digits)) no();
				p.parts.push({ el: "scientific-number", attrs: { ...attrs, "min-exponent-digits": String(exp.length) } });
			} else {
				// 0s always show, # only when needed, ? as a space when not.
				attrs["min-decimal-places"] = String(/[#?]/.test(digits) ? digits.replace(/[#?].*$/, "").length : digits.length);
				if (digits.includes("?")) attrs["decimal-replacement"] = " ";
				const blank = (ints.match(/\?/g) ?? []).length;
				if (blank) attrs["loext:max-blank-integer-digits"] = String(blank);
				if (scale) attrs["display-factor"] = String(1000 ** scale);
				p.parts.push({ el: "number", attrs });
			}
		} else if (t === "@") {
			p.kind = "text-style";
			p.parts.push({ el: "text-content" });
		} else if (t === "%") {
			p.kind = "percentage-style";
			text("%");
		} else if (/^[a-z]$/i.test(t) && !/^[eE]$/.test(t)) no();
		else text(t);
	}
	if (dated) {
		if (hasNumber) no();
		p.kind = p.parts.some((x) => ["year", "month", "day", "day-of-week"].includes(x.el)) ? "date-style" : "time-style";
	}
	if (p.kind === "text-style" && hasNumber) no();
	if (!p.parts.length) no();
	return p;
}

// ---------- formulas ----------

/** Excel's functions LibreOffice names its own way in OpenDocument formulas (its own list). */
const MICROSOFT = new Set(["AGGREGATE", "BAHTTEXT", "BETA.DIST", "BETA.INV", "BINOM.DIST", "BINOM.INV", "CEILING", "CEILING.MATH", "CEILING.PRECISE",
	"CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV", "CHISQ.INV.RT", "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "CONCAT", "CONFIDENCE.NORM", "CONFIDENCE.T",
	"COVARIANCE.P", "COVARIANCE.S", "DROP", "ENCODEURL", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND", "EXPON.DIST", "F.DIST.RT", "F.INV.RT", "F.TEST",
	"FILTER", "FILTERXML", "FLOOR", "FLOOR.MATH", "FLOOR.PRECISE", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT",
	"FORECAST.LINEAR", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "HSTACK", "HYPGEOM.DIST", "IFS", "ISO.CEILING", "LET", "LOGNORM.DIST", "LOGNORM.INV",
	"MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL", "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
	"PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTRANK.EXC", "PERCENTRANK.INC", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC", "RANDARRAY", "RANK.AVG",
	"RANK.EQ", "SEQUENCE", "SORT", "SORTBY", "STDEV.P", "STDEV.S", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T", "T.TEST", "TAKE",
	"TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "UNIQUE", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST",
	"WORKDAY.INTL", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "Z.TEST"]);
const LEGACY = new Set(["CHIDIST", "CHIINV", "CHITEST", "FDIST", "FINV", "NORMSDIST", "NORMSINV", "TDIST"]);
/** The rest it renames. Its own FDIST and FINV are Excel's F.DIST and F.INV; Excel's older two are among those above. */
const RENAMED: Record<string, string> = { FORMULATEXT: "FORMULA", "F.DIST": "FDIST", "F.INV": "FINV", "SKEW.P": "SKEWP" };

/** A function's name as OpenDocument formulas write it. */
function odfName(name: string): string {
	const upper = name.toUpperCase();
	if (upper === "ANCHORARRAY" || upper === "SINGLE") refuse("a formula with # or @");
	if (MICROSOFT.has(upper)) return `COM.MICROSOFT.${upper}`;
	if (LEGACY.has(upper)) return `LEGACY.${upper}`;
	return RENAMED[upper] ?? name;
}

const NAMED = /^named-(?:range|expression)$/;

/** Whether a reference ("$Sheet1.$A$1:.$B$2") names its rows (or columns) with a $, all of them. */
const fixedAlong = (ref: string, axis: Shift["axis"]): boolean => Array.from(ref.replace(/'(?:[^']|'')*'/g, "").matchAll(/\.(?:(\$?)([A-Z]{1,3})(?:(\$?)(\d+))?|(\$?)(\d+))(?![\w.])/gi)).every((m) => (axis === "col" ? !m[2] || !!m[1] : !(m[4] ?? m[6]) || !!(m[3] || m[5])));

/** A formula as Excel stores it in a file ("SUM(Data!A1:B2,3)") in OpenDocument's form ("SUM([$Data.A1:.B2];3)"), without "of:=". */
export function odfFormula(formula: string, sheetName: ReadonlyMap<string, string> = new Map()): string {
	// A reference to another sheet's deleted cells (Sheet1!#REF!) is just #REF!, as LibreOffice writes it.
	formula = formula.split(/("(?:[^"]|"")*")/).map((part, i) => i % 2 ? part : part.replace(/(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!#REF!/giu, "#REF!")).join("");
	const refs: string[] = [];
	const marked = mapRefs(formula, (t) => {
		if (t.sheet?.startsWith("[")) refuse("a formula that refers to another file");
		const odf = (n: string) => {
			const own = sheetName.get(n.toLowerCase()) ?? n;
			return /^[\p{L}_][\p{L}\p{N}_]*$/u.test(own) ? `$${own}` : `$'${own.replace(/'/g, "''")}'`;
		};
		const [a, b] = t.body.toUpperCase().split(":") as [string, string?];
		// Several sheets' cells (Sheet1:Sheet3!B1): OpenDocument names the first and last sheet at each end.
		const run = t.sheet?.split(":");
		if (run && run.length === 2) refs.push(`[${odf(run[0]!)}.${a}:${odf(run[1]!)}.${b ?? a}]`);
		else {
			const sheet = t.sheet === undefined ? "" : odf(t.sheet);
			refs.push(`[${sheet}.${a}${b === undefined ? "" : `:.${b}`}]`);
		}
		return `\uE000${refs.length - 1}\uE001`;
	});
	let out = "";
	let braces = 0;
	// For each open parenthesis, whether it lists a function's arguments; in one of its own, a comma joins ranges.
	const calls: boolean[] = [];
	let last = "";
	for (let i = 0; i < marked.length;) {
		const ch = marked[i]!;
		if (ch === '"') {
			let j = i + 1;
			while (j < marked.length && !(marked[j] === '"' && marked[j + 1] !== '"')) j += marked[j] === '"' ? 2 : 1;
			out += marked.slice(i, j + 1);
			i = j + 1;
			continue;
		}
		if (ch === "[" || ch === "'") refuse("a formula that refers to a table or another file");
		if (ch === "{") braces++;
		else if (ch === "}") braces--;
		if (ch === "(") calls.push(/[\p{L}\p{N}_.)]$/u.test(last));
		else if (ch === ")") calls.pop();
		if (!ch.trim() && !braces) {
			// Excel's intersection of two ranges is a space between them; OpenDocument's is "!".
			let j = i;
			while (j < marked.length && !marked[j]!.trim()) j++;
			const next = marked[j] ?? "", range = last === "\uE001" || last === ")";
			if ((range && /[\p{L}_\uE000(]/u.test(next)) || (/[\p{L}\p{N}_.]/u.test(last) && /[\p{L}_\uE000]/u.test(next))) {
				out += "!";
				last = "!";
			} else out += marked.slice(i, j);
			i = j;
			continue;
		}
		if (ch === ",") out += !braces && !calls.at(-1) ? "~" : ";";
		else if (ch === ";" && braces > 0) out += "|";
		else out += ch;
		if (ch.trim()) last = ch;
		i++;
	}
	// Function names, outside text in quotes.
	out = out.split(/("(?:[^"]|"")*")/).map((part, k) => k % 2 ? part : part
		.replace(/(^|[^\p{L}\p{N}_.])(?:_xlfn\.|_xlws\.)*([A-Za-z][A-Za-z0-9.]*)(?=\s*\()/gu, (_m, before: string, name: string) => before + odfName(name))
		.replace(/_xlpm\./g, "")).join("");
	return out.replace(/\uE000(\d+)\uE001/g, (_m, n: string) => refs[Number(n)]!);
}

// ---------- inserting and deleting rows and columns ----------

const CHART = "urn:oasis:names:tc:opendocument:xmlns:chart:1.0";
const ROW_GROUPS = /^table-(?:header-)?rows$|^table-row-group$/;
const COL_GROUPS = /^table-(?:header-)?columns$|^table-column-group$/;

function sheetTables(doc: Document): Element[] {
	const body = doc.getElementsByTagNameNS(OFFICE, "spreadsheet")[0];
	return body ? children(body).filter((t) => t.namespaceURI === TABLE && t.localName === "table") : [];
}

/** The content of each chart (and other object) the file embeds, by its path in the file. */
async function chartDocs(zip: JSZip, doc: Document, parseXml: ParseXml): Promise<Map<string, Document>> {
	const out = new Map<string, Document>();
	for (const obj of Array.from(doc.getElementsByTagNameNS(DRAW, "object"))) {
		const href = (obj.getAttributeNS(XLINK, "href") ?? "").replace(/^\.\//, "").replace(/\/$/, "");
		if (!href || /^[a-z]+:/i.test(href) || out.has(`${href}/content.xml`)) continue;
		const xml = await zip.file(`${href}/content.xml`)?.async("string");
		if (xml) out.set(`${href}/content.xml`, parseXml(xml.replace(/^\uFEFF/, "")));
	}
	return out;
}

const cellEls = (row: Element): Element[] => children(row).filter((c) => c.namespaceURI === TABLE && (c.localName === "table-cell" || c.localName === "covered-table-cell"));

/** The element named `local` in place of `el`, with its attributes and contents. */
function rename(el: Element, local: string): Element {
	const doc = el.ownerDocument;
	const out = doc.createElementNS(TABLE, el.prefix ? `${el.prefix}:${local}` : local);
	for (const a of Array.from(el.attributes)) {
		if (a.namespaceURI) out.setAttributeNS(a.namespaceURI, a.name, a.value);
		else out.setAttribute(a.name, a.value);
	}
	while (el.firstChild) out.appendChild(el.firstChild);
	el.parentNode!.replaceChild(out, el);
	return out;
}

/** The page breaks ("before", "after") a row's or column's style sets. */
function pageBreaks(docs: (Document | null)[], family: "table-row" | "table-column", name: string | null): string[] {
	const style = name && docs.flatMap((d) => (d ? Array.from(d.getElementsByTagNameNS(STYLE, "style")) : [])).find((s) => attr(s, STYLE, "family") === family && attr(s, STYLE, "name") === name);
	const props = style ? children(style).find((c) => c.localName === `${family}-properties`) : undefined;
	return props ? ["before", "after"].filter((k) => attr(props, FO, `break-${k}`) === "page") : [];
}

/**
 * Inserts or deletes rows or columns of `table` in the .ods file, and moves every reference to them across the file:
 * formulas, named ranges, validations, conditional formats, filters and sorts, print ranges, drawings' anchors and
 * charts' data, scenarios, consolidation settings, label ranges, sparklines and detective arrows. A scenario's sheet
 * changes with the sheet it's for, as in LibreOffice. What it can't move (a pivot table or array formula cut through, a
 * link to another file's cells cut through, a protected sheet) is refused.
 */
function shiftOds(doc: Document, stylesDoc: Document | null, charts: Document[], table: Element, s: Shift, scenario = false): void {
	const name = s.sheet;
	const row = s.axis === "row";
	const max = row ? MAX_ROW : MAX_COL;
	const end = s.at - s.count - 1;
	const onSheet = (text: string | null) => !!text && (text.match(/(?:'(?:[^']|'')*'|[^\s'])+/g) ?? []).some((r) => anchorSheet(/^(?:'(?:[^']|'')*'|[^':])+/.exec(r)?.[0] ?? "")?.toLowerCase() === name.toLowerCase());
	const all = (d: Document, ns: string, local: string) => Array.from(d.getElementsByTagNameNS(ns, local));
	const docs = [doc, ...stylesDoc ? [stylesDoc] : [], ...charts];

	// What can't be moved.
	// A scenario's sheet (Tools › Scenarios) follows the sheet it's for, which LibreOffice changes along with it.
	const tables = sheetTables(doc);
	const scenarioOf = (t: Element) => children(t).find((c) => c.namespaceURI === TABLE && c.localName === "scenario");
	if (!scenario && scenarioOf(table)) refuse("inserted or deleted rows or columns on a scenario's sheet");
	const scenarios: Element[] = [];
	for (let k = tables.indexOf(table) + 1; !scenario && k < tables.length && scenarioOf(tables[k]!); k++) scenarios.push(tables[k]!);
	for (const t of scenarios) {
		const own = attr(t, TABLE, "name") ?? "";
		const ranges = attr(scenarioOf(t)!, TABLE, "scenario-ranges");
		if (ranges && shiftList(ranges, own, { ...s, sheet: own }) === null) refuse("deleted all the cells of a scenario");
	}
	// A link to another file's cells (Sheet › Link to External Data) fills a block that can't be split.
	{
		let rr = 1;
		for (const el of walk(table, "table-row", ROW_GROUPS)) {
			let cc = 1;
			for (const cell of cellEls(el)) {
				const src = children(cell).find((c) => c.namespaceURI === TABLE && c.localName === "cell-range-source");
				if (src) {
					const span = count(attr(src, TABLE, row ? "last-row-spanned" : "last-column-spanned"));
					const lo = row ? rr : cc, hi = lo + span - 1;
					const split = s.count > 0 ? lo < s.at && hi >= s.at : !(hi < s.at || lo > end) && !(lo >= s.at && hi <= end);
					if (split) refuse("inserted or deleted rows or columns through a link to another file's cells");
				}
				cc += count(attr(cell, TABLE, "number-columns-repeated"));
			}
			rr += count(attr(el, TABLE, "number-rows-repeated"));
		}
	}
	// A pivot table moves with its sheet, but can't be cut through or lose what it reads, as in Excel.
	for (const p of all(doc, TABLE, "data-pilot-table")) {
		const target = attr(p, TABLE, "target-range-address");
		if (target && onSheet(target)) {
			const at = parseSpan(target, row);
			if (at && (s.count > 0 ? at[0] < s.at && at[1] >= s.at : !(at[1] < s.at || at[0] > end))) refuse("inserted or deleted rows or columns through a pivot table");
		}
		for (const src of all(doc, TABLE, "source-cell-range").filter((x) => p.contains(x))) {
			const range = attr(src, TABLE, "cell-range-address");
			if (range && onSheet(range) && shiftList(range, null, s) === null) refuse("deleted all the cells a pivot table reads");
		}
	}
	for (const t of sheetTables(doc)) {
		for (const c of all(doc, TABLE, "table-cell").filter((x) => t.contains(x))) {
			if (/^msoxl:/i.test(attr(c, TABLE, "formula") ?? "")) refuse("inserted or deleted rows or columns in a file with formulas in Excel's own form");
		}
	}

	// A protected sheet's rows and columns stay put, as LibreOffice and Excel keep them.
	if (attr(table, TABLE, "protected") === "true") refuse("inserted or deleted rows or columns on a protected sheet");
	// Old (Ctrl+Shift+Enter) array formulas fill a block that can't be split, as in Excel.
	{
		let rr = 1;
		for (const el of walk(table, "table-row", ROW_GROUPS)) {
			const rep = count(attr(el, TABLE, "number-rows-repeated"));
			let cc = 1;
			for (const cell of cellEls(el)) {
				const n = count(attr(cell, TABLE, "number-columns-repeated"));
				const mc = attr(cell, TABLE, "number-matrix-columns-spanned"), mr = attr(cell, TABLE, "number-matrix-rows-spanned");
				if (mc || mr) {
					const [lo, hi] = row ? [rr, rr + count(mr) - 1] : [cc, cc + count(mc) - 1];
					const split = s.count < 0 ? (lo < s.at && hi >= s.at) || (lo <= end && hi > end) : lo < s.at && hi >= s.at;
					if (split) refuse("inserted or deleted rows or columns through an array formula");
				}
				cc += n;
			}
			rr += rep;
		}
	}

	if (!scenario) homeValidations(doc);
	// A rule or check written for a cell that goes is written for the next one that stays, as its other cells have it.
	for (const el of s.count < 0 ? docs.flatMap((d) => Array.from(d.getElementsByTagNameNS("*", "*"))) : []) {
		if (el.namespaceURI === TABLE && NAMED.test(el.localName)) continue;
		for (const ns of [TABLE, CALCEXT, STYLE]) {
			const base = attr(el, ns, "base-cell-address");
			if (!base || !onSheet(base)) continue;
			const at = anchorLine(base, s.axis);
			if (at === null || at < s.at || at > end) continue;
			const by = end < max ? end + 1 - at : s.at - 1 - at;
			for (const [fns, local] of [[TABLE, "condition"], [TABLE, "expression"], [CALCEXT, "value"], [STYLE, "condition"]] as const) {
				const f = attr(el, fns, local);
				if (f) el.setAttributeNS(fns, attrName(el, fns, local), moveOdfFormula(f, row ? by : 0, row ? 0 : by));
			}
			el.setAttributeNS(ns, attrName(el, ns, "base-cell-address"), base.replace(row ? /\d+$/ : /[A-Z]+(?=\$?\d+$)/i, row ? String(at + by) : indexToCol(at + by)));
		}
	}
	// Pictures and charts in cells that go move to the next that stays, as in Excel, where only deleting them does.
	const adrift: { row: number; col: number; frames: Element[] }[] = [];
	if (s.count < 0) {
		let rr = 1;
		for (const el of walk(table, "table-row", ROW_GROUPS)) {
			let cc = 1;
			for (const cell of cellEls(el)) {
				const at = row ? rr : cc, frames = at >= s.at && at <= end ? children(cell).filter((c) => c.namespaceURI === DRAW) : [];
				if (frames.length) adrift.push({ row: row ? s.at : rr, col: row ? cc : s.at, frames });
				for (const f of frames) {
					const until = attr(f, TABLE, "end-cell-address"), last = until ? anchorLine(until, s.axis) : null;
					// One that ended in what goes too has no cell to end in, and keeps its size.
					if (last !== null && last <= end) for (const n of ["end-cell-address", "end-x", "end-y"]) f.removeAttributeNS(TABLE, n);
					if (attr(f, SVG, row ? "y" : "x")) f.setAttributeNS(SVG, attrName(f, SVG, row ? "y" : "x"), "0in");
				}
				cc += count(attr(cell, TABLE, "number-columns-repeated"));
			}
			rr += count(attr(el, TABLE, "number-rows-repeated"));
		}
	}

	// What LibreOffice is recording, taken before anything moves.
	const tracking = trackShift(doc, table, s);

	// Merged cells on the sheet, which grow and shrink with it as in Excel; one gone, or down to one cell, is no more.
	const merges: { r1: number; c1: number; r2: number; c2: number }[] = [];
	let r = 1;
	for (const el of walk(table, "table-row", ROW_GROUPS)) {
		const first = r;
		const rep = count(attr(el, TABLE, "number-rows-repeated"));
		let c = 1;
		for (const cell of cellEls(el)) {
			const n = count(attr(cell, TABLE, "number-columns-repeated"));
			const cs = count(attr(cell, TABLE, "number-columns-spanned")), rs = count(attr(cell, TABLE, "number-rows-spanned"));
			// A row that stands for several has its merges in each of them.
			if (cell.localName === "table-cell" && n === 1 && (cs > 1 || rs > 1)) for (let i = 0; i < (rs === 1 ? rep : 1); i++) {
				if (merges.length > 100_000) refuse("inserted or deleted rows or columns through that many merged cells");
				const r = first + i;
				const [lo, hi] = row ? [r, r + rs - 1] : [c, c + cs - 1];
				const moved = shiftSpan(lo, hi, s.at, s.count);
				if (moved && moved[0] <= max) {
					const m = row ? { r1: moved[0], r2: Math.min(moved[1], max), c1: c, c2: c + cs - 1 } : { r1: r, r2: r + rs - 1, c1: moved[0], c2: Math.min(moved[1], max) };
					if (m.r2 > m.r1 || m.c2 > m.c1) merges.push(m);
				}
			}
			c += n;
		}
		r += rep;
	}
	if (merges.reduce((n, m) => n + (m.r2 - m.r1 + 1) * (m.c2 - m.c1 + 1), 0) > 200_000) refuse("inserted or deleted rows or columns through merged cells that large");

	// Filters and sorts name their columns by place in their range, which moves when a column inside it does.
	if (!row) {
		for (const db of all(doc, TABLE, "database-range")) {
			const range = attr(db, TABLE, "target-range-address");
			if (!range || !onSheet(range)) continue;
			const before = parseCols(range);
			const after = shiftRange(range, null, s);
			if (!before || !after) continue;
			const now = parseCols(after)!;
			// A condition, sort key or subtotal on a deleted column goes, as Excel drops a deleted column's filter.
			const gone: Element[] = [];
			for (const el of Array.from(db.getElementsByTagNameNS(TABLE, "*"))) {
				for (const key of ["field-number", "group-by-field-number"]) {
					const v = attr(el, TABLE, key);
					if (v === null) continue;
					const moved = shiftSpan(before[0] + Number(v), before[0] + Number(v), s.at, s.count);
					if (moved) el.setAttributeNS(TABLE, attrName(el, TABLE, key), String(moved[0] - now[0]));
					else gone.push(el);
				}
			}
			for (const el of gone) {
				let parent = el.parentNode as Element | null;
				parent?.removeChild(el);
				// Empty and/or groups, filters, sorts and subtotal rules left behind go too.
				while (parent && parent !== db && !Array.from(parent.childNodes).some((n) => n.nodeType === 1)
					&& ["filter", "filter-and", "filter-or", "sort", "subtotal-rule", "subtotal-rules"].includes(parent.localName)) {
					const up = parent.parentNode as Element | null;
					up?.removeChild(parent);
					parent = up;
				}
			}
		}
	}

	// The rows or columns themselves.
	const counter = (local: string) => (el: Element, n: number) => {
		if (n === 1) el.removeAttributeNS(TABLE, local);
		else el.setAttributeNS(TABLE, attrName(el, TABLE, local), String(n));
	};
	const make = (local: string, rep: string) => (n: number): Element => {
		const el = doc.createElementNS(TABLE, `${doc.documentElement.lookupPrefix(TABLE) ?? "table"}:${local}`);
		if (n > 1) el.setAttributeNS(TABLE, attrName(el, TABLE, rep), String(n));
		if (local === "table-row") el.appendChild(make("table-cell", "number-columns-repeated")(1));
		return el;
	};
	/**
	 * Gives a row, column or cell that's put in the formats of the one before it, as LibreOffice and Excel do, and a check
	 * (Data Validation) that's on both sides of it.
	 */
	const likeBefore = (el: Element, before: Element, after: Element): void => {
		const take = (to: Element, name: string, value: string | null) => { if (value) to.setAttributeNS(TABLE, attrName(to, TABLE, name), value); };
		if (el.localName === "table-row") {
			while (el.firstChild) el.removeChild(el.firstChild);
			const next = cellEls(after), step = cellEls(before);
			let [i, j] = [0, 0], left = 0, right = 0;
			while (i < step.length) {
				if (!left) left = count(attr(step[i]!, TABLE, "number-columns-repeated"));
				if (!right && next[j]) right = count(attr(next[j]!, TABLE, "number-columns-repeated"));
				const n = right ? Math.min(left, right) : left, cell = make("table-cell", "number-columns-repeated")(n), check = attr(step[i]!, TABLE, "content-validation-name");
				take(cell, "style-name", attr(step[i]!, TABLE, "style-name"));
				if (check && next[j] && attr(next[j]!, TABLE, "content-validation-name") === check) take(cell, "content-validation-name", check);
				el.appendChild(cell);
				left -= n;
				if (!left) i++;
				if (right && !(right -= n)) j++;
			}
			take(el, "default-cell-style-name", attr(before, TABLE, "default-cell-style-name"));
			return;
		}
		take(el, "style-name", attr(before, TABLE, "style-name"));
		if (el.localName === "table-column" && pageBreaks(docs, "table-column", attr(before, TABLE, "style-name")).length) {
			// All but its page break, which stays where it was.
			const like = [doc, stylesDoc].flatMap((d) => (d ? all(d, STYLE, "style") : [])).find((x) => attr(x, STYLE, "family") === "table-column" && attr(x, STYLE, "name") === attr(before, TABLE, "style-name"))!;
			const own = like.cloneNode(true) as Element, taken = new Set(all(doc, STYLE, "style").map((x) => attr(x, STYLE, "name")));
			let k = 1;
			while (taken.has(`ingot-cb${k}`)) k++;
			own.setAttributeNS(STYLE, attrName(own, STYLE, "name"), `ingot-cb${k}`);
			const props = children(own).find((c) => c.localName === "table-column-properties");
			props?.setAttributeNS(FO, attrName(props, FO, "break-before"), "auto");
			props?.removeAttributeNS(FO, "break-after");
			const auto = all(doc, OFFICE, "automatic-styles")[0];
			auto?.appendChild(own);
			if (auto) take(el, "style-name", `ingot-cb${k}`);
		}
		if (el.localName === "table-column") take(el, "default-cell-style-name", attr(before, TABLE, "default-cell-style-name"));
		else if (attr(before, TABLE, "content-validation-name") === attr(after, TABLE, "content-validation-name")) take(el, "content-validation-name", attr(before, TABLE, "content-validation-name"));
	};
	/** The checks (Data Validation) on all of a column, which stay on all of it. */
	const throughout = ((): { c1: number; c2: number; name: string }[] => {
		if (!row) return [];
		const rows = walk(table, "table-row", ROW_GROUPS), length = rows.reduce((n, el) => n + count(attr(el, TABLE, "number-rows-repeated")), 0);
		let whole: { c1: number; c2: number; name: string }[] | null = null;
		for (const el of length === max ? rows.reverse() : []) {
			const here: { c1: number; c2: number; name: string }[] = [];
			let c1 = 1;
			for (const cell of cellEls(el)) {
				const n = count(attr(cell, TABLE, "number-columns-repeated")), name = attr(cell, TABLE, "content-validation-name");
				if (name) here.push({ c1, c2: c1 + n - 1, name });
				c1 += n;
			}
			whole = whole ? whole.flatMap((w) => here.filter((h) => h.name === w.name && h.c1 <= w.c2 && h.c2 >= w.c1).map((h) => ({ name: w.name, c1: Math.max(h.c1, w.c1), c2: Math.min(h.c2, w.c2) }))) : here;
			if (!whole.length) break;
		}
		return whole ?? [];
	})();
	/** Gives a row that's put in first, or last, only those checks; `like` is one beside it. */
	const onlyChecks = (el: Element, like: Element): void => {
		if (!throughout.length) return;
		while (el.firstChild) el.removeChild(el.firstChild);
		let c = 1;
		const width = cellEls(like).reduce((n, x) => n + count(attr(x, TABLE, "number-columns-repeated")), 0);
		for (const w of [...throughout].sort((a, b) => a.c1 - b.c1)) {
			if (w.c1 > c) el.appendChild(make("table-cell", "number-columns-repeated")(w.c1 - c));
			const cell = make("table-cell", "number-columns-repeated")(w.c2 - w.c1 + 1);
			cell.setAttributeNS(TABLE, attrName(cell, TABLE, "content-validation-name"), w.name);
			el.appendChild(cell);
			c = w.c2 + 1;
		}
		if (c <= width) el.appendChild(make("table-cell", "number-columns-repeated")(width - c + 1));
	};
	/** Inserts or deletes in a line of elements each covering `rep` places. */
	const line = (els: () => Element[], local: string, rep: string, limit: number) => {
		const total = els().reduce((n, el) => n + count(attr(el, TABLE, rep)), 0);
		if (s.at > total) return;
		const runs = new Runs(runsOf(els(), rep), make(local, rep), () => { throw new Error("no line"); }, counter(rep));
		if (s.count > 0) {
			const at = runs.at(s.at), list = els(), before = list[list.indexOf(at) - 1];
			const added = make(local, rep)(s.count);
			if (before) likeBefore(added, before, at);
			else if (local === "table-row") onlyChecks(added, at);
			at.parentNode!.insertBefore(added, at);
			// What's pushed past the end of the sheet drops off (Ingot has already refused it if anything there had data).
			let over = total + s.count - limit;
			for (const el of els().reverse()) {
				if (over <= 0) break;
				const n = count(attr(el, TABLE, rep));
				if (n > over) {
					counter(rep)(el, n - over);
					over = 0;
				} else {
					el.parentNode!.removeChild(el);
					over -= n;
				}
			}
		} else {
			const last = Math.min(end, total);
			runs.at(s.at);
			runs.at(last);
			let at = 1;
			for (const el of els()) {
				const n = count(attr(el, TABLE, rep));
				if (at >= s.at && at <= last) el.parentNode!.removeChild(el);
				at += n;
			}
			const tail = els().at(-1);
			if (local === "table-row" && throughout.length && tail) {
				const added = make(local, rep)(last - s.at + 1);
				onlyChecks(added, tail);
				tail.parentNode!.insertBefore(added, tail.nextSibling);
			}
		}
	};
	if (row) line(() => walk(table, "table-row", ROW_GROUPS), "table-row", "number-rows-repeated", MAX_ROW);
	else {
		line(() => walk(table, "table-column", COL_GROUPS), "table-column", "number-columns-repeated", MAX_COL);
		for (const el of walk(table, "table-row", ROW_GROUPS)) line(() => cellEls(el), "table-cell", "number-columns-repeated", MAX_COL);
	}
	// A group left with nothing in it goes.
	for (const g of Array.from(table.getElementsByTagNameNS(TABLE, "*")).reverse()) {
		if ((ROW_GROUPS.test(g.localName) || COL_GROUPS.test(g.localName)) && !children(g).some((c) => c.namespaceURI === TABLE)) g.parentNode?.removeChild(g);
	}
	if (!walk(table, "table-row", ROW_GROUPS).length) table.appendChild(make("table-row", "number-rows-repeated")(1));

	// The merges, where they are now.
	const rowRuns = new Runs(runsOf(walk(table, "table-row", ROW_GROUPS), "number-rows-repeated"), make("table-row", "number-rows-repeated"), () => [table, null], counter("number-rows-repeated"));
	const cellRuns = new Map<Element, Runs>();
	const cellAt = (rr: number, cc: number): Element => {
		const el = rowRuns.at(rr);
		let runs = cellRuns.get(el);
		if (!runs) cellRuns.set(el, runs = new Runs(runsOf(cellEls(el), "number-columns-repeated"), make("table-cell", "number-columns-repeated"), () => [el, null], counter("number-columns-repeated")));
		return runs.at(cc);
	};
	for (const { row: rr, col: cc, frames } of adrift) {
		const length = (els: Element[], rep: string) => els.reduce((n, el) => n + count(attr(el, TABLE, rep)), 0);
		// The one before, when what went was the sheet's last.
		const y = row ? Math.max(1, Math.min(rr, length(walk(table, "table-row", ROW_GROUPS), "number-rows-repeated"))) : rr;
		const x = row ? cc : Math.max(1, Math.min(cc, MAX_COL, Math.max(length(walk(table, "table-column", COL_GROUPS), "number-columns-repeated"), length(cellEls(rowRuns.at(rr)), "number-columns-repeated"))));
		for (const f of frames) cellAt(y, x).appendChild(f);
	}
	/** A cell as the other kind (covered or not); the row's cells are counted afresh after. */
	const swap = (el: Element, local: string): Element => {
		cellRuns.delete(el.parentNode as Element);
		return rename(el, local);
	};
	for (const c of all(doc, TABLE, "table-cell").filter((x) => table.contains(x))) {
		c.removeAttributeNS(TABLE, "number-columns-spanned");
		c.removeAttributeNS(TABLE, "number-rows-spanned");
	}
	const inMerge = (rr: number, cc: number) => merges.some((m) => rr >= m.r1 && rr <= m.r2 && cc >= m.c1 && cc <= m.c2);
	for (const m of merges) {
		for (let rr = m.r1; rr <= m.r2; rr++) {
			for (let cc = m.c1; cc <= m.c2; cc++) {
				let el = cellAt(rr, cc);
				const anchor = rr === m.r1 && cc === m.c1;
				if (anchor && el.localName !== "table-cell") el = swap(el, "table-cell");
				if (!anchor && el.localName !== "covered-table-cell") swap(el, "covered-table-cell");
				if (anchor) {
					if (m.c2 > m.c1) el.setAttributeNS(TABLE, attrName(el, TABLE, "number-columns-spanned"), String(m.c2 - m.c1 + 1));
					if (m.r2 > m.r1) el.setAttributeNS(TABLE, attrName(el, TABLE, "number-rows-spanned"), String(m.r2 - m.r1 + 1));
				}
			}
		}
	}
	// A covered cell outside every merge now shows.
	r = 1;
	for (const el of walk(table, "table-row", ROW_GROUPS)) {
		const rep = count(attr(el, TABLE, "number-rows-repeated"));
		let c = 1;
		for (const cell of cellEls(el)) {
			const n = count(attr(cell, TABLE, "number-columns-repeated"));
			if (cell.localName === "covered-table-cell") {
				let inside = false;
				for (let k = 0; k < Math.min(rep, 2000) && !inside; k++) for (let j = 0; j < Math.min(n, 2000) && !inside; j++) inside = inMerge(r + k, c + j);
				if (!inside) swap(cell, "table-cell");
				else if (rep > 1 || n > 1) {
					// Partly inside: one cell at a time.
					for (let k = 0; k < rep; k++) for (let j = 0; j < n; j++) if (!inMerge(r + k, c + j)) {
						const one = cellAt(r + k, c + j);
						if (one.localName === "covered-table-cell") swap(one, "table-cell");
					}
				}
			}
			c += n;
		}
		r += rep;
	}

	// References across the file.
	const ownTable = (el: Element): string | null => {
		for (let p: Node | null = el; p; p = p.parentNode) {
			const e = p as Element;
			if (e.namespaceURI === TABLE && e.localName === "table") return attr(e, TABLE, "name");
		}
		return null;
	};
	// The record of changes moves its own way (trackShift).
	const recorded = new Set(Array.from(trackedChanges(doc)?.el.getElementsByTagNameNS("*", "*") ?? []));
	for (const d of docs) {
		for (const el of Array.from(d.getElementsByTagNameNS("*", "*"))) {
			if (!el.attributes.length || recorded.has(el)) continue;
			const own = d === doc ? ownTable(el) : null;
			const base = attr(el, TABLE, "base-cell-address") ?? attr(el, CALCEXT, "base-cell-address") ?? attr(el, STYLE, "base-cell-address");
			const near = base ? anchorSheet(base) ?? own : own;
			for (const a of Array.from(el.attributes)) {
				const ns = a.namespaceURI, local = a.localName ?? a.name;
				const set = (v: string) => el.setAttributeNS(ns, a.name, v);
				if (ns === TABLE && local === "formula") set(shiftOdfFormula(a.value, own, s));
				// What's relative in a name is so far from the cell that uses it, whatever moves.
				else if (ns === TABLE && NAMED.test(el.localName) && local === "base-cell-address") continue;
				else if (ns === TABLE && el.localName === "named-expression" && local === "expression") set(mapBrackets(a.value, (r) => (fixedAlong(r, s.axis) ? shiftRange(r, near, s) : r)));
				else if (ns === TABLE && el.localName === "named-range" && local === "cell-range-address" && !fixedAlong(a.value, s.axis)) continue;
				else if ((ns === TABLE && (local === "expression" || local === "condition")) || (ns === CALCEXT && local === "value") || (ns === STYLE && local === "condition")) set(shiftOdfFormula(a.value, near, s));
				else if (local === "base-cell-address" && (ns === TABLE || ns === CALCEXT || ns === STYLE)) set(shiftAnchor(a.value, own, s));
				else if (ns === TABLE && local === "end-cell-address") set(shiftAnchor(a.value, own, s));
				else if (ns === TABLE && local === "print-ranges") {
					const v = shiftList(a.value, own, s);
					if (v === null) el.removeAttributeNS(ns, local);
					else set(v);
				} else if ((ns === TABLE && local === "target-range-address") || (ns === CALCEXT && local === "target-range-address")) {
					const v = shiftList(a.value, own, s);
					// A conditional format or database range whose cells all went goes with them.
					if (v === null) el.parentNode?.removeChild(el);
					else set(v);
				} else if (ns === TABLE && local === "cell-range-address" && el.localName === "named-range") {
					const v = shiftList(a.value, own, s);
					// A named range whose cells all went is #REF!, as LibreOffice and Excel leave it.
					set(v ?? "#REF!");
				} else if ((ns === TABLE && (local === "cell-range-address" || local === "condition-source-range-address")) || (ns === DRAW && local === "notify-on-update-of-ranges") || (ns === CHART && (local === "values-cell-range-address" || local === "label-cell-address"))) {
					const v = shiftList(a.value, own, s);
					if (v !== null) set(v);
					// A chart series whose cells all went goes too, as does a detective's arrow to them; a label, categories
					// or the like without cells is left out.
					else if ((ns === CHART && local === "values-cell-range-address" && el.localName === "series") || (ns === TABLE && el.localName === "highlighted-range")) el.parentNode?.removeChild(el);
					else el.removeAttributeNS(ns, local);
				} else if (ns === TABLE && local === "buttons") {
					// A pivot table's filter buttons, by cell.
					const v = shiftList(a.value, own, s);
					if (v === null) el.removeAttributeNS(ns, local);
					else set(v);
				} else if (ns === TABLE && local === "scenario-ranges") set(shiftList(a.value, own, s) ?? a.value);
				else if (ns === TABLE && el.localName === "consolidation" && local === "source-cell-range-addresses") {
					// Data › Consolidate's last settings: without any of its sources left, they go.
					const v = shiftList(a.value, own, s);
					if (v === null) el.parentNode?.removeChild(el);
					else set(v);
				} else if (ns === TABLE && el.localName === "consolidation" && local === "target-cell-address") set(shiftAnchor(a.value, own, s));
				else if (ns === TABLE && el.localName === "label-range" && (local === "label-cell-range-address" || local === "data-cell-range-address")) {
					// A label range (Sheet › Named Ranges › Labels) whose labels or data all went goes with them.
					const v = shiftRange(a.value, own, s);
					if (v === null) el.parentNode?.removeChild(el);
					else set(v);
				} else if (ns === CALCEXT && el.localName === "sparkline" && (local === "cell-address" || local === "data-range")) {
					// A sparkline goes with its cell, or when all it draws went.
					const v = local === "cell-address" ? shiftRange(a.value, own, s) : shiftList(a.value, own, s);
					if (v === null) el.parentNode?.removeChild(el);
					else set(v);
				}
			}
		}
	}
	tracking?.finish();
	// Emptied containers go: label ranges, a group's sparklines, a sheet's sparkline groups.
	for (const el of [...all(doc, TABLE, "label-ranges"), ...all(doc, CALCEXT, "sparklines"), ...all(doc, CALCEXT, "sparkline-group"), ...all(doc, CALCEXT, "sparkline-groups")]) {
		if (!children(el).length || (el.localName === "sparkline-group" && !children(el).some((c) => c.localName === "sparklines"))) el.parentNode?.removeChild(el);
	}
	// The scenarios' sheets, after the sheet they're for.
	for (const t of scenarios) shiftOds(doc, stylesDoc, charts, t, { ...s, sheet: attr(t, TABLE, "name") ?? "" }, true);
}

/** The first and last row (or column) of a range address, or null. */
function parseSpan(range: string, rows: boolean): [number, number] | null {
	const m = /\.\$?([A-Za-z]{1,3})\$?(\d+)(?::(?:[^.]*)\.\$?([A-Za-z]{1,3})\$?(\d+))?/.exec(range);
	if (!m) return null;
	if (!rows) return parseCols(range);
	return [Number(m[2]), Number(m[4] ?? m[2])];
}

/** The first and last column of a range address, or null. */
function parseCols(range: string): [number, number] | null {
	const m = /\.\$?([A-Za-z]{1,3})\$?\d*(?::(?:[^.]*)\.\$?([A-Za-z]{1,3}))?/.exec(range);
	if (!m) return null;
	const toIndex = (c: string) => [...c.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
	return [toIndex(m[1]!), toIndex(m[2] ?? m[1]!)];
}

/** An attribute's qualified name as the element's document writes the namespace. */
function attrName(el: Element, ns: string, local: string): string {
	const prefix = el.ownerDocument.documentElement.lookupPrefix(ns) ?? el.lookupPrefix(ns);
	return prefix ? `${prefix}:${local}` : local;
}

/** The .ods file with only the rows or columns in `shift` inserted or deleted (for tests: what saveOds compares with). */
export async function shiftOdsFile(original: Uint8Array, shift: Shift, parseXml: ParseXml, serialize: (doc: Document) => string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(original);
	const doc = parseXml((await zip.file("content.xml")!.async("string")).replace(/^\uFEFF/, ""));
	const stylesXml = await zip.file("styles.xml")?.async("string");
	const stylesDoc = stylesXml ? parseXml(stylesXml.replace(/^\uFEFF/, "")) : null;
	const tables = sheetTables(doc);
	const names = sheetNames(tables.map((t, i) => attr(t, TABLE, "name") ?? `Sheet${i + 1}`));
	const k = names.findIndex((n) => n.toLowerCase() === shift.sheet.toLowerCase());
	const charts = await chartDocs(zip, doc, parseXml);
	shiftOds(doc, stylesDoc, [...charts.values()], tables[k]!, { ...shift, sheet: attr(tables[k]!, TABLE, "name") ?? names[k]! });
	zip.file("content.xml", serialize(doc));
	if (stylesDoc) zip.file("styles.xml", serialize(stylesDoc));
	for (const [path, d] of charts) zip.file(path, serialize(d));
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}
