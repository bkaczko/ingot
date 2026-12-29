import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { ColumnFilter, FilterError, FilterLooks, columnValues, hiddenBy, inPeriod, meets, readAutoFilter, rowsForList, saveFilter, tickedDates } from "../src/filter";
import { smallBook } from "./small-book";
import type { Cell, Sheet } from "../src/xlsx";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const budget = () => new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));

test("reads which values each filtered column shows, and other kinds as other", () => {
	const f = readAutoFilter('<autoFilter ref="B2:D9"><filterColumn colId="0"><filters blank="1"><filter val="a &amp; b"/><filter val="2"/></filters></filterColumn><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="3"/></customFilters></filterColumn></autoFilter>')!;
	assert.deepEqual(f.range, { r1: 2, c1: 2, r2: 9, c2: 4 });
	assert.deepEqual(f.columns.get(2), { values: ["a & b", "2"], blank: true });
	assert.deepEqual(f.columns.get(4), { custom: [{ op: "greaterThan", val: "3" }], and: false });
	assert.equal(readAutoFilter('<autoFilter ref="A1:C3"/>')!.columns.size, 0);
});

test("adds a filter, filters a column, and removes the filter, hiding and showing rows", async () => {
	let wb = await readWorkbook(budget(), parseXml);
	let sheet = wb.sheets[0]!;
	const range = { r1: 1, c1: 1, r2: 4, c2: 5 };
	let bytes = await saveFilter(budget(), sheet, { range, columns: new Map() }, { add: true }, parseXml, serialize);
	let xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(xml, /<autoFilter ref="A1:E4"\/>/);
	assert.match(await (await JSZip.loadAsync(bytes)).file("xl/workbook.xml")!.async("string"), /<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Budget!\$A\$1:\$E\$4<\/definedName>/);
	wb = await readWorkbook(bytes, parseXml);
	sheet = wb.sheets[0]!;
	const f = sheet.autoFilters![0]!;
	assert.deepEqual(columnValues(sheet, f, 1), { values: ["Food", "Fun", "Rent"], blank: false });
	// Show only Rent and Fun.
	bytes = await saveFilter(bytes, sheet, f, { columns: new Map([[1, { values: ["rent", "FUN"], blank: false }]]) }, parseXml, serialize);
	wb = await readWorkbook(bytes, parseXml);
	sheet = wb.sheets[0]!;
	assert.deepEqual([...sheet.hiddenRows!], [3]);
	assert.deepEqual(sheet.filters, [[1, 4]]);
	assert.deepEqual(sheet.autoFilters![0]!.columns.get(1), { values: ["rent", "FUN"], blank: false });
	// Removing it shows the row again, and takes the hidden name away.
	bytes = await saveFilter(bytes, sheet, sheet.autoFilters![0]!, { remove: true }, parseXml, serialize);
	wb = await readWorkbook(bytes, parseXml);
	assert.equal(wb.sheets[0]!.autoFilters, undefined);
	assert.equal(wb.sheets[0]!.hiddenRows?.size ?? 0, 0);
	xml = await (await JSZip.loadAsync(bytes)).file("xl/workbook.xml")!.async("string");
	assert.doesNotMatch(xml, /_FilterDatabase/);
});

test("refuses to work out a filter with a column filtered some other way", async () => {
	const sheet = (await readWorkbook(budget(), parseXml)).sheets[0]!;
	const f = readAutoFilter('<autoFilter ref="A1:E4"><filterColumn colId="3"><colorFilter dxfId="0"/></filterColumn></autoFilter>')!;
	assert.throws(() => hiddenBy(sheet, f), FilterError);
});

const sheetOf = (rows: (string | number | null)[][], fmt?: (v: number) => string): Sheet => {
	const cells = new Map<string, { value: string | number; text: string }>();
	rows.forEach((r, i) => r.forEach((v, j) => {
		if (v !== null) cells.set(`${"ABC"[j]}${i + 1}`, { value: v, text: typeof v === "number" && fmt ? fmt(v) : String(v) });
	}));
	return { name: "S", rows: rows.length, cols: 3, cells } as unknown as Sheet;
};

test("a column's list has the values in the rows the other columns' filters show, as Excel's", () => {
	const sheet = sheetOf([["Fruit", "Size"], ["Apple", "S"], ["Pear", "M"], ["Plum", "S"], ["Kiwi", "L"], ["Apple", "M"], [null, "L"]]);
	const range = { r1: 1, c1: 1, r2: 7, c2: 2 };
	const list = (col: number, columns: [number, ColumnFilter][]) => {
		const f = { range, columns: new Map(columns) };
		return columnValues(sheet, f, col, rowsForList(sheet, f, col));
	};
	const fruit: [number, ColumnFilter] = [1, { values: ["Apple", "Pear"], blank: false }], small: [number, ColumnFilter] = [2, { values: ["S"], blank: false }];
	assert.deepEqual(list(2, [fruit]), { values: ["M", "S"], blank: false });
	// Its own filter doesn't shorten its list.
	assert.deepEqual(list(1, [fruit]), { values: ["Apple", "Kiwi", "Pear", "Plum"], blank: true });
	assert.deepEqual(list(1, [fruit, small]), { values: ["Apple", "Plum"], blank: false });
	assert.deepEqual(list(1, [[2, { values: ["L"], blank: false }]]), { values: ["Kiwi"], blank: true });
	// A filter Ingot can't work out leaves the whole list.
	assert.equal(list(1, [[2, { other: true } as unknown as ColumnFilter]]).values.length, 4);
});

test("conditions, top 10, average and date groups work out which rows show, as Excel does", () => {
	const sheet = sheetOf([["Name", "Amount"], ["Apple pie", 120], ["apricot", 45], ["Banana", 300], ["Cherry", 80], [null, 10], ["Date", "n/a"]]);
	const shows = (col: number, cf: ColumnFilter) => hiddenBy(sheet, { range: { r1: 1, c1: 1, r2: 7, c2: 2 }, columns: new Map([[col, cf]]) }).show;
	assert.deepEqual(shows(2, { custom: [{ op: "greaterThan", val: "100" }], and: false }), [2, 4]);
	assert.deepEqual(shows(2, { custom: [{ op: "greaterThanOrEqual", val: "45" }, { op: "lessThan", val: "120" }], and: true }), [3, 5]);
	assert.deepEqual(shows(2, { custom: [{ op: "lessThan", val: "20" }, { op: "greaterThan", val: "250" }], and: false }), [4, 6]);
	assert.deepEqual(shows(1, { custom: [{ op: "equal", val: "ap*" }], and: false }), [2, 3]);
	assert.deepEqual(shows(1, { custom: [{ op: "notEqual", val: "*an*" }], and: false }), [2, 3, 5, 6, 7]);
	assert.deepEqual(shows(1, { custom: [{ op: "equal", val: "?herry" }], and: false }), [5]);
	assert.deepEqual(shows(1, { custom: [{ op: "equal", val: "" }], and: false }), [6]);
	assert.deepEqual(shows(1, { custom: [{ op: "greaterThan", val: "b" }], and: false }), [4, 5, 7]);
	assert.deepEqual(shows(2, { top10: { top: true, percent: false, val: 2 } }), [2, 4]);
	assert.deepEqual(shows(2, { top10: { top: false, percent: true, val: 40 } }), [3, 6]);
	assert.deepEqual(shows(2, { dynamic: "aboveAverage" }), [2, 4]);
	assert.deepEqual(shows(2, { dynamic: "belowAverage" }), [3, 5, 6]);
	assert.equal(meets({ value: 5, text: "5" }, { op: "equal", val: "5" }), true);
	// Wildcards match text only, as in Excel: "begins with 1" leaves out 123.
	assert.equal(meets({ value: 123, text: "123" }, { op: "equal", val: "1*" }), false);
	assert.equal(meets({ value: "123", text: "123" }, { op: "equal", val: "1*" }), true);
	assert.equal(meets({ value: 123, text: "123" }, { op: "notEqual", val: "*2*" }), true);
	assert.equal(meets({ value: "5", text: "5" }, { op: "greaterThan", val: "4" }), false);

	// 46023 is 1 January 2026; 46068 is 15 February 2026; 45658 is 1 January 2025.
	const dates = sheetOf([["When"], [46023], [46068], [45658]], (v) => String(v));
	const f = readAutoFilter('<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><dateGroupItem year="2026" month="2" dateTimeGrouping="month"/><dateGroupItem year="2025" dateTimeGrouping="year"/></filters></filterColumn></autoFilter>')!;
	assert.deepEqual(f.columns.get(1), { values: [], blank: false, dates: [{ grouping: "month", year: 2026, month: 2 }, { grouping: "year", year: 2025 }] });
	assert.deepEqual(hiddenBy(dates, f).show, [3, 4]);
	// Only cells shown as dates are in a date group.
	assert.deepEqual(hiddenBy(dates, f, false, (c) => c.value !== 45658).show, [3]);
	// Serial 60 is Excel's 29 February 1900.
	const leap = readAutoFilter('<autoFilter ref="A1:A3"><filterColumn colId="0"><filters><dateGroupItem year="1900" month="2" day="29" dateTimeGrouping="day"/></filters></filterColumn></autoFilter>')!;
	assert.deepEqual(hiddenBy(sheetOf([["When"], [60], [61]]), leap).show, [2]);
});

test("conditions, top 10 and average filters are saved as Excel writes them, and read back", async () => {
	let bytes = budget();
	let sheet = (await readWorkbook(bytes, parseXml)).sheets[0]!;
	const range = { r1: 1, c1: 1, r2: 4, c2: 5 };
	bytes = await saveFilter(bytes, sheet, { range, columns: new Map() }, { add: true }, parseXml, serialize);
	sheet = (await readWorkbook(bytes, parseXml)).sheets[0]!;
	const save = async (cf: ColumnFilter) => {
		const out = await saveFilter(bytes, sheet, sheet.autoFilters![0]!, { columns: new Map([[2, cf]]) }, parseXml, serialize);
		const s = (await readWorkbook(out, parseXml)).sheets[0]!;
		const xml = await (await JSZip.loadAsync(out)).file("xl/worksheets/sheet1.xml")!.async("string");
		return { hidden: [...s.hiddenRows ?? []], back: s.autoFilters![0]!.columns.get(2), xml: /<filterColumn[\s\S]*<\/filterColumn>/.exec(xml)?.[0] };
	};
	let r = await save({ custom: [{ op: "greaterThan", val: "300" }, { op: "lessThan", val: "1000" }], and: true });
	assert.deepEqual(r.hidden, [2, 4]);
	assert.equal(r.xml, '<filterColumn colId="1"><customFilters and="1"><customFilter operator="greaterThan" val="300"/><customFilter operator="lessThan" val="1000"/></customFilters></filterColumn>');
	assert.deepEqual(r.back, { custom: [{ op: "greaterThan", val: "300" }, { op: "lessThan", val: "1000" }], and: true });
	r = await save({ top10: { top: false, percent: false, val: 1 } });
	assert.deepEqual(r.hidden, [2, 3]);
	assert.equal(r.xml, '<filterColumn colId="1"><top10 top="0" val="1" filterVal="200"/></filterColumn>');
	r = await save({ dynamic: "aboveAverage" });
	assert.deepEqual(r.hidden, [3, 4]);
	assert.match(r.xml!, /<dynamicFilter type="aboveAverage" val="706.8333/);
	assert.deepEqual(r.back, { dynamic: "aboveAverage" });
});

test("date periods, as Excel works them out on the day", () => {
	const today: [number, number, number] = [2026, 12, 19]; // a Saturday
	const at = (y: number, m: number, d: number) => [y, m, d, 0, 0, 0];
	assert.ok(inPeriod(at(2026, 12, 19), "today", today));
	assert.ok(inPeriod(at(2026, 12, 18), "yesterday", today));
	assert.ok(inPeriod(at(2026, 12, 20), "tomorrow", today));
	// Weeks run Sunday to Saturday.
	assert.ok(inPeriod(at(2026, 12, 13), "thisWeek", today));
	assert.ok(!inPeriod(at(2026, 12, 12), "thisWeek", today));
	assert.ok(inPeriod(at(2026, 12, 12), "lastWeek", today));
	assert.ok(inPeriod(at(2026, 12, 20), "nextWeek", today));
	assert.ok(inPeriod(at(2027, 1, 5), "nextMonth", today));
	assert.ok(inPeriod(at(2026, 11, 30), "lastMonth", today));
	assert.ok(inPeriod(at(2026, 10, 1), "thisQuarter", today));
	assert.ok(inPeriod(at(2027, 2, 1), "nextQuarter", today));
	assert.ok(inPeriod(at(2025, 7, 1), "lastYear", today));
	assert.ok(inPeriod(at(2026, 12, 19), "yearToDate", today));
	assert.ok(!inPeriod(at(2026, 12, 20), "yearToDate", today));
	assert.ok(inPeriod(at(2019, 5, 2), "Q2", today));
	assert.ok(inPeriod(at(2019, 5, 2), "M5", today));
	assert.ok(!inPeriod(at(2019, 5, 2), "M6", today));
});

test("a filter by font colour keeps the colour as Excel does, and tells Automatic from black", async () => {
	const ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const book = async (dxf: string, filter: string) => {
		const zip = new JSZip();
		zip.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
		zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
		zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`);
		zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
		zip.file("xl/styles.xml", `<?xml version="1.0"?><styleSheet ${ns}><fonts count="3"><font><sz val="11"/></font><font><color rgb="FFFF0000"/><sz val="11"/></font><font><color rgb="FF000000"/><sz val="11"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><cellXfs count="3"><xf/><xf fontId="1" applyFont="1"/><xf fontId="2" applyFont="1"/></cellXfs>${dxf}</styleSheet>`);
		// Red, Automatic, black, red.
		const rows = [1, 0, 2, 1].map((s, i) => `<row r="${i + 2}"><c r="A${i + 2}" s="${s}" t="inlineStr"><is><t>t${i + 2}</t></is></c></row>`).join("");
		zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>T</t></is></c></row>${rows}</sheetData><autoFilter ref="A1:A5">${filter}</autoFilter></worksheet>`);
		return zip.generateAsync({ type: "uint8array" });
	};
	const looksOf = (wb: Awaited<ReturnType<typeof readWorkbook>>): FilterLooks => ({
		at: (row) => ({ color: wb.styles?.[wb.sheets[0]!.cells.get(`A${row}`)?.style ?? 0]?.color }),
		dxf: (id) => { const d = wb.dxfs?.[id]; return d && { fill: d.solidFill ?? d.fill, color: d.solidFill ?? d.color }; },
	});
	// Excel keeps a font colour to filter by as a fill's foreground.
	const excel = await readWorkbook(await book('<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/><bgColor rgb="FFFF0000"/></patternFill></fill></dxf></dxfs>', '<filterColumn colId="0"><colorFilter dxfId="0" cellColor="0"/></filterColumn>'), parseXml);
	const sheet = excel.sheets[0]!;
	assert.deepEqual(hiddenBy(sheet, sheet.autoFilters![0]!, false, () => false, looksOf(excel)).show, [2, 5]);
	// Saved: red as Excel keeps it, and Automatic as Excel's Automatic, which leaves out the black text.
	const plain = await book("", "");
	const plainWb = await readWorkbook(plain, parseXml);
	const f = plainWb.sheets[0]!.autoFilters![0]!;
	for (const [css, rgb, show] of [["#ff0000", 'rgb="FFFF0000"', [2, 5]], [null, 'auto="1"', [3]]] as const) {
		const out = await saveFilter(plain, plainWb.sheets[0]!, f, { columns: new Map([[1, { color: { cell: false, css } }]]) }, parseXml, serialize, false, () => false, looksOf(plainWb));
		const styles = await (await JSZip.loadAsync(out)).file("xl/styles.xml")!.async("string");
		assert.match(styles, new RegExp(`<dxf><fill><patternFill patternType="solid"><fgColor ${rgb}/><bgColor ${rgb}/></patternFill></fill></dxf>`));
		const again = await readWorkbook(out, parseXml);
		assert.deepEqual(hiddenBy(again.sheets[0]!, again.sheets[0]!.autoFilters![0]!, false, () => false, looksOf(again)).show, show);
	}
});

test("reads, works out and saves filters by date period, colour and icon", async () => {
	const af = readAutoFilter(`<autoFilter ref="A1:C5"><filterColumn colId="0"><dynamicFilter type="thisMonth" val="46357" maxVal="46388"/></filterColumn><filterColumn colId="1"><colorFilter dxfId="0"/></filterColumn><filterColumn colId="2"><iconFilter iconSet="3Arrows" iconId="2"/></filterColumn></autoFilter>`)!;
	assert.deepEqual(af.columns.get(1), { period: "thisMonth" });
	assert.deepEqual(af.columns.get(2), { color: { cell: true, dxf: 0 } });
	assert.deepEqual(af.columns.get(3), { icon: { set: "3Arrows", id: 2 } });
	assert.deepEqual(readAutoFilter(`<autoFilter ref="A1:A2"><filterColumn colId="0"><colorFilter dxfId="3" cellColor="0"/></filterColumn></autoFilter>`)!.columns.get(1), { color: { cell: false, dxf: 3 } });
	const cell = (value: number | string, text = String(value)): Cell => ({ value, text });
	const sheet: Sheet = { name: "S", rows: 5, cols: 3, cells: new Map([
		["A2", cell(46370)], ["A3", cell(46340)], ["A4", cell(46375)], ["A5", cell(46376)],
		["B2", cell("x")], ["B3", cell("y")], ["B4", cell("z")], ["B5", cell("w")],
	]) };
	const fill: Record<number, string> = { 2: "#FFFF00", 4: "#ffff00", 5: "#00ff00" };
	const icon: Record<number, number> = { 2: 2, 3: 2, 4: 2, 5: 0 };
	const looks: FilterLooks = {
		at: (row, col) => (col === 2 ? { fill: fill[row] } : col === 3 ? (icon[row] === undefined ? {} : { icon: { set: "3Arrows", id: icon[row]! } }) : {}),
		dxf: (id) => (id === 0 ? { fill: "#ffff00" } : undefined),
	};
	// 19 December 2026: A2 (46370 = 13 Dec), A4, A5 are this month; A3 is November.
	const hidden = hiddenBy(sheet, af, false, () => true, looks, new Date(2026, 11, 19));
	assert.deepEqual(hidden.show, [2, 4]);
	assert.deepEqual(hidden.hide, [3, 5]);
	assert.throws(() => hiddenBy(sheet, af, false, () => true), FilterError);
	// Saved: a new colour gets its format added to the styles, as Excel's.
	const zip = new JSZip();
	zip.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
	zip.file("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
	zip.file("xl/workbook.xml", '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>');
	zip.file("xl/_rels/workbook.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
	zip.file("xl/styles.xml", '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="1"><xf/></cellXfs></styleSheet>');
	zip.file("xl/worksheets/sheet1.xml", '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><autoFilter ref="A1:C5"/></worksheet>');
	const columns = new Map<number, ColumnFilter>([[1, { period: "M12" }], [2, { color: { cell: true, css: "#00ff00" } }], [3, { icon: { set: "3Arrows", id: null } }]]);
	const out = await saveFilter(await zip.generateAsync({ type: "uint8array" }), sheet, { range: af.range, columns: new Map() }, { columns }, parseXml, serialize, false, () => true, { ...looks, at: (r, c) => (c === 3 ? {} : looks.at(r, c)) });
	const z = await JSZip.loadAsync(out);
	const ws = await z.file("xl/worksheets/sheet1.xml")!.async("string");
	assert.match(ws, /<filterColumn colId="0"><dynamicFilter type="M12"\/><\/filterColumn><filterColumn colId="1"><colorFilter dxfId="0"\/><\/filterColumn><filterColumn colId="2"><iconFilter iconSet="3Arrows"\/><\/filterColumn>/);
	assert.match(await z.file("xl/styles.xml")!.async("string"), /<dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"\/><bgColor rgb="FF00FF00"\/><\/patternFill><\/fill><\/dxf><\/dxfs>/);
	// Only row 5 is green and in December.
	assert.match(ws, /<row r="2"[^>]*hidden="1"/);
});

test("dates ticked in a filter are saved as days, or to the second when only some of a day's are ticked", () => {
	const cells = new Map<string, Cell>([["A2", 46000], ["A3", 46000.5], ["A4", 46001], ["A5", 0.25], ["A6", "x"]].map(([ref, value]) => [ref as string, { value: value as number, text: String(value) }]));
	const sheet = { name: "S", cells, rows: 6, cols: 1 } as Sheet, f = { range: { r1: 1, c1: 1, r2: 6, c2: 1 }, columns: new Map<number, ColumnFilter>() };
	const ticked = (values: string[]) => tickedDates(sheet, f, 1, { values, blank: false }, () => true);
	assert.deepEqual(ticked(["46000", "46000.5", "x"]), { values: ["x"], blank: false, dates: [{ grouping: "day", year: 2025, month: 12, day: 9 }] });
	assert.deepEqual(ticked(["46000.5", "0.25"]), { values: ["0.25"], blank: false, dates: [{ grouping: "second", year: 2025, month: 12, day: 9, hour: 12, minute: 0, second: 0 }] });
	for (const values of [["46000"], ["46000.5", "46001"], ["0.25", "46000"]]) assert.deepEqual(hiddenBy(sheet, { ...f, columns: new Map([[1, ticked(values)]]) }), hiddenBy(sheet, { ...f, columns: new Map([[1, { values, blank: false }]]) }));
});

test("a filter kept in a saved Custom View isn't the sheet's own", async () => {
	const view = '<customSheetViews><customSheetView guid="{1}"><autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter></customSheetView></customSheetViews>';
	const rows = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>';
	assert.equal((await readWorkbook(await smallBook({ S: rows + view }), parseXml)).sheets[0]!.autoFilters, undefined);
	assert.equal((await readWorkbook(await smallBook({ S: `${rows}<autoFilter ref="A1:A9"/>${view}` }), parseXml)).sheets[0]!.autoFilters?.[0]?.range.r2, 9);
});
