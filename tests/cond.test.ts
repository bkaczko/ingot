import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { conditionalLooks, checkAllows, customAllows, formulaJobs, listChoices, onSheet, originOf, pickedInput, sheetConditions, sheetValidations, validationAt, workOutCheck } from "../src/cond";
import { Calculator } from "../src/calc";
import { findSheet, readWorkbook } from "../src/xlsx";
import type { CheckBook, Validation } from "../src/cond";
import type { Sheet } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const theme = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"];

function sheetOf(values: Record<string, number | string | null>, extra: Partial<Sheet> = {}): Sheet {
	const cells = new Map(Object.entries(values).map(([ref, v]) => [ref, { value: v, text: v === null ? "" : String(v) }]));
	return { name: "S", cells, rows: 10, cols: 5, ...extra } as Sheet;
}

const listed = (v: Validation, sheet: Sheet, sheets: Sheet[], names: CheckBook["names"] = [], tables: CheckBook["tables"] = []) => listChoices(v, sheet, { sheets, names, tables }).map((c) => c.text);
const check = (type: string, extra: Partial<Validation> = {}): Validation => ({ ranges: [{ r1: 1, c1: 1, r2: 9, c2: 1 }], type, noArrow: false, allowBlank: true, errorStyle: "stop", ...extra });

const CF = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xr="urn:xr"><sheetData/>
<conditionalFormatting sqref="A1:A5" xr:uid="{1}"><cfRule type="cellIs" dxfId="0" priority="2" operator="greaterThan"><formula>30</formula></cfRule>
<cfRule type="cellIs" dxfId="1" priority="1" operator="between"><formula>$C$1</formula><formula>45</formula></cfRule></conditionalFormatting>
<conditionalFormatting sqref="B1:B5"><cfRule type="colorScale" priority="3"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FF000000"/></colorScale></cfRule></conditionalFormatting>
<conditionalFormatting sqref="B1:B5"><cfRule type="dataBar" priority="4"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>
<conditionalFormatting sqref="B1:B5"><cfRule type="iconSet" priority="5"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>
<conditionalFormatting sqref="D1:D5"><cfRule type="duplicateValues" dxfId="0" priority="6"/><cfRule type="containsText" dxfId="1" priority="7" operator="containsText" text="pe"><formula>NOT(ISERROR(SEARCH("pe",D1)))</formula></cfRule></conditionalFormatting>
<conditionalFormatting sqref="E1:E5"><cfRule type="expression" dxfId="0" priority="8"><formula>$A1&gt;40</formula></cfRule><cfRule type="top10" dxfId="1" priority="9" rank="1"/></conditionalFormatting>
<dataValidations count="2"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="C2:C5" xr:uid="{2}"><formula1>"Yes,No,Maybe"</formula1></dataValidation>
<dataValidation type="list" sqref="C6" error="Pick a fruit"><formula1>$D$1:$D$5</formula1></dataValidation></dataValidations>
<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="cellIs" priority="10" operator="equal" id="{3}"><xm:f>Other!$A$1</xm:f><x14:dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></x14:dxf></x14:cfRule><xm:sqref>A1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>`;

const dxfs = [{ fill: "#ffc7ce", color: "#9c0006" }, { fill: "#c6efce", bold: true as const }];

test("conditional formatting rules are read, Excel 2010's own ones too", () => {
	const blocks = sheetConditions(CF, parseXml, theme);
	assert.equal(blocks.length, 7);
	assert.deepEqual(blocks[0]!.rules.map((r) => [r.type, r.operator, r.formulas]), [["cellIs", "greaterThan", ["30"]], ["cellIs", "between", ["$C$1", "45"]]]);
	assert.deepEqual(blocks[1]!.rules[0]!.scale!.colors, ["#ffffff", "#000000"]);
	assert.equal(blocks[3]!.rules[0]!.icons!.set, "3Arrows");
	assert.deepEqual(blocks[6]!.ranges, [{ r1: 1, c1: 1, r2: 1, c2: 1 }]);
	assert.deepEqual(blocks[6]!.rules[0]!.formulas, ["Other!$A$1"]);
});

test("rules are worked out as Excel does: priority, comparisons, scales, bars, icons, duplicates, text, top 10", () => {
	const sheet = sheetOf({ A1: 10, A2: 35, A3: 50, A4: 20, C1: 15, B1: 0, B2: 50, B3: 100, D1: "apple", D2: "pear", D3: "apple", E1: 1, E2: 9, E3: 5 });
	sheet.conditions = sheetConditions(CF, parseXml, theme);
	const looks = conditionalLooks(sheet, dxfs, false);
	// A2 = 35 is both > 30 (priority 2) and between 15 and 45 (priority 1): the first in priority order sets the fill.
	assert.equal(looks.get("A2")?.fill, "#c6efce");
	assert.equal(looks.get("A2")?.color, "#9c0006", "what the earlier rule doesn't set, the later one still can");
	assert.equal(looks.get("A3")?.fill, "#ffc7ce");
	assert.equal(looks.get("A1"), undefined);
	assert.equal(looks.get("A4")?.fill, "#c6efce", "20 is between $C$1 (15) and 45");
	assert.equal(looks.get("A5")?.fill, undefined, "an empty cell (0) isn't between 15 and 45");
	assert.equal(looks.get("B1")?.fill, "#ffffff");
	assert.equal(looks.get("B2")?.fill, "#808080");
	assert.equal(looks.get("B3")?.fill, "#000000");
	assert.equal(looks.get("B3")?.bar?.to, 0.9);
	assert.equal(looks.get("B1")?.bar?.to, 0.1);
	assert.deepEqual([looks.get("B1")?.icon?.glyph, looks.get("B2")?.icon?.glyph, looks.get("B3")?.icon?.glyph], ["↓", "→", "↑"]);
	assert.equal(looks.get("D1")?.fill, "#ffc7ce", "apple comes up twice");
	assert.equal(looks.get("D2")?.fill, "#c6efce", "pear contains pe");
	assert.equal(looks.get("E2")?.bold, true, "the top 1 of E");
	assert.equal(looks.get("E3")?.bold, undefined);
	// The formula rule needs the engine; without its results it's left out.
	assert.equal(looks.get("E3")?.fill, undefined);
});

test("formula rules are worked out by the engine for each cell, with references moved", () => {
	const sheet = sheetOf({ A1: 10, A2: 35, A3: 50, E1: 1, E2: 9, E3: 5 });
	sheet.conditions = sheetConditions(CF, parseXml, theme);
	const jobs = formulaJobs(sheet);
	const e3 = jobs.find((j) => j.at === "E3" && j.key.startsWith("5.0"))!;
	assert.equal(e3.formula, "$A3>40");
	assert.equal(onSheet(e3.formula, "S"), "'S'!$A3>40");
	const calc = new Calculator({ sheets: [sheet], names: [], date1904: false });
	const results = calc.evaluate(jobs.map((j) => onSheet(j.formula, j.sheet)));
	const values = new Map(jobs.map((j, k) => [j.key, results[k] ?? null]));
	const looks = conditionalLooks(sheet, dxfs, false, values);
	assert.equal(looks.get("E3")?.fill, "#ffc7ce", "A3 is over 40");
	assert.equal(looks.get("E2")?.fill, "#c6efce", "A2 is not over 40; E2 is only the top 1 of E");
	assert.equal(calc.value("S", "E3"), 5, "the workbook itself is untouched");
	calc.free();
});

test("dropdown lists are read, with their items written out or from cells", () => {
	const sheet = sheetOf({ D1: "apple", D2: "pear", D3: "fig" });
	sheet.validations = sheetValidations(CF, parseXml);
	assert.equal(sheet.validations.length, 2);
	assert.deepEqual(listed(validationAt(sheet, "C3")!, sheet, [sheet]), ["Yes", "No", "Maybe"]);
	assert.deepEqual(listed(validationAt(sheet, "C6")!, sheet, [sheet]), ["apple", "pear", "fig"]);
	assert.equal(validationAt(sheet, "C6")!.error, "Pick a fruit");
	assert.equal(validationAt(sheet, "C1"), undefined);
});

test("a workbook's conditional formats and dropdowns are read with it", async () => {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const ws = "xl/worksheets/sheet1.xml", st = "xl/styles.xml";
	zip.file(ws, (await zip.file(ws)!.async("string")).replace("</sheetData>", '</sheetData><conditionalFormatting sqref="B2:C4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>400</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="A5"><formula1>"x,y"</formula1></dataValidation></dataValidations>'));
	zip.file(st, (await zip.file(st)!.async("string")).replace(/<dxfs[^>]*\/>|(?=<tableStyles)|(?=<\/styleSheet>)/, '<dxfs count="1"><dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>'));
	const wb = await readWorkbook(await zip.generateAsync({ type: "uint8array" }), parseXml);
	const s = findSheet(wb, "Budget")!;
	assert.deepEqual(wb.dxfs, [{ bold: true, color: "#9c0006", fill: "#ffc7ce" }]);
	const looks = conditionalLooks(s, wb.dxfs!, false);
	assert.deepEqual([...looks.keys()].sort(), ["B2", "B3", "C2"]);
	assert.equal(s.validations?.[0]?.formula1, '"x,y"');
});

test("an .ods file's conditional formats and validity lists look as the .xlsx they came from", async () => {
	const { odsToXlsx } = await import("../src/ods");
	const a = await readWorkbook(readFileSync("tests/fixtures/cond.xlsx"), parseXml);
	const b = await readWorkbook(await odsToXlsx(readFileSync("tests/fixtures/libreoffice-cond.ods"), parseXml), parseXml);
	const looks = (wb: typeof a) => {
		const s = findSheet(wb, "Budget")!;
		return JSON.stringify([...conditionalLooks(s, wb.dxfs ?? [], false)].sort());
	};
	assert.equal(looks(b), looks(a));
	assert.deepEqual(formulaJobs(findSheet(b, "Budget")!).map((j) => j.formula), ["$D2<500", "$D3<500", "$D4<500"]);
	const items = (wb: typeof a) => {
		const s = findSheet(wb, "Budget")!;
		return (s.validations ?? []).map((v) => [listed(v, s, wb.sheets, wb.names), v.error ?? null]);
	};
	assert.deepEqual(items(b), items(a));
	assert.deepEqual(items(b), [[["Yes", "No"], null], [["Rent", "Food", "Fun"], "Pick one"]]);
});

test("an .ods file with conditional formats and validity lists saves an edit and an inserted row", async () => {
	const { odsToXlsx } = await import("../src/ods");
	const { saveOds } = await import("../src/ods-write");
	const { applyEdits } = await import("../src/xlsx-write");
	const { shiftStructure } = await import("../src/structure");
	const { XMLSerializer } = await import("@xmldom/xmldom");
	const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
	const ods = readFileSync("tests/fixtures/libreoffice-cond.ods");
	const edited = await applyEdits(await odsToXlsx(ods, parseXml), [{ sheet: "Budget", ref: "B3", value: 2000 }], parseXml, serialize);
	const saved = await saveOds(ods, edited, parseXml, serialize);
	let wb = await readWorkbook(await odsToXlsx(saved, parseXml), parseXml);
	let s = findSheet(wb, "Budget")!;
	assert.equal(conditionalLooks(s, wb.dxfs!, false).get("B3")?.fill, "#ffc7ce", "2000 is over 1000");
	const shift = { sheet: "Budget", axis: "row" as const, at: 2, count: 1 };
	const inserted = await saveOds(ods, await shiftStructure(await odsToXlsx(ods, parseXml), shift, parseXml, serialize), parseXml, serialize, shift);
	wb = await readWorkbook(await odsToXlsx(inserted, parseXml), parseXml);
	s = findSheet(wb, "Budget")!;
	assert.equal(conditionalLooks(s, wb.dxfs!, false).get("B3")?.fill, "#ffc7ce", "the rule moved down with its cells");
	assert.deepEqual(s.validations?.[0]?.ranges.flatMap((r) => Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => r.r1 + i)), [3, 4, 5]);
});

test("a rule over several ranges is written for their top left together, as Excel saves it", () => {
	const ranges = [{ r1: 3, c1: 2, r2: 6, c2: 3 }, { r1: 1, c1: 6, r2: 2, c2: 7 }];
	assert.deepEqual(originOf(ranges), { row: 1, col: 2 });
	const sheet = sheetOf({ B3: "x" }, { conditions: [{ ranges, rules: [{ type: "expression", priority: 1, formulas: ["B1=1"] }] }] as Sheet["conditions"] });
	assert.equal(formulaJobs(sheet).find((j) => j.at === "B3")?.formula, "B3=1");
});

test("dropdown choices come from whole columns, names of the sheet's own, tables and INDIRECT, and move with the cell", () => {
	const sheet = sheetOf({ C1: "Fruit", D1: "Item", D2: "apple", D3: "pear", E1: "Pick", E2: "fig", E3: "plum" });
	const other = { ...sheetOf({ A1: "one", A2: "two" }), name: "Other list" };
	const names = [{ name: "Fruit", formula: "'Other list'!$A$1:$A$2" }, { name: "Fruit", formula: "S!$D$2:$D$3", scope: 0 }];
	const tables = [{ name: "Stock", sheet: "S", ref: "D1:E3", columns: ["Item", "Pick"], headerRows: 1, totalsRows: 0 }];
	const items = (formula1: string) => listed(check("list", { formula1 }), sheet, [sheet, other], names, tables);
	assert.deepEqual(items("$D:$D"), ["Item", "apple", "pear"]);
	assert.deepEqual(items("$1:$1"), ["Fruit", "Item", "Pick"]);
	assert.deepEqual(items("'Other list'!$A:$A"), ["one", "two"]);
	assert.deepEqual(items("Fruit"), ["apple", "pear"]);
	assert.deepEqual(items('INDIRECT("Stock[Pick]")'), ["fig", "plum"]);
	assert.deepEqual(items("INDIRECT($C$1)"), ["apple", "pear"]);
	assert.deepEqual(items("OFFSET($D$1,1,0,2)"), []);
	// Written for A1 at the check's top left, so A2 reads one row down.
	const v = check("list", { formula1: "D1:E1" });
	assert.deepEqual(listChoices(v, sheet, { sheets: [sheet], names: [] }, { row: 2, col: 1 }).map((c) => c.text), ["apple", "fig"]);
});

test("a check goes by the value typed, dates and times too, and lets in what it can't tell", () => {
	const sheet = sheetOf({ C1: 10, C2: "text", D1: null });
	const ok = (v: Validation, input: string, shown = input) => checkAllows(v, sheet, { sheets: [sheet], names: [] }, { row: 1, col: 1 }, input, shown, { today: new Date(2026, 5, 15) });
	const date = check("date", { operator: "greaterThanOrEqual", formula1: "46023" }); // 2026-01-01
	assert.equal(ok(date, "2026-01-01"), true);
	assert.equal(ok(date, "2025-12-31"), false);
	assert.equal(ok(date, "soon"), false);
	const time = check("time", { formula1: "0.375", formula2: String(17 / 24) });
	assert.equal(ok(time, "17:00"), true);
	assert.equal(ok(time, "17:01"), false);
	const whole = check("whole", { formula1: "1", formula2: "2000" });
	assert.equal(ok(whole, "1,500"), true);
	assert.equal(ok(whole, "$20"), true);
	assert.equal(ok(whole, "1.5"), false);
	assert.equal(ok(check("decimal", { formula1: "0", formula2: "1" }), "50%"), true);
	assert.equal(ok(check("whole", { operator: "lessThan", formula1: "$C$1" }), "12"), false);
	assert.equal(ok(check("date", { operator: "lessThanOrEqual", formula1: "TODAY()" }), "2026-06-16"), false);
	assert.equal(ok(check("date", { operator: "lessThanOrEqual", formula1: "TODAY()+1" }), "2026-06-16"), true);
	assert.equal(ok(check("textLength", { operator: "lessThanOrEqual", formula1: "3" }), "'007"), true);
	// An empty or text limit, a formula, a rule of its own: not Ingot's to refuse.
	for (const formula1 of ["$C$2", "$D$1", "SUM($C$1:$C$2)"]) assert.equal(ok(check("whole", { operator: "lessThan", formula1 }), "12"), undefined, formula1);
	assert.equal(ok(check("custom", { formula1: "A1>5" }), "1"), undefined);
	assert.equal(ok(check("list", { formula1: '"0.5,1"' }), "0.5", "0,5"), true);
});

test("a choice picked is its cell's value, not what the cell shows", () => {
	const pick = (value: number | string | boolean, text: string, fmt?: string, text2 = false) => pickedInput({ text, cell: { value, text } }, fmt, { text: text2 });
	assert.deepEqual(pick(0.125, "13%", "0%"), { typed: "12.5%" });
	assert.deepEqual(pick(46023, "1-Jan", "d-mmm"), { typed: "2026-01-01" });
	assert.deepEqual(pick(46023.123456789, "1-Jan", "d-mmm"), { typed: "46023.123456789" });
	assert.deepEqual(pick("007", "007"), { typed: "'007" });
	assert.deepEqual(pick(5, "5", undefined, true), { value: 5 });
	assert.equal(pickedInput({ text: "Yes" }, undefined, {}), null);
});

test("a dropdown whose list a formula works out has its choices, and limits that are formulas are checked", async () => {
	const sheet = { ...sheetOf({ A1: 2, B1: "Item", B2: "apple", B3: "pear", B4: "fig", C1: "Veg", C2: "kale", D1: "B" }), name: "My list" };
	const names = [{ name: "Items", formula: "OFFSET('My list'!$B$2,0,0,COUNTA('My list'!$B:$B)-1,1)" }];
	const calc = new Calculator({ sheets: [sheet], names } as unknown as ConstructorParameters<typeof Calculator>[0]);
	const book = { sheets: [sheet], names };
	const worked = (v: Validation, row = 1, col = 5) => workOutCheck(v, sheet, book, { row, col }, async (list) => calc.evaluate(list, sheet.name));
	const items = async (formula1: string) => (await worked(check("list", { formula1 })))?.choices?.map((c) => c.text);
	assert.deepEqual(await items("OFFSET($B$1,1,0,COUNTA($B:$B)-1)"), ["apple", "pear", "fig"]);
	assert.deepEqual(await items("OFFSET($B$1,1,$A$1-1,1)"), ["kale"]);
	assert.deepEqual(await items("Items"), ["apple", "pear", "fig"]);
	assert.deepEqual(await items("$B$2:INDEX($B:$B,COUNTA($B:$B))"), ["apple", "pear", "fig"]);
	assert.deepEqual(await items("INDEX($B$2:$C$4,0,2)"), ["kale"]);
	assert.deepEqual(await items('INDIRECT($D$1&"2:"&$D$1&"3")'), ["apple", "pear"]);
	assert.deepEqual(await items('IF($C$1="Veg",$C$2:$C$4,$B$2:$B$4)'), ["kale"]);
	assert.deepEqual(await items("CHOOSE($A$1,$C$2,$B$2:$B$3)"), ["apple", "pear"]);
	assert.equal(await items("OFFSET($B$1,-1,0)"), undefined);
	assert.equal(await items("INDEX($B$2:$B$3,3)"), undefined);
	assert.equal(await items("SORT($B$2:$B$4)"), undefined);
	assert.equal(await items("$B$2:$B$4"), undefined); // no engine needed
	// Limits: the row's own cells, and a sum.
	const v = check("whole", { operator: "lessThanOrEqual", formula1: "SUM($A$1,3)" });
	const got = await worked(v);
	const ok = (input: string) => checkAllows(v, sheet, book, { row: 1, col: 5 }, input, input, {}, got);
	assert.deepEqual([ok("5"), ok("6")], [true, false]);
	const list = check("list", { formula1: "OFFSET($B$1,1,0,2)" }), choices = await worked(list);
	assert.equal(checkAllows(list, sheet, book, { row: 1, col: 5 }, "pear", "pear", {}, choices), true);
	assert.equal(checkAllows(list, sheet, book, { row: 1, col: 5 }, "fig", "fig", {}, choices), false);
	calc.free();
});

test("ROW() and COLUMN() in a check mean the cell being checked", async () => {
	const sheet = sheetOf({ A1: "r1", A2: "r2", A3: "r3", A4: "r4" });
	const calc = new Calculator({ sheets: [sheet], names: [] } as unknown as ConstructorParameters<typeof Calculator>[0]);
	const book = { sheets: [sheet], names: [] };
	const at = { row: 4, col: 4 };
	const worked = (v: Partial<Validation>) => workOutCheck({ ranges: [{ r1: 2, c1: 4, r2: 8, c2: 4 }], ...v } as Validation, sheet, book, at, async (list) => calc.evaluate(list, sheet.name));
	for (const f of ["OFFSET($A$1,ROW()-1,0,1,1)", "INDEX($A$1:$A$8, row( ))", 'INDIRECT("A"&COLUMN())']) assert.deepEqual((await worked({ type: "list", formula1: f }))?.choices?.map((c) => c.text), ["r4"], f);
	assert.equal((await worked({ type: "whole", operator: "lessThan", formula1: "ROW()*10" }))?.limits?.[0], 40);
});

test("a limit that's an empty cell sets none with Ignore blank on, and is 0 with it off, as in Excel", async () => {
	const sheet = sheetOf({ A1: null, C1: 10 });
	const calc = new Calculator({ sheets: [sheet], names: [] } as unknown as ConstructorParameters<typeof Calculator>[0]);
	const book = { sheets: [sheet], names: [] }, at = { row: 1, col: 1 };
	const allows = async (typed: string, v: Partial<Validation>) => {
		const check = { type: "whole", operator: "lessThanOrEqual", formula1: "$B$1", allowBlank: true, ranges: [{ r1: 1, c1: 1, r2: 1, c2: 1 }], ...v } as Validation;
		const worked = await workOutCheck(check, sheet, book, at, async (list) => calc.evaluate(list, sheet.name));
		return checkAllows(check, sheet, book, at, typed, typed, {}, worked);
	};
	assert.notEqual(await allows("5", {}), false);
	assert.notEqual(await allows("5", { operator: "between", formula2: "$B$1", formula1: "1" }), false);
	assert.equal(await allows("5", { allowBlank: false }), false);
	assert.equal(await allows("11", { formula1: "$C$1" }), false);
});

test("a check that's a formula is worked out with what's typed in the cell, and one that reads an empty cell lets anything in with Ignore blank on", async () => {
	const sheet = sheetOf({ A1: 1, A2: 2, B1: 5 });
	const calc = new Calculator({ sheets: [sheet], names: [] } as unknown as ConstructorParameters<typeof Calculator>[0]);
	const allows = (ref: string, typed: string, formula1: string, allowBlank = false) => {
		calc.setMany("S", [{ ref, input: typed }]);
		const row = Number(ref.slice(1)), v = check("custom", { formula1, allowBlank });
		return customAllows(v, sheet, { sheets: [sheet], names: [] }, { row, col: 1 }, async (list) => calc.evaluate(list, "S"));
	};
	assert.equal(await allows("A3", "2", "COUNTIF($A$1:$A$9,A1)=1"), false);
	assert.equal(await allows("A3", "3", "COUNTIF($A$1:$A$9,A1)=1"), true);
	assert.equal(await allows("A1", "7", "A1>$B$1"), true);
	assert.equal(await allows("A1", "4", "A1>$B$1"), false);
	assert.equal(await allows("A1", "4", "A1>$D$1+9"), false);
	assert.equal(await allows("A1", "4", "A1>$D$1+9", true), undefined);
	calc.free();
});

test("a rule about text that another cell holds goes by its formula", () => {
	const rule = (type: string, formula: string) => sheetConditions(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><conditionalFormatting sqref="A1:A3"><cfRule type="${type}" dxfId="0" priority="1" operator="${type}"><formula>${formula}</formula></cfRule></conditionalFormatting></worksheet>`, parseXml, theme);
	for (const [type, formula, want] of [["containsText", "NOT(ISERROR(SEARCH($C$1,A1)))", ["A1", "A3"]], ["notContainsText", "ISERROR(SEARCH($C$1,A1))", ["A2"]], ["beginsWith", "LEFT(A1,LEN($C$1))=$C$1", ["A1"]]] as const) {
		const sheet = sheetOf({ A1: "pear", A2: "fig", A3: "grapea", C1: "pea" });
		sheet.cells.get("A3")!.text = "a pea";
		sheet.conditions = rule(type, formula);
		const jobs = formulaJobs(sheet);
		assert.equal(jobs.length, 3, type);
		const looks = conditionalLooks(sheet, dxfs, false, new Map(jobs.map((j) => [j.key, want.some((ref) => j.at === ref)])));
		assert.deepEqual([...looks.keys()].sort(), [...want], type);
	}
});

test("a check lets anything in unless the file turns its error message on", () => {
	const style = (attr: string) => sheetValidations(`<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dataValidations count="1"><dataValidation type="whole"${attr} error="No" sqref="A1"><formula1>1</formula1><formula2>9</formula2></dataValidation></dataValidations></worksheet>`, parseXml)[0]!.errorStyle;
	assert.deepEqual(["", ' showErrorMessage="0"', ' showErrorMessage="false"', ' showErrorMessage="1"', ' showErrorMessage="true" errorStyle="warning"'].map(style), ["none", "none", "none", "stop", "warning"]);
});
