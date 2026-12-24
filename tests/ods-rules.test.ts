import { test } from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { fodsToOds, odsToFods, odsToXlsx, targetRanges } from "../src/ods";
import { OdsSaveError, saveOds } from "../src/ods-write";
import { originOf } from "../src/cond";
import type { Rect } from "../src/cond";
import { moveCells } from "../src/move-cells";
import { addCondition, changeCondition, clearConditions, rectText, setValidation } from "../src/rules";
import type { ConditionLook, ConditionSpec, ValidationSpec } from "../src/rules";
import { shiftStructure } from "../src/structure";
import type { Shift } from "../src/structure";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";

const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as unknown as Node);
const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:calcext="urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0" xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"';

const cell = (v: number, extra = "") => `<table:table-cell office:value-type="float" office:value="${v}"${extra}><text:p>${v}</text:p></table:table-cell>`;
const row = (cells: string, extra = "") => `<table:table-row${extra}>${cells}</table:table-row>`;
const PLAIN = `<table:table table:name="Data"><table:table-column table:number-columns-repeated="3"/>${[1, 2, 3, 4].map((n) => row(cell(n) + cell(n * 10) + cell(n * 100))).join("")}</table:table><table:table table:name="My List"><table:table-column/>${row(cell(5))}</table:table>`;

async function ods(body = PLAIN, styles = ""): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file("mimetype", "application/vnd.oasis.opendocument.spreadsheet", { compression: "STORE" });
	zip.file("content.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-content ${NS}><office:automatic-styles/><office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`);
	zip.file("styles.xml", `<?xml version="1.0" encoding="UTF-8"?><office:document-styles ${NS}><office:styles><style:style style:name="Default" style:family="table-cell"/>${styles}</office:styles></office:document-styles>`);
	zip.file("META-INF/manifest.xml", '<?xml version="1.0"?><manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>');
	return zip.generateAsync({ type: "uint8array" });
}

const part = async (bytes: Uint8Array, name = "content.xml") => (await JSZip.loadAsync(bytes)).file(name)!.async("string");
const copy = (bytes: Uint8Array) => odsToXlsx(bytes, parseXml);
const save = (from: Uint8Array, edited: Uint8Array) => saveOds(from, edited, parseXml, serialize);
const R = (ref: string): Rect => { const [a, b = a] = ref.split(":"); const at = (x: string) => { const m = /([A-Z]+)(\d+)/.exec(x)!; return { col: [...m[1]!].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0), row: Number(m[2]) }; }; const p = at(a!), q = at(b!); return { r1: p.row, c1: p.col, r2: q.row, c2: q.col }; };
const check = (data: Uint8Array, ref: string, spec: ValidationSpec | null, sheet = "Data") => setValidation(data, sheet, ref.split(" ").map(R), spec, parseXml, serialize);
const rule = (data: Uint8Array, ref: string, spec: ConditionSpec, look: ConditionLook = { fill: "#ffc7ce" }, sheet = "Data") => addCondition(data, sheet, ref.split(" ").map(R), spec, look, parseXml, serialize);
const change = (data: Uint8Array, p: number, c: Parameters<typeof changeCondition>[3], sheet = "Data") => changeCondition(data, sheet, p, c, parseXml, serialize);

/** Blocks of cells as text, the same however they're split up. */
const cellsOf = (ranges: Rect[]) => (ranges.some((r) => r.r2 - r.r1 > 1000) ? ranges.map(rectText) : ranges.flatMap((r) => Array.from({ length: (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) }, (_, k) => rectText({ r1: r.r1 + Math.floor(k / (r.c2 - r.c1 + 1)), c1: r.c1 + (k % (r.c2 - r.c1 + 1)), r2: r.r1 + Math.floor(k / (r.c2 - r.c1 + 1)), c2: r.c1 + (k % (r.c2 - r.c1 + 1)) })))).sort().join(" ");

/** A sheet's checks, each as the cells it's on and what it asks. */
async function checks(xlsx: Uint8Array, sheet = 0) {
	const s = (await readWorkbook(xlsx, parseXml)).sheets[sheet]!;
	return (s.validations ?? []).map(({ ranges, operator, ...v }) => ({ cells: cellsOf(ranges), operator: operator ?? (["list", "custom"].includes(v.type) ? undefined : "between"), ...v })).sort((a, b) => (a.cells < b.cells ? -1 : 1));
}
/** A sheet's rules in their order, with the look each gives. */
async function rules(xlsx: Uint8Array, sheet = 0) {
	const wb = await readWorkbook(xlsx, parseXml), s = wb.sheets[sheet]!;
	return (s.conditions ?? []).flatMap((b) => b.rules.map((r) => ({ ranges: b.ranges, r }))).sort((a, b) => a.r.priority - b.r.priority)
		.map(({ ranges, r: { priority: _p, dxf, look, formulas, operator, ...rest } }) => ({
			cells: ranges.map(rectText).join(" "), from: originOf(ranges), ...rest, look: look ?? (dxf === undefined ? null : wb.dxfs?.[dxf]) ?? null,
			...(rest.type === "cellIs" || rest.type === "expression" ? { formulas } : {}), ...(rest.type === "cellIs" ? { operator } : {}),
		}));
}

/** Saves the copy, checks it reads back the same, that saving it again changes nothing, and that a second edit still lands. */
async function there(from: Uint8Array, edited: Uint8Array, sheet = 0): Promise<Uint8Array> {
	const saved = await save(from, edited), back = await copy(saved);
	assert.deepEqual(await checks(back, sheet), await checks(edited, sheet));
	assert.deepEqual(await rules(back, sheet), await rules(edited, sheet));
	assert.equal(await save(saved, edited), saved);
	assert.equal(await save(saved, back), saved);
	const name = sheet ? "My List" : "Data";
	const again = await save(saved, await applyEdits(edited, [{ sheet: name, ref: "A1", value: 77 }], parseXml, serialize));
	const last = await copy(again);
	assert.equal((await readWorkbook(last, parseXml)).sheets[sheet]!.cells.get("A1")!.value, 77);
	assert.deepEqual(await checks(last, sheet), await checks(edited, sheet));
	assert.deepEqual(await rules(last, sheet), await rules(edited, sheet));
	return saved;
}

const LIST: ValidationSpec = { type: "list", formula1: '"Yes,No"', allowBlank: true, arrow: true, errorStyle: "stop" };

test("every kind of check, as LibreOffice writes it", async () => {
	const limit = (type: ValidationSpec["type"], operator: string, formula1: string, formula2?: string): ValidationSpec => ({ type, operator, formula1, ...formula2 ? { formula2 } : {}, allowBlank: true, arrow: true, errorStyle: "stop" });
	const cases: [ValidationSpec, string][] = [
		[{ ...LIST, formula1: '"a,b ""q"",c"' }, 'cell-content-is-in-list("a";"b ""q""";"c")'],
		[{ ...LIST, formula1: "$C$1:$C$4" }, "cell-content-is-in-list([.$C$1:.$C$4])"],
		[{ ...LIST, formula1: "'My List'!$A$1:$A$3" }, "cell-content-is-in-list([$'My List'.$A$1:.$A$3])"],
		[limit("whole", "between", "1", "10"), "cell-content-is-whole-number() and cell-content-is-between(1,10)"],
		[limit("whole", "notBetween", "1", "A1"), "cell-content-is-whole-number() and cell-content-is-not-between(1,[.A1])"],
		[limit("decimal", "greaterThanOrEqual", "1.5"), "cell-content-is-decimal-number() and cell-content()>=1.5"],
		[limit("date", "lessThan", "45000"), "cell-content-is-date() and cell-content()<45000"],
		[limit("time", "greaterThan", "0.5"), "cell-content-is-time() and cell-content()>0.5"],
		[limit("textLength", "between", "1", "5"), "cell-content-text-length-is-between(1,5)"],
		[limit("textLength", "notEqual", "5"), "cell-content-text-length()!=5"],
		[{ ...limit("custom", "", "AND(A1>1,ISNUMBER(B1))"), operator: undefined }, "is-true-formula(AND([.A1]>1;ISNUMBER([.B1])))"],
	];
	const file = await ods();
	for (const [spec, condition] of cases) {
		const saved = await there(file, await check(await copy(file), "B2:C3", spec));
		const v = parseXml(await part(saved)).getElementsByTagName("table:content-validation");
		assert.equal(v.length, 1);
		assert.equal(v[0]!.getAttribute("table:condition"), `of:${condition}`);
		assert.equal(v[0]!.getAttribute("table:base-cell-address"), "Data.B2");
	}
});

test("a check's messages, its hidden arrow and what it does with a wrong entry", async () => {
	const file = await ods();
	const spec: ValidationSpec = { ...LIST, allowBlank: false, arrow: false, errorStyle: "warning", errorTitle: "Hm & so", error: "One\nTwo", promptTitle: "Pick", prompt: "Yes or no\nplease" };
	const saved = await there(file, await check(await copy(file), "A2", spec));
	const xml = await part(saved);
	assert.match(xml, /table:allow-empty-cell="false" table:display-list="no"/);
	assert.match(xml, /<table:help-message table:title="Pick" table:display="true"><text:p>Yes or no<\/text:p><text:p>please<\/text:p><\/table:help-message><table:error-message table:message-type="warning" table:title="Hm &amp; so" table:display="true"><text:p>One<\/text:p><text:p>Two<\/text:p>/);
	// The element is before the sheets, as OpenDocument has it.
	assert.ok(xml.indexOf("content-validations") < xml.indexOf("<table:table "));
	// The input message comes back too, which the workbook doesn't list.
	const sheet = await part(await copy(saved), "xl/worksheets/sheet1.xml");
	assert.match(sheet, /showDropDown="1"[^>]*promptTitle="Pick" prompt="Yes or no&#10;please"/);
});

test("a check changed on some of its cells, then taken off, leaves the rest as they were", async () => {
	const file = await ods();
	const one = await save(file, await check(await copy(file), "A1:C4", LIST));
	// The same check again is the same element.
	const two = await there(one, await check(await copy(one), "B2:B3", { ...LIST, formula1: '"Maybe"' }));
	assert.equal([...(await part(two)).matchAll(/<table:content-validation /g)].length, 2);
	// The same as its neighbours' again: one check for them all.
	const three = await save(two, await check(await copy(two), "B2:B3", LIST));
	assert.equal((await checks(await copy(three))).length, 1);
	assert.equal([...(await part(three)).matchAll(/<table:content-validation /g)].length, 1);
	const four = await there(three, await check(await copy(three), "A1:C4", null));
	assert.doesNotMatch(await part(four), /validation/);
	assert.deepEqual((await readWorkbook(await copy(four), parseXml)).sheets[0]!.cells.size, 12);
});

test("a check on whole columns and past the last row keeps repeated rows together", async () => {
	const file = await ods(`<table:table table:name="Data"><table:table-column table:number-columns-repeated="16384"/>${row(cell(1))}${row('<table:table-cell table:number-columns-repeated="16384"/>', ' table:number-rows-repeated="1048575"')}</table:table>`);
	const saved = await there(file, await check(await copy(file), "B1:B1048576 D5:F9", LIST));
	assert.ok((await part(saved)).length < 6000);
	assert.deepEqual((await checks(await copy(saved))).map((c) => c.cells), ["B1:B1048576 D5:F9"]);
});

test("a check's cells go on counting its formula from where they are", async () => {
	const file = await ods();
	const spec: ValidationSpec = { type: "whole", operator: "lessThan", formula1: "A1", allowBlank: true, arrow: true, errorStyle: "stop" };
	const one = await save(file, await check(await copy(file), "B1:B4", spec));
	// Taking the first cell off moves Excel's formula to the next cell, not the check.
	const two = await there(one, await check(await copy(one), "B1", null));
	assert.equal((await checks(await copy(two)))[0]!.formula1, "A2");
	assert.match(await part(two), /base-cell-address="Data\.B1"/);
});

test("every kind of rule, as LibreOffice writes it", async () => {
	const look = { fill: "#ffc7ce", color: "#9c0006", bold: true };
	const cases: [ConditionSpec, string][] = [
		[{ kind: "cellIs", operator: "greaterThan", formulas: ["1000"] }, ">1000"],
		[{ kind: "cellIs", operator: "between", formulas: ["1", "A2"] }, "between(1,[.A2])"],
		[{ kind: "cellIs", operator: "notBetween", formulas: ["1", "2"] }, "not-between(1,2)"],
		[{ kind: "cellIs", operator: "equal", formulas: ['"x, y"'] }, '="x, y"'],
		[{ kind: "expression", formula: "MOD(A1,2)=0" }, "formula-is(MOD([.A1];2)=0)"],
		[{ kind: "text", operator: "containsText", text: 'o"o' }, 'contains-text("o""o")'],
		[{ kind: "text", operator: "notContainsText", text: "x" }, 'not-contains-text("x")'],
		[{ kind: "text", operator: "beginsWith", text: "x" }, 'begins-with("x")'],
		[{ kind: "text", operator: "endsWith", text: "x" }, 'ends-with("x")'],
		[{ kind: "duplicateValues" }, "duplicate"],
		[{ kind: "uniqueValues" }, "unique"],
		[{ kind: "top10", rank: 3, percent: false, bottom: false }, "top-elements(3)"],
		[{ kind: "top10", rank: 20, percent: true, bottom: true }, "bottom-percent(20)"],
		[{ kind: "average", below: false }, "above-average"],
		[{ kind: "average", below: true, equal: true }, "below-equal-average"],
		[{ kind: "containsErrors" }, "is-error"],
		[{ kind: "notContainsErrors" }, "is-no-error"],
		[{ kind: "containsBlanks" }, "formula-is(LEN(TRIM([.B1]))=0)"],
		[{ kind: "notContainsBlanks" }, "formula-is(LEN(TRIM([.B1]))>0)"],
	];
	const file = await ods();
	for (const [spec, value] of cases) {
		const saved = await there(file, await rule(await copy(file), "B1:C4", spec, look));
		const doc = parseXml(await part(saved));
		assert.equal(doc.getElementsByTagName("calcext:conditional-format")[0]!.getAttribute("calcext:target-range-address"), "Data.B1:Data.C4");
		const c = doc.getElementsByTagName("calcext:condition")[0]!;
		assert.deepEqual(["value", "apply-style-name", "base-cell-address"].map((a) => c.getAttribute(`calcext:${a}`)), [value, "ConditionalStyle_1", "Data.B1"]);
		assert.match(await part(saved, "styles.xml"), /<style:style style:name="ConditionalStyle_5f_1" style:display-name="ConditionalStyle_1" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ffc7ce"\/><style:text-properties[^>]*fo:font-weight="bold"/);
	}
	const dated = await there(file, await rule(await copy(file), "B1:B4", { kind: "timePeriod", period: "last7Days" }, look));
	assert.match(await part(dated), /<calcext:date-is calcext:style="ConditionalStyle_1" calcext:date="last-7-days"\/>/);
});

test("colour scales, data bars and icon sets", async () => {
	const file = await ods();
	const scale = await there(file, await rule(await copy(file), "B1:B4", { kind: "colorScale", colors: ["#ff0000", "#00ff00", "#0000ff"], stops: [{ type: "min" }, { type: "formula", val: "$A$3" }, { type: "percent", val: "90" }] }));
	assert.match(await part(scale), /<calcext:color-scale><calcext:color-scale-entry calcext:value="0" calcext:type="minimum" calcext:color="#ff0000"\/><calcext:color-scale-entry calcext:value="=\[\.\$A\$3\]" calcext:type="formula" calcext:color="#00ff00"\/><calcext:color-scale-entry calcext:value="90" calcext:type="percent" calcext:color="#0000ff"\/>/);
	const bar = await there(file, await rule(await copy(file), "B1:B4", { kind: "dataBar", color: "#638ec6" }));
	assert.match(await part(bar), /<calcext:data-bar calcext:min-length="10" calcext:max-length="90" calcext:negative-color="#ff0000" calcext:axis-position="none" calcext:axis-color="#000000" calcext:positive-color="#638ec6"><calcext:formatting-entry calcext:value="0" calcext:type="minimum"\/>/);
	const icons = await there(file, await rule(await copy(file), "B1:B4", { kind: "iconSet", set: "3Arrows", reverse: false, showValue: false, stops: [{ type: "percent", val: "0" }, { type: "num", val: "3", gt: true }, { type: "percent", val: "67" }] }));
	assert.match(await part(icons), /<calcext:icon-set calcext:icon-set-type="3Arrows"><calcext:formatting-entry calcext:value="0" calcext:type="percent" calcext:show-value="false"\/><calcext:formatting-entry calcext:value="3" calcext:greater_equal="false" calcext:type="number"\/>/);
	assert.doesNotMatch(await part(icons, "styles.xml"), /ConditionalStyle/);
});

test("what LibreOffice has no rule for is refused", async () => {
	const file = await ods(), x = await copy(file);
	const stops = ["0", "33", "67"].map((val) => ({ type: "percent", val }));
	for (const [spec, words] of [
		[{ kind: "iconSet", set: "3Arrows", reverse: true, showValue: true, stops }, /reverse order/],
		[{ kind: "iconSet", set: "3Arrows", reverse: false, showValue: true, stops, icons: [{ set: "3Flags", id: 0 }, { set: "3Arrows", id: 1 }, { set: "3Arrows", id: 2 }] }, /one by one/],
		[{ kind: "average", below: false, stdDev: 1 }, /standard deviations/],
	] as [ConditionSpec, RegExp][]) {
		await assert.rejects(rule(x, "B1:B4", spec).then((e) => save(file, e)), (e: Error) => e instanceof OdsSaveError && words.test(e.message));
	}
});

test("rules edited, reordered, moved to other cells, deleted and cleared", async () => {
	const file = await ods();
	let x = await copy(file);
	x = await rule(x, "A1:A4", { kind: "cellIs", operator: "greaterThan", formulas: ["2"] }, { fill: "#ff0000" });
	x = await rule(x, "A1:A4", { kind: "duplicateValues" }, { bold: true });
	x = await rule(x, "B1:B4", { kind: "dataBar", color: "#112233" });
	let saved = await there(file, x);
	assert.deepEqual((await rules(await copy(saved))).map((r) => r.type), ["dataBar", "duplicateValues", "cellIs"]);
	// Edited: its style is its own, so it's changed there; the rest keep theirs.
	x = await change(await copy(saved), 3, { spec: { kind: "cellIs", operator: "lessThan", formulas: ["A2"] }, look: { fill: "#00ff00", italic: true } });
	saved = await there(saved, x);
	x = await change(await copy(saved), 1, { ranges: [R("C1:C4"), R("B2")] });
	saved = await there(saved, x);
	assert.match(await part(saved), /target-range-address="Data\.C1:Data\.C4 Data\.B2:Data\.B2"/);
	// The order swapped, as the rules window does it: the priorities change places.
	const zip = await JSZip.loadAsync(await copy(saved)), sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
	zip.file("xl/worksheets/sheet1.xml", sheet.replace(/priority="([12])"/g, (_m, p: string) => `priority="${3 - Number(p)}"`));
	saved = await there(saved, await zip.generateAsync({ type: "uint8array" }));
	assert.deepEqual((await rules(await copy(saved))).map((r) => r.type), ["duplicateValues", "dataBar", "cellIs"]);
	saved = await there(saved, await change(await copy(saved), 1, { delete: true }));
	assert.equal((await rules(await copy(saved))).length, 2);
	// Cleared from some of the cells, then the whole sheet.
	saved = await there(saved, await clearConditions(await copy(saved), "Data", [R("A2:A3")], parseXml, serialize));
	saved = await there(saved, await clearConditions(await copy(saved), "Data", null, parseXml, serialize));
	assert.doesNotMatch(await part(saved), /conditional-format/);
});

test("LibreOffice's own settings for a rule, and rules Ingot can't read, stay when others change", async () => {
	const list = `<calcext:conditional-formats><calcext:conditional-format calcext:target-range-address="Data.A1:Data.A4"><calcext:data-bar calcext:min-length="0" calcext:max-length="100" calcext:gradient="false" calcext:negative-color="#abcdef" calcext:axis-position="middle" calcext:positive-color="#123456" calcext:axis-color="#000000"><calcext:formatting-entry calcext:value="0" calcext:type="auto-minimum"/><calcext:formatting-entry calcext:value="0" calcext:type="auto-maximum"/></calcext:data-bar><calcext:condition calcext:apply-style-name="Bad" calcext:value="some-new-thing(1)" calcext:base-cell-address="Data.A1"/><calcext:condition calcext:apply-style-name="Bad" calcext:value="&gt;3" calcext:base-cell-address="Data.A1"/></calcext:conditional-format></calcext:conditional-formats>`;
	const file = await ods(PLAIN.replace("</table:table>", `${list}</table:table>`), '<style:style style:name="Bad" style:family="table-cell" style:parent-style-name="Default"><style:table-cell-properties fo:background-color="#ff0000" fo:border="0.06pt solid #000000"/></style:style>');
	const x = await copy(file);
	// A new rule elsewhere: the format above stays word for word.
	const added = await part(await save(file, await rule(x, "C1", { kind: "uniqueValues" })));
	assert.ok(added.includes(list.replace("<calcext:conditional-formats>", "").replace("</calcext:conditional-formats>", "")));
	// The bar's colour: its lengths, axis and automatic ends stay.
	const bar = await part(await save(file, await change(x, 1, { spec: { kind: "dataBar", color: "#ff00ff" }, look: {} })));
	assert.match(bar, /<calcext:data-bar calcext:min-length="0" calcext:max-length="100" calcext:gradient="false" calcext:negative-color="#abcdef" calcext:axis-position="middle" calcext:positive-color="#ff00ff" calcext:axis-color="#000000"><calcext:formatting-entry calcext:value="0" calcext:type="auto-minimum"\/>/);
	assert.match(bar, /some-new-thing/);
	// A changed look keeps the border the rules window doesn't show, and the style others may use stays.
	const styled = await save(file, await change(x, 3, { spec: { kind: "cellIs", operator: "greaterThan", formulas: ["3"] }, look: { fill: "#00ff00" } }));
	const styles = await part(styled, "styles.xml");
	assert.match(styles, /style:display-name="ConditionalStyle_1"[^>]*><style:table-cell-properties fo:background-color="#00ff00" fo:border="0.06pt solid #000000"/);
	assert.match(styles, /style:name="Bad"[^>]*><style:table-cell-properties fo:background-color="#ff0000"/);
	// Every other rule deleted: the one Ingot can't read is still there.
	const left = await part(await save(file, await clearConditions(x, "Data", null, parseXml, serialize)));
	assert.match(left, /some-new-thing/);
	assert.doesNotMatch(left, /data-bar/);
});

test("checks and rules follow cut cells, on the sheet and to another", async () => {
	const file = await ods();
	let x = await check(await copy(file), "A1:B2", { type: "whole", operator: "lessThan", formula1: "C1", allowBlank: true, arrow: true, errorStyle: "stop" });
	x = await rule(x, "A1:B2", { kind: "expression", formula: "$C1>100" }, { fill: "#ff0000" });
	const one = await save(file, x);
	const cut = (to: string, sheet: string) => async (from: Uint8Array) => moveCells(await copy(from), { sheet: "Data", toSheet: sheet, from: R("A1:B1"), row: R(to).r1, col: R(to).c1 }, [], parseXml, serialize);
	const near = await cut("A6", "Data")(one);
	assert.ok((await checks(near)).length > 0);
	await there(one, near);
	const far = await cut("B3", "My List")(one);
	assert.equal((await checks(far, 1)).length, 1);
	await there(one, far);
	await there(one, far, 1);
});

test("a flat .fods file keeps its new checks, rules and their styles", async () => {
	const flat = `<?xml version="1.0" encoding="UTF-8"?><office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:styles><style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles/><office:body><office:spreadsheet>${PLAIN}</office:spreadsheet></office:body></office:document>`;
	const bytes = new TextEncoder().encode(flat), zipped = await fodsToOds(bytes);
	let x = await check(await copy(zipped), "A1:A4", LIST);
	x = await rule(x, "B1:B4", { kind: "uniqueValues" }, { fill: "#aabbcc" });
	const back = await odsToFods(await save(zipped, x), parseXml, serialize), again = await copy(await fodsToOds(back));
	assert.deepEqual(await checks(again), await checks(x));
	assert.deepEqual(await rules(again), await rules(x));
	assert.match(new TextDecoder().decode(back), /<office:styles>.*ConditionalStyle_1.*<\/office:styles>/s);
});

test("LibreOffice's own file with rules saves nothing when nothing changed", async () => {
	const file = new Uint8Array(readFileSync("tests/fixtures/libreoffice-cond.ods"));
	const x = await copy(file);
	assert.equal(await save(file, x), file);
	const name = (await readWorkbook(x, parseXml)).sheets[0]!.name;
	const before = await rules(x), saved = await save(file, await rule(x, "Z1:Z9", { kind: "uniqueValues" }, { fill: "#aabbcc" }, name));
	assert.deepEqual((await rules(await copy(saved))).slice(1), before);
});

/** The sheet Data by another name, with a pivot table of its first two columns when `pivot`. */
const named = (name: string, pivot = false) => {
	const q = `'${name}'`;
	return PLAIN.replace('table:name="Data"', `table:name="${name}"`) + (pivot ? `<table:data-pilot-tables><table:data-pilot-table table:name="P" table:target-range-address="${q}.F1:${q}.G5"><table:source-cell-range table:cell-range-address="${q}.A1:${q}.B4"/><table:data-pilot-field table:source-field-name="1" table:orientation="row"/></table:data-pilot-table></table:data-pilot-tables>` : "");
};
const shifted = async (from: Uint8Array, s: Shift) => saveOds(from, await shiftStructure(await copy(from), s, parseXml, serialize), parseXml, serialize, s);

test("rows and columns of a sheet with a space in its name: a pivot table stops them, and checks and rules move", async () => {
	for (const name of ["Data", "My Data"]) {
		const pivot = await ods(named(name, true));
		for (const [axis, at, count] of [["row", 3, 1], ["row", 3, -1], ["col", 1, -2]] as const) await assert.rejects(shifted(pivot, { sheet: name, axis, at, count }), OdsSaveError, `${name}: ${axis} ${at} ${count}`);
		let file = await ods(named(name));
		file = await save(file, await check(await copy(file), "A2:A4", { type: "whole", operator: "greaterThan", formula1: "B2", allowBlank: true, arrow: true, errorStyle: "stop" }, name));
		file = await save(file, await rule(await copy(file), "B2:B4", { kind: "expression", formula: "A2>1" }, undefined, name));
		file = await save(file, await rule(await copy(file), "C2:C4", { kind: "containsBlanks" }, undefined, name));
		const back = await copy(await shifted(file, { sheet: name, axis: "row", at: 2, count: -1 }));
		assert.deepEqual((await checks(back)).map((c) => [c.cells, c.formula1]), [["A2 A3", "B2"]], name);
		assert.deepEqual((await rules(back)).map((r) => [r.cells, r.type, r.formulas]).sort(), [["B2:B3", "expression", ["A2>1"]], ["C2:C3", "containsBlanks", undefined]].sort(), name);
		assert.ok(!(await part(back, "xl/worksheets/sheet1.xml")).includes("#REF!"), name);
	}
});

test("rules on a sheet with a dot in its name", async () => {
	let file = await ods(named("v1.2"));
	for (const [n, cells] of [[1, "A1:A2"], [2, "B1:B2"], [3, "C1"]] as const) {
		file = await save(file, await rule(await copy(file), cells, { kind: "cellIs", operator: "greaterThan", formulas: ["2"] }, undefined, "v1.2"));
		assert.equal((await rules(await copy(file))).length, n);
	}
	assert.equal(targetRanges("$'v1.2'.A1:$'v1.2'.B3 'it''s 2.b'.D1 Data.C1:Data.C2 .E1:.E2"), "A1:B3 D1 C1:C2 E1:E2");
});

test("a list's item with a comma in it stays one when the check changes", async () => {
	const list = '<table:content-validations><table:content-validation table:name="v" table:condition="of:cell-content-is-in-list(&quot;a,b&quot;;&quot;c&quot;)" table:base-cell-address="Data.A1"/></table:content-validations>';
	const file = await ods(list + PLAIN.replace("<table:table-cell ", '<table:table-cell table:content-validation-name="v" '));
	const condition = async (spec: Partial<ValidationSpec>, ref = "A1") => {
		const xml = await part(await save(file, await check(await copy(file), ref, { ...LIST, ...spec })));
		return Array.from(parseXml(xml).getElementsByTagName("table:content-validation")).map((v) => v.getAttribute("table:condition")).pop();
	};
	assert.equal(await condition({ formula1: '"a,b,c"', prompt: "Pick one", promptTitle: "P" }), 'of:cell-content-is-in-list("a,b";"c")');
	assert.equal(await condition({ formula1: '"z,a,b,c,d"' }), 'of:cell-content-is-in-list("z";"a,b";"c";"d")');
	assert.equal(await condition({ formula1: '"a,c"' }), 'of:cell-content-is-in-list("a";"c")');
	// Typed on cells the list wasn't on, it's Excel's list.
	assert.equal(await condition({ formula1: '"a,b"' }, "C3"), 'of:cell-content-is-in-list("a";"b")');
});
