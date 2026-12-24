import { test } from "node:test";
import assert from "node:assert/strict";
import { Calculator, resultEdits } from "../src/calc";
import { euroConvert, wide } from "../src/own-functions";
import type { OwnCell } from "../src/own-functions";
import { placeCalls } from "../src/file-formula";
import type { Cell, CellValue, Workbook } from "../src/xlsx";

const num = (v: number): OwnCell => ({ kind: "number", value: v });

/** As the worker has a workbook: only its cells, without how many rows and columns it uses. */
function book(at: Record<string, Partial<Cell>>, date1904 = false): Workbook {
	const map = new Map<string, Cell>(Object.entries(at).map(([ref, c]): [string, Cell] => [ref, { value: null, text: "", ...c }]));
	return { sheets: [{ name: "S", cells: map, rows: 0, cols: 0 }], names: [], date1904 };
}

/** Evaluates formulas typed into an otherwise empty workbook. */
function answers(formulas: string[], at: Record<string, Partial<Cell>> = {}, language = "en-US"): CellValue[] {
	const c = new Calculator(book(at), undefined, "UTC", language);
	c.setMany("S", formulas.map((f, i) => ({ ref: `Z${i + 1}`, input: `=${f}` })));
	const out = formulas.map((_, i) => c.value("S", `Z${i + 1}`));
	c.free();
	return out;
}
function same(got: unknown, want: unknown, what: string): void {
	if (typeof want === "number" && typeof got === "number") assert.ok(Math.abs(got - want) <= 1e-12 * Math.max(1e-3, Math.abs(want)), `${what}: ${got}, Excel has ${want}`);
	else assert.equal(got, want, what);
}

test("a formula's calls Ingot works out can sit anywhere in it, and read each other and the cells they need", () => {
	const c = new Calculator(book({ A1: { value: 1 }, A2: { value: 2 }, B1: { value: "x" } }), undefined, "UTC", "ja-JP");
	const type = (ref: string, f: string) => { c.set("S", ref, `=${f}`); return c.value("S", ref); };
	assert.equal(type("D1", 'ROUND(EUROCONVERT(A2,"EUR","DEM"),0)*2+1'), 9);
	assert.equal(type("D2", 'IF(A1=1,EUROCONVERT(D1-8,"EUR","DEM"),"no")'), 1.96);
	assert.equal(type("D3", 'EUROCONVERT(EUROCONVERT(A1,"EUR","DEM"),"DEM","EUR")'), 1);
	assert.equal(type("D4", 'EUROCONVERT(SUM(A1:A2),"EUR","DEM")'), 5.87);
	assert.equal(type("E1", "DBCS(A1:A2)"), "１");
	assert.equal(c.value("S", "E2"), "２");
	c.set("S", "A2", "10");
	assert.deepEqual([c.value("S", "D1"), c.value("S", "D2"), c.value("S", "E2")], [41, 64.54, "１０"]);
	c.free();
});

test("a saved answer Ingot doesn't agree with is kept, and one lost to an edit isn't saved, nor what follows from it", () => {
	const wrong = book({ A1: { value: 1 }, C1: { value: 99, formula: 'EUROCONVERT(A1,"EUR","DEM")' } }), k = new Calculator(wrong);
	k.set("S", "A1", "2");
	assert.deepEqual(resultEdits(k.changedFormulaCells(), wrong, () => false), { edits: [], stale: true });
	k.free();
	const wb = book({ A1: { value: 1 }, C1: { value: 1.96, formula: 'EUROCONVERT(A1,"EUR","DEM")' }, D1: { value: 1.96, formula: "IFERROR(C1,0)" } }), c = new Calculator(wb);
	assert.deepEqual(c.changedFormulaCells(), []);
	c.set("S", "A1", "1 or 2");
	assert.deepEqual(resultEdits(c.changedFormulaCells(), wb, () => false), { edits: [], stale: true });
	c.set("S", "A1", "1");
	assert.ok(c.changedFormulaCells().every((r) => r.trusted && r.value === 1.96));
	c.free();
});

test("EUROCONVERT gives what Excel's Euro Currency Tools does", () => {
	// Microsoft's examples, then answers recorded from the add-in in DNA Calc's tests (MIT).
	const recorded: [string, CellValue][] = [
		['EUROCONVERT(1.2,"DEM","EUR")', 0.61],
		['EUROCONVERT(1,"FRF","EUR",TRUE,3)', 0.152],
		['EUROCONVERT(1,"FRF","EUR",FALSE,3)', 0.15],
		['EUROCONVERT(1,"FRF","DEM",TRUE,3)', 0.29728616],
		['[1]!EUROCONVERT(6,"EUR","GRD")', 2045],
		['[1]!EUROCONVERT(0.375,"EUR","SIT")', 89.87],
		['[1]!EUROCONVERT(1,"DEM","FRF",TRUE)', 3.3538548851382761],
		['[1]!EUROCONVERT(1,"DEM","FRF",TRUE,3)', 3.3519402700000001],
		['[1]!EUROCONVERT(1,"DEM","FRF",FALSE,2)', "#VALUE!"],
		['[1]!EUROCONVERT(1.23456,"DEM","DEM")', 1.23456],
		['EUROCONVERT(100,"ABC","EUR")', "#VALUE!"],
	];
	const got = answers(recorded.map(([f]) => f));
	recorded.forEach(([f, want], i) => same(got[i], want, f));
	assert.equal(euroConvert([num(1e307), { kind: "text", value: "EUR" }, { kind: "text", value: "ITL" }]), 0);
});

test("DBCS goes by the language Excel is in", () => {
	assert.deepEqual(answers(['DBCS("ABC ｶﾞ")', "DBCS(A1)", "DBCS(TRUE)", "DBCS(1/0)"], { A1: { value: 12.5 } }), ["ABC ｶﾞ", "12.5", "TRUE", "#DIV/0!"]);
	assert.deepEqual(answers(['DBCS("ABC 123")', 'JIS("ﾊﾟﾋﾟﾌﾟﾍﾟﾎﾟ")', "DBCS(TRUE)", "DBCS(1/0)", 'DBCS("漢ｱ字")'], {}, "ja-JP"), ["ＡＢＣ　１２３", "パピプペポ", "ＴＲＵＥ", "#DIV/0!", "漢ア字"]);
	assert.equal(wide("ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ", "ja"), "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン");
	assert.equal(wide("ｶﾞ", "ja"), "ガ");
	assert.equal(wide("ﾞ", "ja"), "゛");
	assert.equal(wide("!@#$% ｶﾞ", "zh-CN"), "！＠＃＄％　ｶﾞ");
	assert.equal(wide('"', "ja"), null);
});

test("only calls whose arguments mean something outside the formula are taken out of it", () => {
	const own = (f: string) => f === "DBCS";
	const put = (f: string) => placeCalls(f, own, (_, a) => `<${a.join("|")}>`);
	assert.equal(put('1+_xlfn.DBCS(A1,{1,2},DBCS("a,b"))&"DBCS(1)"'), '1+<A1|{1,2}|<"a,b">>&"DBCS(1)"');
	assert.equal(put("LET(x,1,DBCS(x))"), "LET(x,1,DBCS(x))");
});

test("GROUPBY over whole columns reads all of them, in the worker too", () => {
	const at: Record<string, Partial<Cell>> = { D1: { value: null, formula: "_xlfn.GROUPBY(A:A,B:B,_xleta.SUM,0,0)", spill: "D1:E1" } };
	for (let r = 1; r <= 300; r++) Object.assign(at, { [`A${r}`]: { value: "x" }, [`B${r}`]: { value: 1 } });
	const c = new Calculator(book(at));
	assert.equal(c.value("S", "E1"), 300);
	c.free();
});


test("a call with no answer holds back only what follows from it, until it has one again", () => {
	const wb = book({
		A1: { value: 1 }, C1: { value: 1 },
		B1: { value: 1.95583, formula: 'EUROCONVERT(A1,"EUR","DEM",TRUE)' }, D1: { value: 2, formula: "C1*2" },
		E1: { value: 2.95583, formula: "IFERROR(B1,0)+C1" }, F1: { value: 3.95583, formula: "SUM(E1:E3)+1" }, G1: { value: 3, formula: "D1+1" },
	});
	const c = new Calculator(wb);
	const type = (ref: string, v: string) => { c.set("S", ref, v); const r = resultEdits(c.changedFormulaCells(), wb, () => false); return { edits: Object.fromEntries(r.edits.map((e) => [e.ref, e.value])), stale: r.stale }; };
	type("A1", "1 or 2");
	const now = type("C1", "5");
	assert.deepEqual(now, { edits: { D1: 10, G1: 11 }, stale: true });
	assert.deepEqual(c.results().filter((r) => !r.trusted).map((r) => r.ref), ["B1", "E1", "F1"]);
	assert.equal(type("C1", "6").stale, true, "still for Excel to work out");
	const back = type("A1", "1").edits;
	assert.deepEqual(Object.keys(back).sort(), ["B1", "E1", "F1"]);
	same(back["E1"], 7.95583, "E1");
	assert.deepEqual(Object.keys(type("C1", "7").edits).sort(), ["D1", "E1", "F1", "G1"]);
	c.free();
});

test("an array that changes size as a call loses its answer isn't saved, nor what read the cells it filled", () => {
	const wb = book({
		A1: { value: 1 }, C1: { value: 1 }, B1: { value: 1.96, formula: 'EUROCONVERT(A1,"EUR","DEM")' },
		G1: { value: 1, formula: '_xlfn.IFERROR(_xlfn.VSTACK(C1,B1),"none")', spill: "G1:G2", dynamic: true }, G2: { value: 1.96 }, H1: { value: 1.96, formula: "G2*1" },
		K1: { value: "02:00", formula: 'TEXT(C1/12,"[hh]:mm")' }, L1: { value: 2, formula: "C1*2" },
	});
	const c = new Calculator(wb);
	const type = (ref: string, v: string) => { c.set("S", ref, v); const arrays = c.arrays(); return { arrays, edits: resultEdits(c.changedFormulaCells(), wb, () => false).edits.map((e) => e.ref).sort() }; };
	const lost = type("A1", "1 or 2");
	assert.deepEqual(lost.arrays.map((a) => [a.ref, a.values, a.trusted]), [["G1", [["none"]], false]]);
	assert.deepEqual(lost.edits, []);
	assert.deepEqual(type("C1", "2").edits, ["K1", "L1"]);
	const back = type("A1", "2");
	assert.deepEqual(back.arrays.map((a) => [a.ref, a.values, a.trusted]), [["G1", [[2], [3.91]], true]]);
	assert.ok(back.edits.includes("H1") && back.edits.includes("B1"));
	assert.deepEqual(type("A1", "2").arrays, []);
	c.free();
});

test("a long chain up the sheet from a call with no answer is followed, and nothing else is held back", () => {
	const at: Record<string, Partial<Cell>> = { A1: { value: 1 }, C1: { value: 1 }, D1: { value: 2, formula: "C1*2" }, B300: { value: 1.96, formula: 'EUROCONVERT(A1,"EUR","DEM")' } };
	for (let r = 1; r < 300; r++) at[`B${r}`] = { value: 1.96, formula: `IFERROR(B${r + 1},0)` };
	const wb = book(at), c = new Calculator(wb);
	c.set("S", "A1", "1 or 2");
	c.changedFormulaCells();
	c.set("S", "C1", "5");
	const out = c.changedFormulaCells();
	assert.deepEqual(out.filter((x) => x.trusted).map((x) => [x.ref, x.value]), [["D1", 10]]);
	assert.equal(out.length, 301);
	c.free();
});
