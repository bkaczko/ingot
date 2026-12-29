import { test } from "node:test";
import assert from "node:assert/strict";
import { buildGraph, nodeAt, parseFormula, sheetDetail, sheetGraph, traced } from "../src/graph";
import type { Cell, Sheet, Workbook } from "../src/xlsx";

/** A workbook from "A1" → value or "=formula". */
function book(sheets: Record<string, Record<string, string | number>>, names: Workbook["names"] = []): Workbook {
	return {
		date1904: false,
		names,
		sheets: Object.entries(sheets).map(([name, cells]): Sheet => {
			const map = new Map<string, Cell>();
			let rows = 0, cols = 0;
			for (const [ref, v] of Object.entries(cells)) {
				const formula = typeof v === "string" && v.startsWith("=") ? v.slice(1) : undefined;
				map.set(ref, { value: formula ? 0 : v, text: String(v), formula });
				const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
				rows = Math.max(rows, Number(m[2]));
				cols = Math.max(cols, m[1]!.charCodeAt(0) - 64);
			}
			return { name, cells: map, rows, cols };
		}),
	};
}

const edges = (wb: Workbook) => buildGraph(wb).edges.map((e) => `${e.from} -> ${e.to}`).sort();

test("filled-down formulas share one key", () => {
	assert.equal(parseFormula("B2*C2", 2, 4).key, parseFormula("B3*C3", 3, 4).key);
	assert.notEqual(parseFormula("B2*$C$2", 2, 4).key, parseFormula("B3*$C$3", 3, 4).key);
	assert.equal(parseFormula("SUM(\"B2\")", 1, 1).refs.length, 0); // text, not a reference
	assert.equal(parseFormula("LOG10(A1)", 1, 2).refs.length, 1); // LOG10 is a function
	assert.deepEqual(parseFormula("'Net Worth'!B7+Tax", 1, 1).refs[0]?.sheet, "Net Worth");
	assert.deepEqual(parseFormula("Tax_Rate*2", 1, 1).names, ["Tax_Rate"]);
	assert.equal(parseFormula("INDIRECT(A1)", 1, 2).dynamic, true);
	assert.equal(parseFormula("SUM(Sales[Amount])", 1, 2).dynamic, true);
	assert.deepEqual(parseFormula("A1*0.0725+ROUND(B1,2)+12", 1, 3).numbers, ["0.0725", "12"]);
});

test("a filled-down column is one block; each column it reads is one input", () => {
	const wb = book({ S: { A1: "Price", B1: "Qty", C1: "Total", A2: 1, A3: 2, A4: 3, B2: 4, B3: 5, B4: 6, C2: "=A2*B2", C3: "=A3*B3", C4: "=A4*B4", C5: "=SUM(C2:C4)" } });
	const g = buildGraph(wb);
	assert.deepEqual(g.nodes.filter((n) => n.kind === "block").map((n) => n.range).sort(), ["C2:C4", "C5"]);
	assert.deepEqual(g.nodes.filter((n) => n.kind === "input").map((n) => `${n.range} ${n.label}`).sort(), ["A2:A4 Price", "B2:B4 Qty"]);
	assert.equal(g.nodes.find((n) => n.range === "C2:C4")?.label, "Total");
	assert.deepEqual(edges(wb), ["S!A2:A4 -> S!C2:C4", "S!B2:B4 -> S!C2:C4", "S!C2:C4 -> S!C5"]);
});

test("references across sheets, whole columns, names and other workbooks", () => {
	const wb = book(
		{ Data: { A1: 5, A2: 6, B1: 0.07 }, Calc: { A1: "=SUM(Data!A:A)", A2: "=A1*Rate", A3: "=[1]Prices!B2+A1" } },
		[{ name: "Rate", formula: "Data!$B$1" }],
	);
	assert.deepEqual(edges(wb), ["Calc!A1 -> Calc!A2", "Calc!A1 -> Calc!A3", "Data!A1:A2 -> Calc!A1", "Data!B1 -> Calc!A2", "external:1 -> Calc!A3"]);
});

test("a list of assumptions read one by one stays apart; a column summed whole is one input", () => {
	const wb = book({ S: { A1: "Rent", B1: 2400, A2: "Growth", B2: 0.03, D1: 5, D2: 6, D3: 7, E1: "=B1*12", E2: "=E1*(1+B2)", E3: "=SUM(D1:D3)" } });
	const inputs = buildGraph(wb).nodes.filter((n) => n.kind === "input").map((n) => n.range).sort();
	assert.deepEqual(inputs, ["B1", "B2", "D1:D3"]);
});

test("a number typed into two formulas becomes a constant node", () => {
	const wb = book({ S: { A1: 10, A2: 20, B1: "=A1*0.0725", B2: "=A2+5", C1: "=A2*0.0725+1" } });
	const g = buildGraph(wb);
	const c = g.nodes.find((n) => n.kind === "constant");
	assert.equal(c?.range, "0.0725");
	assert.equal(g.edges.filter((e) => e.from === c?.id).length, 2);
});

test("finds the node holding a cell and traces it", () => {
	const wb = book({ S: { A1: 1, B1: "=A1*2", C1: "=B1+1", D1: "=C1-3" } }); // different shapes, so not one block
	const g = buildGraph(wb);
	assert.equal(nodeAt(g, "S", "B1")?.id, "S!B1");
	assert.deepEqual([...traced(g, "S!B1", 1)].sort(), ["S!A1", "S!B1", "S!C1"]);
	assert.equal(traced(g, "S!B1", 3).size, 4);
	// Something else fed by A1 is a sibling of B1, not part of its trace.
	const wb2 = book({ S: { A1: 1, B1: "=A1*2", C1: "=A1+1" } });
	assert.deepEqual([...traced(buildGraph(wb2), "S!B1", 5)].sort(), ["S!A1", "S!B1"]);
});

test("table columns, this-row references and the table they sit in", async () => {
	const { readFileSync } = await import("fs");
	const { DOMParser } = await import("@xmldom/xmldom");
	const { readWorkbook } = await import("../src/xlsx");
	const wb = await readWorkbook(readFileSync("tests/fixtures/references.xlsx"), (s) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document);
	assert.deepEqual(wb.tables?.map((t) => [t.name, t.sheet, t.ref, t.columns.join(",")]), [["Sales", "Sales", "A1:D4", "Item,Qty,Price,Total"]]);
	const g = buildGraph(wb);
	const e = g.edges.map((x) => `${x.from} -> ${x.to}`).sort();
	// [@Qty]*[@Price] filled down the Total column is one block reading the Qty and Price columns.
	assert.ok(e.includes("Sales!B2:B4 -> Sales!D2:D4"), e.join("\n"));
	assert.ok(e.includes("Sales!C2:C4 -> Sales!D2:D4"));
	assert.ok(e.includes("Sales!D2:D4 -> Sales!G1")); // SUM(Sales[Total])
	assert.ok(e.includes("Sales!G2 -> Sales!G5")); // SUM(G2#): the array formula's block
	// SUM(Jan:Mar!B1) reads B1 on each of the three sheets.
	for (const m of ["Jan", "Feb", "Mar"]) assert.ok(e.includes(`${m}!B1 -> Quarter!B1`), m);
	assert.equal(g.nodes.some((n) => n.dynamic), false);
});

test("cells an array formula fills belong to it, not to the inputs", () => {
	const wb = book({ S: { A1: 1, A2: 2, B1: "=A1:A2*2", B2: 4, C1: "=SUM(B1#)" } });
	wb.sheets[0]!.cells.get("B1")!.spill = "B1:B2";
	const g = buildGraph(wb);
	assert.deepEqual(g.nodes.filter((n) => n.kind === "input").map((n) => n.range), ["A1:A2"]);
	assert.deepEqual(edges(wb), ["S!A1:A2 -> S!B1", "S!B1 -> S!C1"]);
	// Excel stores B1# as _xlfn.ANCHORARRAY(B1).
	const stored = book({ S: { A1: 1, A2: 2, B1: "=A1:A2*2", B2: 4, C1: "=SUM(_xlfn.ANCHORARRAY(B1))+SUM(_xlfn.ANCHORARRAY(S!$B$1))" } });
	stored.sheets[0]!.cells.get("B1")!.spill = "B1:B2";
	assert.deepEqual(edges(stored), ["S!A1:A2 -> S!B1", "S!B1 -> S!C1"]);
});

test("INDIRECT of fixed text is traced; INDIRECT of a cell isn't", () => {
	const wb = book({ S: { A1: 5, B1: "=INDIRECT(\"A1\")*2", C1: "=INDIRECT(D1)", D1: "A1" } });
	const g = buildGraph(wb);
	assert.ok(edges(wb).includes("S!A1 -> S!B1"));
	assert.deepEqual(g.nodes.filter((n) => n.kind === "block").map((n) => [n.range, !!n.dynamic]), [["B1", false], ["C1", true]]);
});

test("unknown tables and 3D spans stay marked as untraceable", () => {
	const wb = book({ S: { A1: "=SUM(Nope[Col])", A2: "=SUM(X:Y!B1)" } });
	assert.deepEqual(buildGraph(wb).nodes.map((n) => n.dynamic), [true, true]);
});

test("the sheet overview joins sheets that read each other; a sheet's detail adds its direct neighbors", () => {
	const wb = book({ In: { A1: 1, A2: 2 }, Calc: { A1: "=In!A1*2", A2: "=A1+In!A2" }, Out: { A1: "=Calc!A2" } });
	const g = buildGraph(wb);
	const s = sheetGraph(g);
	assert.deepEqual(s.nodes.map((n) => `${n.id} ${n.cells}`).sort(), ["sheet:Calc 2", "sheet:In 0", "sheet:Out 1"]);
	assert.deepEqual(s.edges.map((e) => `${e.from} -> ${e.to}`).sort(), ["sheet:Calc -> sheet:Out", "sheet:In -> sheet:Calc"]);
	const d = sheetDetail(g, "Out");
	assert.deepEqual(d.nodes.map((n) => n.id).sort(), ["Calc!A2", "Out!A1"]);
});

test("sheets and names in any script, a sheet's own names, and names made of names", () => {
	const wb = book({ Données: { A1: 2 }, 売上: { A1: 3 }, Main: { B1: "=Données!A1*2", B2: "=売上!A1*2", B3: "=Data!Rate*2", B4: "=Double*3", B5: "=taux_é+1" }, Data: { A1: 5 } },
		[{ name: "Rate", formula: "Data!$A$1", scope: 3 }, { name: "Base", formula: "Data!$A$1" }, { name: "Double", formula: "Base*2" }, { name: "Loop", formula: "Loop" }, { name: "taux_é", formula: "Data!$A$1" }] as Workbook["names"]);
	const got = edges(wb).join("\n");
	for (const want of ["Données!A1 -> Main!B1", "売上!A1 -> Main!B2", "Data!A1 -> Main!B3", "Data!A1 -> Main!B4", "Data!A1 -> Main!B5"]) assert.ok(got.includes(want), `${want} in\n${got}`);
	assert.ok(edges(book({ S: { A1: 1, B1: "=a1*2" } })).includes("S!A1 -> S!B1"), "a .csv file's formula in small letters");
	assert.doesNotThrow(() => buildGraph(book({ S: { B1: "=Loop+1" } }, [{ name: "Loop", formula: "Loop+1" }] as Workbook["names"])));
});

test("a tall sheet's graph takes no longer per row than a short one's", () => {
	const tall: Record<string, string | number> = { A1: "Name", B1: "Amount" };
	for (let r = 2; r < 20000; r++) { tall[`B${r}`] = r; if (r % 3 === 0) tall[`D${r}`] = `=B${r}*${r}`; }
	const t = Date.now();
	buildGraph(book({ S: tall }));
	assert.ok(Date.now() - t < 5000);
});

test("[0] in a formula is the workbook itself", () => {
	const wb = book({ S: { A1: 1, B1: "=[0]!Rate*2" } }, [{ name: "Rate", formula: "S!$A$1" }] as Workbook["names"]);
	assert.deepEqual(edges(wb), ["S!A1 -> S!B1"]);
});
