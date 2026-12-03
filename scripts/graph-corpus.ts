// Builds the formula graph of every .xlsx under corpus/ (or the folder given): how long it takes, how far it compresses
// the formulas, and whether its edges match a slow cell-by-cell check (every formula read on its own, not per block).
// Run: npm run eval:graph [folder]
import { lstatSync, readFileSync, readdirSync } from "fs";
import { join, relative } from "path";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook, colToIndex } from "../src/xlsx";
import { buildGraph, formulaContext, parseFormula, FormulaGraph } from "../src/graph";

const root = process.argv[2] ?? "corpus";
const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;

function* walk(dir: string): Generator<string> {
	for (const name of readdirSync(dir)) {
		if (name === ".git" || name === "node_modules" || name.startsWith("_")) continue;
		const p = join(dir, name);
		const st = lstatSync(p);
		if (st.isSymbolicLink()) continue;
		if (st.isDirectory()) yield* walk(p);
		else if (name.toLowerCase().endsWith(".xlsx")) yield p;
	}
}

const at = (ref: string) => {
	const m = /^([A-Z]+)(\d+)$/.exec(ref)!;
	return { col: colToIndex(m[1]!), row: Number(m[2]) };
};

/** Edges worked out one formula cell at a time, the slow obvious way. */
function slowEdges(wb: Awaited<ReturnType<typeof readWorkbook>>, g: FormulaGraph): Set<string> {
	const owner = new Map<string, string>(); // "Sheet!A1" → node id
	for (const n of g.nodes) {
		if (n.kind !== "block" && n.kind !== "input") continue;
		const [a, b = a] = n.range.split(":") as [string, string?];
		const p = at(a), q = at(b!);
		for (let r = p.row; r <= q.row; r++) for (let c = p.col; c <= q.col; c++) owner.set(`${n.sheet}!${r},${c}`, n.id);
	}
	const byName = new Map(wb.sheets.map((s) => [s.name.toLowerCase(), s]));
	const out = new Set<string>();
	for (const sheet of wb.sheets) {
		for (const [ref, cell] of sheet.cells) {
			if (!cell.formula) continue;
			const pos = at(ref);
			const me = owner.get(`${sheet.name}!${pos.row},${pos.col}`)!;
			for (const r of parseFormula(cell.formula, pos.row, pos.col, formulaContext(wb, sheet.name)).refs) {
				if (r.external !== undefined) continue;
				const target = r.sheet === undefined ? sheet : byName.get(r.sheet.toLowerCase());
				if (!target) continue;
				const r1 = Math.min(r.rect.r1, r.rect.r2), r2 = Math.min(Math.max(r.rect.r1, r.rect.r2), Math.max(target.rows, 1));
				const c1 = Math.min(r.rect.c1, r.rect.c2), c2 = Math.min(Math.max(r.rect.c1, r.rect.c2), Math.max(target.cols, 1));
				for (const k of target.cells.keys()) {
					const p = at(k);
					if (p.row < r1 || p.row > r2 || p.col < c1 || p.col > c2) continue;
					const from = owner.get(`${target.name}!${p.row},${p.col}`);
					if (from && from !== me) out.add(`${from} -> ${me}`);
				}
			}
		}
	}
	return out;
}

let extras = 0, files = 0, withFormulas = 0, checked = 0, mismatched = 0, failed = 0, formulaCells = 0, blockNodes = 0, slowest = 0, slowestFile = "";
const times: number[] = [];
for (const file of walk(root)) {
	let wb;
	try {
		wb = await readWorkbook(readFileSync(file), parseXml);
	} catch {
		continue; // the reader's own failures are counted by npm run eval
	}
	files++;
	const n = wb.sheets.reduce((s, sh) => s + [...sh.cells.values()].filter((c) => c.formula).length, 0);
	if (!n) continue;
	withFormulas++;
	const t = performance.now();
	let g: FormulaGraph;
	try {
		g = buildGraph(wb);
	} catch (e) {
		failed++;
		console.log(`FAIL ${relative(root, file)}: ${(e as Error).message}`);
		continue;
	}
	const ms = performance.now() - t;
	times.push(ms);
	if (ms > slowest) { slowest = ms; slowestFile = relative(root, file); }
	formulaCells += n;
	blockNodes += g.nodes.filter((x) => x.kind === "block").length;
	const cellCount = wb.sheets.reduce((s, sh) => s + sh.cells.size, 0);
	if (n <= 5000 && cellCount <= 50000) {
		checked++;
		const fast = new Set(g.edges.filter((e) => !/^(constant|name|external):/.test(e.from)).map((e) => `${e.from} -> ${e.to}`));
		const slow = slowEdges(wb, g);
		const missing = [...slow].filter((e) => !fast.has(e));
		const extra = [...fast].filter((e) => !slow.has(e));
		// Defined names add edges the slow check doesn't follow, so only missing edges count against the graph.
		const usesNames = new Set(g.nodes.filter((x) => x.kind === "block" && /[A-Za-z_][\w.]*(?![\w(!])/.test((x.formula ?? "").replace(/"[^"]*"|'[^']*'!|\$?[A-Z]{1,3}\$?\d+|TRUE|FALSE/g, ""))).map((x) => x.id));
		extras += extra.filter((e) => !usesNames.has(e.split(" -> ")[1]!)).length;
		if (missing.length) {
			mismatched++;
			if (mismatched <= 10) console.log(`MISMATCH ${relative(root, file)}: missing ${missing.slice(0, 3).join("; ")}${extra.length ? ` (extra ${extra.length})` : ""}`);
		}
	}
}
times.sort((a, b) => a - b);
console.log(`\n${files} workbooks read, ${withFormulas} with formulas, ${failed} failed to graph`);
console.log(`${formulaCells} formula cells became ${blockNodes} blocks (${(formulaCells / Math.max(blockNodes, 1)).toFixed(1)}x fewer)`);
console.log(`time: median ${times[Math.floor(times.length / 2)]?.toFixed(1)} ms, p99 ${times[Math.floor(times.length * 0.99)]?.toFixed(0)} ms, slowest ${slowest.toFixed(0)} ms (${slowestFile})`);
console.log(`edges match the cell-by-cell check in ${checked - mismatched}/${checked} workbooks; ${extras} extra edges on formulas without names`);
