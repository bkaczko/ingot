// Reads every .xlsx under the folders given twice, through the fast sheet scanner and through the XML document reader,
// and reports any cell (or filled empty cell) that differs, and how much time the scanner saves. Run: node scripts/run-ts.mjs scripts/scan-check.ts corpus
import { lstatSync, readFileSync, readdirSync } from "fs";
import { join } from "path";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";

const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
function* walk(dir: string): Generator<string> {
	for (const name of readdirSync(dir)) {
		if (name === ".git" || name === "node_modules") continue;
		const p = join(dir, name);
		const st = lstatSync(p);
		if (st.isSymbolicLink()) continue;
		if (st.isDirectory()) yield* walk(p);
		else if (name.toLowerCase().endsWith(".xlsx")) yield p;
	}
}
let files = 0, differ = 0, cells = 0, tFast = 0, tSlow = 0;
for (const root of process.argv.slice(2)) for (const file of walk(root)) {
	const data = readFileSync(file);
	let a, b;
	let t = performance.now();
	try { b = await readWorkbook(data, parseXml, { fast: false }); } catch { continue; }
	tSlow += performance.now() - t;
	t = performance.now();
	try { a = await readWorkbook(data, parseXml); } catch (e) { differ++; console.log(`THROWS ${file}: ${(e as Error).message}`); continue; }
	tFast += performance.now() - t;
	files++;
	const problems: string[] = [];
	if (a.sheets.length !== b.sheets.length) problems.push("sheet count");
	for (let i = 0; i < Math.min(a.sheets.length, b.sheets.length); i++) {
		const x = a.sheets[i]!, y = b.sheets[i]!;
		if (x.rows !== y.rows || x.cols !== y.cols) problems.push(`${y.name} size ${x.rows}x${x.cols} vs ${y.rows}x${y.cols}`);
		if (x.cells.size !== y.cells.size) problems.push(`${y.name} cells ${x.cells.size} vs ${y.cells.size}`);
		if (JSON.stringify([...(x.blank ?? [])]) !== JSON.stringify([...(y.blank ?? [])])) problems.push(`${y.name} filled empty cells ${x.blank?.size ?? 0} vs ${y.blank?.size ?? 0}`);
		if (JSON.stringify([...(x.heights ?? [])]) !== JSON.stringify([...(y.heights ?? [])])) problems.push(`${y.name} row heights ${x.heights?.size ?? 0} vs ${y.heights?.size ?? 0}`);
		for (const [ref, c] of y.cells) {
			cells++;
			const d = x.cells.get(ref);
			if (JSON.stringify(d) !== JSON.stringify(c)) { problems.push(`${y.name}!${ref} ${JSON.stringify(d)} vs ${JSON.stringify(c)}`); break; }
		}
	}
	if (problems.length) { differ++; if (differ <= 15) console.log(`DIFF ${file}: ${problems.slice(0, 2).join("; ")}`); }
}
console.log(`\n${files} workbooks, ${cells} cells: ${differ} differ. Reading took ${(tFast / 1000).toFixed(1)} s fast vs ${(tSlow / 1000).toFixed(1)} s through documents.`);
