// Recalculates every formula in the .xlsx files under corpus/ with IronCalc and compares the result with the value the
// file's own spreadsheet app saved. Measures how often Ingot's recalculation agrees with Excel or LibreOffice, and how
// long it takes. Each file runs in a worker thread with a time limit, since some test files take minutes.
// Run: npm run eval:calc [folder]
import { lstatSync, readFileSync, readdirSync } from "fs";
import { join, relative } from "path";
import { Worker, isMainThread, parentPort, workerData } from "worker_threads";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";
import { Calculator, isEngineGap, sameValue } from "../src/calc";

const LIMIT_MS = 15000;
const PARALLEL = 6;

interface Result { file: string; formulas: number; agree: number; kept: number; ms: number; unknown: string[]; wrong: string[]; error?: string; timeout?: boolean }

async function check(file: string, root: string): Promise<Result | null> {
	const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
	let wb;
	try { wb = await readWorkbook(readFileSync(file), parseXml); } catch { return null; }
	const cells = wb.sheets.flatMap((s) => [...s.cells].filter(([, c]) => c.formula && c.value !== null).map(([ref, c]) => ({ s: s.name, ref, c })));
	if (!cells.length) return null;
	const r: Result = { file: relative(root, file), formulas: cells.length, agree: 0, kept: 0, ms: 0, unknown: [], wrong: [] };
	const t = performance.now();
	let calc: Calculator;
	try { calc = new Calculator(wb); } catch (e) { r.error = (e as Error).message; return r; }
	r.ms = performance.now() - t;
	for (const { s, ref, c } of cells) {
		let v;
		try { v = calc.value(s, ref); } catch { continue; }
		if (sameValue(v, c.value) || (typeof v === "number" && typeof c.value === "number" && Math.abs(v - c.value) <= 1e-9 * Math.max(1, Math.abs(c.value)))) { r.agree++; continue; }
		if (isEngineGap(v, c.value)) {
			// Ingot keeps the saved value here, so this cell would stay right.
			r.kept++;
			if (v === "#NAME?") for (const m of (c.formula ?? "").matchAll(/([A-Z][A-Z0-9.]*)\(/gi)) r.unknown.push(m[1]!.toUpperCase().replace(/^_XLFN\./, ""));
		} else if (r.wrong.length < 3) r.wrong.push(`${s}!${ref} =${c.formula?.slice(0, 60)} saved ${JSON.stringify(c.value)} got ${JSON.stringify(v)}`);
	}
	calc.free();
	return r;
}

if (!isMainThread) {
	const { file, root } = workerData as { file: string; root: string };
	parentPort!.postMessage(await check(file, root));
} else {
	const root = process.argv[2] ?? "corpus";
	const files: string[] = [];
	const walk = (dir: string) => {
		for (const name of readdirSync(dir)) {
			if (name === ".git" || name.startsWith("_")) continue;
			const p = join(dir, name);
			const st = lstatSync(p);
			if (st.isSymbolicLink()) continue;
			if (st.isDirectory()) walk(p);
			else if (name.toLowerCase().endsWith(".xlsx")) files.push(p);
		}
	};
	walk(root);
	const self = new URL(import.meta.url);
	const run = (file: string) => new Promise<Result | null>((resolve) => {
		const w = new Worker(self, { workerData: { file, root } });
		const timer = setTimeout(() => { void w.terminate(); resolve({ file: relative(root, file), formulas: 0, agree: 0, kept: 0, ms: LIMIT_MS, unknown: [], wrong: [], timeout: true }); }, LIMIT_MS);
		w.on("message", (m: Result | null) => { clearTimeout(timer); void w.terminate(); resolve(m); });
		w.on("error", (e) => { clearTimeout(timer); resolve({ file: relative(root, file), formulas: 0, agree: 0, kept: 0, ms: 0, unknown: [], wrong: [], error: e.message }); });
	});
	const results: Result[] = [];
	let next = 0;
	await Promise.all(Array.from({ length: PARALLEL }, async () => {
		while (next < files.length) {
			const r = await run(files[next++]!);
			if (r) results.push(r);
		}
	}));
	const timed = results.filter((r) => r.timeout);
	const ok = results.filter((r) => !r.timeout && !r.error);
	const formulas = ok.reduce((n, r) => n + r.formulas, 0);
	const agree = ok.reduce((n, r) => n + r.agree, 0);
	const unknown = new Map<string, number>();
	for (const r of ok) for (const f of r.unknown) unknown.set(f, (unknown.get(f) ?? 0) + 1);
	const times = ok.map((r) => r.ms).sort((a, b) => a - b);
	const pct = (q: number) => Math.round(times[Math.floor(q * (times.length - 1))] ?? 0);
	const kept = ok.reduce((n, r) => n + r.kept, 0);
	console.log(`${results.length} files with calculated formulas; ${formulas} formulas in ${ok.length} files.`);
	console.log(`IronCalc matches the saved value on ${agree} (${(100 * agree / Math.max(1, formulas)).toFixed(1)}%); on ${kept} more it can't calculate and Ingot keeps the saved value. Right after a recalculation: ${(100 * (agree + kept) / Math.max(1, formulas)).toFixed(1)}%.`);
	console.log(`Load + calculate time: median ${pct(0.5)} ms, 95th percentile ${pct(0.95)} ms, max ${pct(1)} ms. Over ${LIMIT_MS / 1000}s: ${timed.length} files. Engine errors: ${results.filter((r) => r.error).length}.`);
	for (const r of timed) console.log(`  slow: ${r.file}`);
	console.log("\nFunctions in formulas that gave #NAME? (likely unsupported):");
	console.log([...unknown].sort((a, b) => b[1] - a[1]).slice(0, 25).map(([f, n]) => `${f} ${n}`).join(", "));
	console.log("\nFiles with the most disagreements:");
	for (const r of [...ok].sort((a, b) => (b.formulas - b.agree - b.kept) - (a.formulas - a.agree - a.kept)).slice(0, 12)) console.log(`  ${r.formulas - r.agree - r.kept}/${r.formulas}  ${r.file}  ${r.wrong[0] ?? (r.unknown.length ? "#NAME?: " + [...new Set(r.unknown)].slice(0, 4).join(",") : "")}`);
	console.log("\nOther disagreements:");
	for (const w of ok.flatMap((r) => r.wrong.map((x) => `${r.file.split("/").pop()} ${x}`)).slice(0, 30)) console.log(`  ${w}`);
}
