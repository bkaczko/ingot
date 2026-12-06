// Checks inserting and deleting rows and columns against LibreOffice. For a sample of .xlsx files under corpus/ (or the
// folder given), on the sheet with the most formulas: inserts two rows, deletes one row, inserts a column and deletes a
// column, each with Ingot. LibreOffice makes the same change to the original, then recalculates both results; every cell's
// value must match. Reports files Ingot refuses (and why), files LibreOffice can't open after Ingot's change, and
// mismatched values. Needs LibreOffice in /Applications.
// Run: npm run check:structure [folder] [how many files, default 150]
import { spawn } from "child_process";
import { copyFileSync, lstatSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from "fs";
import { join, relative, resolve } from "path";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { CellValue, Workbook, readWorkbook } from "../src/xlsx";
import { shiftStructure, StructureError } from "../src/structure";
import type { Shift } from "../src/refs";

const PARALLEL = 4;
const BATCH = 8;
const BATCH_TIMEOUT = 4 * 60 * 1000;
const root = process.argv[2] ?? "corpus";
const wanted = Number(process.argv[3] ?? 150);
const tmp = resolve(".structure-check");
const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

function* walk(dir: string): Generator<string> {
	for (const name of readdirSync(dir).sort()) {
		if (name === ".git" || name === "node_modules" || name.startsWith("_")) continue;
		const p = join(dir, name);
		const st = lstatSync(p);
		if (st.isSymbolicLink()) continue;
		if (st.isDirectory()) yield* walk(p);
		else if (name.toLowerCase().endsWith(".xlsx")) yield p;
	}
}

interface Job { id: string; in: string; out: string; sheet?: string; axis?: string; at?: number; count?: number }

const SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice";

/**
 * Runs the jobs in small batches, a few LibreOffice processes at a time, each with a throwaway profile holding the macro.
 * A file that hangs LibreOffice costs only its own batch.
 */
async function runLibreOffice(jobs: Job[]): Promise<Map<string, { ok: boolean; error?: string }>> {
	const results = new Map<string, { ok: boolean; error?: string }>();
	const batches: Job[][] = [];
	for (let i = 0; i < jobs.length; i += BATCH) batches.push(jobs.slice(i, i + BATCH));
	let next = 0;
	const worker = async (w: number) => {
		const profile = join(tmp, `profile-${w}`);
		mkdirSync(join(profile, "user", "Scripts", "python"), { recursive: true });
		copyFileSync(resolve("scripts/lo_structure.py"), join(profile, "user", "Scripts", "python", "lo_structure.py"));
		while (next < batches.length) {
			const batch = batches[next++]!;
			const list = join(tmp, `jobs-${w}.json`), out = join(tmp, `results-${w}.jsonl`);
			writeFileSync(list, JSON.stringify(batch));
			writeFileSync(out, "");
			await new Promise<void>((done) => {
				const p = spawn(SOFFICE, ["--headless", "--invisible", "--nologo", "--norestore", "--nodefault", `-env:UserInstallation=file://${profile}`, "vnd.sun.star.script:lo_structure.py$run?language=Python&location=user"], {
					stdio: "ignore",
					env: { ...process.env, INGOT_JOBS: list, INGOT_RESULTS: out },
				});
				const timer = setTimeout(() => p.kill("SIGKILL"), BATCH_TIMEOUT);
				p.on("close", () => {
					clearTimeout(timer);
					for (const line of readFileSync(out, "utf8").split("\n")) {
						if (!line.trim()) continue;
						const r = JSON.parse(line) as { id: string; ok: boolean; error?: string };
						results.set(r.id, r);
					}
					done();
				});
			});
		}
	};
	await Promise.all(Array.from({ length: PARALLEL }, (_, w) => worker(w)));
	return results;
}

// LibreOffice also gives FORECAST.ETS a different answer each time it recalculates.
const VOLATILE = /\b(RAND|RANDBETWEEN|NOW|TODAY|CELL|INFO|INDIRECT|OFFSET|FORECAST\.ETS(\.\w+)?)\b/i;

function same(a: CellValue, b: CellValue): boolean {
	if (a === "" ) a = null;
	if (b === "") b = null;
	if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
	return a === b;
}

function compare(lo: Workbook, ours: Workbook): string[] {
	const out: string[] = [];
	for (const s of lo.sheets) {
		const o = ours.sheets.find((x) => x.name === s.name);
		if (!o) { out.push(`sheet ${s.name} missing`); continue; }
		const refs = new Set([...s.cells.keys(), ...o.cells.keys()]);
		for (const ref of refs) {
			const a = s.cells.get(ref), b = o.cells.get(ref);
			if (VOLATILE.test(a?.formula ?? "") || VOLATILE.test(b?.formula ?? "")) continue;
				// It reads #REF! inside a formula from a file (as Excel writes it) as #NAME?, and that spreads to the cells using it.
		if (a?.error && b?.error && (/#ref!/i.test(b?.formula ?? "") || (a.value === "#REF!" && b.value === "#NAME?"))) continue;
			if (!same(a?.value ?? null, b?.value ?? null)) out.push(`${s.name}!${ref}: LibreOffice ${JSON.stringify(a?.value ?? null)} (${a?.formula ?? ""}), Ingot ${JSON.stringify(b?.value ?? null)} (${b?.formula ?? ""})`);
		}
	}
	return out;
}

rmSync(tmp, { recursive: true, force: true });
mkdirSync(tmp, { recursive: true });

// A spread of files with formulas, in a fixed order.
const candidates: { file: string; sheet: string; rows: number; cols: number }[] = [];
for (const file of walk(root)) {
	let wb: Workbook;
	try {
		wb = await readWorkbook(readFileSync(file), parseXml);
	} catch {
		continue;
	}
	let best: { sheet: string; n: number; rows: number; cols: number } | null = null;
	for (const s of wb.sheets) {
		const n = [...s.cells.values()].filter((c) => c.formula).length;
		if (n && (!best || n > best.n)) best = { sheet: s.name, n, rows: s.rows, cols: s.cols };
	}
	if (best && best.rows >= 4 && best.cols >= 3) candidates.push({ file, sheet: best.sheet, rows: best.rows, cols: best.cols });
}
const step = Math.max(1, Math.floor(candidates.length / wanted));
const picked = candidates.filter((_, i) => i % step === 0).slice(0, wanted);
console.log(`${candidates.length} files with formulas; checking ${picked.length}`);

const jobs: Job[] = [];
const cases: { id: string; file: string; shift: Shift }[] = [];
const refused = new Map<string, number>();
const crashed: string[] = [];
let n = 0;
for (const c of picked) {
	const midRow = Math.max(2, Math.round(c.rows / 2)), midCol = Math.max(2, Math.round(c.cols / 2));
	const shifts: Shift[] = [
		{ sheet: c.sheet, axis: "row", at: midRow, count: 2 },
		{ sheet: c.sheet, axis: "row", at: midRow, count: -1 },
		{ sheet: c.sheet, axis: "col", at: midCol, count: 1 },
		{ sheet: c.sheet, axis: "col", at: midCol, count: -1 },
	];
	const dir = join(tmp, String(n++));
	mkdirSync(dir, { recursive: true });
	const orig = join(dir, "orig.xlsx");
	copyFileSync(c.file, orig);
	shifts.forEach((s, k) => void k);
	for (const [k, s] of shifts.entries()) {
		const id = `${n - 1}-${k}`;
		let ours: Uint8Array;
		try {
			ours = await shiftStructure(readFileSync(c.file), s, parseXml, serialize);
		} catch (e) {
			if (e instanceof StructureError) {
				const why = e.message.replace(/ at [A-Z]+\d+(:[A-Z]+\d+)?| [A-Z][\w ]* table [^.]+| table \S+/g, "…");
				refused.set(why, (refused.get(why) ?? 0) + 1);
			} else crashed.push(`${relative(root, c.file)} ${s.axis}${s.count}: ${(e as Error).message}`);
			continue;
		}
		const oursPath = join(dir, `ours-${k}.xlsx`);
		writeFileSync(oursPath, ours);
		jobs.push({ id: `${id}-lo`, in: orig, out: join(dir, `lo-${k}.xlsx`), sheet: c.sheet, axis: s.axis, at: s.at, count: s.count });
		jobs.push({ id: `${id}-ours`, in: oursPath, out: join(dir, `ours-lo-${k}.xlsx`) });
		cases.push({ id, file: c.file, shift: s });
	}
}

const t = performance.now();
const lo = await runLibreOffice(jobs);
console.log(`LibreOffice ran ${jobs.length} jobs in ${((performance.now() - t) / 1000).toFixed(0)} s`);

let matched = 0, mismatched = 0, unopened = 0, loFailed = 0;
const examples: string[] = [];
const all: string[] = [];
for (const c of cases) {
	const a = lo.get(`${c.id}-lo`), b = lo.get(`${c.id}-ours`);
	const label = `${relative(root, c.file)} ${c.shift.axis === "row" ? "rows" : "cols"} ${c.shift.count > 0 ? "+" : ""}${c.shift.count} at ${c.shift.at}`;
	if (!a?.ok) { loFailed++; continue; }
	if (!b?.ok) { unopened++; examples.push(`UNOPENED ${label}: ${b?.error ?? "no result"}`); continue; }
	const [i, k] = c.id.split("-");
	const dir = join(tmp, i!);
	const diffs = compare(await readWorkbook(readFileSync(join(dir, `lo-${k}.xlsx`)), parseXml), await readWorkbook(readFileSync(join(dir, `ours-lo-${k}.xlsx`)), parseXml));
	if (diffs.length) {
		mismatched++;
		all.push(`MISMATCH ${label} [${c.id}]: ${diffs.length} cells\n  ${diffs.slice(0, 8).join("\n  ")}`);
		if (examples.length < 25) examples.push(`MISMATCH ${label}: ${diffs.length} cells, e.g. ${diffs.slice(0, 2).join("; ")}`);
	} else matched++;
}
writeFileSync(join(tmp, "mismatches.txt"), all.join("\n") + "\n");
for (const e of examples) console.log(e);
for (const c of crashed.slice(0, 10)) console.log(`CRASH ${c}`);
console.log(`\n${matched}/${cases.length} changes match LibreOffice cell for cell; ${mismatched} differ; ${unopened} not opened by LibreOffice after Ingot's change; ${loFailed} LibreOffice itself couldn't do`);
console.log(`refused: ${[...refused].map(([why, k]) => `${k}× ${why}`).join("; ") || "none"}; crashed: ${crashed.length}`);
