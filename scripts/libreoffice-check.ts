// Checks Ingot's saved files in LibreOffice. For each .xlsx under corpus/, makes an edit the way the plugin does (change a
// number that formulas use, add a formula below the data, recalculate with IronCalc, save), then has LibreOffice open
// both the original and the edited copy and recalculate every formula. Reports files LibreOffice opens only before
// Ingot's edit, and formula results Ingot saved that LibreOffice calculates differently.
// Needs LibreOffice in /Applications. Run: npm run check:libreoffice [folder]
import { spawn } from "child_process";
import { lstatSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync, existsSync } from "fs";
import { join, relative, resolve } from "path";
import { Worker, isMainThread, parentPort, workerData } from "worker_threads";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { CellValue, Workbook, indexToCol, readWorkbook } from "../src/xlsx";
import { CellEdit, applyEdits } from "../src/xlsx-write";
import { Calculator, resultEdits, sameValue, toFileFormula } from "../src/calc";

const SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice";
const CALC_LIMIT_MS = 15000;
const CONVERT_LIMIT_MS = 120000;
const PARALLEL = 6;

const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

interface Written { sheet: string; ref: string; value: CellValue; formula: boolean }
interface Job { id: string; file: string }
interface Made { id: string; file: string; recalculated: boolean; stale?: boolean; written: Written[]; error?: string }

/** A plain number that some formula on the same sheet refers to, else the first plain number. */
function pickInput(wb: Workbook): { sheet: string; ref: string; value: number } | null {
	for (const s of wb.sheets) {
		const formulas = [...s.cells.values()].map((c) => c.formula ?? "").join(" ");
		let first: string | null = null;
		for (const [ref, c] of s.cells) {
			if (typeof c.value !== "number" || c.formula) continue;
			first ??= ref;
			if (new RegExp(`(?<![A-Z$])\\$?${ref.match(/[A-Z]+/)![0]}\\$?${ref.match(/\d+/)![0]}(?!\\d)`).test(formulas)) return { sheet: s.name, ref, value: c.value };
		}
		if (first && formulas.trim()) return { sheet: s.name, ref: first, value: s.cells.get(first)!.value as number };
	}
	return null;
}

/** The plugin's edit path (editing.ts), without Obsidian. */
async function make(job: Job, outDir: string): Promise<Made | null> {
	const data = readFileSync(job.file);
	let wb: Workbook;
	try { wb = await readWorkbook(data, parseXml); } catch { return null; }
	const input = pickInput(wb);
	if (!input) return null;
	const sheet = wb.sheets.find((s) => s.name === input.sheet)!;
	const newValue = input.value + 7;
	const formulaRef = `${indexToCol(sheet.cols + 1)}${sheet.rows + 1}`;
	const typedFormula = `=${input.ref}*2+1`;
	const calc = new Calculator(wb);
	const edits: CellEdit[] = [];
	calc.set(sheet.name, input.ref, String(newValue));
	edits.push({ sheet: sheet.name, ref: input.ref, value: newValue });
	calc.set(sheet.name, formulaRef, typedFormula);
	edits.push({ sheet: sheet.name, ref: formulaRef, formula: toFileFormula(typedFormula.slice(1)), value: calc.value(sheet.name, formulaRef) });
	const results = resultEdits(calc.changedFormulaCells(), wb, (s, ref) => s === sheet.name && ref === input.ref);
	edits.push(...results.edits);
	calc.free();
	const out = await applyEdits(data, edits, parseXml, serialize, { recalcOnOpen: results.stale });
	writeFileSync(join(outDir, `${job.id}-orig.xlsx`), data);
	writeFileSync(join(outDir, `${job.id}-ingot.xlsx`), out);
	const written = edits.map((e) => ({ sheet: e.sheet, ref: e.ref, value: e.value, formula: !!(e.formula || e.resultOnly) }));
	return { id: job.id, file: job.file, recalculated: true, stale: results.stale, written };
}

function convert(files: string[], outDir: string, profile: string): Promise<boolean> {
	return new Promise((done) => {
		const p = spawn(SOFFICE, [`-env:UserInstallation=file://${profile}`, "--headless", "--norestore", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outDir, ...files], { stdio: "ignore" });
		const t = setTimeout(() => { p.kill("SIGKILL"); done(false); }, CONVERT_LIMIT_MS);
		p.on("exit", () => { clearTimeout(t); done(true); });
	});
}

if (!isMainThread) {
	const { job, outDir } = workerData as { job: Job; outDir: string };
	try { parentPort!.postMessage(await make(job, outDir)); } catch (e) { parentPort!.postMessage({ ...job, recalculated: false, written: [], error: (e as Error).message }); }
} else {
	const root = process.argv[2] ?? "corpus";
	const base = join(root, "_libreoffice");
	const inDir = resolve(base, "in"), outDir = resolve(base, "out"), profile = resolve(base, "profile");
	rmSync(join(base, "in"), { recursive: true, force: true });
	rmSync(join(base, "out"), { recursive: true, force: true });
	mkdirSync(inDir, { recursive: true });
	mkdirSync(outDir, { recursive: true });
	// Make LibreOffice recalculate every formula when it opens an .xlsx, instead of trusting the saved results.
	mkdirSync(join(profile, "user"), { recursive: true });
	writeFileSync(join(profile, "user", "registrymodifications.xcu"), `<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
`);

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

	// 1. Edit every file the way the plugin would.
	const self = new URL(import.meta.url);
	const made: Made[] = [];
	let skippedSlow = 0, next = 0;
	await Promise.all(Array.from({ length: PARALLEL }, async () => {
		while (next < files.length) {
			const i = next++;
			const job = { id: String(i).padStart(4, "0"), file: files[i]! };
			const r = await new Promise<Made | null>((res) => {
				const w = new Worker(self, { workerData: { job, outDir: inDir } });
				const t = setTimeout(() => { void w.terminate(); skippedSlow++; res(null); }, CALC_LIMIT_MS);
				w.on("message", (m: Made | null) => { clearTimeout(t); void w.terminate(); res(m); });
				w.on("error", () => { clearTimeout(t); res(null); });
			});
			if (r && !r.error) made.push(r);
		}
	}));
	made.sort((a, b) => a.id.localeCompare(b.id));
	console.log(`Edited ${made.length} files with formulas (${skippedSlow} too slow to recalculate, skipped); ${made.filter((m) => m.stale).length} left for the spreadsheet app to recalculate on open.`);

	// 2. LibreOffice opens and recalculates each copy, saving the results.
	const inputs = made.flatMap((m) => [join(inDir, `${m.id}-orig.xlsx`), join(inDir, `${m.id}-ingot.xlsx`)]);
	for (let i = 0; i < inputs.length; i += 40) {
		const chunk = inputs.slice(i, i + 40);
		const ok = await convert(chunk, outDir, profile);
		// A chunk that hangs is retried one file at a time, so one bad file doesn't sink the rest.
		if (!ok) for (const f of chunk) if (!existsSync(join(outDir, f.split("/").pop()!))) await convert([f], outDir, profile);
		process.stdout.write(`\r  LibreOffice: ${Math.min(i + 40, inputs.length)}/${inputs.length}`);
	}
	console.log();

	// 3. Compare.
	const read = async (p: string) => { try { return await readWorkbook(readFileSync(p), parseXml); } catch { return null; } };
	const val = (wb: Workbook | null, sheet: string, ref: string) => wb?.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase())?.cells.get(ref)?.value ?? null;
	const close = (a: CellValue, b: CellValue) => sameValue(a, b) || (typeof a === "number" && typeof b === "number" && Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(b)));
	let opened = 0, brokeOpen = 0, checked = 0, agree = 0, loDiffersAnyway = 0;
	const broke: string[] = [], wrong: string[] = [];
	for (const m of made) {
		const lo0 = await read(join(outDir, `${m.id}-orig.xlsx`));
		const lo1 = await read(join(outDir, `${m.id}-ingot.xlsx`));
		if (!lo0) continue; // LibreOffice can't open the original either
		opened++;
		if (!lo1) { brokeOpen++; broke.push(relative(root, m.file)); continue; }
		const orig = await read(m.file);
		for (const w of m.written) {
			if (!w.formula) continue;
			checked++;
			const got = val(lo1, w.sheet, w.ref);
			if (close(got, w.value)) { agree++; continue; }
			// LibreOffice also disagrees with the original file's saved result here: a LibreOffice-vs-Excel difference.
			const saved = val(orig, w.sheet, w.ref), lo0v = val(lo0, w.sheet, w.ref);
			if (saved !== null && !close(lo0v, saved)) { loDiffersAnyway++; continue; }
			if (wrong.length < 40) wrong.push(`${relative(root, m.file)} ${w.sheet}!${w.ref} Ingot ${JSON.stringify(w.value)} LibreOffice ${JSON.stringify(got)}`);
		}
	}
	console.log(`LibreOffice opened ${opened} originals; ${brokeOpen} of Ingot's edited copies of those failed to open.`);
	for (const b of broke) console.log(`  won't open after edit: ${b}`);
	console.log(`Formula results Ingot saved: ${checked}. LibreOffice agrees on ${agree} (${(100 * agree / Math.max(1, checked)).toFixed(1)}%); ${loDiffersAnyway} more are cells where LibreOffice also disagrees with Excel's own saved result; ${checked - agree - loDiffersAnyway} real disagreements.`);
	for (const w of wrong) console.log(`  ${w}`);
}
