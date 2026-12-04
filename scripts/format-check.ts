// Checks formatting and column widths against LibreOffice. For each .xlsx under the folder, formats a block of cells
// the way the plugin does (bold, italic, colours, alignment, a number format, font size, borders), widens a column, heightens a row, then has LibreOffice
// open Ingot's file and save it again as .xlsx. Reports files LibreOffice can't open after Ingot's change (but could
// before), and formats or widths LibreOffice didn't see.
// Needs LibreOffice in /Applications. Run: npm run check:format [folder] [how many]
import { spawn } from "child_process";
import { existsSync, lstatSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from "fs";
import { join, relative, resolve } from "path";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { Workbook, indexToCol, readWorkbook } from "../src/xlsx";
import { FormatChange, applyFormat, setColumnWidths, setRowHeights } from "../src/styles";

const SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice";
const BATCH = 8;
const BATCH_TIMEOUT = 4 * 60 * 1000;
const PARALLEL = 4;

const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

const root = resolve(process.argv[2] ?? "corpus");
const limit = Number(process.argv[3] ?? 150);
const tmp = resolve(".format-check");
rmSync(tmp, { recursive: true, force: true });
for (const d of ["in", "out", "orig", "orig-out"]) mkdirSync(join(tmp, d), { recursive: true });

function* walk(dir: string): Generator<string> {
	for (const name of readdirSync(dir).sort()) {
		if (name === ".git" || name === "node_modules") continue;
		const p = join(dir, name);
		const st = lstatSync(p);
		if (st.isSymbolicLink()) continue;
		if (st.isDirectory()) yield* walk(p);
		else if (name.toLowerCase().endsWith(".xlsx") && st.size < 5_000_000) yield p;
	}
}

const CHANGE: FormatChange = { bold: true, italic: true, color: "#c00000", fill: "#fff2cc", align: "center", numFmt: "0.000", size: 15, borders: "all" };
const WIDTH = 150;
const HEIGHT = 40;

interface Job { id: string; file: string; sheet: string; r1: number; c1: number; r2: number; c2: number }

/** Converts files to .xlsx with LibreOffice, a batch per process, several at once. */
async function convert(files: string[], outDir: string): Promise<void> {
	const batches: string[][] = [];
	for (let i = 0; i < files.length; i += BATCH) batches.push(files.slice(i, i + BATCH));
	let next = 0;
	const worker = async (w: number) => {
		const profile = join(tmp, `profile-${w}`);
		while (next < batches.length) {
			const batch = batches[next++]!;
			await new Promise<void>((done) => {
				const p = spawn(SOFFICE, ["--headless", "--invisible", "--nologo", "--norestore", `-env:UserInstallation=file://${profile}`, "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", outDir, ...batch], { stdio: "ignore" });
				const timer = setTimeout(() => p.kill("SIGKILL"), BATCH_TIMEOUT);
				p.on("close", () => {
					clearTimeout(timer);
					done();
				});
			});
		}
	};
	await Promise.all(Array.from({ length: PARALLEL }, (_, w) => worker(w)));
}

const jobs: Job[] = [];
let n = 0;
for (const file of walk(root)) {
	if (jobs.length >= limit) break;
	const data = readFileSync(file);
	let wb: Workbook;
	try { wb = await readWorkbook(data, parseXml); } catch { continue; }
	const sheet = wb.sheets.find((s) => s.cells.size > 0);
	if (!sheet) continue;
	const first = [...sheet.cells.keys()][0]!;
	const m = /^([A-Z]+)(\d+)$/.exec(first)!;
	const r1 = Number(m[2]), c1 = [...m[1]!].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0);
	const job: Job = { id: `f${n++}`, file, sheet: sheet.name, r1, c1, r2: r1 + 2, c2: c1 + 2 };
	try {
		let out = await applyFormat(data, job.sheet, job, CHANGE, parseXml, serialize);
		out = await setColumnWidths(out, job.sheet, [c1 + 1], WIDTH, parseXml, serialize);
		out = await setRowHeights(out, job.sheet, [r1 + 1], HEIGHT, parseXml, serialize);
		writeFileSync(join(tmp, "in", `${job.id}.xlsx`), out);
		writeFileSync(join(tmp, "orig", `${job.id}.xlsx`), data);
		jobs.push(job);
	} catch (e) {
		console.log(`INGOT FAILED ${relative(root, file)}: ${(e as Error).message}`);
	}
}
console.log(`${jobs.length} files formatted; converting with LibreOffice`);
const t = performance.now();
await convert(jobs.map((j) => join(tmp, "in", `${j.id}.xlsx`)), join(tmp, "out"));
// Files LibreOffice can't open after Ingot's change are checked against the original, to tell whose problem it is.
const failed = jobs.filter((j) => !existsSync(join(tmp, "out", `${j.id}.xlsx`)));
if (failed.length) await convert(failed.map((j) => join(tmp, "orig", `${j.id}.xlsx`)), join(tmp, "orig-out"));
console.log(`LibreOffice took ${((performance.now() - t) / 1000).toFixed(0)} s`);

let ok = 0, broken = 0, theirs = 0, differ = 0;
for (const j of jobs) {
	const name = relative(root, j.file);
	const out = join(tmp, "out", `${j.id}.xlsx`);
	if (!existsSync(out)) {
		if (existsSync(join(tmp, "orig-out", `${j.id}.xlsx`))) {
			broken++;
			console.log(`NOT OPENED ${name}: LibreOffice opens the original but not Ingot's copy`);
		} else theirs++;
		continue;
	}
	let wb: Workbook;
	try { wb = await readWorkbook(readFileSync(out), parseXml); } catch (e) {
		broken++;
		console.log(`UNREADABLE ${name}: ${(e as Error).message}`);
		continue;
	}
	const sheet = wb.sheets.find((s) => s.name === j.sheet);
	const problems: string[] = [];
	if (!sheet) problems.push("sheet missing");
	else {
		for (let r = j.r1; r <= j.r2; r++) for (let c = j.c1; c <= j.c2; c++) {
			const ref = `${indexToCol(c)}${r}`;
			const i = sheet.cells.get(ref)?.style ?? sheet.blank?.get(ref) ?? 0;
			const s = wb.styles?.[i];
			const thin = { style: "thin" };
			const want = { bold: true, italic: true, color: "#c00000", fill: "#fff2cc", align: "center", fmt: "0.000", size: 15, border: { top: thin, right: thin, bottom: thin, left: thin } };
			// LibreOffice keeps a line two cells share on one of them, so an edge counts if either cell has it.
			const styleAt = (rr: number, cc: number) => {
				const k = `${indexToCol(cc)}${rr}`;
				return wb.styles?.[sheet.cells.get(k)?.style ?? sheet.blank?.get(k) ?? 0];
			};
			const near = { top: [r - 1, c, "bottom"], right: [r, c + 1, "left"], bottom: [r + 1, c, "top"], left: [r, c - 1, "right"] } as const;
			const edges = Object.fromEntries((["top", "right", "bottom", "left"] as const).flatMap((k) => {
				const [nr, nc, opp] = near[k];
				const line = s?.border?.[k] ?? (nr > 0 && nc > 0 ? styleAt(nr, nc)?.border?.[opp] : undefined);
				return line ? [[k, { style: line.style }]] : [];
			}));
			const got = { bold: s?.bold, italic: s?.italic, color: s?.color, fill: s?.fill, align: s?.align, fmt: s?.fmt, size: s?.size, border: edges };
			if (JSON.stringify(got) !== JSON.stringify(want)) { problems.push(`${ref} ${JSON.stringify(got)}`); break; }
		}
		const w = sheet.widths?.get(j.c1 + 1);
		if (w === undefined || Math.abs(w - WIDTH) > 4) problems.push(`column ${indexToCol(j.c1 + 1)} is ${w ?? "default"} px, not ${WIDTH}`);
		const h = sheet.heights?.get(j.r1 + 1);
		if (h === undefined || Math.abs(h - HEIGHT) > 2) problems.push(`row ${j.r1 + 1} is ${h ?? "default"} px, not ${HEIGHT}`);
	}
	if (problems.length) {
		differ++;
		console.log(`DIFFER ${name}: ${problems.slice(0, 2).join("; ")}`);
	} else ok++;
}
console.log(`\n${ok}/${jobs.length} match in LibreOffice; ${differ} differ; ${broken} not opened after Ingot's change; ${theirs} LibreOffice can't open at all`);
