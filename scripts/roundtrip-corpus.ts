// Edits every readable .xlsx under corpus/ and checks the save: the edits read back, every other cell keeps its value,
// and every other part of the file is unchanged. Edited copies go to <folder>/_roundtrip for opening in other apps.
// Run: npm run roundtrip [folder]
import { lstatSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from "fs";
import { join, relative } from "path";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { Workbook, indexToCol, readWorkbook } from "../src/xlsx";
import { CellEdit, applyEdits } from "../src/xlsx-write";

const root = process.argv[2] ?? "corpus";
const outDir = join(root, "_roundtrip");
rmSync(outDir, { recursive: true, force: true });
mkdirSync(outDir, { recursive: true });
const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);

function* walk(dir: string): Generator<string> {
	for (const name of readdirSync(dir)) {
		if (name === ".git" || name.startsWith("_")) continue;
		const p = join(dir, name);
		const st = lstatSync(p);
		if (st.isSymbolicLink()) continue;
		if (st.isDirectory()) yield* walk(p);
		else if (name.toLowerCase().endsWith(".xlsx")) yield p;
	}
}

async function partTexts(data: Uint8Array | Buffer): Promise<Map<string, string>> {
	const zip = await JSZip.loadAsync(data);
	const out = new Map<string, string>();
	for (const [name, f] of Object.entries(zip.files)) if (!f.dir) out.set(name, await f.async("string"));
	return out;
}

function pickEdits(wb: Workbook): CellEdit[] {
	const sheet = wb.sheets.find((s) => s.cells.size > 0) ?? wb.sheets[0];
	if (!sheet) return [];
	const edits: CellEdit[] = [];
	// An existing plain number, changed; and a new text cell just past the used area.
	for (const [ref, c] of sheet.cells) {
		if (typeof c.value === "number" && !c.formula) { edits.push({ sheet: sheet.name, ref, value: c.value + 1 }); break; }
	}
	edits.push({ sheet: sheet.name, ref: `${indexToCol(sheet.cols + 1)}${sheet.rows + 1}`, value: "ingot edit" });
	return edits;
}

let tried = 0, passed = 0, refused = 0;
const failures: string[] = [];
let n = 0;
for (const file of walk(root)) {
	const data = readFileSync(file);
	let before: Workbook;
	try { before = await readWorkbook(data, parseXml); } catch { continue; }
	const edits = pickEdits(before);
	if (!edits.length) continue;
	tried++;
	const name = relative(root, file);
	try {
		const out = await applyEdits(data, edits, parseXml, serialize);
		const after = await readWorkbook(out, parseXml);
		const problems: string[] = [];
		for (const e of edits) {
			const got = after.sheets.find((s) => s.name === e.sheet)?.cells.get(e.ref)?.value;
			if (got !== e.value) problems.push(`${e.sheet}!${e.ref} reads ${JSON.stringify(got)}, wrote ${JSON.stringify(e.value)}`);
		}
		const edited = new Set(edits.map((e) => `${e.sheet}!${e.ref}`));
		for (const s of before.sheets) {
			const s2 = after.sheets.find((x) => x.name === s.name);
			if (!s2) { problems.push(`sheet ${s.name} lost`); continue; }
			for (const [ref, c] of s.cells) {
				if (edited.has(`${s.name}!${ref}`)) continue;
				const c2 = s2.cells.get(ref);
				if (JSON.stringify(c2?.value) !== JSON.stringify(c.value) || c2?.formula !== c.formula) {
					problems.push(`${s.name}!${ref} changed: ${JSON.stringify(c.value)} -> ${JSON.stringify(c2?.value)}`);
					break;
				}
			}
		}
		const p0 = await partTexts(data), p1 = await partTexts(out);
		const changedParts = [...p0.keys()].filter((k) => p0.get(k) !== p1.get(k));
		// Plain value edits on one sheet should change exactly one part: that sheet.
		if (changedParts.length > 1) problems.push(`other parts changed: ${changedParts.join(", ")}`);
		if ([...p0.keys()].some((k) => !p1.has(k))) problems.push("a part went missing");
		if (problems.length) failures.push(`${name}: ${problems.slice(0, 2).join("; ")}`);
		else passed++;
		writeFileSync(join(outDir, `${String(n++).padStart(4, "0")}-${name.split("/").pop()}`), out);
	} catch (e) {
		const msg = (e as Error).message;
		// Excel refuses to change one cell of an array formula's range too.
		if (msg.includes("part of an array formula")) refused++;
		else failures.push(`${name}: threw ${msg.slice(0, 120)}`);
	}
}
console.log(`${passed}/${tried - refused} files edited and saved cleanly (${refused} more refused, as Excel would, because the edit fell inside an array formula).`);
for (const f of failures.slice(0, 25)) console.log(`  ${f}`);
if (failures.length > 25) console.log(`  ... ${failures.length - 25} more`);
