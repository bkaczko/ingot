// Compares Ingot's cell values with openpyxl's (scripts/dump_openpyxl.py) for every file both could read.
// Run: npm run compare [folder]   (expects <folder>/openpyxl.jsonl)
import { readFileSync } from "fs";
import { join } from "path";
import { DOMParser } from "@xmldom/xmldom";
import { CellValue, readWorkbook } from "../src/xlsx";

const root = process.argv[2] ?? "corpus";
const parseXml = (s: string) => new DOMParser({ onError: () => {} }).parseFromString(s, "text/xml") as unknown as Document;
interface Dump { file: string; sheets?: Record<string, Record<string, unknown>>; truncated?: boolean; error?: string }
const dumps = readFileSync(join(root, "openpyxl.jsonl"), "utf8").split("\n").filter(Boolean).map((l) => JSON.parse(l) as Dump);

type Kind = "missing in Ingot" | "extra in Ingot" | "different number" | "different text" | "different type";
const counts = new Map<Kind, number>();
const examples = new Map<Kind, string[]>();
let files = 0, cells = 0, filesWithDiffs = 0;
const worst: { file: string; diffs: number }[] = [];

function same(a: CellValue, b: unknown): Kind | null {
	if (typeof b === "number" && typeof a === "number") return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(b)) ? null : "different number";
	if (typeof b === "boolean" && typeof a === "boolean") return a === b ? null : "different type";
	if (typeof b === "string" && typeof a === "string") return a === b ? null : "different text";
	return "different type";
}

for (const { file, sheets, truncated } of dumps) {
	if (!sheets) continue;
	let wb;
	try {
		wb = await readWorkbook(readFileSync(join(root, file)), parseXml);
	} catch {
		continue;
	}
	files++;
	let diffs = 0;
	const note = (kind: Kind, msg: string) => {
		diffs++;
		counts.set(kind, (counts.get(kind) ?? 0) + 1);
		const ex = examples.get(kind) ?? [];
		if (ex.length < 12) ex.push(`${file.split("/").pop()} ${msg}`);
		examples.set(kind, ex);
	};
	for (const [sheetName, want] of Object.entries(sheets)) {
		const sheet = wb.sheets.find((s) => s.name === sheetName);
		if (!sheet) continue;
		for (const [ref, v] of Object.entries(want)) {
			cells++;
			const got = sheet.cells.get(ref);
			if (!got || got.value === null) { note("missing in Ingot", `${sheetName}!${ref} want ${JSON.stringify(v)}`); continue; }
			const kind = same(got.value, v);
			if (kind) note(kind, `${sheetName}!${ref} got ${JSON.stringify(got.value)} want ${JSON.stringify(v)}`);
		}
		for (const [ref, c] of truncated ? [] : sheet.cells) {
			if (typeof c.value === "string" && c.value.length > 500) continue; // skipped in the dump too
			if (c.value !== null && c.value !== "" && !(ref in want)) note("extra in Ingot", `${sheetName}!${ref} got ${JSON.stringify(c.value)}`);
		}
	}
	if (diffs) { filesWithDiffs++; worst.push({ file, diffs }); }
}

console.log(`${files} files, ${cells} cells compared; ${filesWithDiffs} files differ.\n`);
for (const [kind, n] of counts) {
	console.log(`${kind}: ${n}`);
	for (const e of examples.get(kind) ?? []) console.log(`   ${e.slice(0, 150)}`);
}
console.log("\nMost differences:");
for (const w of worst.sort((a, b) => b.diffs - a.diffs).slice(0, 10)) console.log(`${String(w.diffs).padStart(7)}  ${w.file}`);
