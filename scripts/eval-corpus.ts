// Reads every .xlsx under corpus/ (or the folder given) and reports what the reader can't handle.
// Run: npm run eval [folder]
import { lstatSync, readFileSync, readdirSync, writeFileSync } from "fs";
import { join, relative } from "path";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../src/xlsx";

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

interface Result { file: string; ok: boolean; ms: number; sheets?: number; cells?: number; error?: string; suspicious?: string[] }
const results: Result[] = [];
for (const file of walk(root)) {
	const t = performance.now();
	try {
		const wb = await readWorkbook(readFileSync(file), parseXml);
		const suspicious: string[] = [];
		let cells = 0;
		for (const s of wb.sheets) {
			for (const [ref, c] of s.cells) {
				cells++;
				// Display text that can't be right for any input.
				if (/NaN|undefined|\[object|Infinity/.test(c.text) && !(typeof c.value === "string" && c.value === c.text)) {
					if (suspicious.length < 5) suspicious.push(`${s.name}!${ref}=${JSON.stringify(c.text)}`);
				}
			}
		}
		results.push({ file: relative(root, file), ok: true, ms: performance.now() - t, sheets: wb.sheets.length, cells, suspicious: suspicious.length ? suspicious : undefined });
	} catch (e) {
		results.push({ file: relative(root, file), ok: false, ms: performance.now() - t, error: String((e as Error).message).slice(0, 160) });
	}
}

const byCollection = new Map<string, Result[]>();
for (const r of results) {
	const key = r.file.split("/")[0] ?? "";
	byCollection.set(key, [...(byCollection.get(key) ?? []), r]);
}
for (const [name, rs] of byCollection) {
	const failed = rs.filter((r) => !r.ok).length;
	const odd = rs.filter((r) => r.suspicious).length;
	const slowest = [...rs].sort((a, b) => b.ms - a.ms)[0];
	console.log(`${name.padEnd(16)} ${String(rs.length).padStart(5)} files  ${String(failed).padStart(4)} failed  ${String(odd).padStart(4)} with odd values  slowest ${slowest?.ms.toFixed(0)} ms (${slowest?.file.split("/").pop()})`);
}
const errors = new Map<string, number>();
for (const r of results) if (!r.ok) errors.set(r.error ?? "", (errors.get(r.error ?? "") ?? 0) + 1);
console.log("\nFailure reasons:");
for (const [msg, n] of [...errors].sort((a, b) => b[1] - a[1]).slice(0, 15)) console.log(`${String(n).padStart(5)}  ${msg}`);
writeFileSync(join(root, "report.json"), JSON.stringify(results, null, 1));
console.log(`\n${results.length} files, ${results.filter((r) => r.ok).length} read. Details: ${join(root, "report.json")}`);
