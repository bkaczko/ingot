import { test } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { mkdtempSync, rmSync } from "fs";
import { tmpdir } from "os";
import { join, resolve } from "path";
import { pathToFileURL } from "url";
import type * as Esbuild from "esbuild";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";
import { addTable } from "../src/rules";
import { typedValue } from "../src/typed";
import { readWorkbook } from "../src/xlsx";
import { applyEdits } from "../src/xlsx-write";
import { smallBook } from "./small-book";
import { glImports } from "../scripts/gl-imports.mjs";

/** view.ts, bundled with a stand-in for Obsidian (every name it exports is an empty class), so its own methods run. */
async function viewClass(): Promise<{ prototype: Record<string, (...a: unknown[]) => unknown> }> {
	// Loaded as it runs: esbuild can't be bundled into the test.
	const { build } = createRequire(resolve("package.json"))("esbuild") as typeof Esbuild;
	const dir = mkdtempSync(join(tmpdir(), "ingot-view-"));
	try {
		const outfile = join(dir, "view.mjs");
		await build({
			entryPoints: ["src/view.ts"], outfile, bundle: true, platform: "node", format: "esm", logLevel: "error",
			loader: { ".wasm": "binary" },
			alias: { "ingot-chart-convert": resolve("src/chart-convert/index.ts") },
			banner: { js: `import{createRequire as __c}from"module";const require=__c(${JSON.stringify(pathToFileURL(resolve("package.json")).href)});` },
			plugins: [glImports, {
				name: "stand-ins",
				setup(b) {
					b.onResolve({ filter: /^obsidian$/ }, () => ({ path: "obsidian", namespace: "stand-in" }));
					b.onResolve({ filter: /^(ingot-worker|worker:)/ }, () => ({ path: "worker", namespace: "stand-in" }));
					b.onLoad({ filter: /.*/, namespace: "stand-in" }, (a) => ({ contents: a.path === "worker" ? "export default ''" : "module.exports = Object.create(new Proxy({}, { get: () => class {} }));" }));
				},
			}],
		});
		return ((await import(pathToFileURL(outfile).href)) as { XlsxView: { prototype: Record<string, (...a: unknown[]) => unknown> } }).XlsxView;
	} finally {
		rmSync(dir, { recursive: true, force: true });
	}
}

test("gridlines another app turns off or on change on the grid that's already drawn", async () => {
	const { prototype } = await viewClass();
	const classes = new Set<string>();
	const table = { toggleClass: (c: string, on: boolean) => void (on ? classes.add(c) : classes.delete(c)) };
	const sheet = { name: "S", rows: 1, cols: 1, cells: new Map() } as { hides?: { grid: boolean; zeros: boolean } };
	const none = () => {};
	const view = Object.assign(Object.create(prototype) as Record<string, unknown>, {
		workbook: { sheets: [sheet] }, sheetIndex: 0, size: { rows: 9, cols: 9 }, frozen: { rows: 0, cols: 0 }, tabKey: "", widthKey: "||", hiddenKey: "|", highlight: null, window: null,
		zoom: 1, headings: true, zooms: new Map(), headingsHere: new Map(), standing: new Map(),
		infoEl: {}, gridEl: { isConnected: true, querySelector: () => table, querySelectorAll: () => [] },
		gridSize: () => ({ rows: 9, cols: 9 }), tabsFor: () => "", fill: none, applyMarks: none, takeFocus: none,
	});
	for (const [hides, plain] of [[{ grid: true, zeros: false }, true], [undefined, false], [{ grid: false, zeros: true }, false]] as const) {
		sheet.hides = hides;
		assert.equal(prototype.patch!.call(view), true);
		assert.equal(classes.has("is-plain"), plain);
	}
});

test("merged cells are filled as Excel fills them, by the handle and by Ctrl+D", async () => {
	Object.assign(globalThis, { DOMParser, XMLSerializer });
	const { prototype } = await viewClass(), P = (x: string) => new DOMParser().parseFromString(x, "text/xml") as unknown as Document, Z = (d: Node) => new XMLSerializer().serializeToString(d as never);
	const filled = async (rows: string, merges: string[], run: (view: Record<string, unknown>, sheet: unknown) => unknown) => {
		let bytes = await smallBook({ S: `<sheetData>${rows}</sheetData><mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` });
		const workbook = await readWorkbook(bytes, P);
		let saving: Promise<unknown> = Promise.resolve();
		const view = Object.assign(Object.create(prototype) as Record<string, unknown>, {
			file: { path: "a.xlsx", extension: "xlsx" }, workbook, sheetIndex: 0, size: { rows: 50, cols: 20 }, drafts: new Map(), growTable: () => {}, selectRect: () => {}, live: (x: unknown) => x, cantChange: () => false,
			saveMany: (_s: unknown, inputs: { ref: string; input: string; value?: never; style?: number }[], _c: unknown, also?: (b: Uint8Array) => Promise<Uint8Array>) => (saving = (async () => {
				bytes = await applyEdits(bytes, inputs.map((i) => ({ sheet: "S", ref: i.ref, ...(i.value !== undefined ? { value: i.value } : typedValue(i.input, {} as never)) })) as never, P, Z);
				if (also) bytes = await also(bytes);
				return true;
			})()),
		});
		await run(view, workbook.sheets[0]);
		await saving;
		const s = (await readWorkbook(bytes, P)).sheets[0]!;
		return { values: Object.fromEntries([...s.cells].filter(([, c]) => c.value !== null).map(([ref, c]) => [ref, c.value])), merges: s.merges?.map((m) => [m.r1, m.c1, m.r2, m.c2].join()).sort() };
	};
	const R = (r1: number, c1: number, r2: number, c2: number) => ({ r1, c1, r2, c2 });
	// As Excel for the web filled them: pairs of rows with 1 and 2 go on 3, 4, 5, the last pair merged too.
	const pairs = await filled('<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="A3"><v>2</v></c></row>', ["A1:A2", "A3:A4"], (v, s) => prototype.autoFill!.call(v, s, R(1, 1, 4, 1), R(5, 1, 10, 1)));
	assert.deepEqual(pairs, { values: { A1: 1, A3: 2, A5: 3, A7: 4, A9: 5 }, merges: ["1,1,2,1", "3,1,4,1", "5,1,6,1", "7,1,8,1", "9,1,10,1"] });
	const wide = await filled('<row r="1"><c r="A1"><v>5</v></c></row>', ["A1:B1"], (v, s) => prototype.autoFill!.call(v, s, R(1, 1, 1, 2), R(2, 1, 4, 2)));
	assert.deepEqual(wide, { values: { A1: 5, A2: 6, A3: 7, A4: 8 }, merges: ["1,1,1,2", "2,1,2,2", "3,1,3,2", "4,1,4,2"] });
	const down = await filled('<row r="1"><c r="A1"><v>7</v></c></row>', ["A1:B1"], (v, s) => prototype.fillCells!.call(v, s, R(1, 1, 3, 2), true));
	assert.deepEqual(down, { values: { A1: 7, A2: 7, A3: 7 }, merges: ["1,1,1,2", "2,1,2,2", "3,1,3,2"] });
	const again = await filled('<row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="A3"><v>9</v></c></row><row r="5"><c r="A5"><v>8</v></c></row>', ["A1:A2", "A3:A4", "A5:A6"], (v, s) => prototype.fillCells!.call(v, s, R(1, 1, 6, 1), true));
	assert.deepEqual(again, { values: { A1: 5, A3: 5, A5: 5 }, merges: ["1,1,2,1", "3,1,4,1", "5,1,6,1"] });
	// Alone right under or beside a merged one, a cell keeps what it has.
	for (const [sel, merges] of [[R(3, 1, 4, 1), ["A1:A2", "A3:A4"]], [R(3, 1, 3, 1), ["A1:A2"]]] as const) {
		const kept = await filled('<row r="1"><c r="A1"><v>5</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>', [...merges], (v, s) => prototype.fillCells!.call(v, s, sel, true));
		assert.deepEqual(kept.values, { A1: 5, A3: 9 });
	}
	const beside = await filled('<row r="1"><c r="A1"><v>5</v></c><c r="C1"><v>9</v></c></row>', ["A1:B1"], (v, s) => prototype.fillCells!.call(v, s, R(1, 3, 1, 3), false));
	assert.deepEqual(beside.values, { A1: 5, C1: 9 });
	const plain = await filled('<row r="1"><c r="A1"><v>5</v></c><c r="C1"><v>1</v></c></row>', ["C1:D1"], (v, s) => prototype.fillCells!.call(v, s, R(1, 1, 3, 1), true));
	assert.deepEqual(plain, { values: { A1: 5, A2: 5, A3: 5, C1: 1 }, merges: ["1,3,1,4"] });
	// One row alone takes the one above and stays merged.
	const row = await filled('<row r="4"><c r="A4"><v>5</v></c><c r="D4"><v>6</v></c></row><row r="5"><c r="A5"><v>1</v></c><c r="D5"><v>2</v></c></row>', ["A4:C4", "A5:C5"], (v, s) => prototype.fillCells!.call(v, s, R(5, 1, 5, 4), true));
	assert.deepEqual(row, { values: { A4: 5, D4: 6, A5: 5, D5: 6 }, merges: ["4,1,4,3", "5,1,5,3"] });
	const under = await filled('<row r="4"><c r="A4"><v>3</v></c><c r="B4"><v>4</v></c></row><row r="5"><c r="A5"><v>1</v></c></row>', ["A5:B5"], (v, s) => prototype.fillCells!.call(v, s, R(5, 1, 5, 3), true));
	assert.deepEqual(under, { values: { A4: 3, B4: 4, A5: 3 }, merges: ["5,1,5,2"] });
	// Where a pair of rows can't be merged again, every row shown gets the value.
	const three = await filled('<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="A3"><v>9</v></c></row>', ["A1:A2"], (v, s) => prototype.fillCells!.call(v, s, R(1, 1, 5, 1), true));
	assert.deepEqual(three, { values: { A1: 1, A3: 1, A5: 1 }, merges: ["1,1,2,1", "3,1,4,1"] });
	const hidden = await filled('<row r="1"><c r="A1"><v>1</v></c></row>' + [3, 4, 5, 6].map((r) => `<row r="${r}"><c r="A${r}"><v>${12 - r}</v></c></row>`).join(""), ["A1:A2"], (v, s) => { Object.assign(s as object, { hiddenRows: new Set([3, 5]), filters: [[2, 6]] }); return prototype.fillCells!.call(v, s, R(1, 1, 6, 1), true); });
	assert.deepEqual([hidden.values.A4, hidden.values.A6, hidden.merges], [1, 1, ["1,1,2,1"]]);
});

test("part of an old array formula pasted on a table goes in as its results", async () => {
	Object.assign(globalThis, { DOMParser, XMLSerializer });
	const { prototype } = await viewClass(), P = (x: string) => new DOMParser().parseFromString(x, "text/xml") as unknown as Document, Z = (d: Node) => new XMLSerializer().serializeToString(d as never);
	const s = (ref: string, v: string) => `<c r="${ref}" t="inlineStr"><is><t>${v}</t></is></c>`, n = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`;
	const src = await smallBook({ S: `<sheetData><row r="1">${n("A1", 1)}<c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c></row><row r="2">${n("A2", 2)}${n("C2", 4)}</row><row r="3">${n("A3", 3)}${n("C3", 6)}</row><row r="8">${s("F8", "X")}${s("G8", "Y")}</row><row r="9">${n("F9", 1)}${n("G9", 1)}</row><row r="10">${n("F10", 1)}${n("G10", 1)}</row></sheetData>` });
	const table = (await addTable(src, "S", { r1: 8, c1: 6, r2: 10, c2: 7 }, ["X", "Y"], P, Z)).bytes;
	const pasted = async (row: number, col: number) => {
		let bytes = table, saving: Promise<unknown> = Promise.resolve();
		const workbook = await readWorkbook(bytes, P), sheet = workbook.sheets[0]!;
		const view = Object.assign(Object.create(prototype) as Record<string, unknown>, {
			file: { path: "a.xlsx", extension: "xlsx", stat: { mtime: 1 } }, workbook, sheetIndex: 0, size: { rows: 50, cols: 20 }, drafts: new Map(), growing: [], clip: null, growTable: () => {}, selectRect: () => {}, live: (x: unknown) => x, cantChange: () => false,
			selection: () => ({ r1: row, c1: col, r2: row, c2: col }), plugin: { editor: { forget: () => {}, reworked: async (_a: unknown, b: unknown) => b } },
			saveMany: (_s: unknown, inputs: { ref: string; input: string; value?: never }[], _c: unknown, also?: (b: Uint8Array) => Promise<Uint8Array>) => (saving = (async () => {
				bytes = await applyEdits(bytes, inputs.map((i) => ({ sheet: "S", ref: i.ref, ...(i.value !== undefined ? { value: i.value } : i.input.startsWith("=") ? { value: 0, formula: i.input.slice(1), legacy: true } : typedValue(i.input, {} as never)) })) as never, P, Z);
				if (also) bytes = await also(bytes);
				return true;
			})()),
		});
		prototype.copyText!.call(view, sheet, false, { r1: 2, c1: 3, r2: 3, c2: 3 });
		await prototype.pasteCells!.call(view, sheet, (view.clip as { text: string }).text, view.clip);
		await saving;
		const xml = await (await JSZip.loadAsync(bytes)).file("xl/worksheets/sheet1.xml")!.async("string");
		const now = (await readWorkbook(bytes, P)).sheets[0]!.cells, at = (r: number) => now.get(`${String.fromCharCode(64 + col)}${r}`)?.value;
		return { arrays: [...xml.matchAll(/t="array" ref="([^"]*)"/g)].map((m) => m[1]).slice(1), values: [at(row), at(row + 1)] };
	};
	assert.deepEqual(await pasted(8, 6), { arrays: [], values: ["4", 6] });
	assert.deepEqual(await pasted(9, 6), { arrays: [], values: [4, 6] });
	assert.deepEqual(await pasted(11, 6), { arrays: [], values: [4, 6] });
	assert.deepEqual((await pasted(20, 6)).arrays, ["F20:F21"]);
});

test("a whole column can be pasted on a protected sheet only when all of it is unlocked", async () => {
	const { prototype } = await viewClass();
	const styles = [{}, { unlocked: true }], sheet = (cols: [number, number, number][], cell: number) => ({ cells: new Map([["A1", { value: 1, style: 1 }], ["A2", { value: 1, style: cell }]]), protection: { allowed: new Set(), rows: new Map(), cols } });
	const locked = (s: unknown) => prototype.wholeLocked!.call({ workbook: { styles } }, s, "col", 1, 1);
	assert.equal(locked(sheet([], 1)), "column A");
	assert.equal(locked(sheet([[1, 1, 1]], 1)), undefined);
	assert.equal(locked(sheet([[1, 1, 1]], 0)), "column A");
	assert.equal(locked({ cells: new Map() }), undefined);
});
