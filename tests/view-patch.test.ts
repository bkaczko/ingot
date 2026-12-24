import { test } from "node:test";
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { mkdtempSync, rmSync } from "fs";
import { tmpdir } from "os";
import { join, resolve } from "path";
import { pathToFileURL } from "url";
import type * as Esbuild from "esbuild";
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
		zoom: 1, headings: true, zooms: new Map(), headingsHere: new Map(),
		infoEl: {}, gridEl: { isConnected: true, querySelector: () => table, querySelectorAll: () => [] },
		gridSize: () => ({ rows: 9, cols: 9 }), tabsFor: () => "", fill: none, applyMarks: none, takeFocus: none,
	});
	for (const [hides, plain] of [[{ grid: true, zeros: false }, true], [undefined, false], [{ grid: false, zeros: true }, false]] as const) {
		sheet.hides = hides;
		assert.equal(prototype.patch!.call(view), true);
		assert.equal(classes.has("is-plain"), plain);
	}
});
