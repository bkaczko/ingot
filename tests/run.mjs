// Bundles each tests/*.test.ts with esbuild and runs it under node:test.
import { build } from "esbuild";
import { mkdirSync, readdirSync, rmSync } from "fs";
import { join } from "path";
import { spawnSync } from "child_process";
import { glImports } from "../scripts/gl-imports.mjs";

const out = ".test-build";
rmSync(out, { recursive: true, force: true });
mkdirSync(out, { recursive: true });

const files = readdirSync("tests").filter((f) => f.endsWith(".test.ts"));
await build({
	entryPoints: files.map((f) => join("tests", f)),
	outdir: out,
	bundle: true,
	loader: { ".wasm": "binary" },
	// The chart converter, as in esbuild.config.mjs.
	alias: { "ingot-chart-convert": "./src/chart-convert/index.ts" },
	plugins: [glImports],
	platform: "node",
	format: "esm",
	outExtension: { ".js": ".mjs" },
	logLevel: "warning",
});
const r = spawnSync(process.execPath, ["--test", ...files.map((f) => join(out, f.replace(/\.ts$/, ".mjs")))], { stdio: "inherit" });
process.exit(r.status ?? 1);
