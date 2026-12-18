// Bundles a TypeScript script with esbuild and runs it with node: node scripts/run-ts.mjs scripts/eval-corpus.ts [args]
import { build } from "esbuild";
import { mkdirSync } from "fs";
import { basename, join } from "path";
import { spawnSync } from "child_process";
import { glImports } from "./gl-imports.mjs";

const [entry, ...args] = process.argv.slice(2);
const out = join(".test-build", basename(entry).replace(/\.ts$/, ".mjs"));
mkdirSync(".test-build", { recursive: true });
await build({ entryPoints: [entry], outfile: out, bundle: true, loader: { ".wasm": "binary" }, platform: "node", format: "esm", logLevel: "warning", plugins: [glImports] });
const r = spawnSync(process.execPath, [out, ...args], { stdio: "inherit" });
process.exit(r.status ?? 1);
