// Writes THIRD-PARTY-NOTICES.md: the licences of the code bundled into main.js. Run after changing a bundled
// dependency: node scripts/notices.mjs
import { readFileSync, writeFileSync } from "fs";

/** Each bundled package, with its licence files. jszip's browser build includes pako, lie, immediate and setimmediate. */
const bundled = [
	["@ironcalc/wasm", ["LICENSE-MIT", "LICENSE-Apache-2.0"]],
	["d3-dispatch", ["LICENSE"]],
	["d3-force", ["LICENSE"]],
	["d3-quadtree", ["LICENSE"]],
	["d3-timer", ["LICENSE"]],
	["jszip", ["LICENSE.markdown"]],
	["pako", ["LICENSE"]],
	["lie", ["license.md"]],
	["immediate", ["LICENSE.txt"]],
	["setimmediate", ["LICENSE.txt"]],
];

const read = (pkg, file) => readFileSync(`node_modules/${pkg}/${file}`, "utf8").trim();
let out = "# Third-party notices\n\nIngot's `main.js` bundles the code below. Each part keeps its own licence.\n";
for (const [pkg, files] of bundled) {
	const { version, license } = JSON.parse(read(pkg, "package.json"));
	out += `\n## ${pkg} ${version}\n\nLicence: ${license}\n`;
	for (const file of files) out += `\n### ${file}\n\n\`\`\`text\n${read(pkg, file)}\n\`\`\`\n`;
}
// IronCalc's own notices for the Rust crates and Unicode data inside its WebAssembly, which must accompany it.
out += "\n" + read("@ironcalc/wasm", "THIRD-PARTY-NOTICES.md").replace(/^# /m, "## ") + "\n";
writeFileSync("THIRD-PARTY-NOTICES.md", out);
