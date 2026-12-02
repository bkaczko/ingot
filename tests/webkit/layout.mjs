// Lays out the phone and tablet snapshots that `npm run e2e` saves (.e2e-output/webkit) in WebKit, the engine Obsidian
// uses on iPhone and iPad, and checks the same things the e2e layout tests check in Chrome. Screenshots go next to them.
// Run: npm run e2e && npm run e2e:webkit
import { readFileSync, readdirSync } from "fs";
import { webkit } from "playwright";

const dir = ".e2e-output/webkit";
const snapshots = readdirSync(dir).filter((f) => f.endsWith(".json")).map((f) => JSON.parse(readFileSync(`${dir}/${f}`, "utf8")));
if (!snapshots.length) {
	console.error(`No snapshots in ${dir}. Run npm run e2e first.`);
	process.exit(1);
}

const browser = await webkit.launch();
let failed = 0;
for (const s of snapshots) {
	const name = `${s.device}-${s.state}`;
	const context = await browser.newContext({ viewport: { width: s.width, height: s.height }, deviceScaleFactor: 2, isMobile: true, hasTouch: true });
	const page = await context.newPage();
	await page.setContent(readFileSync(`${dir}/${name}.html`, "utf8"), { waitUntil: "load" });
	const r = await page.evaluate(() => {
		const view = ".workspace-leaf.mod-active .ingot-view";
		const box = (sel) => document.querySelector(sel)?.getBoundingClientRect() ?? null;
		document.querySelector(".ingot-input")?.scrollIntoView({ block: "center" });
		const viewBox = box(view), bar = box(`${view} .ingot-bar`);
		return {
			room: viewBox && bar ? viewBox.height - bar.height : 0,
			grid: box(`${view} .ingot-grid-wrap`),
			tabs: box(`${view} .ingot-tab`),
			tabsShown: !!document.querySelector(`${view} .ingot-tab`)?.getClientRects().length,
			navbar: box(".mobile-navbar"),
			input: box(".ingot-input"),
			height: window.innerHeight,
		};
	});
	const problems = [];
	if (!r.grid || r.grid.height < 1) problems.push("the grid has no height");
	if (s.state === "grid") {
		if (r.grid && r.grid.height < r.height * 0.4) problems.push(`the grid gets only ${Math.round(r.grid.height)}px of ${r.height}`);
		const bottom = r.navbar && r.navbar.height > 0 ? r.navbar.top : r.height;
		if (!r.tabs || r.tabs.bottom > bottom + 0.5) problems.push("sheet tabs are hidden under the toolbar or off screen");
	} else {
		if (r.grid && r.grid.height < r.room * 0.9) problems.push(`the grid gets only ${Math.round(r.grid.height)}px of the ${Math.round(r.room)}px left above the keyboard`);
		if (!r.input) problems.push("no text box");
		else if (r.grid && (r.input.top < r.grid.top - 0.5 || r.input.bottom > Math.min(r.grid.bottom, r.height) + 0.5)) problems.push("the cell being edited is out of view");
	}
	await page.screenshot({ path: `${dir}/${name}.webkit.png` });
	await context.close();
	console.log(`${problems.length ? "FAIL" : "ok  "}  ${name}${problems.length ? `: ${problems.join("; ")}` : ""}`);
	if (problems.length) failed++;
}
await browser.close();
console.log(`\n${snapshots.length - failed}/${snapshots.length} layouts pass in WebKit`);
process.exit(failed ? 1 : 0);
