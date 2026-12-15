// Lays out the phone and tablet snapshots that `npm run e2e` saves (.e2e-output/webkit) in WebKit, the engine Obsidian
// uses on iPhone and iPad, and checks the same things the e2e layout tests check in Chrome. Screenshots go next to them.
// Run: npm run e2e && npm run e2e:webkit
import { readFileSync, readdirSync } from "fs";
import { inflateSync } from "zlib";
import { webkit } from "playwright";

const dir = ".e2e-output/webkit";
const snapshots = readdirSync(dir).filter((f) => f.endsWith(".json")).map((f) => JSON.parse(readFileSync(`${dir}/${f}`, "utf8")));
if (!snapshots.length) {
	console.error(`No snapshots in ${dir}. Run npm run e2e first.`);
	process.exit(1);
}

/** A screenshot's pixels: decodes the 8-bit RGB or RGBA PNG that Playwright returns. */
function decodePng(png) {
	const width = png.readUInt32BE(16), height = png.readUInt32BE(20), bpp = png[25] === 6 ? 4 : 3, idat = [];
	for (let at = 8; at < png.length;) {
		const len = png.readUInt32BE(at);
		if (png.toString("ascii", at + 4, at + 8) === "IDAT") idat.push(png.subarray(at + 8, at + 8 + len));
		at += 12 + len;
	}
	const raw = inflateSync(Buffer.concat(idat)), stride = width * bpp, out = Buffer.alloc(stride * height);
	for (let y = 0; y < height; y++) {
		const f = raw[y * (stride + 1)], row = raw.subarray(y * (stride + 1) + 1, (y + 1) * (stride + 1));
		for (let i = 0; i < stride; i++) {
			const a = i >= bpp ? out[y * stride + i - bpp] : 0, b = y ? out[(y - 1) * stride + i] : 0, c = y && i >= bpp ? out[(y - 1) * stride + i - bpp] : 0;
			const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c);
			const pred = f === 1 ? a : f === 2 ? b : f === 3 ? (a + b) >> 1 : f === 4 ? (pa <= pb && pa <= pc ? a : pb <= pc ? b : c) : 0;
			out[y * stride + i] = (row[i] + pred) & 0xff;
		}
	}
	return { width, height, px: (x, y) => { const i = y * stride + x * bpp; return [out[i], out[i + 1], out[i + 2]]; } };
}

const browser = await webkit.launch();
let failed = 0;
for (const s of snapshots) {
	const name = `${s.device}-${s.state}`;
	const context = await browser.newContext({ viewport: { width: s.width, height: s.height }, deviceScaleFactor: 2, isMobile: true, hasTouch: true });
	const page = await context.newPage();
	await page.setContent(readFileSync(`${dir}/${name}.html`, "utf8"), { waitUntil: "load" });
	if (s.state === "frozen") {
		// Rows scrolled under three frozen rows, in green: none of it may show between the frozen cells. Obsidian on
		// iPhone and iPad marks the page is-ios, which turns on Safari-only styles.
		const band = await page.evaluate((top) => {
			document.body.classList.add("is-ios");
			const wrap = document.querySelector(".workspace-leaf.mod-active .ingot-grid-wrap");
			wrap.scrollTop = top;
			const style = document.createElement("style");
			style.textContent = ".ingot-grid tbody th, .ingot-grid tbody td { color: #00ff00 !important; }";
			document.head.appendChild(style);
			const w = wrap.getBoundingClientRect(), last = Array.from(wrap.querySelectorAll("thead tr.ingot-frozen-row > th")).pop().getBoundingClientRect();
			return { left: w.left, right: Math.min(w.right, innerWidth), top: w.top, bottom: last.bottom - 3 };
		}, s.scrollTop);
		await page.waitForTimeout(300);
		const png = await page.screenshot({ path: `${dir}/${name}.webkit.png` }), shot = decodePng(png);
		let green = 0;
		for (let y = Math.ceil(band.top * 2); y < Math.floor(band.bottom * 2) && y < shot.height; y++) {
			for (let x = Math.ceil(band.left * 2); x < Math.floor(band.right * 2) && x < shot.width; x++) {
				const [r, g, b] = shot.px(x, y);
				if (g - Math.max(r, b) > 50) green++;
			}
		}
		await context.close();
		console.log(`${green ? "FAIL" : "ok  "}  ${name}${green ? `: ${green} pixels of the rows under the frozen rows show through them` : ""}`);
		if (green) failed++;
		continue;
	}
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
