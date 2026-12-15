// The spreadsheet view's layout at phone and tablet sizes: nothing hidden under Obsidian's toolbar, and the cell being
// edited stays visible once the on-screen keyboard takes its share of the screen. Desktop runs skip these.
import { mkdirSync, readFileSync, rmSync, writeFileSync } from "fs";
import { inflateSync } from "zlib";
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

/** On-screen keyboard heights (with the suggestion bar) in CSS pixels. */
const KEYBOARD: Record<string, number> = { "iphone-se": 260, "iphone-pro": 336, ipad: 400 };

/** Resizes the page the way the on-screen keyboard does on iOS and Android: the app gets shorter. */
async function setHeight(height: number): Promise<void> {
	const page = (await (await browser.getPuppeteer()).pages()).find((p) => p.url().startsWith("app://"))!;
	const cdp = await page.createCDPSession();
	const width = await browser.execute(() => window.innerWidth);
	await cdp.send("Emulation.setDeviceMetricsOverride", { width, height, deviceScaleFactor: 2, mobile: true });
	await browser.pause(600);
}

/**
 * Saves the page (its DOM and every stylesheet) so tests/webkit can lay it out again in WebKit, the engine behind
 * Obsidian on iPhone and iPad. Chrome and WebKit size flex layouts differently, and an iPhone-only bug hid that way.
 */
async function snapshot(state: string, extra: Record<string, unknown> = {}): Promise<void> {
	const html = await browser.execute(() => {
		const css = [...document.styleSheets].map((sheet) => {
			try { return [...sheet.cssRules].map((r) => r.cssText).join("\n"); } catch { return ""; }
		}).join("\n");
		const body = document.body.cloneNode(true) as HTMLElement;
		body.querySelectorAll("script").forEach((el) => el.remove());
		const input = document.querySelector<HTMLInputElement>(".ingot-input");
		body.querySelector(".ingot-input")?.setAttribute("value", input?.value ?? "");
		return `<!doctype html><html class="${document.documentElement.className}" style="${document.documentElement.getAttribute("style") ?? ""}"><head><meta name="viewport" content="width=device-width, initial-scale=1"><style>${css}</style></head>${body.outerHTML}</html>`;
	});
	mkdirSync(".e2e-output/webkit", { recursive: true });
	const size = await browser.execute(() => ({ width: window.innerWidth, height: window.innerHeight }));
	writeFileSync(`.e2e-output/webkit/${device()}-${state}.html`, html);
	writeFileSync(`.e2e-output/webkit/${device()}-${state}.json`, JSON.stringify({ device: device(), state, ...size, ...extra }));
}

/** A screenshot's pixels: decodes the 8-bit RGB or RGBA PNG that Chrome returns. */
function decodePng(png: Buffer): { width: number; height: number; px: (x: number, y: number) => [number, number, number] } {
	const width = png.readUInt32BE(16), height = png.readUInt32BE(20), type = png[25]!, bpp = type === 6 ? 4 : 3;
	const idat: Buffer[] = [];
	for (let at = 8; at < png.length;) {
		const len = png.readUInt32BE(at), kind = png.toString("ascii", at + 4, at + 8);
		if (kind === "IDAT") idat.push(png.subarray(at + 8, at + 8 + len));
		at += 12 + len;
	}
	const raw = inflateSync(Buffer.concat(idat)), stride = width * bpp, out = Buffer.alloc(stride * height);
	for (let y = 0; y < height; y++) {
		const f = raw[y * (stride + 1)]!, row = raw.subarray(y * (stride + 1) + 1, (y + 1) * (stride + 1));
		for (let i = 0; i < stride; i++) {
			const a = i >= bpp ? out[y * stride + i - bpp]! : 0, b = y ? out[(y - 1) * stride + i]! : 0, c = y && i >= bpp ? out[(y - 1) * stride + i - bpp]! : 0;
			const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c);
			const pred = f === 1 ? a : f === 2 ? b : f === 3 ? (a + b) >> 1 : f === 4 ? (pa <= pb && pa <= pc ? a : pb <= pc ? b : c) : 0;
			out[y * stride + i] = (row[i]! + pred) & 0xff;
		}
	}
	return { width, height, px: (x, y) => { const i = y * stride + x * bpp; return [out[i]!, out[i + 1]!, out[i + 2]!]; } };
}

const visual = () => typeof (browser as unknown as { checkScreen?: unknown }).checkScreen === "function";

describe("Layout on phones and tablets", function () {
	let fullHeight = 0;

	before(async function () {
		// Desktop has no phone layout; on Android the emulator's real keyboard and screen are left to the other tests.
		if (device().startsWith("desktop") || device() === "android") this.skip();
		fullHeight = await browser.execute(() => window.innerHeight);
		// Answer the one-time "Show in graph" question so its notice doesn't cover the grid.
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
		await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx", "", false);
			await (window as any).__ingotSettle(1000);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			return (await (app as any).plugins.plugins.ingot.loadData()) as unknown;
		});
	});

	afterEach(async function () {
		if (!device().startsWith("desktop") && device() !== "android") await setHeight(fullHeight);
	});

	it("shows the grid and sheet tabs clear of Obsidian's toolbar", async function () {
		const r = await browser.execute(() => {
			const box = (sel: string) => document.querySelector(sel)?.getBoundingClientRect() ?? null;
			const view = ".workspace-leaf.mod-active .ingot-view";
			return { tabs: box(`${view} .ingot-tab`), grid: box(`${view} .ingot-grid-wrap`), navbar: box(".mobile-navbar"), height: window.innerHeight };
		});
		expect(r.tabs).not.toBeNull();
		const bottom = r.navbar && r.navbar.height > 0 ? r.navbar.top : r.height;
		expect(r.tabs!.bottom).toBeLessThanOrEqual(bottom);
		expect(r.grid!.height).toBeGreaterThan(r.height * 0.4);
		await snapshot("grid");
		if (visual()) await expect(browser).toMatchScreenSnapshot(`${device()}-grid`, 1);
	});

	it("keeps the cell being edited in view when the keyboard opens", async function () {
		// WebDriver's pointer actions don't work under Chrome's touch emulation, so tap with DOM clicks.
		const tap = () => browser.execute(() => {
			const td = document.querySelector<HTMLElement>(".workspace-leaf.mod-active td[data-ref='A11']")!;
			td.scrollIntoView({ block: "center" });
			td.click();
		});
		await tap(); // select
		await browser.pause(200);
		await tap(); // a second tap edits on touch devices
		await expect($(".ingot-input")).toExist();
		await setHeight(fullHeight - KEYBOARD[device()]!);
		const measure = () => browser.execute(() => {
			const view = ".workspace-leaf.mod-active .ingot-view";
			const room = document.querySelector(view)!.getBoundingClientRect().height - document.querySelector(`${view} .ingot-bar`)!.getBoundingClientRect().height;
			const wrap = document.querySelector(`${view} .ingot-grid-wrap`)!.getBoundingClientRect();
			const input = document.querySelector(".ingot-input")?.getBoundingClientRect() ?? { top: NaN, bottom: NaN };
			return { wrap: { top: wrap.top, bottom: wrap.bottom, height: wrap.height }, room, input: { top: input.top, bottom: input.bottom }, height: window.innerHeight, focused: !!document.activeElement?.classList.contains("ingot-input") };
		});
		// The layout settles after the resize (and the scroll that follows it); give it up to 3s on a busy machine.
		let r = await measure();
		await browser.waitUntil(async () => {
			r = await measure();
			return r.wrap.height > r.room * 0.9 && r.input.top >= r.wrap.top && r.input.bottom <= Math.min(r.wrap.bottom, r.height);
		}, { timeout: 3000, interval: 100 }).catch(() => undefined);
		await browser.pause(500); // let Ingot's own scroll to the edited cell (400ms after editing starts) finish
		r = await measure();
		// A window without focus (some CI machines, or two test windows taking it from each other) ends the edit on its
		// own, and the sheet tabs come back; there's no edit left to lay out, here or in WebKit.
		if (!(await browser.execute(() => document.hasFocus())) && !r.focused) {
			rmSync(`.e2e-output/webkit/${device()}-editing.html`, { force: true });
			rmSync(`.e2e-output/webkit/${device()}-editing.json`, { force: true });
			this.skip();
		}
		await snapshot("editing");
		expect(r.focused).toBe(true);
		// The keyboard leaves little room: the grid should get nearly all of it, not share it with the sheet tabs.
		expect(r.wrap.height).toBeGreaterThan(r.room * 0.9);
		expect(r.input.top).toBeGreaterThanOrEqual(r.wrap.top);
		expect(r.input.bottom).toBeLessThanOrEqual(Math.min(r.wrap.bottom, r.height));
		// The screenshot tool turns pages wider than tall (an iPad with its keyboard up) sideways; the checks above cover them.
		if (visual() && r.height > (await browser.execute(() => window.innerWidth))) {
			await expect(browser).toMatchScreenSnapshot(`${device()}-editing-with-keyboard`, 1);
		}
		await browser.keys("Escape");
	});

	it("keeps rows scrolled under frozen rows from showing through them", async function () {
		// Three frozen rows over a long sheet (tests/fixtures/openpyxl-budget.xlsx), scrolled well down. On a 2x screen,
		// Chromium and Safari left each frozen cell's grid line empty, and the row numbers and cells under it showed through.
		const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
		const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		const rows: string[] = [];
		for (let r = 20; r <= 600; r++) rows.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c></row>`);
		zip.file("xl/worksheets/sheet1.xml", sheet.replace('<sheetView workbookViewId="0">', '<sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/>')
			.replace("</sheetData>", `${rows.join("")}</sheetData>`).replace(/<dimension ref="[^"]*"\s*\/>/, ""));
		const book = Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64");
		const band = await browser.executeObsidian(async ({ app }, book) => {
			await app.vault.createBinary("Finance/Frozen.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			await app.workspace.openLinkText("Finance/Frozen.xlsx#Budget!A1", "", false);
			const wrap = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap");
			for (let t = 0; t < 50 && !wrap()?.querySelector("thead tr.ingot-frozen-row"); t++) await (window as any).__ingotSettle(100);
			wrap()!.scrollTop = 3000;
			await (window as any).__ingotSettle(400);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			// Everything below the frozen rows in pure green, so any of it in the frozen band shows up.
			const style = document.createElement("style");
			style.id = "ingot-test-green";
			style.textContent = ".ingot-grid tbody th, .ingot-grid tbody td { color: #00ff00 !important; }";
			document.head.appendChild(style);
			await (window as any).__ingotSettle(200);
			const w = wrap()!.getBoundingClientRect(), last = Array.from(wrap()!.querySelectorAll("thead tr.ingot-frozen-row > th")).pop()!.getBoundingClientRect(); // the cells stick, not the rows
			return { left: w.left, right: Math.min(w.right, window.innerWidth), top: w.top, bottom: last.bottom - 3, dpr: window.devicePixelRatio };
		}, book);
		const shot = decodePng(Buffer.from(await browser.takeScreenshot(), "base64"));
		await browser.execute(() => document.getElementById("ingot-test-green")?.remove());
		await snapshot("frozen", { scrollTop: 3000 }); // tests/webkit checks the same in Safari's engine, as on iPhone
		let green = 0;
		for (let y = Math.ceil(band.top * band.dpr); y < Math.floor(band.bottom * band.dpr) && y < shot.height; y++) {
			for (let x = Math.ceil(band.left * band.dpr); x < Math.floor(band.right * band.dpr) && x < shot.width; x++) {
				const [r, g, b] = shot.px(x, y);
				if (g - Math.max(r, b) > 50) green++; // anti-aliased green text on white is about (128, 255, 128)
			}
		}
		expect(green).toBe(0);
	});
});
