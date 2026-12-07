// The spreadsheet view's layout at phone and tablet sizes: nothing hidden under Obsidian's toolbar, and the cell being
// edited stays visible once the on-screen keyboard takes its share of the screen. Desktop runs skip these.
import { mkdirSync, rmSync, writeFileSync } from "fs";
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";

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
async function snapshot(state: string): Promise<void> {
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
	writeFileSync(`.e2e-output/webkit/${device()}-${state}.json`, JSON.stringify({ device: device(), state, ...size }));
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
});
