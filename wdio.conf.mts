// End-to-end tests in real Obsidian (wdio-obsidian-service): desktop on the oldest supported and latest Obsidian, and
// the mobile layout at phone and tablet sizes. Run: npm run build && npm run e2e
// E2E_QUICK=1 runs only latest desktop and one phone; E2E_ONLY picks configurations by name. Screenshot comparisons run only on macOS, outside CI, since fonts
// render differently on each system.
import * as path from "path";

const cacheDir = path.resolve(".obsidian-cache");
const quick = !!process.env.E2E_QUICK;
/** E2E_ONLY=desktop-earliest,iphone-se runs just those. */
const only = process.env.E2E_ONLY ? process.env.E2E_ONLY.split(",") : undefined;
const screenshots = process.platform === "darwin" && !process.env.CI;

// The test vault turns off native menus (.obsidian/app.json): a Mac shows them by default, and the specs can't click them.
const plugin = { plugins: ["."], vault: "tests/e2e/vault" };

/** Device sizes in CSS pixels, as the phone or tablet reports them. */
const devices = [
	{ name: "iphone-se", width: 375, height: 667 },
	{ name: "iphone-pro", width: 393, height: 852 },
	{ name: "ipad", width: 820, height: 1180 },
];

const desktop = (version: string) => ({
	browserName: "obsidian",
	browserVersion: version,
	"wdio:obsidianOptions": { ...plugin, installerVersion: "earliest" },
	"ingot:device": version === "latest" ? "desktop" : `desktop-${version}`,
});

const mobile = (d: (typeof devices)[number]) => ({
	browserName: "obsidian",
	browserVersion: "latest",
	"wdio:obsidianOptions": { ...plugin, installerVersion: "latest", emulateMobile: true },
	"goog:chromeOptions": { mobileEmulation: { deviceMetrics: { width: d.width, height: d.height, pixelRatio: 2, touch: true } } },
	"ingot:device": d.name,
});

export const config: WebdriverIO.Config = {
	runner: "local",
	framework: "mocha",
	specs: ["./tests/e2e/specs/**/*.e2e.ts"],
	// Obsidian windows sharing one screen take focus from each other, which ends a cell edit or a drag mid-test;
	// E2E_INSTANCES=1 (the Docker script's and CI's setting) runs one at a time.
	maxInstances: Number(process.env.E2E_INSTANCES) || (process.env.CI ? 2 : 3),
	capabilities: (quick
		? [desktop("latest"), mobile(devices[1]!)]
		: [desktop("earliest"), desktop("latest"), ...devices.map(mobile)]
	).filter((c) => !only || only.includes(c["ingot:device"])),
	services: [
		"obsidian",
		...(screenshots ? [["visual", {
			baselineFolder: path.resolve("tests/e2e/screenshots"),
			screenshotPath: path.resolve(".e2e-output"),
			formatImageName: "{tag}",
			autoSaveBaseline: true,
		}] as const] : []),
	],
	reporters: ["obsidian"],
	cacheDir,
	mochaOpts: { ui: "bdd", timeout: 120000 },
	// The specs wait with __ingotSettle(ms) rather than a bare sleep: at least `ms`, then until Ingot has written every
	// queued change and every open spreadsheet tab has read the file back and drawn it. A slow machine (CI's Windows
	// runners) then takes longer instead of failing. Hooks use it too, so it goes in before each of them as well. The
	// specs press shortcuts with __ingotMod.
	beforeHook: async () => installSettle(),
	beforeTest: async () => installSettle(),
	logLevel: "warn",
} as WebdriverIO.Config;

async function installSettle(): Promise<void> {
	await browser.executeObsidian(({ app, plugins, obsidian }) => {
		const w = window as any;
		// Obsidian's Mod key, which Ingot's shortcuts use: Cmd on a Mac, Ctrl elsewhere.
		w.__ingotMod = obsidian.Platform.isMacOS ? { metaKey: true } : { ctrlKey: true };
		const frame = () => new Promise<void>((r) => window.requestAnimationFrame(() => r()));
		w.__ingotSettle = async (ms = 0) => {
			await sleep(ms);
			const editor = (plugins as any).ingot?.editor;
			for (let i = 0; i < 300; i++) {
				const queue = editor?.queue;
				await queue;
				// The vault announces a write after it lands; give that a turn before looking at the tabs.
				await sleep(20);
				await Promise.all(app.workspace.getLeavesOfType("ingot-xlsx").map((l) => (l.view as any).reloading));
				await frame();
				if (editor?.queue === queue) return;
			}
		};
	});
}
