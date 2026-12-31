// End-to-end tests in real Obsidian (wdio-obsidian-service): desktop on the oldest supported and latest Obsidian, and
// the mobile layout at phone and tablet sizes. Run: npm run build && npm run e2e
// E2E_QUICK=1 runs only latest desktop and one phone; E2E_ONLY picks configurations by name. Screenshot comparisons run only on macOS, outside CI, since fonts
// render differently on each system.
import { mkdirSync } from "fs";
import * as path from "path";
import { installSettle } from "./tests/e2e/settle.js";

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
	// Tests save screenshots here, and a fresh checkout doesn't have it.
	onPrepare: () => { mkdirSync(".e2e-output", { recursive: true }); },
	// Hooks use the helpers too, so they go in before each of them as well.
	beforeHook: async () => installSettle(),
	beforeTest: async () => installSettle(),
	logLevel: "warn",
} as WebdriverIO.Config;
