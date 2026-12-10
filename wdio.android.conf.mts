// The same end-to-end tests in the real Obsidian Android app, on an Android emulator named "obsidian_test".
// Needs the Android SDK (emulator, platform-tools, an arm64 or x86_64 system image) and JAVA_HOME/ANDROID_HOME set.
// Run: npm run build && npm run e2e:android. The emulator runs without a window.
import * as path from "path";
import { installSettle } from "./tests/e2e/settle.js";

export const config: WebdriverIO.Config = {
	runner: "local",
	framework: "mocha",
	specs: ["./tests/e2e/specs/**/*.e2e.ts"],
	maxInstances: 1, // one emulator
	capabilities: [{
		browserName: "obsidian",
		browserVersion: "latest",
		platformName: "Android",
		"appium:automationName": "UiAutomator2",
		"appium:avd": "obsidian_test",
		"appium:noReset": true,
		"appium:avdLaunchTimeout": 240000,
		// No emulator window: the tests drive it directly, and a window would pop up over whatever you're doing.
		"appium:avdArgs": "-no-window -no-audio -no-boot-anim",
		"wdio:obsidianOptions": { plugins: ["."], vault: "tests/e2e/vault" },
		"ingot:device": "android",
	}],
	services: [
		"obsidian",
		["appium", { args: { allowInsecure: "*:chromedriver_autodownload,*:adb_shell" } }],
	],
	reporters: ["obsidian"],
	cacheDir: path.resolve(".obsidian-cache"),
	mochaOpts: { ui: "bdd", timeout: 180000 },
	beforeHook: async () => installSettle(),
	beforeTest: async () => installSettle(),
	logLevel: "warn",
} as unknown as WebdriverIO.Config;
