import { browser } from "@wdio/globals";

/**
 * The specs wait with __ingotSettle(ms) rather than a bare sleep: at least `ms`, then until Ingot has written every
 * queued change and every open spreadsheet tab has read the file back and drawn it. A slow machine (CI's Windows
 * runners) then takes longer instead of failing. The specs press shortcuts with __ingotMod.
 */
export async function installSettle(): Promise<void> {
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
