import { Notice, normalizePath } from "obsidian";
import type IngotPlugin from "./main";

/**
 * Obsidian's graph view only shows .xlsx files when its "Attachments" filter is on, which is off by default. The first
 * time a spreadsheet is opened, offer to turn it on, once.
 */
export async function offerGraphAttachments(plugin: IngotPlugin): Promise<void> {
	if ((await plugin.loadSettings()).askedAboutGraph) return;
	const path = normalizePath(`${plugin.app.vault.configDir}/graph.json`);
	const adapter = plugin.app.vault.adapter;
	let graph: Record<string, unknown> = {};
	try {
		graph = JSON.parse(await adapter.read(path)) as Record<string, unknown>;
	} catch {
		// no graph settings saved yet
	}
	await plugin.saveSettings({ askedAboutGraph: true });
	if (graph.showAttachments === true) return;

	const notice = new Notice("", 0);
	notice.messageEl.empty();
	notice.messageEl.createDiv({ text: "Show spreadsheets in graph view? They appear with the graph's Attachments filter on." });
	const buttons = notice.messageEl.createDiv({ cls: "ingot-notice-buttons" });
	const yes = buttons.createEl("button", { cls: "mod-cta", text: "Show in graph" });
	const no = buttons.createEl("button", { text: "Not now" });
	yes.onclick = async (evt) => {
		evt.stopPropagation();
		notice.hide();
		try {
			await adapter.write(path, JSON.stringify({ ...graph, showAttachments: true }, null, 2));
			new Notice("Spreadsheets will show in graph view. Reopen the graph if it's already open.");
		} catch (e) {
			new Notice(`Couldn't change the graph settings: ${(e as Error).message}`);
		}
	};
	no.onclick = (evt) => {
		evt.stopPropagation();
		notice.hide();
	};
}
