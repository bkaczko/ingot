import { TFile, debounce } from "obsidian";
import { CellLink, cellLinks } from "./xlsx";
import type IngotPlugin from "./main";
import { isSheetFile } from "./files";

/**
 * Feeds [[links]] typed inside spreadsheet cells into Obsidian's link index (metadataCache.resolvedLinks), the same place
 * markdown and canvas links live, so graph view and backlinks see them. Obsidian has no public API for this, so if a
 * future version changes the index the links simply stop showing up; nothing else breaks.
 */
export class LinkIndex {
	private byFile = new Map<string, CellLink[]>();
	private applying = false;
	/** Telling other plugins the link index changed is costly for them, so bursts of updates notify once. */
	private notifySoon = debounce(() => this.apply(true), 300, true);

	constructor(private plugin: IngotPlugin) {}

	async indexAll(): Promise<void> {
		for (const f of this.plugin.app.vault.getFiles()) {
			if (isSheetFile(f)) await this.read(f);
		}
		this.apply(true);
	}

	async update(file: TFile): Promise<void> {
		await this.read(file);
		this.apply(false);
		this.notifySoon();
	}

	remove(path: string): void {
		this.byFile.delete(path);
		const mc = this.plugin.app.metadataCache;
		delete mc.resolvedLinks[path];
		delete mc.unresolvedLinks[path];
		this.apply(false);
		this.notifySoon();
	}

	/** Cells (in any workbook) that link to the given note. */
	linksTo(file: TFile): { workbook: string; link: CellLink }[] {
		const mc = this.plugin.app.metadataCache;
		const out: { workbook: string; link: CellLink }[] = [];
		for (const [workbook, links] of this.byFile) {
			for (const link of links) {
				if (mc.getFirstLinkpathDest(link.path, workbook)?.path === file.path) out.push({ workbook, link });
			}
		}
		return out;
	}

	/** Re-applies our entries after Obsidian rebuilds its index (it doesn't know about them). */
	onResolved(): void {
		if (!this.applying) this.apply(false);
	}

	private async read(file: TFile): Promise<void> {
		try {
			this.byFile.set(file.path, cellLinks(await this.plugin.workbooks.read(file)));
		} catch {
			this.byFile.delete(file.path);
		}
	}

	private apply(notify: boolean): void {
		const mc = this.plugin.app.metadataCache;
		if (!mc.resolvedLinks || !mc.unresolvedLinks) return;
		for (const [path, links] of this.byFile) {
			const resolved: Record<string, number> = {};
			const unresolved: Record<string, number> = {};
			for (const l of links) {
				const dest = mc.getFirstLinkpathDest(l.path, path);
				if (dest) resolved[dest.path] = (resolved[dest.path] ?? 0) + 1;
				else unresolved[l.path] = (unresolved[l.path] ?? 0) + 1;
			}
			mc.resolvedLinks[path] = resolved;
			mc.unresolvedLinks[path] = unresolved;
		}
		if (notify) {
			this.applying = true;
			try {
				mc.trigger("resolved");
			} finally {
				this.applying = false;
			}
		}
	}
}
