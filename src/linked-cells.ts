import { ItemView, TFile, WorkspaceLeaf, setIcon } from "obsidian";
import { cellLabels, cellSubpath, findSheet, labelText } from "./xlsx";
import type IngotPlugin from "./main";

export const VIEW_TYPE_LINKED_CELLS = "ingot-linked-cells";

/**
 * Sidebar panel listing the spreadsheet cells that link to the active note. Obsidian's own backlinks panel only reads
 * markdown files, so it counts these links but can't show them.
 */
export class LinkedCellsView extends ItemView {
	constructor(leaf: WorkspaceLeaf, private plugin: IngotPlugin) {
		super(leaf);
	}

	getViewType(): string {
		return VIEW_TYPE_LINKED_CELLS;
	}

	getDisplayText(): string {
		return "Linked cells";
	}

	getIcon(): string {
		return "table";
	}

	async onOpen(): Promise<void> {
		this.registerEvent(this.app.workspace.on("file-open", () => void this.refresh()));
		this.registerEvent(this.app.metadataCache.on("resolved", () => void this.refresh()));
		await this.refresh();
	}

	private generation = 0;

	async refresh(): Promise<void> {
		// Built off-screen and swapped in at the end, so overlapping refreshes can't interleave their output.
		const gen = ++this.generation;
		const el = createDiv();
		await this.build(el);
		if (gen !== this.generation) return;
		this.contentEl.empty();
		this.contentEl.addClass("ingot-linked-cells");
		this.contentEl.append(...Array.from(el.childNodes));
	}

	private async build(el: HTMLElement): Promise<void> {
		const file = this.app.workspace.getActiveFile();
		if (!file || file.extension !== "md") {
			el.createDiv({ cls: "ingot-muted", text: "Open a note to see the spreadsheet cells that link to it." });
			return;
		}
		const hits = this.plugin.links.linksTo(file);
		el.createDiv({ cls: "ingot-lc-title", text: `Cells linking to ${file.basename}` });
		if (hits.length === 0) {
			el.createDiv({ cls: "ingot-muted", text: "No spreadsheet cells link here yet. Type [[" + file.basename + "]] into a cell to connect one." });
			return;
		}
		const byWorkbook = new Map<string, typeof hits>();
		for (const h of hits) byWorkbook.set(h.workbook, [...(byWorkbook.get(h.workbook) ?? []), h]);

		for (const [path, items] of byWorkbook) {
			const wbFile = this.app.vault.getAbstractFileByPath(path);
			const group = el.createDiv({ cls: "ingot-lc-group" });
			const head = group.createDiv({ cls: "ingot-lc-workbook" });
			setIcon(head.createSpan(), "sheet");
			head.createSpan({ text: wbFile instanceof TFile ? wbFile.basename : path });
			const wb = wbFile instanceof TFile ? await this.plugin.workbooks.get(wbFile).catch(() => null) : null;
			for (const { link } of items) {
				const row = group.createDiv({ cls: "ingot-lc-item" });
				row.createSpan({ cls: "ingot-lc-ref", text: `${link.sheet}!${link.ref}` });
				const sheet = wb ? findSheet(wb, link.sheet) : undefined;
				const label = sheet ? labelText(cellLabels(sheet, link.ref)) : "";
				const cellText = sheet?.cells.get(link.ref)?.text;
				if (label) row.createSpan({ cls: "ingot-lc-label", text: label });
				if (cellText) row.createDiv({ cls: "ingot-lc-text", text: cellText });
				row.onclick = (evt) => {
					void this.app.workspace.openLinkText(`${path}#${cellSubpath(link.sheet, link.ref)}`, file.path, evt.ctrlKey || evt.metaKey);
				};
			}
		}
	}
}
