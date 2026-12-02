import { MarkdownPostProcessorContext, MarkdownRenderChild, TFile } from "obsidian";
import { cellLabels, cellSubpath, findSheet, indexToCol, labelText, parseTarget } from "./xlsx";
import type IngotPlugin from "./main";

export const CELL_PREFIX = "cell:";

/**
 * Fills `el` with the value of `spec` ("Budget.xlsx#Budget!B4"), or a warning if it can't be read. `isCurrent` lets a
 * caller drop the result when a newer update has started meanwhile. Returns the workbook it resolved to.
 */
export async function fillCell(plugin: IngotPlugin, el: HTMLElement, spec: string, sourcePath: string, isCurrent: () => boolean): Promise<TFile | null> {
	const hash = spec.indexOf("#");
	const path = (hash >= 0 ? spec.slice(0, hash) : spec).trim();
	const target = parseTarget(hash >= 0 ? spec.slice(hash + 1) : "");
	const file = plugin.app.metadataCache.getFirstLinkpathDest(path, sourcePath);
	const fail = (msg: string) => {
		if (!isCurrent()) return file;
		el.addClass("is-error");
		el.setText(`⚠ ${spec}`);
		el.setAttr("aria-label", msg);
		return file;
	};
	if (!file) return fail(`No spreadsheet found at "${path}"`);
	if (!target) return fail("Write it as `cell: file.xlsx#Sheet!B4`");
	try {
		const wb = await plugin.workbooks.get(file);
		const sheet = findSheet(wb, target.sheet);
		if (!sheet) return fail(`No sheet named "${target.sheet}"`);
		const ref = `${indexToCol(target.start.col)}${target.start.row}`;
		const cell = sheet.cells.get(ref);
		if (!isCurrent()) return file;
		if (cell && cell.value === null && cell.formula) return fail("This formula hasn't been calculated yet: open and save the file in Excel");
		el.removeClass("is-error");
		el.setText(cell?.text ?? "");
		const label = labelText(cellLabels(sheet, ref));
		el.setAttr("aria-label", `${label ? `${label}\n` : ""}${file.name} › ${sheet.name}!${ref}${cell?.formula ? `  =${cell.formula}` : ""}`);
		el.onclick = (evt) => {
			evt.preventDefault();
			evt.stopPropagation();
			void plugin.app.workspace.openLinkText(`${file.path}#${cellSubpath(sheet.name, ref)}`, sourcePath, evt.ctrlKey || evt.metaKey);
		};
	} catch (e) {
		fail((e as Error).message);
	}
	return file;
}

/** A `cell:` value in Reading view. */
export class LiveCell extends MarkdownRenderChild {
	file: TFile | null = null;
	/** Updates can overlap when the file changes quickly; only the latest one may write. */
	private generation = 0;

	constructor(private plugin: IngotPlugin, codeEl: HTMLElement, private spec: string, private ctx: MarkdownPostProcessorContext) {
		const span = createSpan({ cls: "ingot-cell" });
		codeEl.replaceWith(span);
		super(span);
	}

	onload(): void {
		this.plugin.track(this, true);
		void this.update();
	}

	onunload(): void {
		this.plugin.track(this, false);
	}

	async update(): Promise<void> {
		const gen = ++this.generation;
		this.file = await this.plugin.fillCell(this.containerEl, this.spec, this.ctx.sourcePath, () => gen === this.generation);
	}
}
