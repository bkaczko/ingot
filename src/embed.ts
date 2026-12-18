import { Component, Events, TFile } from "obsidian";
import { cellSubpath, findSheet, indexToCol, parseTarget } from "./xlsx";
import { renderLinks } from "./cell-links";
import type IngotPlugin from "./main";
import { UNLOCKED } from "./files";

/** Embeds without a range show the top-left of the first sheet, so a big workbook doesn't flood the note. */
const DEFAULT_ROWS = 20;
const DEFAULT_COLS = 10;
/** Upper bound for an explicit range. */
const MAX_CELLS = 5000;

export interface EmbedContext {
	containerEl: HTMLElement;
	sourcePath?: string;
}

/**
 * `![[Budget.xlsx#Budget!A1:F11]]` in a note: the range as a table that updates when the file changes. A single cell
 * shows just its value; no subpath shows the start of the first sheet.
 */
export class XlsxEmbed extends Component {
	private el: HTMLElement;

	constructor(private plugin: IngotPlugin, private ctx: EmbedContext, private file: TFile, private subpath: string) {
		super();
		this.el = ctx.containerEl.createDiv({ cls: "ingot-embed" });
	}

	onload(): void {
		this.registerEvent(this.plugin.app.vault.on("modify", (f) => {
			if (f.path === this.file.path) void this.loadFile();
		}));
		this.registerEvent((this.plugin.app.workspace as Events).on(UNLOCKED, (f: unknown) => {
			if (f === this.file) void this.loadFile();
		}));
	}

	async loadFile(): Promise<void> {
		const el = this.el;
		const sourcePath = this.ctx.sourcePath ?? "";
		const spec = decodeSubpath(this.subpath);
		const target = spec ? parseTarget(spec) : null;
		const fail = (msg: string) => {
			el.empty();
			el.removeClass("ingot-cell");
			el.createDiv({ cls: "ingot-error", text: `⚠ ${this.file.name}${this.subpath}: ${msg}` });
		};
		if (spec && !target) return fail("write the range as Sheet!A1:D10");
		let wb;
		try {
			wb = await this.plugin.workbooks.get(this.file);
		} catch (e) {
			return fail((e as Error).message);
		}
		const sheet = findSheet(wb, target?.sheet);
		if (!sheet) return fail(target?.sheet ? `no sheet named "${target.sheet}"` : "this workbook has no worksheets");

		const start = target?.start ?? { row: 1, col: 1 };
		let end = target?.end ?? { row: Math.min(sheet.rows, DEFAULT_ROWS), col: Math.min(sheet.cols, DEFAULT_COLS) };
		let cut = !target && (sheet.rows > DEFAULT_ROWS || sheet.cols > DEFAULT_COLS);
		const cols = end.col - start.col + 1;
		if ((end.row - start.row + 1) * cols > MAX_CELLS) {
			end = { row: start.row + Math.floor(MAX_CELLS / cols) - 1, col: end.col };
			cut = true;
		}

		el.empty();
		el.removeClass("ingot-cell");
		this.ctx.containerEl.removeClass("ingot-inline-embed");
		// A single cell reads like a value in the sentence, not a one-cell table.
		if (target && start.row === end.row && start.col === end.col) {
			const cell = sheet.cells.get(`${indexToCol(start.col)}${start.row}`);
			this.ctx.containerEl.addClass("ingot-inline-embed");
			el.addClass("ingot-cell");
			el.setText(cell?.value === null && cell.formula ? `=${cell.formula}` : cell?.text ?? "");
			el.setAttr("aria-label", `${this.file.basename} › ${sheet.name}!${indexToCol(start.col)}${start.row}`);
			el.onclick = (evt) => {
				evt.preventDefault();
				void this.plugin.app.workspace.openLinkText(`${this.file.path}#${cellSubpath(sheet.name, `${indexToCol(start.col)}${start.row}`)}`, sourcePath, evt.ctrlKey || evt.metaKey);
			};
			return;
		}
		const range = `${indexToCol(start.col)}${start.row}${end.row === start.row && end.col === start.col ? "" : `:${indexToCol(end.col)}${end.row}`}`;
		const title = el.createDiv({ cls: "ingot-embed-title" });
		title.setText(`${this.file.basename} › ${sheet.name}!${range}`);
		title.onclick = (evt) => {
			void this.plugin.app.workspace.openLinkText(`${this.file.path}#${cellSubpath(sheet.name, range)}`, sourcePath, evt.ctrlKey || evt.metaKey);
		};

		const table = el.createEl("table", { cls: "ingot-embed-table" });
		const body = table.createEl("tbody");
		for (let r = start.row; r <= end.row; r++) {
			const tr = body.createEl("tr");
			for (let c = start.col; c <= end.col; c++) {
				const cell = sheet.cells.get(`${indexToCol(c)}${r}`);
				const td = tr.createEl("td");
				if (!cell) continue;
				if (cell.value === null && cell.formula) {
					td.setText(`=${cell.formula}`);
					td.addClass("ingot-uncalculated");
				} else if (typeof cell.value === "string" && cell.value.includes("[[")) {
					renderLinks(this.plugin.app, td, cell.value, this.file.path, this, "ingot-embed");
				} else {
					td.setText(cell.text);
				}
				if (typeof cell.value === "number") td.addClass("ingot-num");
				if (cell.error) td.addClass("ingot-err");
			}
		}
		if (cut) el.createDiv({ cls: "ingot-truncated", text: `Showing ${end.row - start.row + 1} rows. Add a range to show a different part, e.g. #${cellSubpath(sheet.name, "A1:F30")}.` });
	}
}

function decodeSubpath(subpath: string): string {
	const raw = subpath.replace(/^#/, "");
	try {
		return decodeURIComponent(raw);
	} catch {
		return raw;
	}
}
