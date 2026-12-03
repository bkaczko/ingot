import { FileView, Notice, Platform, TFile, WorkspaceLeaf, setIcon } from "obsidian";
import { Cell, Sheet, Workbook, cellLabels, cellSubpath, findSheet, indexToCol, labelText, parseA1, parseTarget } from "./xlsx";
import { fromFileFormula } from "./calc";
import type IngotPlugin from "./main";
import { renderLinks } from "./cell-links";
import { offerGraphAttachments } from "./graph-prompt";

export const VIEW_TYPE_XLSX = "ingot-xlsx";

/** Rendering more cells than this makes the view slow; the rest are cut off with a note. */
const MAX_ROWS = 2000;
const MAX_COLS = 200;

export class XlsxView extends FileView {
	private workbook: Workbook | null = null;
	private sheetIndex = 0;
	private highlight: string | null = null;
	private gridEl: HTMLElement | null = null;
	private infoEl: HTMLElement | null = null;
	/** The cell being typed into, if any. */
	private editing: { ref: string; input: HTMLInputElement; original: string } | null = null;
	/** Put keyboard focus back on the grid after the next render (after a save re-renders it). */
	private refocus = false;
	/** Notes pointing at cells of the sheet on screen, keyed by cell reference. */
	private marks = new Map<string, string[]>();

	constructor(leaf: WorkspaceLeaf, private plugin: IngotPlugin) {
		super(leaf);
	}

	getViewType(): string {
		return VIEW_TYPE_XLSX;
	}

	getDisplayText(): string {
		return this.file?.basename ?? "Spreadsheet";
	}

	getIcon(): string {
		return "sheet";
	}

	canAcceptExtension(extension: string): boolean {
		return extension === "xlsx";
	}

	async onOpen(): Promise<void> {
		this.addAction("waypoints", "Show formula graph", () => {
			if (this.file) void this.plugin.showGraph(this.file);
		});
		this.registerEvent(this.app.vault.on("modify", (f) => {
			if (this.file && f.path === this.file.path) void this.reload(this.file);
		}));
	}

	async onLoadFile(file: TFile): Promise<void> {
		await this.reload(file);
		void offerGraphAttachments(this.plugin);
	}

	async onUnloadFile(): Promise<void> {
		this.workbook = null;
		this.sheetIndex = 0;
		this.highlight = null;
		this.contentEl.empty();
	}

	/** Opening a link like [[budget.xlsx#Budget!B4]] passes "#Budget!B4" here. */
	setEphemeralState(state: unknown): void {
		super.setEphemeralState(state);
		const subpath = (state as { subpath?: string } | null)?.subpath;
		if (!subpath) return;
		const raw = subpath.replace(/^#/, "");
		let ref = raw;
		try {
			ref = decodeURIComponent(raw);
		} catch {
			// A literal "%" in a sheet name ("Q1 50%") isn't valid percent-encoding; use it as written.
		}
		this.goTo(ref);
	}

	private async reload(file: TFile): Promise<void> {
		try {
			const wb = await this.plugin.workbooks.get(file);
			// Another file may have been opened in this tab while that one was being read.
			if (this.file !== file) return;
			this.workbook = wb;
			this.sheetIndex = Math.min(this.sheetIndex, Math.max(0, this.workbook.sheets.length - 1));
			// The file changed while a cell is being typed in (a sync, or another app): redrawing now would throw the
			// typing away. Finishing the edit redraws with the new contents.
			if (this.editing) return;
			this.render();
		} catch (e) {
			if (this.file !== file) return;
			this.workbook = null;
			this.contentEl.empty();
			this.contentEl.createDiv({ cls: "ingot-error", text: `Couldn't read ${file.name}: ${(e as Error).message}` });
		}
	}

	private goTo(ref: string): void {
		if (!this.workbook) return;
		const target = parseTarget(ref);
		if (!target) return;
		const sheet = findSheet(this.workbook, target.sheet);
		if (!sheet) {
			new Notice(`No sheet named "${target.sheet}" in ${this.file?.name}`);
			return;
		}
		this.sheetIndex = this.workbook.sheets.indexOf(sheet);
		this.highlight = `${indexToCol(target.start.col)}${target.start.row}`;
		this.render();
		this.gridEl?.querySelector<HTMLElement>(`[data-ref="${this.highlight}"]`)?.scrollIntoView({ block: "center", inline: "center" });
	}

	private render(): void {
		const wb = this.workbook;
		this.contentEl.empty();
		this.contentEl.addClass("ingot-view");
		if (!wb) return;
		const sheet = wb.sheets[this.sheetIndex];
		if (!sheet) {
			this.contentEl.createDiv({ cls: "ingot-empty", text: "This workbook has no worksheets." });
			return;
		}

		const bar = this.contentEl.createDiv({ cls: "ingot-bar" });
		const info = bar.createDiv({ cls: "ingot-cellinfo" });
		info.setText(Platform.isMobile ? "Tap a cell to select it, tap again to edit" : "Select a cell to edit it or copy its link");
		this.infoEl = info;
		this.editing = null;

		this.gridEl = this.contentEl.createDiv({ cls: "ingot-grid-wrap", attr: { tabindex: "0" } });
		this.gridEl.addEventListener("keydown", (evt) => this.onKey(evt, sheet));
		this.renderGrid(sheet, info);
		this.applyMarks();
		const selected = this.highlight ? this.cellEl(this.highlight) : null;
		if (this.highlight && selected) this.select(sheet, this.highlight, selected, info);
		if (this.refocus) {
			this.refocus = false;
			this.gridEl.focus({ preventScroll: true });
		}

		const tabs = this.contentEl.createDiv({ cls: "ingot-tabs" });
		wb.sheets.forEach((s, i) => {
			const tab = tabs.createEl("button", { cls: "ingot-tab", text: s.name });
			if (i === this.sheetIndex) tab.addClass("is-active");
			tab.onclick = () => {
				this.sheetIndex = i;
				this.highlight = null;
				this.render();
			};
		});
	}

	private renderGrid(sheet: Sheet, info: HTMLElement): void {
		// A margin of empty cells past the data, to type into.
		const rows = Math.min(Math.max(sheet.rows + 20, 40), MAX_ROWS);
		const cols = Math.min(Math.max(sheet.cols + 4, 12), MAX_COLS);
		const table = this.gridEl!.createEl("table", { cls: "ingot-grid" });
		const head = table.createEl("thead").createEl("tr");
		head.createEl("th", { cls: "ingot-corner" });
		for (let c = 1; c <= cols; c++) head.createEl("th", { text: indexToCol(c) });

		const body = table.createEl("tbody");
		for (let r = 1; r <= rows; r++) {
			const tr = body.createEl("tr");
			tr.createEl("th", { text: String(r) });
			for (let c = 1; c <= cols; c++) {
				const ref = `${indexToCol(c)}${r}`;
				const cell = sheet.cells.get(ref);
				const td = tr.createEl("td", { attr: { "data-ref": ref } });
				if (cell) {
					if (cell.value === null && cell.formula) {
						td.setText(`=${cell.formula}`);
						td.addClass("ingot-uncalculated");
						td.setAttr("title", "Not calculated yet: open and save this file in Excel to see its value");
					} else if (typeof cell.value === "string" && cell.value.includes("[[")) {
						renderLinks(this.app, td, cell.value, this.file?.path ?? "", this, VIEW_TYPE_XLSX);
					} else {
						td.setText(cell.text);
					}
					if (typeof cell.value === "number") td.addClass("ingot-num");
					if (cell.error) td.addClass("ingot-err");
				}
				if (ref === this.highlight) td.addClass("is-highlighted");
				td.onclick = () => {
					// Phones have no keyboard to type into a selected cell, so a second tap edits it.
					if (Platform.isMobile && this.highlight === ref && !this.editing) this.startEdit(sheet, ref);
					else this.select(sheet, ref, td, info);
				};
				td.ondblclick = () => this.startEdit(sheet, ref);
			}
		}
		if (sheet.rows + 20 > MAX_ROWS || sheet.cols + 4 > MAX_COLS) {
			this.gridEl!.createDiv({ cls: "ingot-truncated", text: `Showing the first ${rows} rows and ${cols} columns.` });
		}
	}

	/** Marks cells that notes point at; called again whenever a note's links change. */
	applyMarks(): void {
		const wb = this.workbook;
		const sheet = wb?.sheets[this.sheetIndex];
		if (!wb || !sheet || !this.file || !this.gridEl) return;
		this.marks = this.plugin.noteRefs.refsFor(this.file.path, sheet.name, wb.sheets[0]?.name ?? "");
		this.gridEl.querySelectorAll(".ingot-has-notes").forEach((el) => {
			el.removeClass("ingot-has-notes");
			el.removeAttribute("aria-label");
		});
		for (const [ref, notes] of this.marks) {
			const td = this.gridEl.querySelector<HTMLElement>(`[data-ref="${ref}"]`);
			if (!td) continue;
			td.addClass("ingot-has-notes");
			td.setAttr("aria-label", `Mentioned in ${notes.map((n) => n.replace(/^.*\//, "").replace(/\.md$/, "")).join(", ")}`);
		}
	}

	private cellEl(ref: string): HTMLElement | null {
		return this.gridEl?.querySelector<HTMLElement>(`td[data-ref="${ref}"]`) ?? null;
	}

	private onKey(evt: KeyboardEvent, sheet: Sheet): void {
		if (this.editing || !this.file) return;
		const mod = evt.metaKey || evt.ctrlKey;
		if (mod && evt.key.toLowerCase() === "z") {
			evt.preventDefault();
			this.refocus = true;
			void this.plugin.editor.undo(this.file).then((done) => {
				if (!done) new Notice("Nothing to undo.");
			});
			return;
		}
		if (!this.highlight) return;
		const moves: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1], Tab: [0, evt.shiftKey ? -1 : 1] };
		const move = moves[evt.key];
		if (move) {
			evt.preventDefault();
			this.move(sheet, move[0], move[1]);
		} else if (evt.key === "Enter" || evt.key === "F2") {
			evt.preventDefault();
			this.startEdit(sheet, this.highlight);
		} else if (evt.key === "Backspace" || evt.key === "Delete") {
			evt.preventDefault();
			this.save(sheet, this.highlight, "");
		} else if (evt.key.length === 1 && !mod && !evt.altKey) {
			// Typing on a selected cell replaces its content, as in Excel.
			evt.preventDefault();
			this.startEdit(sheet, this.highlight, evt.key);
		}
	}

	private move(sheet: Sheet, dRow: number, dCol: number): void {
		const p = this.highlight ? parseA1(this.highlight) : null;
		if (!p) return;
		const ref = `${indexToCol(Math.max(1, p.col + dCol))}${Math.max(1, p.row + dRow)}`;
		const td = this.cellEl(ref);
		if (!td || !this.infoEl) return;
		this.select(sheet, ref, td, this.infoEl);
		td.scrollIntoView({ block: "nearest", inline: "nearest" });
	}

	/** Turns a cell into a text box. `initial` replaces the content (typing on a cell); otherwise it's kept for editing. */
	private startEdit(sheet: Sheet, ref: string, initial?: string): void {
		const td = this.cellEl(ref);
		if (!td || !this.infoEl) return;
		if (this.highlight !== ref) this.select(sheet, ref, td, this.infoEl);
		const original = editText(sheet.cells.get(ref));
		const input = createEl("input", { cls: "ingot-input", attr: { type: "text", spellcheck: "false" } });
		input.value = initial ?? original;
		td.empty();
		td.addClass("is-editing");
		td.appendChild(input);
		this.editing = { ref, input, original };
		this.contentEl.addClass("ingot-is-editing");
		input.focus();
		input.setSelectionRange(input.value.length, input.value.length);
		// On phones the keyboard takes half the screen; once it's up, bring the cell being edited back into view.
		const reveal = () => td.scrollIntoView({ block: "center", inline: "nearest" });
		const viewport = window.visualViewport;
		if (Platform.isMobile) {
			viewport?.addEventListener("resize", reveal, { once: true });
			window.setTimeout(reveal, 400);
		}

		const finish = (save: boolean, dRow = 0, dCol = 0) => {
			if (this.editing?.input !== input) return;
			this.editing = null;
			this.contentEl.removeClass("ingot-is-editing");
			viewport?.removeEventListener("resize", reveal);
			td.removeClass("is-editing");
			if (save && input.value !== original) {
				td.setText(input.value); // shown until the saved file re-renders the grid
				this.save(sheet, ref, input.value);
			} else {
				this.render();
			}
			this.gridEl?.focus({ preventScroll: true });
			if (dRow || dCol) this.move(sheet, dRow, dCol);
		};
		input.addEventListener("keydown", (evt) => {
			evt.stopPropagation();
			if (evt.key === "Enter") {
				evt.preventDefault();
				finish(true, evt.shiftKey ? -1 : 1, 0);
			} else if (evt.key === "Tab") {
				evt.preventDefault();
				finish(true, 0, evt.shiftKey ? -1 : 1);
			} else if (evt.key === "Escape") {
				evt.preventDefault();
				finish(false);
			}
		});
		input.addEventListener("blur", () => finish(true));
	}

	private save(sheet: Sheet, ref: string, input: string): void {
		if (!this.file) return;
		this.refocus = true;
		this.plugin.editor.edit(this.file, sheet.name, ref, input).catch((e: Error) => {
			new Notice(`Couldn't save ${sheet.name}!${ref}: ${e.message}`);
			this.render();
		});
	}

	private select(sheet: Sheet, ref: string, td: HTMLElement, info: HTMLElement): void {
		this.gridEl?.querySelectorAll(".is-highlighted").forEach((el) => el.removeClass("is-highlighted"));
		td.addClass("is-highlighted");
		this.highlight = ref;
		const cell = sheet.cells.get(ref);
		const link = this.linkFor(sheet, ref);
		info.empty();
		info.createSpan({ cls: "ingot-ref", text: `${sheet.name}!${ref}` });
		const label = labelText(cellLabels(sheet, ref));
		if (label) info.createSpan({ cls: "ingot-label", text: label });
		if (cell?.formula) info.createSpan({ cls: "ingot-formula", text: `=${cell.formula}` });
		const copy = info.createEl("button", { cls: "ingot-copy clickable-icon", attr: { "aria-label": "Copy link to this cell" } });
		setIcon(copy, "link");
		copy.onclick = async () => {
			await navigator.clipboard.writeText(link);
			new Notice(`Copied ${link}`);
		};
		if (cell) {
			const trace = info.createEl("button", { cls: "ingot-trace clickable-icon", attr: { "aria-label": "Trace what feeds this cell and what it feeds" } });
			setIcon(trace, "waypoints");
			trace.onclick = () => {
				if (this.file) void this.plugin.showGraph(this.file, { sheet: sheet.name, ref });
			};
		}
		const notes = this.marks.get(ref);
		if (notes?.length) {
			const wrap = info.createSpan({ cls: "ingot-mentions", text: "Mentioned in " });
			notes.forEach((path, i) => {
				if (i) wrap.appendText(", ");
				const a = wrap.createEl("a", { cls: "internal-link", text: path.replace(/^.*\//, "").replace(/\.md$/, ""), attr: { "data-href": path, href: path } });
				a.onclick = (evt) => {
					evt.preventDefault();
					void this.app.workspace.openLinkText(path, this.file?.path ?? "", evt.ctrlKey || evt.metaKey);
				};
			});
		}
	}

	/** The selected cell, for "Trace selected cell". */
	selectedCell(): { sheet: string; ref: string } | null {
		const sheet = this.workbook?.sheets[this.sheetIndex];
		return sheet && this.highlight ? { sheet: sheet.name, ref: this.highlight } : null;
	}

	private linkFor(sheet: Sheet, ref: string): string {
		return `[[${this.file?.path ?? ""}#${cellSubpath(sheet.name, ref)}]]`;
	}
}

/** What a cell looks like in its text box: the formula if it has one, otherwise its value as typed. */
function editText(cell: Cell | undefined): string {
	if (!cell) return "";
	if (cell.formula) return `=${fromFileFormula(cell.formula)}`;
	if (typeof cell.value === "boolean") return cell.value ? "TRUE" : "FALSE";
	if (typeof cell.value === "number") {
		// Dates and times are numbers underneath; editing them as shown ("2026-03-31") is friendlier than 46112.
		return /[/:]|\d-\d|[A-Za-z]/.test(cell.text) && !/[$€£%]/.test(cell.text) ? cell.text : String(cell.value);
	}
	return cell.value ?? "";
}
