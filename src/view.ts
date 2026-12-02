import { FileView, Notice, TFile, WorkspaceLeaf, setIcon } from "obsidian";
import { Sheet, Workbook, cellLabels, cellSubpath, findSheet, indexToCol, labelText, linksInText, parseTarget } from "./xlsx";
import type IngotPlugin from "./main";

export const VIEW_TYPE_XLSX = "ingot-xlsx";

/** Rendering more cells than this makes the view slow; the rest are cut off with a note. */
const MAX_ROWS = 2000;
const MAX_COLS = 200;

export class XlsxView extends FileView {
	private workbook: Workbook | null = null;
	private sheetIndex = 0;
	private highlight: string | null = null;
	private gridEl: HTMLElement | null = null;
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
		this.registerEvent(this.app.vault.on("modify", (f) => {
			if (this.file && f.path === this.file.path) void this.reload(this.file);
		}));
	}

	async onLoadFile(file: TFile): Promise<void> {
		await this.reload(file);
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
		info.setText("Select a cell to copy its link");

		this.gridEl = this.contentEl.createDiv({ cls: "ingot-grid-wrap" });
		this.renderGrid(sheet, info);
		this.applyMarks();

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
		const rows = Math.min(Math.max(sheet.rows, 1), MAX_ROWS);
		const cols = Math.min(Math.max(sheet.cols, 1), MAX_COLS);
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
						this.renderLinks(td, cell.value);
					} else {
						td.setText(cell.text);
					}
					if (typeof cell.value === "number") td.addClass("ingot-num");
					if (cell.error) td.addClass("ingot-err");
				}
				if (ref === this.highlight) td.addClass("is-highlighted");
				td.onclick = () => this.select(sheet, ref, td, info);
			}
		}
		if (sheet.rows > MAX_ROWS || sheet.cols > MAX_COLS) {
			this.gridEl!.createDiv({ cls: "ingot-truncated", text: `Showing the first ${rows} rows and ${cols} columns.` });
		}
	}

	/** Shows [[links]] in a text cell as clickable internal links, like in a note. */
	private renderLinks(td: HTMLElement, text: string): void {
		let pos = 0;
		for (const l of linksInText(text)) {
			if (l.index > pos) td.appendText(text.slice(pos, l.index));
			const target = l.path + (l.subpath ?? "");
			const exists = !!this.app.metadataCache.getFirstLinkpathDest(l.path, this.file?.path ?? "");
			const a = td.createEl("a", { cls: "internal-link", text: l.alias ?? target, attr: { "data-href": target, href: target } });
			if (!exists) a.addClass("is-unresolved");
			a.onclick = (evt) => {
				evt.preventDefault();
				evt.stopPropagation();
				void this.app.workspace.openLinkText(target, this.file?.path ?? "", evt.ctrlKey || evt.metaKey);
			};
			a.onmouseover = (evt) => {
				this.app.workspace.trigger("hover-link", { event: evt, source: VIEW_TYPE_XLSX, hoverParent: this, targetEl: a, linktext: target, sourcePath: this.file?.path ?? "" });
			};
			pos = l.index + l.length;
		}
		if (pos < text.length) td.appendText(text.slice(pos));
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

	private linkFor(sheet: Sheet, ref: string): string {
		return `[[${this.file?.path ?? ""}#${cellSubpath(sheet.name, ref)}]]`;
	}
}
