import { FileView, Menu, Notice, Platform, Scope, TFile, WorkspaceLeaf, setIcon } from "obsidian";
import { Cell, Sheet, Workbook, cellLabels, cellSubpath, findSheet, indexToCol, labelText, parseA1, parseTarget } from "./xlsx";
import { fromFileFormula } from "./calc";
import { parseTsv, toHtml, toTsv } from "./clipboard";
import type { CellInput } from "./editing";
import { Shift, moveFormula } from "./refs";
import { StructureError, setFrozen, shiftStructure } from "./structure";
import { FindBar, Match, replaceAll } from "./find";
import type IngotPlugin from "./main";
import { renderLinks } from "./cell-links";
import { offerGraphAttachments } from "./graph-prompt";

export const VIEW_TYPE_XLSX = "ingot-xlsx";

/** Rendering more columns than this makes the view slow; the rest are cut off with a note. */
const MAX_COLS = 200;
/** Excel's last row. */
const MAX_ROWS = 1_048_576;
/** Sheets longer than this draw only the rows in view, and redraw them as the grid scrolls. */
const WINDOW_AT = 1000;
/** Rows drawn above and below the ones in view, so a fast scroll doesn't show blank space. */
const OVERSCAN = 30;

interface Rect {
	r1: number;
	c1: number;
	r2: number;
	c2: number;
}

interface RowWindow {
	sheet: Sheet;
	info: HTMLElement;
	rows: number;
	cols: number;
	body: HTMLElement;
	top: HTMLElement;
	bottom: HTMLElement;
	rowH: number;
	headH: number;
	measured: boolean;
	first: number;
	last: number;
}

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
	/** On long sheets, which rows are drawn. */
	private window: RowWindow | null = null;
	/** The far corner of the selected range; the near corner is `highlight`, the active cell. Null for one cell. */
	private extent: string | null = null;
	/** Cells painted as part of the range, to unpaint quickly. */
	private painted: HTMLElement[] = [];
	/** A mouse drag selecting a range is under way. */
	private dragging = false;
	/** Rows and columns in the grid, including the empty margin. */
	private size = { rows: 0, cols: 0 };
	/** Frozen rows and columns of the sheet on screen, and where each frozen column is pinned from the left. */
	private frozen = { rows: 0, cols: 0 };
	private frozenLefts: number[] = [];
	/** The find bar, while open; its query survives redraws. */
	private find: FindBar | null = null;
	private findQuery: string | null = null;
	/** Matches of the open find on the sheet on screen. */
	private matched = new Set<string>();
	/** What Ingot last copied, so pasting it back keeps formulas (moved along) rather than their shown values. */
	private clip: { text: string; file: string; sheet: string; r1: number; c1: number; inputs: string[][]; styles: number[][]; cut: boolean } | null = null;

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

	onResize(): void {
		this.pinFrozen();
	}

	/** The sheet on screen, for keys handled through the view's scope. */
	private currentSheet(): Sheet | null {
		return this.workbook?.sheets[this.sheetIndex] ?? null;
	}

	/** Keys that Obsidian would otherwise take for itself (Mod+D deletes a paragraph), while the grid has focus. */
	private registerKeys(): void {
		this.scope = new Scope(this.app.scope);
		const onGrid = (run: (sheet: Sheet) => void) => (): boolean => {
			const sheet = this.currentSheet();
			if (!sheet || this.editing || !this.gridEl?.contains(this.containerEl.doc.activeElement)) return true;
			run(sheet);
			return false;
		};
		this.scope.register(["Mod"], "d", onGrid((sheet) => this.fillSelection(sheet, true)));
		this.scope.register(["Mod"], "r", onGrid((sheet) => this.fillSelection(sheet, false)));
		this.scope.register(["Mod"], "f", () => {
			this.openFind();
			return false;
		});
		this.scope.register(["Mod"], "a", onGrid((sheet) => this.selectRect(sheet, { r1: 1, c1: 1, r2: this.size.rows, c2: this.size.cols })));
	}

	async onOpen(): Promise<void> {
		this.registerKeys();
		this.addAction("search", "Find and replace", () => this.openFind());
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

	async onUnloadFile(file: TFile): Promise<void> {
		// The recalculation worker holds the whole workbook; stop it once no other tab shows the file. Undo steps stay.
		const elsewhere = this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX).some((l) => l.view !== this && (l.view as XlsxView).file?.path === file.path);
		if (!elsewhere) this.plugin.editor.forget(file.path);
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
			if (!this.patch()) this.render();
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
		this.reveal(target.start.row, "center");
		const td = this.cellEl(this.highlight);
		if (td && this.infoEl) this.select(sheet, this.highlight, td, this.infoEl);
		td?.scrollIntoView({ block: "center", inline: "center" });
	}

	/**
	 * After a save (or any change that keeps the sheet's shape), updates the cells on screen instead of drawing the grid
	 * again: redrawing after every edit costs phones enough memory to get the page killed. False when a full draw is needed.
	 */
	private patch(): boolean {
		const wb = this.workbook, sheet = wb?.sheets[this.sheetIndex], grid = this.gridEl, info = this.infoEl;
		if (!wb || !sheet || !grid?.isConnected || !info) return false;
		const rows = Math.min(Math.max(sheet.rows + 20, 40), MAX_ROWS), cols = Math.min(Math.max(sheet.cols + 4, 12), MAX_COLS);
		if (rows !== this.size.rows || cols !== this.size.cols) return false;
		const frozen = { rows: Math.min(sheet.frozen?.rows ?? 0, rows - 1, 50), cols: Math.min(sheet.frozen?.cols ?? 0, cols - 1, 20) };
		if (frozen.rows !== this.frozen.rows || frozen.cols !== this.frozen.cols) return false;
		const tabs = Array.from(this.contentEl.querySelectorAll<HTMLElement>(".ingot-tab")).map((t) => t.textContent);
		if (tabs.length !== wb.sheets.length || wb.sheets.some((s, i) => s.name !== tabs[i])) return false;
		grid.querySelectorAll<HTMLElement>("td[data-ref]").forEach((td) => this.paintCell(td, sheet.cells.get(td.dataset.ref!)));
		if (this.window) this.window.sheet = sheet;
		this.applyMarks();
		this.find?.refresh();
		const selected = this.highlight ? this.cellEl(this.highlight) : null;
		if (this.highlight && selected) this.select(sheet, this.highlight, selected, info, true);
		if (this.refocus) {
			this.refocus = false;
			grid.focus({ preventScroll: true });
		}
		return true;
	}

	private render(): void {
		const wb = this.workbook;
		// Redrawing after a save shouldn't jump back to the top of the sheet.
		const scroll = this.gridEl?.isConnected ? { top: this.gridEl.scrollTop, left: this.gridEl.scrollLeft, sheet: this.sheetIndex } : null;
		this.window = null;
		// The grid's scroll box is kept across redraws: a new one costs the browser far more memory than the table in it,
		// and a phone redrawing after every edit runs out.
		const keep = this.gridEl;
		keep?.detach();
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
		const more = bar.createEl("button", { cls: "ingot-more clickable-icon", attr: { "aria-label": "Cell actions" } });
		setIcon(more, "more-horizontal");
		more.onclick = (evt) => this.openMenu(sheet, evt);
		info.setText(Platform.isMobile ? "Tap a cell to select it, tap again to edit" : "Select a cell to edit it or copy its link");
		this.infoEl = info;
		this.editing = null;

		const findFocused = !!this.find?.el.contains(this.containerEl.doc.activeElement);
		this.find = null;
		this.gridEl = keep ?? this.makeGridWrap();
		this.gridEl.empty();
		this.contentEl.appendChild(this.gridEl);
		if (this.findQuery !== null) {
			this.find = new FindBar(this.contentEl, this.gridEl, this.findHost(), this.findQuery, { sheet: this.sheetIndex, ref: this.highlight });
			if (findFocused) this.find.focus();
		}
		this.renderGrid(sheet, info);
		if (scroll && scroll.sheet === this.sheetIndex) {
			this.gridEl.scrollTop = scroll.top;
			this.gridEl.scrollLeft = scroll.left;
			this.fill();
		}
		this.applyMarks();
		this.find?.refresh();
		const selected = this.highlight ? this.cellEl(this.highlight) : null;
		if (this.highlight && selected) this.select(sheet, this.highlight, selected, info, true);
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
				this.extent = null;
				this.render();
			};
		});
	}

	/** The grid's scroll box, made once; its handlers act on the sheet shown at the time. */
	private makeGridWrap(): HTMLElement {
		const wrap = createDiv({ cls: "ingot-grid-wrap", attr: { tabindex: "0" } });
		const shown = () => this.workbook?.sheets[this.sheetIndex];
		wrap.addEventListener("keydown", (evt) => {
			const sheet = shown();
			if (sheet) this.onKey(evt, sheet);
		});
		wrap.addEventListener("copy", (evt) => {
			const sheet = shown();
			if (sheet) this.onCopy(evt, sheet, false);
		});
		wrap.addEventListener("cut", (evt) => {
			const sheet = shown();
			if (sheet) this.onCopy(evt, sheet, true);
		});
		wrap.addEventListener("paste", (evt) => {
			const sheet = shown();
			if (this.editing || !sheet) return;
			evt.preventDefault();
			void this.paste(sheet, evt.clipboardData?.getData("text/plain") ?? "");
		});
		wrap.addEventListener("scroll", () => {
			if (this.pending || !this.window) return;
			this.pending = true;
			window.requestAnimationFrame(() => {
				this.pending = false;
				this.fill();
			});
		}, { passive: true });
		this.registerDomEvent(window, "pointerup", () => { this.dragging = false; });
		return wrap;
	}

	private renderGrid(sheet: Sheet, info: HTMLElement): void {
		// A margin of empty cells past the data, to type into.
		const rows = Math.min(Math.max(sheet.rows + 20, 40), MAX_ROWS);
		const cols = Math.min(Math.max(sheet.cols + 4, 12), MAX_COLS);
		const windowed = rows > WINDOW_AT;
		const table = this.gridEl!.createEl("table", { cls: "ingot-grid" });
		if (windowed) {
			// Rows come and go as the grid scrolls, so columns get fixed widths instead of fitting the rows on screen.
			table.addClass("is-windowed");
			const widths = [Math.max(48, String(rows).length * 9 + 18), ...columnWidths(sheet, cols)];
			const group = table.createEl("colgroup");
			for (const w of widths) group.createEl("col", { attr: { style: `width: ${w}px` } });
			table.style.width = `${widths.reduce((a, b) => a + b, 0)}px`;
		}
		this.size = { rows, cols };
		this.frozen = { rows: Math.min(sheet.frozen?.rows ?? 0, rows - 1, 50), cols: Math.min(sheet.frozen?.cols ?? 0, cols - 1, 20) };
		this.frozenLefts = [];
		const thead = table.createEl("thead");
		const head = thead.createEl("tr");
		const corner = head.createEl("th", { cls: "ingot-corner", attr: { "aria-label": "Select all" } });
		corner.onclick = () => this.selectRect(this.live(sheet), { r1: 1, c1: 1, r2: rows, c2: cols });
		for (let c = 1; c <= cols; c++) {
			const th = head.createEl("th", { text: indexToCol(c) });
			th.onclick = (evt) => this.selectRect(this.live(sheet), { r1: 1, c1: c, r2: rows, c2: c }, evt.shiftKey);
			th.oncontextmenu = (evt) => {
				if (!this.covers({ r1: 1, c1: c, r2: rows, c2: c })) this.selectRect(this.live(sheet), { r1: 1, c1: c, r2: rows, c2: c });
				this.openMenu(this.live(sheet), evt);
			};
		}

		// Frozen rows stay at the top with the column letters.
		for (let r = 1; r <= this.frozen.rows; r++) {
			const tr = thead.appendChild(this.rowEl(sheet, info, r, cols));
			tr.addClass("ingot-frozen-row");
			if (r === this.frozen.rows) tr.addClass("is-last-frozen");
		}
		const body = table.createEl("tbody");
		if (!windowed) {
			for (let r = this.frozen.rows + 1; r <= rows; r++) body.appendChild(this.rowEl(sheet, info, r, cols));
		} else {
			const spacer = () => {
				const tr = body.createEl("tr", { cls: "ingot-spacer" });
				tr.createEl("td", { attr: { colspan: String(cols + 1) } });
				return tr;
			};
			const top = spacer(), bottom = spacer();
			const sample = this.rowEl(sheet, info, this.frozen.rows + 1, cols);
			body.insertBefore(sample, bottom);
			const rowH = sample.getBoundingClientRect().height;
			sample.remove();
			// A tab in the background hasn't been laid out; measure again once it has.
			this.window = { sheet, info, rows, cols, body, top, bottom, rowH: rowH || 24, headH: thead.getBoundingClientRect().height, first: 0, last: -1, measured: rowH > 0 };
			this.fill();
		}
		if (sheet.cols + 4 > MAX_COLS) {
			this.gridEl!.createDiv({ cls: "ingot-truncated", text: `Showing the first ${cols} columns.` });
		}
		this.pinFrozen();
	}

	/** Pins frozen rows below the column letters and frozen columns beside the row numbers, measured as laid out. */
	private pinFrozen(): void {
		const grid = this.gridEl, thead = grid?.querySelector("thead");
		if (!grid || !thead) return;
		let top = 0;
		for (const tr of Array.from(thead.children) as HTMLElement[]) {
			tr.style.setProperty("--ingot-top", `${top}px`);
			top += tr.getBoundingClientRect().height;
		}
		grid.style.setProperty("--ingot-head", `${top}px`);
		if (this.window && top) this.window.headH = top;
		const heads = thead.firstElementChild ? Array.from(thead.firstElementChild.children) as HTMLElement[] : [];
		let left = heads[0]?.getBoundingClientRect().width ?? 0;
		this.frozenLefts = [];
		for (let c = 1; c <= this.frozen.cols; c++) {
			this.frozenLefts[c] = left;
			left += heads[c]?.getBoundingClientRect().width ?? 0;
		}
		grid.style.setProperty("--ingot-side", `${this.frozen.cols ? left : heads[0]?.getBoundingClientRect().width ?? 0}px`);
		if (!this.frozen.cols) return;
		for (const tr of Array.from(grid.querySelectorAll("tr"))) this.pinColumns(tr);
	}

	/** Marks a row's frozen cells, so they stay put when the grid scrolls sideways. */
	private pinColumns(tr: Element): void {
		for (let c = 1; c <= this.frozen.cols; c++) {
			const cell = tr.children[c] as HTMLElement | undefined;
			const left = this.frozenLefts[c];
			if (!cell || left === undefined || cell.parentElement?.hasClass("ingot-spacer")) continue;
			cell.addClass("is-frozen-col");
			cell.toggleClass("is-last-frozen-col", c === this.frozen.cols);
			cell.style.setProperty("--ingot-left", `${left}px`);
		}
	}

	private pending = false;

	/** A cell's contents and the classes that come from them. */
	private paintCell(td: HTMLElement, cell: Cell | undefined): void {
		td.empty();
		td.removeClass("ingot-uncalculated", "ingot-num", "ingot-err");
		td.removeAttribute("title");
		if (!cell) return;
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

	/** The sheet on screen now: handlers made for an older copy of the workbook act on the current one. */
	private live(sheet: Sheet): Sheet {
		return this.workbook?.sheets[this.sheetIndex] ?? sheet;
	}

	private rowEl(sheet: Sheet, info: HTMLElement, r: number, cols: number): HTMLElement {
		const tr = createEl("tr");
		const rowHead = tr.createEl("th", { text: String(r) });
		rowHead.onclick = (evt) => this.selectRect(this.live(sheet), { r1: r, c1: 1, r2: r, c2: this.size.cols }, evt.shiftKey);
		rowHead.oncontextmenu = (evt) => {
			if (!this.covers({ r1: r, c1: 1, r2: r, c2: this.size.cols })) this.selectRect(this.live(sheet), { r1: r, c1: 1, r2: r, c2: this.size.cols });
			this.openMenu(this.live(sheet), evt);
		};
		const range = this.rangeRect();
		for (let c = 1; c <= cols; c++) {
			const ref = `${indexToCol(c)}${r}`;
			const cell = sheet.cells.get(ref);
			const td = tr.createEl("td", { attr: { "data-ref": ref } });
			this.paintCell(td, cell);
			if (ref === this.highlight) td.addClass("is-highlighted");
			if (this.matched.has(ref)) td.addClass("is-match");
			if (range && r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2) {
				td.addClass("is-in-range");
				this.painted.push(td);
			}
			td.addEventListener("pointerdown", (evt) => {
				// A mouse selects as the button goes down and drags out a range; a finger selects on tap, below.
				if (evt.pointerType !== "mouse" || evt.button !== 0 || this.editing?.ref === ref) return;
				if (evt.shiftKey && this.highlight) this.extendTo(this.live(sheet), ref);
				else {
					this.select(this.live(sheet), ref, td, info);
					this.dragging = true;
				}
			});
			td.addEventListener("pointerenter", () => {
				if (this.dragging) this.extendTo(this.live(sheet), ref);
			});
			td.onclick = (evt) => {
				// The mouse already selected as its button went down.
				if (evt.pointerType === "mouse") return;
				// Phones have no keyboard to type into a selected cell, so a second tap edits it.
				if (Platform.isMobile && this.highlight === ref && !this.extent && !this.editing) this.startEdit(this.live(sheet), ref);
				else this.select(this.live(sheet), ref, td, info);
			};
			td.oncontextmenu = (evt) => {
				const p = { r1: r, c1: c, r2: r, c2: c };
				if (!this.covers(p)) this.select(this.live(sheet), ref, td, info);
				this.openMenu(this.live(sheet), evt);
			};
			td.ondblclick = () => this.startEdit(this.live(sheet), ref);
		}
		if (this.frozenLefts.length) this.pinColumns(tr);
		return tr;
	}

	/** On a long sheet, draws the rows now in view (and a margin either side) and drops the rest. */
	private fill(): void {
		const w = this.window, grid = this.gridEl;
		// Dropping the row being typed into would lose the typing; it's redrawn when the edit ends.
		if (!w || !grid || this.editing) return;
		if (!w.measured && grid.clientHeight) {
			const row = w.top.nextElementSibling;
			const h = row && row !== w.bottom ? row.getBoundingClientRect().height : 0;
			if (h) Object.assign(w, { rowH: h, headH: (grid.querySelector("thead") as HTMLElement).getBoundingClientRect().height, measured: true, first: 0 });
		}
		// The body starts right after the frozen rows, which (with the column letters) cover its top as it scrolls.
		const base = this.frozen.rows;
		const firstInView = base + Math.floor(Math.max(0, grid.scrollTop) / w.rowH) + 1;
		const inView = Math.ceil((grid.clientHeight || 800) / w.rowH);
		const first = Math.max(base + 1, firstInView - OVERSCAN), last = Math.min(w.rows, firstInView + inView + OVERSCAN);
		if (first === w.first && last === w.last) return;
		// Only touch rows at the edges: taking every row out and putting it back costs a full relayout each time,
		// which on phones takes long enough, and memory enough, to get the page killed.
		if (last < w.first || first > w.last) {
			while (w.top.nextElementSibling !== w.bottom) w.top.nextElementSibling!.remove();
			const rows = createFragment();
			for (let r = first; r <= last; r++) rows.appendChild(this.rowEl(w.sheet, w.info, r, w.cols));
			w.body.insertBefore(rows, w.bottom);
		} else {
			for (let r = w.first; r < first; r++) w.top.nextElementSibling!.remove();
			for (let r = w.last; r > last; r--) w.bottom.previousElementSibling!.remove();
			const above = createFragment();
			for (let r = first; r < w.first; r++) above.appendChild(this.rowEl(w.sheet, w.info, r, w.cols));
			w.top.after(above);
			const below = createFragment();
			for (let r = w.last + 1; r <= last; r++) below.appendChild(this.rowEl(w.sheet, w.info, r, w.cols));
			w.body.insertBefore(below, w.bottom);
		}
		w.first = first;
		w.last = last;
		(w.top.firstElementChild as HTMLElement).style.height = `${(first - base - 1) * w.rowH}px`;
		(w.bottom.firstElementChild as HTMLElement).style.height = `${(w.rows - last) * w.rowH}px`;
		w.top.toggleClass("is-empty", first === base + 1);
		w.bottom.toggleClass("is-empty", last === w.rows);
		this.paintMarks();
		this.paintRange();
	}

	/** Scrolls a long sheet so a row is drawn, before looking for its cells. */
	private reveal(row: number, block: "center" | "nearest" = "nearest"): void {
		const w = this.window, grid = this.gridEl;
		if (!w || !grid || row <= this.frozen.rows) return;
		const y = w.headH + (row - this.frozen.rows - 1) * w.rowH;
		if (block === "center") grid.scrollTop = Math.max(0, y - grid.clientHeight / 2);
		else if (y < grid.scrollTop + w.headH) grid.scrollTop = y - w.headH;
		else if (y + w.rowH > grid.scrollTop + grid.clientHeight) grid.scrollTop = y + w.rowH - grid.clientHeight;
		this.fill();
	}

	/** Marks cells that notes point at; called again whenever a note's links change. */
	applyMarks(): void {
		const wb = this.workbook;
		const sheet = wb?.sheets[this.sheetIndex];
		if (!wb || !sheet || !this.file || !this.gridEl) return;
		this.marks = this.plugin.noteRefs.refsFor(this.file.path, sheet.name, wb.sheets[0]?.name ?? "");
		this.paintMarks();
	}

	private paintMarks(): void {
		if (!this.gridEl) return;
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
		// Already handled through the view's scope.
		if (evt.defaultPrevented || this.editing || !this.file) return;
		const mod = evt.metaKey || evt.ctrlKey;
		const key = evt.key.toLowerCase();
		if (mod && (key === "z" || key === "y")) {
			evt.preventDefault();
			this.refocus = true;
			const redo = key === "y" || evt.shiftKey;
			void (redo ? this.plugin.editor.redo(this.file) : this.plugin.editor.undo(this.file)).then((done) => {
				if (!done) new Notice(redo ? "Nothing to redo." : "Nothing to undo.");
			});
			return;
		}
		if (!this.highlight) return;
		const moves: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
		const move = moves[evt.key];
		if (move && evt.shiftKey) {
			evt.preventDefault();
			this.extendBy(sheet, move[0], move[1]);
		} else if (move || evt.key === "Tab") {
			evt.preventDefault();
			const [dRow, dCol] = move ?? [0, evt.shiftKey ? -1 : 1];
			this.move(sheet, dRow, dCol);
		} else if (evt.key === "Escape" && (this.extent || this.clip)) {
			evt.preventDefault();
			this.clip = null;
			const td = this.cellEl(this.highlight);
			if (td && this.infoEl) this.select(sheet, this.highlight, td, this.infoEl);
		} else if (evt.key === "Enter" || evt.key === "F2") {
			evt.preventDefault();
			this.startEdit(sheet, this.highlight);
		} else if (evt.key === "Backspace" || evt.key === "Delete") {
			evt.preventDefault();
			if (this.extent) this.clearSelection(sheet);
			else this.save(sheet, this.highlight, "");
		} else if (evt.key.length === 1 && !mod && !evt.altKey) {
			// Typing on a selected cell replaces its content, as in Excel.
			evt.preventDefault();
			this.startEdit(sheet, this.highlight, evt.key);
		}
	}

	/** Shift+arrow: moves the range's far corner. */
	private extendBy(sheet: Sheet, dRow: number, dCol: number): void {
		const far = parseA1(this.extent ?? this.highlight ?? "");
		if (!far) return;
		const row = Math.min(this.size.rows, Math.max(1, far.row + dRow)), col = Math.min(this.size.cols, Math.max(1, far.col + dCol));
		const ref = `${indexToCol(col)}${row}`;
		this.reveal(row);
		this.extendTo(sheet, ref);
		this.cellEl(ref)?.scrollIntoView({ block: "nearest", inline: "nearest" });
	}

	private move(sheet: Sheet, dRow: number, dCol: number): void {
		const p = this.highlight ? parseA1(this.highlight) : null;
		if (!p) return;
		const row = Math.min(this.size.rows, Math.max(1, p.row + dRow));
		const ref = `${indexToCol(Math.min(this.size.cols, Math.max(1, p.col + dCol)))}${row}`;
		this.reveal(row);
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

	private select(sheet: Sheet, ref: string, td: HTMLElement, info: HTMLElement, keepRange = false): void {
		this.gridEl?.querySelectorAll(".is-highlighted").forEach((el) => el.removeClass("is-highlighted"));
		td.addClass("is-highlighted");
		this.highlight = ref;
		if (!keepRange) this.extent = null;
		this.paintRange();
		if (this.extent) {
			this.showRange(sheet, info);
			return;
		}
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

	/** The selected range, corners in order, or null when one cell is selected. */
	private rangeRect(): Rect | null {
		const a = this.highlight ? parseA1(this.highlight) : null;
		const b = this.extent ? parseA1(this.extent) : null;
		if (!a || !b) return null;
		return { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
	}

	/** The selection as a range, one cell or more. */
	private selection(): Rect | null {
		const a = this.highlight ? parseA1(this.highlight) : null;
		if (!a) return null;
		return this.rangeRect() ?? { r1: a.row, c1: a.col, r2: a.row, c2: a.col };
	}

	/** The selection takes in all of `r`. */
	private covers(r: Rect): boolean {
		const s = this.selection();
		return !!s && s.r1 <= r.r1 && s.c1 <= r.c1 && s.r2 >= r.r2 && s.c2 >= r.c2;
	}

	private extendTo(sheet: Sheet, ref: string): void {
		if (!this.highlight || !this.infoEl) return;
		this.extent = ref === this.highlight ? null : ref;
		this.paintRange();
		if (this.extent) this.showRange(sheet, this.infoEl);
		else {
			const td = this.cellEl(this.highlight);
			if (td) this.select(sheet, this.highlight, td, this.infoEl);
		}
	}

	/** Selects a block of cells, its top left active. With `extend`, stretches the current selection to take it in. */
	private selectRect(sheet: Sheet, r: Rect, extend = false): void {
		if (!this.infoEl) return;
		const cur = this.selection();
		if (extend && cur && this.highlight) {
			const a = parseA1(this.highlight)!;
			const far = { row: a.row === cur.r1 ? Math.max(cur.r2, r.r2) : Math.min(cur.r1, r.r1), col: a.col === cur.c1 ? Math.max(cur.c2, r.c2) : Math.min(cur.c1, r.c1) };
			this.extendTo(sheet, `${indexToCol(far.col)}${far.row}`);
			return;
		}
		const first = `${indexToCol(r.c1)}${r.r1}`;
		this.reveal(r.r1);
		this.highlight = first;
		this.extent = r.r1 === r.r2 && r.c1 === r.c2 ? null : `${indexToCol(r.c2)}${r.r2}`;
		const td = this.cellEl(first);
		this.gridEl?.querySelectorAll(".is-highlighted").forEach((el) => el.removeClass("is-highlighted"));
		td?.addClass("is-highlighted");
		this.paintRange();
		if (this.extent) this.showRange(sheet, this.infoEl);
		else if (td) this.select(sheet, first, td, this.infoEl);
		this.gridEl?.focus({ preventScroll: true });
	}

	/** Shades the cells of the selected range that are drawn. */
	private paintRange(): void {
		for (const el of this.painted) el.removeClass("is-in-range");
		this.painted = [];
		const r = this.rangeRect();
		if (!r || !this.gridEl) return;
		for (const tr of Array.from(this.gridEl.querySelectorAll("tr"))) {
			const row = Number(tr.firstElementChild?.textContent);
			if (!row || row < r.r1 || row > r.r2) continue;
			for (let c = r.c1; c <= Math.min(r.c2, tr.children.length - 1); c++) {
				const td = tr.children[c] as HTMLElement;
				td.addClass("is-in-range");
				this.painted.push(td);
			}
		}
	}

	/** The bar for a range: its address, and the sum, average and count of what's in it, as in a spreadsheet's status bar. */
	private showRange(sheet: Sheet, info: HTMLElement): void {
		const r = this.rangeRect();
		if (!r) return;
		info.empty();
		info.createSpan({ cls: "ingot-ref", text: `${sheet.name}!${indexToCol(r.c1)}${r.r1}:${indexToCol(r.c2)}${r.r2}` });
		let count = 0, numbers = 0, sum = 0;
		for (const [ref, cell] of sheet.cells) {
			const p = parseA1(ref);
			if (!p || p.row < r.r1 || p.row > r.r2 || p.col < r.c1 || p.col > r.c2) continue;
			if (cell.value === null || cell.value === "") continue;
			count++;
			if (typeof cell.value === "number") { numbers++; sum += cell.value; }
		}
		const fmt = (n: number) => n.toLocaleString(undefined, { maximumFractionDigits: 6 });
		const stats = numbers ? [`Sum ${fmt(sum)}`, `Average ${fmt(sum / numbers)}`, `Count ${count}`] : count ? [`Count ${count}`] : [];
		if (stats.length) info.createSpan({ cls: "ingot-stats", text: stats.join(" · ") });
	}

	/** What's in a range: shown text for other apps, and what was typed (formulas) for pasting back into Ingot. */
	private rangeContents(sheet: Sheet, r: Rect): { shown: string[][]; inputs: string[][]; styles: number[][] } {
		const shown: string[][] = [], inputs: string[][] = [], styles: number[][] = [];
		for (let row = r.r1; row <= r.r2; row++) {
			const s: string[] = [], t: string[] = [], f: number[] = [];
			for (let col = r.c1; col <= r.c2; col++) {
				const cell = sheet.cells.get(`${indexToCol(col)}${row}`);
				s.push(cell ? (cell.value === null && cell.formula ? `=${cell.formula}` : cell.text) : "");
				t.push(editText(cell));
				f.push(cell?.style ?? 0);
			}
			shown.push(s);
			inputs.push(t);
			styles.push(f);
		}
		return { shown, inputs, styles };
	}

	/** The used part of a selection: a whole column selected copies down to the last row with data, not the margin. */
	private usedPart(sheet: Sheet, r: Rect): Rect {
		return { r1: r.r1, c1: r.c1, r2: Math.max(r.r1, Math.min(r.r2, sheet.rows)), c2: Math.max(r.c1, Math.min(r.c2, sheet.cols)) };
	}

	private copyText(sheet: Sheet, cut: boolean): { text: string; html: string } | null {
		const sel = this.selection();
		if (!sel) return null;
		const r = this.usedPart(sheet, sel);
		const { shown, inputs, styles } = this.rangeContents(sheet, r);
		const text = toTsv(shown);
		this.clip = { text, file: this.file?.path ?? "", sheet: sheet.name, r1: r.r1, c1: r.c1, inputs, styles, cut };
		return { text, html: toHtml(shown) };
	}

	private onCopy(evt: ClipboardEvent, sheet: Sheet, cut: boolean): void {
		if (this.editing || !evt.clipboardData) return;
		const out = this.copyText(sheet, cut);
		if (!out) return;
		evt.preventDefault();
		evt.clipboardData.setData("text/plain", out.text);
		evt.clipboardData.setData("text/html", out.html);
	}

	/** Copy or cut from the menu, where there's no clipboard event to fill in. */
	private async copyToClipboard(sheet: Sheet, cut: boolean): Promise<void> {
		const out = this.copyText(sheet, cut);
		if (!out) return;
		try {
			await navigator.clipboard.write([new ClipboardItem({
				"text/plain": new Blob([out.text], { type: "text/plain" }),
				"text/html": new Blob([out.html], { type: "text/html" }),
			})]);
		} catch {
			await navigator.clipboard.writeText(out.text);
		}
	}

	/**
	 * Pastes at the selection. Cells copied from Ingot keep their formulas, moved along as in a spreadsheet; anything
	 * else comes in as typed. One copied cell fills a larger selection.
	 */
	private async paste(sheet: Sheet, text: string): Promise<void> {
		const sel = this.selection();
		if (!sel || !this.file || !text) return;
		// Cells Ingot copied from this workbook; formats only mean something in the file they came from.
		const own = this.clip && this.clip.file === this.file.path && this.clip.text === text.replace(/\r\n?/g, "\n").replace(/\n$/, "") ? this.clip : null;
		const grid = own ? own.inputs : parseTsv(text);
		const h = grid.length, w = Math.max(...grid.map((r) => r.length));
		if (!h || !w) return;
		const selH = sel.r2 - sel.r1 + 1, selW = sel.c2 - sel.c1 + 1;
		// A selection that's a whole number of copies of what's pasted gets filled with it, as in Excel.
		const tile = (selH % h === 0 && selW % w === 0 && (selH > h || selW > w));
		const rows = tile ? selH : h, cols = tile ? selW : w;
		if (rows * cols > 200_000) {
			new Notice("That's too much to paste at once in Ingot.");
			return;
		}
		const pasted = new Map<string, CellInput>();
		for (let r = 0; r < rows; r++) {
			for (let c = 0; c < cols; c++) {
				let v = grid[r % h]?.[c % w] ?? "";
				const row = sel.r1 + r, col = sel.c1 + c;
				if (own && !own.cut && v.startsWith("=")) v = `=${moveFormula(v.slice(1), row - (own.r1 + (r % h)), col - (own.c1 + (c % w)))}`;
				const ref = `${indexToCol(col)}${row}`;
				pasted.set(ref, { ref, input: v, ...(own ? { style: own.styles[r % h]?.[c % w] ?? 0 } : {}) });
			}
		}
		// A cut moves its cells: what's left behind is emptied, as part of the same step when it's on this sheet.
		const left: CellInput[] = [];
		if (own?.cut) {
			own.inputs.forEach((cells, r) => cells.forEach((_, c) => {
				const ref = `${indexToCol(own.c1 + c)}${own.r1 + r}`;
				if (own.sheet !== sheet.name || !pasted.has(ref)) left.push({ ref, input: "" });
			}));
			this.clip = null;
		}
		const sameSheet = !own?.cut || own.sheet === sheet.name;
		this.selectRect(sheet, { r1: sel.r1, c1: sel.c1, r2: sel.r1 + rows - 1, c2: sel.c1 + cols - 1 });
		await this.saveMany(sheet, [...(sameSheet ? left : []), ...pasted.values()]);
		if (!sameSheet && this.file && own) await this.plugin.editor.editMany(this.file, own.sheet, left).catch((e: Error) => new Notice(`Couldn't empty the cut cells: ${e.message}`));
	}

	private async pasteFromClipboard(sheet: Sheet): Promise<void> {
		let text = "";
		try {
			text = await navigator.clipboard.readText();
		} catch {
			new Notice("Ingot can't read the clipboard here. Use your keyboard's paste instead.");
			return;
		}
		await this.paste(sheet, text);
	}

	/** Empties every cell in the selection (its formatting stays). */
	private clearSelection(sheet: Sheet): void {
		const sel = this.selection();
		if (!sel) return;
		const inputs: CellInput[] = [];
		for (const ref of sheet.cells.keys()) {
			const p = parseA1(ref);
			if (p && p.row >= sel.r1 && p.row <= sel.r2 && p.col >= sel.c1 && p.col <= sel.c2) inputs.push({ ref, input: "" });
		}
		void this.saveMany(sheet, inputs);
	}

	/** Copies the selection's first row down through it (Ctrl+D), or its first column across (Ctrl+R). */
	private fillSelection(sheet: Sheet, down: boolean): void {
		const sel = this.selection();
		if (!sel) return;
		const r = this.usedPart(sheet, sel);
		const inputs: CellInput[] = [];
		for (let row = r.r1; row <= sel.r2; row++) {
			for (let col = r.c1; col <= sel.c2; col++) {
				const fromRow = down ? sel.r1 : row, fromCol = down ? col : sel.c1;
				if (fromRow === row && fromCol === col) continue;
				const from = sheet.cells.get(`${indexToCol(fromCol)}${fromRow}`);
				let v = editText(from);
				if (v.startsWith("=")) v = `=${moveFormula(v.slice(1), row - fromRow, col - fromCol)}`;
				inputs.push({ ref: `${indexToCol(col)}${row}`, input: v, style: from?.style ?? 0 });
			}
		}
		void this.saveMany(sheet, inputs);
	}

	private saveMany(sheet: Sheet, inputs: CellInput[]): Promise<void> {
		if (!this.file || !inputs.length) return Promise.resolve();
		this.refocus = true;
		return this.plugin.editor.editMany(this.file, sheet.name, inputs).catch((e: Error) => {
			new Notice(`Couldn't save: ${e.message}`);
			this.render();
		});
	}

	private openMenu(sheet: Sheet, evt: MouseEvent): void {
		evt.preventDefault();
		const sel = this.selection();
		if (!sel) {
			new Notice("Select a cell first.");
			return;
		}
		const menu = new Menu();
		const item = (title: string, icon: string, run: () => void) => menu.addItem((i) => i.setTitle(title).setIcon(icon).onClick(run));
		item("Cut", "scissors", () => void this.copyToClipboard(sheet, true));
		item("Copy", "copy", () => void this.copyToClipboard(sheet, false));
		item("Paste", "clipboard-paste", () => void this.pasteFromClipboard(sheet));
		item("Clear", "eraser", () => this.clearSelection(sheet));
		if (sel.r2 > sel.r1) item("Fill down", "arrow-down-to-line", () => this.fillSelection(sheet, true));
		if (sel.c2 > sel.c1) item("Fill right", "arrow-right-to-line", () => this.fillSelection(sheet, false));
		this.structureItems(menu, sheet, sel);
		menu.addSeparator();
		if (this.highlight) item("Copy link to cell", "link", () => void navigator.clipboard.writeText(this.linkFor(sheet, this.highlight!)).then(() => new Notice("Copied the cell's link.")));
		menu.showAtMouseEvent(evt);
	}

	/** Insert and delete rows and columns, as many as are selected. */
	private structureItems(menu: Menu, sheet: Sheet, sel: Rect): void {
		const rows = sel.r2 - sel.r1 + 1, cols = sel.c2 - sel.c1 + 1;
		const n = (k: number, one: string, many: string) => (k === 1 ? one : `${k} ${many}`);
		const wholeCols = sel.r1 === 1 && sel.r2 >= this.size.rows, wholeRows = sel.c1 === 1 && sel.c2 >= this.size.cols;
		menu.addSeparator();
		const item = (title: string, icon: string, shift: Omit<Shift, "sheet">) => menu.addItem((i) => i.setTitle(title).setIcon(icon).onClick(() => void this.restructure(sheet, { ...shift, sheet: sheet.name })));
		if (!wholeCols) {
			item(`Insert ${n(rows, "row", "rows")} above`, "between-horizontal-start", { axis: "row", at: sel.r1, count: rows });
			item(`Insert ${n(rows, "row", "rows")} below`, "between-horizontal-end", { axis: "row", at: sel.r2 + 1, count: rows });
		}
		if (!wholeRows) {
			item(`Insert ${n(cols, "column", "columns")} left`, "between-vertical-start", { axis: "col", at: sel.c1, count: cols });
			item(`Insert ${n(cols, "column", "columns")} right`, "between-vertical-end", { axis: "col", at: sel.c2 + 1, count: cols });
		}
		if (!wholeCols) item(rows === 1 ? `Delete row ${sel.r1}` : `Delete rows ${sel.r1}–${sel.r2}`, "trash-2", { axis: "row", at: sel.r1, count: -Math.min(rows, Math.max(1, sheet.rows - sel.r1 + 1)) });
		if (!wholeRows) item(cols === 1 ? `Delete column ${indexToCol(sel.c1)}` : `Delete columns ${indexToCol(sel.c1)}–${indexToCol(sel.c2)}`, "trash-2", { axis: "col", at: sel.c1, count: -Math.min(cols, Math.max(1, sheet.cols - sel.c1 + 1)) });
		menu.addSeparator();
		const a = parseA1(this.highlight ?? "");
		if (a && (a.row > 1 || a.col > 1)) {
			const what = [a.row > 1 ? `${a.row - 1 === 1 ? "row" : `${a.row - 1} rows`} above` : "", a.col > 1 ? `${a.col - 1 === 1 ? "column" : `${a.col - 1} columns`} left` : ""].filter(Boolean).join(" and ");
			menu.addItem((i) => i.setTitle(`Freeze ${what}`).setIcon("snowflake").onClick(() => void this.freeze(sheet, a.row - 1, a.col - 1)));
		}
		if (this.frozen.rows || this.frozen.cols) menu.addItem((i) => i.setTitle("Unfreeze").setIcon("snowflake").onClick(() => void this.freeze(sheet, 0, 0)));
	}

	private async freeze(sheet: Sheet, rows: number, cols: number): Promise<void> {
		if (!this.file) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => setFrozen(before, sheet.name, rows, cols, (xml) => new DOMParser().parseFromString(xml, "text/xml"), (doc) => new XMLSerializer().serializeToString(doc)));
		} catch (e) {
			new Notice(`Couldn't freeze: ${(e as Error).message}`);
		}
	}

	/** Inserts or deletes rows or columns in the file, as one undo step. */
	private async restructure(sheet: Sheet, shift: Shift): Promise<void> {
		if (!this.file) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => shiftStructure(before, shift, (xml) => new DOMParser().parseFromString(xml, "text/xml"), (doc) => new XMLSerializer().serializeToString(doc)));
		} catch (e) {
			new Notice(e instanceof StructureError ? e.message : `Couldn't change ${sheet.name}: ${(e as Error).message}`);
		}
	}

	private openFind(): void {
		if (!this.workbook) return;
		if (!this.find) {
			this.findQuery = "";
			this.find = new FindBar(this.contentEl, this.gridEl, this.findHost(), "");
		}
		this.find.focus();
	}

	private findHost() {
		return {
			workbook: () => this.workbook,
			show: (m: Match) => {
				const sheet = this.workbook?.sheets[m.sheet];
				if (!sheet) return;
				this.findQuery = this.find?.query ?? this.findQuery;
				this.highlight = m.ref;
				this.extent = null;
				if (m.sheet !== this.sheetIndex) {
					this.sheetIndex = m.sheet;
					this.render();
					this.find?.focus();
				}
				this.reveal(m.row, "center");
				const td = this.cellEl(m.ref);
				if (td && this.infoEl) this.select(sheet, m.ref, td, this.infoEl);
				td?.scrollIntoView({ block: "nearest", inline: "nearest" });
			},
			mark: (matches: Match[]) => {
				this.findQuery = this.find?.query ?? this.findQuery;
				this.matched = new Set(matches.filter((m) => m.sheet === this.sheetIndex).map((m) => m.ref));
				this.gridEl?.querySelectorAll(".is-match").forEach((el) => el.removeClass("is-match"));
				for (const ref of this.matched) this.cellEl(ref)?.addClass("is-match");
			},
			replace: (index: number, refs: string[], query: string, replacement: string) => {
				const sheet = this.workbook?.sheets[index];
				if (!sheet || !this.file) return;
				const inputs: CellInput[] = [];
				for (const ref of refs) {
					const before = editText(sheet.cells.get(ref));
					const after = replaceAll(before, query, replacement);
					if (after !== before) inputs.push({ ref, input: after });
				}
				if (!inputs.length) {
					new Notice("Nothing to replace: the matches are in what the cells show, not what was typed.");
					return;
				}
				void this.plugin.editor.editMany(this.file, sheet.name, inputs).then(() => new Notice(`Replaced ${inputs.length} ${inputs.length === 1 ? "cell" : "cells"}.`), (e: Error) => new Notice(`Couldn't replace: ${e.message}`));
			},
			close: () => {
				this.find?.el.remove();
				this.find = null;
				this.findQuery = null;
				this.matched.clear();
				this.gridEl?.querySelectorAll(".is-match").forEach((el) => el.removeClass("is-match"));
				this.gridEl?.focus({ preventScroll: true });
			},
		};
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

/** Column widths for a long sheet, guessed from the longest text in each column, within the grid's usual 64–320 pixels. */
const widthCache = new WeakMap<Sheet, number[]>();

function columnWidths(sheet: Sheet, cols: number): number[] {
	const cached = widthCache.get(sheet);
	if (cached?.length === cols) return cached;
	const longest = new Array<number>(cols + 1).fill(0);
	for (const [ref, cell] of sheet.cells) {
		const c = parseA1(ref)?.col ?? 0;
		if (c <= cols) longest[c] = Math.max(longest[c]!, (cell.value === null && cell.formula ? cell.formula.length + 1 : cell.text.length));
	}
	const widths = longest.slice(1).map((n) => Math.min(320, Math.max(64, n * 7 + 18)));
	widthCache.set(sheet, widths);
	return widths;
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
