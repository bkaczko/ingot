import { Events, FileView, Menu, Notice, Platform, Scope, TFile, WorkspaceLeaf, normalizePath, setIcon } from "obsidian";
import { Cell, CellComment, Hyperlink, Sheet, Workbook, readWorkbook, cellLabels, cellSubpath, findSheet, indexToCol, labelText, parseA1, parseTarget } from "./xlsx";
import { CondLook, conditionalLooks, formulaJobs, listItems, onSheet, validationAt } from "./cond";
import { formatNumber } from "./format";
import { Picture, readPictures } from "./pictures";
import { parseTsv, toHtml, toTsv } from "./clipboard";
import type { CellInput } from "./editing";
import { Shift, moveFormula } from "./refs";
import { StructureError, setFrozen, shiftStructure } from "./structure";
import { FindBar, Match, replaceAll } from "./find";
import type IngotPlugin from "./main";
import { renderLinks } from "./cell-links";
import { offerGraphAttachments } from "./graph-prompt";
import { Locked, SHEET_EXTENSIONS, UNLOCKED, isCsv, isOdsFile, isReadOnly, readSheetFile, unlockSheetFile } from "./files";
import { WrongPassword } from "./crypt/office";
import { changeThread, replyToThread, setComment } from "./comments";
import type { ThreadChange } from "./comments";
import { CommentModal, ReplyModal } from "./comment-modal";
import { Allowance, checkablePassword, emptyCellStyle, sheetPasswordMatches, wholeLineUnlocked } from "./protection";
import { SheetPasswordModal } from "./password-modal";
import { BorderLine, BorderPreset, CellStyle, FormatChange, adjustDecimals, applyFormat, setColumnWidths, setHidden, setRowHeights, unprotectSheet } from "./styles";
import { parseXml, serializeXml as serialize } from "./xml";
import { TypedContext, editText } from "./typed";
import { drawChart } from "./charts";
import type { ChartResult } from "./chart-read";
import { readChartsInWorker } from "./chart-client";
import { hasCharts } from "./chart-detect";
import { ChartEditError, chartFactsIn, editChart } from "./chart-edit";
import { ChartModal } from "./chart-modal";

export const VIEW_TYPE_XLSX = "ingot-xlsx";

/** Excel's last column. */
const MAX_COLS = 16_384;
/** Sheets wider than this draw only the columns in view (and the rows in view), and redraw them as the grid scrolls. */
const COL_WINDOW_AT = 100;
const COL_WINDOW_AT_MOBILE = 40;
/** Columns drawn either side of the ones in view. */
const COL_OVERSCAN = 6;
/** The narrowest a column and the shortest a row are drawn, in pixels, to know how many cells a chart covers. */
const MIN_COL_PX = 64, MIN_ROW_PX = 20;
/** Excel's last row. */
const MAX_ROWS = 1_048_576;
/** Sheets longer than this draw only the rows in view, and redraw them as the grid scrolls. */
const WINDOW_AT = 1000;
/** Phones and tablets scroll a big table slowly, so there a shorter sheet is drawn a stretch at a time too. */
const WINDOW_AT_MOBILE = 200;
/** Rows drawn above and below the ones in view, so a fast scroll doesn't show blank space. */
const OVERSCAN = 30;

/** Number formats offered in the format menu, with what 1234.5 looks like in each. */
const NUMBER_FORMATS: [string, string][] = [
	["General", "General"],
	["Number (1,234.50)", "#,##0.00"],
	["Whole number (1,235)", "#,##0"],
	["Currency ($1,234.50)", "\"$\"#,##0.00"],
	["Percent (12%)", "0%"],
	["Percent (12.34%)", "0.00%"],
	["Date (2026-03-31)", "yyyy-mm-dd"],
	["Date and time (2026-03-31 14:30)", "yyyy-mm-dd h:mm"],
	["Time (14:30)", "h:mm"],
	["Scientific (1.23E+03)", "0.00E+00"],
	["Text", "@"],
];

const TEXT_COLORS: [string, string][] = [
	["Red", "#ff0000"], ["Dark red", "#c00000"], ["Orange", "#ed7d31"], ["Green", "#00b050"], ["Dark green", "#006100"],
	["Blue", "#0070c0"], ["Purple", "#7030a0"], ["Gray", "#808080"],
];
const FILL_COLORS: [string, string][] = [
	["Light yellow", "#fff2cc"], ["Yellow", "#ffff00"], ["Light green", "#e2efda"], ["Light blue", "#ddebf7"],
	["Light orange", "#fce4d6"], ["Light red", "#ffc7ce"], ["Light gray", "#ededed"], ["Gray", "#bfbfbf"],
];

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
	at: RowOffsets;
}

/** What a cell will show for something just typed or pasted into it. */
const draftText = (i: CellInput): string => (i.value === undefined ? i.input : i.value === null ? "" : typeof i.value === "boolean" ? String(i.value).toUpperCase() : String(i.value));

/** Text from the clipboard is what Ingot put there; other apps and phones change its line breaks, and may add or drop the last. */
const sameText = (ours: string, clipboard: string): boolean => {
	const text = clipboard.replace(/\r\n?/g, "\n");
	return ours === text || ours.replace(/\n$/, "") === text.replace(/\n$/, "");
};

/** Below this height (pixels), a row's cells lose their padding so the row can be as short as the file says. */
const SHORT_ROW = 18;

/** How tall a row with a height set in the file is drawn, when the grid's usual row is `rowH` pixels. */
const shownHeight = (h: number, rowH: number): number => (h < SHORT_ROW ? h : Math.max(h, rowH));

/** Where the rows of a long sheet sit, for drawing only those near the screen: most are one height, some set their own. */
class RowOffsets {
	private rows: number[] = [];
	private extra: number[] = [];

	constructor(heights: Map<number, number> | undefined, private base: number, readonly rowH: number) {
		let sum = 0;
		for (const r of [...(heights?.keys() ?? [])].filter((r) => r > base).sort((a, b) => a - b)) {
			sum += shownHeight(heights!.get(r)!, rowH) - rowH;
			this.rows.push(r);
			this.extra.push(sum);
		}
	}

	/** From the top of the first row under the frozen ones to the top of row `r`. */
	top(r: number): number {
		let lo = 0, hi = this.rows.length;
		while (lo < hi) {
			const m = (lo + hi) >> 1;
			if (this.rows[m]! < r) lo = m + 1;
			else hi = m;
		}
		return (r - this.base - 1) * this.rowH + (lo ? this.extra[lo - 1]! : 0);
	}

	/** The row at `y` pixels below the first row under the frozen ones. */
	rowAt(y: number, last: number): number {
		let lo = this.base + 1, hi = last;
		while (lo < hi) {
			const m = (lo + hi + 1) >> 1;
			if (this.top(m) <= y) lo = m;
			else hi = m - 1;
		}
		return lo;
	}
}

export class XlsxView extends FileView {
	private workbook: Workbook | null = null;
	private sheetIndex = 0;
	/** The sheet drawn last. */
	private drawn = 0;
	private highlight: string | null = null;
	private gridEl: HTMLElement | null = null;
	private infoEl: HTMLElement | null = null;
	/** The cell being typed into, if any. */
	private editing: { ref: string; input: HTMLInputElement | HTMLTextAreaElement; finish: () => void } | null = null;
	/** What was just typed into cells and isn't on file yet, by sheet and cell: the sheet on screen doesn't have it. */
	private drafts = new Map<string, CellInput>();
	/** The copy of the file on screen: when it was saved, how often its rows and columns had moved, and which reading it was. */
	private shown = { mtime: 0, layout: 0, reading: 0 };
	private readings = 0;
	/** Put keyboard focus back on the grid after the next render (after a save re-renders it). */
	private refocus = false;
	/** Notes pointing at cells of the sheet on screen, keyed by cell reference. */
	private marks = new Map<string, string[]>();
	/** On long sheets, which rows are drawn. */
	private window: RowWindow | null = null;
	/** On a wide sheet, the columns drawn now (past the frozen ones); null when every column is drawn. */
	private colWindow: { first: number; last: number } | null = null;
	/** The far corner of the selected range; the near corner is `highlight`, the active cell. Null for one cell. */
	private extent: string | null = null;
	/** Cells painted as part of the range, to unpaint quickly. */
	private painted: HTMLElement[] = [];
	/** A mouse drag selecting a range is under way. */
	private dragging = false;
	/** The cell a mouse press or a finger's tap already acted on, so the click that follows doesn't act on it again. */
	private pressed: string | null = null;
	/** Where a finger went down on a cell, to tell a tap from a scroll. */
	private touch: { ref: string; x: number; y: number; t: number } | null = null;
	/** Rows and columns in the grid, including the empty margin. */
	private size = { rows: 0, cols: 0 };
	private tabsTimer = 0;
	/** A chart sheet shown in place of a worksheet, by name. */
	private chartSheet: string | null = null;
	/** The view's width when the chart sheet was drawn. */
	private chartSheetWidth = 0;
	/** The latest reading of the file whose charts have been read, or tried and failed. */
	private chartsTried = 0;
	/** The cell a link last opened at, which the grid reaches even past the data. */
	private linked: { sheet: string; row: number; col: number } | null = null;
	/** Frozen rows and columns of the sheet on screen, and where each frozen column is pinned from the left. */
	private frozen = { rows: 0, cols: 0 };
	private frozenLefts: number[] = [];
	/** The sheet's column widths as drawn, to tell whether a reload needs a full redraw. */
	private widthKey = "";
	/** The find bar, while open; it's kept across redraws. */
	private find: FindBar | null = null;
	/** Matches of the open find on the sheet on screen. */
	private matched = new Set<string>();
	/** What Ingot last copied, so pasting it back keeps formulas (moved along) rather than their shown values. */
	private clip: { text: string; file: string; sheet: string; r1: number; c1: number; cells: CellInput[][]; cut: boolean } | null = null;
	/** The file's charts, as last read, and the reading they're from. */
	private charts: { reading: number; list: ChartResult[] } = { reading: 0, list: [] };
	/** Frees the charts on screen. */
	/** Pictures over the cells of each sheet, read with the charts. */
	private pictures: Picture[] = [];
	private chartsShown: { el: HTMLElement; chart: ChartResult; free: () => void; panes: HTMLElement[] }[] = [];
	/** Charts read while a cell was being typed in, to draw when the edit ends. */
	private chartsWaiting = false;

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
		return SHEET_EXTENSIONS.includes(extension.toLowerCase());
	}

	onResize(): void {
		this.layoutMergesSoon();
		// A chart sheet is drawn as wide as the view: draw it again at the new width.
		if (this.chartSheet && this.contentEl.clientWidth !== this.chartSheetWidth) {
			this.render();
			return;
		}
		this.pinFrozen();
		// A tab drawn in the background had nothing laid out to measure: rows and charts take their places now.
		this.fill();
		this.placeCharts();
	}

	/** The sheet on screen, for keys handled through the view's scope. */
	private currentSheet(): Sheet | null {
		return this.workbook?.sheets[this.sheetIndex] ?? null;
	}

	/** Keys that Obsidian would otherwise take for itself (Mod+D deletes a paragraph, F2 renames the file), while the grid has focus. */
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
		// F2 renames the file everywhere else in Obsidian.
		const edit = onGrid((sheet) => { if (this.highlight) this.startEdit(sheet, this.highlight); });
		this.scope.register([], "F2", () => (this.editing ? false : edit()));
		this.scope.register(["Mod"], "f", () => {
			this.openFind();
			return false;
		});
		this.scope.register(["Mod"], "a", onGrid((sheet) => this.selectRect(sheet, { r1: 1, c1: 1, r2: this.size.rows, c2: this.size.cols })));
		this.scope.register(["Mod"], "b", onGrid((sheet) => this.toggleFormat(sheet, "bold")));
		this.scope.register(["Mod"], "i", onGrid((sheet) => this.toggleFormat(sheet, "italic")));
		this.scope.register(["Mod"], "u", onGrid((sheet) => this.toggleFormat(sheet, "underline")));
	}

	async onOpen(): Promise<void> {
		this.registerKeys();
		this.addAction("search", "Find and replace", () => this.openFind());
		this.addAction("waypoints", "Show formula graph", () => {
			if (this.file) void this.plugin.showGraph(this.file);
		});
		this.registerEvent(this.app.vault.on("modify", (f) => {
			if (this.file && f.path === this.file.path) this.reloading = this.reload(this.file);
		}));
		this.registerEvent((this.app.workspace as Events).on(UNLOCKED, (f: unknown) => {
			if (this.file && this.file === f) this.reloading = this.reload(this.file);
		}));
		// Which of a cell's colours can be read depends on whether the theme is light or dark.
		this.registerEvent(this.app.workspace.on("css-change", () => {
			const sheet = this.workbook?.sheets[this.sheetIndex];
			if (!sheet) return;
			this.contentEl.querySelectorAll<HTMLElement>(".ingot-grid td[data-ref]").forEach((td) => {
				const ref = td.dataset.ref!;
				paintStyle(td, this.styleOf(sheet, ref, sheet.cells.get(ref)));
			});
			this.placeCharts();
		}));
	}

	/** The latest reading of the file, for the end-to-end tests to wait on. */
	reloading: Promise<void> = Promise.resolve();

	async onLoadFile(file: TFile): Promise<void> {
		this.reloading = this.reload(file);
		await this.reloading;
		void offerGraphAttachments(this.plugin);
	}

	async onUnloadFile(file: TFile): Promise<void> {
		// The recalculation worker holds the whole workbook; stop it once no other tab shows the file. Undo steps stay.
		const release = () => {
			const open = this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX).some((l) => (l.view !== this || this.workbook) && (l.view as XlsxView).file?.path === file.path);
			if (!open) this.plugin.editor.forget(file.path);
		};
		// Something still being typed is saved, as when you click away from it.
		this.editing?.finish();
		this.editing = null;
		this.workbook = null;
		this.sheetIndex = 0;
		this.highlight = null;
		this.linked = null;
		this.chartSheet = null;
		this.chartSheetWidth = 0;
		this.chartsTried = 0;
		this.drafts.clear();
		this.freeCharts();
		this.charts = { reading: 0, list: [] };
		this.contentEl.empty();
		// Once a save under way is done: it needs the worker, or may be about to start one.
		void this.plugin.editor.idle().then(release);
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
		const now = { mtime: file.stat.mtime, layout: this.plugin.editor.layout(file.path, true)!, reading: ++this.readings };
		try {
			const wb = await this.plugin.workbooks.get(file);
			// Another file may have been opened in this tab while that one was being read, or a newer copy of this one read first.
			if (this.file !== file || now.reading < this.shown.reading) return;
			this.shown = now;
			this.workbook = wb;
			this.sheetIndex = Math.min(this.sheetIndex, Math.max(0, this.workbook.sheets.length - 1));
			// A file opens on its first sheet that isn't hidden.
			if (this.sheetIndex === 0 && wb.sheets[0]?.hidden) this.sheetIndex = Math.max(0, wb.sheets.findIndex((s) => !s.hidden));
			// The file changed while a cell is being typed in (a sync, or another app): redrawing now would throw the
			// typing away. Finishing the edit redraws with the new contents.
			if (!isCsv(file)) void this.loadCharts(file, now.reading);
			if (this.editing) return;
			if (!this.patch()) this.render();
		} catch (e) {
			if (this.file !== file) return;
			// Still locked, and already asking: the box keeps what's being typed in it.
			if (e instanceof Locked && this.contentEl.querySelector("form.ingot-unlock")) return;
			this.editing?.finish();
			this.workbook = null;
			this.freeCharts();
			this.contentEl.empty();
			if (e instanceof Locked) this.askPassword(file);
			else this.contentEl.createDiv({ cls: "ingot-error", text: `Couldn't read ${file.name}: ${(e as Error).message}` });
		}
	}

	/** In place of the grid: a box for the workbook's password. */
	private askPassword(file: TFile): void {
		const form = this.contentEl.createEl("form", { cls: "ingot-unlock" });
		form.createDiv({ cls: "ingot-unlock-title", text: `${file.name} is password-protected.` });
		const input = form.createEl("input", { type: "password", attr: { "aria-label": "Password", placeholder: "Password", autocomplete: "off" } });
		const button = form.createEl("button", { text: "Unlock", cls: "mod-cta", type: "submit" });
		const note = form.createDiv({
			cls: "ingot-unlock-note",
			text: isReadOnly(file)
				? "Ingot keeps it unlocked until Obsidian closes. Convert to .xlsx saves a copy without the password."
				: "Ingot keeps it unlocked until Obsidian closes, and saves your changes with the same password.",
		});
		form.addEventListener("submit", (evt) => {
			evt.preventDefault();
			if (!input.value || button.disabled) return;
			button.disabled = true;
			button.setText("Unlocking…");
			// Lets "Unlocking…" show before the password's hashed, which holds things up for a moment.
			window.setTimeout(() => {
				unlockSheetFile(this.app.vault, file, input.value).then(() => {
					input.value = "";
					button.disabled = false;
					button.setText("Unlock");
					this.plugin.unlocked(file);
				}, (e: Error) => {
					button.disabled = false;
					button.setText("Unlock");
					note.setText(e instanceof WrongPassword ? "That password isn't right. Passwords are case-sensitive." : e.message);
					note.addClass("mod-warning");
					input.select();
				});
			}, 20);
		});
		window.setTimeout(() => input.focus(), 0);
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
		this.chartSheet = null;
		this.highlight = `${indexToCol(target.start.col)}${target.start.row}`;
		this.linked = { sheet: sheet.name, row: target.start.row, col: target.start.col };
		this.render();
		this.reveal(target.start.row, "center", target.start.col);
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
		const { rows, cols } = this.gridSize(sheet);
		if (rows !== this.size.rows || cols !== this.size.cols) return false;
		const frozen = { rows: Math.min(sheet.frozen?.rows ?? 0, rows - 1, 50), cols: Math.min(sheet.frozen?.cols ?? 0, cols - 1, 20) };
		if (frozen.rows !== this.frozen.rows || frozen.cols !== this.frozen.cols) return false;
		const tabs = Array.from(this.contentEl.querySelectorAll<HTMLElement>(".ingot-tab:not(.is-chartsheet)")).map((t) => t.textContent);
		if (tabs.length !== wb.sheets.length || wb.sheets.some((s, i) => s.name !== tabs[i])) return false;
		if (widthKey(sheet) !== this.widthKey) return false;
		grid.querySelectorAll<HTMLElement>("td[data-ref]").forEach((td) => this.paintCell(td, sheet, sheet.cells.get(td.dataset.ref!)));
		if (this.window) this.window.sheet = sheet;
		this.fill(); // rows scrolled to while a cell was being typed in
		this.applyMarks();
		this.find?.refresh();
		const selected = this.highlight ? this.cellEl(this.highlight) : null;
		if (this.highlight && selected) this.select(sheet, this.highlight, selected, info, true);
		this.takeFocus();
		return true;
	}

	/** Puts keyboard focus back on the grid after a redraw, unless you've moved on to something else meanwhile. */
	private takeFocus(): void {
		if (!this.refocus) return;
		this.refocus = false;
		const at = this.containerEl.doc.activeElement;
		if (!at || at === this.containerEl.doc.body || (this.containerEl.contains(at) && !this.find?.el.contains(at))) this.gridEl?.focus({ preventScroll: true });
	}

	/** Whether a save is under way, or the file has changed, and the sheet on screen doesn't have it yet. */
	private stale(): boolean {
		return this.plugin.editor.busy || (!!this.file && this.file.stat.mtime !== this.shown.mtime);
	}

	/** Runs something that goes by what's in the cells, once the sheet on screen is up to date. */
	private whenFresh(sheet: Sheet, run: (sheet: Sheet) => void): void {
		if (this.movingRows()) return;
		const file = this.file;
		const layout = this.shown.layout;
		const now = () => this.workbook?.sheets.find((s) => s.name === sheet.name);
		if (!this.stale()) {
			run(now() ?? sheet);
			return;
		}
		void (async () => {
			for (let i = 0; i < 40 && this.stale(); i++) {
				await this.plugin.editor.idle();
				await this.reloading;
				if (this.stale()) await sleep(25);
			}
			const fresh = now();
			// Where it was to be done is somewhere else now, if rows moved meanwhile.
			if (fresh && this.file === file && this.shown.layout === layout && !this.movingRows()) run(fresh);
		})();
	}

	/**
	 * Refuses, with a notice, a change Ingot can't save: any change to an .xls file, which it only shows, and in an .ods file
	 * the kind `what` names (one keeps its values, formulas, formats, sizes, frozen panes and notes). Also refuses while rows or columns are
	 * moving: the cells on screen aren't where they'll be.
	 */
	private cantChange(what?: string): boolean {
		if (this.file && isReadOnly(this.file)) {
			new Notice(`Ingot shows .${this.file.extension.toLowerCase()} files but can't save them. Convert ${this.file.name} to .xlsx to edit it.`);
			return true;
		}
		if (this.file && what && isOdsFile(this.file)) {
			new Notice(`Ingot can't save ${what} in .ods files. Convert ${this.file.name} to .xlsx for that.`);
			return true;
		}
		return this.movingRows();
	}

	private movingRows(): boolean {
		const layout = this.file ? this.plugin.editor.layout(this.file.path) : 0;
		if (layout !== null && layout <= this.shown.layout) return false;
		new Notice("Rows or columns are still being moved. Try again in a moment.");
		return true;
	}

	/** Ends an edit when a button is clicked rather than when it's pressed: that redraws the button, and the click would miss. */
	private keepEdit(button: HTMLElement): void {
		button.onmousedown = (evt) => { if (this.editing) evt.preventDefault(); };
		button.addEventListener("click", () => this.editing?.finish(), { capture: true });
	}

	private render(): void {
		// What's being typed is saved before its text box goes. (Most browsers do that by themselves; iPhones and iPads don't.)
		if (this.editing) {
			this.editing.finish();
			this.refocus = true;
		}
		const wb = this.workbook;
		if (!wb) return; // what's shown instead (that the file couldn't be read) stays
		// Redrawing after a save shouldn't jump back to the top of the sheet.
		const scroll = this.gridEl?.isConnected && this.drawn === this.sheetIndex ? { top: this.gridEl.scrollTop, left: this.gridEl.scrollLeft } : { top: 0, left: 0 };
		this.drawn = this.sheetIndex;
		// Nor should it take you out of the find bar, or lose your place in what you're typing there.
		const active = this.containerEl.doc.activeElement as HTMLElement | null;
		const inFind = active && this.find?.el.contains(active) ? active : null;
		const caret = inFind?.instanceOf(HTMLInputElement) ? [inFind.selectionStart, inFind.selectionEnd] as const : null;
		this.window = null;
		// The grid's scroll box is kept across redraws: a new one costs the browser far more memory than the table in it,
		// and a phone redrawing after every edit runs out.
		this.freeCharts();
		const keep = this.gridEl;
		keep?.detach();
		this.contentEl.empty();
		this.contentEl.addClass("ingot-view");
		// A workbook of only chart sheets shows the first.
		if (!wb.sheets.length && !this.chartSheet) this.chartSheet = wb.chartSheets?.[0]?.name ?? null;
		if (this.chartSheet && wb.chartSheets?.some((c) => c.name === this.chartSheet)) {
			this.renderChartSheet(this.chartSheet);
			this.renderTabs(wb);
			return;
		}
		this.chartSheet = null;
		const sheet = wb.sheets[this.sheetIndex];
		if (!sheet) {
			this.contentEl.createDiv({ cls: "ingot-empty", text: "This workbook has no worksheets." });
			return;
		}

		const bar = this.contentEl.createDiv({ cls: "ingot-bar" });
		const info = bar.createDiv({ cls: "ingot-cellinfo" });
		if (this.canFormat()) {
			const format = bar.createEl("button", { cls: "ingot-format clickable-icon", attr: { "aria-label": "Format cells" } });
			setIcon(format, "paintbrush");
			this.keepEdit(format);
			format.onclick = (evt) => this.openFormatMenu(this.live(sheet), evt);
		}
		// Phones and tablets without a keyboard have no Ctrl+Z, so undo and redo get buttons there.
		if (Platform.isMobile && this.file && !isReadOnly(this.file)) {
			for (const [redo, icon, label] of [[false, "undo-2", "Undo"], [true, "redo-2", "Redo"]] as const) {
				const b = bar.createEl("button", { cls: `ingot-${label.toLowerCase()} clickable-icon`, attr: { "aria-label": label } });
				setIcon(b, icon);
				bar.insertBefore(b, bar.querySelector(".ingot-format"));
				b.onclick = () => this.undoRedo(redo);
			}
		}
		const more = bar.createEl("button", { cls: "ingot-more clickable-icon", attr: { "aria-label": "Cell actions" } });
		setIcon(more, "more-horizontal");
		this.keepEdit(more);
		more.onclick = (evt) => this.openMenu(this.live(sheet), evt);
		info.setText(Platform.isMobile ? "Tap a cell to select it, tap again to edit" : "Select a cell to edit it or copy its link");
		if (this.file && isReadOnly(this.file)) {
			// An .ods or .xls file is shown as it is; a copy as .xlsx can be changed.
			info.setText(Platform.isMobile ? `Read-only .${this.file.extension.toLowerCase()} file` : `Ingot shows .${this.file.extension.toLowerCase()} files read-only`);
			const file = this.file;
			const convert = bar.createEl("button", { cls: "ingot-convert", text: "Convert to .xlsx" });
			bar.insertBefore(convert, more);
			convert.onclick = () => void this.plugin.convertToXlsx(file);
		}
		this.infoEl = info;
		this.editing = null;

		this.gridEl = keep ?? this.makeGridWrap();
		this.gridEl.empty();
		this.contentEl.appendChild(this.gridEl);
		if (this.find) this.contentEl.insertBefore(this.find.el, this.gridEl);
		this.renderGrid(sheet, info);
		this.drawCharts(sheet);
		this.gridEl.scrollTop = scroll.top;
		this.gridEl.scrollLeft = scroll.left;
		this.fill();
		this.applyMarks();
		this.find?.refresh();
		const selected = this.highlight ? this.cellEl(this.highlight) : null;
		if (this.highlight && selected) this.select(sheet, this.highlight, selected, info, true);
		this.takeFocus();
		if (inFind) {
			inFind.focus({ preventScroll: true });
			if (caret && inFind.instanceOf(HTMLInputElement)) inFind.setSelectionRange(...caret);
		}

		this.renderTabs(wb);
	}

	/** The sheet tabs, chart sheets among them in the file's order. */
	private renderTabs(wb: Workbook): void {
		const tabs = this.contentEl.createDiv({ cls: "ingot-tabs" });
		const chartTabs = (at: number) => {
			for (const c of wb.chartSheets ?? []) {
				if (c.at !== at) continue;
				const tab = tabs.createEl("button", { cls: "ingot-tab is-chartsheet", text: c.name });
				if (c.name === this.chartSheet) tab.addClass("is-active");
				this.keepEdit(tab);
				tab.onclick = () => {
					this.chartSheet = c.name;
					this.linked = null;
					this.highlight = null;
					this.extent = null;
					this.render();
				};
			}
		};
		wb.sheets.forEach((s, i) => {
			chartTabs(i);
			// A hidden sheet has no tab, as in Excel, unless it's the one showing (opened from a link to it).
			if (s.hidden && i !== this.sheetIndex) return;
			const tab = tabs.createEl("button", { cls: "ingot-tab", text: s.name });
			if (i === this.sheetIndex && !this.chartSheet) tab.addClass("is-active");
			this.keepEdit(tab);
			tab.onclick = () => {
				this.sheetIndex = i;
				this.chartSheet = null;
				this.linked = null;
				this.highlight = null;
				this.extent = null;
				this.render();
			};
		});
		chartTabs(wb.sheets.length);
	}

	/** A chart sheet: its one chart, as wide as the view allows and in the shape Excel gives it. */
	private renderChartSheet(name: string): void {
		const page = this.contentEl.createDiv({ cls: "ingot-chartsheet" });
		const chart = this.charts.list.find((c) => c.sheet === name && !c.anchor);
		if (!chart) {
			page.createDiv({ cls: "ingot-empty", text: this.chartsTried >= this.shown.reading ? "This chart sheet's chart couldn't be read." : "Reading the chart…" });
			return;
		}
		this.chartSheetWidth = this.contentEl.clientWidth;
		const room = Math.max(280, (this.contentEl.clientWidth || chart.width) - 32);
		const width = Math.min(room, Math.max(chart.width, 900)), height = Math.round(width * chart.height / chart.width);
		const el = page.createDiv({ cls: "ingot-chart is-sheet", attr: { "aria-label": chart.title ?? chart.name ?? name } });
		el.setCssStyles({ width: `${width}px`, height: `${height}px` });
		this.chartsShown.push({ el, chart, free: drawChart(el, { ...chart, width, height }), panes: [] });
		this.chartEditButton(el, chart, null);
	}

	/** The button that opens a chart's Edit chart window. The chart itself lets clicks through to the cells beneath. */
	private chartEditButton(el: HTMLElement, chart: ChartResult, sheet: Sheet | null): void {
		// An .ods file's charts are LibreOffice's, shown through a copy that saving doesn't keep: edited in LibreOffice.
		if (!chart.part || (this.file && (isOdsFile(this.file) || isReadOnly(this.file)))) return;
		const button = el.createEl("button", { cls: "ingot-chart-edit clickable-icon", attr: { type: "button", "aria-label": "Edit chart" } });
		setIcon(button, "pencil");
		button.addEventListener("click", (evt) => {
			evt.stopPropagation();
			void this.editChart(chart, sheet);
		});
	}

	/** Opens the Edit chart window for a chart, and saves what's changed there. */
	private async editChart(chart: ChartResult, sheet: Sheet | null): Promise<void> {
		const file = this.file;
		if (!file || this.cantChange("chart changes")) return;
		if (sheet && this.refuseProtected(sheet, "objects", "change charts")) return;
		let facts;
		try {
			facts = await chartFactsIn(await readSheetFile(this.app.vault, file), chart.part, parseXml);
		} catch (e) {
			new Notice(`Couldn't read the chart: ${(e as Error).message}`);
			return;
		}
		new ChartModal(this.app, facts, async (change) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, async (before) => editChart(before, chart.part, change, await readWorkbook(before, parseXml), parseXml, serialize));
				return null;
			} catch (e) {
				return e instanceof ChartEditError ? e.message : `Couldn't change the chart: ${(e as Error).message}`;
			}
		}).open();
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

	/** How many rows and columns the grid shows: the sheet's, a margin past them to type into, and the cells its charts cover. */
	private gridSize(sheet: Sheet): { rows: number; cols: number } {
		let rows = Math.max(sheet.rows + 20, 40), cols = Math.max(sheet.cols + 4, 12);
		// A link can point past the data and its margin: the grid takes in the cell it opens at, with the same margin, so
		// that cell can be scrolled to the middle of the view.
		const at = this.linked?.sheet === sheet.name ? this.linked : null;
		if (at) {
			rows = Math.max(rows, at.row + 20);
			cols = Math.max(cols, at.col + 4);
		}
		for (const chart of this.charts.list) {
			if (chart.sheet !== sheet.name || !chart.anchor) continue;
			// A chart placed at a single cell: at least as many cells as it covers at their narrowest.
			const end = chart.to ?? (chart.from && { col: chart.from.col + Math.ceil((chart.from.x + chart.width) / MIN_COL_PX), row: chart.from.row + Math.ceil((chart.from.y + chart.height) / MIN_ROW_PX) }) ?? parseA1(chart.anchor.split(":").pop()!);
			if (!end) continue;
			rows = Math.max(rows, end.row + 1);
			cols = Math.max(cols, end.col + 1);
		}
		return { rows: Math.min(rows, MAX_ROWS), cols: Math.min(cols, MAX_COLS) };
	}

	/** Reads the file's charts after it's been read, and draws them once they're ready, if it's still the latest reading. */
	private async loadCharts(file: TFile, reading: number): Promise<void> {
		let list: ChartResult[] | null;
		let pictures: Picture[] | null = null;
		try {
			const data = await readSheetFile(this.app.vault, file);
			list = hasCharts(data) ? await readChartsInWorker(file.path, data) : [];
			pictures = await readPictures(data, parseXml).catch(() => null);
		} catch {
			list = null;
		}
		const current = this.file === file && reading === this.shown.reading;
		if (current) this.chartsTried = Math.max(this.chartsTried, reading);
		// A chart sheet waiting on this reading says so when it's done, even if its chart couldn't be read.
		const settle = () => {
			if (current && this.chartSheet && !this.editing) this.render();
		};
		// Null when they couldn't be read this time (too slow, or the file was mid-change): what's shown stays.
		if (!list || !current || reading < this.charts.reading) {
			settle();
			return;
		}
		const had = this.charts.list.length + this.pictures.length;
		this.charts = { reading, list };
		this.pictures = pictures ?? [];
		if (!had && !list.length && !this.pictures.length) {
			settle();
			return;
		}
		// A typed cell's text box stays until the edit ends, which draws them.
		if (this.editing) {
			this.chartsWaiting = true;
			return;
		}
		if (this.chartSheet) {
			this.render();
			return;
		}
		const sheet = this.workbook?.sheets[this.sheetIndex];
		if (!sheet) return;
		const size = this.gridSize(sheet);
		if (size.rows !== this.size.rows || size.cols !== this.size.cols) this.render();
		else this.drawCharts(sheet);
	}

	private freeCharts(): void {
		for (const shown of this.chartsShown) {
			shown.free();
			shown.el.remove();
			shown.panes.forEach((p) => p.remove());
		}
		this.chartsShown = [];
		this.chartsWaiting = false;
		this.gridEl?.querySelector(".ingot-charts")?.remove();
	}

	/** Draws the sheet's charts over the grid, each where the file places it. */
	private drawCharts(sheet: Sheet): void {
		this.freeCharts();
		const grid = this.gridEl;
		const charts = this.charts.list.filter((c) => c.sheet === sheet.name && (c.from || c.anchor));
		const pictures = this.pictures.filter((p) => p.sheet === sheet.name);
		if (!grid || (!charts.length && !pictures.length)) return;
		const layer = grid.createDiv({ cls: "ingot-charts" });
		// Pictures first, so charts drawn later lie over them; each is placed as a chart is.
		for (const p of pictures) {
			const el = layer.createDiv({ cls: "ingot-chart ingot-picture" });
			el.setCssStyles({ width: `${p.width}px`, height: `${p.height}px` });
			const url = URL.createObjectURL(new Blob([p.data as Uint8Array<ArrayBuffer>], { type: p.mime }));
			el.createEl("img", { attr: { src: url, alt: p.name ?? "Picture", draggable: "false" } });
			const stand: ChartResult = { part: "", sheet: p.sheet, anchor: null, from: p.from, name: p.name ?? null, title: null, width: p.width, height: p.height, types: [], warnings: [], option: null };
			this.chartsShown.push({ el, chart: stand, free: () => URL.revokeObjectURL(url), panes: [] });
		}
		for (const chart of charts) {
			const el = layer.createDiv({ cls: "ingot-chart", attr: { "aria-label": chart.title ?? chart.name ?? "Chart" } });
			el.setCssStyles({ width: `${chart.width}px`, height: `${chart.height}px` });
			this.chartsShown.push({ el, chart, free: drawChart(el, chart), panes: [] });
			this.chartEditButton(el, chart, sheet);
		}
		this.placeCharts();
	}

	/** Puts each drawn chart at its cell, and as far into it as Excel does, as the grid is laid out now. As in Excel, the
	 *  part of a chart in the frozen rows or columns stays put with them: a copy of it, cut to them, that the browser pins
	 *  itself (on a phone, code that moves it as the grid scrolls falls behind a flick). */
	private placeCharts(): void {
		const grid = this.gridEl, table = grid?.querySelector<HTMLElement>("table.ingot-grid");
		const heads = table?.querySelector("thead tr")?.children, layer = grid?.querySelector<HTMLElement>(".ingot-charts");
		if (!grid || !table || !heads || !layer || !this.chartsShown.length) return;
		// The panes are pinned within the layer, so it spans the whole grid.
		layer.setCssStyles({ width: `${table.offsetLeft + table.offsetWidth}px`, height: `${table.offsetTop + table.offsetHeight}px` });
		const lastRow = this.frozen.rows ? table.querySelector<HTMLElement>("thead tr.is-last-frozen") : null;
		const rowsEnd = lastRow ? table.offsetTop + lastRow.offsetTop + lastRow.offsetHeight : 0;
		const lastCol = this.frozen.cols ? heads[this.frozen.cols] as HTMLElement | undefined : undefined;
		const colsEnd = lastCol ? table.offsetLeft + (this.frozenLefts[this.frozen.cols] ?? lastCol.offsetLeft) + lastCol.offsetWidth : 0;
		// On a wide sheet a chart's column may not be drawn: where columns are comes from their widths instead.
		const lefts = this.colWindow ? this.columnLefts() : null;
		for (const shown of this.chartsShown) {
			const { el, chart } = shown;
			shown.panes.forEach((p) => p.remove());
			shown.panes = [];
			const from = chart.from ?? (() => {
				const at = parseA1(chart.anchor!.split(":")[0]!);
				return at ? { col: at.col, row: at.row, x: 0, y: 0 } : null;
			})();
			const head = from && !lefts ? heads[from.col] as HTMLElement | undefined : undefined;
			const colAt = from ? (lefts ? (from.col < lefts.length - 1 ? { left: lefts[from.col]!, width: lefts[from.col + 1]! - lefts[from.col]! } : null) : head ? { left: head.offsetLeft, width: head.offsetWidth } : null) : null;
			const top = from ? this.rowTop(table, from.row) : null;
			el.toggleClass("is-hidden", !from || !colAt || top === null);
			if (!from || !colAt || top === null) continue;
			// A frozen column header is pinned, so its offset moves as the grid scrolls; where it's pinned doesn't.
			const left = from.col <= this.frozen.cols ? this.frozenLefts[from.col] ?? colAt.left : colAt.left;
			const rowH = table.querySelector<HTMLElement>(`tr[data-row="${from.row}"]`)?.offsetHeight ?? this.window?.rowH ?? 0;
			const x = table.offsetLeft + left + Math.min(from.x, colAt.width), y = top + Math.min(from.y, rowH);
			el.setCssStyles({ marginLeft: `${x}px`, marginTop: `${y}px` });
			const w = el.offsetWidth, h = el.offsetHeight;
			const inRows = y < rowsEnd, inCols = x < colsEnd;
			// Cut to the frozen rows, or columns, or both, and pinned to them.
			const pane = (rows: boolean, cols: boolean) => {
				const p = el.cloneNode(true) as HTMLElement;
				p.removeClass("ingot-chart");
				p.addClass("ingot-chart-pane");
				p.setAttr("aria-hidden", "true");
				// Frozen cells cover the chart's own Edit chart button, so the copy's stands in for it.
				const button = p.querySelector<HTMLElement>(".ingot-chart-edit");
				button?.setAttr("tabindex", "-1");
				button?.addEventListener("click", (evt) => {
					evt.stopPropagation();
					el.querySelector<HTMLElement>(".ingot-chart-edit")?.click();
				});
				p.toggleClass("is-frozen-row", rows);
				p.toggleClass("is-frozen-col", cols);
				p.setCssStyles({
					top: rows ? `${y}px` : "", left: cols ? `${x}px` : "",
					clipPath: `inset(0 ${cols ? Math.max(0, w - (colsEnd - x)) : 0}px ${rows ? Math.max(0, h - (rowsEnd - y)) : 0}px 0)`,
				});
				layer.appendChild(p);
				shown.panes.push(p);
			};
			if (inRows) pane(true, false);
			if (inCols) pane(false, true);
			if (inRows && inCols) pane(true, true);
		}
	}

	/** Where a row starts, down from the top of the grid's scroll box, whether or not a long sheet has drawn it. */
	private rowTop(table: HTMLElement, row: number): number | null {
		const tr = table.querySelector<HTMLElement>(`tr[data-row="${row}"]`);
		if (tr) return table.offsetTop + tr.offsetTop;
		const w = this.window;
		if (!w || row <= this.frozen.rows || row > w.rows) return null;
		return table.offsetTop + w.headH + w.at.top(row);
	}

	private renderGrid(sheet: Sheet, info: HTMLElement): void {
		// A margin of empty cells past the data, to type into.
		const { rows, cols } = this.gridSize(sheet);
		const wide = cols > (Platform.isMobile ? COL_WINDOW_AT_MOBILE : COL_WINDOW_AT);
		const windowed = wide || rows > (Platform.isMobile ? WINDOW_AT_MOBILE : WINDOW_AT);
		const table = this.gridEl!.createEl("table", { cls: "ingot-grid" });
		if (windowed) table.addClass("is-windowed");
		this.widthKey = widthKey(sheet);
		// Rows of a long sheet come and go as the grid scrolls, so its columns get fixed widths instead of fitting the
		// rows on screen; so do a sheet's columns when the file sets their widths.
		if (windowed || sheet.widths?.size) {
			table.addClass("is-fixed");
			const widths = [Math.max(48, String(rows).length * 9 + 18), ...columnWidths(sheet, cols)];
			const group = table.createEl("colgroup");
			for (const w of widths) group.createEl("col", { attr: { style: `width: ${w}px` } });
			table.style.width = `${widths.reduce((a, b) => a + b, 0)}px`;
		}
		this.size = { rows, cols };
		this.frozen = { rows: Math.min(sheet.frozen?.rows ?? 0, rows - 1, 50), cols: Math.min(sheet.frozen?.cols ?? 0, cols - 1, 20) };
		this.frozenLefts = [];
		this.colWindow = wide ? { first: this.frozen.cols + 1, last: Math.min(cols, this.frozen.cols + (Platform.isMobile ? 12 : 30)) } : null;
		const thead = table.createEl("thead");
		this.headRow(thead.createEl("tr"), sheet, rows, cols);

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
			let plain = this.frozen.rows + 1;
			while (sheet.heights?.has(plain) && plain < rows) plain++;
			const sample = this.rowEl(sheet, info, plain, cols);
			body.insertBefore(sample, bottom);
			const rowH = sample.getBoundingClientRect().height;
			sample.remove();
			// A tab in the background hasn't been laid out; measure again once it has.
			this.window = { sheet, info, rows, cols, body, top, bottom, rowH: rowH || 24, headH: thead.getBoundingClientRect().height, first: 0, last: -1, measured: rowH > 0, at: new RowOffsets(shownHeights(sheet), this.frozen.rows, rowH || 24) };
			this.fill();
		}
		if (sheet.cols > MAX_COLS) {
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

	/** A cell's contents and format, and the classes that come from them. */
	private paintCell(td: HTMLElement, sheet: Sheet, cell: Cell | undefined): void {
		td.empty();
		td.removeClass("ingot-uncalculated", "ingot-num", "ingot-err");
		td.removeAttribute("title");
		const ref = td.dataset.ref ?? "";
		const merge = mergeOf(sheet, ref);
		if (merge && merge.anchor !== ref) {
			// A cell under a merge shows nothing, in the merge's fill, with its own borders on the merge's edges.
			const own = this.styleOf(sheet, ref, cell), top = this.styleOf(sheet, merge.anchor, sheet.cells.get(merge.anchor));
			paintStyle(td, own || top ? { fmt: "General", ...own, fill: top?.fill } as CellStyle : undefined);
			mergeEdges(td, merge, ref);
			td.addClass("ingot-merge-cover");
			td.toggleClass("ingot-commented", false);
			return;
		}
		td.removeClass("ingot-merge-cover");
		const look = this.condLook(sheet, ref);
		paintStyle(td, withLook(this.styleOf(sheet, ref, cell), look));
		td.toggleClass("ingot-cf-bar", !!look?.bar);
		if (look?.bar) {
			td.style.setProperty("--ingot-bar", look.bar.color);
			td.style.setProperty("--ingot-bar-to", `${Math.round(look.bar.to * 100)}%`);
		}
		if (merge) mergeEdges(td, merge, ref);
		else td.removeClass("ingot-merge-anchor", "mg-l", "mg-r", "mg-t", "mg-b");
		const comment = sheet.comments?.get(td.dataset.ref ?? "");
		td.toggleClass("ingot-commented", !!comment);
		if (comment) td.setAttr("title", commentText(comment));
		const hyperlink = sheet.hyperlinks?.get(ref);
		td.toggleClass("ingot-hyperlink", !!hyperlink);
		if (hyperlink && !comment) td.setAttr("title", `${hyperlink.tooltip ?? hyperlink.url ?? hyperlink.location}\n${Platform.isMacOS ? "⌘" : "Ctrl"}-click to open`);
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
		if (look?.fmt && typeof cell.value === "number" && !look.hideValue) td.setText(formatNumber(cell.value, look.fmt, this.workbook?.date1904));
		if (look?.hideValue) td.empty();
		if (look?.icon) td.prepend(createSpan({ cls: "ingot-cf-icon", text: look.icon.glyph, attr: { style: `color: ${look.icon.color}` } }));
		if (merge) this.mergeBox(td, merge);
	}

	/** Conditional formatting worked out for the sheet on screen, and the sheet it was worked out for. */
	private cond: { sheet: Sheet; looks: Map<string, CondLook> } | null = null;

	private condLook(sheet: Sheet, ref: string): CondLook | undefined {
		if (!sheet.conditions?.length) return undefined;
		if (this.cond?.sheet !== sheet) this.workOutConditions(sheet);
		return this.cond?.looks.get(ref);
	}

	/**
	 * Works out a sheet's conditional formatting: what can be at once, and its formula rules in the calculation engine,
	 * whose cells are drawn again when they're back.
	 */
	private workOutConditions(sheet: Sheet): void {
		const wb = this.workbook;
		const dxfs = wb?.dxfs ?? [], date1904 = !!wb?.date1904;
		const now = { sheet, looks: conditionalLooks(sheet, dxfs, date1904) };
		this.cond = now;
		const jobs = formulaJobs(sheet);
		const file = this.file;
		if (!jobs.length || !file || !wb) return;
		void this.plugin.editor.evaluate(file, wb, jobs.map((j) => onSheet(j.formula, j.sheet))).then((results) => {
			if (!results || this.cond !== now) return;
			this.cond = { sheet, looks: conditionalLooks(sheet, dxfs, date1904, new Map(jobs.map((j, k) => [j.key, results[k] ?? null]))) };
			this.gridEl?.querySelectorAll<HTMLElement>("td[data-ref]").forEach((td) => {
				if (this.editing?.ref !== td.dataset.ref) this.paintCell(td, sheet, sheet.cells.get(td.dataset.ref!));
			});
			this.applyMarks();
		});
	}

	/** A merge's top-left cell: its contents in a box laid over the whole merge, sized once the grid is laid out. */
	private mergeBox(td: HTMLElement, merge: Merge): void {
		td.addClass("ingot-merge-anchor");
		td.dataset.merge = `${merge.r1},${merge.c1},${merge.r2},${merge.c2}`;
		const box = createDiv({ cls: "ingot-merge-box" });
		const inner = box.createDiv({ cls: "ingot-merge-text" });
		while (td.firstChild) inner.appendChild(td.firstChild);
		td.appendChild(box);
		this.layoutMergesSoon();
	}

	private mergeFrame = 0;

	/** Sizes the boxes of merged cells to the columns and rows they cover, as laid out now. */
	private layoutMergesSoon(): void {
		if (this.mergeFrame) return;
		this.mergeFrame = this.contentEl.win.requestAnimationFrame(() => {
			this.mergeFrame = 0;
			this.layoutMerges();
		});
	}

	private layoutMerges(): void {
		const grid = this.gridEl;
		const heads = grid?.querySelector("thead tr")?.children;
		if (!grid || !heads) return;
		for (const td of Array.from(grid.querySelectorAll<HTMLElement>("td.ingot-merge-anchor"))) {
			const box = td.querySelector<HTMLElement>(":scope > .ingot-merge-box");
			const [r1, c1, r2, c2] = (td.dataset.merge ?? "").split(",").map(Number);
			if (!box || !r1 || !c1 || !r2 || !c2) continue;
			const first = (heads[c1] as HTMLElement | undefined)?.getBoundingClientRect(), last = (heads[Math.min(c2, heads.length - 1)] as HTMLElement | undefined)?.getBoundingClientRect();
			const top = td.getBoundingClientRect();
			let bottom = 0;
			for (let r = r2; r >= r1 && !bottom; r--) {
				const tr = grid.querySelector<HTMLElement>(`tr[data-row="${r}"]`);
				if (tr && tr.getBoundingClientRect().height) bottom = tr.getBoundingClientRect().bottom;
			}
			// Rows of a long sheet that aren't drawn yet are as tall as the grid's usual row.
			const w = this.window;
			if (w && !grid.querySelector(`tr[data-row="${r2}"]`)) bottom = top.top + (w.at.top(r2 + 1) - w.at.top(r1));
			if (!first || !last) continue;
			box.style.width = `${Math.max(last.right - first.left, top.width)}px`;
			box.style.height = `${Math.max((bottom || top.bottom) - top.top, top.height)}px`;
		}
	}

	/** The sheet on screen now: handlers made for an older copy of the workbook act on the current one. */
	private live(sheet: Sheet): Sheet {
		return this.workbook?.sheets[this.sheetIndex] ?? sheet;
	}

	/** The column letters, for the columns drawn. */
	private headRow(head: HTMLElement, sheet: Sheet, rows: number, cols: number): void {
		const corner = head.createEl("th", { cls: "ingot-corner", attr: { "aria-label": "Select all" } });
		corner.onclick = () => this.selectRect(this.live(sheet), { r1: 1, c1: 1, r2: rows, c2: cols });
		this.eachColumn(head, cols, "th", (c) => {
			const th = head.createEl("th", { text: indexToCol(c) });
			if (sheet.hiddenCols?.has(c)) th.addClass("is-hidden-col");
			else if (sheet.hiddenCols?.has(c - 1)) th.addClass("is-after-hidden");
			th.onclick = (evt) => this.selectRect(this.live(sheet), { r1: 1, c1: c, r2: rows, c2: c }, evt.shiftKey);
			if (this.canFormat()) this.addGrip(th, c);
			th.oncontextmenu = (evt) => {
				if (!this.covers({ r1: 1, c1: c, r2: rows, c2: c })) this.selectRect(this.live(sheet), { r1: 1, c1: c, r2: rows, c2: c });
				this.openMenu(this.live(sheet), evt);
			};
		});
	}

	/** Calls `draw` for each column drawn, in order; on a wide sheet, the columns not drawn are one cell spanning them. */
	private eachColumn(tr: HTMLElement, cols: number, tag: "td" | "th", draw: (c: number) => void): void {
		const w = this.colWindow;
		if (!w) {
			for (let c = 1; c <= cols; c++) draw(c);
			return;
		}
		const gap = (n: number) => {
			if (n > 0) tr.createEl(tag, { cls: "ingot-col-gap", attr: { colspan: String(n), "aria-hidden": "true" } });
		};
		const frozen = Math.min(this.frozen.cols, cols);
		for (let c = 1; c <= frozen; c++) draw(c);
		const first = Math.max(w.first, frozen + 1), last = Math.min(w.last, cols);
		gap(first - frozen - 1);
		for (let c = first; c <= last; c++) draw(c);
		gap(cols - last);
	}

	/** Where each column starts, across from the grid's left edge, from the widths it's laid out with. */
	private columnLefts(): number[] {
		const group = this.gridEl?.querySelector("table.ingot-grid > colgroup");
		const lefts: number[] = [];
		if (!group) return lefts;
		let x = 0;
		Array.from(group.children).forEach((col, i) => {
			lefts[i] = x;
			x += parseFloat((col as HTMLElement).style.width) || 0;
		});
		lefts.push(x);
		return lefts;
	}

	/** On a wide sheet, draws the columns now in view (and a margin either side). Whether that changed what's drawn. */
	private fillColumns(): boolean {
		const w = this.window, cw = this.colWindow, grid = this.gridEl;
		if (!w || !cw || !grid) return false;
		const lefts = this.columnLefts();
		if (lefts.length < 2) return false;
		const side = lefts[this.frozen.cols + 1] ?? 0;
		const from = grid.scrollLeft + side, to = grid.scrollLeft + (grid.clientWidth || 1200);
		let firstInView = this.frozen.cols + 1;
		while (firstInView < w.cols && (lefts[firstInView + 1] ?? Infinity) <= from) firstInView++;
		let lastInView = firstInView;
		while (lastInView < w.cols && (lefts[lastInView] ?? Infinity) < to) lastInView++;
		const first = Math.max(this.frozen.cols + 1, firstInView - COL_OVERSCAN), last = Math.min(w.cols, lastInView + COL_OVERSCAN);
		if (first === cw.first && last === cw.last) return false;
		this.colWindow = { first, last };
		const table = grid.querySelector<HTMLElement>("table.ingot-grid"), thead = table?.querySelector("thead");
		const head = thead?.firstElementChild as HTMLElement | null;
		if (!table || !thead || !head) return false;
		head.empty();
		this.headRow(head, w.sheet, w.rows, w.cols);
		this.painted = [];
		for (const tr of Array.from(table.querySelectorAll<HTMLElement>("tr[data-row]"))) {
			const fresh = this.rowEl(w.sheet, w.info, Number(tr.dataset.row), w.cols);
			fresh.className = tr.className;
			tr.replaceWith(fresh);
		}
		this.pinFrozen();
		this.layoutMergesSoon();
		return true;
	}

	private rowEl(sheet: Sheet, info: HTMLElement, r: number, cols: number): HTMLElement {
		const tr = createEl("tr", { attr: { "data-row": String(r) } });
		const h = sheet.heights?.get(r);
		if (h !== undefined) setRowHeight(tr, h);
		if (sheet.hiddenRows?.has(r)) tr.addClass("is-hidden-row");
		const rowHead = tr.createEl("th", { text: String(r) });
		if (sheet.hiddenRows?.has(r - 1) && !sheet.hiddenRows.has(r)) rowHead.addClass("is-after-hidden");
		if (this.canFormat()) this.addRowGrip(rowHead, r);
		rowHead.onclick = (evt) => this.selectRect(this.live(sheet), { r1: r, c1: 1, r2: r, c2: this.size.cols }, evt.shiftKey);
		rowHead.oncontextmenu = (evt) => {
			if (!this.covers({ r1: r, c1: 1, r2: r, c2: this.size.cols })) this.selectRect(this.live(sheet), { r1: r, c1: 1, r2: r, c2: this.size.cols });
			this.openMenu(this.live(sheet), evt);
		};
		const range = this.rangeRect();
		this.eachColumn(tr, cols, "td", (c) => {
			const ref = `${indexToCol(c)}${r}`;
			const cell = sheet.cells.get(ref);
			const td = tr.createEl("td", { attr: { "data-ref": ref, "data-col": String(c) } });
			if (sheet.hiddenCols?.has(c)) td.addClass("is-hidden-col");
			this.paintCell(td, sheet, cell);
			if (ref === this.highlight) td.addClass("is-highlighted");
			if (this.matched.has(ref)) td.addClass("is-match");
			if (range && r >= range.r1 && r <= range.r2 && c >= range.c1 && c <= range.c2) {
				td.addClass("is-in-range");
				this.painted.push(td);
			}
			// Phones have no keyboard to type into a selected cell, so a second tap edits it.
			const tap = () => {
				if (this.editing?.ref === ref) return;
				if (Platform.isMobile && this.highlight === ref && !this.extent && !this.editing) this.startEdit(this.live(sheet), ref);
				else {
					this.select(this.live(sheet), ref, td, info);
					// Tapping another cell ends the edit. (Most browsers do that by themselves; iPhones and iPads don't.)
					this.editing?.finish();
				}
			};
			td.addEventListener("pointerdown", (evt) => {
				this.pressed = null;
				this.touch = null;
				// A finger taps: it's handled as it lifts, below, unless it moved (a scroll).
				if (evt.pointerType !== "mouse") {
					this.touch = { ref, x: evt.clientX, y: evt.clientY, t: evt.timeStamp };
					return;
				}
				// A mouse selects as the button goes down and drags out a range.
				if (evt.button !== 0 || this.editing?.ref === ref) return;
				// Ctrl-click (Cmd on a Mac) follows a hyperlink, as Ctrl-click does in Excel set to that.
				const hyperlink = (evt.metaKey || evt.ctrlKey) && !evt.shiftKey ? this.live(sheet).hyperlinks?.get(ref) : undefined;
				if (hyperlink) {
					evt.preventDefault();
					this.openHyperlink(this.live(sheet), hyperlink);
					return;
				}
				this.pressed = ref;
				if (evt.shiftKey && this.highlight) this.extendTo(this.live(sheet), ref);
				else {
					this.select(this.live(sheet), ref, td, info);
					this.dragging = true;
				}
			});
			// The tap is taken as the finger lifts rather than from the click that usually follows: Obsidian on an iPhone
			// doesn't always send that click.
			td.addEventListener("pointerup", (evt) => {
				const t = this.touch;
				this.touch = null;
				if (!t || t.ref !== ref || evt.pointerType === "mouse") return;
				if (Math.hypot(evt.clientX - t.x, evt.clientY - t.y) > 10 || evt.timeStamp - t.t > 600) return;
				this.pressed = ref;
				tap();
			});
			td.addEventListener("pointercancel", () => { this.touch = null; });
			td.addEventListener("pointerenter", () => {
				if (this.dragging) this.extendTo(this.live(sheet), ref);
			});
			td.onclick = () => {
				// The mouse (or a finger, above) already acted on this cell.
				const pressed = this.pressed;
				this.pressed = null;
				if (pressed === ref) return;
				tap();
			};
			td.oncontextmenu = (evt) => {
				// The text box being typed in has its own menu.
				if (this.editing?.ref === ref) return;
				const p = { r1: r, c1: c, r2: r, c2: c };
				if (!this.covers(p)) this.select(this.live(sheet), ref, td, info);
				this.openMenu(this.live(sheet), evt);
			};
			td.ondblclick = () => this.startEdit(this.live(sheet), ref);
		});
		if (this.frozenLefts.length) this.pinColumns(tr);
		return tr;
	}

	/** On a long sheet, draws the rows now in view (and a margin either side) and drops the rest. */
	private fill(): void {
		const w = this.window, grid = this.gridEl;
		// Dropping the row being typed into would lose the typing; it's redrawn when the edit ends.
		if (!w || !grid || this.editing) return;
		if (!w.measured && grid.clientHeight) {
			let row = w.top.nextElementSibling as HTMLElement | null;
			while (row && row !== w.bottom && w.sheet.heights?.has(Number(row.dataset.row))) row = row.nextElementSibling as HTMLElement | null;
			const h = row && row !== w.bottom ? row.getBoundingClientRect().height : 0;
			if (h) Object.assign(w, { rowH: h, headH: (grid.querySelector("thead") as HTMLElement).getBoundingClientRect().height, measured: true, first: 0, at: new RowOffsets(shownHeights(w.sheet), this.frozen.rows, h) });
		}
		// The body starts right after the frozen rows, which (with the column letters) cover its top as it scrolls.
		const base = this.frozen.rows;
		const y = Math.max(0, grid.scrollTop);
		const firstInView = w.at.rowAt(y, w.rows), lastInView = w.at.rowAt(y + (grid.clientHeight || 800), w.rows);
		const first = Math.max(base + 1, firstInView - OVERSCAN), last = Math.min(w.rows, lastInView + OVERSCAN);
		const columns = this.fillColumns();
		if (first === w.first && last === w.last) {
			if (columns) {
				this.paintMarks();
				this.paintRange();
				this.placeCharts();
			}
			return;
		}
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
		(w.top.firstElementChild as HTMLElement).style.height = `${w.at.top(first)}px`;
		(w.bottom.firstElementChild as HTMLElement).style.height = `${w.at.top(w.rows + 1) - w.at.top(last + 1)}px`;
		w.top.toggleClass("is-empty", first === base + 1);
		w.bottom.toggleClass("is-empty", last === w.rows);
		this.paintMarks();
		this.paintRange();
	}

	/** Scrolls a long sheet so a row is drawn, before looking for its cells. */
	private reveal(row: number, block: "center" | "nearest" = "nearest", col?: number): void {
		const w = this.window, grid = this.gridEl;
		if (!w || !grid) return;
		// A wide sheet's column out of view: scrolled to, so it's drawn.
		const cw = this.colWindow;
		if (cw && col !== undefined && col > this.frozen.cols) {
			const lefts = this.columnLefts(), side = lefts[this.frozen.cols + 1] ?? 0;
			const x = lefts[col] ?? 0, right = lefts[col + 1] ?? x;
			if (block === "center") grid.scrollLeft = Math.max(0, x - side - (grid.clientWidth - side) / 2);
			else if (x < grid.scrollLeft + side) grid.scrollLeft = x - side;
			else if (right > grid.scrollLeft + grid.clientWidth) grid.scrollLeft = right - grid.clientWidth;
		}
		if (row <= this.frozen.rows) {
			this.fill();
			return;
		}
		const y = w.headH + w.at.top(row), h = w.at.top(row + 1) - w.at.top(row);
		if (block === "center") grid.scrollTop = Math.max(0, y - grid.clientHeight / 2);
		else if (y < grid.scrollTop + w.headH) grid.scrollTop = y - w.headH;
		else if (y + h > grid.scrollTop + grid.clientHeight) grid.scrollTop = y + h - grid.clientHeight;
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

	/** Takes back the last change to the file, or puts back the last one taken back. Also on phones, which have no keys for it. */
	undoRedo(redo: boolean): void {
		const file = this.file;
		if (!file) return;
		this.editing?.finish();
		this.refocus = true;
		void (redo ? this.plugin.editor.redo(file) : this.plugin.editor.undo(file)).then((done) => {
			if (!done) new Notice(redo ? "Nothing to redo." : "Nothing to undo.");
		}, (e: Error) => new Notice(`Ingot couldn't ${redo ? "redo" : "undo"}: ${e.message}`));
	}

	private onKey(evt: KeyboardEvent, sheet: Sheet): void {
		// Already handled through the view's scope.
		if (evt.defaultPrevented || this.editing || !this.file) return;
		const mod = evt.metaKey || evt.ctrlKey;
		const key = evt.key.toLowerCase();
		if (mod && (key === "z" || key === "y")) {
			evt.preventDefault();
			this.refocus = true;
			this.undoRedo(key === "y" || evt.shiftKey);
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
			else this.save(this.file, sheet, this.highlight, "");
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
		this.reveal(row, "nearest", col);
		this.extendTo(sheet, ref);
		this.cellEl(ref)?.scrollIntoView({ block: "nearest", inline: "nearest" });
	}

	private move(sheet: Sheet, dRow: number, dCol: number): void {
		const p = this.highlight ? parseA1(this.highlight) : null;
		if (!p) return;
		// Out of a merge from its far side, and past hidden rows and columns, as in Excel.
		const m = mergeOf(sheet, this.highlight!);
		let row = m ? (dRow > 0 ? m.r2 : m.r1) : p.row, col = m ? (dCol > 0 ? m.c2 : m.c1) : p.col;
		const clampR = (r: number) => Math.min(this.size.rows, Math.max(1, r)), clampC = (c: number) => Math.min(this.size.cols, Math.max(1, c));
		row = clampR(row + dRow);
		col = clampC(col + dCol);
		while (dRow && sheet.hiddenRows?.has(row) && clampR(row + dRow) !== row) row = clampR(row + dRow);
		while (dCol && sheet.hiddenCols?.has(col) && clampC(col + dCol) !== col) col = clampC(col + dCol);
		if ((dRow && sheet.hiddenRows?.has(row)) || (dCol && sheet.hiddenCols?.has(col))) return;
		const ref = `${indexToCol(col)}${row}`;
		this.reveal(row, "nearest", col);
		const td = this.cellEl(ref);
		if (!td || !this.infoEl) return;
		this.select(sheet, ref, td, this.infoEl);
		td.scrollIntoView({ block: "nearest", inline: "nearest" });
	}

	/**
	 * Marks the view as being typed in: phones hide the sheet tabs meanwhile. They come back once the keyboard has slid
	 * away: until then Obsidian still leaves room for it, and the tabs would flash up in the middle of the screen.
	 */
	private typing(on: boolean): void {
		window.clearTimeout(this.tabsTimer);
		if (on) this.contentEl.addClass("ingot-is-editing");
		else if (Platform.isPhone) this.tabsTimer = window.setTimeout(() => this.contentEl.removeClass("ingot-is-editing"), 500);
		else this.contentEl.removeClass("ingot-is-editing");
	}

	/** Turns a cell into a text box. `initial` replaces the content (typing on a cell); otherwise it's kept for editing. */
	private startEdit(sheet: Sheet, ref: string, initial?: string): void {
		ref = mergeOf(sheet, ref)?.anchor ?? ref;
		if (this.editing?.ref === ref) return;
		this.editing?.finish();
		if (this.cantChange() || this.refuseLocked(sheet, [ref])) return;
		const td = this.cellEl(ref);
		if (!td || !this.infoEl) return;
		if (this.highlight !== ref) this.select(sheet, ref, td, this.infoEl);
		const file = this.file;
		if (!file) return;
		const draft = this.drafts.get(`${sheet.name}!${ref}`);
		const content = draft ? draftText(draft) : this.editText(sheet.cells.get(ref));
		const layout = this.plugin.editor.layout(file.path);
		let typed = initial !== undefined;
		// A text box of one line would drop a cell's line breaks.
		const lines = initial === undefined ? content.split("\n").length : 1;
		const input = lines > 1 ? createEl("textarea", { cls: "ingot-input", attr: { rows: String(lines), spellcheck: "false" } }) : createEl("input", { cls: "ingot-input", attr: { type: "text", spellcheck: "false" } });
		input.value = content;
		// As the box holds it, so that only what's typed counts as a change.
		const original = initial === undefined ? input.value : content;
		if (initial !== undefined) input.value = initial;
		// The text box lies over the cell, which keeps its size, so the columns don't shift as an edit starts and ends.
		const size = td.getBoundingClientRect();
		td.empty();
		td.setCssStyles({ minWidth: `${size.width}px`, height: `${size.height}px` });
		td.addClass("is-editing");
		td.appendChild(input);
		this.editing = { ref, input, finish: () => finish(true) };
		this.typing(true);
		input.focus();
		input.setSelectionRange(input.value.length, input.value.length);
		const viewport = window.visualViewport;
		// On phones the keyboard takes half the screen; once it's up, bring the cell being edited back into view.
		// A cell already in clear view stays where it is.
		const reveal = () => {
			const box = td.getBoundingClientRect(), grid = this.gridEl?.getBoundingClientRect(), head = this.gridEl?.querySelector("thead tr:last-child > *")?.getBoundingClientRect();
			const bottom = Math.min(grid?.bottom ?? Infinity, viewport?.height ?? Infinity);
			if (td.closest("thead") || (head && box.top >= head.bottom && box.bottom <= bottom - 2 * box.height)) return;
			td.scrollIntoView({ block: "center", inline: "nearest" });
		};
		if (Platform.isMobile) {
			viewport?.addEventListener("resize", reveal, { once: true });
			window.setTimeout(reveal, 400);
		}

		const finish = (save: boolean, dRow = 0, dCol = 0) => {
			if (this.editing?.input !== input) return;
			this.editing = null;
			this.typing(false);
			viewport?.removeEventListener("resize", reveal);
			td.removeClass("is-editing");
			td.setCssStyles({ minWidth: "", height: "" });
			td.scrollLeft = 0; // a box wider than its cell scrolls it
			// Typing back what's on screen still counts when a save under way is about to change it.
			if (save && (input.value !== original || (typed && this.stale()))) {
				// Only another tab on this file can have done that meanwhile.
				if (this.plugin.editor.layout(file.path) !== layout) {
					new Notice(`Rows or columns moved while you were typing, so “${input.value}” wasn't saved.`);
					this.render();
					return;
				}
				td.setText(input.value); // shown until the saved file re-renders the grid
				this.save(file, sheet, ref, input.value);
			} else if (this.drawn !== this.sheetIndex || !this.patch()) {
				this.render();
			} else if (this.chartsWaiting) {
				// Charts read while typing; the grid may need to grow to hold them.
				const now = this.workbook?.sheets[this.sheetIndex], size = now && this.gridSize(now);
				if (now && size && (size.rows !== this.size.rows || size.cols !== this.size.cols)) this.render();
				else if (now) this.drawCharts(now);
			}
			this.gridEl?.focus({ preventScroll: true });
			if (dRow || dCol) this.move(sheet, dRow, dCol);
		};
		// Safari sends the Enter that ends a composition just after it, as if it were any other.
		let composed = -Infinity;
		input.addEventListener("compositionend", (evt) => { composed = evt.timeStamp; });
		(input as HTMLElement).addEventListener("keydown", (evt) => {
			evt.stopPropagation();
			// An input method (Japanese, Chinese) uses Enter, Tab and Escape for itself.
			if (evt.isComposing || evt.timeStamp - composed < 50) return;
			if (evt.key === "Enter" && evt.altKey && lines > 1) {
				evt.preventDefault();
				input.setRangeText("\n", input.selectionStart ?? 0, input.selectionEnd ?? 0, "end");
			} else if (evt.key === "Enter") {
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
		input.addEventListener("input", () => { typed = true; });
		input.addEventListener("blur", () => finish(true));
	}

	/** A cell's content as it's edited. */
	private editText(cell: Cell | undefined): string {
		const wb = this.workbook;
		return editText(cell, wb?.styles?.[cell?.style ?? 0]?.fmt, this.typedContext(cell));
	}

	private typedContext(cell: Cell | undefined): TypedContext {
		const wb = this.workbook;
		return { csv: !!this.file && isCsv(this.file), date1904: wb?.date1904, text: wb?.styles?.[cell?.style ?? 0]?.fmt === "@" };
	}

	private save(file: TFile, sheet: Sheet, ref: string, input: string): void {
		if (this.cantChange() || this.refuseLocked(sheet, [ref]) || this.refuseInvalid(sheet, ref, input)) {
			this.render();
			return;
		}
		this.refocus = true;
		const done = this.keepDrafts(sheet, [{ ref, input }]);
		this.plugin.editor.edit(file, sheet.name, ref, input).catch((e: Error) => {
			new Notice(`Couldn't save ${sheet.name}!${ref}: ${e.message}`);
			this.render();
		}).finally(done);
	}

	/**
	 * Checks what's typed against the cell's data validation, as Excel does: a "stop" check refuses it, a warning or
	 * note only says so. Lists, whole numbers, decimals and text lengths are checked; formulas typed aren't.
	 */
	private refuseInvalid(sheet: Sheet, ref: string, input: string): boolean {
		const v = validationAt(sheet, ref);
		if (!v || v.errorStyle === "none" || input === "" || input.startsWith("=")) return false;
		let ok = true;
		if (v.type === "list") {
			const items = listItems(v, sheet, this.workbook?.sheets ?? [], this.workbook?.names ?? []);
			ok = !items.length || items.some((i) => i.toLowerCase() === input.trim().toLowerCase());
		} else if (v.type === "whole" || v.type === "decimal" || v.type === "textLength") {
			const n = v.type === "textLength" ? input.length : Number(input.trim());
			const bound = (f: string | undefined) => (f !== undefined && /^-?\d+(\.\d+)?$/.test(f.trim()) ? Number(f) : undefined);
			const a = bound(v.formula1), b = bound(v.formula2);
			if (!Number.isFinite(n) || (v.type === "whole" && !Number.isInteger(n))) ok = false;
			else if (a !== undefined) {
				switch (v.operator ?? "between") {
					case "between": ok = b === undefined || (n >= Math.min(a, b) && n <= Math.max(a, b)); break;
					case "notBetween": ok = b === undefined || n < Math.min(a, b) || n > Math.max(a, b); break;
					case "equal": ok = n === a; break;
					case "notEqual": ok = n !== a; break;
					case "greaterThan": ok = n > a; break;
					case "lessThan": ok = n < a; break;
					case "greaterThanOrEqual": ok = n >= a; break;
					case "lessThanOrEqual": ok = n <= a; break;
				}
			}
		} else return false;
		if (ok) return false;
		const message = v.error || (v.type === "list" ? "That isn't one of this cell's choices." : "That value doesn't match the limits set on this cell.");
		new Notice(v.errorStyle === "stop" ? message : `${message} It's saved anyway.`);
		return v.errorStyle === "stop";
	}

	/** A dropdown arrow on the selected cell, when it has a list to pick from (Data › Data Validation › List). */
	private dropdown(sheet: Sheet, ref: string, td: HTMLElement): void {
		this.gridEl?.querySelectorAll(".ingot-dropdown").forEach((el) => el.remove());
		const v = validationAt(sheet, ref);
		const file = this.file;
		if (!v || v.type !== "list" || v.noArrow || !file || isReadOnly(file)) return;
		const items = listItems(v, sheet, this.workbook?.sheets ?? [], this.workbook?.names ?? []);
		if (!items.length) return;
		const button = td.createEl("button", { cls: "ingot-dropdown clickable-icon", attr: { "aria-label": "Choose from the list" } });
		setIcon(button, "chevron-down");
		this.keepEdit(button);
		button.addEventListener("pointerdown", (evt) => evt.stopPropagation());
		button.onclick = (evt) => {
			evt.stopPropagation();
			const menu = new Menu();
			for (const item of items.slice(0, 500)) menu.addItem((i) => i.setTitle(item).setChecked(sheet.cells.get(ref)?.text === item).onClick(() => this.save(file, this.live(sheet), ref, item)));
			const r = button.getBoundingClientRect();
			menu.showAtPosition({ x: r.left, y: r.bottom });
		};
	}

	/** Remembers what's being saved until it's in the sheet on screen; call what's returned once it's been saved, or couldn't be. */
	private keepDrafts(sheet: Sheet, inputs: CellInput[]): () => void {
		for (const i of inputs) this.drafts.set(`${sheet.name}!${i.ref}`, i);
		return () => void this.reloading.finally(() => {
			for (const i of inputs) {
				const key = `${sheet.name}!${i.ref}`;
				if (this.drafts.get(key) === i) this.drafts.delete(key);
			}
		});
	}

	private select(sheet: Sheet, ref: string, td: HTMLElement, info: HTMLElement, keepRange = false): void {
		// A cell under a merge is the merge's top-left cell, as in Excel.
		const merge = mergeOf(sheet, ref);
		if (merge && merge.anchor !== ref) {
			ref = merge.anchor;
			td = this.cellEl(ref) ?? td;
		}
		this.gridEl?.querySelectorAll(".is-highlighted").forEach((el) => el.removeClass("is-highlighted"));
		td.addClass("is-highlighted");
		this.highlight = ref;
		if (sheet.validations) this.dropdown(sheet, ref, td);
		else this.gridEl?.querySelectorAll(".ingot-dropdown").forEach((el) => el.remove());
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
		if (cell?.formula) info.createSpan({ cls: "ingot-formula", text: `=${cell.formula}`, attr: { title: `=${cell.formula}` } });
		const copy = info.createEl("button", { cls: "ingot-copy clickable-icon", attr: { "aria-label": "Copy link to this cell" } });
		setIcon(copy, "link");
		copy.onclick = async () => {
			try {
				await navigator.clipboard.writeText(link);
				new Notice(`Copied ${link}`);
			} catch {
				new Notice(`Couldn't copy the link: ${link}`);
			}
		};
		const hyperlink = sheet.hyperlinks?.get(ref);
		if (hyperlink) {
			const open = info.createEl("button", { cls: "ingot-open-link clickable-icon", attr: { "aria-label": `Open link: ${hyperlink.tooltip ?? hyperlink.url ?? hyperlink.location}` } });
			setIcon(open, "external-link");
			open.onclick = () => this.openHyperlink(sheet, hyperlink);
		}
		if (cell) {
			const trace = info.createEl("button", { cls: "ingot-trace clickable-icon", attr: { "aria-label": "Trace what feeds this cell and what it feeds" } });
			setIcon(trace, "waypoints");
			trace.onclick = () => {
				if (this.file) void this.plugin.showGraph(this.file, { sheet: sheet.name, ref });
			};
		}
		const comment = sheet.comments?.get(ref);
		if (comment) {
			const el = info.createSpan({ cls: "ingot-comment", text: commentText(comment), attr: { title: commentText(comment) } });
			setIcon(el.createSpan({ cls: "ingot-comment-icon", prepend: true }), "message-square");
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

	/**
	 * Follows a cell's hyperlink, as clicking it in Excel does: a web or email address opens in the browser or mail app, a
	 * file in the vault opens in Obsidian, and a place in the workbook (a cell, or a name) is shown.
	 */
	private openHyperlink(sheet: Sheet, link: Hyperlink): void {
		if (link.url) {
			const url = link.url.trim();
			if (/^(https?|mailto):/i.test(url)) {
				window.open(url, "_blank");
				return;
			}
			// A file next to this one ("Budget 2025.xlsx", "../Notes/plan.md"), as Excel writes links to files.
			if (!/^[a-z][\w+.-]*:/i.test(url) && this.file) {
				let path = url.split("#")[0]!;
				try { path = decodeURIComponent(path); } catch { /* as written */ }
				const target = this.app.metadataCache.getFirstLinkpathDest(normalizePath([this.file.parent?.path ?? "", path].filter(Boolean).join("/")), this.file.path)
					?? this.app.metadataCache.getFirstLinkpathDest(path, this.file.path);
				if (target) {
					const at = url.includes("#") ? url.slice(url.indexOf("#")) : "";
					void this.app.workspace.openLinkText(target.path + at, this.file.path);
					return;
				}
			}
			new Notice(`Ingot can't open this link: ${url}`);
			return;
		}
		let at = (link.location ?? "").replace(/^#/, "");
		const name = this.workbook?.names.find((n) => n.name.toLowerCase() === at.toLowerCase());
		if (name) at = name.formula.replace(/^=/, "");
		if (!at.includes("!")) at = `'${sheet.name.replace(/'/g, "''")}'!${at}`;
		this.goTo(at.replace(/\$/g, ""));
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
		this.reveal(r.r1, "nearest", r.c1);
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
			for (const td of Array.from(tr.children) as HTMLElement[]) {
				const c = Number(td.dataset.col);
				if (!c || c < r.c1 || c > r.c2) continue;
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
	private rangeContents(sheet: Sheet, r: Rect, drafts = true): { shown: string[][]; cells: CellInput[][] } {
		const shown: string[][] = [], cells: CellInput[][] = [];
		for (let row = r.r1; row <= r.r2; row++) {
			const s: string[] = [], t: CellInput[] = [];
			for (let col = r.c1; col <= r.c2; col++) {
				const ref = `${indexToCol(col)}${row}`;
				const cell = sheet.cells.get(ref);
				const draft = drafts ? this.drafts.get(`${sheet.name}!${ref}`) : undefined;
				if (draft) {
					s.push(draftText(draft));
					t.push({ ...draft });
					continue;
				}
				s.push(cell ? (cell.value === null && cell.formula ? `=${cell.formula}` : cell.text) : "");
				t.push({ ref, ...this.contents(sheet, ref) });
			}
			shown.push(s);
			cells.push(t);
		}
		return { shown, cells };
	}

	/** What another cell is given to hold the same thing: the formula, or the exact value, with its format. */
	private contents(sheet: Sheet, ref: string): Omit<CellInput, "ref"> {
		const cell = sheet.cells.get(ref);
		const style = cell?.style ?? this.emptyStyle(sheet, ref);
		return cell?.formula ? { input: this.editText(cell), style } : { input: "", value: cell?.value ?? null, style };
	}

	/** The used part of a selection: a whole column selected copies down to the last row with data, not the margin. */
	private usedPart(sheet: Sheet, r: Rect): Rect {
		return { r1: r.r1, c1: r.c1, r2: Math.max(r.r1, Math.min(r.r2, sheet.rows)), c2: Math.max(r.c1, Math.min(r.c2, sheet.cols)) };
	}

	private copyText(sheet: Sheet, cut: boolean, sel = this.selection()): { text: string; html: string } | null {
		if (!sel) return null;
		const r = this.usedPart(sheet, sel);
		const { shown, cells } = this.rangeContents(sheet, r);
		const text = toTsv(shown);
		this.clip = { text, file: this.file?.path ?? "", sheet: sheet.name, r1: r.r1, c1: r.c1, cells, cut };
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
	private async copyToClipboard(sheet: Sheet, cut: boolean, sel: Rect): Promise<void> {
		const out = this.copyText(sheet, cut, sel);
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
		// Cells Ingot copied from this workbook; formats only mean something in the file they came from.
		const own = this.clip && this.clip.file === this.file?.path && sameText(this.clip.text, text) ? this.clip : null;
		// A cut is pasted once: it's let go of first, so that a second paste can't empty what's typed there meanwhile.
		if (own?.cut) this.clip = null;
		let done = false;
		try {
			done = await this.pasteCells(sheet, text, own);
		} catch (e) {
			new Notice(`Couldn't paste: ${(e as Error).message}`);
		}
		if (!done && own?.cut) this.clip ??= own;
	}

	/** False when nothing was pasted and a cut can be tried again. */
	private async pasteCells(sheet: Sheet, text: string, own: XlsxView["clip"]): Promise<boolean> {
		const sel = this.selection();
		if (!sel || !this.file || !text) return false;
		const file = this.file;
		const from = own && this.workbook?.sheets.find((x) => x.name === own.sheet);
		// Pasting empties the cells that were cut, so when it's saved they must still be the ones that were.
		let changed = false;
		const check = !own?.cut ? undefined : (wb: Workbook) => {
			const now = wb.sheets.find((x) => x.name === own.sheet);
			const r = { r1: own.r1, c1: own.c1, r2: own.r1 + own.cells.length - 1, c2: own.c1 + own.cells[0]!.length - 1 };
			if (now && JSON.stringify(this.rangeContents(now, r, false).cells) === JSON.stringify(own.cells)) return;
			changed = true;
			throw new Error("The cells you cut have changed since. Cut them again to move them.");
		};
		const grid: Omit<CellInput, "ref">[][] = own ? own.cells : parseTsv(text).map((r) => r.map((input) => ({ input })));
		const h = grid.length, w = Math.max(...grid.map((r) => r.length));
		if (!h || !w) return false;
		const selH = sel.r2 - sel.r1 + 1, selW = sel.c2 - sel.c1 + 1;
		// A selection that's a whole number of copies of what's pasted gets filled with it, as in Excel.
		const tile = (selH % h === 0 && selW % w === 0 && (selH > h || selW > w));
		const rows = tile ? selH : h, cols = tile ? selW : w;
		if (rows * cols > 200_000) {
			new Notice("That's too much to paste at once in Ingot.");
			return false;
		}
		const pasted = new Map<string, CellInput>();
		for (let r = 0; r < rows; r++) {
			for (let c = 0; c < cols; c++) {
				const cell = grid[r % h]?.[c % w] ?? { input: "" };
				let v = cell.input;
				const row = sel.r1 + r, col = sel.c1 + c;
				if (own && !own.cut && v.startsWith("=")) v = `=${moveFormula(v.slice(1), row - (own.r1 + (r % h)), col - (own.c1 + (c % w)))}`;
				const ref = `${indexToCol(col)}${row}`;
				pasted.set(ref, { ...cell, ref, input: v });
			}
		}
		// A cut moves its cells: what's left behind is emptied, as part of the same step when it's on this sheet.
		const left: CellInput[] = [];
		if (own?.cut) {
			own.cells.forEach((cells, r) => cells.forEach((_, c) => {
				const ref = `${indexToCol(own.c1 + c)}${own.r1 + r}`;
				if (own.sheet !== sheet.name || !pasted.has(ref)) left.push({ ref, input: "" });
			}));
		}
		const sameSheet = !own?.cut || own.sheet === sheet.name;
		this.selectRect(sheet, { r1: sel.r1, c1: sel.c1, r2: sel.r1 + rows - 1, c2: sel.c1 + cols - 1 });
		// Cutting from locked cells is refused before anything is pasted, so a refused cut doesn't turn into a copy.
		if (!sameSheet && from && this.refuseLocked(from, left.map((i) => i.ref))) return false;
		// Nothing is emptied unless the paste was saved.
		if (!(await this.saveMany(sheet, [...(sameSheet ? left : []), ...pasted.values()], check))) return changed;
		if (!sameSheet && own) await this.plugin.editor.editMany(file, own.sheet, left, check).catch((e: Error) => new Notice(`Couldn't empty the cut cells: ${e.message}`));
		return true;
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
	private clearSelection(shown: Sheet): void {
		const sel = this.selection();
		if (sel) this.whenFresh(shown, (sheet) => this.clearCells(sheet, sel));
	}

	private clearCells(sheet: Sheet, sel: Rect): void {
		const inputs: CellInput[] = [];
		for (const ref of sheet.cells.keys()) {
			const p = parseA1(ref);
			if (p && p.row >= sel.r1 && p.row <= sel.r2 && p.col >= sel.c1 && p.col <= sel.c2) inputs.push({ ref, input: "" });
		}
		void this.saveMany(sheet, inputs);
	}

	/** Copies the selection's first row down through it (Ctrl+D), or its first column across (Ctrl+R). */
	private fillSelection(shown: Sheet, down: boolean): void {
		const sel = this.selection();
		if (sel) this.whenFresh(shown, (sheet) => this.fillCells(sheet, sel, down));
	}

	private fillCells(sheet: Sheet, sel: Rect, down: boolean): void {
		const r = this.usedPart(sheet, sel);
		const inputs: CellInput[] = [];
		for (let row = r.r1; row <= sel.r2; row++) {
			for (let col = r.c1; col <= sel.c2; col++) {
				const fromRow = down ? sel.r1 : row, fromCol = down ? col : sel.c1;
				if (fromRow === row && fromCol === col) continue;
				const source = `${indexToCol(fromCol)}${fromRow}`;
				const from = sheet.cells.get(source);
				const cell = this.contents(sheet, source);
				if (from?.formula) cell.input = `=${moveFormula(cell.input.slice(1), row - fromRow, col - fromCol)}`;
				inputs.push({ ...cell, ref: `${indexToCol(col)}${row}` });
			}
		}
		void this.saveMany(sheet, inputs);
	}

	/** The format of a cell with nothing in it. */
	private emptyStyle(sheet: Sheet, ref: string): number {
		const pos = parseA1(ref);
		return sheet.blank?.get(ref) ?? (sheet.protection && pos ? emptyCellStyle(sheet.protection, pos.row, pos.col) : 0);
	}

	/** On a protected sheet, the first locked cell among `refs`, which Excel wouldn't let anyone change. */
	private lockedCell(sheet: Sheet, refs: string[]): string | undefined {
		const p = sheet.protection;
		if (!p) return undefined;
		const styles = this.workbook?.styles ?? [];
		return refs.find((ref) => {
			const style = sheet.cells.get(ref)?.style ?? this.emptyStyle(sheet, ref);
			return !styles[style]?.unlocked;
		});
	}

	/** Refuses, with a notice, to change locked cells on a protected sheet. */
	private refuseLocked(sheet: Sheet, refs: string[]): boolean {
		const ref = this.lockedCell(sheet, refs);
		if (ref) new Notice(`${ref} is locked on a protected sheet. Unprotect the sheet in Excel to change it.`);
		return !!ref;
	}

	/** Refuses, with a notice, a change a protected sheet doesn't allow. */
	private refuseProtected(sheet: Sheet, what: Allowance, doing: string): boolean {
		if (!sheet.protection || sheet.protection.allowed.has(what)) return false;
		new Notice(`This sheet is protected. Unprotect it in Excel to ${doing}.`);
		return true;
	}

	/** Saves several cells; false (after a notice) when they couldn't be. */
	private saveMany(sheet: Sheet, inputs: CellInput[], check?: (wb: Workbook) => void): Promise<boolean> {
		if (!this.file || !inputs.length) return Promise.resolve(false);
		if (this.cantChange() || this.refuseLocked(sheet, inputs.map((i) => i.ref))) {
			this.render();
			return Promise.resolve(false);
		}
		this.refocus = true;
		const done = this.keepDrafts(sheet, inputs);
		return this.plugin.editor.editMany(this.file, sheet.name, inputs, check).then(() => true, (e: Error) => {
			new Notice(`Couldn't save: ${e.message}`);
			this.render();
			return false;
		}).finally(done);
	}

	private openMenu(sheet: Sheet, evt: MouseEvent): void {
		evt.preventDefault();
		this.editing?.finish();
		const sel = this.selection();
		if (!sel) {
			new Notice("Select a cell first.");
			return;
		}
		const menu = new Menu();
		const item = (title: string, icon: string, run: () => void) => menu.addItem((i) => i.setTitle(title).setIcon(icon).onClick(run));
		item("Cut", "scissors", () => this.whenFresh(sheet, (s) => void this.copyToClipboard(s, true, sel)));
		item("Copy", "copy", () => this.whenFresh(sheet, (s) => void this.copyToClipboard(s, false, sel)));
		item("Paste", "clipboard-paste", () => void this.pasteFromClipboard(sheet));
		item("Clear", "eraser", () => this.clearSelection(sheet));
		if (sel.r2 > sel.r1) item("Fill down", "arrow-down-to-line", () => this.fillSelection(sheet, true));
		if (sel.c2 > sel.c1) item("Fill right", "arrow-right-to-line", () => this.fillSelection(sheet, false));
		if (this.canFormat()) item("Format…", "paintbrush", () => this.openFormatMenu(sheet, evt));
		const ref = this.highlight;
		const comment = ref ? sheet.comments?.get(ref) : undefined;
		// A .csv file can't hold comments. A threaded comment (Excel 365) is replied to, edited and resolved as in Excel.
		if (ref && this.canFormat() && comment?.thread) {
			const thread = comment.thread;
			if (!comment.resolved) item("Reply to comment", "reply", () => {
				if (this.refuseProtected(sheet, "objects", "change comments")) return;
				void this.plugin.replyAuthor().then((author) => new ReplyModal(this.app, ref, thread, author, {
					reply: (text, name) => void this.reply(sheet, ref, text, name),
					edit: (id, text) => void this.changeThread(sheet, ref, { edit: id, text }),
					remove: (id) => void this.changeThread(sheet, ref, { delete: id }),
				}).open());
			});
			item(comment.resolved ? "Reopen thread" : "Resolve thread", comment.resolved ? "rotate-ccw" : "check", () => void this.changeThread(sheet, ref, { resolve: !comment.resolved }));
			const first = thread[0]?.id;
			if (first) item("Delete thread", "message-square-x", () => void this.changeThread(sheet, ref, { delete: first }));
		}
		if (ref && this.canFormat() && !comment?.thread) {
			item(comment ? "Edit comment" : "Add comment", "message-square", () => {
				if (!this.refuseProtected(sheet, "objects", "change comments")) new CommentModal(this.app, ref, comment?.text ?? "", (text) => void this.comment(sheet, ref, text.trim() ? text : null)).open();
			});
			if (comment) item("Delete comment", "message-square-x", () => void this.comment(sheet, ref, null));
		}
		this.structureItems(menu, sheet, sel);
		if (sheet.protection && this.file && !isReadOnly(this.file)) {
			menu.addSeparator();
			menu.addItem((i) => i.setTitle("Unprotect sheet").setIcon("lock-open").onClick(() => this.unprotect(sheet)));
		}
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
		// Hide and Unhide. Unhide shows hidden ones among those selected, or right before them (selecting the row or
		// column after a hidden one, as its double line shows).
		if (this.file && !isCsv(this.file)) {
			const near = (hidden: Set<number> | undefined, lo: number, hi: number): number[] => {
				if (!hidden?.size) return [];
				const out: number[] = [];
				for (let k = lo; k <= hi; k++) if (hidden.has(k)) out.push(k);
				for (let k = lo - 1; k >= 1 && hidden.has(k); k--) out.push(k);
				return out;
			};
			const hideItem = (title: string, axis: "row" | "col", lines: number[], hide: boolean) => menu.addItem((i) => i.setTitle(title).setIcon(hide ? "eye-off" : "eye").onClick(() => void this.hideLines(sheet, axis, lines, hide)));
			const range = (lo: number, hi: number) => Array.from({ length: hi - lo + 1 }, (_, k) => lo + k);
			menu.addSeparator();
			if (!wholeCols) {
				hideItem(rows === 1 ? `Hide row ${sel.r1}` : `Hide rows ${sel.r1}–${sel.r2}`, "row", range(sel.r1, sel.r2), true);
				const shown = near(sheet.hiddenRows, sel.r1, sel.r2);
				if (shown.length) hideItem(`Unhide ${n(shown.length, "row", "rows")}`, "row", shown, false);
			}
			if (!wholeRows) {
				hideItem(cols === 1 ? `Hide column ${indexToCol(sel.c1)}` : `Hide columns ${indexToCol(sel.c1)}–${indexToCol(sel.c2)}`, "col", range(sel.c1, sel.c2), true);
				const shown = near(sheet.hiddenCols, sel.c1, sel.c2);
				if (shown.length) hideItem(`Unhide ${n(shown.length, "column", "columns")}`, "col", shown, false);
			}
		}
		menu.addSeparator();
		const a = parseA1(this.highlight ?? "");
		if (a && (a.row > 1 || a.col > 1)) {
			const what = [a.row > 1 ? `${a.row - 1 === 1 ? "row" : `${a.row - 1} rows`} above` : "", a.col > 1 ? `${a.col - 1 === 1 ? "column" : `${a.col - 1} columns`} left` : ""].filter(Boolean).join(" and ");
			menu.addItem((i) => i.setTitle(`Freeze ${what}`).setIcon("snowflake").onClick(() => void this.freeze(sheet, a.row - 1, a.col - 1)));
		}
		if (this.frozen.rows || this.frozen.cols) menu.addItem((i) => i.setTitle("Unfreeze").setIcon("snowflake").onClick(() => void this.freeze(sheet, 0, 0)));
	}

	/** Unprotect Sheet, as in Excel: asks for the sheet's password, if it has one, and takes the protection away. */
	private unprotect(sheet: Sheet): void {
		const file = this.file, p = sheet.protection;
		if (!file || !p) return;
		const run = () => {
			this.refocus = true;
			void this.plugin.editor.replace(file, (before) => unprotectSheet(before, sheet.name, parseXml, serialize)).catch((e: Error) => new Notice(`Couldn't unprotect ${sheet.name}: ${e.message}`));
		};
		if (p.password.kind === "none") {
			run();
			return;
		}
		if (!checkablePassword(p.password)) {
			new Notice(`${sheet.name}'s password is kept in a way Ingot can't check. Unprotect it in Excel.`);
			return;
		}
		new SheetPasswordModal(this.app, sheet.name, (password) => !!sheetPasswordMatches(p.password, password), run).open();
	}

	/** Hides rows or columns, or shows them again, as one undo step. */
	private async hideLines(sheet: Sheet, axis: "row" | "col", lines: number[], hide: boolean): Promise<void> {
		this.editing?.finish();
		if (!this.file || this.cantChange()) return;
		const what = axis === "row" ? "rows" : "columns";
		if (this.refuseProtected(sheet, axis === "row" ? "formatRows" : "formatColumns", `${hide ? "hide" : "unhide"} ${what}`)) return;
		this.refocus = true;
		try {
			// Rows hidden or shown change what SUBTOTAL(109) and the like add up, as in Excel.
			await this.plugin.editor.replace(this.file, async (before) => {
				const after = await setHidden(before, sheet.name, axis, lines, hide, parseXml, serialize);
				return axis === "row" ? this.plugin.editor.afterHiding(after) : after;
			});
		} catch (e) {
			new Notice(`Couldn't ${hide ? "hide" : "unhide"} ${what}: ${(e as Error).message}`);
		}
	}

	private async freeze(sheet: Sheet, rows: number, cols: number): Promise<void> {
		if (!this.file || this.cantChange()) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => setFrozen(before, sheet.name, rows, cols, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't freeze: ${(e as Error).message}`);
		}
	}

	/** Inserts or deletes rows or columns in the file, as one undo step. */
	private async restructure(sheet: Sheet, shift: Shift): Promise<void> {
		this.editing?.finish();
		if (!this.file || this.cantChange()) return;
		const p = sheet.protection;
		if (p) {
			const what = shift.axis === "row" ? "rows" : "columns";
			const allowance: Allowance = `${shift.count > 0 ? "insert" : "delete"}${shift.axis === "row" ? "Rows" : "Columns"}`;
			if (this.refuseProtected(sheet, allowance, `${shift.count > 0 ? "insert" : "delete"} ${what}`)) return;
			// Excel deletes a row or column of a protected sheet only when every cell in it is unlocked.
			if (shift.count < 0) {
				const styles = this.workbook?.styles ?? [];
				const unlocked = (style: number) => !!styles[style]?.unlocked;
				for (let n = shift.at; n < shift.at - shift.count; n++) {
					const cells = [...sheet.cells.entries(), ...(sheet.blank?.entries() ?? [])]
						.filter(([ref]) => { const pos = parseA1(ref); return pos && (shift.axis === "row" ? pos.row : pos.col) === n; })
						.map(([, v]) => (typeof v === "number" ? v : v.style ?? 0));
					if (!wholeLineUnlocked(p, shift.axis, n, cells, unlocked)) {
						new Notice(`This sheet is protected and ${shift.axis === "row" ? "row" : "column"} ${shift.axis === "row" ? n : indexToCol(n)} has locked cells. Unprotect it in Excel to delete it.`);
						return;
					}
				}
			}
		}
		this.refocus = true;
		const clip = this.clip;
		try {
			await this.plugin.editor.replace(this.file, (before) => shiftStructure(before, shift, parseXml, serialize), shift);
			// What was copied isn't where it was any more.
			if (this.clip === clip) this.clip = null;
		} catch (e) {
			new Notice(e instanceof StructureError ? e.message : `Couldn't change ${sheet.name}: ${(e as Error).message}`);
		}
	}

	/** Formatting and column widths are saved in workbooks; a .csv file holds only values. */
	private canFormat(): boolean {
		return !!this.file && !isCsv(this.file) && !isReadOnly(this.file);
	}

	/** A cell's format from the workbook's style list. */
	private styleOf(sheet: Sheet, ref: string, cell?: Cell): CellStyle | undefined {
		const s = (cell ?? sheet.cells.get(ref))?.style ?? sheet.blank?.get(ref);
		return s === undefined ? undefined : this.workbook?.styles?.[s];
	}

	/** The selected cells to format. A whole row or column is formatted as far as the sheet's data goes. */
	private formatRect(sheet: Sheet, sel = this.selection()): Rect | null {
		if (!sel) return null;
		const r2 = sel.r1 === 1 && sel.r2 >= this.size.rows ? Math.max(sheet.rows, 1) : sel.r2;
		const c2 = sel.c1 === 1 && sel.c2 >= this.size.cols ? Math.max(sheet.cols, 1) : sel.c2;
		return { r1: sel.r1, c1: sel.c1, r2: Math.max(r2, sel.r1), c2: Math.max(c2, sel.c1) };
	}

	private toggleFormat(sheet: Sheet, what: "bold" | "italic" | "underline" | "strike"): void {
		if (!this.canFormat()) {
			new Notice("A .csv file holds only values, so it can't keep formatting. To format it, convert it to .xlsx from the file's menu.");
			return;
		}
		const sel = this.selection(), active = this.highlight ?? "";
		this.whenFresh(sheet, (s) => void this.format(s, { [what]: !this.styleOf(s, active)?.[what] }, sel));
	}

	/** Changes the selected cells' format in the file, as one undo step. */
	private async format(sheet: Sheet, change: FormatChange, sel = this.selection()): Promise<void> {
		const rect = this.formatRect(sheet, sel);
		if (!this.file || !rect) {
			new Notice("Select a cell first.");
			return;
		}
		if (this.cantChange() || this.refuseProtected(sheet, "formatCells", "format cells")) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => applyFormat(before, sheet.name, rect, change, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't format: ${(e as Error).message}`);
		}
	}

	/** Sets a cell's comment, or deletes it when `text` is null. */
	private async comment(sheet: Sheet, ref: string, text: string | null): Promise<void> {
		if (!this.file || this.cantChange()) return;
		if (this.refuseProtected(sheet, "objects", "change comments")) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => setComment(before, sheet.name, ref, text, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't change the comment: ${(e as Error).message}`);
		}
	}

	/** Adds a reply to a cell's threaded comment, and remembers the name it was signed with. */
	private async reply(sheet: Sheet, ref: string, text: string, author: string): Promise<void> {
		if (!this.file || this.cantChange("comments")) return;
		if (this.refuseProtected(sheet, "objects", "change comments")) return;
		this.refocus = true;
		try {
			await this.plugin.saveSettings({ replyAuthor: author });
			await this.plugin.editor.replace(this.file, (before) => replyToThread(before, sheet.name, ref, text, author, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't add the reply: ${(e as Error).message}`);
		}
	}

	/** Edits, deletes or resolves a cell's threaded comment. */
	private async changeThread(sheet: Sheet, ref: string, change: ThreadChange): Promise<void> {
		if (!this.file || this.cantChange("comments")) return;
		if (this.refuseProtected(sheet, "objects", "change comments")) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => changeThread(before, sheet.name, ref, change, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't change the comment: ${(e as Error).message}`);
		}
	}

	private openFormatMenu(sheet: Sheet, evt: MouseEvent): void {
		evt.preventDefault();
		this.editing?.finish();
		if (!this.selection()) {
			new Notice("Select a cell first.");
			return;
		}
		const cur = this.styleOf(sheet, this.highlight ?? "");
		const menu = new Menu();
		const item = (title: string, icon: string, run: () => void, checked?: boolean) => menu.addItem((i) => {
			i.setTitle(title).setIcon(icon).onClick(run);
			if (checked !== undefined) i.setChecked(checked);
		});
		item("Bold", "bold", () => void this.format(sheet, { bold: !cur?.bold }), !!cur?.bold);
		item("Italic", "italic", () => void this.format(sheet, { italic: !cur?.italic }), !!cur?.italic);
		item("Underline", "underline", () => void this.format(sheet, { underline: !cur?.underline }), !!cur?.underline);
		item("Strikethrough", "strikethrough", () => void this.format(sheet, { strike: !cur?.strike }), !!cur?.strike);
		menu.addSeparator();
		item("Align left", "align-left", () => void this.format(sheet, { align: cur?.align === "left" ? null : "left" }), cur?.align === "left");
		item("Align center", "align-center", () => void this.format(sheet, { align: cur?.align === "center" ? null : "center" }), cur?.align === "center");
		item("Align right", "align-right", () => void this.format(sheet, { align: cur?.align === "right" ? null : "right" }), cur?.align === "right");
		item("Wrap text", "wrap-text", () => void this.format(sheet, { wrap: !cur?.wrap }), !!cur?.wrap);
		menu.addSeparator();
		item("Number format…", "hash", () => this.openPicker(evt, NUMBER_FORMATS.map(([t, f]) => ({ title: t, checked: (cur?.fmt ?? "General") === f, run: () => void this.format(sheet, { numFmt: f }) }))));
		item("More decimals", "plus", () => void this.format(sheet, { numFmt: adjustDecimals(cur?.fmt ?? "General", 1) }));
		item("Fewer decimals", "minus", () => void this.format(sheet, { numFmt: adjustDecimals(cur?.fmt ?? "General", -1) }));
		menu.addSeparator();
		item("Text color…", "baseline", () => this.openPicker(evt, [
			{ title: "Automatic", checked: !cur?.color, run: () => void this.format(sheet, { color: null }) },
			...TEXT_COLORS.map(([t, c]) => ({ title: t, color: c, checked: cur?.color === c, run: () => void this.format(sheet, { color: c }) })),
		]));
		item("Fill color…", "paint-bucket", () => this.openPicker(evt, [
			{ title: "No fill", checked: !cur?.fill, run: () => void this.format(sheet, { fill: null }) },
			...FILL_COLORS.map(([t, c]) => ({ title: t, color: c, checked: cur?.fill === c, run: () => void this.format(sheet, { fill: c }) })),
		]));
		item("Borders…", "square-dashed", () => this.openPicker(evt, BORDERS.map(([t, b]) => ({ title: t, checked: false, run: () => void this.format(sheet, { borders: b }) }))));
		item("Font size…", "a-large-small", () => {
			const base = cur?.baseSize ?? this.workbook?.styles?.[0]?.baseSize ?? 11;
			const now = cur?.size ?? base;
			this.openPicker(evt, FONT_SIZES.map((pt) => ({ title: pt === base ? `${pt} (usual)` : String(pt), checked: now === pt, run: () => void this.format(sheet, { size: pt === base ? null : pt }) })));
		});
		item("Font…", "type", () => {
			const styles = this.workbook?.styles ?? [];
			const base = cur?.baseFont ?? styles[0]?.baseFont ?? "Calibri";
			const now = cur?.font ?? base;
			// The workbook's own fonts first, then common ones.
			const names = [...new Set([base, ...styles.map((s) => s.font).filter((f): f is string => !!f), ...FONT_NAMES])];
			this.openPicker(evt, names.map((name) => ({ title: name === base ? `${name} (usual)` : name, checked: now === name, run: () => void this.format(sheet, { font: name === base ? null : name }) })));
		});
		menu.addSeparator();
		item("Clear formatting", "eraser", () => void this.format(sheet, { clear: true }));
		menu.showAtMouseEvent(evt);
	}

	/** A second menu at the same place, for choosing a number format or colour. */
	private openPicker(evt: MouseEvent, choices: { title: string; checked: boolean; color?: string; run: () => void }[]): void {
		const menu = new Menu();
		for (const c of choices) {
			menu.addItem((i) => {
				i.setTitle(c.title).setChecked(c.checked).onClick(c.run);
				if (c.color) {
					i.setIcon("square");
					// The swatch: the menu item's icon, coloured in. Its element isn't in Obsidian's API, so this is best effort.
					const icon = (i as unknown as { iconEl?: HTMLElement }).iconEl;
					icon?.setCssProps({ color: c.color, fill: c.color });
				}
			});
		}
		window.setTimeout(() => menu.showAtMouseEvent(evt), 0);
	}

	/** A handle on a column letter's right edge: drag it to change the column's width, double-click to fit the contents. */
	private addGrip(th: HTMLElement, c: number): void {
		const grip = th.createDiv({ cls: "ingot-col-grip", attr: { "aria-label": `Resize column ${indexToCol(c)}` } });
		grip.addEventListener("click", (evt) => evt.stopPropagation());
		grip.addEventListener("pointerdown", (evt) => {
			if (evt.button !== 0) return;
			evt.preventDefault();
			evt.stopPropagation();
			const table = th.closest("table");
			const sheet = this.currentSheet();
			if (!table || !sheet) return;
			const cols = this.fixColumns(table);
			const col = cols[c];
			if (!col) return;
			const startX = evt.clientX, start = th.getBoundingClientRect().width;
			let width = start;
			grip.setPointerCapture(evt.pointerId);
			grip.addClass("is-dragging");
			const move = (e: PointerEvent) => {
				width = Math.max(16, Math.round(start + e.clientX - startX));
				col.style.width = `${width}px`;
				table.style.width = `${cols.reduce((a, el) => a + parseFloat(el.style.width || "0"), 0)}px`;
				this.layoutMergesSoon();
			};
			const end = () => {
				grip.removeEventListener("pointermove", move);
				grip.removeEventListener("pointerup", end);
				grip.removeEventListener("pointercancel", end);
				grip.removeClass("is-dragging");
				this.pinFrozen();
				if (Math.abs(width - start) >= 2) void this.resizeColumns(sheet, c, width);
			};
			grip.addEventListener("pointermove", move);
			grip.addEventListener("pointerup", end);
			grip.addEventListener("pointercancel", end);
		});
		grip.addEventListener("dblclick", (evt) => {
			evt.stopPropagation();
			const sheet = this.currentSheet();
			if (sheet) void this.resizeColumns(sheet, c, fitWidth(sheet, c));
		});
	}

	/** A handle on a row number's bottom edge: drag it to change the row's height, double-click to fit the contents. */
	private addRowGrip(th: HTMLElement, r: number): void {
		const grip = th.createDiv({ cls: "ingot-row-grip", attr: { "aria-label": `Resize row ${r}` } });
		grip.addEventListener("click", (evt) => evt.stopPropagation());
		grip.addEventListener("pointerdown", (evt) => {
			if (evt.button !== 0) return;
			evt.preventDefault();
			evt.stopPropagation();
			const tr = th.parentElement;
			const sheet = this.currentSheet();
			if (!tr || !sheet) return;
			const startY = evt.clientY, start = Math.round(tr.getBoundingClientRect().height);
			let height = start;
			grip.setPointerCapture(evt.pointerId);
			grip.addClass("is-dragging");
			const move = (e: PointerEvent) => {
				height = Math.max(4, Math.round(start + e.clientY - startY));
				setRowHeight(tr, height);
				this.layoutMergesSoon();
			};
			const end = () => {
				grip.removeEventListener("pointermove", move);
				grip.removeEventListener("pointerup", end);
				grip.removeEventListener("pointercancel", end);
				grip.removeClass("is-dragging");
				this.pinFrozen();
				if (Math.abs(height - start) >= 2) void this.resizeRows(sheet, r, height);
			};
			grip.addEventListener("pointermove", move);
			grip.addEventListener("pointerup", end);
			grip.addEventListener("pointercancel", end);
		});
		grip.addEventListener("dblclick", (evt) => {
			evt.stopPropagation();
			const sheet = this.currentSheet();
			if (sheet) void this.resizeRows(sheet, r, null);
		});
	}

	/** Saves a row's height (null: fit the contents); when the row is one of several selected whole rows, all of them get it. */
	private async resizeRows(sheet: Sheet, r: number, px: number | null): Promise<void> {
		if (!this.file) return;
		if (this.cantChange() || this.refuseProtected(sheet, "formatRows", "change row heights")) {
			this.render();
			return;
		}
		const sel = this.selection();
		const rows = sel && sel.c1 === 1 && sel.c2 >= this.size.cols && r >= sel.r1 && r <= sel.r2 ? Array.from({ length: sel.r2 - sel.r1 + 1 }, (_, i) => sel.r1 + i) : [r];
		try {
			await this.plugin.editor.replace(this.file, (before) => setRowHeights(before, sheet.name, rows, px, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't resize: ${(e as Error).message}`);
			this.render();
		}
	}

	/** Gives the grid fixed column widths, as laid out now, so one column can be dragged wider. Returns the columns. */
	private fixColumns(table: HTMLTableElement): HTMLElement[] {
		let group = table.querySelector("colgroup");
		if (!group) {
			const heads = Array.from(table.querySelectorAll<HTMLElement>("thead tr:first-child > th"));
			const widths = heads.map((h) => Math.round(h.getBoundingClientRect().width));
			group = createEl("colgroup");
			for (const w of widths) group.createEl("col", { attr: { style: `width: ${w}px` } });
			table.prepend(group);
			table.style.width = `${widths.reduce((a, b) => a + b, 0)}px`;
			table.addClass("is-fixed");
		}
		return Array.from(group.children) as HTMLElement[];
	}

	/** Saves a column's width; when the column is one of several selected whole columns, all of them get it. */
	private async resizeColumns(sheet: Sheet, c: number, px: number): Promise<void> {
		if (!this.file) return;
		if (this.cantChange() || this.refuseProtected(sheet, "formatColumns", "change column widths")) {
			this.render();
			return;
		}
		const sel = this.selection();
		const cols = sel && sel.r1 === 1 && sel.r2 >= this.size.rows && c >= sel.c1 && c <= sel.c2 ? Array.from({ length: sel.c2 - sel.c1 + 1 }, (_, i) => sel.c1 + i) : [c];
		try {
			await this.plugin.editor.replace(this.file, (before) => setColumnWidths(before, sheet.name, cols, px, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't resize: ${(e as Error).message}`);
			this.render();
		}
	}

	private openFind(): void {
		if (!this.workbook || this.chartSheet) return;
		this.find ??= new FindBar(this.contentEl, this.gridEl, this.findHost());
		this.find.focus();
	}

	private findHost() {
		return {
			workbook: () => this.workbook,
			show: (m: Match) => {
				const sheet = this.workbook?.sheets[m.sheet];
				if (!sheet) return;
				this.highlight = m.ref;
				this.extent = null;
				if (m.sheet !== this.sheetIndex || this.chartSheet) {
					this.sheetIndex = m.sheet;
					this.chartSheet = null;
					this.render();
				}
				this.reveal(m.row, "center", m.col);
				const td = this.cellEl(m.ref);
				if (td && this.infoEl) this.select(sheet, m.ref, td, this.infoEl);
				td?.scrollIntoView({ block: "nearest", inline: "nearest" });
			},
			mark: (matches: Match[]) => {
				this.matched = new Set(matches.filter((m) => m.sheet === this.sheetIndex).map((m) => m.ref));
				this.gridEl?.querySelectorAll(".is-match").forEach((el) => el.removeClass("is-match"));
				for (const ref of this.matched) this.cellEl(ref)?.addClass("is-match");
			},
			replace: (index: number, refs: string[], query: string, replacement: string) => {
				const shown = this.workbook?.sheets[index];
				if (shown) this.whenFresh(shown, (sheet) => {
					if (!this.file) return;
					const inputs: CellInput[] = [];
					for (const ref of refs) {
						const cell = sheet.cells.get(ref);
						// Text stays text, even when what's left of it looks like a number.
						const text = typeof cell?.value === "string" && !cell.formula ? cell.value : null;
						const before = text ?? this.editText(cell);
						const after = replaceAll(before, query, replacement);
						if (after !== before) inputs.push({ ref, input: after, ...(text !== null ? { value: after } : {}) });
					}
					if (!inputs.length) {
						new Notice("Nothing to replace: the matches are in what the cells show, not what was typed.");
						return;
					}
					if (this.cantChange() || this.refuseLocked(sheet, inputs.map((i) => i.ref))) return;
					void this.plugin.editor.editMany(this.file, sheet.name, inputs).then(() => new Notice(`Replaced ${inputs.length} ${inputs.length === 1 ? "cell" : "cells"}.`), (e: Error) => new Notice(`Couldn't replace: ${e.message}`));
				});
			},
			close: () => {
				this.find?.el.remove();
				this.find = null;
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

/**
 * Column widths in pixels: as the file sets them, otherwise the sheet's default width, otherwise guessed from the
 * longest text in each column, within the grid's usual 64–320 pixels.
 */
const widthCache = new WeakMap<Sheet, number[]>();

function columnWidths(sheet: Sheet, cols: number): number[] {
	const cached = widthCache.get(sheet);
	if (cached?.length === cols) return cached;
	const longest = textLengths(sheet, cols);
	const widths = longest.slice(1).map((n, i) => (sheet.hiddenCols?.has(i + 1) ? 0 : sheet.widths?.get(i + 1) ?? sheet.defaultWidth ?? Math.min(320, Math.max(64, n * 7 + 18))));
	widthCache.set(sheet, widths);
	return widths;
}

/** The longest text in each column, in characters, indexed from 1. */
function textLengths(sheet: Sheet, cols: number): number[] {
	const longest = new Array<number>(cols + 1).fill(0);
	for (const [ref, cell] of sheet.cells) {
		const c = parseA1(ref)?.col ?? 0;
		if (c <= cols) longest[c] = Math.max(longest[c]!, (cell.value === null && cell.formula ? cell.formula.length + 1 : cell.text.length));
	}
	return longest;
}

/** A width that fits a column's longest text, for double-clicking its edge. */
function fitWidth(sheet: Sheet, c: number): number {
	return Math.min(640, Math.max(40, (textLengths(sheet, c)[c] ?? 0) * 7 + 20));
}

/** What the file says about a sheet's column widths and row heights, to tell when they change. */
function widthKey(sheet: Sheet): string {
	return `${sheet.defaultWidth ?? ""}|${sheet.widths ? [...sheet.widths].join(";") : ""}|${sheet.heights ? [...sheet.heights].join(";") : ""}`;
}

/** Draws a row at a height in pixels; a short one loses its cells' padding so it can be that short. */
function setRowHeight(tr: HTMLElement, h: number): void {
	tr.style.height = `${h}px`;
	tr.addClass("ingot-sized");
	tr.toggleClass("ingot-short", h < SHORT_ROW);
	tr.style.setProperty("--ingot-row-h", `${h}px`);
}

/** Shows a cell's format: font, colours and alignment. Colours that would vanish against the theme are left out. */
const heightMaps = new WeakMap<Sheet, Map<number, number> | undefined>();

/** Row heights as drawn: hidden rows take no room. */
function shownHeights(sheet: Sheet): Map<number, number> | undefined {
	if (!sheet.hiddenRows?.size) return sheet.heights;
	if (!heightMaps.has(sheet)) {
		const map = new Map(sheet.heights);
		for (const r of sheet.hiddenRows) map.set(r, 0);
		heightMaps.set(sheet, map);
	}
	return heightMaps.get(sheet);
}

/** A cell's format with what conditional formatting changes about it laid over. */
function withLook(style: CellStyle | undefined, look: CondLook | undefined): CellStyle | undefined {
	if (!look) return style;
	const out: CellStyle = { fmt: "General", baseSize: 11, ...style };
	for (const k of ["fill", "color", "bold", "italic", "underline", "strike"] as const) {
		const v = look[k];
		if (v === false) delete out[k];
		else if (v !== undefined) (out as unknown as Record<string, unknown>)[k] = v;
	}
	if (look.border) out.border = { ...out.border, ...look.border };
	return out;
}

/** A merge as the cells it covers, with its top-left cell. */
type Merge = { r1: number; c1: number; r2: number; c2: number; anchor: string };

const mergeMaps = new WeakMap<Sheet, Map<string, Merge>>();

/** The merge a cell is part of, if any. Only the part of a huge merge that can be drawn is looked up. */
function mergeOf(sheet: Sheet, ref: string): Merge | undefined {
	if (!sheet.merges?.length) return undefined;
	let map = mergeMaps.get(sheet);
	if (!map) {
		map = new Map();
		let budget = 2_000_000;
		for (const m of sheet.merges) {
			const merge = { ...m, anchor: `${indexToCol(m.c1)}${m.r1}` };
			for (let r = m.r1; r <= Math.min(m.r2, m.r1 + 5000) && budget > 0; r++) {
				for (let c = m.c1; c <= Math.min(m.c2, m.c1 + MAX_COLS) && budget > 0; c++, budget--) map.set(`${indexToCol(c)}${r}`, merge);
			}
		}
		mergeMaps.set(sheet, map);
	}
	return map.get(ref);
}

/** Hides the grid's lines inside a merge. */
function mergeEdges(td: HTMLElement, m: Merge, ref: string): void {
	const p = parseA1(ref);
	if (!p) return;
	td.toggleClass("mg-l", p.col > m.c1);
	td.toggleClass("mg-r", p.col < m.c2);
	td.toggleClass("mg-t", p.row > m.r1);
	td.toggleClass("mg-b", p.row < m.r2);
	const st = td.style;
	if (p.col > m.c1) st.removeProperty("--ingot-b-left");
	if (p.col < m.c2) st.removeProperty("--ingot-b-right");
	if (p.row > m.r1) st.removeProperty("--ingot-b-top");
	if (p.row < m.r2) st.removeProperty("--ingot-b-bottom");
}

function paintStyle(td: HTMLElement, s: CellStyle | undefined): void {
	const st = td.style;
	st.fontWeight = s?.bold ? "bold" : "";
	st.fontStyle = s?.italic ? "italic" : "";
	st.textDecoration = [s?.underline ? "underline" : "", s?.strike ? "line-through" : ""].filter(Boolean).join(" ");
	st.textAlign = s?.align ?? "";
	td.toggleClass("ingot-wrap", !!s?.wrap);
	st.backgroundColor = s?.fill ?? "";
	td.toggleClass("ingot-filled", !!s?.fill);
	let color = s?.color ?? "";
	if (s?.fill) color ||= luminance(s.fill) > 0.4 ? "#000000" : "#ffffff";
	else if (color) {
		// Black text in a dark theme, or white text in a light one, can't be read without its fill.
		const l = luminance(color), dark = td.doc.body.hasClass("theme-dark");
		if ((dark && l < 0.12) || (!dark && l > 0.85)) color = "";
	}
	st.color = color;
	st.fontSize = s?.size && s.baseSize ? `${Math.round((s.size / s.baseSize) * 1000) / 1000}em` : "";
	// A font the device doesn't have falls back to the theme's.
	st.fontFamily = s?.font ? `"${s.font.replace(/["\\]/g, "")}", var(--font-text)` : "";
	if (s?.diagonal) {
		const { up, down, line } = s.diagonal;
		const [width] = BORDER_LINES[line.style] ?? [1];
		const color = lineColor(line, td, !!s.fill);
		// A corner-to-corner gradient whose middle stripe is the line: "to top right" runs it from top left to bottom right.
		const stripe = (dir: string) => `linear-gradient(${dir}, transparent calc(50% - ${width / 2}px), ${color} calc(50% - ${width / 2}px), ${color} calc(50% + ${width / 2}px), transparent calc(50% + ${width / 2}px))`;
		st.setProperty("--ingot-diagonal", [down ? stripe("to top right") : "", up ? stripe("to bottom right") : ""].filter(Boolean).join(", "));
	} else st.removeProperty("--ingot-diagonal");
	const sides = ["top", "right", "bottom", "left"] as const;
	td.toggleClass("ingot-bordered", !!s?.border || !!s?.diagonal);
	for (const side of sides) {
		const line = s?.border?.[side];
		if (line) st.setProperty(`--ingot-b-${side}`, borderCss(line, td, !!s?.fill));
		else st.removeProperty(`--ingot-b-${side}`);
	}
}

/** A comment as one text: a thread's entries each on their own line with who wrote them. */
function commentText(c: CellComment): string {
	if (!c.thread) return c.text;
	const lines = c.thread.map((t) => (t.author ? `${t.author}: ${t.text}` : t.text));
	return (c.resolved ? ["Resolved", ...lines] : lines).join("\n");
}

/** One border edge as CSS. A black line on a dark theme (or white on a light one) shows in the theme's text colour. */
function borderCss(line: BorderLine, td: HTMLElement, filled: boolean): string {
	const [width, style] = BORDER_LINES[line.style] ?? [1, "solid"];
	return `${width}px ${style} ${lineColor(line, td, filled)}`;
}

function lineColor(line: BorderLine, td: HTMLElement, filled: boolean): string {
	if (line.color && !filled) {
		const l = luminance(line.color), dark = td.doc.body.hasClass("theme-dark");
		if ((dark && l < 0.12) || (!dark && l > 0.85)) return "var(--text-normal)";
	}
	return line.color ?? "var(--text-normal)";
}

const BORDERS: [string, BorderPreset][] = [
	["All borders", "all"], ["Outside borders", "outside"], ["Thick outside borders", "thick-outside"],
	["Top border", "top"], ["Bottom border", "bottom"], ["Left border", "left"], ["Right border", "right"],
	["Thick bottom border", "thick-bottom"], ["Double bottom border", "double-bottom"], ["Top and double bottom border", "top-double-bottom"],
	["Diagonal down border", "diagonal-down"], ["Diagonal up border", "diagonal-up"],
	["No border", "none"],
];

const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36];

/** Fonts offered besides the workbook's own: Excel's defaults and fonts most computers have. */
const FONT_NAMES = ["Aptos", "Calibri", "Arial", "Helvetica", "Verdana", "Tahoma", "Times New Roman", "Georgia", "Cambria", "Courier New"];

const BORDER_LINES: Record<string, [number, string]> = {
	hair: [1, "solid"], thin: [1, "solid"], medium: [2, "solid"], thick: [3, "solid"], double: [3, "double"],
	dashed: [1, "dashed"], dotted: [1, "dotted"], dashDot: [1, "dashed"], dashDotDot: [1, "dashed"],
	mediumDashed: [2, "dashed"], mediumDashDot: [2, "dashed"], mediumDashDotDot: [2, "dashed"], slantDashDot: [2, "dashed"],
};

function luminance(hex: string): number {
	const [r, g, b] = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255) as [number, number, number];
	return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}
