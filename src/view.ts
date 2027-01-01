import { Events, FileView, Menu, Notice, Platform, Scope, TAbstractFile, TFile, WorkspaceLeaf, normalizePath, setIcon } from "obsidian";
import { type CellMove, moveCells, movedFrom } from "./move-cells";
import { formatRows } from "./format-rows";
import { sheetAfter } from "./sheet-place";
import { SheetChange, SheetError, badSheetName, changeSheets, newSheetName, sheetPrefix } from "./sheets";
import { copyName, duplicateSheet } from "./sheet-copy";
import { ConfirmModal, SheetNameModal, pickLinkedFile } from "./sheet-modal";
import { linkFileName, resolveLink, updateLinks } from "./link-update";
import type { LinkReport } from "./link-update";
import { ColorModal, NumberFormatModal } from "./format-modal";
import { MergeError, replaceMerges, setMerge } from "./merge";
import { type Copied, type CopyExtras, copyExtras, hasExtras, putBlocks } from "./copy-extras";
import { cantSort, currentRegion, hasHeader, moveRowExtras, sortOrderBy, tableBlock } from "./sort";
import { SortLevel, SortModal } from "./sort-modal";
import { AutoFilter, ColumnFilter, FilterError, FilterLooks, columnValues, hiddenBy, rowsForList, saveFilter, tickedDates } from "./filter";
import { FilterModal } from "./filter-modal";
import { fillValues, isTimeFormat, runsOf } from "./fill";
import { PastedGrid, readPastedHtml } from "./paste-html";
import { SparklineGroup, groupScale, sparklineSvg, sparklineValues } from "./sparklines";
import { Cell, CellComment, CellValue, Hyperlink, PageSetup, Sheet, Workbook, readWorkbook, cellLabels, cellSubpath, colToIndex, findSheet, indexToCol, labelText, parseA1, parseTarget, styleIndex } from "./xlsx";
import { CheckBook, CondLook, ListChoice, Validation, WorkedCheck, checkAllows, conditionalLooks, customAllows, formulaJobs, listChoices, onSheet, originOf, pickedInput, sqrefRects, validationAt, workOutCheck } from "./cond";
import { formatNumber, isDateFormat } from "./format";
import { Picture, isQuarter, readPictures } from "./pictures";
import { parseTsv, toHtml, toTsv } from "./clipboard";
import { type CellInput, type Judge, Refused, isHeading } from "./editing";
import { fitNumber, headerFor, headerParts, paperSize, partRuns, pieces, spill } from "./print-page";
import { MAX_COL, MAX_ROW, Shift, moveFormula, parseRefBody, shiftedFrom, transposeFormula, withoutHidden } from "./refs";
import { StructureError, setFrozen, shiftStructure } from "./structure";
import { FindBar, FindOptions, Match, heldCells, inPicture, replaceAll, replaceRuns } from "./find";
import type IngotPlugin from "./main";
import { renderLinks } from "./cell-links";
import { offerGraphAttachments } from "./graph-prompt";
import { Locked, SHEET_EXTENSIONS, UNLOCKED, hasPassword, isCsv, isOdsFile, isReadOnly, isSheetFile, readSheetFile, unlockSheetFile } from "./files";
import { WrongPassword } from "./crypt/office";
import { changeThread, newThread, replyToThread, setComment } from "./comments";
import type { ThreadChange } from "./comments";
import { CommentModal, ReplyModal } from "./comment-modal";
import { Allowance, checkablePassword, sheetPasswordMatches, wholeLineUnlocked } from "./protection";
import { SheetPasswordModal } from "./password-modal";
import { LinkError, protectSheet, setCellStyles, setHyperlink, setTabColor } from "./sheet-props";
import { LinkModal, ProtectSheetModal } from "./sheet-props-modal";
import { dropUnsaved, keepUnsaved, leftUnsaved } from "./unsaved";
import { fillDownTo, jump } from "./jump";
import { BorderLine, BorderPreset, CellFormat, CellStyle, FormatChange, RichRun, adjustDecimals, applyCellFormats, applyFormat, clearPartFonts, setColumnWidths, setHidden, setOutline, setRowHeights, unprotectSheet } from "./styles";
import { MAX_OUTLINE, OutlineGroup, groupBySummary, outlineGroups, summaryButton, toggleGroup } from "./outline";
import { parseXml, serializeXml as serialize } from "./xml";
import { TypedContext, editText, isFractionFormat, isPercentFormat, typedValue } from "./typed";
import { chartShapes, drawChart } from "./charts";
import type { ChartResult } from "./chart-read";
import { readChartsInWorker } from "./chart-client";
import { hasCharts } from "./chart-detect";
import { ChartEditError, chartFactsIn, editChart } from "./chart-edit";
import { insertChart } from "./chart-insert";
import { SlicerError, insertPivotSlicers, insertTableSlicers, pivotSlicerFields } from "./slicer-insert";
import { editSlicer, slicerLook } from "./slicer-edit";
import { SlicerEditModal, SlicerModal } from "./slicer-modal";
import { timelineView } from "./slicers";
import { insertTimeline, timelineFields } from "./timeline-insert";
import { TimelineModal } from "./timeline-modal";
import { insertShape, type ShapeKind } from "./shape-insert";
import { editShape, shapeFacts } from "./shape-edit";
import { ShapeEditModal, ShapeModal } from "./shape-modal";
import { SparklineChange, SparklineError, beside, changeSparklines, clearSparklines, insertSparklines, newLook, sparklineBlock, sparklinesIn } from "./sparkline-edit";
import { SparklineModal } from "./sparkline-modal";
import { deleteTimeline } from "./timeline-delete";
import { ZOOMS, openingZoom, setHeadings, setZoom, zoomed } from "./sheet-view";
import { headingOf, lockedPivots, pickPivotSlicer, pickTimeline } from "./pivot-refresh";
import { refreshAll } from "./pivot-refresh-all";
import type { AwayBook } from "./pivot-refresh-all";
import { awayLinks } from "./pivot-away";
import type { RefreshReport } from "./pivot-refresh";
import { ChartModal } from "./chart-modal";
import { DrawingError, deleteDrawing, insertPicture, orderDrawing, placeDrawing } from "./drawings";
import type { DrawingTarget, Placement, Spot } from "./drawings";
import { PicturePickModal } from "./picture-modal";
import { RuleError, addCondition, addTable, badName, changeCondition, changeName, clearConditions, convertTable, limitShown, limitTyped, listSource, onItsSheet, readsTable, rectText, renameTable, setValidation, tableHeadings, typedFormula } from "./rules";
import type { ConditionLook, ConditionSpec, ValidationSpec } from "./rules";
import { ConditionModal, NameModal, NamesModal, PivotItemsModal, PivotModal, RulesModal, TableStyleModal, TextModal, ValidationModal, conditionDraft, describeRule } from "./rules-modal";
import { TABLE_STYLES, changeTable, growTable, styleSwatch, tableToGrow, typedRange } from "./table-design";
import type { TableChange, TableOption } from "./table-design";
import type { ManagedRule, NameDraft, PivotDraft, ValidationDraft } from "./rules-modal";
import { PivotError, badPivot, createPivot, tableSource } from "./pivot-create";
import { changePivot, pivotFieldsAt, pivotItemsAt } from "./pivot-change";
import { dateColumns } from "./pivot-dates";
import { numberColumns } from "./pivot-numbers";
import { fromFileFormula, toFileFormula } from "./file-formula";
import { LOCALES, Locale, englishFormula, englishInput, isPlain, localFormula, localInput } from "./locale";
import { type CellEdit, applyEdits } from "./xlsx-write";

export const VIEW_TYPE_XLSX = "ingot-xlsx";

/** Excel's last column. */
const MAX_COLS = 16_384;
/** Sheets wider than this draw only the columns in view (and the rows in view), and redraw them as the grid scrolls. */
const COL_WINDOW_AT = 40;
/** Columns drawn either side of the ones in view. */
const COL_OVERSCAN = 8;
const COL_OVERSCAN_MOBILE = 6;
/** How few of those can be left on a side before the columns are drawn again: that redraws every row, so not at each one. */
const COL_FEW_LEFT = 2;
/** The narrowest a column and the shortest a row are drawn, in pixels, to know how many cells a chart covers. */
const MIN_COL_PX = 64, MIN_ROW_PX = 20;
/** Excel's last row. */
const MAX_ROWS = 1_048_576;
/** Sheets longer than this draw only the rows in view, and redraw them as the grid scrolls. */
const WINDOW_AT = 1000;
/** Phones and tablets scroll a big table slowly, so there a shorter sheet is drawn a stretch at a time too. */
const WINDOW_AT_MOBILE = 200;
/**
 * So do sheets with more cells than this. With an older Obsidian installer (Chromium 120), Obsidian's styles make each cell
 * take over 60 KB, again each time it's restyled: 13,000 cells drawn at once crashed it.
 */
const WINDOW_AT_CELLS = 2000;
/** One with rows that grow to fit what's in them, their height not in the file, is drawn whole up to this many: rows in view only are all one height. */
const WINDOW_AT_CELLS_GROWING = 4000;
/** Rows drawn above and below the ones in view, so a fast scroll doesn't show blank space. */
const OVERSCAN = 30;
/** How few of those can be left on a side before more are drawn, on a computer. */
const FEW_LEFT = 12;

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
/** A copied cell's value for Paste special › Values; `typed` is what was typed in one still being saved. */
interface PastedValue { value: CellValue; error?: boolean; typed?: string }

/** Paste Special: everything, or only the values, formulas or formats, or turned so rows become columns. */
type PasteMode = "all" | "values" | "formulas" | "formats" | "transpose";

/** Whether a cell has something in it (a value or a formula), as Ctrl+arrow and the fill handle go by. */
const filledIn = (sheet: Sheet) => (r: number, c: number) => {
	const cell = sheet.cells.get(`${indexToCol(c)}${r}`);
	return !!cell && (cell.formula !== undefined || (cell.value !== null && cell.value !== ""));
};

// Excel's Standard Colors, as its Tab Color menu lists them.
const TAB_COLORS: [string, string][] = [
	["Dark red", "#c00000"], ["Red", "#ff0000"], ["Orange", "#ffc000"], ["Yellow", "#ffff00"], ["Light green", "#92d050"],
	["Green", "#00b050"], ["Light blue", "#00b0f0"], ["Blue", "#0070c0"], ["Dark blue", "#002060"], ["Purple", "#7030a0"],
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

/** How tall a row with a height set in the file is drawn at a zoom, when the grid's usual row is then `rowH` pixels. */
const shownHeight = (h: number, rowH: number, zoom: number): number => (h < SHORT_ROW ? zoomed(h, zoom) : Math.max(zoomed(h, zoom), rowH));

/** Where the rows of a long sheet sit, for drawing only those near the screen: most are one height, some set their own. */
class RowOffsets {
	private rows: number[] = [];
	private extra: number[] = [];

	constructor(heights: Map<number, number> | undefined, private base: number, readonly rowH: number, zoom: number) {
		let sum = 0;
		for (const r of [...(heights?.keys() ?? [])].filter((r) => r > base).sort((a, b) => a - b)) {
			sum += shownHeight(heights!.get(r)!, rowH, zoom) - rowH;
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

/** Formulas a sheet added, copied, moved or renamed can change: runs of sheets (Jan:Mar!A1), and those that read sheets' places or names. */
const READS_SHEETS = /:[^,()]*!|\b(?:SHEETS?|INDIRECT|CELL)\s*\(/i;

/** Whether a filter hides the row, rather than Hide. */
const filteredOut = (sheet: Sheet, row: number) => !!sheet.hiddenRows?.has(row) && !!sheet.filters?.some(([a, b]) => row > a && row <= b);

/** What a notice says of pivot tables whose charts were left alone. */
const chartsLeft = (names: string[]) => `The chart of ${names.slice(0, 3).join(", ")}${names.length > 3 ? "…" : ""} still shows what it did. Excel draws it again when it opens the file.`;

/** Marks something dragged by its own code, so that on a phone or tablet the drag doesn't also swipe Obsidian's sidebar open. */
function ownDrag<T extends HTMLElement>(el: T): T {
	el.dataset.ignoreSwipe = "true";
	return el;
}

export class XlsxView extends FileView {
	private workbook: Workbook | null = null;
	/** Files picked for links to other workbooks when several have the name, by workbook and the link's target. */
	private linkPicks = new Map<string, string>();
	/** The offer to update links shown after a linked workbook changed. */
	private linkNotice: Notice | null = null;
	private unsavedNotice: Notice | null = null;
	private sheetIndex = 0;
	/** The sheet to show once the file is read again after a sheet was added, renamed, moved, hidden or deleted. */
	private pendingSheet: string | null = null;
	/** What the tabs on screen show (see tabsFor). */
	private tabKey = "";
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
	/** Whether the sheet on screen is drawn a stretch at a time. */
	private partly = false;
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
	/** A .csv file's frozen panes and sizes while it's open: the file can't hold them, as in Excel. By path. */
	private csvLayout = new Map<string, { frozen?: { rows: number; cols: number }; widths: Map<number, number>; heights: Map<number, number> }>();
	private frozenLefts: number[] = [];
	/** The zoom the grid is drawn at (1: its usual size), and whether with its row and column headings. */
	private zoom = 1;
	private headings = true;
	/** Zooms picked in this tab, by sheet, in place of the one the file was saved at. They aren't saved. */
	private zooms = new Map<string, number>();
	/** Headings turned on or off here, by sheet, in a file that can't be saved with them so. */
	private headingsHere = new Map<string, boolean>();
	/** The sheet's column widths as drawn, to tell whether a reload needs a full redraw. */
	private widthKey = "";
	/** The rows and columns hidden when the grid was drawn (see hiddenKey). */
	private hiddenKey = "";
	/** The find bar, while open; it's kept across redraws. */
	private find: FindBar | null = null;
	/** Matches of the open find on the sheet on screen. */
	private matched = new Set<string>();
	/** What the calculation engine worked out for the selected cell's check. */
	private worked: { wb: Workbook; file: string; sheet: string; ref: string; check: WorkedCheck } | null = null;
	/** Tables growing in saves still under way, or only just done, which the workbook on screen may not show yet. */
	private growing: { file: string; name: string; ref: string; until: number; reading: number }[] = [];
	/** What Ingot last copied, so pasting it back keeps formulas (moved along) rather than their shown values. */
	private clip: { text: string; file: string; sheet: string; r1: number; c1: number; cells: CellInput[][]; values: PastedValue[][]; cut: boolean; whole: { rows: boolean; cols: boolean }; /** The merges copied, counted from its first cell. */ merges: Rect[]; /** The parts copied of old array formulas, counted the same way, and each formula with the cell it's written for. */ blocks: { at: Rect; formula: string; row: number; col: number }[] } | null = null;
	/** The file's charts, as last read, and the reading they're from. */
	private charts: { reading: number; list: ChartResult[] } = { reading: 0, list: [] };
	/** Frees the charts on screen. */
	/** Pictures over the cells of each sheet, read with the charts. */
	private pictures: Picture[] = [];
	private chartsShown: Shown[] = [];
	/** The first period each scrolled timeline shows, by its file and drawing. */
	private stripsAt = new Map<string, number>();
	/** Removes the last print's frame and its pictures' addresses. */
	private printCleanup?: () => void;
	/** The chart, picture or shape picked on the sheet, as Excel selects one: its key (see `objectKey`). */
	private pickedKey: string | null = null;
	/** Has a frozen copy of a timeline's period drag as the period itself does. */
	private periodDrags = new WeakMap<HTMLElement, (copy: HTMLElement, did: (dragged: boolean) => void) => void>();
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
		// What was to be drawn at the next frame of the window the sheet was in may never be, once it's moved to another.
		this.registerEvent(this.app.workspace.on("layout-change", () => this.drawWaiting()));
		this.addAction("search", "Find and replace", () => this.openFind());
		this.addAction("waypoints", "Show formula graph", () => {
			if (this.file) void this.plugin.showGraph(this.file);
		});
		this.registerEvent(this.app.vault.on("modify", (f) => {
			if (this.file && f.path === this.file.path) this.reloading = this.reload(this.file);
			else void this.offerLinkUpdate(f);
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
		this.offerUnsaved(file);
		void offerGraphAttachments(this.plugin);
	}

	/** Offers back what was being typed in this file when Obsidian last closed without saving it. */
	private offerUnsaved(file: TFile): void {
		const left = leftUnsaved(this.app, file.path);
		if (!left || !this.workbook || isReadOnly(file) || this.file !== file || this.unsavedNotice?.containerEl.isConnected) return;
		const sheet = this.workbook.sheets.find((s) => s.name === left.sheet);
		// Its sheet is gone, or it was saved after all.
		if (!sheet || this.shownForEdit(sheet.cells.get(left.ref)) === left.text) return dropUnsaved(this.app, file.path);
		const done = () => {
			dropUnsaved(this.app, file.path, left);
			this.unsavedNotice?.hide();
		};
		this.unsavedNotice = new Notice(createFragment((d) => {
			d.appendText(`Obsidian closed before “${left.text.length > 60 ? `${left.text.slice(0, 60)}…` : left.text}” was saved in ${left.sheet}!${left.ref}. `);
			d.createEl("button", { text: "Put it back" }).onclick = () => {
				const now = this.file === file ? this.workbook?.sheets.find((s) => s.name === left.sheet) : undefined;
				if (!now) return;
				done();
				this.save(file, now, left.ref, this.fromShown(now, left.ref, left.text), left.text);
			};
			d.createEl("button", { text: "Discard" }).onclick = done;
		}), 0);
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
		// A picked chart or picture was this file's: another file's of the same name mustn't come up picked.
		this.pickedKey = null;
		this.linked = null;
		this.chartSheet = null;
		this.chartSheetWidth = 0;
		this.chartsTried = 0;
		this.zooms.clear();
		this.headingsHere.clear();
		this.drafts.clear();
		this.unsavedNotice?.hide();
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

	/** Saves what's being typed in a cell, if anything is. */
	finishEdit(): void {
		this.editing?.finish();
	}

	/** Reads the file again and draws it, as after Ingot's locale changes. */
	redraw(): void {
		if (this.file) void this.reload(this.file);
	}

	private async reload(file: TFile): Promise<void> {
		const now = { mtime: file.stat.mtime, layout: this.plugin.editor.layout(file.path, true)!, reading: ++this.readings };
		try {
			const wb = await this.plugin.workbooks.get(file);
			// Another file may have been opened in this tab while that one was being read, or a newer copy of this one read first.
			if (this.file !== file || now.reading < this.shown.reading) return;
			this.shown = now;
			// What was read since a table grew has it as it is now.
			this.growing = this.growing.filter((g) => g.file !== file.path || g.reading >= now.reading);
			const were = this.workbook?.sheets;
			this.workbook = wb;
			this.applyCsvLayout(file);
			if (this.pendingSheet !== null) {
				const i = wb.sheets.findIndex((x) => x.name === this.pendingSheet);
				if (i >= 0) {
					this.sheetIndex = i;
					this.chartSheet = null;
				} else if (wb.chartSheets?.some((c) => c.name === this.pendingSheet)) this.chartSheet = this.pendingSheet;
				this.pendingSheet = null;
				this.highlight = null;
				this.extent = null;
			} else if (were) {
				// The sheet that was showing, wherever it is now: another tab, an undo or another app may have moved it.
				const at = sheetAfter(were, wb.sheets, this.sheetIndex);
				this.sheetIndex = at.index;
				if (at.gone) {
					this.highlight = null;
					this.extent = null;
				}
			}
			this.sheetIndex = Math.min(this.sheetIndex, Math.max(0, wb.sheets.length - 1));
			// A file opens on its first sheet that isn't hidden.
			if (this.sheetIndex === 0 && wb.sheets[0]?.hidden) this.sheetIndex = Math.max(0, wb.sheets.findIndex((s) => !s.hidden));
			// The file changed while a cell is being typed in (a sync, or another app): redrawing now would throw the
			// typing away. Finishing the edit redraws with the new contents.
			if (!isCsv(file)) void this.loadCharts(file, now.reading);
			// TODAY() and NOW() worked out again, as Excel does on opening; shown once ready, not saved.
			void this.plugin.editor.freshen(file, wb).then((changed) => {
				if (changed && this.workbook === wb && !this.editing && !this.patch()) this.render();
			}).catch(() => {
				// The values Excel saved stay; nothing was lost.
			});
			if (this.editing) return;
			if (!this.patch()) this.render();
		} catch (e) {
			// A newer read already showed the file: this older one failing (a half-written copy) changes nothing.
			if (this.file !== file || now.reading < this.shown.reading) return;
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
		// The tabs as drawn: a sheet added, renamed, moved, hidden or shown instead needs them drawn again.
		if (this.tabKey !== this.tabsFor(wb)) return false;
		if (widthKey(sheet) !== this.widthKey) return false;
		// A filter or Hide changed which rows show.
		if (hiddenKey(sheet) !== this.hiddenKey) return false;
		// Its zoom or headings changed, here or in another app.
		if (this.zoomOf(sheet) !== this.zoom || this.headingsOf(sheet) !== this.headings) return false;
		// Gridlines another app turned off or on.
		grid.querySelector<HTMLElement>("table.ingot-grid")?.toggleClass("is-plain", !!sheet.hides?.grid);
		grid.querySelectorAll<HTMLElement>("td[data-ref]").forEach((td) => this.paintCell(td, sheet, sheet.cells.get(td.dataset.ref!)));
		if (this.window) this.window.sheet = sheet;
		this.standMerges(sheet);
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
		const wasZoom = this.zoom;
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
		// At another zoom, the same cells stay at the top left.
		this.gridEl.scrollTop = scroll.top * (this.zoom / wasZoom);
		this.gridEl.scrollLeft = scroll.left * (this.zoom / wasZoom);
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

	/** What the tabs show: each sheet's name and whether it's hidden, chart sheets, and the one showing. */
	private tabsFor(wb: Workbook): string {
		return JSON.stringify([wb.sheets.map((s) => [s.name, !!s.hidden, s.tabColor ?? ""]), wb.chartSheets?.map((c) => [c.name, c.at]) ?? [], this.sheetIndex, this.chartSheet]);
	}

	/** The sheet tabs, chart sheets among them in the file's order. */
	private renderTabs(wb: Workbook): void {
		this.tabKey = this.tabsFor(wb);
		const tabs = this.contentEl.createDiv({ cls: "ingot-tabs" });
		const chartTabs = (at: number) => {
			for (const c of wb.chartSheets ?? []) {
				if (c.at !== at) continue;
				const tab = tabs.createEl("button", { cls: "ingot-tab is-chartsheet", text: c.name });
				if (c.name === this.chartSheet) tab.addClass("is-active");
				this.keepEdit(tab);
				this.tabActions(tab, wb, c.name);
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
			if (s.tabColor) {
				tab.addClass("has-color");
				tab.setCssProps({ "--ingot-tab-color": s.tabColor });
			}
			this.keepEdit(tab);
			this.tabActions(tab, wb, s.name);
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
		if (this.canChangeSheets()) {
			const add = tabs.createEl("button", { cls: "ingot-tab-add clickable-icon", attr: { "aria-label": "Add a sheet" } });
			setIcon(add, "plus");
			this.keepEdit(add);
			add.onclick = () => {
				const name = newSheetName(this.sheetOrder(wb));
				void this.changeSheet({ kind: "add", name, after: this.chartSheet ?? wb.sheets[this.sheetIndex]?.name ?? wb.sheets[0]!.name }, name);
			};
		}
	}

	/** Sheets can be added, renamed, moved and so on: in a workbook Ingot saves, other than a .csv (one sheet). */
	private canChangeSheets(): boolean {
		return !!this.file && !isCsv(this.file) && !isReadOnly(this.file);
	}

	/** Every sheet's name in the file's order, chart sheets among them. */
	private sheetOrder(wb: Workbook): string[] {
		const out: string[] = [];
		for (let i = 0; i <= wb.sheets.length; i++) {
			for (const c of wb.chartSheets ?? []) if (c.at === i) out.push(c.name);
			if (i < wb.sheets.length) out.push(wb.sheets[i]!.name);
		}
		return out;
	}

	/** A tab's menu (right-click or long-press) and double-click to rename. */
	private tabActions(tab: HTMLElement, wb: Workbook, name: string): void {
		if (!this.canChangeSheets()) return;
		const order = this.sheetOrder(wb);
		const at = order.indexOf(name);
		const rename = () => new SheetNameModal(this.app, `Rename ${name}`, name, (n) => (n === name ? null : badSheetName(n, order.filter((x) => x !== name))), (n) => {
			if (n !== name) void this.changeSheet({ kind: "rename", sheet: name, name: n }, n);
		}).open();
		tab.ondblclick = (evt) => {
			evt.preventDefault();
			rename();
		};
		tab.oncontextmenu = (evt) => {
			evt.preventDefault();
			const menu = new Menu();
			const visible = wb.sheets.filter((x) => !x.hidden).length + (wb.chartSheets?.length ?? 0);
			const sheet = wb.sheets.find((x) => x.name === name);
			menu.addItem((i) => i.setTitle("Insert sheet").setIcon("plus").onClick(() => {
				const n = newSheetName(order);
				void this.changeSheet({ kind: "add", name: n, after: name }, n);
			}));
			menu.addItem((i) => i.setTitle("Rename…").setIcon("pencil").onClick(rename));
			// Excel's Move or Copy › Create a copy, in an Excel workbook.
			if (this.file) menu.addItem((i) => i.setTitle("Duplicate").setIcon("copy").onClick(() => void this.duplicateSheet(name)));
			if (at > 0) menu.addItem((i) => i.setTitle("Move left").setIcon("arrow-left").onClick(() => void this.changeSheet({ kind: "move", sheet: name, to: at - 1 }, name)));
			if (at < order.length - 1) menu.addItem((i) => i.setTitle("Move right").setIcon("arrow-right").onClick(() => void this.changeSheet({ kind: "move", sheet: name, to: at + 1 }, name)));
			if (sheet && !sheet.hidden && visible > 1) {
				menu.addItem((i) => i.setTitle("Hide").setIcon("eye-off").onClick(() => {
					// Hiding the sheet showing shows the next one, as in Excel; another stays as it is.
					const showing = this.chartSheet ?? wb.sheets[this.sheetIndex]?.name;
					const next = wb.sheets.find((x, k) => k > wb.sheets.indexOf(sheet) && !x.hidden) ?? wb.sheets.find((x) => x !== sheet && !x.hidden);
					void this.changeSheet({ kind: "hide", sheet: name }, showing === name ? next?.name ?? null : showing ?? null);
				}));
			}
			if (sheet && this.file) {
				const cur = sheet.tabColor;
				menu.addItem((i) => i.setTitle("Tab color…").setIcon("palette").onClick(() => this.openPicker(evt, [
					{ title: "No color", checked: !cur, run: () => void this.sheetProp("change the tab color", (b) => setTabColor(b, name, null, parseXml, serialize)) },
					...TAB_COLORS.map(([t, c]) => ({ title: t, color: c, checked: cur === c, run: () => void this.sheetProp("change the tab color", (b) => setTabColor(b, name, c, parseXml, serialize)) })),
					{ title: "Custom…", checked: !!cur && !TAB_COLORS.some(([, c]) => c === cur), color: cur && !TAB_COLORS.some(([, c]) => c === cur) ? cur : undefined, run: () => new ColorModal(this.app, "Tab color", cur ?? "#4472c4", (c) => void this.sheetProp("change the tab color", (b) => setTabColor(b, name, c, parseXml, serialize))).open() },
				])));
			}
			if (sheet) menu.addItem((i) => i.setTitle(sheet.protection ? "Unprotect sheet" : "Protect sheet…").setIcon(sheet.protection ? "lock-open" : "lock").onClick(() => (sheet.protection ? this.unprotect(sheet) : this.protect(sheet))));
			const hidden = wb.sheets.filter((x) => x.hidden);
			if (hidden.length) {
				menu.addSeparator();
				for (const h of hidden) menu.addItem((i) => i.setTitle(`Unhide ${h.name}`).setIcon("eye").onClick(() => void this.changeSheet({ kind: "unhide", sheet: h.name }, h.name)));
			}
			if (visible > 1 || sheet?.hidden) {
				menu.addSeparator();
				menu.addItem((i) => i.setTitle("Delete").setIcon("trash-2").setWarning(true).onClick(() => {
					const next = order[at + 1] ?? order[at - 1] ?? null;
					const go = () => void this.changeSheet({ kind: "delete", sheet: name }, next);
					if (sheet && !sheet.cells.size) go();
					else new ConfirmModal(this.app, `Delete ${name}?`, `${name} and everything on it will be deleted. Undo brings it back.`, "Delete", go).open();
				}));
			}
			menu.showAtMouseEvent(evt);
		};
	}

	/** Saves a change to the workbook's sheets, then shows `show` (a sheet's name) once the file is read again. */
	private async changeSheet(change: SheetChange, show: string | null): Promise<void> {
		if (!this.file || this.cantChange()) return;
		const file = this.file;
		try {
			this.pendingSheet = show;
			await this.plugin.editor.replace(file, async (before) => {
				const after = await changeSheets(before, change, parseXml, serialize);
				if (change.kind === "hide" || change.kind === "unhide") return after;
				// Sums across a run of sheets, and what reads a deleted one, come to something else now. Only a delete changes others.
				const from = (at: string, ref: string) => `${change.kind === "rename" && at === change.name.trim() ? change.sheet : at}!${ref}`;
				return this.plugin.editor.reworked(before, after, from, change.kind === "delete" ? undefined : READS_SHEETS);
			});
			if (change.kind === "rename") {
				const notes = await this.plugin.noteRefs.renameSheet(file.path, change.sheet, change.name);
				if (notes) new Notice(`Updated links to ${change.sheet} in ${notes === 1 ? "1 note" : `${notes} notes`}.`);
			}
		} catch (e) {
			this.pendingSheet = null;
			new Notice(e instanceof SheetError ? e.message : `Couldn't change the sheets: ${(e as Error).message}`);
		}
	}

	/** Copies a sheet, as Excel's Move or Copy › Create a copy, and shows the copy. */
	private async duplicateSheet(name: string): Promise<void> {
		if (!this.file || this.cantChange()) return;
		const file = this.file;
		try {
			this.pendingSheet = copyName(name, this.workbook ? this.sheetOrder(this.workbook) : []);
			await this.plugin.editor.replace(file, async (before) => {
				const made = await duplicateSheet(before, name, parseXml, serialize);
				// A run of sheets (Jan:Mar!A1) may take in the copy.
				return this.plugin.editor.reworked(before, made.bytes, (at, ref) => `${at === made.name ? name : at}!${ref}`, READS_SHEETS);
			});
		} catch (e) {
			this.pendingSheet = null;
			new Notice(e instanceof SheetError ? e.message : `Couldn't copy the sheet: ${(e as Error).message}`);
		}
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

	/** The button that opens a chart's Edit chart window. */
	private chartEditButton(el: HTMLElement, chart: ChartResult, sheet: Sheet | null): void {
		// An .ods file's charts are LibreOffice's, shown through a copy: what Ingot can change is put back into them on saving.
		if (!chart.part || (this.file && isReadOnly(this.file))) return;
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
		if (!file || this.cantChange()) return;
		if (sheet && this.refuseProtected(sheet, "objects", "change charts")) return;
		let facts;
		try {
			facts = await chartFactsIn(await readSheetFile(this.app.vault, file), chart.part, parseXml, chartShapes(chart));
		} catch (e) {
			new Notice(`Couldn't read the chart: ${(e as Error).message}`);
			return;
		}
		// An .ods file's chart keeps LibreOffice's look: its title, kind, cells and legend change, as one of the classic kinds.
		if (isOdsFile(file)) {
			facts = { ...facts, classicOnly: true, legendOnly: true };
			if (!facts.kind) facts = { ...facts, current: undefined, data: "", dataOnly: false, why: "Only this chart's title and legend can be changed in Ingot. Change the rest in LibreOffice." };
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

	/** Opens the Insert chart window for the cells picked (or the block around the one picked), and adds the chart. */
	private newChart(sheet: Sheet, sel: { r1: number; c1: number; r2: number; c2: number }): void {
		const file = this.file;
		if (!file || !this.canFormat() || this.cantChange()) return;
		if (this.refuseProtected(sheet, "objects", "insert charts")) return;
		const one = sel.r1 === sel.r2 && sel.c1 === sel.c2;
		const block = (one ? currentRegion(sheet, sel.r1, sel.c1) : null) ?? sel;
		const quoted = /^[A-Za-z_][\w.]*$/.test(sheet.name) ? sheet.name : `'${sheet.name.replace(/'/g, "''")}'`;
		const data = `${quoted}!${indexToCol(block.c1)}${block.r1}:${indexToCol(block.c2)}${block.r2}`;
		new ChartModal(this.app, { title: "", kind: "column", data, look: null, classicOnly: isOdsFile(file) }, async (change) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, async (before) => {
					const wb = await readWorkbook(before, parseXml);
					const made = await insertChart(before, sheet.name, change.data ?? data, change.kind ?? "column", change.title ?? "", wb, parseXml, serialize);
					return change.stacking ? editChart(made.bytes, made.part, { stacking: change.stacking }, wb, parseXml, serialize) : made.bytes;
				});
				return null;
			} catch (e) {
				return e instanceof ChartEditError ? e.message : `Couldn't insert the chart: ${(e as Error).message}`;
			}
		}, true).open();
	}

	/** Whether a sheet can't take changes to its sparklines (said in a notice): Excel has none changed on any protected sheet. */
	private refuseSparklines(sheet: Sheet): boolean {
		if (!this.file || !this.canFormat() || this.cantChange("sparklines")) return true;
		if (sheet.protection) new Notice("This sheet is protected. Unprotect it to change its sparklines.");
		return !!sheet.protection;
	}

	/** Insert sparklines, small charts in cells: of the cells selected, in the column beside them until others are typed. */
	private newSparklines(sheet: Sheet, sel: Rect): void {
		const file = this.file;
		if (!file || this.refuseSparklines(sheet)) return;
		const used = this.clipped(sel), many = used.r1 !== used.r2 || used.c1 !== used.c2;
		const data = many ? `${indexToCol(used.c1)}${used.r1}:${indexToCol(used.c2)}${used.r2}` : "";
		new SparklineModal(this.app, { data, at: many ? beside(used) : `${indexToCol(used.c1)}${used.r1}`, look: newLook() }, (change) =>
			this.saveSparklines(file, sheet, change, (b, wb) => insertSparklines(b, sheet.name, { ...change, data: change.data ?? "", at: change.at ?? "" }, wb.sheets, parseXml, serialize)), true).open();
	}

	/** Edit sparklines: the group of the first one selected. */
	private editSparklines(sheet: Sheet, sel: Rect): void {
		const file = this.file, first = sparklinesIn(sheet.sparklines, sel)[0];
		if (!file || !first || this.refuseSparklines(sheet)) return;
		const { lines: _, ...look } = first.group;
		new SparklineModal(this.app, { ...sparklineBlock(first.group, sheet.name, this.workbook?.sheets ?? [sheet]), look }, (change) =>
			this.saveSparklines(file, sheet, change, (b, wb) => changeSparklines(b, sheet.name, first.cell, change, wb.sheets, parseXml, serialize))).open();
	}

	/** Saves what the sparklines window picked, as one undo step; answers with why it couldn't be. */
	private async saveSparklines(file: TFile, sheet: Sheet, change: SparklineChange, make: (before: Uint8Array, wb: Workbook) => Promise<Uint8Array>): Promise<string | null> {
		if (this.file !== file) return "The workbook isn't open here anymore.";
		if (!Object.keys(change).length) return null;
		try {
			await this.plugin.editor.replace(file, async (before) => make(before, await readWorkbook(before, parseXml)));
			return null;
		} catch (e) {
			return e instanceof SparklineError ? e.message : `Couldn't save the sparklines: ${(e as Error).message}`;
		}
	}

	/** Clears the sparklines selected, or the whole groups they're in. */
	private dropSparklines(sheet: Sheet, sel: Rect, groups: boolean): void {
		const file = this.file;
		if (!file || this.refuseSparklines(sheet)) return;
		this.plugin.editor.replace(file, (before) => clearSparklines(before, sheet.name, sel, groups, parseXml, serialize))
			.catch((e: Error) => new Notice(e instanceof SparklineError ? e.message : `Couldn't clear the sparklines: ${e.message}`));
	}

	/** Insert slicer: buttons to filter the table, or the pivot table, at the selected cell by. */
	private async newSlicers(sheet: Sheet, sel: Rect): Promise<void> {
		const file = this.file;
		if (!file || !this.canFormat() || this.cantChange("slicers")) return;
		if (this.refuseProtected(sheet, "objects", "insert slicers")) return;
		const save = (make: (before: Uint8Array, fields: number[]) => Promise<Uint8Array>) => async (fields: number[]) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, (before) => make(before, fields));
				return null;
			} catch (e) {
				return e instanceof SlicerError ? e.message : `Couldn't insert the slicer: ${(e as Error).message}`;
			}
		};
		if (this.pivotAt(sheet, sel.r1, sel.c1)) {
			const got = await pivotSlicerFields(await readSheetFile(this.app.vault, file), sheet.name, sel.r1, sel.c1, parseXml).catch((e: Error) => e.message);
			if (typeof got === "string") new Notice(got);
			else new SlicerModal(this.app, got.name, got.fields, new Set(), save((b, fields) => insertPivotSlicers(b, sheet.name, sel.r1, sel.c1, fields, parseXml, serialize))).open();
			return;
		}
		const name = this.tableAt(sheet, sel)?.name, table = this.workbook?.tables?.find((t) => t.name === name), at = table && parseTarget(table.ref);
		if (!table || !at) return;
		const here = sel.c1 - at.start.col;
		new SlicerModal(this.app, table.name, table.columns.map((c, field) => ({ field, name: c })), new Set(here >= 0 && here < table.columns.length ? [here] : []), save((b, fields) => insertTableSlicers(b, table.name, fields, parseXml, serialize))).open();
	}

	/** Insert timeline: a strip of periods to filter the pivot table at the selected cell by. */
	private async newTimeline(sheet: Sheet, sel: Rect): Promise<void> {
		const file = this.file;
		if (!file || !this.canFormat() || this.cantChange("timelines")) return;
		if (this.refuseProtected(sheet, "objects", "insert timelines")) return;
		const got = await timelineFields(await readSheetFile(this.app.vault, file), sheet.name, sel.r1, sel.c1, parseXml).catch((e: Error) => e.message);
		if (typeof got === "string") {
			new Notice(got);
			return;
		}
		new TimelineModal(this.app, got.name, got.fields, async (field, level) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, (before) => insertTimeline(before, sheet.name, sel.r1, sel.c1, field, level, parseXml, serialize));
				return null;
			} catch (e) {
				return e instanceof SlicerError ? e.message : `Couldn't insert the timeline: ${(e as Error).message}`;
			}
		}).open();
	}

	/** Insert picture: a picture from the vault, placed with its top left at the selected cell. */
	private newPicture(sheet: Sheet, sel: Rect): void {
		const file = this.file;
		if (!file || !this.canFormat() || this.cantChange()) return;
		if (this.refuseProtected(sheet, "objects", "insert pictures")) return;
		new PicturePickModal(this.app, (picture) => {
			void (async () => {
				if (this.file !== file) return;
				const image = new Uint8Array(await this.app.vault.readBinary(picture));
				await this.plugin.editor.replace(file, (before) => insertPicture(before, sheet.name, { row: sel.r1, col: sel.c1 }, image, picture.name, parseXml, serialize));
			})().catch((e: Error) => new Notice(e instanceof DrawingError ? e.message : `Couldn't insert the picture: ${e.message}`));
		}).open();
	}

	/** Insert text box, or another shape: placed with its top left at the selected cell. */
	private newShape(sheet: Sheet, sel: Rect, kind: ShapeKind): void {
		const file = this.file;
		if (!file || !this.canFormat() || this.cantChange("shapes")) return;
		if (this.refuseProtected(sheet, "objects", kind === "textBox" ? "insert text boxes" : "insert shapes")) return;
		new ShapeModal(this.app, kind, async (shape) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, (before) => insertShape(before, sheet.name, { row: sel.r1, col: sel.c1 }, shape, parseXml, serialize));
				return null;
			} catch (e) {
				return e instanceof DrawingError ? e.message : `Couldn't insert it: ${(e as Error).message}`;
			}
		}).open();
	}

	/** Slicer settings: the caption, columns, style and button height of the slicer named `name`. */
	private async editSlicerAsk(name: string): Promise<void> {
		const file = this.file, sheet = this.currentSheet();
		if (!file || !sheet || this.cantChange("slicers")) return;
		if (this.refuseProtected(sheet, "objects", "change slicers")) return;
		let look;
		try {
			look = await slicerLook(await readSheetFile(this.app.vault, file), name, parseXml);
		} catch (e) {
			new Notice(e instanceof SlicerError ? e.message : `Couldn't read the slicer: ${(e as Error).message}`);
			return;
		}
		new SlicerEditModal(this.app, look, async (change) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, (before) => editSlicer(before, name, change, parseXml, serialize));
				return null;
			} catch (e) {
				return e instanceof SlicerError ? e.message : `Couldn't change the slicer: ${(e as Error).message}`;
			}
		}).open();
	}

	/** Edit shape: the text and colours of a shape, or of one in a group. */
	private async editShapeAsk(shown: Shown): Promise<void> {
		const file = this.file, sheet = this.currentSheet(), target = shown.target;
		if (!file || !sheet || !target || this.cantChange("shapes")) return;
		if (this.refuseProtected(sheet, "objects", "change shapes")) return;
		let shapes;
		try {
			shapes = await shapeFacts(await readSheetFile(this.app.vault, file), target, parseXml, serialize);
		} catch (e) {
			new Notice(e instanceof DrawingError ? e.message : `Couldn't read the shape: ${(e as Error).message}`);
			return;
		}
		new ShapeEditModal(this.app, shapes, async (key, change) => {
			if (this.file !== file) return "The workbook isn't open here anymore.";
			try {
				await this.plugin.editor.replace(file, (before) => editShape(before, target, key, change, parseXml, serialize));
				return null;
			} catch (e) {
				return e instanceof DrawingError ? e.message : `Couldn't change the shape: ${(e as Error).message}`;
			}
		}).open();
	}

	/** Lets a drawn chart, picture or shape be picked, dragged and resized, and given its menu, by mouse or finger: by
	 *  itself, or by a copy of it in the frozen cells (`el`). */
	private objectEvents(shown: Shown, el = shown.el): void {
		el.addClass("is-movable");
		let tap: { x: number; y: number; t: number } | null = null;
		el.addEventListener("pointerdown", (evt) => {
			if ((evt.target as HTMLElement).closest(".ingot-chart-edit, .ingot-slicer-item, .ingot-strip-bar, .ingot-object-handle, .ingot-object-more, .ingot-object-edit")) return;
			tap = null;
			if (evt.pointerType === "mouse" && evt.button !== 0) return;
			this.editing?.finish();
			// A finger taps one to pick it, and a swipe over it scrolls the sheet; once picked, it drags.
			if (evt.pointerType !== "mouse" && this.pickedKey !== objectKey(shown.target!)) {
				tap = { x: evt.clientX, y: evt.clientY, t: evt.timeStamp };
				return;
			}
			this.pickObject(shown);
			this.gridEl?.focus({ preventScroll: true });
			this.dragObject(shown, evt, null);
		});
		el.addEventListener("pointerup", (evt) => {
			const t = tap;
			tap = null;
			if (!t || Math.hypot(evt.clientX - t.x, evt.clientY - t.y) > 10 || evt.timeStamp - t.t > 600) return;
			this.pickObject(shown);
			this.gridEl?.focus({ preventScroll: true });
		});
		el.addEventListener("pointercancel", () => { tap = null; });
		el.addEventListener("contextmenu", (evt) => {
			if ((evt.target as HTMLElement).closest(".ingot-slicer-item, .ingot-strip-bar")) return;
			evt.preventDefault();
			evt.stopPropagation();
			this.pickObject(shown);
			this.objectMenu(shown, evt);
		});
	}

	/** Picks a drawn object (or none): a frame round it with handles to resize it by, and a button for its menu. */
	private pickObject(shown: Shown | null): void {
		for (const x of this.chartsShown) {
			for (const el of [x.el, ...x.panes]) {
				el.removeClass("is-picked");
				delete el.dataset.ignoreSwipe;
				el.querySelector(".ingot-object-frame")?.remove();
			}
		}
		this.pickedKey = shown?.target ? objectKey(shown.target) : null;
		if (shown?.target) for (const el of [shown.el, ...shown.panes]) this.frameObject(shown, el);
	}

	/** The picked object's frame, handles and buttons, on it or on a copy of it in the frozen cells. */
	private frameObject(shown: Shown, el: HTMLElement): void {
		el.addClass("is-picked");
		ownDrag(el);
		const frame = el.createDiv({ cls: "ingot-object-frame" });
		for (const h of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) {
			const handle = frame.createDiv({ cls: `ingot-object-handle is-${h}`, attr: { "aria-hidden": "true" } });
			handle.addEventListener("pointerdown", (evt) => {
				if (evt.pointerType === "mouse" && evt.button !== 0) return;
				this.dragObject(shown, evt, h);
			});
		}
		const what = shown.kind === "chart" ? "Chart" : shown.kind === "picture" ? "Picture" : "Shape";
		const more = frame.createEl("button", { cls: "ingot-object-more clickable-icon", attr: { type: "button", "aria-label": `${what} options` } });
		setIcon(more, "more-horizontal");
		more.addEventListener("pointerdown", (evt) => evt.stopPropagation());
		more.addEventListener("click", (evt) => {
			evt.stopPropagation();
			this.objectMenu(shown, evt);
		});
		// Its window opens from a pencil, as a chart's does, where there's room beside the menu's button.
		const edit = this.objectEdit(shown);
		if (!edit || shown.chart.width * this.zoom < 110) return;
		const pencil = frame.createEl("button", { cls: "ingot-object-edit clickable-icon", attr: { type: "button", "aria-label": edit.label } });
		setIcon(pencil, "pencil");
		pencil.addEventListener("pointerdown", (evt) => evt.stopPropagation());
		pencil.addEventListener("click", (evt) => {
			evt.stopPropagation();
			edit.open();
		});
	}

	/** The window that changes what a picked object shows, if it has one. */
	private objectEdit(shown: Shown): { label: string; open: () => void } | null {
		if (shown.editable) return { label: "Edit shape", open: () => void this.editShapeAsk(shown) };
		if (shown.slicer) return { label: "Slicer settings", open: () => void this.editSlicerAsk(shown.slicer!) };
		return null;
	}

	/** A picked object's menu: edit it, delete it, or bring it in front of the others or send it behind them. */
	private objectMenu(shown: Shown, evt: MouseEvent): void {
		const target = shown.target;
		if (!target) return;
		const menu = new Menu(), edit = this.objectEdit(shown);
		if (edit) menu.addItem((i) => i.setTitle(`${edit.label}…`).setIcon("pencil").onClick(edit.open));
		menu.addItem((i) => i.setTitle("Delete").setIcon("trash-2").onClick(() => this.deleteObject(shown)));
		menu.addItem((i) => i.setTitle("Bring to front").setIcon("bring-to-front").onClick(() => {
			this.changeObject(shown, "move it", (b) => orderDrawing(b, target, "front", parseXml, serialize), "chart" in target);
		}));
		menu.addItem((i) => i.setTitle("Send to back").setIcon("send-to-back").onClick(() => {
			this.changeObject(shown, "move it", (b) => orderDrawing(b, target, "back", parseXml, serialize), "chart" in target);
		}));
		menu.showAtMouseEvent(evt);
	}

	private deleteObject(shown: Shown): void {
		const target = shown.target;
		if (!target) return;
		const { timeline } = shown;
		if (!timeline) {
			this.changeObject(shown, "delete it", (b) => deleteDrawing(b, target, parseXml, serialize), false);
			return;
		}
		// The dates it picked are let go, and its pivot tables and what reads them follow.
		this.changeObject(shown, "delete it", async (b) => {
			const { bytes, report } = await deleteTimeline(b, target, timeline, parseXml, serialize);
			if (report?.skipped.length) new Notice(`Left as they were: ${report.skipped.slice(0, 3).join("; ")}`, 10000);
			return report ? this.plugin.editor.recalculated(b, bytes) : bytes;
		}, false);
	}

	/**
	 * Drags a picked object to move it, or one of its handles (`handle`: "nw", "e"…) to resize it; dropped, it's saved
	 * there. A corner keeps a picture's shape, and with Shift any object's, as in Excel.
	 */
	private dragObject(shown: Shown, evt: PointerEvent, handle: string | null): void {
		evt.preventDefault();
		evt.stopPropagation();
		const el = shown.el, grip = evt.currentTarget as HTMLElement;
		try {
			grip.setPointerCapture(evt.pointerId);
		} catch {
			// a pointer the browser no longer tracks: the moves still reach it
		}
		const x0 = evt.clientX, y0 = evt.clientY;
		const left0 = parseFloat(el.style.marginLeft) || 0, top0 = parseFloat(el.style.marginTop) || 0;
		// Taken hold of in the frozen cells, it's drawn where its copy is: past them, that's as far on as the sheet is scrolled.
		const pane = shown.panes.find((p) => p.contains(grip)), grid = this.gridEl;
		const past = { x: pane?.hasClass("is-frozen-col") ? grid?.scrollLeft ?? 0 : 0, y: pane?.hasClass("is-frozen-row") ? grid?.scrollTop ?? 0 : 0 };
		const w0 = shown.chart.width, h0 = shown.chart.height, zoom = this.zoom;
		// A line can be drawn out flat, and is when it's nearly so.
		const MIN = shown.bleed ? 0 : 8;
		const flat = (n: number) => (shown.bleed && n < 4 ? 0 : n);
		let moved = false;
		let place: Placement = { dx: 0, dy: 0, dw: 0, dh: 0 };
		const move = (e: PointerEvent) => {
			if (!moved && Math.hypot(e.clientX - x0, e.clientY - y0) < 3) return;
			// Counted in the sheet's own pixels, whatever the zoom.
			const dx = (e.clientX - x0) / zoom, dy = (e.clientY - y0) / zoom;
			if (!moved) {
				moved = true;
				shown.held = true;
				if (pane) {
					// The copy held keeps the pointer, so it's hidden rather than taken away.
					shown.panes.forEach((p) => p.addClass("is-held"));
					el.addClass("is-lifted");
				} else {
					shown.panes.forEach((p) => p.remove());
					shown.panes = [];
				}
			}
			let l = left0, t = top0, w = w0, h = h0;
			if (!handle) {
				l += dx;
				t += dy;
			} else {
				if (handle.includes("e")) w = w0 + dx;
				if (handle.includes("w")) w = w0 - dx;
				if (handle.includes("s")) h = h0 + dy;
				if (handle.includes("n")) h = h0 - dy;
				w = flat(Math.max(MIN, w));
				h = flat(Math.max(MIN, h));
				if (handle.length === 2 && (e.shiftKey || shown.kind === "picture") && w0 > 0 && h0 > 0) {
					const k = Math.max(w / w0, h / h0);
					w = Math.max(MIN, w0 * k);
					h = Math.max(MIN, h0 * k);
				}
				if (handle.includes("w")) l = left0 + w0 - w;
				if (handle.includes("n")) t = top0 + h0 - h;
			}
			place = { dx: Math.round(l - left0), dy: Math.round(t - top0), dw: Math.round(w - w0), dh: Math.round(h - h0) };
			el.setCssStyles({ marginLeft: `${left0 + past.x + place.dx * zoom}px`, marginTop: `${top0 + past.y + place.dy * zoom}px`, width: `${w0 + place.dw}px`, height: `${h0 + place.dh}px` });
			this.fitTurned(shown);
		};
		const end = () => {
			grip.removeEventListener("pointermove", move);
			grip.removeEventListener("pointerup", end);
			grip.removeEventListener("pointercancel", cancel);
			if (!moved) return;
			const p = place;
			if (!p.dx && !p.dy && !p.dw && !p.dh) {
				this.putBack(shown);
				return;
			}
			const target = shown.target!;
			const from = handle ? null : spotOf(shown.chart);
			if (from) {
				let x = left0 + p.dx * zoom, y = top0 + p.dy * zoom;
				// Dropped past the frozen cells it was in, it's on the cells showing there.
				const ends = this.frozenEnds();
				if (x >= ends.x) x += past.x;
				if (y >= ends.y) y += past.y;
				const to = this.spotAt(x, y, from);
				if (to) Object.assign(p, { from, to });
			}
			this.changeObject(shown, handle ? "resize it" : "move it", (b) => placeDrawing(b, target, p, parseXml, serialize), true);
		};
		const cancel = () => {
			grip.removeEventListener("pointermove", move);
			grip.removeEventListener("pointerup", end);
			grip.removeEventListener("pointercancel", cancel);
			if (moved) this.putBack(shown);
		};
		grip.addEventListener("pointermove", move);
		grip.addEventListener("pointerup", end);
		grip.addEventListener("pointercancel", cancel);
	}

	/** Puts a dragged object back where the file has it. */
	private putBack(shown: Shown): void {
		shown.held = false;
		shown.el.removeClass("is-lifted");
		shown.el.setCssStyles({ width: `${shown.chart.width}px`, height: `${shown.chart.height}px` });
		this.fitTurned(shown);
		this.placeCharts();
	}

	/** Fits a picture turned a quarter to its box, as wide as the box is tall. */
	private fitTurned(shown: Shown): void {
		const img = shown.el.querySelector<HTMLElement>("img.is-quarter");
		const w = parseFloat(shown.el.style.width), h = parseFloat(shown.el.style.height);
		img?.setCssStyles({ left: `${(w - h) / 2}px`, top: `${(h - w) / 2}px`, width: `${h}px`, height: `${w}px` });
	}

	/**
	 * Saves a change to a drawn object, as one undo step, unless the file or a protected sheet can't take it; then it's
	 * put back. `keep`: it stays picked after (a moved one is the same object; a deleted or reordered picture isn't).
	 */
	private changeObject(shown: Shown, doing: string, make: (before: Uint8Array) => Promise<Uint8Array>, keep: boolean): void {
		const file = this.file, sheet = this.currentSheet();
		if (!file || !sheet || !shown.target) return;
		if (this.cantChange() || this.refuseProtected(sheet, "objects", "change its pictures and charts")) {
			this.putBack(shown);
			return;
		}
		if (!keep) this.pickObject(null);
		this.whenFresh(sheet, () => {
			this.plugin.editor.replace(file, make).catch((e: Error) => {
				new Notice(e instanceof DrawingError ? e.message : `Couldn't ${doing}: ${e.message}`);
				this.putBack(shown);
			});
		});
	}

	/** Whether a pivot table is on a sheet whose protection keeps it as it is, after saying so. */
	private pivotsLocked(doing: string): boolean {
		const locked = this.workbook ? lockedPivots(this.workbook) : undefined;
		return !!locked && this.refuseProtected(locked, "pivotTables", doing);
	}

	/** Excel's Refresh All for pivot tables: each one's values worked out again from the cells it summarises. */
	private async refreshPivotTables(): Promise<void> {
		const file = this.file;
		if (!file || this.cantChange()) return;
		if (this.pivotsLocked("refresh its pivot tables")) return;
		let books: Map<string, AwayBook>;
		try {
			books = await this.pivotBooks(file);
		} catch (e) {
			new Notice(`Couldn't refresh the pivot tables: ${(e as Error).message}`);
			return;
		}
		if (this.file !== file) return;
		let report: RefreshReport | null = null;
		this.plugin.editor.replace(file, async (before) => {
			const r = await refreshAll(before, books, parseXml, serialize);
			report = r.report;
			// Formulas reading the pivot tables (GETPIVOTDATA) follow.
			return r.bytes === before ? before : this.plugin.editor.recalculated(before, r.bytes);
		}).then(() => {
			const r = report;
			if (!r) return;
			const parts = [r.changed ? `Refreshed: ${r.changed} ${r.changed === 1 ? "value" : "values"} changed.` : r.relaid.length ? "Refreshed." : r.skipped.length ? "Not all the pivot tables were refreshed." : "Refreshed: the pivot tables were up to date."];
			if (r.relaid.length) parts.push(`Laid out again for the items there are now: ${r.relaid.slice(0, 3).join(", ")}${r.relaid.length > 3 ? "…" : ""}`);
			if (r.newItems.length) parts.push(`New items need rows or columns of their own, which Excel adds when it refreshes: ${r.newItems.slice(0, 3).join(", ")}${r.newItems.length > 3 ? "…" : ""}`);
			if (r.refiltered.length) parts.push(`Value filters now pick other items, which Excel lays out when it refreshes: ${r.refiltered.slice(0, 3).join(", ")}${r.refiltered.length > 3 ? "…" : ""}`);
			if (r.skipped.length) parts.push(`Left as they were: ${r.skipped.slice(0, 3).join("; ")}${r.skipped.length > 3 ? "…" : ""}`);
			if (r.charts.length) parts.push(chartsLeft(r.charts));
			new Notice(parts.join("\n"), r.newItems.length || r.skipped.length || r.refiltered.length || r.charts.length ? 10000 : undefined);
		}, (e: Error) => new Notice(`Couldn't refresh the pivot tables: ${e.message}`));
	}

	/** The other workbooks its pivot tables summarise, by the link to each, read from the vault as they were last saved. */
	private async pivotBooks(file: TFile): Promise<Map<string, AwayBook>> {
		const out = new Map<string, AwayBook>(), { vault } = this.app;
		const links = await awayLinks(await readSheetFile(vault, file), parseXml);
		if (!links.length) return out;
		const paths = vault.getFiles().filter((f) => isSheetFile(f) && f.path !== file.path).map((f) => f.path);
		for (const target of new Set(links.map((l) => l.target))) {
			const name = linkFileName(target) || "another workbook", path = target ? await this.linkedFile(target, file.path, paths, true) : null, linked = path ? vault.getFileByPath(path) : null;
			if (!linked) {
				out.set(target, { why: path === undefined ? `no file was picked for ${name}` : `its data is in ${name}, which isn't in the vault` });
				continue;
			}
			try {
				out.set(target, { name: linked.name, book: await readWorkbook(await readSheetFile(vault, linked), parseXml) });
			} catch (e) {
				out.set(target, { why: e instanceof Locked ? `${linked.name} has a password. Open it in Ingot to unlock it, then refresh again` : `${linked.name} couldn't be read: ${(e as Error).message}` });
			}
		}
		return out;
	}

	/** Whether the workbook links to other workbooks ([1]Sheet1!A1) whose values Update links can read again. */
	canUpdateLinks(): boolean {
		return !!this.file && !isCsv(this.file) && !isOdsFile(this.file) && !isReadOnly(this.file) && !!this.workbook?.links?.some((l) => l);
	}

	/**
	 * The vault file a link means: its path, null when it isn't in the vault, undefined when several files have its name
	 * and none was picked. With `ask`, the user picks one, which is remembered while the workbook is open.
	 */
	private async linkedFile(target: string, from: string, paths: string[], ask: boolean): Promise<string | null | undefined> {
		const key = `${from}|${target}`;
		const picked = this.linkPicks.get(key);
		if (picked && paths.includes(picked)) return picked;
		const found = resolveLink(target, from, paths);
		if (found.length < 2) return found[0] ?? null;
		if (!ask) return undefined;
		const path = await pickLinkedFile(this.app, linkFileName(target), found);
		if (path) this.linkPicks.set(key, path);
		return path ?? undefined;
	}

	/**
	 * Excel's Data › Edit Links › Update Values: the values the workbook keeps of the workbooks it links to, read again from
	 * those in the vault (as they were last saved, as Excel reads a closed workbook), and its formulas worked out again.
	 * One undo step. Links to workbooks that aren't in the vault keep the values Excel last saved.
	 */
	async updateLinks(): Promise<void> {
		const file = this.file, links = this.workbook?.links;
		if (!file || !links?.some((l) => l) || this.cantChange()) return;
		const { vault } = this.app;
		const paths = vault.getFiles().filter((f) => isSheetFile(f) && f.path !== file.path).map((f) => f.path);
		const sources: (Workbook | null)[] = [];
		const names: string[] = [];
		const problems: string[] = [];
		for (const link of links) {
			const name = link?.target ? linkFileName(link.target) : "";
			names.push(name);
			sources.push(null);
			if (!link) continue;
			const path = link.target ? await this.linkedFile(link.target, file.path, paths, true) : null;
			if (path === undefined) {
				problems.push(`Didn't update the links to ${name}: no file was picked.`);
				continue;
			}
			const linked = path ? vault.getFileByPath(path) : null;
			if (!linked) {
				problems.push(`Couldn't find ${name || "a linked workbook"} in the vault. Its values stay as Excel last saved them.`);
				continue;
			}
			try {
				sources[sources.length - 1] = await readWorkbook(await readSheetFile(vault, linked), parseXml);
			} catch (e) {
				problems.push(e instanceof Locked ? `${linked.name} has a password. Open it in Ingot to unlock it, then update links again.` : `Couldn't read ${linked.name}: ${(e as Error).message}`);
			}
		}
		if (!sources.some((s) => s)) {
			new Notice(problems.join("\n"), 10000);
			return;
		}
		let report: LinkReport | null = null;
		this.plugin.editor.replace(file, async (before) => {
			const r = await updateLinks(before, sources, parseXml, serialize);
			report = r.report;
			// Formulas that use the linked cells follow.
			return r.bytes === before ? before : this.plugin.editor.recalculated(before, r.bytes);
		}).then(() => {
			const r = report;
			if (!r) return;
			const parts = [r.changed ? `Updated links: ${r.changed} ${r.changed === 1 ? "value" : "values"} changed.` : "Updated links: the values were up to date."];
			for (const m of r.missingSheets) parts.push(`${names[m.link - 1] || "A linked workbook"} has no sheet named ${m.sheet}. Its values stay as Excel last saved them.`);
			parts.push(...problems);
			new Notice(parts.join("\n"), parts.length > 1 ? 10000 : undefined);
		}, (e: Error) => new Notice(`Couldn't update links: ${e.message}`));
	}

	/** A workbook this one links to changed in the vault: offers to update links, once while the offer shows. */
	private async offerLinkUpdate(changed: TAbstractFile): Promise<void> {
		const file = this.file, links = this.workbook?.links;
		if (!file || !links || !isSheetFile(changed) || changed.path === file.path || !this.canUpdateLinks()) return;
		if (this.linkNotice?.containerEl.isConnected) return;
		const paths = this.app.vault.getFiles().filter((f) => isSheetFile(f) && f.path !== file.path).map((f) => f.path);
		for (const link of links) {
			if (!link?.target || await this.linkedFile(link.target, file.path, paths, false) !== changed.path) continue;
			const message = createFragment((d) => {
				d.appendText(`${changed.name} changed. ${file.basename} links to it. `);
				d.createEl("button", { text: "Update links" }).onclick = () => void this.updateLinks();
			});
			this.linkNotice = new Notice(message, 15000);
			return;
		}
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
			void this.paste(sheet, evt.clipboardData?.getData("text/plain") ?? "", evt.clipboardData?.getData("text/html") ?? "");
		});
		wrap.addEventListener("scroll", () => {
			if (this.crossing && !this.crossFrame) this.crossFrame = wrap.win.requestAnimationFrame(() => {
				this.crossFrame = 0;
				this.layoutMerges(true);
			});
			if (this.pending || !this.window) return;
			this.pending = true;
			// The window the sheet is in: the main one draws nothing while it's hidden, which a pop-out needn't be.
			wrap.win.requestAnimationFrame(() => {
				this.pending = false;
				this.fill();
			});
		}, { passive: true });
		// A press anywhere else on the grid lets a picked chart or picture go.
		wrap.addEventListener("pointerdown", (evt) => {
			if (this.pickedKey && !(evt.target as HTMLElement | null)?.closest?.(".ingot-charts .is-movable")) this.pickObject(null);
		}, { capture: true });
		return wrap;
	}

	/** How many rows and columns the grid shows: the sheet's, a margin past them to type into, and the cells its charts and pictures cover. */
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
		for (const p of this.pictures) {
			if (p.sheet !== sheet.name) continue;
			let { col, row } = p.from;
			for (let x = p.from.x + p.width; x > 0 && col < MAX_COLS; col++) x -= sheet.hiddenCols?.has(col) ? 0 : sheet.widths?.get(col) ?? sheet.defaultWidth ?? 64;
			for (let y = p.from.y + p.height; y > 0 && row < MAX_ROWS; row++) y -= sheet.hiddenRows?.has(row) ? 0 : sheet.heights?.get(row) ?? 20;
			rows = Math.max(rows, row);
			cols = Math.max(cols, col);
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
			pictures = await readPictures(data, parseXml, this.workbook ?? undefined).catch(() => null);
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
			let url = URL.createObjectURL(new Blob([p.data as Uint8Array<ArrayBuffer>], { type: p.mime }));
			const img = el.createEl("img", { attr: { src: url, alt: p.name ?? "Picture", draggable: "false" } });
			// Turned about the middle of its box, which a quarter turn has made as wide as it was tall.
			if (p.turn) {
				img.addClass("is-turned");
				if (isQuarter(p.turn.rot)) img.addClass("is-quarter");
				img.setCssStyles({ left: `${50 * (1 - p.turn.width / p.width)}%`, top: `${50 * (1 - p.turn.height / p.height)}%`, width: `${100 * p.turn.width / p.width}%`, height: `${100 * p.turn.height / p.height}%`, transform: `rotate(${p.turn.rot}deg) scale(${p.turn.flipH ? -1 : 1}, ${p.turn.flipV ? -1 : 1})` });
			}
			// A line's image is larger than its box, which may be flat: that's also what there is to take hold of.
			if (p.bleed) {
				el.addClass("is-line");
				img.addClass("is-turned");
				img.setCssStyles({ left: `${-p.bleed}px`, top: `${-p.bleed}px`, width: `calc(100% + ${2 * p.bleed}px)`, height: `calc(100% + ${2 * p.bleed}px)` });
			}
			const stand: ChartResult = { part: "", sheet: p.sheet, anchor: null, from: p.from, name: p.name ?? null, title: null, width: p.width, height: p.height, types: [], warnings: [], option: null };
			const target: DrawingTarget | undefined = p.drawing !== undefined && p.index !== undefined ? { sheet: p.sheet, drawing: p.drawing, index: p.index, ...(p.key !== undefined ? { key: p.key } : {}) } : undefined;
			if (p.slicer?.strip) this.timelineStrip(el, p, target, (svg) => {
				URL.revokeObjectURL(url);
				img.src = url = URL.createObjectURL(new Blob([svg], { type: p.mime }));
				// Its copies in the frozen rows and columns scroll with it.
				for (const pane of this.chartsShown.find((s) => s.el === el)?.panes ?? []) {
					pane.querySelector("img")!.src = url;
					const bar = pane.querySelector("input"), own = el.querySelector("input");
					if (bar && own) bar.value = own.value;
				}
			});
			else if (p.slicer) this.slicerButtons(el, p.slicer);
			this.chartsShown.push({ el, chart: stand, free: () => URL.revokeObjectURL(url), panes: [], target, kind: p.mime === "image/svg+xml" ? "shape" : "picture", ...(p.slicer?.timeline ? { timeline: p.slicer.timeline } : {}), ...(p.bleed ? { bleed: p.bleed } : {}), ...(p.shape ? { editable: true } : {}), ...(p.slicer?.name ? { slicer: p.slicer.name } : {}) });
		}
		for (const chart of charts) {
			const el = layer.createDiv({ cls: "ingot-chart", attr: { "aria-label": chart.title ?? chart.name ?? "Chart" } });
			el.setCssStyles({ width: `${chart.width}px`, height: `${chart.height}px` });
			this.chartsShown.push({ el, chart, free: drawChart(el, chart), panes: [], target: chart.part ? { sheet: sheet.name, chart: chart.part } : undefined, kind: "chart" });
			this.chartEditButton(el, chart, sheet);
		}
		for (const shown of this.chartsShown) if (shown.target) this.objectEvents(shown);
		const picked = this.chartsShown.find((x) => x.target && objectKey(x.target) === this.pickedKey);
		if (picked) this.pickObject(picked);
		else this.pickedKey = null;
		this.placeCharts();
	}

	/**
	 * A table slicer's buttons, over its picture: a click shows only that value, and Ctrl or Cmd adds or takes one away,
	 * as in Excel. Picking every value clears the filter.
	 */
	private slicerButtons(el: HTMLElement, slicer: NonNullable<Picture["slicer"]>, target?: DrawingTarget): void {
		if (slicer.pivot ?? slicer.timeline) el.dataset.slicerCache = slicer.pivot ?? slicer.timeline;
		for (const b of slicer.buttons) {
			const button = el.createEl("button", { cls: "ingot-slicer-item", attr: { type: "button", "aria-label": b.text, "aria-pressed": String(b.picked) } });
			button.setCssProps({ "--ingot-x": `${b.x}px`, "--ingot-y": `${b.y}px`, "--ingot-w": `${b.w}px`, "--ingot-h": `${b.h}px` });
			let dragged = false;
			if (slicer.timeline) {
				const drag = (on: HTMLElement, did: (dragged: boolean) => void) => this.dragPeriods(on, slicer, b, target, did);
				drag(button, (v) => { dragged = v; });
				this.periodDrags.set(button, drag);
			}
			button.addEventListener("click", (evt) => {
				evt.stopPropagation();
				if (dragged) return;
				if (slicer.pivot) {
					this.pickPivot(slicer, b, evt.ctrlKey || evt.metaKey);
					return;
				}
				if (slicer.timeline) {
					this.pickPeriod(slicer, b, evt.shiftKey || evt.ctrlKey || evt.metaKey);
					return;
				}
				const sheet = this.workbook?.sheets.find((s) => s.name === slicer.sheet);
				const f = sheet?.autoFilters?.find((x) => x.table === slicer.table);
				if (!sheet || !f) {
					new Notice("This slicer's table has no filter buttons. Turn them on (Add filters in the table's cell menu) to filter it from the slicer.");
					return;
				}
				const every = slicer.items ?? slicer.buttons, all = every.map((x) => x.text);
				let picked = new Set(every.filter((x) => x.picked).map((x) => x.text));
				if (evt.ctrlKey || evt.metaKey) {
					if (picked.has(b.text)) picked.delete(b.text);
					else picked.add(b.text);
					if (!picked.size) return;
				} else picked = new Set([b.text]);
				const columns = new Map<number, ColumnFilter>(f.columns);
				if (all.every((t) => picked.has(t))) columns.delete(slicer.col!);
				else columns.set(slicer.col!, tickedDates(sheet, f, slicer.col!, { values: [...picked].filter((t) => t !== "(blank)"), blank: picked.has("(blank)") }, (c) => this.isDayCell(c), !!this.workbook?.date1904));
				void this.changeFilter(sheet, f, { columns });
			});
		}
	}

	/** A drag from one of a timeline's periods to another picks all of them, as in Excel. A finger's scrolls the sheet until
	 *  the timeline is picked, as with any drawing. `did` is told whether one was, as a click follows it. */
	private dragPeriods(button: HTMLElement, slicer: NonNullable<Picture["slicer"]>, b: { start?: string; end?: string }, target: DrawingTarget | undefined, did: (dragged: boolean) => void): void {
		ownDrag(button);
		button.addEventListener("pointerdown", (evt) => {
			did(false);
			if (evt.pointerType === "mouse" ? evt.button !== 0 : !target || this.pickedKey !== objectKey(target)) return;
			const end = (e: PointerEvent) => {
				button.removeEventListener("pointerup", end);
				button.removeEventListener("pointercancel", end);
				if (e.type !== "pointerup") return;
				const all = Array.from(button.parentElement?.querySelectorAll<HTMLElement>(".ingot-slicer-item") ?? []);
				// The nearest in view: let go past either end, it's the last one there.
				const away = all.map((x) => { const r = x.getBoundingClientRect(); return Math.max(r.left - e.clientX, e.clientX - r.right, 0); });
				const to = slicer.buttons[away.indexOf(Math.min(...away))];
				if (!to?.start || !to.end || !b.start || !b.end || to.start === b.start) return;
				did(true);
				this.pickPeriod(slicer, { start: b.start < to.start ? b.start : to.start, end: b.end > to.end ? b.end : to.end }, false);
			};
			try {
				button.setPointerCapture(evt.pointerId);
			} catch {
				// a pointer the browser no longer tracks
			}
			button.addEventListener("pointerup", end);
			button.addEventListener("pointercancel", end);
		});
	}

	/** A timeline's periods, over its picture, and under them, when more than fit, a bar that scrolls to the rest. Only the
	 *  periods in view are drawn (`redraw` shows another image): years of days are thousands. */
	private timelineStrip(el: HTMLElement, p: Picture, target: DrawingTarget | undefined, redraw: (svg: string) => void): void {
		const slicer = p.slicer!, { data, accent } = slicer.strip!;
		const key = `${this.file?.path ?? ""}|${target ? objectKey(target) : slicer.timeline}`;
		let view = timelineView(data, p.width, p.height, accent), slider: HTMLInputElement | null = null;
		const buttons = () => {
			el.querySelectorAll(".ingot-slicer-item").forEach((b) => b.remove());
			this.slicerButtons(el, { ...slicer, buttons: view.buttons }, target);
			slider?.setAttr("aria-valuetext", view.buttons[0]?.text ?? "");
		};
		const go = (first: number) => {
			view = timelineView(data, p.width, p.height, accent, first);
			this.stripsAt.set(key, view.bar?.first ?? 0);
			if (slider) slider.value = String(view.bar?.first ?? 0);
			redraw(view.svg);
			buttons();
		};
		const { bar } = view;
		if (bar) {
			const row = ownDrag(el.createDiv({ cls: "ingot-strip-bar" }));
			row.setCssProps({ "--ingot-y": `${bar.y}px`, "--ingot-h": `${bar.h}px` });
			// The grid's own keys and picks aren't for these.
			for (const type of ["pointerdown", "keydown", "dblclick"]) row.addEventListener(type, (evt) => evt.stopPropagation());
			const arrow = (icon: string, label: string, by: number) => {
				const b = row.createEl("button", { cls: "clickable-icon", attr: { type: "button", "aria-label": label } });
				setIcon(b, icon);
				b.addEventListener("click", (evt) => {
					evt.stopPropagation();
					go((view.bar?.first ?? 0) + by);
					this.placeCharts();
				});
			};
			arrow("chevron-left", "Earlier dates", -bar.page);
			slider = row.createEl("input", { type: "range", attr: { min: "0", max: String(bar.last), step: "1", "aria-label": "Dates in view" } });
			slider.value = String(bar.first);
			slider.addEventListener("input", () => go(Number(slider!.value)));
			slider.addEventListener("change", () => this.placeCharts());
			arrow("chevron-right", "Later dates", bar.page);
		}
		// Where it was scrolled to, when the sheet is drawn again.
		const at = this.stripsAt.get(key);
		if (bar && at !== undefined && at !== bar.first) go(at);
		else buttons();
	}

	/** A click on a timeline's period: its pivot tables keep only that period's dates (with Shift, the span from those
	 *  picked to it), and are refreshed, as in Excel. */
	private pickPeriod(slicer: NonNullable<Picture["slicer"]>, b: { start?: string; end?: string }, extending: boolean): void {
		const file = this.file;
		if (!file || !b.start || !b.end || this.cantChange() || this.pivotsLocked("change its pivot tables")) return;
		let start = b.start, end = b.end;
		// The picked dates may be scrolled out of view.
		const on = slicer.strip?.data.picked;
		if (extending && on) {
			start = [start, on.start.toISOString().slice(0, 10)].sort()[0]!;
			end = [end, on.end.toISOString().slice(0, 10)].sort()[1]!;
		}
		let report: RefreshReport | null = null;
		this.plugin.editor.replace(file, async (before) => {
			const r = await pickTimeline(before, slicer.timeline!, start, end, parseXml, serialize);
			report = r.report;
			return this.plugin.editor.recalculated(before, r.bytes);
		}).then(() => {
			const r = report;
			if (r?.skipped.length) new Notice(`Left as they were: ${r.skipped.slice(0, 3).join("; ")}`, 10000);
			if (r?.charts.length) new Notice(chartsLeft(r.charts), 10000);
		}).catch((e: Error) => new Notice(`Couldn't filter with the timeline: ${e.message}`));
	}

	/** A click on a pivot table's slicer: its pivot tables keep only the picked items, and are refreshed, as in Excel. */
	private pickPivot(slicer: NonNullable<Picture["slicer"]>, b: NonNullable<Picture["slicer"]>["buttons"][number], adding: boolean): void {
		const file = this.file;
		if (!file || b.item === undefined || this.cantChange() || this.pivotsLocked("change its pivot tables")) return;
		let picked = new Set((slicer.items ?? slicer.buttons).filter((x) => x.picked && x.item !== undefined).map((x) => x.item!));
		if (adding) {
			if (picked.has(b.item)) picked.delete(b.item);
			else picked.add(b.item);
			if (!picked.size) return;
		} else picked = new Set([b.item]);
		let report: RefreshReport | null = null;
		this.plugin.editor.replace(file, async (before) => {
			const r = await pickPivotSlicer(before, slicer.pivot!, [...picked], parseXml, serialize);
			report = r.report;
			return this.plugin.editor.recalculated(before, r.bytes);
		}).then(() => {
			const r = report;
			if (r?.newItems.length) new Notice(`Some picked items aren't rows or columns of the pivot table yet; Excel adds them when it refreshes: ${r.newItems.slice(0, 3).join(", ")}${r.newItems.length > 3 ? "…" : ""}`, 10000);
			if (r?.skipped.length) new Notice(`Left as they were: ${r.skipped.slice(0, 3).join("; ")}`, 10000);
			if (r?.charts.length) new Notice(chartsLeft(r.charts), 10000);
		}).catch((e: Error) => new Notice(`Couldn't filter with the slicer: ${e.message}`));
	}

	/** A copy's slicer or timeline buttons, arrows and slider cover the original's in the frozen cells, and work them. */
	private standIn(copy: HTMLElement, el: HTMLElement): void {
		const own = el.querySelectorAll<HTMLElement>(".ingot-slicer-item, .ingot-strip-bar button");
		copy.querySelectorAll<HTMLElement>(".ingot-slicer-item, .ingot-strip-bar button").forEach((b, i) => {
			b.setAttr("tabindex", "-1");
			let dragged = false;
			if (own[i]) this.periodDrags.get(own[i])?.(b, (v) => { dragged = v; });
			b.addEventListener("click", (evt) => {
				evt.stopPropagation();
				if (!dragged) own[i]?.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, ctrlKey: evt.ctrlKey, metaKey: evt.metaKey, shiftKey: evt.shiftKey }));
			});
		});
		const bar = copy.querySelector<HTMLElement>(".ingot-strip-bar"), slider = bar?.querySelector("input"), to = el.querySelector<HTMLInputElement>(".ingot-strip-bar input");
		if (!bar || !slider || !to) return;
		for (const type of ["pointerdown", "keydown", "dblclick"]) bar.addEventListener(type, (evt) => evt.stopPropagation());
		slider.setAttr("tabindex", "-1");
		slider.value = to.value;
		for (const type of ["input", "change"]) slider.addEventListener(type, () => {
			to.value = slider.value;
			to.dispatchEvent(new Event(type));
		});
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
		const { x: colsEnd, y: rowsEnd } = this.frozenEnds();
		// On a wide sheet a chart's column may not be drawn: where columns are comes from their widths instead.
		const lefts = this.colWindow ? this.columnLefts() : null;
		// At a zoom each is drawn at its own size and scaled whole, so its text and lines scale with it.
		const zoom = this.zoom;
		for (const shown of this.chartsShown) {
			const { el, chart } = shown;
			// Being dragged, or saved where it was dropped: stays where it is until it's drawn again.
			if (shown.held) continue;
			shown.panes.forEach((p) => p.remove());
			shown.panes = [];
			const from = spotOf(chart), colAt = from ? this.colBox(heads, lefts, from.col) : null;
			const top = from ? this.rowTop(table, from.row) : null;
			el.toggleClass("is-hidden", !from || !colAt || top === null);
			if (!from || !colAt || top === null) continue;
			const rowH = table.querySelector<HTMLElement>(`tr[data-row="${from.row}"]`)?.offsetHeight ?? this.window?.rowH ?? 0;
			const x = table.offsetLeft + colAt.left + Math.min(from.x * zoom, colAt.width), y = top + Math.min(from.y * zoom, rowH);
			el.setCssStyles({ marginLeft: `${x}px`, marginTop: `${y}px`, transform: zoom === 1 ? "" : `scale(${zoom})` });
			const w = el.offsetWidth, h = el.offsetHeight, over = shown.bleed ?? 0;
			const inRows = y < rowsEnd, inCols = x < colsEnd;
			// Cut to the frozen rows, or columns, or both, and pinned to them.
			const pane = (rows: boolean, cols: boolean) => {
				const p = el.cloneNode(true) as HTMLElement;
				p.removeClass("ingot-chart");
				p.removeClass("is-picked");
				delete p.dataset.ignoreSwipe;
				p.addClass("ingot-chart-pane");
				p.querySelector(".ingot-object-frame")?.remove();
				p.setAttr("aria-hidden", "true");
				// Frozen cells cover the chart's own Edit chart button, so the copy's stands in for it.
				const button = p.querySelector<HTMLElement>(".ingot-chart-edit");
				button?.setAttr("tabindex", "-1");
				button?.addEventListener("click", (evt) => {
					evt.stopPropagation();
					el.querySelector<HTMLElement>(".ingot-chart-edit")?.click();
				});
				this.standIn(p, el);
				p.toggleClass("is-frozen-row", rows);
				p.toggleClass("is-frozen-col", cols);
				p.setCssStyles({
					top: rows ? `${y}px` : "", left: cols ? `${x}px` : "",
					clipPath: `inset(${-over}px ${cols ? Math.max(-over, w - (colsEnd - x) / zoom) : -over}px ${rows ? Math.max(-over, h - (rowsEnd - y) / zoom) : -over}px ${-over}px)`,
				});
				if (shown.target) {
					this.objectEvents(shown, p);
					if (objectKey(shown.target) === this.pickedKey) this.frameObject(shown, p);
				}
				layer.appendChild(p);
				shown.panes.push(p);
			};
			if (inRows) pane(true, false);
			if (inCols) pane(false, true);
			if (inRows && inCols) pane(true, true);
		}
	}

	/** Where a column starts in the grid's table, and its width, or null past the last. `lefts`: where columns are on a wide sheet. */
	private colBox(heads: HTMLCollection, lefts: number[] | null, col: number): { left: number; width: number } | null {
		const head = lefts ? undefined : heads[col] as HTMLElement | undefined;
		const at = lefts ? (col < lefts.length - 1 ? { left: lefts[col]!, width: lefts[col + 1]! - lefts[col]! } : null) : head ? { left: head.offsetLeft, width: head.offsetWidth } : null;
		// A frozen column header is pinned, so its offset moves as the grid scrolls; where it's pinned doesn't.
		return at && col <= this.frozen.cols ? { ...at, left: this.frozenLefts[col] ?? at.left } : at;
	}

	/** The cell at a place in the grid, from its top left, and how far into it, in the sheet's own pixels; looked for outwards
	 *  from the cell `near`. */
	private spotAt(x: number, y: number, near: Spot): Spot | null {
		const table = this.gridEl?.querySelector<HTMLElement>("table.ingot-grid"), heads = table?.querySelector("thead tr")?.children;
		if (!table || !heads) return null;
		const lefts = this.colWindow ? this.columnLefts() : null;
		// The last line that starts at or before a place; hidden ones have none.
		const find = (at: number, from: number, last: number, start: (n: number) => number | null) => {
			let n = from;
			while (n > 1 && (start(n) ?? Infinity) > at) n--;
			for (let k = n + 1; k <= last; k++) {
				const s = start(k);
				if (s === null) continue;
				if (s > at) break;
				n = k;
			}
			const s = start(n);
			return s === null ? null : { n, off: Math.max(0, Math.round((at - s) / this.zoom)) };
		};
		const c = find(x, near.col, lefts ? lefts.length - 2 : heads.length - 1, (n) => { const b = this.colBox(heads, lefts, n); return b ? table.offsetLeft + b.left : null; });
		const r = find(y, near.row, this.size.rows, (n) => this.rowTop(table, n));
		return c && r ? { col: c.n, row: r.n, x: c.off, y: r.off } : null;
	}

	/** Where the frozen columns and rows end, from the grid's top left; 0 without any. */
	private frozenEnds(): { x: number; y: number } {
		const table = this.gridEl?.querySelector<HTMLElement>("table.ingot-grid"), heads = table?.querySelector("thead tr")?.children;
		if (!table || !heads) return { x: 0, y: 0 };
		const lastRow = this.frozen.rows ? table.querySelector<HTMLElement>("thead tr.is-last-frozen") : null;
		const lastCol = this.frozen.cols ? heads[this.frozen.cols] as HTMLElement | undefined : undefined;
		return {
			x: lastCol ? table.offsetLeft + (this.frozenLefts[this.frozen.cols] ?? lastCol.offsetLeft) + lastCol.offsetWidth : 0,
			y: lastRow ? table.offsetTop + lastRow.offsetTop + lastRow.offsetHeight : 0,
		};
	}

	/** Where a row starts, down from the top of the grid's scroll box, whether or not a long sheet has drawn it. */
	private rowTop(table: HTMLElement, row: number): number | null {
		const tr = table.querySelector<HTMLElement>(`tr[data-row="${row}"]`);
		if (tr) return table.offsetTop + tr.offsetTop;
		const w = this.window;
		if (!w || row <= this.frozen.rows || row > w.rows) return null;
		return table.offsetTop + w.headH + w.at.top(row);
	}

	/** Whether a row with no height in the file is drawn taller than the others, for text that wraps, is turned or is large. */
	private rowsGrow(sheet: Sheet): boolean {
		for (const [ref, cell] of sheet.cells) {
			const s = cell.text ? this.styleOf(sheet, ref, cell) : undefined;
			if ((s?.wrap || s?.rotate || (s?.size && s.baseSize && s.size > s.baseSize * 1.1)) && !sheet.heights?.has(parseA1(ref)?.row ?? 0)) return true;
		}
		return false;
	}

	private renderGrid(sheet: Sheet, info: HTMLElement): void {
		// A margin of empty cells past the data, to type into.
		const { rows, cols } = this.gridSize(sheet);
		const wide = cols > COL_WINDOW_AT;
		const windowed = wide || rows > (Platform.isMobile ? WINDOW_AT_MOBILE : WINDOW_AT) || rows * cols > WINDOW_AT_CELLS_GROWING || (rows * cols > WINDOW_AT_CELLS && !this.rowsGrow(sheet));
		this.zoom = this.zoomOf(sheet);
		this.headings = this.headingsOf(sheet);
		this.gridEl!.setCssProps({ "--ingot-zoom": String(this.zoom) });
		const table = this.gridEl!.createEl("table", { cls: "ingot-grid" });
		this.partly = windowed;
		if (windowed) table.addClass("is-windowed");
		table.toggleClass("is-plain", !!sheet.hides?.grid);
		// The headings keep their cells, with no room taken: rows, columns and frozen panes are placed by them.
		table.toggleClass("is-headless", !this.headings);
		this.widthKey = widthKey(sheet);
		this.hiddenKey = hiddenKey(sheet);
		// Rows of a long sheet come and go as the grid scrolls, so its columns get fixed widths instead of fitting the
		// rows on screen; so do a sheet's columns when the file sets their widths.
		if (windowed || sheet.widths?.size) {
			table.addClass("is-fixed");
			const widths = [this.headings ? Math.max(48, String(rows).length * 9 + 18) : 0, ...columnWidths(sheet, cols)].map((w) => zoomed(w, this.zoom));
			const group = table.createEl("colgroup");
			for (const w of widths) group.createEl("col", { attr: { style: `width: ${w}px` } });
			table.style.width = `${widths.reduce((a, b) => a + b, 0)}px`;
		}
		this.size = { rows, cols };
		this.frozen = { rows: Math.min(sheet.frozen?.rows ?? 0, rows - 1, 50), cols: Math.min(sheet.frozen?.cols ?? 0, cols - 1, 20) };
		this.frozenLefts = [];
		this.standing.clear();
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
			this.standMerges(sheet);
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
			this.window = { sheet, info, rows, cols, body, top, bottom, rowH: rowH || 24 * this.zoom, headH: thead.getBoundingClientRect().height, first: 0, last: -1, measured: rowH > 0, at: new RowOffsets(shownHeights(sheet), this.frozen.rows, rowH || 24 * this.zoom, this.zoom) };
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
		// Keeps a cell scrolled into view clear of these. Not as variables, which would style every cell again.
		grid.style.scrollPaddingTop = `${top}px`;
		if (this.window && top) this.window.headH = top;
		const heads = thead.firstElementChild ? Array.from(thead.firstElementChild.children) as HTMLElement[] : [];
		let left = heads[0]?.getBoundingClientRect().width ?? 0;
		this.frozenLefts = [];
		for (let c = 1; c <= this.frozen.cols; c++) {
			this.frozenLefts[c] = left;
			left += heads[c]?.getBoundingClientRect().width ?? 0;
		}
		grid.style.scrollPaddingLeft = `${this.frozen.cols ? left : heads[0]?.getBoundingClientRect().width ?? 0}px`;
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
			td.removeClass("ingot-merge-anchor");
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
		if (!cell) {
			this.filterButton(td, sheet, ref);
			this.sparkline(td, sheet, ref);
			if (ref === this.fillCorner()) this.addFillHandle(td);
			return;
		}
		if (cell.value === null && cell.formula) {
			td.setText(`=${cell.formula}`);
			td.addClass("ingot-uncalculated");
			td.setAttr("title", "Not calculated yet: open and save this file in Excel to see its value");
		} else if (typeof cell.value === "string" && cell.value.includes("[[")) {
			renderLinks(this.app, td, cell.value, this.file?.path ?? "", this, VIEW_TYPE_XLSX);
		} else if (cell.rich) {
			const own = this.styleOf(sheet, ref, cell);
			paintRuns(td, cell.rich, own, own?.size ?? own?.baseSize ?? this.workbook?.styles?.[0]?.baseSize ?? 11);
		} else {
			td.setText(cell.text);
		}
		if (typeof cell.value === "number") td.addClass("ingot-num");
		if (cell.error) td.addClass("ingot-err");
		if (look?.fmt && typeof cell.value === "number" && !look.hideValue) td.setText(formatNumber(cell.value, look.fmt, this.workbook?.date1904));
		if (look?.hideValue || (sheet.hides?.zeros && cell.value === 0)) td.empty();
		if (look?.icon) td.prepend(createSpan({ cls: "ingot-cf-icon", text: look.icon.glyph, attr: { style: `color: ${look.icon.color}` } }));
		const own = this.styleOf(sheet, ref, cell);
		turnText(td, own?.rotate);
		if (own?.shrink && !own.wrap && !own.rotate) this.shrinkText(td);
		else if (typeof cell.value === "number" && !merge && !own?.wrap && !own?.rotate && this.tooWide(sheet, ref, td.textContent ?? "", own)) {
			const general = !look?.fmt && (own?.fmt ?? "General") === "General" && /[.,]\d+$/.test(cell.text);
			this.shrinkText(td, LEAST_NUMBER, general ? { text: cell.text, value: cell.value } : undefined);
		}
		if (merge) this.mergeBox(td, merge);
		else if (own?.wrap && !own.rotate && this.partly && td.firstChild) {
			// Where only the rows in view are drawn, wrapped text is cut off at its row's height, so the row keeps it.
			const box = createDiv({ cls: "ingot-wrap-box" });
			while (td.firstChild) box.appendChild(td.firstChild);
			td.appendChild(box);
		}
		this.filterButton(td, sheet, ref);
		this.sparkline(td, sheet, ref);
		if (ref === this.fillCorner()) this.addFillHandle(td);
	}

	/** Whether a number may not fit its column, whose width is made for Excel's narrower digits: worth measuring. */
	private tooWide(sheet: Sheet, ref: string, text: string, own?: CellStyle): boolean {
		// A width the file doesn't set is guessed from what's in the column, so it fits.
		const width = sheet.widths?.get(parseA1(ref)?.col ?? 0) ?? sheet.defaultWidth;
		return !!width && text.length * charPx() * (own?.size && own.baseSize ? own.size / own.baseSize : 1) + 6 > width;
	}

	/** Cells whose text is to fit that are waiting to be measured, all at once when the grid next draws, and how small it may get. */
	private shrinking = new Map<HTMLElement, { least: number; round?: { text: string; value: number } }>();

	/** Makes a cell's text small enough to fit its width, as Excel does with Shrink to fit; left as it is if that's less than `least` of its size. A number without a format (`round`) loses decimals first, as in Excel. */
	private shrinkText(td: HTMLElement, least = 0, round?: { text: string; value: number }): void {
		this.shrinking.set(td, { least, ...(round ? { round } : {}) });
		if (this.shrinking.size > 1) return;
		// Merged cells' boxes are given their size as the grid draws, so theirs are measured just after.
		// Not the cell's own window: one no longer in the sheet can belong to a window that's closed.
		const win = this.contentEl.win;
		win.requestAnimationFrame(() => win.requestAnimationFrame(() => {
			const waiting = [...this.shrinking].filter(([el]) => el.isConnected), cells = waiting.map(([el]) => el);
			this.shrinking.clear();
			const texts: [Node, string][] = [];
			const measure = (el: HTMLElement) => {
				const box = el.querySelector<HTMLElement>(".ingot-merge-box") ?? el, host = el.querySelector<HTMLElement>(".ingot-merge-text") ?? el;
				const shown = Array.from(host.childNodes).filter((n) => !(n.instanceOf(HTMLElement) && n.matches(".ingot-fill-handle, .ingot-filter-btn")));
				if (!shown.length) return null;
				const range = el.doc.createRange(), style = getComputedStyle(box);
				range.setStartBefore(shown[0]!);
				range.setEndAfter(shown.at(-1)!);
				const need = range.getBoundingClientRect().width;
				const room = box.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight);
				// Half a pixel to spare: clientWidth is rounded, and Safari cuts text off for less.
				return need > room && room > 0 ? { shown, need, room: room - 0.5, size: parseFloat(getComputedStyle(el).fontSize) } : null;
			};
			const smaller = (size: number, by: number) => Math.floor(size * Math.max(0.05, by) * 100) / 100;
			const usual = cells.map((el) => ({ set: el.style.fontSize, size: 0 }));
			let sizes = waiting.map(([el, { least, round }], i) => {
				const over = measure(el);
				if (!over) return null;
				const { shown, need, room } = over;
				usual[i]!.size = over.size;
				let by = room / need;
				const node = round && shown.find((n) => n.nodeType === 3 && n.nodeValue === round.text);
				if (node) {
					const fit = fitNumber(round.text, need, room, round.value, true, 0.85);
					if (/^-?[\d.,]+$/.test(fit.text)) {
						texts.push([node, fit.text]);
						by = fit.size ?? 1;
					}
				}
				return by >= least ? (by < 1 ? smaller(over.size, by) : over.size) : null;
			});
			for (const [node, text] of texts) node.nodeValue = text;
			// A smaller font isn't narrower by as much (Apple's spaces its letters wider), so what's still too wide is measured again.
			for (let pass = 0; pass < 3 && sizes.some((n) => n !== null); pass++) {
				cells.forEach((el, i) => { if (sizes[i] !== null) el.setCssStyles({ fontSize: `${sizes[i]!}px` }); });
				sizes = sizes.map((n, i) => {
					const over = n === null ? null : measure(cells[i]!);
					return over && smaller(over.size, over.room / over.need);
				});
				sizes.forEach((n, i) => {
					if (n === null || n >= usual[i]!.size * waiting[i]![1].least) return;
					cells[i]!.setCssStyles({ fontSize: usual[i]!.set });
					sizes[i] = null;
				});
			}
		}));
	}

	/** Sparklines on the sheet showing, by cell, with the scale each group's settings fix; made again when it changes. */
	private sparks: { sheet: Sheet; cells: Map<string, { group: SparklineGroup; data: string; scale: { min?: number; max?: number } }> } | null = null;

	/** Draws a cell's sparkline, if it has one, behind what's in it. */
	private sparkline(td: HTMLElement, sheet: Sheet, ref: string): void {
		if (!sheet.sparklines?.length) {
			td.removeClass("ingot-sparkline");
			return;
		}
		if (this.sparks?.sheet !== sheet) {
			const cells = new Map<string, { group: SparklineGroup; data: string; scale: { min?: number; max?: number } }>();
			const sheets = this.workbook?.sheets ?? [sheet];
			for (const group of sheet.sparklines) {
				const scale = groupScale(group, group.min.type === "group" || group.max.type === "group" ? group.lines.map((l) => sparklineValues(l.data, sheets, sheet, group.showHidden)) : []);
				for (const l of group.lines) cells.set(l.cell.toUpperCase(), { group, data: l.data, scale });
			}
			this.sparks = { sheet, cells };
		}
		const spark = this.sparks.cells.get(ref);
		if (!spark) {
			td.removeClass("ingot-sparkline");
			return;
		}
		const z = this.zoom, w = Math.max(20, (td.offsetWidth / z) || sheet.widths?.get(parseA1(ref)!.col) || sheet.defaultWidth || 64), h = Math.max(12, (td.offsetHeight / z) || 20);
		const svg = sparklineSvg(spark.group, sparklineValues(spark.data, this.workbook?.sheets ?? [sheet], sheet, spark.group.showHidden), w, h, spark.scale);
		td.addClass("ingot-sparkline");
		td.setCssProps({ "--ingot-sparkline": `url("data:image/svg+xml,${encodeURIComponent(svg)}")` });
	}

	/** The filter over a heading cell, and its column, if it has one. */
	private filterAt(sheet: Sheet, ref: string): AutoFilter | undefined {
		const p = parseA1(ref);
		return p ? sheet.autoFilters?.find((f) => f.range.r1 === p.row && p.col >= f.range.c1 && p.col <= f.range.c2) : undefined;
	}

	/** A heading cell under a filter gets its button: a funnel when its column is filtered. */
	private filterButton(td: HTMLElement, sheet: Sheet, ref: string): void {
		td.querySelector(".ingot-filter-btn")?.remove();
		const f = this.filterAt(sheet, ref);
		td.toggleClass("ingot-filter-head", !!f);
		if (!f) return;
		const col = parseA1(ref)!.col;
		const on = f.columns.has(col);
		const btn = createSpan({ cls: `ingot-filter-btn clickable-icon${on ? " is-active" : ""}`, attr: { role: "button", "aria-label": on ? "Filtered: change filter" : "Filter" } });
		setIcon(btn, on ? "filter" : "chevron-down");
		for (const type of ["pointerdown", "mousedown", "touchstart", "dblclick"]) btn.addEventListener(type, (e) => e.stopPropagation());
		btn.addEventListener("click", (e) => {
			e.stopPropagation();
			e.preventDefault();
			// Filters by colour and icon go by what conditional formatting shows, formula rules included.
			this.whenFresh(sheet, (s) => void this.conditionsDone(s).then(() => this.openFilter(s, ref)));
		});
		td.appendChild(btn);
	}

	/** A filter button's list: sort by the column, or choose the values it shows. */
	private openFilter(sheet: Sheet, ref: string): void {
		const f = this.filterAt(sheet, ref);
		if (!f || !this.file) return;
		const col = parseA1(ref)!.col;
		const now = f.columns.get(col);
		if (now && "other" in now) {
			new Notice("This column has a kind of filter Ingot can't work out. Change that filter in Excel.");
			return;
		}
		const ods = !!this.file && isOdsFile(this.file);
		// The colours and icons the column's cells show, and whether it has dates, for Excel's filters by them.
		const looks = this.filterLooks(sheet);
		const { values, blank } = columnValues(sheet, f, col, rowsForList(sheet, f, col, !!this.workbook?.date1904, this.isDateCell, looks));
		const fills = new Map<string, string | null>(), fonts = new Map<string, string | null>(), icons = new Map<string, { set: string; id: number | null; glyph?: string; color?: string }>();
		let dates = false;
		for (let r = f.range.r1 + 1; r <= f.range.r2; r++) {
			const l = looks.at(r, col);
			fills.set((l.fill ?? "").toLowerCase(), l.fill?.toLowerCase() ?? null);
			fonts.set((l.color ?? "").toLowerCase(), l.color?.toLowerCase() ?? null);
			// An .ods file keeps filters by colour, but not by icon.
			const icon = ods ? undefined : this.condLook(sheet, `${indexToCol(col)}${r}`)?.icon;
			if (icon?.set !== undefined) icons.set(`${icon.set}|${icon.id}`, { set: icon.set, id: icon.id!, glyph: icon.glyph, color: icon.color });
			const c = sheet.cells.get(`${indexToCol(col)}${r}`);
			dates ||= typeof c?.value === "number" && this.isDateCell(c);
		}
		if (icons.size) icons.set("none", { set: [...icons.values()][0]!.set, id: null });
		const colors = [
			...(fills.size > 1 ? [...fills.values()].map((css) => ({ cell: true, css })) : []),
			...(fonts.size > 1 || (fonts.size === 1 && !fonts.has("")) ? [...fonts.values()].map((css) => ({ cell: false, css })) : []),
		];
		// Date groups ticked in Excel show here as the values they take in.
		let shownAs = now;
		if (now && "values" in now && now.dates?.length) {
			const rows = hiddenBy(sheet, { ...f, columns: new Map([[col, now]]) }, !!this.workbook?.date1904, this.isDateCell).show;
			shownAs = { values: rows.map((r) => sheet.cells.get(`${indexToCol(col)}${r}`)?.text.trim() ?? "").filter(Boolean), blank: now.blank };
		}
		const heading = sheet.cells.get(ref)?.text || ref;
		new FilterModal(this.app, heading, {
			values, blank,
			basic: ods,
			now: shownAs && "color" in shownAs && shownAs.color.dxf !== undefined
				? { color: { cell: shownAs.color.cell, css: (shownAs.color.cell ? looks.dxf(shownAs.color.dxf)?.fill : looks.dxf(shownAs.color.dxf)?.color)?.toLowerCase() ?? null } }
				: shownAs ?? null,
			dates, colors, icons: [...icons.values()],
			typed: (val) => (/^-?\d+(?:\.\d+)?(?:E[+-]?\d+)?$/i.test(val) ? this.dialogNumber(val) : val),
			sort: (descending) => void this.sortCells(sheet, { r1: f.range.r1 + 1, c1: f.range.c1, r2: f.range.r2, c2: f.range.c2 }, descending, col),
			apply: (keep) => {
				const columns = new Map<number, ColumnFilter>(f.columns);
				if (keep && "values" in keep && dates && !ods) keep = tickedDates(sheet, f, col, keep, (c) => this.isDayCell(c), !!this.workbook?.date1904);
				// A number, money, percent or date typed in a condition is the number Excel saves.
				if (keep && "custom" in keep) keep = { ...keep, custom: keep.custom.map((c) => {
					if (/(^|[^~])[*?]/.test(c.val)) return c;
					const v = this.ruleNumber(c.val);
					return v !== null ? { ...c, val: String(v) } : c;
				}) };
				// The colour already filtered by keeps its format.
				if (keep && "color" in keep && now && "color" in now && now.color.dxf !== undefined && keep.color.cell === now.color.cell) {
					const d = looks.dxf(now.color.dxf);
					const had = (keep.color.cell ? d?.fill : d?.color)?.toLowerCase() ?? null;
					if (had === keep.color.css) keep = now;
				}
				if (keep) columns.set(col, keep);
				else columns.delete(col);
				void this.changeFilter(sheet, f, { columns });
			},
		}).open();
	}

	/** Adds filter buttons over the selected block, or the block around the selected cell, as Excel's Data › Filter. */
	private addFilter(sheet: Sheet, sel: Rect): void {
		const single = sel.r1 === sel.r2 && sel.c1 === sel.c2;
		const range = single ? currentRegion(sheet, sel.r1, sel.c1) : this.usedPart(sheet, sel);
		if (!range) {
			new Notice("Select the cells to filter, headings included.");
			return;
		}
		const meets = (t: { r1: number; c1: number; r2: number; c2: number }) => t.r1 <= range.r2 && range.r1 <= t.r2 && t.c1 <= range.c2 && range.c1 <= t.c2;
		const table = (this.workbook?.tables ?? []).find((t) => t.sheet === sheet.name && (() => { const r = parseTarget(t.ref); return !!r && meets({ r1: r.start.row, c1: r.start.col, r2: r.end.row, c2: r.end.col }); })());
		if (table) {
			// Data › Filter in a table turns its filter buttons on and off, as in Excel.
			void this.saveRules(sheet, "change the table's filter buttons", (b) => changeTable(b, table.name, { option: "filter", on: !table.filterButtons }, parseXml, serialize));
			return;
		}
		void this.changeFilter(sheet, { range, columns: new Map() }, { add: true });
	}

	/** Data validation, conditional formatting, tables and names: Excel's Data and Formulas tabs, in the cell menu. */
	private ruleItems(menu: Menu, sheet: Sheet, sel: Rect, evt: MouseEvent): void {
		const item = (title: string, icon: string, run: (s: Sheet) => void) => menu.addItem((i) => i.setTitle(title).setIcon(icon).onClick(() => this.whenFresh(sheet, run)));
		item("Data validation…", "list-checks", (s) => this.editValidation(s, sel));
		item("Conditional formatting…", "palette", (s) => this.newCondition(s, sel));
		const rules = (sheet.conditions ?? []).some((b) => b.ranges.some((r) => r.r1 <= sel.r2 && sel.r1 <= r.r2 && r.c1 <= sel.c2 && sel.c1 <= r.c2));
		if (sheet.conditions?.length) item("Manage rules…", "list-ordered", (s) => this.manageRules(s, sel));
		if (rules) item("Clear formatting rules", "eraser", (s) => void this.saveRules(s, "clear the rules", (b) => clearConditions(b, s.name, [this.ruleRect(sel)], parseXml, serialize)));
		// An .ods file has no tables or pivot tables Ingot can save.
		const ods = !!this.file && isOdsFile(this.file), table = ods ? undefined : this.tableAt(sheet, sel);
		if (table) {
			item(`Rename table ${table.name}…`, "pencil", () => this.renameTableAsk(table.name));
			item(`Design ${table.name}…`, "layout-template", (s) => this.tableDesign(s, table.name, evt));
			item(`Convert ${table.name} to range`, "table-2", (s) => void this.saveRules(s, "convert the table", (b) => convertTable(b, table.name, parseXml, serialize), true));
		} else if (!ods) item("Format as table", "table", (s) => this.formatAsTable(s, sel));
		if (!ods) item("Insert pivot table…", "table-properties", (s) => this.newPivot(s, sel));
		item("Define name…", "tag", (s) => this.editName(undefined, s, sel));
		item("Names…", "tags", () => this.manageNames());
	}

	/** The cells a rule covers: a whole column or row selected is the whole of it, as in Excel, not just the rows drawn. */
	private ruleRect(sel: Rect): Rect {
		const r = this.clipped(sel);
		if (sel.r1 === 1 && sel.r2 >= this.size.rows) r.r2 = MAX_ROW;
		if (sel.c1 === 1 && sel.c2 >= this.size.cols) r.c2 = MAX_COL;
		return r;
	}

	private clipped(sel: Rect): Rect {
		return { r1: sel.r1, c1: sel.c1, r2: Math.min(sel.r2, Math.max(sel.r1, this.size.rows)), c2: Math.min(sel.c2, Math.max(sel.c1, this.size.cols)) };
	}

	private tableAt(sheet: Sheet, sel: Rect): { name: string } | undefined {
		return (this.workbook?.tables ?? []).find((t) => {
			const r = t.sheet === sheet.name ? parseTarget(t.ref) : null;
			return !!r && r.start.row <= sel.r2 && sel.r1 <= r.end.row && r.start.col <= sel.c2 && sel.c1 <= r.end.col;
		});
	}

	/** Saves a change to names, rules or tables as one undo step. `recalc` works the formulas out again after. */
	private async saveRules(sheet: Sheet | null, doing: string, make: (before: Uint8Array) => Promise<Uint8Array>, recalc = false): Promise<void> {
		if (!this.file || this.cantChange()) return;
		if (sheet && this.refuseProtected(sheet, "formatCells", doing)) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, async (before) => {
				const after = await make(before);
				return recalc ? this.plugin.editor.recalculated(before, after) : after;
			});
		} catch (e) {
			new Notice(e instanceof RuleError ? e.message : `Couldn't ${doing}: ${(e as Error).message}`);
		}
	}

	/** A formula as typed (with or without "="), as stored; null when it can't be. */
	private storedFormula(typed: string, tables = false): string | null {
		return typedFormula(englishFormula(typed.trim().replace(/^=/, "").trim(), this.inputLocale(), this.nameWords()), tables);
	}

	/** The workbook's names in lower case, so one spelled like a language's TRUE or FALSE isn't taken for it. */
	private nameWords(): ReadonlySet<string> {
		return new Set((this.workbook?.names ?? []).map((n) => n.name.toLowerCase()));
	}

	/** A formula from the file as a window shows it: "=" and in the reader's language, as typed in a cell. */
	private dialogFormula(f: string): string {
		return `=${localFormula(fromFileFormula(f), this.inputLocale(), this.nameWords())}`;
	}

	/** A number from the file as typed in the reader's language (1,5 in German). */
	private dialogNumber(f: string): string {
		return localInput(f, this.inputLocale());
	}

	private editValidation(sheet: Sheet, sel: Rect): void {
		if (this.cantChange() || this.refuseProtected(sheet, "formatCells", "change data validation")) return;
		const rect = this.ruleRect(sel);
		const found = validationAt(sheet, `${indexToCol(rect.c1)}${rect.r1}`);
		// Its formulas are written for its own top left: shown, and saved again, as they read for the cells picked.
		const from = found && originOf(found.ranges);
		const here = (f?: string) => (f === undefined || !from ? undefined : moveFormula(f, rect.r1 - from.row, rect.c1 - from.col, true));
		const had = found && { ...found, formula1: here(found.formula1), formula2: here(found.formula2) };
		const shown = (f?: string) => (f === undefined ? "" : this.dialogFormula(f));
		const sep = this.inputLocale().sep;
		const listText = (f?: string) => (f === undefined ? "" : /^".*"$/s.test(f) ? f.slice(1, -1).replace(/""/g, '"').split(",").join(sep) : shown(f));
		const type = (had?.type ?? "any") as ValidationDraft["type"];
		const draft: ValidationDraft = {
			type: ["list", "whole", "decimal", "date", "time", "textLength", "custom"].includes(type) ? type : "any",
			operator: had?.operator ?? "between",
			value1: type === "list" ? listText(had?.formula1) : this.typedValue(had?.formula1, type),
			value2: this.typedValue(had?.formula2, type),
			allowBlank: had?.allowBlank ?? true,
			arrow: !(had?.noArrow ?? false),
			errorStyle: (had?.errorStyle as ValidationDraft["errorStyle"]) ?? "stop",
			errorTitle: had?.errorTitle ?? "",
			error: had?.error ?? "",
		};
		new ValidationModal(this.app, draft, (d) => {
			try {
				this.validationSpec(d);
				return null;
			} catch (e) {
				return (e as Error).message;
			}
		}, (d) => {
			const spec = d ? this.validationSpec(d) : null;
			void this.saveRules(sheet, "change the data validation", (b) => setValidation(b, sheet.name, [rect], spec, parseXml, serialize));
		}).open();
	}

	/** A stored value of a check as it's typed back: a date as 2026-12-31, a time as 13:30, else a formula with "=". */
	private typedValue(f: string | undefined, type: string): string {
		if (f === undefined) return "";
		const n = Number(f);
		if (/^-?\d+(\.\d+)?(?:E[+-]?\d+)?$/i.test(f) && Number.isFinite(n)) {
			if (type === "date" || type === "time") return limitShown(f, type, !!this.workbook?.date1904) ?? this.dialogFormula(f);
			return this.dialogNumber(f);
		}
		return this.dialogFormula(f);
	}

	/** A check from the window's fields, as saved; throws with what's wrong. */
	private validationSpec(d: ValidationDraft): ValidationSpec {
		if (d.type === "any") throw new RuleError("Pick what to allow.");
		const formula = (t: string, what: string): string => {
			if (readsTable(englishFormula(t, this.inputLocale()))) throw new RuleError(`${what} can't be a table's column, as in Excel. Use its cells (=$A$2:$A$9), or a name for them.`);
			const f = this.storedFormula(t);
			if (!f) throw new RuleError(`${what} isn't a formula Ingot can read.`);
			return f;
		};
		const value = (typed: string, what: string): string => {
			let t = typed.trim();
			if (!t) throw new RuleError(`Fill in the ${what}.`);
			// A number as the reader types it (1.000,5 in German), as cells take it.
			if (!t.startsWith("=") && d.type !== "date" && d.type !== "time") {
				const n = this.ruleNumber(t);
				if (n !== null) t = String(n).toUpperCase();
			}
			if (t.startsWith("=")) {
				return formula(t, `The ${what}`);
			}
			if (d.type === "date" || d.type === "time") {
				const n = limitTyped(englishInput(t, this.inputLocale()), d.type, !!this.workbook?.date1904);
				if (n === null) throw new RuleError(`Type the ${what} as a ${d.type === "date" ? "date like 2026-12-31" : "time like 13:30"}, or a formula.`);
				return String(n);
			}
			if (!/^-?\d+(\.\d+)?(?:E[+-]?\d+)?$/.test(t)) throw new RuleError(`The ${what} must be a number or a formula.`);
			if (d.type !== "decimal" && !Number.isInteger(Number(t))) throw new RuleError(`The ${what} must be a whole number.`);
			return t;
		};
		const base = { allowBlank: d.allowBlank, arrow: d.arrow, errorStyle: d.errorStyle, ...(d.errorTitle ? { errorTitle: d.errorTitle } : {}), ...(d.error ? { error: d.error } : {}) };
		if (d.type === "list") {
			if (!d.value1.trim()) throw new RuleError("Fill in the list's items, or the cells holding them.");
			const f = d.value1.trim().startsWith("=") ? formula(d.value1.trim(), "The source") : listSource(d.value1, this.inputLocale().sep);
			if (!f) throw new RuleError("The source isn't a formula Ingot can read.");
			return { type: "list", formula1: f, ...base };
		}
		if (d.type === "custom") return { type: "custom", formula1: value(d.value1.trim().startsWith("=") ? d.value1 : `=${d.value1}`, "formula"), ...base };
		const two = d.operator === "between" || d.operator === "notBetween";
		const formula1 = value(d.value1, two ? "minimum" : "value");
		const formula2 = two ? value(d.value2, "maximum") : undefined;
		if (two && formula2 !== undefined && /^-?[\d.]+(?:E[+-]?\d+)?$/.test(formula1) && /^-?[\d.]+(?:E[+-]?\d+)?$/.test(formula2) && Number(formula1) > Number(formula2)) throw new RuleError("The maximum must be at least the minimum.");
		return { type: d.type, operator: d.operator, formula1, ...(formula2 !== undefined ? { formula2 } : {}), ...base };
	}

	/** A number typed in a rule's window, in the reader's language; null if it isn't one. */
	private ruleNumber = (typed: string): number | null => {
		const v = typedValue(englishInput(typed, this.inputLocale()), { date1904: !!this.workbook?.date1904 }).value;
		return typeof v === "number" ? v : null;
	};

	private newCondition(sheet: Sheet, sel: Rect): void {
		if (this.cantChange() || this.refuseProtected(sheet, "formatCells", "add a formatting rule")) return;
		const rect = this.ruleRect(sel);
		new ConditionModal(this.app, (typed) => this.storedFormula(typed), (spec: ConditionSpec, look: ConditionLook) => {
			void this.saveRules(sheet, "add the rule", (b) => addCondition(b, sheet.name, [rect], spec, look, parseXml, serialize));
		}, this.ruleNumber).open();
	}

	/** Excel's Conditional Formatting Rules Manager: the rules on the selection or the sheet, to edit, move or delete. */
	private manageRules(sheet: Sheet, sel: Rect): void {
		if (this.cantChange()) return;
		const at = this.ruleRect(sel);
		const dxfs = this.workbook?.dxfs ?? [];
		const toFormula = (typed: string) => this.storedFormula(typed);
		const asNumber = this.ruleNumber;
		// A stored formula as the rule window takes it: a number or text as typed, anything else after "=".
		// Text that would read as a number stays a formula (="5"), so saving it again doesn't make it one.
		const typed = (f: string) => {
			if (/^-?[\d.]+(?:E[+-]?\d+)?$/i.test(f)) return this.dialogNumber(f);
			const text = /^"(?:[^"]|"")*"$/.test(f) ? f.slice(1, -1).replace(/""/g, '"') : null;
			// So does empty text, or text with spaces at its ends, which the window would trim.
			return text !== null && text !== "" && text === text.trim() && !text.startsWith("=") && this.ruleNumber(text) === null ? text : this.dialogFormula(f);
		};
		const list = (showing: "selection" | "sheet"): ManagedRule[] => {
			const out: (ManagedRule & { priority: number })[] = [];
			for (const block of sheet.conditions ?? []) {
				if (showing === "selection" && !block.ranges.some((r) => r.r1 <= at.r2 && at.r1 <= r.r2 && r.c1 <= at.c2 && at.c1 <= r.c2)) continue;
				const ranges = block.ranges.map(rectText).join(" ");
				for (const rule of block.rules) {
					// Excel 2010's half of a data bar has no place in the order; its rule in the sheet's main list does.
					if (rule.priority >= 1e9) continue;
					const p = rule.priority;
					const d = rule.look ?? (rule.dxf !== undefined ? dxfs[rule.dxf] : undefined);
					const look: ConditionLook | undefined = d ? { ...(d.fill ? { fill: d.fill } : {}), ...(d.color ? { color: d.color } : {}), ...(d.bold ? { bold: true } : {}), ...(d.italic ? { italic: true } : {}) } : undefined;
					const found = conditionDraft(rule, look, typed, (t) => (/^-?\d+(?:\.\d+)?(?:E[+-]?\d+)?$/i.test(t) ? this.dialogNumber(t) : t));
					const draft = found && d && (d.border || d.underline || d.strike || (d.fmt && d.fmt !== "General")) ? { ...found, keepsFormat: true } : found;
					const save = (doing: string, change: Parameters<typeof changeCondition>[3]) => void this.saveRules(sheet, doing, (b) => changeCondition(b, sheet.name, p, change, parseXml, serialize));
					out.push({
						priority: p,
						text: describeRule(rule, typed),
						ranges,
						look,
						scale: rule.scale?.colors ?? (rule.bar ? [rule.bar.color] : undefined),
						edit: draft ? () => new ConditionModal(this.app, toFormula, (spec, l) => save("change the rule", { spec, look: l }), asNumber, draft).open() : undefined,
						range: () => new TextModal(this.app, "Applies to", "Cells", ranges, (v) => (this.ruleRanges(v) ? null : "Type the cells on this sheet, like B2:C9 or B2:C9 E2."), (v) => save("change the rule's cells", { ranges: this.ruleRanges(v)! })).open(),
						remove: () => save("delete the rule", { delete: true }),
					});
				}
			}
			return out.sort((a, b) => a.priority - b.priority);
		};
		new RulesModal(this.app, list, () => this.newCondition(sheet, sel)).open();
	}

	/** Cells typed for a rule to apply to ("=$B$2:$C$9, E2"), or null when they aren't cells on one sheet. */
	private ruleRanges(typed: string): Rect[] | null {
		const parts = typed.trim().replace(/^=/, "").split(/[\s,;]+/).filter(Boolean);
		if (!parts.length || parts.some((p) => p.includes("!") || !sqrefRects(p).length)) return null;
		return parts.flatMap((p) => sqrefRects(p));
	}

	/** Excel's Format as Table: the selection (or the block around the cell), its first row the headings. */
	private formatAsTable(sheet: Sheet, sel: Rect): void {
		if (this.cantChange("names, rules and tables") || this.refuseProtected(sheet, "formatCells", "format a table")) return;
		const single = sel.r1 === sel.r2 && sel.c1 === sel.c2;
		const rect = single ? currentRegion(sheet, sel.r1, sel.c1) : this.usedPart(sheet, sel);
		if (!rect || rect.r2 <= rect.r1) {
			new Notice("Select the cells for the table, a row of headings at the top.");
			return;
		}
		const texts: string[] = [];
		for (let c = rect.c1; c <= rect.c2; c++) {
			const cell = sheet.cells.get(`${indexToCol(c)}${rect.r1}`);
			texts.push(cell?.text || (cell?.value === null || cell?.value === undefined ? "" : String(cell.value)));
		}
		const headings = tableHeadings(texts);
		// Headings are text, as in Excel: a blank or repeated one gets a name, and a formula becomes what it shows.
		const edits = headings.flatMap((h, i) => {
			const ref = `${indexToCol(rect.c1 + i)}${rect.r1}`, cell = sheet.cells.get(ref);
			return cell?.value === h && !cell.formula ? [] : [{ sheet: sheet.name, ref, value: h }];
		});
		void this.saveRules(sheet, "make the table", async (b) => {
			const named = edits.length ? await applyEdits(b, edits, parseXml, serialize) : b;
			return (await addTable(named, sheet.name, rect, headings, parseXml, serialize)).bytes;
		}, edits.length > 0);
	}

	/** Excel's Table Design tab: the style options, Resize Table and the table's style. */
	private tableDesign(sheet: Sheet, name: string, evt: MouseEvent): void {
		const t = this.workbook?.tables?.find((x) => x.name === name);
		if (!t || this.cantChange("names, rules and tables")) return;
		const save = (doing: string, change: TableChange) => void this.saveRules(sheet, doing, (b) => changeTable(b, name, change, parseXml, serialize), true);
		const option = (title: string, option: TableOption, on: boolean) => ({ title, checked: on, run: () => save(`change ${name}`, { option, on: !on }) });
		const st = t.style;
		this.openPicker(evt, [
			option("Header row", "header", t.headerRows > 0),
			option("Totals row", "totals", t.totalsRows > 0),
			option("Banded rows", "rowStripes", !!st?.rowStripes),
			option("Banded columns", "columnStripes", !!st?.columnStripes),
			option("First column", "firstColumn", !!st?.firstColumn),
			option("Last column", "lastColumn", !!st?.lastColumn),
			option("Filter buttons", "filter", !!t.filterButtons),
			{ title: "Resize table…", checked: false, run: () => new TextModal(this.app, `Resize ${name}`, "New range", t.ref, (v) => (typedRange(v) ? null : "Type the table's new range, like A1:D20, its header row where it is."), (v) => {
				const r = typedRange(v);
				if (r) save(`resize ${name}`, { resize: r });
			}).open() },
			{ title: "Table style…", checked: false, run: () => new TableStyleModal(this.app, st?.name, TABLE_STYLES, (n) => styleSwatch(n), (n) => save(`change ${name}'s style`, { style: n })).open() },
		]);
	}

	private renameTableAsk(name: string): void {
		const taken = [...(this.workbook?.tables ?? []).filter((t) => t.name !== name).map((t) => t.name), ...(this.workbook?.names ?? []).map((n) => n.name)];
		new TextModal(this.app, "Rename table", "Table name", name, (v) => badName(v, taken), (to) => {
			if (to !== name) void this.saveRules(null, "rename the table", (b) => renameTable(b, name, to, parseXml, serialize));
		}).open();
	}

	/** Insert › PivotTable over the selection, or the block around the cell, its first row the headings. */
	private newPivot(sheet: Sheet, sel: Rect): void {
		const single = sel.r1 === sel.r2 && sel.c1 === sel.c2;
		// From a cell of a table, or all of one: the table by name, without its totals, as Excel does.
		const table = tableSource(this.workbook?.tables, sheet.name, sel);
		const rect = table ? table.rect : single ? currentRegion(sheet, sel.r1, sel.c1) : this.usedPart(sheet, sel);
		if (!rect || rect.r2 <= rect.r1) {
			new Notice("Select the cells to summarise, a row of headings at the top.");
			return;
		}
		const fields: string[] = [];
		for (let c = rect.c1; c <= rect.c2; c++) {
			fields.push(headingOf(sheet.cells.get(`${indexToCol(c)}${rect.r1}`)).text);
		}
		// Like Excel's field list: rows by the first column of text, the sum of the first column of numbers.
		const numeric = (c: number) => [...Array(Math.min(rect.r2 - rect.r1, 50)).keys()].some((k) => typeof sheet.cells.get(`${indexToCol(rect.c1 + c)}${rect.r1 + 1 + k}`)?.value === "number");
		const firstNum = fields.findIndex((_, i) => numeric(i));
		const firstText = fields.findIndex((_, i) => !numeric(i));
		const dates = dateColumns(sheet, rect, this.workbook?.styles);
		const draft: PivotDraft = { rows: [Math.max(0, firstText)], cols: [], values: [{ field: Math.max(0, firstNum), fn: firstNum >= 0 ? "sum" : "count" }], filters: [], shows: [], sorts: [], numberGroups: [], dateRules: [], calculated: [], items: [], layout: "compact", subtotals: "top", grandRow: true, grandCol: true };
		const spec = (d: PivotDraft) => ({ sheet: sheet.name, rect, ...(table ? { source: table.source } : {}), rows: d.rows, cols: d.cols, values: d.values, pages: d.filters, filters: d.shows, sorts: d.sorts, numberGroups: d.numberGroups, dateRules: d.dateRules, calculated: d.calculated, items: d.items, layout: d.layout, subtotals: d.subtotals, grandRow: d.grandRow, grandCol: d.grandCol, valuesOnRows: d.valuesOnRows, valuesAt: d.valuesAt });
		const where = `${sheetPrefix(sheet.name)}${indexToCol(rect.c1)}${rect.r1}:${indexToCol(rect.c2)}${rect.r2}`;
		new PivotModal(this.app, where, fields.map((f, i) => f || `(column ${indexToCol(rect.c1 + i)})`), draft, (d) => badPivot(spec(d), fields), (d) => {
			if (!this.file || this.cantChange("pivot tables")) return;
			const file = this.file;
			this.pendingSheet = newSheetName(this.workbook?.sheets.map((s) => s.name) ?? []);
			void this.plugin.editor.replace(file, async (before) => (await createPivot(before, spec(d), parseXml, serialize)).bytes).catch((e: Error) => {
				this.pendingSheet = null;
				new Notice(e instanceof PivotError ? e.message : `Couldn't make the pivot table: ${e.message}`);
			});
		}, dates, undefined, [], numberColumns(sheet, rect, dates), this.workbook?.date1904).open();
	}

	/** Whether (row, col) is in one of the sheet's pivot tables. */
	private pivotAt(sheet: Sheet, row: number, col: number): boolean {
		return !!this.workbook?.pivots?.some((p) => {
			if (p.sheet !== sheet.name) return false;
			const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(p.ref);
			return !!m && row >= Number(m[2]) && row <= Number(m[4]) && col >= colToIndex(m[1]!) && col <= colToIndex(m[3]!);
		});
	}

	/** Collapses the pivot table's row or column item at the cell, or expands it, as Excel's button beside it does. */
	private async togglePivotItem(sheet: Sheet, sel: Rect): Promise<void> {
		const file = this.file;
		if (!file || this.cantChange("pivot tables") || this.refuseProtected(sheet, "pivotTables", "change its pivot tables")) return;
		let charts: string[] = [];
		await this.plugin.editor.replace(file, async (before) => {
			const r = await changePivot(before, sheet.name, sel.r1, sel.c1, "toggle", parseXml, serialize);
			charts = r.charts;
			return this.plugin.editor.recalculated(before, r.bytes);
		}).then(() => { if (charts.length) new Notice(chartsLeft(charts), 10000); }).catch((e: Error) => {
			new Notice(e instanceof PivotError ? e.message : `Couldn't change the pivot table: ${e.message}`);
		});
	}

	/** Excel's Group and Ungroup on a pivot table's labels: the field's items to tick, those selected ticked already. */
	private async groupPivotItems(sheet: Sheet, sel: Rect): Promise<void> {
		const file = this.file;
		if (!file || this.cantChange("pivot tables") || this.refuseProtected(sheet, "pivotTables", "change its pivot tables")) return;
		const bytes = new Uint8Array(await this.app.vault.readBinary(file));
		const at = (r: number, c: number) => pivotItemsAt(bytes, sheet.name, r, c, parseXml).catch((e: Error) => e.message);
		const got = await at(sel.r1, sel.c1);
		if (typeof got === "string") {
			new Notice(got);
			return;
		}
		// The labels selected with it, a few at most: each is looked up in the file.
		const ticked = new Set(got.group === undefined ? (got.item === undefined ? [] : [got.item]) : got.groups[got.group]!.keys), last = Math.min(sel.r2, sel.r1 + 30), side = Math.min(sel.c2, sel.c1 + 30);
		if (got.group === undefined) for (let r = sel.r1; r <= last; r++) for (let c = sel.c1; c <= side; c++) {
			const other = r === sel.r1 && c === sel.c1 ? got : this.pivotAt(sheet, r, c) && (c === sel.c1 || r === sel.r1) ? await at(r, c) : "";
			if (typeof other !== "string" && other.field === got.field && other.item !== undefined) ticked.add(other.item);
		}
		new PivotItemsModal(this.app, got, [...ticked], (groups) => {
			if (this.file !== file) return;
			let charts: string[] = [];
			void this.plugin.editor.replace(file, async (before) => {
				const r = await changePivot(before, sheet.name, sel.r1, sel.c1, { groups }, parseXml, serialize);
				charts = r.charts;
				return this.plugin.editor.recalculated(before, r.bytes);
			}).then(() => { if (charts.length) new Notice(chartsLeft(charts), 10000); }).catch((e: Error) => {
				new Notice(e instanceof PivotError ? e.message : `Couldn't group the items: ${e.message}`);
			});
		}).open();
	}

	/** The PivotTable Fields pane: the pivot table's rows, columns, values and filters, changed and laid out again. */
	private async changePivotFields(sheet: Sheet, sel: Rect): Promise<void> {
		const file = this.file;
		if (!file || this.cantChange("pivot tables")) return;
		if (this.refuseProtected(sheet, "pivotTables", "change its pivot tables")) return;
		const bytes = new Uint8Array(await this.app.vault.readBinary(file));
		const got = await pivotFieldsAt(bytes, sheet.name, sel.r1, sel.c1, parseXml).catch((e: Error) => e.message);
		if (typeof got === "string") {
			new Notice(got);
			return;
		}
		const { spec, headings } = got;
		const draft: PivotDraft = { rows: [...spec.rows], cols: [...spec.cols], values: spec.values.map((v) => ({ ...v })), filters: [...(spec.pages ?? [])], shows: [...(spec.filters ?? [])], sorts: [...(spec.sorts ?? [])], numberGroups: (spec.numberGroups ?? []).map((g) => ({ ...g })), dateRules: (spec.dateRules ?? []).map((g) => ({ ...g })), calculated: (spec.calculated ?? []).map((c) => ({ ...c })), items: (spec.items ?? []).map((c) => ({ ...c })), layout: spec.layout ?? "compact", subtotals: spec.subtotals, grandRow: spec.grandRow ?? true, grandCol: spec.grandCol ?? true, valuesOnRows: spec.valuesOnRows, valuesAt: spec.valuesAt };
		const next = (d: PivotDraft) => ({ ...spec, rows: d.rows, cols: d.cols, values: d.values, pages: d.filters, filters: d.shows, sorts: d.sorts, numberGroups: d.numberGroups, dateRules: d.dateRules, calculated: d.calculated, items: d.items, layout: d.layout, subtotals: d.subtotals, grandRow: d.grandRow, grandCol: d.grandCol, valuesOnRows: d.valuesOnRows, valuesAt: d.valuesAt });
		const r = spec.rect;
		const where = got.away ?? `${sheetPrefix(spec.sheet)}${indexToCol(r.c1)}${r.r1}:${indexToCol(r.c2)}${r.r2}`;
		new PivotModal(this.app, where, headings.map((f, i) => f || `(column ${indexToCol(r.c1 + i)})`), draft, (d) => badPivot(next(d), headings), (d) => {
			if (this.file !== file) return;
			let charts: string[] = [];
			void this.plugin.editor.replace(file, async (before) => {
				const r = await changePivot(before, sheet.name, sel.r1, sel.c1, next(d), parseXml, serialize);
				charts = r.charts;
				return this.plugin.editor.recalculated(before, r.bytes);
			}).then(() => { if (charts.length) new Notice(chartsLeft(charts), 10000); }).catch((e: Error) => {
				new Notice(e instanceof PivotError ? e.message : `Couldn't change the pivot table: ${e.message}`);
			});
		}, got.dates, got.name, got.grouped, got.numbers, this.workbook?.date1904).open();
	}

	/** Excel's New Name, or Edit Name for the name at `at` in the workbook's list. */
	private editName(at: number | undefined, sheet?: Sheet, sel?: Rect): void {
		const wb = this.workbook;
		if (!wb) return;
		const sheets = wb.sheets.map((s) => s.name);
		const old = at === undefined ? undefined : wb.names[at];
		const scopeOf = (n: { scope?: number }) => (n.scope === undefined ? "" : sheets[n.scope] ?? "");
		const here = sheet && sel ? this.clipped(sel) : undefined;
		const ref = here ? `=${sheetPrefix(sheet!.name)}$${indexToCol(here.c1)}$${here.r1}${here.r1 === here.r2 && here.c1 === here.c2 ? "" : `:$${indexToCol(here.c2)}$${here.r2}`}` : "";
		const draft: NameDraft = old ? { name: old.name, scope: scopeOf(old), formula: this.dialogFormula(old.formula), comment: old.comment ?? "" } : { name: "", scope: "", formula: ref, comment: "" };
		const tables = (wb.tables ?? []).map((t) => t.name);
		new NameModal(this.app, old ? "Edit name" : "New name", draft, sheets, (d) => {
			const taken = [...wb.names.filter((n) => n !== old && scopeOf(n) === d.scope).map((n) => n.name), ...tables];
			return badName(d.name, taken) ?? (this.storedFormula(d.formula, true) ? null : "Fill in what the name refers to, like =Budget!$B$2.");
		}, (d) => {
			const formula = onItsSheet(this.storedFormula(d.formula, true)!, (sheet ?? this.currentSheet())?.name ?? sheets[0]!);
			const next = { name: d.name, ...(d.scope ? { scope: d.scope } : {}), formula, ...(d.comment ? { comment: d.comment } : {}) };
			void this.saveRules(null, "save the name", (b) => changeName(b, { ...(old ? { old: { name: old.name, ...(old.scope !== undefined ? { scope: scopeOf(old) } : {}) } } : {}), next }, parseXml, serialize), true);
		}).open();
	}

	private manageNames(): void {
		const wb = this.workbook;
		if (!wb) return;
		// Hidden names (an add-in's own) are left out, as in Excel's Name Manager.
		const shown = wb.names.map((n, i) => ({ n, i })).filter(({ n }) => !n.hidden);
		const list = shown.map(({ n }) => ({ name: n.name, scope: n.scope === undefined ? "" : wb.sheets[n.scope]?.name ?? "", formula: this.dialogFormula(n.formula).slice(1) }));
		new NamesModal(this.app, list, () => this.editName(undefined), (k) => this.editName(shown[k]!.i), (k) => {
			const n = shown[k]!.n;
			new ConfirmModal(this.app, `Delete ${n.name}?`, "Formulas that use it will show #NAME?. Undo brings it back.", "Delete", () => {
				void this.saveRules(null, "delete the name", (b) => changeName(b, { old: { name: n.name, ...(list[k]!.scope ? { scope: list[k]!.scope } : {}) } }, parseXml, serialize), true);
			}).open();
		}).open();
	}

	/** Whether a cell's number format shows it as a date, as a filter's date groups need. */
	private isDateCell = (c: Cell): boolean => isDateFormat(this.workbook?.styles?.[c.style ?? 0]?.fmt ?? "");

	/** Whether a cell's number format shows a date or part of one (its month), not only a time or how long something took. */
	private isDayCell(c: Cell): boolean {
		const fmt = this.workbook?.styles?.[c.style ?? 0]?.fmt ?? "";
		return this.isDateCell(c) && (/[yd]/i.test(fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, "")) || (!/\[[hms]+\]/i.test(fmt) && !isTimeFormat(fmt)));
	}

	/** Saves a change to a filter, and the rows it hides, as one undo step. */
	private async changeFilter(sheet: Sheet, f: AutoFilter, how: { columns?: Map<number, ColumnFilter>; add?: boolean; remove?: boolean }): Promise<void> {
		if (!this.file || this.cantChange() || this.refuseProtected(sheet, "autoFilter", "filter")) return;
		this.refocus = true;
		try {
			if ([...(how.columns ?? f.columns).values()].some((c) => "color" in c || "icon" in c)) await this.conditionsDone(sheet);
			const looks = this.filterLooks(sheet);
			await this.plugin.editor.replace(this.file, async (before) => this.plugin.editor.afterHiding(await saveFilter(before, sheet, f, how, parseXml, serialize, !!this.workbook?.date1904, this.isDateCell, looks)));
		} catch (e) {
			new Notice(e instanceof FilterError ? e.message : `Couldn't filter: ${(e as Error).message}`);
		}
	}

	/** The cells' colours and icons as shown (conditional formatting's over their own), for filters by them. */
	private filterLooks(sheet: Sheet): FilterLooks {
		const wb = this.workbook;
		const dxfs = wb?.dxfs ?? [];
		return {
			at: (row, col) => {
				const ref = `${indexToCol(col)}${row}`;
				const style = wb?.styles?.[sheet.cells.get(ref)?.style ?? 0];
				const l = this.condLook(sheet, ref);
				return {
					fill: l?.fill ?? style?.fill,
					color: l?.color ?? style?.color,
					...(l?.icon?.set !== undefined ? { icon: { set: l.icon.set, id: l.icon.id! } } : {}),
				};
			},
			dxf: (id) => {
				const d = dxfs[id];
				return d && { fill: d.solidFill ?? d.fill, color: d.solidFill ?? d.color };
			},
		};
	}

	/** Conditional formatting worked out for the sheet on screen, and the sheet it was worked out for. */
	private cond: { sheet: Sheet; looks: Map<string, CondLook>; done?: Promise<void> } | null = null;

	/** The sheet's conditional formatting once its formula rules are worked out too (or can't be). */
	private async conditionsDone(sheet: Sheet): Promise<void> {
		if (!sheet.conditions?.length) return;
		if (this.cond?.sheet !== sheet) this.workOutConditions(sheet);
		await this.cond?.done;
	}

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
		const now: NonNullable<typeof this.cond> = { sheet, looks: conditionalLooks(sheet, dxfs, date1904) };
		this.cond = now;
		const jobs = formulaJobs(sheet, wb ?? undefined);
		const file = this.file;
		if (!jobs.length || !file || !wb) return;
		now.done = this.plugin.editor.evaluate(file, wb, this.shown.mtime, jobs.map((j) => onSheet(j.formula, j.sheet)), sheet.name).then((results) => {
			if (!results || this.cond !== now) return;
			this.cond = { sheet, looks: conditionalLooks(sheet, dxfs, date1904, new Map(jobs.map((j, k) => [j.key, results[k] ?? null]))) };
			this.gridEl?.querySelectorAll<HTMLElement>("td[data-ref]").forEach((td) => {
				if (!td.hasClass("is-editing")) this.paintCell(td, sheet, sheet.cells.get(td.dataset.ref!));
			});
			this.standMerges(sheet);
			this.applyMarks();
		}).catch(() => {
			// The formula rules stay unshown; nothing else waits on them.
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

	/** Cells that show a merge's contents because its first cell is hidden or not drawn: each merge's, with its box. */
	private standing = new Map<string, { td: HTMLElement; box: HTMLElement }>();

	/** Shows the contents of merges whose first cell is hidden, or scrolled too far off to be drawn, from the first of
	 *  their cells that is: the box lies where it would from the merge's own first cell. */
	private standMerges(sheet: Sheet): void {
		const w = this.window, cw = this.colWindow, { rows, cols } = this.frozen;
		const wanted = new Map<string, { merge: Merge; ref: string }>();
		for (const m of sheet.merges ?? []) {
			let r = w && m.r1 > rows ? Math.max(m.r1, w.first) : m.r1, c = cw && m.c1 > cols ? Math.max(m.c1, cw.first) : m.c1;
			while (r <= m.r2 && sheet.hiddenRows?.has(r)) r++;
			while (c <= m.c2 && sheet.hiddenCols?.has(c)) c++;
			if ((r === m.r1 && c === m.c1) || r > m.r2 || c > m.c2) continue;
			const anchor = `${indexToCol(m.c1)}${m.r1}`;
			wanted.set(anchor, { merge: { ...m, anchor }, ref: `${indexToCol(c)}${r}` });
		}
		for (const [anchor, { td, box }] of this.standing) {
			if (td.isConnected && box.parentElement === td && wanted.get(anchor)?.ref === td.dataset.ref) {
				wanted.delete(anchor);
				continue;
			}
			this.standing.delete(anchor);
			if (!td.isConnected || box.parentElement !== td) continue;
			td.removeClass("ingot-merge-anchor", "is-highlighted");
			this.paintCell(td, sheet, sheet.cells.get(td.dataset.ref!));
		}
		for (const [anchor, { merge, ref }] of wanted) {
			const td = this.cellEl(ref), cell = sheet.cells.get(anchor);
			if (!td || !cell || td.hasClass("is-editing")) continue;
			const from = createEl("td", { attr: { "data-ref": anchor } });
			this.paintCell(from, sheet, cell);
			const box = from.querySelector<HTMLElement>(":scope > .ingot-merge-box");
			if (!box) continue;
			const style = this.styleOf(sheet, anchor, cell), border = this.styleOf(sheet, ref, sheet.cells.get(ref))?.border;
			paintStyle(td, withLook({ fmt: "General", ...style, border } as CellStyle, this.condLook(sheet, anchor)));
			mergeEdges(td, merge, ref);
			td.removeClass("ingot-merge-cover");
			for (const cls of ["ingot-merge-anchor", "ingot-num", "ingot-err", "ingot-uncalculated"]) td.toggleClass(cls, from.hasClass(cls));
			td.toggleClass("is-highlighted", this.highlight === anchor);
			td.dataset.merge = from.dataset.merge;
			td.appendChild(box);
			if (style?.shrink && !style.wrap && !style.rotate) this.shrinkText(td);
			this.standing.set(anchor, { td, box });
		}
	}

	/** As the grid scrolls: at once, so a merge's contents don't blink. */
	private placeStanding(sheet: Sheet): void {
		if (!sheet.merges?.length) return;
		this.standMerges(sheet);
		if (this.standing.size) this.layoutMerges();
	}

	/** Draws, or asks again for, all that waits for a frame. */
	private drawWaiting(): void {
		if (this.pending) {
			this.pending = false;
			this.fill();
		}
		if (this.mergeFrame || this.crossFrame) {
			this.mergeFrame = this.crossFrame = 0;
			this.layoutMergesSoon();
		}
		const waiting = [...this.shrinking];
		this.shrinking.clear();
		for (const [td, { least, round }] of waiting) this.shrinkText(td, least, round);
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

	/** Whether a merge starts in the frozen rows or columns and ends past them: it gets smaller as the rest scrolls away under them. */
	private crossing = false;
	private crossFrame = 0;

	private layoutMerges(onlyCrossing = false): void {
		const grid = this.gridEl, { rows, cols } = this.frozen;
		if (!onlyCrossing) this.crossing = false;
		const heads = grid?.querySelector("thead tr")?.children;
		if (!grid || !heads) return;
		const lefts = this.colWindow ? this.columnLefts() : null;
		for (const td of Array.from(grid.querySelectorAll<HTMLElement>("td.ingot-merge-anchor"))) {
			const box = td.querySelector<HTMLElement>(":scope > .ingot-merge-box");
			const [r1, c1, r2, c2] = (td.dataset.merge ?? "").split(",").map(Number);
			if (!box || !r1 || !c1 || !r2 || !c2) continue;
			const at = parseA1(td.dataset.ref ?? "");
			if (!at) continue;
			// The cell with the box counts, not the merge's first: that may be hidden, and the box in one that scrolls.
			const past = at.row <= rows && r2 > rows, across = at.col <= cols && c2 > cols;
			if (past || across) this.crossing = true;
			else if (onlyCrossing) continue;
			const cell = td.getBoundingClientRect(), w = this.window;
			// On a wide sheet not every column has a heading drawn: where they are comes from their widths.
			const from = this.colBox(heads, lefts, c1), to = this.colBox(heads, lefts, Math.min(c2, (lefts ? lefts.length - 1 : heads.length) - 1));
			const own = this.colBox(heads, lefts, at.col);
			if (!from || !to || !own) continue;
			// How far into the merge the cell with the box is: not at all, unless it stands in for the first one.
			const x = own.left - from.left, y = w && at.row > r1 && r1 > this.frozen.rows ? w.at.top(at.row) - w.at.top(r1) : 0;
			const top = cell.top - y;
			let bottom = 0;
			for (let r = r2; r >= r1 && !bottom; r--) {
				const tr = grid.querySelector<HTMLElement>(`tr[data-row="${r}"]`);
				if (tr && tr.getBoundingClientRect().height) bottom = tr.getBoundingClientRect().bottom;
				if (w && !tr) break;
			}
			// Rows of a long sheet that aren't drawn yet are as tall as the grid's usual row.
			const drawn = !w || !!grid.querySelector(`tr[data-row="${r2}"]`);
			if (!drawn) bottom = top + (w.at.top(r2 + 1) - w.at.top(r1));
			let right = to.left + to.width;
			const last = across ? this.colBox(heads, lefts, cols) : null;
			if (last) right = Math.max(right - grid.scrollLeft, last.left + last.width);
			if (past) {
				bottom = bottom - (drawn ? 0 : grid.scrollTop);
				for (let r = r1; r <= rows; r++) bottom = Math.max(bottom, this.cellEl(`${indexToCol(at.col)}${r}`)?.getBoundingClientRect().bottom ?? 0);
			}
			box.setCssStyles({
				left: x ? `${-x}px` : "", top: y ? `${-y}px` : "",
				width: `${Math.max(right - from.left, cell.width)}px`, height: `${Math.max((bottom || cell.bottom) - top, cell.height)}px`,
			});
			this.cornerOfMerge(td);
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
			this.outlineMarks(th, sheet, "col", c);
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
		// Before any rows are drawn, only as many columns as this window needs: the guess the grid starts from can be more.
		if (w.last >= w.first && cw.first <= Math.max(this.frozen.cols + 1, firstInView - COL_FEW_LEFT) && cw.last >= Math.min(w.cols, lastInView + COL_FEW_LEFT)) return false;
		const over = Platform.isMobile ? COL_OVERSCAN_MOBILE : COL_OVERSCAN;
		const first = Math.max(this.frozen.cols + 1, firstInView - over), last = Math.min(w.cols, lastInView + over);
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
		if (h !== undefined) setRowHeight(tr, h, this.zoom);
		if (sheet.hiddenRows?.has(r)) tr.addClass("is-hidden-row");
		const rowHead = tr.createEl("th", { text: String(r) });
		this.outlineMarks(rowHead, sheet, "row", r);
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
				// Anywhere in a merge is its first cell.
				const own = mergeOf(this.live(sheet), ref)?.anchor ?? ref;
				if (this.editing?.ref === own) return;
				if (Platform.isMobile && this.highlight === own && !this.extent && !this.editing) this.startEdit(this.live(sheet), ref);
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
					td.win.addEventListener("pointerup", () => { this.dragging = false; }, { once: true, capture: true });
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
			if (h) Object.assign(w, { rowH: h, headH: (grid.querySelector("thead") as HTMLElement).getBoundingClientRect().height, measured: true, first: 0, at: new RowOffsets(shownHeights(w.sheet), this.frozen.rows, h, this.zoom) });
		}
		// The body starts right after the frozen rows, which (with the column letters) cover its top as it scrolls.
		const base = this.frozen.rows;
		const y = Math.max(0, grid.scrollTop);
		const firstInView = w.at.rowAt(y, w.rows), lastInView = w.at.rowAt(y + (grid.clientHeight || 800), w.rows);
		const first = Math.max(base + 1, firstInView - OVERSCAN), last = Math.min(w.rows, lastInView + OVERSCAN);
		const columns = this.fillColumns();
		// On a computer rows are drawn and dropped a batch at a time, once few are left out of view on a side: with an older
		// Obsidian installer (Chromium 120), Obsidian's styles make each such change restyle every cell, at over 80 MB a time.
		const least = Platform.isMobile ? OVERSCAN : FEW_LEFT;
		if (w.first <= Math.max(base + 1, firstInView - least) && w.last >= Math.min(w.rows, lastInView + least)) {
			if (columns) {
				this.placeStanding(w.sheet);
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
		this.placeStanding(w.sheet);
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
		this.growing = this.growing.filter((g) => g.file !== file.path);
		void (redo ? this.plugin.editor.redo(file) : this.plugin.editor.undo(file)).then((done) => {
			if (!done) new Notice(redo ? "Nothing to redo." : "Nothing to undo.");
		}, (e: Error) => new Notice(`Ingot couldn't ${redo ? "redo" : "undo"}: ${e.message}`));
	}

	private onKey(evt: KeyboardEvent, sheet: Sheet): void {
		// Already handled through the view's scope.
		if (evt.defaultPrevented || this.editing || !this.file) return;
		// AltGr (Ctrl+Alt on Windows) and the Mac's Option key type characters such as @, €, [ on many keyboards.
		const altGr = evt.getModifierState?.("AltGraph") ?? false;
		const mod = (evt.metaKey || evt.ctrlKey) && !altGr;
		const key = evt.key.toLowerCase();
		if (mod && (key === "z" || key === "y")) {
			evt.preventDefault();
			this.refocus = true;
			this.undoRedo(key === "y" || evt.shiftKey);
			return;
		}
		// A picked chart or picture: Delete or Backspace deletes it, Escape (or any other key) lets it go.
		if (this.pickedKey) {
			const shown = this.chartsShown.find((x) => x.target && objectKey(x.target) === this.pickedKey);
			if (shown && (evt.key === "Delete" || evt.key === "Backspace")) {
				evt.preventDefault();
				this.deleteObject(shown);
				return;
			}
			if (["Shift", "Control", "Alt", "Meta"].includes(evt.key)) return;
			this.pickObject(null);
			if (evt.key === "Escape") {
				evt.preventDefault();
				return;
			}
		}
		if (!this.highlight) return;
		const moves: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
		const move = moves[evt.key];
		if (move && mod && !evt.altKey) {
			// Ctrl+arrow (Cmd+arrow on a Mac): to the edge of the filled cells; with Shift, selects to there.
			evt.preventDefault();
			const from = parseA1(evt.shiftKey ? this.extent ?? this.highlight : this.highlight);
			if (!from) return;
			const filled = filledIn(sheet);
			const [row, col] = jump(filled, from.row, from.col, move[0], move[1], this.size.rows, this.size.cols, { rows: sheet.hiddenRows, cols: sheet.hiddenCols });
			if (evt.shiftKey) this.extendBy(sheet, row - from.row, col - from.col);
			else this.activate(sheet, row, col);
		} else if (move && evt.shiftKey) {
			evt.preventDefault();
			this.extendBy(sheet, move[0], move[1]);
		} else if (move || evt.key === "Tab") {
			evt.preventDefault();
			const [dRow, dCol] = move ?? [0, evt.shiftKey ? -1 : 1];
			this.move(sheet, dRow, dCol);
		} else if (evt.key === "Escape" && (this.extent || this.clip)) {
			evt.preventDefault();
			this.clip = null;
			// Scrolled too far off to be drawn, the cell is marked when it next is.
			if (this.infoEl) this.select(sheet, this.highlight, this.cellEl(this.highlight) ?? createEl("td"), this.infoEl);
		} else if (evt.key === "Enter" || evt.key === "F2") {
			evt.preventDefault();
			this.startEdit(sheet, this.highlight);
		} else if (evt.key === "Backspace" || evt.key === "Delete") {
			evt.preventDefault();
			if (this.extent) this.clearSelection(sheet);
			else this.save(this.file, sheet, this.highlight, "");
		} else if (evt.key.length === 1 && !mod && (!evt.altKey || altGr || Platform.isMacOS)) {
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

	/** Makes (row, col) the active cell, scrolled into view. */
	private activate(sheet: Sheet, row: number, col: number): void {
		const ref = `${indexToCol(col)}${row}`;
		this.reveal(row, "nearest", col);
		const td = this.cellEl(ref);
		if (!td || !this.infoEl) return;
		this.select(sheet, ref, td, this.infoEl);
		td.scrollIntoView({ block: "nearest", inline: "nearest" });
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
		// Scrolled away since it was selected, or a merge's first cell: back to it, as in Excel.
		const at = parseA1(ref);
		if (at && !this.cellEl(ref)) this.reveal(at.row, "nearest", at.col);
		const td = this.standing.get(ref)?.td ?? this.cellEl(ref);
		if (!td || !this.infoEl) return;
		if (this.highlight !== ref) this.select(sheet, ref, td, this.infoEl);
		const file = this.file;
		if (!file) return;
		const draft = this.drafts.get(`${sheet.name}!${ref}`);
		const content = draft ? localInput(draftText(draft), this.inputLocale()) : this.shownForEdit(sheet.cells.get(ref));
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
		if (mergeOf(sheet, ref)) this.layoutMerges(); // it may only just have been scrolled to
		const size = td.getBoundingClientRect();
		const merged = td.querySelector<HTMLElement>(":scope > .ingot-merge-box"), grid = this.gridEl;
		if (merged && grid) {
			// Over the whole merge, or as much of it as fits on screen.
			const before = td.hasClass("is-frozen-col") ? size.left - grid.getBoundingClientRect().left : parseFloat(grid.style.scrollPaddingLeft) || 0;
			const width = Math.min(merged.offsetWidth + merged.offsetLeft, grid.clientWidth - before);
			const height = Math.min(merged.offsetHeight + merged.offsetTop, grid.clientHeight / 3);
			input.setCssStyles({ width: `${Math.max(width, size.width)}px`, [lines > 1 ? "minHeight" : "height"]: `${Math.max(height, size.height)}px` });
		}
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
			const after = () => {
				this.gridEl?.focus({ preventScroll: true });
				if (dRow || dCol) this.move(sheet, dRow, dCol);
			};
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
					dropUnsaved(this.app, file.path);
					this.render();
					return;
				}
				td.setText(input.value); // shown until the saved file re-renders the grid
				// Kept until it's in the file, and still kept if that fails.
				const kept = { sheet: sheet.name, ref, text: input.value };
				if (!hasPassword(file)) keepUnsaved(this.app, file.path, kept);
				this.save(file, sheet, ref, this.fromShown(sheet, ref, input.value), input.value, () => dropUnsaved(this.app, file.path, kept));
				return after();
			}
			dropUnsaved(this.app, file.path);
			if (this.drawn !== this.sheetIndex || !this.patch()) {
				this.render();
			} else if (this.chartsWaiting) {
				// Charts read while typing; the grid may need to grow to hold them.
				const now = this.workbook?.sheets[this.sheetIndex], size = now && this.gridSize(now);
				if (now && size && (size.rows !== this.size.rows || size.cols !== this.size.cols)) this.render();
				else if (now) this.drawCharts(now);
			}
			after();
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
		input.addEventListener("input", () => {
			typed = true;
			if (!hasPassword(file)) keepUnsaved(this.app, file.path, { sheet: sheet.name, ref, text: input.value });
		});
		input.addEventListener("blur", () => finish(true));
	}

	/** How formulas and numbers are typed here: the setting's, but as in the file for a CSV file, which keeps them as typed. */
	private inputLocale(): Locale {
		return this.file && isCsv(this.file) ? LOCALES["en-US"] : this.plugin.locale;
	}

	/** A cell's content as its editor shows it, in the locale's way: formulas, numbers and TRUE or FALSE translated, and
	 *  text that the locale would read as something else marked to stay text. */
	private shownForEdit(cell: Cell | undefined): string {
		const raw = this.editText(cell), loc = this.inputLocale();
		if (isPlain(loc) || !cell) return raw;
		if (cell.formula || typeof cell.value === "number" || typeof cell.value === "boolean") return localInput(raw, loc, this.nameWords());
		const ctx = this.typedContext(cell);
		if (typeof cell.value === "string" && !ctx.text && !raw.startsWith("'") && typedValue(englishInput(raw, loc), ctx).value !== cell.value) return `'${raw}`;
		return raw;
	}

	/** What's typed or picked in a cell, in the locale's way, as Ingot reads typing; a cell formatted as text keeps it as it is, unless it's a formula. */
	private fromShown(sheet: Sheet, ref: string, text: string): string {
		const { text: asText, fraction } = this.typedAt(sheet, ref);
		const kept = (asText && !text.trim().startsWith("=")) || (fraction && /^[+-]?\d+\/\d+$/.test(text.trim()));
		return kept ? text : englishInput(text, this.inputLocale(), this.nameWords());
	}

	/** A cell's content as it's edited. */
	private editText(cell: Cell | undefined): string {
		const wb = this.workbook;
		return editText(cell, wb?.styles?.[cell?.style ?? 0]?.fmt, this.typedContext(cell));
	}

	private typedContext(cell: Cell | undefined, style = cell?.style ?? 0): TypedContext {
		const wb = this.workbook, fmt = wb?.styles?.[style]?.fmt;
		return { csv: !!this.file && isCsv(this.file), date1904: wb?.date1904, text: fmt === "@", fraction: isFractionFormat(fmt), percent: isPercentFormat(fmt) };
	}

	/** What typing in a cell goes by, which an empty one's format counts for too. */
	private typedAt(sheet: Sheet, ref: string): TypedContext {
		const cell = sheet.cells.get(ref);
		return this.typedContext(cell, cell ? cell.style : this.emptyStyle(sheet, ref));
	}

	/** `shown` is what was typed or picked, in the locale's way, when `input` is it read into Ingot's. */
	private save(file: TFile, sheet: Sheet, ref: string, input: string, shown = input, settled?: () => void): void {
		if (this.cantChange() || this.refuseLocked(sheet, [ref]) || this.refuseInvalid(sheet, ref, input, shown)) {
			settled?.();
			this.render();
			return;
		}
		this.refocus = true;
		const draft = { ref, input }, key = `${sheet.name}!${ref}`;
		const done = this.keepDrafts(sheet, [draft]);
		const judge = this.judge(sheet, ref, input);
		let refused = false;
		this.plugin.editor.edit(file, sheet.name, ref, input, judge && (async (...a) => {
			const why = await judge(...a);
			refused = why !== null;
			return why;
		})).then(() => settled?.()).catch((e: Error) => {
			if (e instanceof Refused) settled?.();
			new Notice(e instanceof Refused ? e.message : `Couldn't save ${sheet.name}!${ref}: ${e.message}`);
			if (this.drafts.get(key) === draft) this.drafts.delete(key);
			this.render();
		}).finally(done);
		const at = parseA1(ref);
		if (at && input.trim() && !sheet.cells.get(ref)?.text) this.growTable(file, sheet, { r1: at.row, c1: at.col, r2: at.row, c2: at.col }, input.trim().startsWith("="), () => refused);
	}

	/**
	 * Takes cells being filled in right under a table, or right beside it, into it once they're saved, as Excel does; an
	 * undo step of its own, so that undoing once leaves them outside it. A formula under a table is most often its total,
	 * so that stays out.
	 */
	private growTable(file: TFile, sheet: Sheet, block: Rect, formula: boolean, refused = () => false): void {
		const wb = this.workbook;
		if (!wb?.tables?.length || isCsv(file) || isOdsFile(file) || sheet.protection || !this.canFormat()) return;
		// The row typed just before may still be on its way into the table.
		this.growing = this.growing.filter((g) => g.until > Date.now());
		const latest = (t: { name: string; ref: string }) => this.growing.filter((g) => g.file === file.path && g.name === t.name).at(-1)?.ref ?? t.ref;
		const grow = tableToGrow({ ...wb, tables: wb.tables.map((t) => ({ ...t, ref: latest(t) })) }, sheet.name, block);
		if (!grow || (formula && grow.to.r2 > grow.from.r2)) return;
		const coming = { file: file.path, name: grow.name, ref: rectText(grow.to), until: Infinity, reading: Infinity };
		this.growing.push(coming);
		// Right behind the save, ahead of whatever's typed next.
		void this.plugin.editor.replace(file, async (before) => {
			// What was typed there wasn't saved: its own check didn't let it in.
			if (refused()) throw new RuleError("Not saved.");
			const after = await growTable(before, sheet.name, block, parseXml, serialize);
			return after === before ? before : this.plugin.editor.recalculated(before, after);
		}).catch((e: Error) => {
			if (!(e instanceof RuleError)) new Notice(`Couldn't add to the table: ${e.message}`);
			this.growing.remove(coming);
		}).finally(() => {
			coming.until = Date.now() + 3000;
			coming.reading = this.readings;
		});
	}

	/**
	 * Checks what's typed against the cell's data validation, as Excel does: a "stop" check refuses it, a warning or
	 * note only says so. Formulas, and checks that are formulas, are for `judge`; anything Ingot can't work out goes in.
	 */
	private refuseInvalid(sheet: Sheet, ref: string, input: string, shown = input): boolean {
		const v = validationAt(sheet, ref);
		if (!v || v.errorStyle === "none" || input === "" || input.startsWith("=")) return false;
		const at = parseA1(ref);
		const ok = !at || checkAllows(v, sheet, this.checkBook(), { row: at.row, col: at.col }, input, shown, this.typedAt(sheet, ref), this.worked?.wb === this.workbook && this.worked?.sheet === sheet.name && this.worked.ref === ref ? this.worked.check : null) !== false;
		if (ok) return false;
		const why = this.invalid(v);
		if (why) new Notice(why);
		return !!why;
	}

	/** Says that a cell's check doesn't let in what's typed: returns why when that stops it, else tells the user it's saved anyway. */
	private invalid(v: Validation): string | null {
		const message = v.error || (v.type === "list" ? "That isn't one of this cell's choices." : v.type === "custom" ? "That doesn't pass the check set on this cell." : "That value doesn't match the limits set on this cell.");
		if (v.errorStyle === "stop") return message;
		new Notice(`${message} It's saved anyway.`);
		return null;
	}

	/** Checks a cell once it's worked out, for what can't be told before: what a formula typed comes to, and a check that's a formula of its own. */
	private judge(sheet: Sheet, ref: string, input: string): Judge | undefined {
		const v = validationAt(sheet, ref), at = parseA1(ref);
		const formula = input.trim().startsWith("=");
		if (!v || !at || v.errorStyle === "none" || input === "" || (v.type !== "custom" && !formula)) return undefined;
		const book = this.checkBook(), ctx = this.typedContext(undefined, 0);
		const worked = this.worked?.wb === this.workbook && this.worked?.sheet === sheet.name && this.worked.ref === ref ? this.worked.check : null;
		return async (value, isError, evaluate) => {
			// An error may only be a function Ingot can't work out.
			if (isError || (formula && value === null)) return null;
			const shown = typeof value === "boolean" ? String(value).toUpperCase() : String(value ?? "");
			const ok = v.type === "custom" ? await customAllows(v, sheet, book, at, evaluate) : checkAllows(v, sheet, book, at, typeof value === "string" ? `'${value}` : shown, shown, ctx, worked);
			return ok === false ? this.invalid(v) : null;
		};
	}

	private checkBook(): CheckBook {
		const wb = this.workbook;
		return { sheets: wb?.sheets ?? [], names: wb?.names ?? [], tables: wb?.tables, date1904: wb?.date1904 };
	}

	/** Takes away the dropdown arrow, and the mark on its cell. */
	private dropAll(): void {
		this.gridEl?.querySelectorAll(".ingot-dropdown").forEach((el) => el.remove());
		this.gridEl?.querySelectorAll(".ingot-has-dropdown").forEach((el) => el.removeClass("ingot-has-dropdown"));
	}

	/** A dropdown arrow on the selected cell, when it has a list to pick from (Data › Data Validation › List). */
	private dropdown(sheet: Sheet, ref: string, td: HTMLElement): void {
		this.dropAll();
		const v = validationAt(sheet, ref);
		const file = this.file;
		if (!v || v.type !== "list" || v.noArrow || !file || isReadOnly(file)) return;
		const at = parseA1(ref);
		const items = listChoices(v, sheet, this.checkBook(), at ? { row: at.row, col: at.col } : undefined);
		if (items.length) this.dropdownArrow(sheet, ref, td, file, items);
		else if (this.worked?.sheet === sheet.name && this.worked.ref === ref && this.worked.check?.choices?.length) this.dropdownArrow(sheet, ref, td, file, this.worked.check.choices);
	}

	/** Works out in the calculation engine what the selected cell's check needs it for: a dropdown's cells (OFFSET…), or its limits. */
	private async workOutCheck(sheet: Sheet, ref: string): Promise<void> {
		const v = validationAt(sheet, ref), at = parseA1(ref), file = this.file, wb = this.workbook;
		// While a newer copy of the file is being read, this waits for it: the cell is selected again then.
		const { mtime } = this.shown;
		if (!v || !at || !file || !wb || isReadOnly(file) || file.stat.mtime !== mtime) return;
		const check = await workOutCheck(v, sheet, this.checkBook(), { row: at.row, col: at.col }, (list) => this.plugin.editor.evaluate(file, wb, mtime, list, sheet.name)).catch(() => null);
		// Another cell, sheet or file by now, or a newer copy of this one, which works it out again.
		if (this.highlight !== ref || this.workbook !== wb || this.live(sheet) !== sheet || file.stat.mtime !== mtime) return;
		const had = this.worked;
		this.worked = check && { wb, file: file.path, sheet: sheet.name, ref, check };
		const td = this.cellEl(ref);
		// Its list may have changed since it was last worked out, or no longer be one.
		if (td && (check?.choices || had?.check.choices)) this.dropdown(sheet, ref, td);
	}

	private dropdownArrow(sheet: Sheet, ref: string, td: HTMLElement, file: TFile, items: ListChoice[]): void {
		const button = td.createEl("button", { cls: "ingot-dropdown clickable-icon", attr: { "aria-label": "Choose from the list" } });
		setIcon(button, "chevron-down");
		td.addClass("ingot-has-dropdown");
		this.keepEdit(button);
		button.addEventListener("pointerdown", (evt) => evt.stopPropagation());
		button.onclick = (evt) => {
			evt.stopPropagation();
			const menu = new Menu();
			const cell = sheet.cells.get(ref);
			for (const item of items.slice(0, 500)) menu.addItem((i) => i.setTitle(item.text).setChecked(item.cell ? cell?.value === item.cell.value : cell?.text === item.text).onClick(() => {
				const now = this.live(sheet);
				// What the source cell holds, not what it shows: 0.125 for "13%".
				const got = pickedInput(item, item.cell && this.workbook?.styles?.[item.cell.style ?? 0]?.fmt, this.typedAt(now, ref));
				if (got && "value" in got) void this.saveMany(now, [{ ref, input: "", ...got }]);
				else this.save(file, now, ref, got ? got.typed : this.fromShown(now, ref, item.text), item.text);
			}));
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
			td = this.standing.get(ref)?.td ?? this.cellEl(ref) ?? td;
		} else if (merge) td = this.standing.get(ref)?.td ?? td;
		this.gridEl?.querySelectorAll(".is-highlighted").forEach((el) => el.removeClass("is-highlighted"));
		td.addClass("is-highlighted");
		this.highlight = ref;
		if (this.worked?.file !== this.file?.path || this.worked?.sheet !== sheet.name || this.worked.ref !== ref) this.worked = null;
		if (sheet.validations) {
			this.dropdown(sheet, ref, td);
			void this.workOutCheck(sheet, ref);
		} else this.dropAll();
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
		if (cell?.formula) {
			const loc = this.inputLocale();
			const shown = isPlain(loc) ? `=${cell.formula}` : `=${localFormula(fromFileFormula(cell.formula), loc, this.nameWords())}`;
			info.createSpan({ cls: "ingot-formula", text: shown, attr: { title: shown } });
		}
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
		const r = { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
		// It takes in all of every merge it touches, as in Excel; whole columns and rows picked by their headings stay as they are.
		const sheet = this.currentSheet();
		const whole = (r.r1 === 1 && r.r2 >= this.size.rows) || (r.c1 === 1 && r.c2 >= this.size.cols);
		return sheet && !whole ? this.wholeMerges(sheet, r) : r;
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
		else this.select(sheet, this.highlight, this.cellEl(this.highlight) ?? createEl("td"), this.infoEl);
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
		this.placeFillHandle();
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

	/** The fill handle: a square on the selection's bottom-right corner, dragged to fill cells next to it. */
	private placeFillHandle(): void {
		this.gridEl?.querySelectorAll(".ingot-fill-handle").forEach((el) => el.remove());
		this.gridEl?.querySelectorAll(".ingot-fill-corner").forEach((el) => el.removeClass("ingot-fill-corner"));
		const corner = this.fillCorner();
		const td = corner ? this.cellEl(corner) : null;
		if (td) this.addFillHandle(td);
	}

	/** Moves the fill handle in a merge's first cell to the corner of the whole merge. */
	private cornerOfMerge(td: HTMLElement): void {
		const box = td.querySelector<HTMLElement>(":scope > .ingot-merge-box"), handle = td.querySelector<HTMLElement>(":scope > .ingot-fill-handle");
		if (!box?.style.width || !handle) return;
		handle.setCssStyles({ right: `${td.clientWidth - box.offsetLeft - box.offsetWidth}px`, bottom: `${td.clientHeight - box.offsetTop - box.offsetHeight}px` });
	}

	/** The cell the fill handle sits on: the selection's bottom-right one; null when nothing can be filled. */
	private fillCorner(): string | null {
		const sel = this.selection();
		const file = this.file, shown = this.currentSheet();
		if (!sel || !file || !shown || isReadOnly(file) || this.editing) return null;
		return mergeOf(shown, `${indexToCol(sel.c2)}${sel.r2}`)?.anchor ?? `${indexToCol(sel.c2)}${sel.r2}`;
	}

	private addFillHandle(td: HTMLElement): void {
		const sel = this.selection();
		if (!sel) return;
		td.querySelector(".ingot-fill-handle")?.remove();
		td.addClass("ingot-fill-corner");
		const handle = ownDrag(td.createDiv({ cls: "ingot-fill-handle", attr: { "aria-label": "Drag to fill" } }));
		this.cornerOfMerge(td);
		handle.addEventListener("click", (e) => e.stopPropagation());
		handle.addEventListener("dblclick", (e) => {
			e.stopPropagation();
			// As in Excel: fills down as far as the column beside the selection goes.
			const sheet = this.currentSheet();
			if (!sheet) return;
			const filled = filledIn(sheet);
			const end = fillDownTo(filled, sel, this.size.rows);
			if (end !== null) this.whenFresh(sheet, (s) => void this.autoFill(s, sel, { r1: sel.r2 + 1, c1: sel.c1, r2: end, c2: sel.c2 }));
		});
		handle.addEventListener("pointerdown", (evt) => {
			if (evt.pointerType === "mouse" && evt.button !== 0) return;
			evt.preventDefault();
			evt.stopPropagation();
			const sheet = this.currentSheet();
			if (!sheet) return;
			try {
				handle.setPointerCapture(evt.pointerId);
			} catch {
				// a pointer the browser no longer tracks: the moves still reach the handle
			}
			let target: Rect | null = null;
			const marked: HTMLElement[] = [];
			const mark = () => {
				for (const el of marked.splice(0)) el.removeClass("is-fill-target");
				if (!target || !this.gridEl) return;
				for (const el of Array.from(this.gridEl.querySelectorAll<HTMLElement>("td[data-ref]"))) {
					const p = parseA1(el.dataset.ref!);
					if (p && p.row >= target.r1 && p.row <= target.r2 && p.col >= target.c1 && p.col <= target.c2) {
						el.addClass("is-fill-target");
						marked.push(el);
					}
				}
			};
			const move = (e: PointerEvent) => {
				// Near the grid's edge, it scrolls on, so a fill can go past what's on screen.
				const wrap = this.gridEl, box = wrap?.getBoundingClientRect();
				if (wrap && box) {
					const edge = 28, step = 24;
					if (e.clientY > box.bottom - edge) wrap.scrollTop += step;
					else if (e.clientY < box.top + edge) wrap.scrollTop -= step;
					if (e.clientX > box.right - edge) wrap.scrollLeft += step;
					else if (e.clientX < box.left + edge) wrap.scrollLeft -= step;
				}
				const under = this.containerEl.doc.elementFromPoint(e.clientX, e.clientY)?.closest<HTMLElement>("td[data-ref]");
				const p = under ? parseA1(under.dataset.ref!) : null;
				if (!p) return;
				// One direction, as in Excel: whichever way the pointer is further outside the selection.
				const down = p.row - sel.r2, up = sel.r1 - p.row, right = p.col - sel.c2, left = sel.c1 - p.col;
				const most = Math.max(down, up, right, left);
				target = most <= 0 ? null
					: most === down ? { r1: sel.r2 + 1, c1: sel.c1, r2: p.row, c2: sel.c2 }
					: most === up ? { r1: p.row, c1: sel.c1, r2: sel.r1 - 1, c2: sel.c2 }
					: most === right ? { r1: sel.r1, c1: sel.c2 + 1, r2: sel.r2, c2: p.col }
					: { r1: sel.r1, c1: p.col, r2: sel.r2, c2: sel.c1 - 1 };
				mark();
			};
			const end = () => {
				handle.removeEventListener("pointermove", move);
				handle.removeEventListener("pointerup", end);
				handle.removeEventListener("pointercancel", cancel);
				const t = target;
				target = null;
				mark();
				if (t) this.whenFresh(sheet, (s) => void this.autoFill(s, sel, t));
			};
			const cancel = () => { target = null; end(); };
			handle.addEventListener("pointermove", move);
			handle.addEventListener("pointerup", end);
			handle.addEventListener("pointercancel", cancel);
		});
	}

	/** Fills `target`, next to the selection `sel`, from it, as Excel's fill handle does; then selects both. One undo step. */
	private async autoFill(sheet: Sheet, sel: Rect, target: Rect): Promise<void> {
		const vertical = target.c1 === sel.c1 && target.c2 === sel.c2;
		const backward = vertical ? target.r2 < sel.r1 : target.c2 < sel.c1;
		const styles = this.workbook?.styles ?? [];
		const inputs: CellInput[] = [];
		const lines = vertical ? [sel.c1, sel.c2] : [sel.r1, sel.r2];
		// Rows a filter hides are neither filled nor filled from, as in Excel.
		const list = (lo: number, hi: number, rows: boolean) => Array.from({ length: hi - lo + 1 }, (_, i) => lo + i).filter((n) => !rows || !filteredOut(sheet, n));
		const at = vertical ? list(sel.r1, sel.r2, true) : list(sel.c1, sel.c2, false);
		const to = vertical ? list(target.r1, target.r2, true) : list(target.c1, target.c2, false);
		if (backward) {
			at.reverse();
			to.reverse();
		}
		const source = (ref: string) => {
			const c = this.contents(sheet, ref);
			return { value: c.value ?? null, error: c.error, formula: sheet.cells.get(ref)?.formula ? c.input.slice(1) : undefined, fmt: styles[c.style ?? 0]?.fmt, style: c.style, ...(c.vm ? { vm: c.vm } : {}) };
		};
		const across = list(lines[0]!, lines[1]!, !vertical);
		const within = (sheet.merges ?? []).filter((m) => m.r1 >= sel.r1 && m.r2 <= sel.r2 && m.c1 >= sel.c1 && m.c2 <= sel.c2);
		for (const [i, line] of across.entries()) {
			const place = (n: number, l: number) => (vertical ? `${indexToCol(l)}${n}` : `${indexToCol(n)}${l}`);
			const refOf = (n: number) => place(n, line);
			// The cells a merged one covers aren't filled from, so merged pairs with 1 and 2 go on with 3, as in Excel.
			const shows = at.map((n) => { const [r, c] = vertical ? [n, line] : [line, n]; return !within.some((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2 && (r !== m.r1 || c !== m.c1)); });
			const held = shows.every(Boolean) || !shows.some(Boolean) ? at.map((_, i) => i) : at.flatMap((_, i) => (shows[i] ? [i] : []));
			const steps = to.flatMap((_, k) => (held.includes(k % at.length) ? [k] : []));
			const sources = held.map((i) => source(refOf(at[i]!)));
			const beside = at.length === 1 && across.length > 1 ? [across[i - 1], across[i + 1]].flatMap((l) => (l === undefined ? [] : [source(place(at[0]!, l))])) : undefined;
			const out = fillValues(sources, steps.length, (f, by1, from) => {
				const into = from + by1 - held.length, by = to[steps[into]!]! - at[held[from]!]!;
				return moveFormula(f, vertical ? by : 0, vertical ? 0 : by);
			}, { back: backward, date1904: !!this.workbook?.date1904, beside });
			const errors = new Set(sources.filter((x) => x.error).map((x) => x.value));
			// Text keeps the looks of its parts, as Ctrl+D has it.
			const looks = held.map((i) => this.contents(sheet, refOf(at[i]!)));
			// A formula filled from one that doesn't spill stays the old kind, as in Excel, and an array formula stays one.
			const array = sources.some((x) => x.formula) && at.every((k) => { const c = sheet.cells.get(refOf(k)); return !c?.formula || !!c.spill; });
			const legacy = sources.some((x) => x.formula) && at.every((k) => { const c = sheet.cells.get(refOf(k)); return !c?.formula || !c.spill; });
			for (const k of to.keys()) if (!steps.includes(k)) inputs.push({ ref: refOf(to[k]!), input: "", value: null, style: source(refOf(at[k % at.length]!)).style });
			out.forEach((o, k) => {
				inputs.push({ ref: refOf(to[steps[k]!]!), input: o.input, ...(o.input ? {} : { value: o.value ?? null }), ...(o.style !== undefined ? { style: o.style } : {}), ...(o.vm ? { vm: o.vm } : {}), ...(!o.input && typeof o.value === "string" && looks[k % looks.length]?.rich && looks[k % looks.length]!.value === o.value ? { rich: looks[k % looks.length]!.rich } : {}), ...(o.input.startsWith("=") ? { ...(legacy ? { legacy: true } : {}), ...(array ? { array: true } : {}) } : errors.has(o.value ?? null) ? { error: true } : {}) });
			});
		}
		// Merged cells filled from come again every time their rows (or columns) do.
		const run = at.length, whole = run === (vertical ? sel.r2 - sel.r1 : sel.c2 - sel.c1) + 1 && to.length === (vertical ? target.r2 - target.r1 : target.c2 - target.c1) + 1;
		const merges = !whole ? [] : (sheet.merges ?? []).filter((m) => m.r1 >= sel.r1 && m.r2 <= sel.r2 && m.c1 >= sel.c1 && m.c2 <= sel.c2).flatMap((m) => Array.from({ length: Math.ceil(to.length / run) }, (_, k) => {
			const by = (k + 1) * run * (backward ? -1 : 1), down = vertical ? by : 0, over = vertical ? 0 : by;
			return { r1: m.r1 + down, c1: m.c1 + over, r2: m.r2 + down, c2: m.c2 + over };
		})).filter((m) => m.r1 >= target.r1 && m.r2 <= target.r2 && m.c1 >= target.c1 && m.c2 <= target.c2);
		const apart = this.filledMerges(sheet, target, merges);
		if (apart === null) return;
		const shown = new Set(across), bands = across.length ? runsOf(across[0]!, across.at(-1)!, (l) => !shown.has(l)) : [];
		const parts = to.flatMap((n, k): Copied[] => bands.map(({ r1: a, r2: b }) => {
			const s = at[k % run]!;
			return vertical ? { from: { r1: s, c1: a, r2: s, c2: b }, row: n, col: a } : { from: { r1: a, c1: s, r2: b, c2: s }, row: a, col: n };
		}));
		const extras = this.carried(sheet, sheet, parts, "fill");
		const also = apart || extras ? async (bytes: Uint8Array) => { const out = apart ? await apart(bytes) : bytes; return extras ? extras(out) : out; } : undefined;
		const saving = this.saveMany(sheet, inputs, undefined, also);
		// Filled on past a table's end, it takes the new rows in.
		if (this.file) this.growTable(this.file, sheet, target, false);
		if (!(await saving)) return;
		const all = { r1: Math.min(sel.r1, target.r1), c1: Math.min(sel.c1, target.c1), r2: Math.max(sel.r2, target.r2), c2: Math.max(sel.c2, target.c2) };
		this.selectRect(this.live(sheet), all);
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
	private rangeContents(sheet: Sheet, r: Rect, drafts = true, skip?: (row: number) => boolean): { shown: string[][]; cells: CellInput[][] } {
		const shown: string[][] = [], cells: CellInput[][] = [];
		for (let row = r.r1; row <= r.r2; row++) {
			if (skip?.(row)) continue;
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
		// A formula that doesn't spill goes on as the old kind wherever it's moved or copied, as Excel keeps it.
		return cell?.formula ? { input: this.editText(cell), style, ...(cell.spill ? { array: true } : { legacy: true }) } : { input: "", value: cell?.value ?? null, style, ...(cell?.rich ? { rich: cell.rich } : {}), ...(cell?.error ? { error: true } : {}), ...(cell?.vm ? { vm: cell.vm } : {}) };
	}

	/** A range grown to take in all of every merge it touches, as Excel's selections do. */
	private wholeMerges(sheet: Sheet, r: Rect): Rect {
		let out = r;
		for (let again = true; again;) {
			again = false;
			for (const m of sheet.merges ?? []) {
				if (m.r1 > out.r2 || m.r2 < out.r1 || m.c1 > out.c2 || m.c2 < out.c1) continue;
				if (m.r1 >= out.r1 && m.r2 <= out.r2 && m.c1 >= out.c1 && m.c2 <= out.c2) continue;
				out = { r1: Math.min(out.r1, m.r1), c1: Math.min(out.c1, m.c1), r2: Math.max(out.r2, m.r2), c2: Math.max(out.c2, m.c2) };
				again = true;
			}
		}
		return out;
	}

	/** The used part of a selection: a whole column selected copies down to the last row with data, not the margin. */
	private usedPart(sheet: Sheet, r: Rect): Rect {
		return { r1: r.r1, c1: r.c1, r2: Math.max(r.r1, Math.min(r.r2, sheet.rows)), c2: Math.max(r.c1, Math.min(r.c2, sheet.cols)) };
	}

	private copyText(sheet: Sheet, cut: boolean, sel = this.selection()): { text: string; html: string } | null {
		if (!sel) return null;
		const used = this.usedPart(sheet, sel), wide = this.wholeMerges(sheet, used);
		const whole = { rows: sel.r1 === 1 && sel.r2 >= this.size.rows, cols: sel.c1 === 1 && sel.c2 >= this.size.cols };
		// Whole columns or rows picked by their headings are copied as they are, without those a merge across them reaches.
		const across = whole.rows !== whole.cols && (whole.rows ? wide.c1 < used.c1 || wide.c2 > used.c2 : wide.r1 < used.r1 || wide.r2 > used.r2);
		if (across && cut) {
			new Notice(`Merged cells reach past ${whole.rows ? "these columns" : "these rows"}. Select all of them, or unmerge them first.`);
			return null;
		}
		const r = across ? used : wide;
		// Rows a filter hides aren't copied, as in Excel. A cut takes everything, so that nothing's left behind unseen.
		const { shown, cells } = this.rangeContents(sheet, r, true, cut ? undefined : (row) => filteredOut(sheet, row));
		if (!cells.length) return null;
		// An array formula copied whole fills its results in again where it's pasted, and values there would block it.
		if (!cut) for (const row of cells) for (const c of row) {
			const from = c.array ? parseRefBody(sheet.cells.get(c.ref)?.spill ?? "") : null;
			if (!from) continue;
			for (const line of cells) for (const x of line) {
				const p = parseA1(x.ref);
				if (x !== c && p && !x.input && p.row >= from.r1! && p.row <= from.r2! && p.col >= from.c1! && p.col <= from.c2!) x.value = null;
			}
		}
		const text = toTsv(shown);
		// Merges go along unless a filter hid some of the rows, which are then not where they were.
		const merges = cells.length <= r.r2 - r.r1 ? [] : (sheet.merges ?? []).filter((m) => m.r1 >= r.r1 && m.r2 <= r.r2 && m.c1 >= r.c1 && m.c2 <= r.c2).map((m) => ({ r1: m.r1 - r.r1, c1: m.c1 - r.c1, r2: m.r2 - r.r1, c2: m.c2 - r.c1 }));
		// What each cell shows, for Paste special › Values: its result (an error kept as one), or, for one still being
		// saved or not worked out yet, what it shows.
		const values = cells.map((row, i) => row.map((c, k): PastedValue => {
			const cell = sheet.cells.get(c.ref);
			if (this.drafts.has(`${sheet.name}!${c.ref}`)) return c.input.trim().startsWith("=") ? { value: null, typed: shown[i]![k]! } : c.value !== undefined ? { value: c.value } : { value: null, typed: c.input };
			if (cell?.formula && cell.value === null) return { value: cell.text || null };
			return cell?.error ? { value: cell.value, error: true } : { value: cell?.value ?? null };
		}));
		// Part of an old array formula's range is pasted as a block of its own, as in Excel, where all of it would spread.
		const blocks = cut || cells.length <= r.r2 - r.r1 ? [] : [...sheet.cells].flatMap(([ref, c]) => {
			const p = c.spill && c.formula && !c.dynamic ? parseA1(ref) : null, q = p && parseRefBody(c.spill!);
			if (!p || !q || (q.r2! <= r.r2 && q.r1! >= r.r1 && q.c2! <= r.c2 && q.c1! >= r.c1)) return [];
			const at = { r1: Math.max(q.r1!, r.r1) - r.r1, c1: Math.max(q.c1!, r.c1) - r.c1, r2: Math.min(q.r2!, r.r2) - r.r1, c2: Math.min(q.c2!, r.c2) - r.c1 };
			return at.r1 <= at.r2 && at.c1 <= at.c2 ? [{ at, formula: this.editText(c).slice(1), row: p.row, col: p.col }] : [];
		});
		for (const b of blocks) for (let i = b.at.r1; i <= b.at.r2; i++) for (let k = b.at.c1; k <= b.at.c2; k++) { const { ref, style } = cells[i]![k]!; cells[i]![k] = { ref, input: "", value: null, ...(style !== undefined ? { style } : {}) }; }
		this.clip = { blocks, text, file: this.file?.path ?? "", sheet: sheet.name, r1: parseA1(cells[0]![0]!.ref)!.row, c1: r.c1, cells, values, cut, whole, merges };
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
	private async paste(sheet: Sheet, text: string, html = "", mode: PasteMode = "all"): Promise<void> {
		// Cells Ingot copied from this workbook; formats only mean something in the file they came from.
		const own = this.clip && this.clip.file === this.file?.path && sameText(this.clip.text, text) ? this.clip : null;
		// A cut is pasted once: it's let go of first, so that a second paste can't empty what's typed there meanwhile.
		if (own?.cut && mode !== "all") {
			new Notice("Paste special works on copied cells. Copy them instead of cutting.");
			return;
		}
		if (own?.cut) this.clip = null;
		let done = false;
		try {
			// Cells from another app: an HTML table brings their formats along, as in Excel.
			const table = !own && html && !isCsv(this.file!) ? readPastedHtml(new DOMParser().parseFromString(html, "text/html")) : null;
			done = await this.pasteCells(sheet, text, own, table, mode);
		} catch (e) {
			new Notice(`Couldn't paste: ${(e as Error).message}`);
		}
		if (!done && own?.cut) this.clip ??= own;
	}

	/** False when nothing was pasted and a cut can be tried again. */
	private async pasteCells(sheet: Sheet, text: string, own: XlsxView["clip"], table: PastedGrid | null = null, mode: PasteMode = "all"): Promise<boolean> {
		const sel = this.selection();
		if (!sel || !this.file || (!text && !table)) return false;
		const file = this.file;
		// Pasting empties the cells that were cut, so when it's saved they must still be the ones that were.
		let changed = false;
		const check = !own?.cut ? undefined : (wb: Workbook) => {
			const now = wb.sheets.find((x) => x.name === own.sheet);
			const r = { r1: own.r1, c1: own.c1, r2: own.r1 + own.cells.length - 1, c2: own.c1 + own.cells[0]!.length - 1 };
			if (now && JSON.stringify(this.rangeContents(now, r, false).cells) === JSON.stringify(own.cells)) return;
			changed = true;
			throw new Error("The cells you cut have changed since. Cut them again to move them.");
		};
		const grid: Omit<CellInput, "ref">[][] = own ? own.cells
			// A cell formatted as Text in the app it came from stays text ("007", "1/2"), as in Excel.
			: table ? table.map((r) => r.map((c) => (!c ? { input: "" } : c.num !== undefined ? { input: "", value: c.num } : c.format?.change.numFmt === "@" ? { input: "", value: c.text } : { input: c.text })))
			: parseTsv(text).map((r) => r.map((input) => ({ input })));
		// Each cell to paste and where in what was copied it came from; Transpose turns rows into columns.
		const width = grid.reduce((m, r) => Math.max(m, r.length), 0);
		let slots = grid.map((row, r) => Array.from({ length: width }, (_, c) => ({ cell: row[c] ?? { input: "" }, sr: r, sc: c, from: table?.[r]?.[c] ?? null })));
		if (mode === "transpose") slots = Array.from({ length: width }, (_, c) => slots.map((row) => row[c]!));
		const h = slots.length, w = slots[0]?.length ?? 0;
		if (!h || !w) return false;
		const selH = sel.r2 - sel.r1 + 1, selW = sel.c2 - sel.c1 + 1;
		// A selection that's a whole number of copies of what's pasted gets filled with it, as in Excel.
		// A cut moves once.
		// One cell pasted on a merged one goes in it, and it stays merged, as in Excel.
		const onto = h === 1 && w === 1 && !own?.cut && !!sheet.merges?.some((m) => m.r1 === sel.r1 && m.c1 === sel.c1 && m.r2 === sel.r2 && m.c2 === sel.c2);
		const tile = !own?.cut && !onto && (selH % h === 0 && selW % w === 0 && (selH > h || selW > w));
		const rows = tile ? selH : h, cols = tile ? selW : w;
		if (rows * cols > 200_000) {
			new Notice("That's too much to paste at once in Ingot.");
			return false;
		}
		if (sel.r1 + rows - 1 > MAX_ROW || sel.c1 + cols - 1 > MAX_COL) {
			new Notice("There isn't room there for all that was copied. Paste it higher up or further left.");
			return false;
		}
		// Values and formulas alone leave merged cells as they are, and nothing goes in the ones a merge covers.
		const contentsOnly = mode === "values" || mode === "formulas";
		const area = { r1: sel.r1, c1: sel.c1, r2: sel.r1 + rows - 1, c2: sel.c1 + cols - 1 };
		const under = (sheet.merges ?? []).filter((m) => m.r1 <= area.r2 && m.r2 >= area.r1 && m.c1 <= area.c2 && m.c2 >= area.c1);
		const hides = (row: number, col: number) => contentsOnly && under.some((m) => row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2 && (row !== m.r1 || col !== m.c1));
		const pasted = new Map<string, CellInput>();
		const formats = new Map<string, CellFormat>();
		// A table can't hold an array formula over several cells, nor its heading any: their results go there instead.
		const wb = this.workbook, grown = wb && own?.blocks.length ? tableToGrow(wb, sheet.name, area)?.to : undefined;
		const boxes = own?.blocks.length ? (wb?.tables ?? []).filter((t) => t.sheet === sheet.name).flatMap((t) => { const at = sqrefRects(t.ref)[0]; return at ? [{ at, first: at.r1 + (t.headerRows ?? 1) }] : []; }) : [];
		const inTable = (at: Rect): boolean => {
			const meets = (x: Rect) => x.r1 <= at.r2 && x.r2 >= at.r1 && x.c1 <= at.c2 && x.c2 >= at.c1, one = at.r1 === at.r2 && at.c1 === at.c2;
			return boxes.some((t) => meets(t.at) && (!one || at.r1 < t.first)) || (!!grown && meets(grown) && (!one || at.r1 === grown.r1));
		};
		// The row each row copied was, and the run of rows next to each other it's in.
		const rowsAt = (own?.cells ?? []).map((r) => parseA1(r[0]?.ref ?? "")?.row);
		let run = { a: 0, b: -1 };
		const runAt = (i: number) => {
			if (i < run.a || i > run.b) {
				let a = i, b = i;
				while (a > 0 && rowsAt[a - 1] === rowsAt[a]! - 1) a--;
				while (rowsAt[b + 1] === rowsAt[b]! + 1) b++;
				run = { a, b };
			}
			return run;
		};
		const styles = new Map<string, number>();
		const merges: Rect[] = [];
		for (let r = 0; r < rows; r++) {
			for (let c = 0; c < cols; c++) {
				const slot = slots[r % h]![c % w]!;
				const from = slot.from;
				const row = sel.r1 + r, col = sel.c1 + c;
				// One row filling a filtered selection goes only in the rows that show, as in Excel.
				if ((tile && h === 1 && filteredOut(sheet, row)) || hides(row, col)) continue;
				const ref = `${indexToCol(col)}${row}`;
				const looks = mode === "all" || mode === "transpose" || mode === "formats";
				if (looks && from?.format) formats.set(ref, from.format);
				const span = mode === "transpose" && from?.span ? { rows: from.span.cols, cols: from.span.rows } : from?.span;
				if (looks && span) merges.push({ r1: row, c1: col, r2: row + span.rows - 1, c2: col + span.cols - 1 });
				const cell = slot.cell;
				if (mode === "formats") {
					// Only the looks: what's in the cell stays.
					if (own && cell.style !== undefined) styles.set(ref, cell.style);
					continue;
				}
				// Part of an old array formula can't be turned, so its results are.
				const block = own?.blocks.find((b) => slot.sr >= b.at.r1 && slot.sr <= b.at.r2 && slot.sc >= b.at.c1 && slot.sc <= b.at.c2)?.at;
				const turned = block && (mode === "transpose" || inTable({ r1: row - slot.sr + block.r1, c1: col - slot.sc + block.c1, r2: row - slot.sr + block.r2, c2: col - slot.sc + block.c2 }));
				if ((mode === "values" || turned) && own) {
					const got = own.values[slot.sr]?.[slot.sc] ?? { value: null };
					// An unsaved formula's result isn't known yet: nothing to paste there.
					if (got.typed !== undefined) pasted.set(ref, got.typed.trim().startsWith("=") ? { ref, input: "" } : { ref, input: got.typed });
					else pasted.set(ref, { ref, input: "", value: got.value, ...(got.error ? { error: true } : {}), ...(cell.rich ? { rich: cell.rich } : {}), ...(cell.vm ? { vm: cell.vm } : {}) });
					continue;
				}
				// What another app copied is read like typing, in the reader's language; Ingot's own cells are exact already.
				let v = own ? cell.input : this.fromShown(sheet, ref, cell.input);
				if (own && !own.cut && v.startsWith("=")) {
					// Rows a filter hid weren't copied, so a row's own number counts, and the rows copied with it that are next to it.
					const fromRow = rowsAt[slot.sr]!, fromCol = own.c1 + slot.sc;
					if (mode === "transpose") {
						const { a, b } = runAt(slot.sr), block = { r1: rowsAt[a]!, c1: own.c1, r2: rowsAt[b]!, c2: own.c1 + (own.cells[0]?.length ?? 1) - 1 };
						v = `=${transposeFormula(v.slice(1), { row: fromRow, col: fromCol }, { row, col }, block, { row: sel.r1, col: sel.c1 + a })}`;
					} else v = `=${moveFormula(v.slice(1), row - fromRow, col - fromCol)}`;
				}
				// Formulas (and values) without the copied cells' formats keep the formats already there.
				const { style, ...rest } = cell;
				pasted.set(ref, mode === "formulas" || mode === "values" ? { ...rest, ref, input: v } : { ...rest, ...(style !== undefined ? { style } : {}), ...(own ? {} : { pasted: true }), ref, input: v });
			}
		}
		// Whole columns or rows take the place of all that was there, not only of as much as they hold.
		const across = own?.whole && mode === "all" && !tile && (own.whole.rows ? sel.r1 === 1 : own.whole.cols && sel.c1 === 1);
		if (own && !own.cut && across) {
			const rest = { r1: sel.r1, c1: sel.c1, r2: own.whole.rows ? MAX_ROW : sel.r1 + rows - 1, c2: own.whole.cols ? MAX_COL : sel.c1 + cols - 1 };
			for (const ref of this.under(sheet, rest, (r) => pasted.has(r) || filteredOut(sheet, parseA1(r)!.row))) pasted.set(ref, { ref, input: "", value: null });
		}
		if (own && !own.cut && (mode === "all" || mode === "transpose" || mode === "formats") && !isCsv(file)) {
			for (let r = sel.r1; r < sel.r1 + rows; r += h) {
				if (tile && h === 1 && filteredOut(sheet, r)) continue;
				for (let c = sel.c1; c < sel.c1 + cols; c += w) for (const m of own.merges) {
					merges.push(mode === "transpose" ? { r1: r + m.c1, c1: c + m.r1, r2: r + m.c2, c2: c + m.r2 } : { r1: r + m.r1, c1: c + m.c1, r2: r + m.r2, c2: c + m.c2 });
				}
			}
		}
		// A merge that would cut through one that's there can't go in, and pasting only its cells would empty the other's.
		const whole = across && own ? this.wholeLocked(sheet, own.whole.rows ? "col" : "row", own.whole.rows ? sel.c1 : sel.r1, own.whole.rows ? sel.c1 + cols - 1 : sel.r1 + rows - 1) : undefined;
		if (whole) {
			new Notice(`This sheet is protected and ${whole} has locked cells. Unprotect it in Excel to paste there.`);
			return false;
		}
		const reached = across ? { ...area, r2: own.whole.rows ? MAX_ROW : area.r2, c2: own.whole.cols ? MAX_COL : area.c2 } : area;
		const cut = (m: Rect) => (sheet.merges ?? []).find((x) => x.r1 <= m.r2 && x.r2 >= m.r1 && x.c1 <= m.c2 && x.c2 >= m.c1 && (x.r1 < m.r1 || x.r2 > m.r2 || x.c1 < m.c1 || x.c2 > m.c2));
		const cuts = merges.map(cut).find((x) => x) ?? (onto || contentsOnly || own?.cut ? undefined : cut(reached));
		if (cuts) {
			new Notice(`Pasting here would cut through the merged cells ${rectText(cuts)}. Unmerge them first, or paste somewhere else.`);
			return false;
		}
		if (own?.cut) {
			this.selectRect(sheet, { r1: sel.r1, c1: sel.c1, r2: sel.r1 + rows - 1, c2: sel.c1 + cols - 1 });
			return (await this.moveCut(sheet, own, sel, pasted, check)) || changed;
		}
		this.selectRect(sheet, { r1: sel.r1, c1: sel.c1, r2: sel.r1 + rows - 1, c2: sel.c1 + cols - 1 });
		// Formats and merged cells pasted from another app go in with the values, as one step.
		// Those it lands on come apart, and conditional formats, checks, links and notes come along from Ingot's own cells.
		const apart = onto || contentsOnly ? [] : across ? (sheet.merges ?? []).filter((m) => m.r1 <= reached.r2 && m.r2 >= reached.r1 && m.c1 <= reached.c2 && m.c2 >= reached.c1) : under;
		const extras = own && !contentsOnly ? this.extrasOf(own, sheet, area, h, w, tile, mode, !!across) : undefined;
		const blocks = own && mode !== "values" && mode !== "formats" && mode !== "transpose" ? own.blocks : [];
		const put: { at: Rect; formula: string }[] = [];
		if (blocks.length) for (let r = area.r1; r <= area.r2; r += h) {
			if (tile && h === 1 && filteredOut(sheet, r)) continue;
			for (let c = area.c1; c <= area.c2; c += w) for (const b of blocks) {
				const at = { r1: r + b.at.r1, c1: c + b.at.c1, r2: r + b.at.r2, c2: c + b.at.c2 };
				if ((at.r1 === at.r2 && at.c1 === at.c2 && hides(at.r1, at.c1)) || inTable(at)) continue;
				if (contentsOnly && (at.r1 !== at.r2 || at.c1 !== at.c2) && under.some((m) => m.r1 <= at.r2 && m.r2 >= at.r1 && m.c1 <= at.c2 && m.c2 >= at.c1)) {
					new Notice("An array formula can't go over merged cells. Unmerge them first, or paste somewhere else.");
					return false;
				}
				put.push({ at, formula: toFileFormula(moveFormula(b.formula, at.r1 - b.row, at.c1 - b.col)) });
			}
		}
		const also = formats.size || merges.length || apart.length || extras || put.length ? async (bytes: Uint8Array) => {
			let out = formats.size ? await applyCellFormats(bytes, sheet.name, formats, parseXml, serialize) : bytes;
			if (apart.length || merges.length) out = await replaceMerges(out, sheet.name, apart, merges, !!own || mode === "formats", parseXml, serialize);
			if (extras) out = await extras(out);
			if (!put.length) return out;
			return this.plugin.editor.reworked(out, await putBlocks(out, sheet.name, put, parseXml, serialize));
		} : undefined;
		// Formats alone: nothing typed in, only the looks, from this workbook's own formats or another app's.
		if (mode === "formats") {
			const make = !styles.size ? also : async (bytes: Uint8Array) => {
				const out = await clearPartFonts(await setCellStyles(bytes, sheet.name, styles, parseXml, serialize), sheet.name, styles.keys(), parseXml, serialize);
				return also ? also(out) : out;
			};
			if (!make || isCsv(file)) return false;
			if (this.cantChange() || this.refuseProtected(sheet, "formatCells", "change formats")) return false;
			// Formats can be allowed on locked cells, but not taking the lock off with them.
			const looks = this.workbook?.styles ?? [];
			const opens = [...styles].find(([ref, style]) => looks[style]?.unlocked && this.lockedCell(sheet, [ref]))?.[0];
			if (opens) {
				new Notice(`${opens} is locked on a protected sheet, and these formats would unlock it. Unprotect the sheet in Excel first.`);
				return false;
			}
			this.refocus = true;
			await this.plugin.editor.replace(file, make).catch((e: Error) => new Notice(`Couldn't paste: ${e.message}`));
			return true;
		}
		if (!pasted.size) return false;
		// The calculator hasn't seen what array formulas pasted in part became: it reads the file again.
		const saving = this.saveMany(sheet, [...pasted.values()], check, also).then((done) => { if (put.length) this.plugin.editor.forget(file.path); return done; });
		this.growTable(file, sheet, { r1: sel.r1, c1: sel.c1, r2: sel.r1 + rows - 1, c2: sel.c1 + cols - 1 }, [...pasted.values()].every((p) => p.input.trim().startsWith("=")));
		return saving;
	}

	/** What cells copied in Ingot bring to `area` besides what's in them, as a step of the same save; undefined when nothing. */
	private extrasOf(own: NonNullable<XlsxView["clip"]>, sheet: Sheet, area: Rect, h: number, w: number, tile: boolean, mode: PasteMode, across: boolean): ((bytes: Uint8Array) => Promise<Uint8Array>) | undefined {
		const from = this.workbook?.sheets.find((x) => x.name === own.sheet);
		// Not once the cells copied have changed, or are somewhere else.
		const there = !!from && own.cells.every((row) => row.every((c) => {
			if (!c.input && (c.value ?? null) === null) return true;
			const now = this.contents(from, c.ref);
			// What was typed just before may have been saved since: "1" is 1 now.
			return now.input === c.input && (now.value ?? null) === (c.value ?? null) || (c.value === undefined && !now.input.startsWith("=") && String(now.value ?? "") === c.input);
		}));
		if (!from || !there) return undefined;
		const places = own.cells.map((row) => parseA1(row[0]!.ref)!), parts: Copied[] = [];
		const wide = own.cells[0]!.length;
		if (across && places.length === places.at(-1)!.row - places[0]!.row + 1) {
			// Whole columns or rows take all of theirs.
			parts.push({ from: { r1: own.r1, c1: own.c1, r2: own.whole.rows ? MAX_ROW : places.at(-1)!.row, c2: own.whole.cols ? MAX_COL : own.c1 + wide - 1 }, row: area.r1, col: area.c1 });
		} else for (let r = area.r1; r <= area.r2; r += h) for (let c = area.c1; c <= area.c2; c += w) {
			if (tile && h === 1 && filteredOut(sheet, r)) continue;
			places.forEach((p, i) => {
				if (mode === "transpose") for (let k = 0; k < wide; k++) parts.push({ from: { r1: p.row, c1: own.c1 + k, r2: p.row, c2: own.c1 + k }, row: r + k, col: c + i });
				else {
					const last = parts.at(-1);
					// Rows next to each other go together.
					if (i && last?.from.r2 === p.row - 1) last.from.r2 = p.row;
					else parts.push({ from: { r1: p.row, c1: own.c1, r2: p.row, c2: own.c1 + wide - 1 }, row: r + i, col: c });
				}
			});
		}
		return this.carried(from, sheet, parts, mode === "formats" ? "formats" : "all");
	}

	/** The step that gives cells just pasted or filled the rules, checks, links and notes of the ones they came from, when there are any. */
	private carried(from: Sheet, to: Sheet, parts: Copied[], what: CopyExtras["what"]): ((bytes: Uint8Array) => Promise<Uint8Array>) | undefined {
		if (!this.file || isCsv(this.file) || !hasExtras(from, to, parts, what)) return undefined;
		return (bytes) => copyExtras(bytes, { sheet: from.name, toSheet: to.name, parts, what }, parseXml, serialize);
	}

	/**
	 * What a fill does to merged cells: those it lands on come apart, and those it's filled from come again (`merges`), as
	 * in Excel. Null, with a notice, when it would cut through one.
	 */
	private filledMerges(sheet: Sheet, target: Rect, merges: Rect[]): ((bytes: Uint8Array) => Promise<Uint8Array>) | null | undefined {
		const under = (sheet.merges ?? []).filter((m) => m.r1 <= target.r2 && m.r2 >= target.r1 && m.c1 <= target.c2 && m.c2 >= target.c1);
		const cut = under.find((m) => m.r1 < target.r1 || m.r2 > target.r2 || m.c1 < target.c1 || m.c2 > target.c2);
		if (cut) {
			new Notice(`Filling here would cut through the merged cells ${rectText(cut)}. Unmerge them first.`);
			return null;
		}
		return under.length || merges.length ? (bytes) => replaceMerges(bytes, sheet.name, under, merges, true, parseXml, serialize) : undefined;
	}

	/**
	 * Moves cells that were cut to `sel`'s top-left cell, everything that refers to them following, as one step to undo.
	 * False when nothing was moved. `check` throws if they aren't what was cut any more.
	 */
	private async moveCut(sheet: Sheet, own: NonNullable<XlsxView["clip"]>, sel: Rect, pasted: Map<string, CellInput>, check?: (wb: Workbook) => void): Promise<boolean> {
		const file = this.file, from = this.workbook?.sheets.find((x) => x.name === own.sheet);
		if (!file || !from || !pasted.size) return false;
		const cells = own.cells.flat();
		if (this.cantChange() || this.refuseLocked(from, cells.map((c) => c.ref)) || this.refuseLocked(sheet, [...pasted.keys()])) return false;
		// Whole columns take what refers to all of them along, unless they're put where they can't be whole.
		const r2 = own.whole.rows && sel.r1 === 1 ? MAX_ROW : own.r1 + own.cells.length - 1;
		const c2 = own.whole.cols && sel.c1 === 1 ? MAX_COL : own.c1 + own.cells[0]!.length - 1;
		const axis = r2 === MAX_ROW ? "col" as const : c2 === MAX_COL ? "row" as const : null;
		const whole = axis && (axis === "col" ? this.wholeLocked(from, axis, own.c1, c2) ?? this.wholeLocked(sheet, axis, sel.c1, sel.c1 + c2 - own.c1) : this.wholeLocked(from, axis, own.r1, r2) ?? this.wholeLocked(sheet, axis, sel.r1, sel.r1 + r2 - own.r1));
		if (whole) {
			new Notice(`A sheet here is protected and ${whole} has locked cells. Unprotect it in Excel to move them.`);
			return false;
		}
		const move: CellMove = { sheet: own.sheet, from: { r1: own.r1, c1: own.c1, r2, c2 }, toSheet: sheet.name, row: sel.r1, col: sel.c1 };
		this.refocus = true;
		const done = this.keepDrafts(sheet, [...pasted.values()]);
		const { editor, workbooks } = this.plugin;
		try {
			await editor.replace(file, async (before) => {
				const wb = await workbooks.get(file);
				check?.(wb);
				const now = wb.sheets.find((s) => s.name === own.sheet)?.cells;
				const edits = cells.map((c): CellEdit => {
					const formula = c.input.startsWith("=") ? toFileFormula(c.input.slice(1)) : undefined;
					return { sheet: own.sheet, ref: c.ref, value: now?.get(c.ref)?.value ?? null, style: c.style, ...(formula ? { formula } : {}), ...(c.rich ? { rich: c.rich } : {}), ...(c.legacy ? { legacy: true } : {}), ...(c.array ? { array: true } : {}), ...(now?.get(c.ref)?.error ? { error: true } : {}), ...(now?.get(c.ref)?.vm ? { vm: now.get(c.ref)!.vm } : {}) };
				});
				const under = this.under(wb.sheets.find((s) => s.name === sheet.name), { r1: sel.r1, c1: sel.c1, r2: sel.r1 + r2 - own.r1, c2: sel.c1 + c2 - own.c1 }, (ref) => pasted.has(ref));
				const after = await moveCells(before, move, edits, parseXml, serialize, { under });
				return after === before ? after : editor.reworked(before, after, movedFrom(move));
			});
			return true;
		} catch (e) {
			new Notice(`Couldn't save: ${(e as Error).message}`);
			this.render();
			return false;
		} finally {
			done();
		}
	}

	/** The cells with something in them in `r`, but for some. */
	private under(sheet: Sheet | undefined, r: Rect, but: (ref: string) => boolean): string[] {
		return [...(sheet?.cells ?? [])].flatMap(([ref, c]) => {
			const p = parseA1(ref);
			return p && (c.value !== null || c.formula) && p.row >= r.r1 && p.row <= r.r2 && p.col >= r.c1 && p.col <= r.c2 && !but(ref) ? [ref] : [];
		});
	}

	private async pasteFromClipboard(sheet: Sheet, mode: PasteMode = "all"): Promise<void> {
		let text = "";
		try {
			text = await navigator.clipboard.readText();
		} catch {
			new Notice("Ingot can't read the clipboard here. Use your keyboard's paste instead.");
			return;
		}
		// Formatted cells from another app come as HTML too, where the clipboard lets Ingot read it.
		let html = "";
		try {
			for (const item of await navigator.clipboard.read()) {
				if (item.types.includes("text/html")) html = await (await item.getType("text/html")).text();
			}
		} catch {
			// plain text only
		}
		await this.paste(sheet, text, html, mode);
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
			// Rows a filter hides keep what they have, as in Excel.
			if (p && p.row >= sel.r1 && p.row <= sel.r2 && p.col >= sel.c1 && p.col <= sel.c2 && !filteredOut(sheet, p.row)) inputs.push({ ref, input: "" });
		}
		void this.saveMany(sheet, inputs);
	}

	/** Copies the selection's first row down through it (Ctrl+D), or its first column across (Ctrl+R). */
	private fillSelection(shown: Sheet, down: boolean): void {
		const sel = this.selection();
		if (sel) this.whenFresh(shown, (sheet) => this.fillCells(sheet, sel, down));
	}

	private fillCells(sheet: Sheet, sel: Rect, down: boolean): void {
		// One row (or column) selected fills from the one above (or to the left), as in Excel. A merged cell counts as one.
		const one = !!sheet.merges?.some((m) => m.r1 === sel.r1 && m.c1 === sel.c1 && m.r2 === sel.r2 && m.c2 === sel.c2);
		if (one) sel = { r1: sel.r1, c1: sel.c1, r2: sel.r1, c2: sel.c1 };
		const above = down ? sel.r1 === sel.r2 && sel.r1 > 1 : sel.c1 === sel.c2 && sel.c1 > 1;
		const r = this.usedPart(sheet, sel);
		// Rows a filter hides aren't filled, nor is the first of several filled from; one row alone takes the row above, hidden or not, as in Excel.
		let fromR = above && down ? sel.r1 - 1 : sel.r1;
		while (down && !above && filteredOut(sheet, fromR)) fromR++;
		const fromC = above && !down ? sel.c1 - 1 : sel.c1;
		const inputs: CellInput[] = [], parts: Copied[] = [];
		// Merged cells that are filled from stay as they are.
		const kept = one ? [] : (sheet.merges ?? []).filter((m) => m.r1 >= sel.r1 && m.r2 <= sel.r2 && m.c1 >= sel.c1 && m.c2 <= sel.c2 && (down ? m.r1 === fromR : m.c1 === fromC));
		const covered = (row: number, col: number) => !!sheet.merges?.some((m) => row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2 && (row !== m.r1 || col !== m.c1));
		// Whether the merged cells `m` can come again where row (or column) `n` is.
		const tables = (this.workbook?.tables ?? []).filter((t) => t.sheet === sheet.name).flatMap((t) => { const p = parseRefBody(t.ref); return p?.r1 === undefined || p.c1 === undefined ? [] : [{ r1: p.r1, c1: p.c1, r2: p.r2!, c2: p.c2! }]; });
		const repeats = (m: Rect, n: number): boolean => {
			const size = down ? m.r2 - m.r1 + 1 : m.c2 - m.c1 + 1, first = down ? m.r1 : m.c1, at = n - (n - first) % size;
			const to = down ? { ...m, r1: at, r2: at + size - 1 } : { ...m, c1: at, c2: at + size - 1 };
			if ((down ? to.r2 > sel.r2 : to.c2 > sel.c2) || tables.some((t) => t.r1 <= to.r2 && t.r2 >= to.r1 && t.c1 <= to.c2 && t.c2 >= to.c1)) return false;
			for (let l = to.r1; l <= to.r2; l++) if (filteredOut(sheet, l)) return false;
			return true;
		};
		for (let row = r.r1; row <= (above ? r.r2 : sel.r2); row++) {
			if (filteredOut(sheet, row)) continue;
			for (let col = r.c1; col <= (above ? r.c2 : sel.c2); col++) {
				// Under (or beside) a merged one of several rows, that one comes again and again, as in Excel.
				const like = kept.find((m) => (down ? col >= m.c1 && col <= m.c2 : row >= m.r1 && row <= m.r2));
				// Where that can't be merged again (rows a filter hides, a table, no room for all of it), every cell gets its first one's.
				const by = like && repeats(like, down ? row : col) ? (down ? (row - fromR) % (like.r2 - like.r1 + 1) : (col - fromC) % (like.c2 - like.c1 + 1)) : 0;
				const fromRow = down ? fromR + by : row, fromCol = down ? col : fromC + by;
				if ((fromRow === row && fromCol === col) || (like && row >= like.r1 && row <= like.r2 && col >= like.c1 && col <= like.c2)) continue;
				// Alone right under (or beside) a merged one, a cell stays as it is, as in Excel, and one row's merged cells stay merged.
				if (above && (covered(row, col) || covered(fromRow, fromCol))) continue;
				const source = `${indexToCol(fromCol)}${fromRow}`;
				const from = sheet.cells.get(source);
				const cell = this.contents(sheet, source);
				if (from?.formula) cell.input = `=${moveFormula(cell.input.slice(1), row - fromRow, col - fromCol)}`;
				inputs.push({ ...cell, ref: `${indexToCol(col)}${row}` });
				parts.push({ from: { r1: fromRow, c1: fromCol, r2: fromRow, c2: fromCol }, row, col });
			}
		}
		if (!inputs.length) return;
		const into = parts.reduce((a, p) => ({ r1: Math.min(a.r1, p.row), c1: Math.min(a.c1, p.col), r2: Math.max(a.r2, p.row), c2: Math.max(a.c2, p.col) }), { r1: Infinity, c1: Infinity, r2: 0, c2: 0 });
		const gone = (sheet.merges ?? []).filter((m) => !one && !above && !kept.includes(m) && m.r1 <= into.r2 && m.r2 >= into.r1 && m.c1 <= into.c2 && m.c2 >= into.c1);
		// Merged cells filled from are merged where they come again too, as in Excel.
		const again = above ? [] : kept.flatMap((m) => {
			const size = down ? m.r2 - m.r1 + 1 : m.c2 - m.c1 + 1, first = down ? m.r1 : m.c1, out: Rect[] = [];
			for (let n = first + size; n + size - 1 <= (down ? sel.r2 : sel.c2); n += size) {
				if (repeats(m, n)) out.push(down ? { ...m, r1: n, r2: n + size - 1 } : { ...m, c1: n, c2: n + size - 1 });
			}
			return out;
		});
		const extras = this.carried(sheet, sheet, parts, "fill");
		void this.saveMany(sheet, inputs, undefined, gone.length || again.length || extras ? async (bytes) => {
			const out = gone.length || again.length ? await replaceMerges(bytes, sheet.name, gone, again, true, parseXml, serialize) : bytes;
			return extras ? extras(out) : out;
		} : undefined);
		// Filled down past a table's end, it takes the new rows in.
		if (this.file && inputs.length) this.growTable(this.file, sheet, down ? { r1: (above ? r : { r1: fromR + 1 }).r1, c1: r.c1, r2: above ? r.r2 : sel.r2, c2: above ? r.c2 : sel.c2 } : { r1: r.r1, c1: above ? r.c1 : fromC + 1, r2: above ? r.r2 : sel.r2, c2: above ? r.c2 : sel.c2 }, false);
	}

	/** The format of a cell with nothing in it. */
	private emptyStyle(sheet: Sheet, ref: string): number {
		return styleIndex(sheet, ref, undefined);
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

	/** On a protected sheet, the first whole column (or row) from `from` to `to` with a locked cell, empty ones too. */
	private wholeLocked(sheet: Sheet, axis: "row" | "col", from: number, to: number): string | undefined {
		const p = sheet.protection;
		if (!p) return undefined;
		const styles = this.workbook?.styles ?? [], held = new Map<number, number[]>();
		for (const [ref, v] of [...sheet.cells.entries(), ...(sheet.blank?.entries() ?? [])]) {
			const pos = parseA1(ref), n = pos && (axis === "row" ? pos.row : pos.col);
			if (!n || n < from || n > to) continue;
			const list = held.get(n), style = typeof v === "number" ? v : v.style ?? 0;
			if (list) list.push(style);
			else held.set(n, [style]);
		}
		for (let n = from; n <= to; n++) if (!wholeLineUnlocked(p, axis, n, held.get(n) ?? [], (s) => !!styles[s]?.unlocked)) return axis === "row" ? `row ${n}` : `column ${indexToCol(n)}`;
		return undefined;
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
	private saveMany(sheet: Sheet, inputs: CellInput[], check?: (wb: Workbook) => void, also?: (bytes: Uint8Array) => Promise<Uint8Array>): Promise<boolean> {
		if (!this.file || !inputs.length) return Promise.resolve(false);
		if (this.cantChange() || this.refuseLocked(sheet, inputs.map((i) => i.ref))) {
			this.render();
			return Promise.resolve(false);
		}
		this.refocus = true;
		const done = this.keepDrafts(sheet, inputs);
		return this.plugin.editor.editMany(this.file, sheet.name, inputs, check, also).then(() => true, (e: Error) => {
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
		item("Paste special…", "clipboard-list", () => this.openPicker(evt, ([["Values", "values"], ["Formulas", "formulas"], ["Formats", "formats"], ["Transpose", "transpose"]] as const).map(([t, m]) => ({
			title: t, checked: false, run: () => void this.pasteFromClipboard(sheet, m),
		}))));
		item("Clear", "eraser", () => this.clearSelection(sheet));
		if (sel.r2 > sel.r1) item("Fill down", "arrow-down-to-line", () => this.fillSelection(sheet, true));
		if (sel.c2 > sel.c1) item("Fill right", "arrow-right-to-line", () => this.fillSelection(sheet, false));
		if (this.canFormat()) item("Format…", "paintbrush", () => this.openFormatMenu(sheet, evt));
		item("Sort A to Z", "arrow-down-a-z", () => this.whenFresh(sheet, (s) => void this.sortCells(s, sel, false)));
		item("Sort Z to A", "arrow-down-z-a", () => this.whenFresh(sheet, (s) => void this.sortCells(s, sel, true)));
		item("Custom sort…", "arrow-up-down", () => this.whenFresh(sheet, (s) => this.customSort(s, sel)));
		if (this.canFormat()) {
			// Data › Filter: the sheet has one filter, over the block of cells around the active cell.
			const own = sheet.autoFilters?.find((f) => !f.table);
			const inTable = this.workbook?.tables?.find((t) => t.name === this.tableAt(sheet, sel)?.name);
			// In a table, its own filter buttons go on and off.
			if (inTable) item(inTable.filterButtons ? "Remove filters" : "Add filters", inTable.filterButtons ? "filter-x" : "filter", () => this.whenFresh(sheet, (s) => this.addFilter(s, sel)));
			else if (own) item("Remove filters", "filter-x", () => this.whenFresh(sheet, (s) => {
				const f = s.autoFilters?.find((x) => !x.table);
				if (f) void this.changeFilter(s, f, { remove: true });
			}));
			else item("Add filters", "filter", () => this.whenFresh(sheet, (s) => this.addFilter(s, sel)));
			if (this.file) item("Insert chart", "bar-chart-2", () => this.whenFresh(sheet, (s) => this.newChart(s, sel)));
			if (this.file) item("Insert picture", "image-plus", () => this.whenFresh(sheet, (s) => this.newPicture(s, sel)));
			if (this.file && !isOdsFile(this.file)) {
				item("Insert text box…", "type", () => this.whenFresh(sheet, (s) => this.newShape(s, sel, "textBox")));
				item("Insert shape…", "shapes", () => this.whenFresh(sheet, (s) => this.newShape(s, sel, "rect")));
				item("Insert sparklines…", "activity", () => this.whenFresh(sheet, (s) => this.newSparklines(s, sel)));
				if (sparklinesIn(sheet.sparklines, sel).length) {
					item("Edit sparklines…", "activity", () => this.whenFresh(sheet, (s) => this.editSparklines(s, sel)));
					item("Clear sparklines", "eraser", () => this.whenFresh(sheet, (s) => this.dropSparklines(s, sel, false)));
					item("Clear sparkline group", "eraser", () => this.whenFresh(sheet, (s) => this.dropSparklines(s, sel, true)));
				}
				if (this.tableAt(sheet, sel) || this.pivotAt(sheet, sel.r1, sel.c1)) item("Insert slicer…", "list-filter", () => this.whenFresh(sheet, (s) => void this.newSlicers(s, sel)));
				if (this.pivotAt(sheet, sel.r1, sel.c1)) item("Insert timeline…", "calendar-range", () => this.whenFresh(sheet, (s) => void this.newTimeline(s, sel)));
			}
			if (this.file && !isOdsFile(this.file) && this.workbook?.pivots?.length) item("Refresh pivot tables", "refresh-cw", () => void this.refreshPivotTables());
			if (this.file && !isOdsFile(this.file) && this.pivotAt(sheet, sel.r1, sel.c1)) {
				item("Change pivot table fields…", "table-properties", () => this.whenFresh(sheet, (s) => void this.changePivotFields(s, sel)));
				item("Group pivot items…", "group", () => this.whenFresh(sheet, (s) => void this.groupPivotItems(s, sel)));
				item("Collapse or expand pivot item", "chevrons-down-up", () => this.whenFresh(sheet, (s) => void this.togglePivotItem(s, sel)));
			}
			if (this.canUpdateLinks()) item("Update links", "link", () => void this.updateLinks());
			if (this.file) this.ruleItems(menu, sheet, sel, evt);
		}
		if (this.canFormat()) {
			const merged = (sheet.merges ?? []).some((m) => m.r1 <= sel.r2 && sel.r1 <= m.r2 && m.c1 <= sel.c2 && sel.c1 <= m.c2);
			// Exactly one merge selected is already merged.
			const one = (sheet.merges ?? []).some((m) => m.r1 === sel.r1 && m.c1 === sel.c1 && m.r2 === sel.r2 && m.c2 === sel.c2);
			const many = (sel.r2 > sel.r1 || sel.c2 > sel.c1) && !one;
			if (many) {
				item("Merge cells", "combine", () => this.whenFresh(sheet, (s) => void this.mergeCells(s, sel, true, false)));
				item("Merge and center", "align-center", () => this.whenFresh(sheet, (s) => void this.mergeCells(s, sel, true, true)));
			}
			if (merged) item("Unmerge cells", "split", () => this.whenFresh(sheet, (s) => void this.mergeCells(s, sel, false, false)));
		}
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
			// Excel calls them notes beside its threaded comments; an .ods file has only the one kind, called comments.
			const ods = !!this.file && isOdsFile(this.file);
			const kind = ods ? "comment" : "note";
			if (!comment && !ods && this.file) item("New comment", "message-square-plus", () => {
				if (this.refuseProtected(sheet, "objects", "change comments")) return;
				void this.plugin.replyAuthor().then((author) => new ReplyModal(this.app, ref, [], author, {
					reply: (text, name) => void this.startThread(sheet, ref, text, name),
					edit: () => undefined,
					remove: () => undefined,
				}).open());
			});
			item(comment ? `Edit ${kind}` : ods ? "Add comment" : "New note", "message-square", () => {
				if (!this.refuseProtected(sheet, "objects", "change comments")) new CommentModal(this.app, ref, comment?.text ?? "", (text) => void this.comment(sheet, ref, text.trim() ? text : null), kind).open();
			});
			if (comment) item(`Delete ${kind}`, "message-square-x", () => void this.comment(sheet, ref, null));
		}
		this.structureItems(menu, sheet, sel);
		item("Zoom…", "zoom-in", () => this.pickZoom(sheet, evt));
		item(this.headings ? "Hide headings" : "Show headings", this.headings ? "eye-off" : "eye", () => void this.showHeadings(sheet, !this.headings));
		if (this.canFormat()) {
			menu.addSeparator();
			if (sheet.protection) menu.addItem((i) => i.setTitle("Unprotect sheet").setIcon("lock-open").onClick(() => this.unprotect(sheet)));
			else menu.addItem((i) => i.setTitle("Protect sheet…").setIcon("lock").onClick(() => this.protect(sheet)));
		}
		menu.addSeparator();
		const at = this.highlight;
		if (at && this.canFormat() && this.file) {
			const link = sheet.hyperlinks?.get(at);
			item(link ? "Edit link…" : "Insert link…", "link-2", () => this.insertLink(sheet, at));
			if (link) item("Remove link", "unlink", () => {
				if (!this.refuseProtected(sheet, "insertHyperlinks", "remove links") && !this.refuseLocked(sheet, [at])) void this.sheetProp("remove the link", (b) => setHyperlink(b, sheet.name, at, null, parseXml, serialize));
			});
		}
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
		if (!wholeCols) item(rows === 1 ? `Delete row ${sel.r1}` : `Delete rows ${sel.r1}–${sel.r2}`, "trash-2", { axis: "row", at: sel.r1, count: -rows });
		if (!wholeRows) item(cols === 1 ? `Delete column ${indexToCol(sel.c1)}` : `Delete columns ${indexToCol(sel.c1)}–${indexToCol(sel.c2)}`, "trash-2", { axis: "col", at: sel.c1, count: -cols });
		// Insert and delete cells that push the rest down or right (or pull it up or left), as Excel's Shift cells. An
		// .ods or .csv file saves whole rows and columns only.
		if (!wholeCols && !wholeRows && this.file && !isCsv(this.file) && !isOdsFile(this.file)) {
			const down = { axis: "row" as const, band: [sel.c1, sel.c2] as [number, number] }, right = { axis: "col" as const, band: [sel.r1, sel.r2] as [number, number] };
			item("Insert cells, shift down", "arrow-down-to-line", { ...down, at: sel.r1, count: rows });
			item("Insert cells, shift right", "arrow-right-to-line", { ...right, at: sel.c1, count: cols });
			item("Delete cells, shift up", "arrow-up-from-line", { ...down, at: sel.r1, count: -rows });
			item("Delete cells, shift left", "arrow-left-from-line", { ...right, at: sel.c1, count: -cols });
		}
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
			// Data › Group and Ungroup: whole rows or columns, as selected (rows, unless only columns are).
			{
				const groupItem = (title: string, icon: string, axis: "row" | "col", lines: number[], by: 1 | -1) => menu.addItem((i) => i.setTitle(title).setIcon(icon).onClick(() => void this.groupLines(sheet, axis, lines, by)));
				const axis: "row" | "col" = wholeRows || !wholeCols ? "row" : "col";
				const lines = axis === "row" ? range(sel.r1, sel.r2) : range(sel.c1, sel.c2);
				const what = axis === "row" ? (lines.length === 1 ? `row ${sel.r1}` : `rows ${sel.r1}–${sel.r2}`) : (lines.length === 1 ? `column ${indexToCol(sel.c1)}` : `columns ${indexToCol(sel.c1)}–${indexToCol(sel.c2)}`);
				const levels = axis === "row" ? sheet.outline?.rows : sheet.outline?.cols;
				groupItem(`Group ${what}`, "list-tree", axis, lines, 1);
				if (lines.some((k) => (levels?.get(k) ?? 0) > 0)) groupItem(`Ungroup ${what}`, "list-x", axis, lines, -1);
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

	/** Protect Sheet, as in Excel: an optional password, and every locked cell can't be changed until it's unprotected. */
	private protect(sheet: Sheet): void {
		const file = this.file;
		if (!file || this.cantChange()) return;
		new ProtectSheetModal(this.app, sheet.name, (password) => void this.sheetProp("protect the sheet", (b) => protectSheet(b, sheet.name, password, isOdsFile(file), parseXml, serialize))).open();
	}

	/** Insert Link or Edit Link on a cell: its address and, if given, the text the cell shows. */
	private insertLink(sheet: Sheet, ref: string): void {
		if (this.cantChange() || this.refuseProtected(sheet, "insertHyperlinks", "insert links") || this.refuseLocked(sheet, [ref])) return;
		const cell = sheet.cells.get(ref), now = sheet.hyperlinks?.get(ref);
		// LibreOffice keeps a link only on text.
		if (this.file && isOdsFile(this.file) && cell && (cell.formula || (cell.value !== null && typeof cell.value !== "string"))) {
			new Notice(`In an .ods file a link can only be on text, not on a number, a date or a formula. Convert ${this.file.name} to .xlsx for that.`);
			return;
		}
		const sheets = this.workbook?.sheets.map((x) => x.name) ?? [sheet.name];
		const shown = cell ? (cell.formula ? "" : cell.text) : "";
		new LinkModal(this.app, ref, now?.url ?? now?.location ?? "", shown, sheets, sheet.name, (link, text) => {
			const add = (b: Uint8Array) => setHyperlink(b, sheet.name, ref, link, parseXml, serialize);
			// An empty cell shows its address, as Excel's does; text typed replaces what it showed.
			const show = text || (cell ? "" : "url" in link ? link.url : link.location);
			if (show && show !== shown) void this.saveMany(sheet, [{ ref, input: show, value: show }], undefined, add);
			else void this.sheetProp("save the link", add);
		}).open();
	}

	/** Saves a change to a sheet's own settings (protection, tab colour, links). */
	private async sheetProp(doing: string, make: (before: Uint8Array) => Promise<Uint8Array>): Promise<void> {
		if (!this.file || this.cantChange()) return;
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, make);
		} catch (e) {
			new Notice(e instanceof LinkError ? e.message : `Couldn't ${doing}: ${(e as Error).message}`);
		}
	}

	/** Outline groups' summaries by row or column, worked out once per sheet as read. */
	private outlines = new WeakMap<Sheet, { row: { groups: OutlineGroup[]; at: Map<number, OutlineGroup[]> }; col: { groups: OutlineGroup[]; at: Map<number, OutlineGroup[]> } }>();

	private outlineOf(sheet: Sheet, axis: "row" | "col"): { groups: OutlineGroup[]; at: Map<number, OutlineGroup[]> } {
		let o = this.outlines.get(sheet);
		if (!o) {
			const make = (levels: Map<number, number> | undefined, before: boolean | undefined) => {
				const groups = levels?.size ? outlineGroups(levels, before) : [];
				return { groups, at: groupBySummary(groups) };
			};
			o = { row: make(sheet.outline?.rows, sheet.outline?.above), col: make(sheet.outline?.cols, sheet.outline?.left) };
			this.outlines.set(sheet, o);
		}
		return o[axis];
	}

	/** A heading in an outline group gets the group's bar; a group's summary heading, the button that collapses it. */
	private outlineMarks(th: HTMLElement, sheet: Sheet, axis: "row" | "col", k: number): void {
		if (!sheet.outline) return;
		const level = (axis === "row" ? sheet.outline.rows : sheet.outline.cols).get(k);
		if (level) {
			th.addClass("ingot-outlined");
			th.style.setProperty("--ingot-outline", String(level));
		}
		const list = this.outlineOf(sheet, axis).at.get(k);
		if (!list?.length) return;
		const hidden = axis === "row" ? sheet.hiddenRows : sheet.hiddenCols;
		const marked = (axis === "row" ? sheet.outline.collapsedRows : sheet.outline.collapsedCols).has(k);
		// A group is shut when its lines are all hidden (or, alone on its line, when the file marks it collapsed).
		const shutOf = (x: OutlineGroup) => {
			if (marked && list.length === 1) return true;
			if (!hidden) return false;
			for (let y = x.start; y <= x.end; y++) if (!hidden.has(y)) return false;
			return true;
		};
		const { group: g, collapse } = summaryButton(list, shutOf);
		const shut = !collapse;
		const what = axis === "row" ? (g.start === g.end ? `row ${g.start}` : `rows ${g.start}–${g.end}`) : (g.start === g.end ? `column ${indexToCol(g.start)}` : `columns ${indexToCol(g.start)}–${indexToCol(g.end)}`);
		th.addClass("has-outline-btn");
		const btn = th.createSpan({ cls: `ingot-outline-btn${shut ? " is-collapsed" : ""}`, text: shut ? "+" : "−", attr: { role: "button", "aria-label": `${shut ? "Expand" : "Collapse"} ${what}` } });
		btn.addEventListener("pointerdown", (evt) => evt.stopPropagation());
		btn.addEventListener("click", (evt) => {
			evt.stopPropagation();
			evt.preventDefault();
			void this.toggleOutline(this.live(sheet), axis, g, !shut);
		});
	}

	/** Collapses an outline group (hides it) or expands it again, as one undo step. */
	private async toggleOutline(sheet: Sheet, axis: "row" | "col", g: OutlineGroup, collapse: boolean): Promise<void> {
		this.editing?.finish();
		if (!this.file || this.cantChange()) return;
		const what = axis === "row" ? "rows" : "columns";
		if (this.refuseProtected(sheet, axis === "row" ? "formatRows" : "formatColumns", `${collapse ? "collapse" : "expand"} ${what}`)) return;
		const { groups } = this.outlineOf(sheet, axis);
		const collapsed = (axis === "row" ? sheet.outline?.collapsedRows : sheet.outline?.collapsedCols) ?? new Set<number>();
		const { hide, show } = toggleGroup(g, groups, collapsed, collapse);
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, async (before) => {
				const after = await setOutline(before, sheet.name, axis, { hide, show, summary: g.summary, collapsed: collapse }, parseXml, serialize);
				return axis === "row" ? this.plugin.editor.afterHiding(after) : after;
			});
		} catch (e) {
			new Notice(`Couldn't ${collapse ? "collapse" : "expand"} ${what}: ${(e as Error).message}`);
		}
	}

	/** Data › Group (by 1) or Ungroup (by -1): rows or columns one level deeper into the outline, or one out. */
	private async groupLines(sheet: Sheet, axis: "row" | "col", lines: number[], by: 1 | -1): Promise<void> {
		this.editing?.finish();
		if (!this.file || this.cantChange()) return;
		const what = axis === "row" ? "rows" : "columns";
		if (this.refuseProtected(sheet, axis === "row" ? "formatRows" : "formatColumns", `${by > 0 ? "group" : "ungroup"} ${what}`)) return;
		const levels = (axis === "row" ? sheet.outline?.rows : sheet.outline?.cols) ?? new Map<number, number>();
		if (by > 0 && lines.some((k) => (levels.get(k) ?? 0) >= MAX_OUTLINE)) {
			new Notice(`These ${what} are grouped ${MAX_OUTLINE} deep already, as deep as Excel goes.`);
			return;
		}
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => setOutline(before, sheet.name, axis, { lines, by }, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't ${by > 0 ? "group" : "ungroup"} ${what}: ${(e as Error).message}`);
		}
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

	/** The .csv file's layout for this time it's open, put back on its sheet after the file is read again. */
	private csvLayoutOf(file: TFile) {
		let l = this.csvLayout.get(file.path);
		if (!l) this.csvLayout.set(file.path, (l = { widths: new Map(), heights: new Map() }));
		return l;
	}

	private applyCsvLayout(file: TFile): void {
		const l = this.csvLayout.get(file.path), sheet = this.workbook?.sheets[0];
		if (!l || !sheet || !isCsv(file)) return;
		if (l.frozen) sheet.frozen = l.frozen;
		if (l.widths.size) sheet.widths = new Map([...sheet.widths ?? [], ...l.widths]);
		if (l.heights.size) sheet.heights = new Map([...sheet.heights ?? [], ...l.heights]);
	}

	/** In a .csv file, a layout change lasts while it's open and isn't saved. True when `file` is one. */
	private csvOnly(file: TFile, change: (l: ReturnType<XlsxView["csvLayoutOf"]>) => void): boolean {
		if (!isCsv(file)) return false;
		change(this.csvLayoutOf(file));
		this.applyCsvLayout(file);
		this.render();
		return true;
	}

	private async freeze(sheet: Sheet, rows: number, cols: number): Promise<void> {
		if (!this.file || this.cantChange()) return;
		if (this.csvOnly(this.file, (l) => (l.frozen = { rows, cols }))) {
			this.frozen = { rows, cols };
			return;
		}
		this.refocus = true;
		try {
			await this.plugin.editor.replace(this.file, (before) => setFrozen(before, sheet.name, rows, cols, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't freeze: ${(e as Error).message}`);
		}
	}

	/** The zoom to draw a sheet at: the one picked here, or else the one it was saved at. */
	private zoomOf(sheet: Sheet): number {
		const picked = this.zooms.get(sheet.name);
		return picked ? picked / 100 : openingZoom(sheet.zoom, Platform.isPhone);
	}

	/** Whether a sheet shows its row and column headings: as the file says, unless it can't be saved otherwise and was turned here. */
	private headingsOf(sheet: Sheet): boolean {
		return this.headingsHere.get(sheet.name) ?? !sheet.headingsOff;
	}

	/** Zoom, in the cell menu: how large the sheet is shown, saved in the file. A phone, and a file that can't keep it, zoom this tab only. */
	private pickZoom(sheet: Sheet, evt: MouseEvent): void {
		const file = this.file;
		if (!file) return;
		const here = Platform.isPhone || isCsv(file) || isOdsFile(file) || isReadOnly(file);
		const now = Math.round(this.zoomOf(sheet) * 100), saved = Math.round(openingZoom(sheet.zoom, Platform.isPhone) * 100);
		this.openPicker(evt, [...new Set([...ZOOMS, now, saved])].sort((a, b) => a - b).map((z) => ({
			title: here && z === saved ? `${z}% (as opened)` : `${z}%`, checked: z === now, run: () => {
				this.refocus = true;
				if (here) {
					this.zooms.set(sheet.name, z);
					this.render();
				} else if (z !== now) void this.saveZoom(file, sheet, z);
			},
		})));
	}

	private async saveZoom(file: TFile, sheet: Sheet, percent: number): Promise<void> {
		if (this.file !== file || this.movingRows()) return;
		try {
			await this.plugin.editor.replace(file, (before) => setZoom(before, sheet.name, percent, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't save the zoom: ${(e as Error).message}`);
		}
	}

	/** Excel's View › Headings, saved in the file, or for as long as it's open where the file can't keep it. */
	private async showHeadings(sheet: Sheet, show: boolean): Promise<void> {
		const file = this.file;
		if (!file || this.movingRows()) return;
		this.refocus = true;
		if (isCsv(file) || isOdsFile(file) || isReadOnly(file)) {
			this.headingsHere.set(sheet.name, show);
			this.render();
			new Notice(`Ingot can't save this in .${file.extension.toLowerCase()} files: the headings are ${show ? "shown" : "hidden"} until you close it.`);
			return;
		}
		try {
			await this.plugin.editor.replace(file, (before) => setHeadings(before, sheet.name, show, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't ${show ? "show" : "hide"} the headings: ${(e as Error).message}`);
		}
	}

	/** Inserts or deletes rows or columns in the file, as one undo step. */
	private async restructure(sheet: Sheet, shift: Shift): Promise<void> {
		this.editing?.finish();
		if (!this.file || this.cantChange()) return;
		// With a filter on, rows it hides stay when those around them are deleted, as in Excel.
		const shifts = shift.axis === "row" && shift.count < 0 ? withoutHidden(shift, (row) => filteredOut(sheet, row)) : [shift];
		if (!shifts.length) return;
		const p = sheet.protection;
		if (p && shift.band) {
			new Notice("This sheet is protected. Unprotect it to shift cells.");
			return;
		}
		if (p) {
			const what = shift.axis === "row" ? "rows" : "columns";
			const allowance: Allowance = `${shift.count > 0 ? "insert" : "delete"}${shift.axis === "row" ? "Rows" : "Columns"}`;
			if (this.refuseProtected(sheet, allowance, `${shift.count > 0 ? "insert" : "delete"} ${what}`)) return;
			// Excel deletes a row or column of a protected sheet only when every cell in it is unlocked.
			if (shift.count < 0) {
				const styles = this.workbook?.styles ?? [];
				const unlocked = (style: number) => !!styles[style]?.unlocked;
				for (let n = shift.at; n < shift.at - shift.count; n++) {
					if (shift.axis === "row" && filteredOut(sheet, n)) continue;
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
			const { editor } = this.plugin, file = this.file;
			const run = (list: Shift[]) => editor.replace(file, async (before) => editor.reworked(before, await shiftStructure(before, list.length === 1 ? list[0]! : list, parseXml, serialize, { formats: !isCsv(file), tables: !isOdsFile(file) }), shiftedFrom(list)), list[0]);
			if (!isOdsFile(file)) await run(shifts);
			// An .ods file is saved one move at a time; the saves make one undo step.
			else for (const [i, one] of shifts.entries()) {
				const step = i ? editor.lastStep(file.path) : undefined;
				// One that's refused stops them all, before any is saved.
				if (!i && shifts.length > 1) await shiftStructure(await readSheetFile(this.app.vault, file), shifts, parseXml, serialize);
				await run([one]);
				if (i) editor.joinSteps(file.path, step);
			}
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
		const s = styleIndex(sheet, ref, cell);
		return s || cell || sheet.cells.has(ref) ? this.workbook?.styles?.[s] : undefined;
	}

	/** The selected cells to format. Whole rows and columns are formatted whole, but as far as the sheet's data in an .ods file, or with a filter on. */
	private formatRect(sheet: Sheet, sel = this.selection()): Rect | null {
		if (!sel) return null;
		if (this.file && !isOdsFile(this.file) && ![...sheet.hiddenRows ?? []].some((row) => filteredOut(sheet, row))) {
			if (sel.r1 === 1 && sel.r2 >= this.size.rows) return { r1: 1, c1: sel.c1, r2: MAX_ROW, c2: sel.c1 === 1 && sel.c2 >= this.size.cols ? MAX_COL : sel.c2 };
			if (sel.c1 === 1 && sel.c2 >= this.size.cols) return { r1: sel.r1, c1: 1, r2: sel.r2, c2: MAX_COL };
		}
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

	/**
	 * Merges the selected cells (`center`: and centers what's in them), or unmerges the merges among them, as one undo
	 * step. Merging keeps only the top-left cell's contents, so it asks first when others have some, as Excel does.
	 */
	/** The file with one cell moved to the empty top-left cell of `rect`, as cutting and pasting it does. That cell keeps its own note, link and rules. */
	private async movedInto(data: Uint8Array, sheet: Sheet, at: { ref: string; row: number; col: number }, rect: Rect): Promise<Uint8Array> {
		const c = this.contents(sheet, at.ref), cell = sheet.cells.get(at.ref), formula = cell?.formula ? toFileFormula(c.input.slice(1)) : undefined;
		const first = `${indexToCol(rect.c1)}${rect.r1}`;
		const edit: CellEdit = { sheet: sheet.name, ref: at.ref, value: cell?.value ?? null, style: c.style, ...(formula ? { formula } : {}), ...(c.rich ? { rich: c.rich } : {}), ...(c.legacy ? { legacy: true } : {}), ...(c.array ? { array: true } : {}), ...(cell?.error ? { error: true } : {}), ...(c.vm ? { vm: c.vm } : {}) };
		return moveCells(data, { sheet: sheet.name, from: { r1: at.row, c1: at.col, r2: at.row, c2: at.col }, toSheet: sheet.name, row: rect.r1, col: rect.c1 }, [edit], parseXml, serialize, {
			links: !sheet.hyperlinks?.has(first), notes: !sheet.comments?.has(first),
			rules: ![...sheet.conditions ?? [], ...sheet.validations ?? []].some((x) => x.ranges.some((r) => rect.r1 >= r.r1 && rect.r1 <= r.r2 && rect.c1 >= r.c1 && rect.c1 <= r.c2)),
		});
	}

	private async mergeCells(sheet: Sheet, sel: { r1: number; c1: number; r2: number; c2: number }, merge: boolean, center: boolean): Promise<void> {
		if (!this.file || this.cantChange()) return;
		// Not on a protected sheet, as in Excel, even one that lets cells be formatted.
		if (sheet.protection) {
			new Notice("This sheet is protected. Unprotect it to merge cells.");
			return;
		}
		const file = this.file;
		const rect = { r1: sel.r1, c1: sel.c1, r2: Math.min(sel.r2, this.size.rows), c2: Math.min(sel.c2, this.size.cols) };
		let lone: { ref: string; row: number; col: number } | undefined;
		const run = async () => {
			this.refocus = true;
			try {
				await this.plugin.editor.replace(file, async (data) => {
					const before = lone ? await this.movedInto(data, sheet, lone, rect) : data;
					const { bytes } = await setMerge(before, sheet.name, rect, merge, parseXml, serialize);
					const after = center ? await applyFormat(bytes, sheet.name, rect, { align: "center" }, parseXml, serialize) : bytes;
					return !merge ? after : lone ? this.plugin.editor.reworked(data, after, movedFrom({ sheet: sheet.name, from: { r1: lone.row, c1: lone.col, r2: lone.row, c2: lone.col }, toSheet: sheet.name, row: rect.r1, col: rect.c1 })) : this.plugin.editor.recalculated(before, after);
				});
			} catch (e) {
				new Notice(e instanceof MergeError ? e.message : `Couldn't ${merge ? "merge" : "unmerge"}: ${(e as Error).message}`);
			}
		};
		const anchor = `${indexToCol(rect.c1)}${rect.r1}`;
		const filled = !merge ? [] : [...sheet.cells].flatMap(([ref, c]) => {
			const p = c.value === null && !c.formula ? null : parseA1(ref);
			return p && p.row >= rect.r1 && p.row <= rect.r2 && p.col >= rect.c1 && p.col <= rect.c2 ? [{ ref, ...p }] : [];
		}).sort((a, b) => a.row - b.row || a.col - b.col);
		// With nothing in the first cell, the merged one holds the first that has something, moved there, as in Excel.
		if (filled[0] && filled[0].ref !== anchor) lone = filled[0];
		if (filled.length > 1) new ConfirmModal(this.app, "Merge cells?", `Merging keeps only what's in ${filled[0]!.ref}; the other cells' contents go. Undo brings them back.`, "Merge", () => void run()).open();
		else await run();
	}

	/**
	 * Sorts rows by the column of the active cell, as Excel's Sort A to Z / Z to A: the selected rows, or with one cell
	 * selected, the block of cells around it, leaving out its headings. One undo step.
	 */
	/** The block a sort works on, the column it goes by unless told, and whether its first row looks like headings. */
	private sortBlock(sheet: Sheet, sel: Rect, byCol?: number, guess = false): { block: Rect; keyCol: number; header: boolean; table?: string } | null {
		const active = this.highlight ? parseA1(this.highlight) : null;
		// In a table, its data is sorted, never its headings or totals row. A filter button's sort gives just the data.
		const inTable = byCol === undefined ? tableBlock(this.workbook?.tables ?? [], sheet, this.usedPart(sheet, sel)) : null;
		if (inTable && "mixed" in inTable) {
			new Notice(`The selection takes in the table ${inTable.mixed} and cells beside it. Sort one or the other.`);
			return null;
		}
		if (inTable) return { ...inTable, keyCol: active && active.col >= inTable.block.c1 && active.col <= inTable.block.c2 ? active.col : inTable.block.c1 };
		const single = sel.r1 === sel.r2 && sel.c1 === sel.c2;
		const block = single ? currentRegion(sheet, sel.r1, sel.c1) : this.usedPart(sheet, sel);
		if (!block || block.r2 <= block.r1) {
			new Notice(single ? "There's nothing around this cell to sort." : "Select more than one row to sort.");
			return null;
		}
		const keyCol = byCol ?? (active && active.col >= block.c1 && active.col <= block.c2 ? active.col : block.c1);
		const styles = this.workbook?.styles ?? [];
		return { block, keyCol, header: (single || guess) && hasHeader(sheet, block, keyCol, (c) => !!styles[c?.style ?? 0]?.bold) };
	}

	/** Excel's Sort window: several levels, and whether the first row is headings. */
	private customSort(sheet: Sheet, sel: Rect): void {
		if (!this.file || this.cantChange() || this.refuseProtected(sheet, "sort", "sort")) return;
		const found = this.sortBlock(sheet, sel, undefined, true);
		if (!found) return;
		const { block, keyCol, header, table } = found;
		const columns = Array.from({ length: block.c2 - block.c1 + 1 }, (_, i) => block.c1 + i).map((col) => ({
			col,
			name: (h: boolean) => {
				const title = (table ? header : h) ? sheet.cells.get(`${indexToCol(col)}${block.r1}`)?.text.trim() : "";
				return title ? `${title} (column ${indexToCol(col)})` : `Column ${indexToCol(col)}`;
			},
		}));
		new SortModal(this.app, columns, header, keyCol, (levels, h) => this.whenFresh(sheet, (s) => void this.sortCells(s, block, false, undefined, { levels, header: table ? header : h }))).open();
	}

	private async sortCells(sheet: Sheet, sel: Rect, descending: boolean, byCol?: number, custom?: { levels: SortLevel[]; header: boolean }): Promise<void> {
		if (!this.file || this.cantChange() || this.refuseProtected(sheet, "sort", "sort")) return;
		const found = custom ? { block: sel, keyCol: custom.levels[0]?.col ?? sel.c1, header: custom.header } : this.sortBlock(sheet, sel, byCol);
		if (!found) return;
		const { block, keyCol } = found;
		const r = { ...block };
		if (found.header) r.r1++;
		if (r.r2 <= r.r1) return;
		const why = cantSort(sheet, r);
		if (why) {
			new Notice(why);
			return;
		}
		const inBlock = (ref: string) => {
			const p = parseA1(ref);
			return !!p && p.row >= r.r1 && p.row <= r.r2 && p.col >= r.c1 && p.col <= r.c2;
		};
		// Hidden rows stay where they are, as in Excel: with a filter on, only the rows it shows are sorted.
		const rows = Array.from({ length: r.r2 - r.r1 + 1 }, (_, i) => r.r1 + i).filter((row) => !sheet.hiddenRows?.has(row));
		const levels = custom?.levels ?? [{ col: keyCol, descending }];
		const order = sortOrderBy(rows.map((row) => levels.map((l) => sheet.cells.get(`${indexToCol(l.col)}${row}`))), levels.map((l) => l.descending));
		if (order.every((from, i) => from === i)) return;
		// Notes, comments and links go with their cells.
		const moves = new Map(order.map((from, i) => [rows[from]!, rows[i]!]));
		const extras = [...(sheet.comments?.keys() ?? []), ...(sheet.hyperlinks?.keys() ?? [])].some(inBlock);
		const also = extras ? (bytes: Uint8Array) => moveRowExtras(bytes, sheet.name, moves, r.c1, r.c2, parseXml, serialize) : undefined;
		const inputs: CellInput[] = [];
		order.forEach((from, i) => {
			const fromRow = rows[from]!, row = rows[i]!;
			if (fromRow === row) return;
			for (let col = r.c1; col <= r.c2; col++) {
				const source = `${indexToCol(col)}${fromRow}`;
				const cell = this.contents(sheet, source);
				if (sheet.cells.get(source)?.formula) cell.input = `=${moveFormula(cell.input.slice(1), row - fromRow, 0)}`;
				inputs.push({ ...cell, ref: `${indexToCol(col)}${row}` });
			}
		});
		await this.saveMany(sheet, inputs, undefined, also);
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
			// Rows a filter hides keep their looks, as in Excel.
			const runs = sheet.filters?.length ? runsOf(rect.r1, rect.r2, (row) => filteredOut(sheet, row)) : [rect];
			await this.plugin.editor.replace(this.file, (before) => formatRows(before, sheet.name, rect, runs, change, parseXml, serialize));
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
		if (!this.file || this.cantChange("comment threads")) return;
		if (this.refuseProtected(sheet, "objects", "change comments")) return;
		this.refocus = true;
		try {
			await this.plugin.saveSettings({ replyAuthor: author });
			await this.plugin.editor.replace(this.file, (before) => replyToThread(before, sheet.name, ref, text, author, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't add the reply: ${(e as Error).message}`);
		}
	}

	/** Starts a threaded comment on a cell, and remembers the name it was signed with. */
	private async startThread(sheet: Sheet, ref: string, text: string, author: string): Promise<void> {
		if (!this.file || this.cantChange("comment threads")) return;
		if (this.refuseProtected(sheet, "objects", "change comments")) return;
		this.refocus = true;
		try {
			await this.plugin.saveSettings({ replyAuthor: author });
			await this.plugin.editor.replace(this.file, (before) => newThread(before, sheet.name, ref, text, author, parseXml, serialize));
		} catch (e) {
			new Notice(`Couldn't add the comment: ${(e as Error).message}`);
		}
	}

	/** Edits, deletes or resolves a cell's threaded comment. */
	private async changeThread(sheet: Sheet, ref: string, change: ThreadChange): Promise<void> {
		if (!this.file || this.cantChange("comment threads")) return;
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
		item("Vertical alignment…", "align-vertical-justify-center", () => this.openPicker(evt, ([["Top", "top"], ["Middle", "center"], ["Bottom", "bottom"]] as const).map(([t, v]) => ({
			title: t, checked: (cur?.valign ?? "bottom") === v, run: () => void this.format(sheet, { valign: v }),
		}))));
		item("Text direction…", "rotate-ccw", () => this.openPicker(evt, ([["Level", 0], ["Angle up (45°)", 45], ["Angle down (-45°)", -45], ["Up (90°)", 90], ["Down (-90°)", -90], ["Stacked", 255]] as const).map(([t, r]) => ({
			title: t, checked: (cur?.rotate ?? 0) === r, run: () => void this.format(sheet, { rotate: r || null }),
		}))));
		item("Increase indent", "arrow-right-to-line", () => void this.format(sheet, { indentBy: 1 }));
		if (cur?.indent) item("Decrease indent", "arrow-left-to-line", () => void this.format(sheet, { indentBy: -1 }));
		menu.addSeparator();
		item("Number format…", "hash", () => {
			const now = cur?.fmt ?? "General";
			const value = sheet.cells.get(this.highlight ?? "")?.value;
			this.openPicker(evt, [
				...NUMBER_FORMATS.map(([t, f]) => ({ title: t, checked: now === f, run: () => void this.format(sheet, { numFmt: f }) })),
				{ title: "Custom…", checked: !NUMBER_FORMATS.some(([, f]) => f === now), run: () => new NumberFormatModal(this.app, now, typeof value === "number" ? value : 1234.5, !!this.workbook?.date1904, (f) => void this.format(sheet, { numFmt: f })).open() },
			]);
		});
		item("More decimals", "plus", () => void this.format(sheet, { numFmt: adjustDecimals(cur?.fmt ?? "General", 1) }));
		item("Fewer decimals", "minus", () => void this.format(sheet, { numFmt: adjustDecimals(cur?.fmt ?? "General", -1) }));
		menu.addSeparator();
		item("Text color…", "baseline", () => this.openPicker(evt, [
			{ title: "Automatic", checked: !cur?.color, run: () => void this.format(sheet, { color: null }) },
			...TEXT_COLORS.map(([t, c]) => ({ title: t, color: c, checked: cur?.color === c, run: () => void this.format(sheet, { color: c }) })),
			{ title: "Custom…", checked: !!cur?.color && !TEXT_COLORS.some(([, c]) => c === cur.color), color: cur?.color && !TEXT_COLORS.some(([, c]) => c === cur.color) ? cur.color : undefined, run: () => new ColorModal(this.app, "Text color", cur?.color ?? "#000000", (c) => void this.format(sheet, { color: c })).open() },
		]));
		item("Fill color…", "paint-bucket", () => this.openPicker(evt, [
			{ title: "No fill", checked: !cur?.fill, run: () => void this.format(sheet, { fill: null }) },
			...FILL_COLORS.map(([t, c]) => ({ title: t, color: c, checked: cur?.fill === c, run: () => void this.format(sheet, { fill: c }) })),
			{ title: "Custom…", checked: !!cur?.fill && !FILL_COLORS.some(([, c]) => c === cur.fill), color: cur?.fill && !FILL_COLORS.some(([, c]) => c === cur.fill) ? cur.fill : undefined, run: () => new ColorModal(this.app, "Fill color", cur?.fill ?? "#ffff00", (c) => void this.format(sheet, { fill: c })).open() },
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
		const grip = ownDrag(th.createDiv({ cls: "ingot-col-grip", attr: { "aria-label": `Resize column ${indexToCol(c)}` } }));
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
				width = Math.max(zoomed(16, this.zoom), Math.round(start + e.clientX - startX));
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
				if (Math.abs(width - start) >= 2) void this.resizeColumns(sheet, c, Math.round(width / this.zoom));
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
		const grip = ownDrag(th.createDiv({ cls: "ingot-row-grip", attr: { "aria-label": `Resize row ${r}` } }));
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
				setRowHeight(tr, height / this.zoom, this.zoom);
				this.layoutMergesSoon();
			};
			const end = () => {
				grip.removeEventListener("pointermove", move);
				grip.removeEventListener("pointerup", end);
				grip.removeEventListener("pointercancel", end);
				grip.removeClass("is-dragging");
				this.pinFrozen();
				if (Math.abs(height - start) >= 2) void this.resizeRows(sheet, r, Math.round(height / this.zoom));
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
		if (this.csvOnly(this.file, (l) => rows.forEach((x) => (px === null ? l.heights.delete(x) : l.heights.set(x, px))))) {
			if (px === null) for (const x of rows) sheet.heights?.delete(x);
			return;
		}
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
		if (this.csvOnly(this.file, (l) => cols.forEach((x) => l.widths.set(x, px)))) return;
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
			sheet: () => this.sheetIndex,
			// Formulas are searched as they're shown to edit (=SUMME in German), which is what Replace changes.
			formulas: () => {
				const loc = this.inputLocale(), names = this.nameWords();
				return isPlain(loc) ? undefined : (f: string) => localInput(`=${fromFileFormula(f)}`, loc, names);
			},
			replace: (index: number, refs: string[], query: string, replacement: string, options: FindOptions) => {
				const shown = this.workbook?.sheets[index];
				if (shown) this.whenFresh(shown, (sheet) => {
					if (!this.file) return;
					const inputs: CellInput[] = [], held = heldCells(sheet, !isOdsFile(this.file));
					let skipped = 0;
					for (const ref of refs) {
						const cell = sheet.cells.get(ref);
						if (inPicture(cell)) continue;
						if (held(ref)) {
							skipped++;
							continue;
						}
						// Text stays text, even when what's left of it looks like a number.
						const text = typeof cell?.value === "string" && !cell.formula ? cell.value : null;
						const before = text ?? this.shownForEdit(cell);
						const after = replaceAll(before, query, replacement, options);
						// Text in several looks keeps them, each replacement taking the look where its match began.
						const rich = text !== null && cell?.rich?.length ? replaceRuns(cell.rich, query, replacement, options) : undefined;
						if (after !== before) inputs.push({ ref, input: this.fromShown(sheet, ref, after), ...(text !== null ? { value: after } : {}), ...(rich && rich.map((r) => r.text).join("") === after ? { rich } : {}) });
					}
					const left = skipped ? `${skipped === 1 ? "1 cell" : `${skipped} cells`} of an array formula or data table can't be changed here.` : "";
					if (!inputs.length) {
						new Notice(left || "Nothing to replace: the matches are in what the cells show, not what was typed.");
						return;
					}
					if (this.cantChange() || this.refuseLocked(sheet, inputs.map((i) => i.ref))) return;
					const file = this.file, wb = this.workbook!, editor = this.plugin.editor;
					// A table's headings first: formulas are read by the names they have then.
					const heads = inputs.filter((i) => isHeading(wb, sheet.name, i.ref)), others = inputs.filter((i) => !heads.includes(i));
					const save = async () => {
						if (!heads.length || !others.length) return editor.editMany(file, sheet.name, inputs);
						await editor.editMany(file, sheet.name, heads);
						const step = editor.lastStep(file.path);
						await editor.editMany(file, sheet.name, others);
						editor.joinSteps(file.path, step);
					};
					void save().then(() => new Notice(`Replaced ${inputs.length} ${inputs.length === 1 ? "cell" : "cells"}.${left && ` ${left}`}`), (e: Error) => new Notice(`Couldn't replace: ${e.message}`));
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
	onPaneMenu(menu: Menu, source: string): void {
		super.onPaneMenu(menu, source);
		if (this.workbook && !Platform.isMobileApp) menu.addItem((i) => i.setTitle("Print…").setIcon("printer").setSection("action").onClick(() => this.printSheet()));
	}

	/** File › Print: the selection (when it's more than one cell), else the sheet's print area, else what it uses, as a
	 *  table with the cells' formats, in the system's print window (which also saves a PDF). A chart
	 *  sheet prints its chart. */
	printSheet(): void {
		const sheet = this.currentSheet();
		if (!this.workbook) return;
		// The phone and tablet apps have no print window to hand the page to.
		if (Platform.isMobileApp) {
			new Notice("Printing works in Obsidian on a computer.");
			return;
		}
		if (this.chartSheet) {
			this.printChartSheet(this.chartSheet);
			return;
		}
		if (!sheet) return;
		const setup = sheet.page ?? {};
		const parts = (list: string | undefined) => (list ?? "").replace(/^=/, "").match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? [];
		const rangeOf = (part: string): Rect | null => {
			const t = parseTarget(part);
			const whole = part.replace(/^.*!/, "").replace(/\$/g, "").match(/^(?:([A-Z]+):([A-Z]+)|(\d+):(\d+))$/i);
			if (t?.start) return { r1: t.start.row, c1: t.start.col, r2: t.end?.row ?? t.start.row, c2: t.end?.col ?? t.start.col };
			if (whole?.[1]) return { r1: 1, r2: sheet.rows, c1: colToIndex(whole[1].toUpperCase()), c2: colToIndex(whole[2]!.toUpperCase()) };
			if (whole?.[3]) return { r1: Number(whole[3]), r2: Number(whole[4]), c1: 1, c2: sheet.cols };
			return null;
		};
		const fromOf = (chart: Shown["chart"]) => chart.from ?? (chart.anchor ? (() => {
			const at = parseA1(chart.anchor.split(":")[0]!);
			return at ? { col: at.col, row: at.row, x: 0, y: 0 } : null;
		})() : null);
		const width = (c: number) => sheet.widths?.get(c) ?? sheet.defaultWidth ?? 64;
		const sel = this.selection();
		const picked = sel && (sel.r1 !== sel.r2 || sel.c1 !== sel.c2) ? this.usedPart(sheet, sel) : null;
		// The selection, or each range of the print area, each on pages of its own as Excel prints them.
		let whole = false;
		let areas: Rect[] = picked ? [picked] : parts(sheet.printArea).map((p) => rangeOf(p.trim())).filter((a): a is Rect => !!a);
		if (!areas.length) {
			// The used range, from its first cell out to the charts and pictures too, as Excel prints it.
			let area = { r1: Infinity, c1: Infinity, r2: 1, c2: 1 };
			for (const ref of sheet.cells.keys()) {
				const at = parseA1(ref);
				if (at) area = { r1: Math.min(area.r1, at.row), c1: Math.min(area.c1, at.col), r2: Math.max(area.r2, at.row), c2: Math.max(area.c2, at.col) };
			}
			for (const { chart } of this.chartsShown) {
				const from = fromOf(chart);
				if (!from) continue;
				let c = from.col, w = width(c) - from.x;
				while (w < chart.width && c < from.col + 200) w += width(++c);
				let r = from.row, h = (sheet.heights?.get(r) ?? 20) - from.y;
				while (h < chart.height && r < from.row + 500) {
					r++;
					h += sheet.hiddenRows?.has(r) ? 0 : sheet.heights?.get(r) ?? 20;
				}
				area = { r1: Math.min(area.r1, from.row), c1: Math.min(area.c1, from.col), r2: Math.max(area.r2, r), c2: Math.max(area.c2, c) };
			}
			if (!Number.isFinite(area.r1)) {
				new Notice("There's nothing on this sheet to print.");
				return;
			}
			areas = [area];
			whole = true;
		}
		// Whole rows or columns end where the sheet's cells do; a set range prints whole, blank cells too, as in Excel.
		areas = areas.map((area) => ({ ...area, r2: Math.max(area.r1, Math.min(area.r2, MAX_ROW)), c2: Math.max(area.c1, Math.min(area.c2, area.c2 - area.c1 > 1000 ? area.c1 + 1000 : area.c2)) }));
		// Rows and columns printed on every page (Print Titles): at the top and left of each page past where they are.
		const titles: number[] = [], titleCols: number[] = [];
		for (const part of parts(sheet.printTitles)) {
			const rows = /\$?(\d+):\$?(\d+)$/.exec(part.trim()), cs = /\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/i.exec(part.trim());
			if (rows) for (let r = Number(rows[1]); r <= Number(rows[2]) && titles.length < 50; r++) if (!sheet.hiddenRows?.has(r)) titles.push(r);
			if (cs) for (let c = colToIndex(cs[1]!.toUpperCase()); c <= colToIndex(cs[2]!.toUpperCase()) && titleCols.length < 50; c++) if (!sheet.hiddenCols?.has(c)) titleCols.push(c);
		}
		const MAX = 100000;
		let budget = MAX, cut = false;
		const blocks: { rows: number[]; cols: number[] }[] = [];
		for (const area of areas) {
			const cols: number[] = [];
			for (let c = area.c1; c <= area.c2; c++) if (!sheet.hiddenCols?.has(c)) cols.push(c);
			const per = Math.max(1, cols.length);
			const rows: number[] = [];
			for (let r = area.r1; r <= area.r2; r++) {
				if (sheet.hiddenRows?.has(r)) continue;
				if (budget < per) {
					cut = true;
					break;
				}
				rows.push(r);
				budget -= per;
			}
			blocks.push({ rows, cols });
			if (cut) break;
		}
		if (cut) new Notice("Printing the first 100,000 cells. Select fewer cells to print another part.");
		if (!blocks.some((b) => b.rows.length && b.cols.length)) {
			new Notice("There's nothing to print: its rows or columns are all hidden.");
			return;
		}

		// Made in a document of its own, without the app's theme (a dark theme's colours aren't printed), then copied to
		// the frame that's printed.
		const page = activeDocument.implementation.createHTMLDocument("print");
		const HEAD_W = setup.headings ? 40 : 0;
		const baseSize = this.workbook.styles?.[0]?.baseSize ?? 11;
		const baseFont = this.workbook.styles?.[0]?.baseFont?.replace(/["\\{}<>;]/g, "");
		// How wide each cell's text is, once it's been laid out to measure the rows.
		const wide = new Map<string, number>();
		let narrower = 1;
		// Where each column starts across the sheet, hidden ones taking no room.
		const starts = [0, 0];
		const shownWidth = (c: number) => (sheet.hiddenCols?.has(c) ? 0 : width(c));
		const leftOf = (c: number): number => {
			while (starts.length <= c) starts.push(starts.at(-1)! + shownWidth(starts.length - 1));
			return starts[c]!;
		};
		// The last column that can hold anything, and the last that shows: every column past the data may be hidden.
		const lastUsed = Math.max(sheet.cols, ...(sheet.merges ?? []).slice(0, 10000).map((m) => m.c2));
		let lastShown = MAX_COL;
		while (lastShown > lastUsed && sheet.hiddenCols?.has(lastShown)) lastShown--;
		/** Room for text in the empty cells beside one, up to the next cell that holds something, or `enough`. */
		const empties = (r: number, c: number, step: 1 | -1, enough: number): number => {
			let room = 4; // the cell's own padding
			for (let k = c + step; k > 0 && k <= lastShown && room < Math.min(8000, enough); k += step) {
				const ref = `${indexToCol(k)}${r}`, cell = sheet.cells.get(ref);
				if ((cell && (cell.value !== null || cell.formula)) || mergeOf(sheet, ref)) break;
				room += shownWidth(k);
			}
			return room;
		};
		/** The texts that may run over the cells beside them, and, once measured, where each does (`from` to `to` across the sheet, the text starting `start` from there), by row. */
		interface Spilling { cell: Cell; r: number; c: number; own: CellStyle | undefined; look: CondLook | undefined; from: number; to: number; start: number }
		const texts = new Map<string, Spilling>(), spilling = new Map<number, Spilling[]>(), smaller = new Map<string, number>();
		const indentOf = (own: CellStyle | undefined) => (own?.indent && own.align !== "center" ? own.indent * 9 : 0);
		const startPad = (own: CellStyle | undefined) => 4 + (own?.align === "right" ? 0 : indentOf(own));
		const findSpills = () => {
			for (const [ref, t] of texts) {
				const room = width(t.c) - 8 - indentOf(t.own), need = wide.get(ref) ?? 0;
				// In the last column in use, text that would have fitted in the workbook's own font is made smaller rather than given a column more.
				if (whole && t.c === areas[0]!.c2 && need > room && need * narrower <= room) {
					smaller.set(ref, room / need);
					continue;
				}
				const over = spill(need, room, t.own?.align, empties(t.r, t.c, -1, need), empties(t.r, t.c, 1, need));
				if (!over) continue;
				const at = leftOf(t.c) + startPad(t.own);
				spilling.set(t.r, [...(spilling.get(t.r) ?? []), { ...t, from: at - over.left, to: at + room + over.right, start: over.start }]);
			}
		};
		/** Draws the part of a text that runs over other cells which falls on this page, in the first cell it reaches there. */
		const drawSpill = (td: HTMLElement, s: Spilling, part: { x: number; width: number; skip: number }, own: CellStyle | undefined, home: boolean) => {
			const box = createDiv({ cls: "ingot-print-spill" }), text = box.createSpan();
			if (home) while (td.firstChild) text.appendChild(td.firstChild);
			else {
				// Carried on from another page: in its own cell's look, not this one's.
				const from = createEl("td");
				paintStyle(from, withLook(s.own, s.look));
				if (s.cell.rich) paintRuns(from, s.cell.rich, s.own, s.own?.size ?? s.own?.baseSize ?? baseSize);
				else from.setText(s.cell.text);
				while (from.firstChild) text.appendChild(from.firstChild);
				const { fontWeight, fontStyle, textDecoration, color, fontSize, fontFamily, verticalAlign } = from.style;
				box.setCssStyles({ fontWeight, fontStyle, textDecoration, color, fontSize, fontFamily });
				td.setCssStyles({ fontSize: "", verticalAlign });
			}
			box.setCssStyles({ width: `${part.width}px`, marginLeft: `${part.x - startPad(own)}px` });
			text.setCssStyles({ marginLeft: `${s.start - part.skip}px` });
			td.appendChild(box);
			td.addClass("is-spilling");
		};
		/** Fits a cell's contents once measured: Shrink to fit makes them smaller, and a number that's too wide prints as ####. */
		const fitText = (td: HTMLElement, cell: Cell, c: number, cols: number[], own: CellStyle | undefined, merge: Merge | undefined, general: boolean) => {
			const need = wide.get(td.dataset.ref!);
			if (need === undefined || own?.rotate) return;
			const across = merge ? cols.filter((k) => k >= merge.c1 && k <= merge.c2) : [c];
			const room = across.reduce((sum, k) => sum + width(k), 0) - indentOf(own);
			const resize = (size: number) => td.setCssStyles({ fontSize: `${Math.floor(size * (own?.size ? own.size / own.baseSize : 1) * 1000) / 1000}em` });
			const size = smaller.get(td.dataset.ref!);
			if (size) resize(size);
			if (own?.shrink) {
				const space = room - (td.hasClass("ingot-print-whole") ? 4 : 8);
				if (need > space) resize(Math.max(0.05, space / need));
				return;
			}
			if (td.hasClass("ingot-print-whole")) {
				// Its padding on one side can go, as Excel leaves less.
				const text = td.textContent ?? "";
				const fit = fitNumber(text, need, room - 4, typeof cell.value === "number" ? cell.value : undefined, general, narrower);
				if (fit.text !== text) td.setText(fit.text);
				if (fit.size) resize(fit.size);
			}
		};
		const fill = (section: HTMLElement, list: number[], cols: number[]) => {
			const shown = (r: number, c: number) => list.includes(r) && cols.includes(c);
			const last = list.at(-1) ?? 0;
			for (const r of list) {
				const tr = section.createEl("tr");
				tr.dataset.row = String(r);
				// A row with nothing in it is as tall as a line of the workbook's font, as in Excel.
				tr.setCssStyles({ height: `${sheet.heights?.get(r) ?? Math.round((baseSize * 20) / 11)}px` });
				if (setup.headings) tr.createEl("th", { cls: "ingot-print-head", text: String(r) });
				const parts = new Map((spilling.get(r) ?? []).flatMap((s) => pieces(s.from, s.to, s.c, cols, leftOf, shownWidth).map((part) => [part.col, { s, part }] as const)));
				for (const c of cols) {
					const ref = `${indexToCol(c)}${r}`;
					const merge = mergeOf(sheet, ref);
					if (merge && merge.anchor !== ref && shown(merge.r1, merge.c1)) continue;
					const td = tr.createEl("td");
					if (merge && merge.anchor === ref) {
						const span = (lo: number, hi: number, of: number[]) => of.filter((k) => k >= lo && k <= hi).length;
						td.rowSpan = Math.max(1, span(merge.r1, Math.min(merge.r2, last), list));
						td.colSpan = Math.max(1, span(merge.c1, merge.c2, cols));
					}
					const cell = sheet.cells.get(ref);
					const look = this.condLook(sheet, ref);
					const own = this.styleOf(sheet, ref, cell);
					paintStyle(td, withLook(own, look));
					if (look?.bar) {
						td.addClass("ingot-cf-bar");
						td.setCssProps({ "--ingot-bar": look.bar.color, "--ingot-bar-to": `${Math.round(look.bar.to * 100)}%` });
					}
					const over = parts.get(c);
					// Only empty cells are run over, though they may have a format of their own.
					if (over && over.s.c !== c) {
						drawSpill(td, over.s, over.part, own, false);
						continue;
					}
					if (!cell) continue;
					if (cell.value === null && cell.formula) td.setText(`=${cell.formula}`);
					else if (cell.rich) paintRuns(td, cell.rich, own, own?.size ?? own?.baseSize ?? baseSize);
					else td.setText(cell.text);
					if (typeof cell.value === "number") td.addClass("ingot-num");
					if (look?.fmt && typeof cell.value === "number" && !look.hideValue) td.setText(formatNumber(cell.value, look.fmt, this.workbook!.date1904));
					if (look?.hideValue || (sheet.hides?.zeros && cell.value === 0)) td.empty();
					if (look?.icon) td.prepend(createSpan({ cls: "ingot-cf-icon", text: look.icon.glyph, attr: { style: `color: ${look.icon.color}` } }));
					turnText(td, own?.rotate);
					td.dataset.ref = ref;
					if (typeof cell.value === "number" || typeof cell.value === "boolean" || cell.error) td.addClass("ingot-print-whole");
					if (look?.icon) continue;
					fitText(td, cell, c, cols, own, merge, !look?.fmt && (own?.fmt ?? "General") === "General");
					if (over?.s.c === c) drawSpill(td, over.s, over.part, own, true);
					else if (!merge && !own?.wrap && !own?.shrink && !own?.rotate && td.textContent && !td.hasClass("ingot-print-whole")) texts.set(ref, { cell, r, c, own, look, from: 0, to: 0, start: 0 });
				}
			}
		};
		const tableWidth = (cols: number[]) => HEAD_W + cols.reduce((sum, c) => sum + width(c), 0);
		const tableOf = (parent: HTMLElement, head: number[], rows: number[], cols: number[]): HTMLElement => {
			const wrap = parent.createDiv({ cls: "ingot-print-wrap" });
			if (setup.centerH) wrap.addClass("is-centered");
			const table = wrap.createEl("table", { cls: "ingot-print" });
			table.toggleClass("has-grid", !!setup.gridLines);
			const colgroup = table.createEl("colgroup");
			if (setup.headings) colgroup.createEl("col").setCssStyles({ width: `${HEAD_W}px` });
			for (const c of cols) colgroup.createEl("col").setCssStyles({ width: `${width(c)}px` });
			const thead = table.createEl("thead");
			if (setup.headings) {
				const tr = thead.createEl("tr", { cls: "ingot-print-headings" });
				tr.createEl("th", { cls: "ingot-print-head" });
				for (const c of cols) tr.createEl("th", { cls: "ingot-print-head", text: indexToCol(c) });
			}
			fill(thead, head, cols);
			fill(table.createEl("tbody"), rows, cols);
			// A set width keeps the columns at the file's widths (a fixed table without one fits its text), so charts
			// and pictures land on their cells.
			table.setCssStyles({ width: `${tableWidth(cols)}px` });
			return wrap;
		};

		// The paper in inches, and the room inside its margins in pixels.
		const [paperW, paperH] = paperSize(setup.paper, setup.landscape);
		const m = setup.margins ?? USUAL_MARGINS;
		const printable = (paperW - m.left - m.right) * 96;
		const printableTall = (paperH - m.top - m.bottom) * 96;

		const frame = this.printFrame(sheet.name, paperW, paperH);
		const doc = frame?.contentDocument;
		if (!frame || !doc) return;
		// The workbook's usual font and size, which its column widths are for.
		doc.body.style.fontSize = `${baseSize}pt`;
		if (baseFont) doc.body.style.fontFamily = `"${baseFont}", Calibri, Carlito, Arial, sans-serif`;

		// Each part's rows measured once with all its columns, so every page of them breaks at the same rows.
		const measure = page.body.createDiv();
		for (const b of blocks) tableOf(measure, [], [...new Set([...titles, ...b.rows])].sort((x, y) => x - y), [...new Set([...titleCols, ...b.cols])].sort((x, y) => x - y));
		const measured = doc.importNode(measure, true);
		const digits = createSpan({ text: "0000000000" });
		doc.body.append(measured, digits);
		// Excel's usual fonts have digits about half as wide as they're tall (Calibri's 0.507); one standing in for them may not.
		narrower = Math.min(1, (0.507 * 10 * baseSize * 96) / 72 / Math.max(1, digits.getBoundingClientRect().width));
		digits.remove();
		const range = doc.createRange();
		for (const td of Array.from(measured.querySelectorAll<HTMLElement>("td[data-ref]"))) {
			range.selectNodeContents(td);
			wide.set(td.dataset.ref!, range.getBoundingClientRect().width);
		}
		const heights = new Map<number, number>();
		let headingsH = 0;
		for (const wrap of Array.from(measured.children)) {
			for (const tr of Array.from(wrap.querySelectorAll<HTMLElement>("tbody > tr"))) heights.set(Number(tr.dataset.row), Math.max(heights.get(Number(tr.dataset.row)) ?? 0, tr.getBoundingClientRect().height));
			headingsH = Math.max(headingsH, wrap.querySelector<HTMLElement>("tr.ingot-print-headings")?.getBoundingClientRect().height ?? 0);
		}
		measured.remove();
		findSpills();
		if (whole) {
			// Text that runs past the last column in use prints too, over the empty columns after it, as in Excel.
			const { cols, rows } = blocks[0]!, end = [...spilling.values()].flat().reduce((most, s) => Math.max(most, s.to), 0);
			for (let c = areas[0]!.c2 + 1; c <= lastShown && leftOf(c) < end && (cols.length + 1) * rows.length <= MAX * 4; c++) if (!sheet.hiddenCols?.has(c)) cols.push(c);
		}
		const height = (r: number) => heights.get(r) ?? 20;

		// Pages: each part split at its manual page breaks (which fitting to pages ignores, as in Excel), then where the
		// paper runs out, down then across unless the sheet says across then down. Title rows (and columns) print at the
		// top (and left) of each page past where they are.
		const fitting = setup.fitWidth !== undefined || setup.fitHeight !== undefined;
		const split = (list: number[], breaks: number[] | undefined, room: (first: number) => number, size: (k: number) => number): number[][] => {
			const out: number[][] = [];
			let prev = -1, used = 0;
			for (const k of list) {
				const manual = !fitting && !!breaks?.some((b) => b >= prev && b < k);
				if (!out.length || manual || used + size(k) > room(out.at(-1)![0]!)) {
					out.push([]);
					used = 0;
				}
				out.at(-1)!.push(k);
				used += size(k);
				prev = k;
			}
			return out.length ? out : [[]];
		};
		// The width (or height) of the title columns (or rows) a page starting at a column (or row) repeats.
		const memo = (f: (first: number) => number) => {
			const seen = new Map<number, number>();
			return (first: number) => seen.get(first) ?? seen.set(first, f(first)).get(first)!;
		};
		const titleW = memo((first) => titleCols.filter((c) => c < first).reduce((s, c) => s + width(c), 0));
		const titleH = memo((first) => titles.filter((r) => r < first).reduce((s, r) => s + height(r), 0));
		const paginate = (zoom: number) => {
			const out: { head: number[]; rows: number[]; cols: number[]; across: number; down: number }[] = [];
			for (const b of blocks) {
				if (!b.rows.length || !b.cols.length) continue;
				const colSets = split(b.cols, setup.colBreaks, (first) => printable / zoom - HEAD_W - titleW(first), width);
				const rowSets = split(b.rows, setup.rowBreaks, (first) => printableTall / zoom - headingsH - titleH(first), height);
				const one = (rs: number[], cs: number[]) => ({
					head: titles.filter((r) => r < (rs[0] ?? Infinity)),
					rows: rs,
					cols: [...titleCols.filter((c) => c < (cs[0] ?? Infinity)), ...cs],
					across: colSets.length,
					down: rowSets.length,
				});
				// Columns printed only for text running over them: a page of them that no text reaches is left out, as in Excel.
				const blank = (rs: number[], cs: number[]) => whole && cs[0]! > areas[0]!.c2 && !rs.some((r) => spilling.get(r)?.some((s) => pieces(s.from, s.to, s.c, cs, leftOf, shownWidth).length));
				const order = setup.overThenDown ? rowSets.flatMap((r) => colSets.map((c) => [r, c] as const)) : colSets.flatMap((c) => rowSets.map((r) => [r, c] as const));
				for (const [r, c] of order) if (!blank(r, c)) out.push(one(r, c));
			}
			return out;
		};
		// The size it prints at: the sheet's scale, or as big as fits in the pages wide and tall it fits to.
		const widest = Math.max(1, ...blocks.map((b) => tableWidth(b.cols) + titleW(b.cols[0] ?? 1)));
		let zoom = fitting ? 1 : (setup.scale ?? 100) / 100;
		if (setup.fitWidth) zoom = Math.min(zoom, (printable * setup.fitWidth) / widest);
		if (setup.fitHeight) {
			const tallest = Math.max(1, ...blocks.map((b) => headingsH + titleH(b.rows[0] ?? 1) + b.rows.reduce((s, r) => s + height(r), 0)));
			zoom = Math.min(zoom, (printableTall * setup.fitHeight) / tallest);
		}
		// Excel fits down to 10% at the smallest, and prints more pages past that.
		if (fitting) zoom = Math.max(0.1, zoom);
		let printed = paginate(zoom);
		// Whole rows and columns go on a page, so a little smaller may still be needed.
		for (let tries = 0; fitting && zoom > 0.1 && tries < 60 && printed.some((p) => (!!setup.fitWidth && p.across > setup.fitWidth) || (!!setup.fitHeight && p.down > setup.fitHeight)); tries++) {
			zoom = Math.max(0.1, zoom * 0.97);
			printed = paginate(zoom);
		}

		// The pages: each the paper's size, its cells inside the margins, its header and footer in them.
		const bands = this.printBands(setup, sheet.name, baseSize, zoom);
		const holder = page.body.createDiv({ cls: "ingot-print-pages" });
		const total = printed.length;
		const firstNumber = setup.firstNumber ?? 1;
		printed.forEach(({ head, rows, cols }, i) => {
			const sheetEl = holder.createDiv({ cls: "ingot-print-page" });
			sheetEl.setCssStyles({ width: `${paperW}in`, height: `${Math.round((paperH - 0.02) * 100) / 100}in` });
			const area = sheetEl.createDiv({ cls: "ingot-print-area" });
			area.setCssStyles({ top: `${m.top}in`, left: `${m.left}in`, right: `${m.right}in`, bottom: `${m.bottom}in` });
			if (setup.centerV) area.addClass("is-middle");
			const wrap = tableOf(area, head, rows, cols);
			if (zoom < 0.999 || zoom > 1.001) wrap.style.setProperty("zoom", String(Math.round(zoom * 1000) / 1000));
			bands.draw(sheetEl, i + 1, firstNumber + i, total);
		});
		// Nodes in the frame's document are of its own window, without Obsidian's helpers: they're made here and copied over.
		const copy = doc.importNode(holder, true);
		doc.body.appendChild(copy);
		const wraps = Array.from(copy.querySelectorAll<HTMLElement>(".ingot-print-wrap"));

		// Charts and pictures over the cells, where they sit on the sheet, on every page they reach: each shows its part.
		/** Where columns or rows start on the sheet, counted from the first, by their size there. */
		const along = (hidden: { has(n: number): boolean } | undefined, size: (n: number) => number) => {
			const starts = [0, 0];
			return (n: number) => {
				while (starts.length <= n) starts.push(starts.at(-1)! + (hidden?.has(starts.length - 1) ? 0 : size(starts.length - 1)));
				return starts[n]!;
			};
		};
		const leftAt = along(sheet.hiddenCols, width), topAt = along(sheet.hiddenRows, (r) => heights.get(r) ?? sheet.heights?.get(r) ?? 20);
		const waits: Promise<unknown>[] = [];
		for (const img of Array.from(copy.querySelectorAll("img"))) waits.push(img.decode().catch(() => undefined));
		for (const shown of this.chartsShown) {
			const { chart } = shown;
			const from = fromOf(chart);
			if (!from) continue;
			const x = leftAt(from.col) + (sheet.hiddenCols?.has(from.col) ? 0 : Math.min(from.x, width(from.col))), y = topAt(from.row) + (sheet.hiddenRows?.has(from.row) ? 0 : Math.min(from.y, height(from.row)));
			const box = createDiv({ cls: "ingot-print-object" });
			const svg = shown.el.querySelector("svg"), img = shown.el.querySelector("img"), canvas = shown.el.querySelector("canvas");
			if (img) {
				const { left, top, width, height, transform } = img.style;
				box.createEl("img", { cls: img.hasClass("is-turned") ? "is-turned" : "", attr: { src: img.src } }).setCssStyles({ left, top, width, height, transform });
			}
			else if (svg) box.appendChild(page.importNode(svg, true));
			else if (canvas) box.createEl("img", { attr: { src: canvas.toDataURL() } });
			else continue;
			for (const [n, p] of printed.entries()) {
				// The title rows and columns a page repeats show what's over them, as the rest of it does.
				const own = p.cols.filter((c) => !titleCols.includes(c) || c >= (p.cols.find((k) => !titleCols.includes(k)) ?? c));
				for (const [rs, isHead] of [[p.head, true], [p.rows, false]] as const) for (const cs of own.length === p.cols.length ? [p.cols] : [p.cols.filter((c) => !own.includes(c)), own]) {
					const r1 = rs[0], c1 = cs[0], wrap = wraps[n];
					if (r1 === undefined || c1 === undefined || !wrap) continue;
					const l = leftAt(c1), t = topAt(r1), r = leftAt(cs.at(-1)! + 1), b = topAt(rs.at(-1)! + 1);
					if (x >= r || y >= b || x + Math.max(1, chart.width) <= l || y + Math.max(1, chart.height) <= t) continue;
					const first = wrap.querySelector<HTMLElement>(`${isHead ? "thead " : ""}tr[data-row="${r1}"]`), last = wrap.querySelector<HTMLElement>(`tr[data-row="${rs.at(-1)!}"]`);
					if (!first || !last) continue;
					const left = HEAD_W + p.cols.slice(0, p.cols.indexOf(c1)).reduce((sum, c) => sum + width(c), 0);
					// On the last page it reaches in a direction it may run on over empty paper, as over empty cells.
					const more = (at: readonly number[], k: "rows" | "cols") => printed.some((q) => q[k].some((v) => v > at.at(-1)!));
					const w = more(cs, "cols") ? r - l : Infinity, h = isHead || more(rs, "rows") ? last.offsetTop + last.offsetHeight - first.offsetTop : Infinity;
					const at = { x: x - l, y: y - t };
					const part = box.cloneNode(true) as HTMLElement;
					part.setCssStyles({
						left: `${left + at.x}px`, top: `${first.offsetTop + at.y}px`, width: `${chart.width}px`, height: `${chart.height}px`,
						...(at.x < 0 || at.y < 0 || at.x + chart.width > w || at.y + chart.height > h ? { clipPath: `inset(${[Math.max(0, -at.y), Math.max(0, at.x + chart.width - w), Math.max(0, at.y + chart.height - h), Math.max(0, -at.x)].map((v) => `${v}px`).join(" ")})` } : {}),
					});
					const pic = wrap.appendChild(doc.importNode(part, true)).querySelector("img");
					if (pic) waits.push(pic.decode().catch(() => undefined));
				}
			}
		}
		this.printOut(frame, waits, bands.urls);
	}

	/** A sheet's headers and footers, drawn on a page by its place, its number and how many there are. `urls`: the pictures' addresses, to let go of. */
	private printBands(setup: PageSetup, sheetName: string, baseSize: number, zoom: number): { urls: string[]; draw(sheetEl: HTMLElement, place: number, number: number, total: number): void } {
		const now = new Date();
		const names = {
			sheet: sheetName,
			file: this.file?.name ?? "",
			folder: this.file?.parent && !this.file.parent.isRoot() ? `${this.file.parent.path}/` : "",
			date: now.toLocaleDateString(),
			time: now.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }),
		};
		const hf = setup.headerFooter, m = setup.margins ?? USUAL_MARGINS;
		// Excel makes headers and footers smaller or larger with the sheet unless they're set to keep their size.
		const hfScale = hf?.fixedSize ? 1 : zoom;
		const urls: string[] = [];
		const pictures = new Map<string, string>();
		for (const [key, pic] of Object.entries(hf?.pictures ?? {})) {
			const url = URL.createObjectURL(new Blob([pic.data as BlobPart], { type: pic.type }));
			urls.push(url);
			pictures.set(key, url);
		}
		return { urls, draw: (sheetEl, place, number, total) => {
			if (!hf) return;
			const which = headerFor(hf, place, number);
			for (const [code, edge] of [[which.header, "H"], [which.footer, "F"]] as const) {
				if (!code) continue;
				const band = sheetEl.createDiv({ cls: `ingot-print-hf ${edge === "H" ? "is-header" : "is-footer"}` });
				band.setCssStyles(edge === "H" ? { top: `${hf.header}in`, left: `${m.left}in`, right: `${m.right}in` } : { bottom: `${hf.footer}in`, left: `${m.left}in`, right: `${m.right}in` });
				const sections = headerParts(code, names);
				for (const k of ["left", "center", "right"] as const) {
					const part = sections[k];
					if (!part) continue;
					const el = band.createDiv({ cls: `ingot-print-hf-${k}` });
					for (const run of partRuns(part, number, total)) {
						const s = run.style;
						const look = {
							fontSize: `${Math.round((s.size ?? baseSize) * hfScale * 100) / 100}pt`,
							fontWeight: s.bold ? "bold" : "normal",
							fontStyle: s.italic ? "italic" : "normal",
							textDecoration: [s.underline ? "underline" : "", s.strike ? "line-through" : ""].filter(Boolean).join(" ") || "none",
							...(s.font ? { fontFamily: `"${s.font.replace(/"/g, "")}", Calibri, Carlito, Arial, sans-serif` } : {}),
							...(s.color ? { color: s.color } : {}),
						};
						if ("text" in run) {
							el.createSpan({ text: run.text }).setCssStyles(look);
							continue;
						}
						const key = `${k[0]!.toUpperCase()}${edge}${which.suffix}`;
						const pic = hf.pictures?.[key], src = pictures.get(key);
						if (pic && src) el.createEl("img", { attr: { src }, cls: "ingot-print-hf-picture" }).setCssStyles({ width: `${Math.round((pic.width || 96) * hfScale)}px`, height: `${Math.round((pic.height || 48) * hfScale)}px` });
					}
				}
			}
		} };
	}

	/** A hidden frame to print from, with the print styles, for paper this size in inches. */
	private printFrame(name: string, paperW: number, paperH: number): HTMLIFrameElement | null {
		// One print at a time: one left from before goes first.
		this.printCleanup?.();
		const frame = activeDocument.body.createEl("iframe", { cls: "ingot-print-frame" });
		const doc = frame.contentDocument;
		if (!doc || !frame.contentWindow) {
			frame.remove();
			return null;
		}
		doc.title = `${this.file?.basename ?? "Sheet"} - ${name}`;
		// The pages are laid out here, margins, headers and footers and all, so the paper has none of its own.
		doc.head.appendChild(createEl("style", { text: `${PRINT_CSS}@page { size: ${paperW}in ${paperH}in; margin: 0; }` }));
		return frame;
	}

	/** Prints a frame once its pictures (`waits`) are ready, then clears it and their addresses (`urls`) away. */
	private printOut(frame: HTMLIFrameElement, waits: Promise<unknown>[], urls: string[] = []): void {
		const win = frame.contentWindow!;
		// The frame and the pictures' addresses go once it's printed, when the next print starts, or after a minute.
		const cleanup = () => {
			frame.remove();
			for (const url of urls) URL.revokeObjectURL(url);
			if (this.printCleanup === cleanup) this.printCleanup = undefined;
		};
		this.printCleanup = cleanup;
		win.addEventListener("afterprint", () => window.setTimeout(cleanup, 1000), { once: true });
		const go = () => {
			win.focus();
			win.print();
		};
		if (waits.length) void Promise.all(waits).then(go);
		else go();
		window.setTimeout(() => { if (frame.isConnected) cleanup(); }, 60000);
	}

	/** Prints a chart sheet: its chart filling a page by the sheet's page setup, on its side unless that says otherwise, as in Excel. */
	private printChartSheet(name: string): void {
		const shown = this.chartsShown.find((s) => s.chart.sheet === name && !s.chart.anchor);
		const svg = shown?.el.querySelector<SVGSVGElement>("svg:not(.svg-icon)"), img = shown?.el.querySelector("img"), canvas = shown?.el.querySelector("canvas");
		if (!shown || (!svg && !img && !canvas)) {
			new Notice("There's no chart to print here yet.");
			return;
		}
		const setup = this.workbook?.chartSheets?.find((c) => c.name === name)?.page ?? { landscape: true };
		const [paperW, paperH] = paperSize(setup.paper ?? this.workbook?.sheets[0]?.page?.paper, setup.landscape), m = setup.margins ?? USUAL_MARGINS;
		const frame = this.printFrame(name, paperW, paperH);
		const doc = frame?.contentDocument;
		if (!frame || !doc) return;
		// Put together outside the frame, whose elements don't have Obsidian's helpers.
		const sheetEl = createDiv({ cls: "ingot-print-page" }), box = sheetEl.createDiv({ cls: "ingot-print-chart" });
		box.setCssStyles({ top: `${m.top}in`, left: `${m.left}in`, right: `${m.right}in`, bottom: `${m.bottom}in` });
		const bands = this.printBands(setup, name, this.workbook?.styles?.[0]?.baseSize ?? 11, 1);
		bands.draw(sheetEl, 1, setup.firstNumber ?? 1, 1);
		sheetEl.setCssStyles({ width: `${paperW}in`, height: `${Math.round((paperH - 0.02) * 100) / 100}in` });
		const waits: Promise<unknown>[] = [];
		if (svg && !img && !canvas) {
			const copy = svg.cloneNode(true) as SVGSVGElement;
			// Drawn at the pane's size; the page's is another.
			if (!copy.getAttribute("viewBox")) copy.setAttribute("viewBox", `0 0 ${svg.clientWidth || shown.el.clientWidth} ${svg.clientHeight || shown.el.clientHeight}`);
			box.appendChild(copy);
		} else box.createEl("img", { attr: { src: img ? img.src : canvas!.toDataURL() } });
		const placed = doc.body.appendChild(doc.importNode(sheetEl, true));
		for (const pic of Array.from(placed.querySelectorAll("img"))) waits.push(pic.decode().catch(() => undefined));
		this.printOut(frame, waits, bands.urls);
	}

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

/** How wide a digit is in the grid's text, about, with a little to spare: phones and tablets show cells in larger text. */
const charPx = (): number => (Platform.isMobile ? 9.5 : 8.5);

/** The least of its size a number is shown at to fit its column; one that needs less is cut off. */
const LEAST_NUMBER = 0.7;

function columnWidths(sheet: Sheet, cols: number): number[] {
	const cached = widthCache.get(sheet);
	if (cached?.length === cols) return cached;
	const longest = textLengths(sheet, cols);
	const widths = longest.slice(1).map((n, i) => (sheet.hiddenCols?.has(i + 1) ? 0 : sheet.widths?.get(i + 1) ?? sheet.defaultWidth ?? Math.min(320, Math.max(64, n * charPx() + 18))));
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
	return Math.min(640, Math.max(40, (textLengths(sheet, c)[c] ?? 0) * charPx() + 20));
}

/** What the file says about a sheet's column widths and row heights, to tell when they change. */
function widthKey(sheet: Sheet): string {
	return `${sheet.defaultWidth ?? ""}|${sheet.widths ? [...sheet.widths].join(";") : ""}|${sheet.heights ? [...sheet.heights].join(";") : ""}`;
}

/** Draws a row at a height in pixels, at a zoom; a short one loses its cells' padding so it can be that short. */
function setRowHeight(tr: HTMLElement, h: number, zoom: number): void {
	const px = zoomed(h, zoom);
	tr.style.height = `${px}px`;
	tr.addClass("ingot-sized");
	tr.toggleClass("ingot-short", h < SHORT_ROW);
	tr.style.setProperty("--ingot-row-h", `${px}px`);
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

/**
 * Rich text, run by run. A run with its own font is drawn with only that font, as Excel does (a word un-bolded in a bold
 * cell shows plain); one without takes the cell's. Sizes are relative to the cell's, in points.
 */
function paintRuns(td: HTMLElement, runs: RichRun[], cell: CellStyle | undefined, cellPt: number): void {
	// Underlines carry down to every span in CSS, so each run draws its own.
	td.setCssStyles({ textDecoration: "" });
	const filled = td.hasClass("ingot-filled");
	const auto = cell?.fill ? (luminance(cell.fill) > 0.4 ? "#000000" : "#ffffff") : "var(--text-normal)";
	for (const run of runs) {
		const span = td.createSpan({ text: run.text });
		const st = span.style;
		const look = run.own ? run : { bold: cell?.bold, italic: cell?.italic, underline: cell?.underline, strike: cell?.strike };
		st.fontWeight = look.bold ? "bold" : "normal";
		st.fontStyle = look.italic ? "italic" : "normal";
		st.textDecoration = [look.underline ? "underline" : "", look.strike ? "line-through" : ""].filter(Boolean).join(" ");
		if (run.color) {
			// As for a cell's own colour: black in a dark theme, or white in a light one, without a fill can't be read.
			const l = luminance(run.color), dark = td.doc.body.hasClass("theme-dark");
			st.color = filled || !((dark && l < 0.12) || (!dark && l > 0.85)) ? run.color : auto;
		} else if (run.own) st.color = auto;
		let em = run.size && cellPt ? run.size / cellPt : 1;
		if (run.vert) {
			st.verticalAlign = run.vert === "superscript" ? "super" : "sub";
			em *= 0.75;
		}
		if (em !== 1) st.fontSize = `${Math.round(em * 1000) / 1000}em`;
		if (run.font) st.fontFamily = `"${run.font.replace(/["\\]/g, "")}", var(--font-text)`;
	}
}

/** Turns a cell's text as Excel's Orientation does: up or down a side, stacked, or at an angle. */
function turnText(td: HTMLElement, rotate: number | undefined): void {
	if (!rotate || !td.firstChild) return;
	const span = createSpan({ cls: "ingot-turned" });
	while (td.firstChild) span.appendChild(td.firstChild);
	td.appendChild(span);
	if (rotate === 255) span.addClass("ingot-stacked");
	else if (rotate === 90) span.addClass("ingot-up");
	else if (rotate === -90) span.addClass("ingot-down");
	else span.style.setProperty("--ingot-turn", `${-rotate}deg`);
}

function paintStyle(td: HTMLElement, s: CellStyle | undefined): void {
	const st = td.style;
	st.fontWeight = s?.bold ? "bold" : "";
	st.fontStyle = s?.italic ? "italic" : "";
	st.textDecoration = [s?.underline ? "underline" : "", s?.strike ? "line-through" : ""].filter(Boolean).join(" ");
	st.textAlign = s?.align ?? "";
	for (const side of ["left", "center", "right"]) td.toggleClass(`ingot-${side}`, s?.align === side);
	st.verticalAlign = s?.valign === "center" ? "middle" : s?.valign ?? "";
	td.toggleClass("ingot-valign-top", s?.valign === "top");
	td.toggleClass("ingot-valign-center", s?.valign === "center");
	// Excel's indent is about three spaces a step, from the side the text is aligned to.
	if (s?.indent && s.align !== "center") st.setProperty("--ingot-indent", `${s.indent * 9}px`);
	else st.removeProperty("--ingot-indent");
	td.toggleClass("ingot-indent-right", !!s?.indent && s.align === "right");
	td.toggleClass("ingot-indent-left", !!s?.indent && s.align !== "right" && s.align !== "center");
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

/** How a printed sheet looks: the grid's cell formats without the grid, in black on white as Excel prints. */
/** Excel's own page margins, in inches, for a sheet that sets none. */
const USUAL_MARGINS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 };

const PRINT_CSS = `
:root { --font-text: Calibri, Carlito, Arial, sans-serif; --text-normal: #000; }
body { margin: 0; color: #000; background: #fff; font-family: var(--font-text); font-size: 11pt; }
table.ingot-print { border-collapse: collapse; table-layout: fixed; }
.ingot-print td { padding: 1px 4px; white-space: nowrap; overflow: hidden; vertical-align: bottom; position: relative; }
.ingot-print-wrap { position: relative; width: max-content; }
.ingot-print-wrap.is-centered { margin: 0 auto; }
.ingot-print-page { position: relative; overflow: hidden; break-after: page; }
.ingot-print-page:last-child { break-after: auto; }
.ingot-print-area { position: absolute; display: flex; flex-direction: column; overflow: hidden; }
.ingot-print-area.is-middle { justify-content: center; }
.ingot-print-hf { position: absolute; height: 0; }
.ingot-print-hf > div { position: absolute; left: 0; right: 0; white-space: pre-wrap; line-height: 1.2; }
.ingot-print-hf.is-footer > div { bottom: 0; }
.ingot-print-hf-left { text-align: left; }
.ingot-print-hf-center { text-align: center; }
.ingot-print-hf-right { text-align: right; }
.ingot-print-hf-picture { vertical-align: top; }
.ingot-print.has-grid td, .ingot-print-head { outline: 1px solid #c0c0c0; outline-offset: -0.5px; }
.ingot-print-head { background: #f2f2f2; font-weight: normal; text-align: center; padding: 1px 4px; }
.ingot-print thead { display: table-header-group; }
.ingot-print-object { position: absolute; z-index: 2; }
.ingot-print td.is-spilling { overflow: visible; z-index: 1; }
.ingot-print-spill { overflow: hidden; text-align: left; }
.ingot-print-chart { position: absolute; }
.ingot-print-chart > * { position: absolute; width: 100% !important; height: 100% !important; object-fit: contain; }
.ingot-print-object > img, .ingot-print-object > svg { width: 100%; height: 100%; display: block; }
.ingot-print-object > img.is-turned { position: absolute; }
img { image-orientation: none; }
.ingot-print td.ingot-num { text-align: right; }
.ingot-print td.ingot-wrap { white-space: normal; overflow-wrap: anywhere; }
.ingot-print td.ingot-print-whole { white-space: nowrap; }
.ingot-print td.ingot-valign-top { vertical-align: top; }
.ingot-print td.ingot-valign-center { vertical-align: middle; }
.ingot-print td.ingot-indent-left { padding-left: calc(4px + var(--ingot-indent, 0px)); }
.ingot-print td.ingot-indent-right { padding-right: calc(4px + var(--ingot-indent, 0px)); }
.ingot-print td.ingot-bordered::before { content: ""; position: absolute; inset: 0; pointer-events: none; border-top: var(--ingot-b-top, none); border-right: var(--ingot-b-right, none); border-bottom: var(--ingot-b-bottom, none); border-left: var(--ingot-b-left, none); background-image: var(--ingot-diagonal, none); }
.ingot-print td.ingot-cf-bar { background-image: linear-gradient(90deg, color-mix(in srgb, var(--ingot-bar) 55%, transparent) 0 var(--ingot-bar-to), transparent var(--ingot-bar-to)); }
.ingot-cf-icon { display: inline-block; min-width: 1.1em; margin-right: 4px; font-weight: bold; text-align: center; float: left; }
.ingot-turned { display: inline-block; transform: rotate(var(--ingot-turn, 0deg)); transform-origin: center; }
.ingot-turned.ingot-up { writing-mode: vertical-rl; transform: rotate(180deg); }
.ingot-turned.ingot-down { transform: none; writing-mode: vertical-rl; }
.ingot-turned.ingot-stacked { transform: none; writing-mode: vertical-lr; text-orientation: upright; letter-spacing: -0.1em; }
* { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
`;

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

/** Which rows and columns are hidden, and how they're grouped: drawing them differently needs the grid drawn again. */
function hiddenKey(sheet: Sheet): string {
	const o = sheet.outline;
	const outline = o ? `|${[...o.rows].join(",")}|${[...o.cols].join(",")}|${[...o.collapsedRows].join(",")}|${[...o.collapsedCols].join(",")}` : "";
	return `${[...(sheet.hiddenRows ?? [])].join(",")}|${[...(sheet.hiddenCols ?? [])].join(",")}${outline}`;
}

/** A chart, picture or shape drawn over the grid. */
interface Shown {
	el: HTMLElement;
	chart: ChartResult;
	free: () => void;
	/** Copies of it pinned with the frozen rows or columns. */
	panes: HTMLElement[];
	/** Where it is in the file, for moving, resizing and deleting it; none for one Ingot can't change. */
	target?: DrawingTarget;
	kind?: "chart" | "picture" | "shape";
	/** A shape, line or group, whose text and colours can be changed. */
	editable?: true;
	/** A slicer's name, when it's one. */
	slicer?: string;
	/** A timeline's cache, when it's one. */
	timeline?: string;
	/** A line or arrow, which can be flat: how far its image goes past its box. */
	bleed?: number;
	/** Dragged, or dropped and being saved: placeCharts leaves it where it is. */
	held?: boolean;
}

/** The cell a drawn chart, picture or shape starts in, and how far into it. */
function spotOf(chart: ChartResult): Spot | null {
	if (chart.from) return chart.from;
	const at = chart.anchor ? parseA1(chart.anchor.split(":")[0]!) : null;
	return at ? { col: at.col, row: at.row, x: 0, y: 0 } : null;
}

/** What a drawn object is known by while the sheet is drawn again: its chart part, or its drawing and anchor. */
function objectKey(t: DrawingTarget): string {
	return "chart" in t ? `chart:${t.chart}` : `${t.drawing}#${t.key ?? t.index}`;
}
