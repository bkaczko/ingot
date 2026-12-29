import { dropUnsaved, renameUnsaved } from "./unsaved";
import { App, MarkdownView, Notice, Platform, Plugin, PluginSettingTab, Setting, SettingDefinitionItem, TAbstractFile, TFile, TFolder, TextFileView, WorkspaceLeaf, addIcon, debounce } from "obsidian";
import type { EditorView } from "@codemirror/view";
import { Workbook, readWorkbook } from "./xlsx";
import { CELL_PREFIX, LiveCell, fillCell } from "./live-cell";
import { cellValuesInEditor, refreshCells } from "./live-preview";
import { EmbedContext, XlsxEmbed } from "./embed";
import { WorkbookEditor } from "./editing";
import { LOGO_ICON, LOGO_SVG } from "./logo";
import { blankWorkbook } from "./new-workbook";
import { VIEW_TYPE_XLSX, XlsxView } from "./view";
import { LOCALES, LOCALE_LABELS, Locale, LocaleId, isLocaleId, numberStyle } from "./locale";
import { setNumberStyle } from "./format";
import { LinkIndex } from "./links";
import { NoteRefIndex } from "./note-refs";
import { LinkedCellsView, VIEW_TYPE_LINKED_CELLS } from "./linked-cells";
import { FormulaGraphView, VIEW_TYPE_GRAPH } from "./graph-view";
import { settle } from "./newest";
import { CSV_EXTENSIONS, Locked, ODS_EXTENSIONS, READ_ONLY_EXTENSIONS, LINKED, SHEET_EXTENSIONS, UNLOCKED, convertToXlsx, hasPassword, isCsv, isOdsFile, isReadOnly, isSheetFile, isSheetPath, readSheetFile } from "./files";
import { PasswordModal } from "./password-modal";
import { parseXml } from "./xml";
import { revokeWorkerUrl } from "./calc-client";
import { stopChartWorker } from "./chart-client";


interface EmbedRegistry {
	registerExtension(ext: string, create: (ctx: EmbedContext, file: TFile, subpath: string) => XlsxEmbed): void;
	unregisterExtension(ext: string): void;
	isExtensionRegistered(ext: string): boolean;
}

/** Parsed workbooks kept in memory; older ones are dropped and re-read when needed. */
const MAX_CACHED_WORKBOOKS = 8;

/** Parsed workbooks, reused until the file changes on disk. */
const LOCALE_SETTING = {
	name: "Formulas, numbers and dates",
	desc: "Type and show them as Excel does in this language and country. Files are saved the same way whichever you choose, so they open in any Excel.",
};

class IngotSettingTab extends PluginSettingTab {
	constructor(app: App, private plugin: IngotPlugin) {
		super(app, plugin);
	}

	getSettingDefinitions(): SettingDefinitionItem[] {
		return [{ ...LOCALE_SETTING, control: { type: "dropdown", key: "locale", options: Object.fromEntries(LOCALE_LABELS), defaultValue: "en-US" } }];
	}

	getControlValue(key: string): unknown {
		return key === "locale" ? this.plugin.locale.id : undefined;
	}

	async setControlValue(key: string, value: unknown): Promise<void> {
		if (key !== "locale" || !isLocaleId(value)) return;
		this.plugin.setLocale(value);
		await this.plugin.saveSettings({ locale: value });
		this.plugin.relocalize();
	}

	/** For Obsidian before 1.13, which doesn't read getSettingDefinitions. */
	display(): void {
		this.containerEl.empty();
		new Setting(this.containerEl).setName(LOCALE_SETTING.name).setDesc(LOCALE_SETTING.desc).addDropdown((d) => {
			for (const [id, label] of LOCALE_LABELS) d.addOption(id, label);
			d.setValue(this.plugin.locale.id).onChange((v) => void this.setControlValue("locale", v));
		});
	}
}

export class WorkbookCache {
	private entries = new Map<string, { mtime: number; wb: Promise<Workbook> }>();

	constructor(private plugin: Plugin) {}

	get(file: TFile): Promise<Workbook> {
		const hit = this.entries.get(file.path);
		if (hit && hit.mtime === file.stat.mtime) {
			// Re-insert so the map stays in least-recently-used order.
			this.entries.delete(file.path);
			this.entries.set(file.path, hit);
			return hit.wb;
		}
		const wb = this.read(file);
		const entry = { mtime: file.stat.mtime, wb };
		wb.catch(() => {
			if (this.entries.get(file.path) === entry) this.entries.delete(file.path);
		});
		this.entries.set(file.path, entry);
		while (this.entries.size > MAX_CACHED_WORKBOOKS) this.entries.delete(this.entries.keys().next().value!);
		return wb;
	}

	/** Parses without caching, for one-off reads such as indexing every workbook at startup. */
	read(file: TFile): Promise<Workbook> {
		return readSheetFile(this.plugin.app.vault, file).then((data) => readWorkbook(data, parseXml)).then((wb) => (isCsv(file) ? { ...wb, csv: true } : wb));
	}

	clear(): void {
		this.entries.clear();
	}

	forget(path: string): void {
		this.entries.delete(path);
	}
}

export interface IngotSettings {
	/** Whether Ingot has offered to show spreadsheets in the graph view. */
	askedAboutGraph?: boolean;
	/** The name replies to threaded comments are signed with. */
	replyAuthor?: string;
	/** How formulas, numbers and dates are typed and shown; English (US) when not set. */
	locale?: LocaleId;
}

export default class IngotPlugin extends Plugin {
	workbooks = new WorkbookCache(this);
	links = new LinkIndex(this);
	noteRefs = new NoteRefIndex(this);
	editor = new WorkbookEditor(this);
	/** Inline cell values currently on screen, so they can refresh when their workbook changes. */
	private liveCells = new Set<LiveCell>();
	/** Bumped when any workbook changes, so Live Preview redraws its cell values. */
	cellVersion = 0;

	/** What Ingot remembers between sessions, read once; every change goes through saveSettings, so two changes made at
	 *  the same time can't undo each other. */
	private saved: Promise<IngotSettings> | null = null;

	loadSettings(): Promise<IngotSettings> {
		this.saved ??= this.loadData().then((d) => ((d ?? {}) as IngotSettings));
		return this.saved;
	}

	async saveSettings(change: Partial<IngotSettings>): Promise<void> {
		const settings = await this.loadSettings();
		Object.assign(settings, change);
		await this.saveData(settings);
	}

	/** The name given for replies to threaded comments (Obsidian has no user name). */
	async replyAuthor(): Promise<string> {
		return (await this.loadSettings()).replyAuthor ?? "";
	}

	/** Saves a copy of a CSV file as .xlsx, which can keep formatting, and opens it in place of the CSV file. */
	async convertToXlsx(file: TFile): Promise<void> {
		try {
			const views = this.sheetViews();
			// The copy is made from the file, so what's typed has to be in it first.
			await settle(views.filter((v) => v.file === file), this.editor);
			const copy = await convertToXlsx(this.app.vault, file);
			const leaf = views.find((v) => v.file === file)?.leaf ?? this.app.workspace.getLeaf(false);
			await leaf.openFile(copy);
			new Notice(`Saved a copy as ${copy.name}. ${file.name} is unchanged.`);
		} catch (e) {
			new Notice(`Couldn't convert ${file.name}: ${(e as Error).message}`);
		}
	}

	/** The open spreadsheets; a tab not looked at yet this session has none. */
	private sheetViews(): XlsxView[] {
		return this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX).map((l) => l.view).filter((v): v is XlsxView => v instanceof XlsxView);
	}

	/** Whether the file is a workbook that can have a password (not a CSV, flat .fods or .xls file). */
	private canHavePassword(file: TFile): boolean {
		return isSheetFile(file) && !isCsv(file) && !isReadOnly(file) && file.extension.toLowerCase() !== "fods";
	}

	/** Asks for the workbook's new password (or whether to remove it) and saves it with that. */
	async changePassword(file: TFile): Promise<void> {
		try {
			// It has to be readable first: unlocked, if it has a password.
			await readSheetFile(this.app.vault, file);
		} catch (e) {
			new Notice(e instanceof Locked ? `Open ${file.name} and type its password first.` : `Couldn't read ${file.name}: ${(e as Error).message}`);
			return;
		}
		const had = hasPassword(file);
		new PasswordModal(this.app, file.name, had, (password) => {
			this.editor.setPassword(file, password).then(
				() => new Notice(password ? `${file.name} now asks for its ${had ? "new " : ""}password to open.` : `${file.name} no longer asks for a password.`),
				(e: Error) => new Notice(`Couldn't save ${file.name}: ${e.message}`),
			);
		}).open();
	}

	/** How formulas, numbers and dates are typed and shown (Settings › Ingot). */
	locale: Locale = LOCALES["en-US"];

	setLocale(id: LocaleId | undefined): void {
		this.locale = LOCALES[isLocaleId(id) ? id : "en-US"];
		setNumberStyle(numberStyle(this.locale));
	}

	/** After the locale changes: open spreadsheets and cells shown in notes are read and drawn again. */
	relocalize(): void {
		this.workbooks.clear();
		for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX)) if (leaf.view instanceof XlsxView) leaf.view.redraw();
		for (const cell of this.liveCells) void cell.update();
		this.refreshEditors();
	}

	async onload(): Promise<void> {
		this.setLocale((await this.loadSettings()).locale);
		this.addSettingTab(new IngotSettingTab(this.app, this));
		this.registerView(VIEW_TYPE_XLSX, (leaf) => new XlsxView(leaf, this));
		this.registerView(VIEW_TYPE_LINKED_CELLS, (leaf) => new LinkedCellsView(leaf, this));
		this.addCommand({ id: "show-linked-cells", name: "Show linked cells", callback: () => void this.showLinkedCells() });
		addIcon(LOGO_ICON, LOGO_SVG);
		this.addRibbonIcon(LOGO_ICON, "Ingot: linked cells", () => void this.showLinkedCells());
		this.addCommand({ id: "new-spreadsheet", name: "New spreadsheet", callback: () => void this.newSpreadsheet() });
		this.registerView(VIEW_TYPE_GRAPH, (leaf) => new FormulaGraphView(leaf, this));
		this.addCommand({
			id: "show-formula-graph",
			name: "Show formula graph",
			checkCallback: (checking) => {
				const file = this.app.workspace.getActiveFile();
				if (!isSheetFile(file)) return false;
				if (!checking) void this.showGraph(file);
				return true;
			},
		});
		this.addCommand({
			id: "trace-cell",
			name: "Trace selected cell",
			checkCallback: (checking) => {
				const view = this.app.workspace.getActiveViewOfType(XlsxView);
				const cell = view?.selectedCell();
				if (!view?.file || !cell) return false;
				if (!checking) void this.showGraph(view.file, cell);
				return true;
			},
		});
		for (const [id, name, redo] of [["undo", "Undo last change to the spreadsheet", false], ["redo", "Redo last change to the spreadsheet", true]] as const) {
			this.addCommand({
				id,
				name,
				checkCallback: (checking) => {
					const view = this.app.workspace.getActiveViewOfType(XlsxView);
					if (!view?.file || isReadOnly(view.file)) return false;
					if (!checking) view.undoRedo(redo);
					return true;
				},
			});
		}
		this.addCommand({
			id: "print-sheet",
			name: "Print the sheet (or save it as a PDF)",
			checkCallback: (checking) => {
				const view = this.app.workspace.getActiveViewOfType(XlsxView);
				if (!view?.file || Platform.isMobileApp) return false;
				if (!checking) view.printSheet();
				return true;
			},
		});
		this.addCommand({
			id: "update-links",
			name: "Update links to other workbooks",
			checkCallback: (checking) => {
				const view = this.app.workspace.getActiveViewOfType(XlsxView);
				if (!view?.canUpdateLinks()) return false;
				if (!checking) void view.updateLinks();
				return true;
			},
		});
		this.addCommand({
			id: "convert-to-xlsx",
			name: "Convert CSV, .ods or .xls file to .xlsx",
			checkCallback: (checking) => {
				const file = this.app.workspace.getActiveFile();
				if (!isSheetFile(file) || !(isCsv(file) || isReadOnly(file) || isOdsFile(file))) return false;
				if (!checking) void this.convertToXlsx(file);
				return true;
			},
		});
		this.addCommand({
			id: "set-password",
			name: "Set, change or remove the workbook's password",
			checkCallback: (checking) => {
				const file = this.app.workspace.getActiveFile();
				if (!file || !this.canHavePassword(file)) return false;
				if (!checking) void this.changePassword(file);
				return true;
			},
		});
		// Quitting saves what's being typed, and waits for the saves under way where Obsidian does (not on a phone that ends it).
		this.registerEvent(this.app.workspace.on("quit", (tasks) => tasks.add(() => settle(this.sheetViews(), this.editor))));
		this.registerEvent(this.app.workspace.on("file-menu", (menu, file) => {
			if (file instanceof TFile && this.canHavePassword(file)) {
				menu.addItem((item) => item.setTitle(hasPassword(file) ? "Change password" : "Set password").setIcon("lock").onClick(() => void this.changePassword(file)));
			}
			if (isSheetFile(file)) {
				menu.addItem((item) => item.setTitle("Show formula graph").setIcon("waypoints").onClick(() => void this.showGraph(file)));
				if (isCsv(file) || isReadOnly(file) || isOdsFile(file)) menu.addItem((item) => item.setTitle("Convert to .xlsx").setIcon("file-spreadsheet").onClick(() => void this.convertToXlsx(file)));
				// Links are read from the workbook open in a view, as Excel's Edit Links lists those of the open workbook.
				const view = this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX).map((l) => l.view).find((v): v is XlsxView => v instanceof XlsxView && v.file === file);
				if (view?.canUpdateLinks()) menu.addItem((item) => item.setTitle("Update links").setIcon("link").onClick(() => void view.updateLinks()));
			}
			if (!(file instanceof TFolder)) return;
			menu.addItem((item) => item.setTitle("New spreadsheet").setIcon("sheet").onClick(() => void this.newSpreadsheet(file)));
		}));
		try {
			this.registerExtensions(["xlsx"], VIEW_TYPE_XLSX);
		} catch {
			new Notice("Ingot: another plugin already opens .xlsx files. Disable it to open spreadsheets with Ingot.");
		}
		// Macro workbooks and CSV files too, unless another plugin (a CSV editor) already opens them.
		for (const ext of ["xlsm", "xltx", "xltm", ...CSV_EXTENSIONS, ...ODS_EXTENSIONS, ...READ_ONLY_EXTENSIONS]) {
			try {
				this.registerExtensions([ext], VIEW_TYPE_XLSX);
			} catch {
				// Left to the other plugin.
			}
		}

		// `cell: budget.xlsx#Budget!D2` in a note shows that cell's current value.
		this.registerMarkdownPostProcessor((el, ctx) => {
			el.querySelectorAll("code").forEach((code) => {
				if (code.parentElement?.tagName === "PRE") return;
				const raw = code.textContent?.trim() ?? "";
				if (!raw.toLowerCase().startsWith(CELL_PREFIX)) return;
				ctx.addChild(new LiveCell(this, code, raw.slice(CELL_PREFIX.length).trim(), ctx));
			});
		});

		this.registerEditorExtension(cellValuesInEditor(this));
		this.registerEmbeds();

		// Hovering a link in the grid shows Obsidian's page preview (with the usual modifier-key setting).
		this.registerHoverLinkSource(VIEW_TYPE_XLSX, { display: "Ingot spreadsheets", defaultMod: true });

		const refresh = (f: TAbstractFile) => this.sheetChanged(f);
		// Notes that point at a workbook by name only find it once it exists, so re-check them when workbooks come and go.
		const rescanNotes = debounce(() => void this.noteRefs.indexAll(), 500, true);
		this.registerEvent(this.app.vault.on("modify", refresh));
		this.registerEvent(this.app.vault.on("rename", (f, oldPath) => {
			this.workbooks.forget(oldPath);
			if (isSheetPath(oldPath)) {
				this.editor.rename(oldPath, f.path);
				renameUnsaved(this.app, oldPath, f.path);
				this.links.remove(oldPath);
				if (f instanceof TFile) this.noteRefs.moveWorkbook(oldPath, f);
				rescanNotes();
			}
			refresh(f);
			if (f instanceof TFile && f.extension === "md") {
				this.noteRefs.renameNote(oldPath, f);
				void this.noteRefs.scan(f);
			} else this.noteRefs.remove(oldPath);
		}));
		this.registerEvent(this.app.vault.on("delete", (f) => {
			if (isSheetPath(f.path)) {
				this.workbooks.forget(f.path);
				this.editor.drop(f.path);
				dropUnsaved(this.app, f.path);
				this.links.remove(f.path);
				rescanNotes();
			}
			this.noteRefs.remove(f.path);
		}));
		this.registerEvent(this.app.metadataCache.on("resolved", () => this.links.onResolved()));
		this.registerEvent(this.app.metadataCache.on("changed", (f, data) => void this.noteRefs.scan(f, true, data)));
		// While Obsidian starts, notes are drawn after this; otherwise Ingot was just turned on with notes already open.
		const turnedOn = this.app.workspace.layoutReady;
		this.app.workspace.onLayoutReady(() => {
			if (turnedOn) void this.redrawOpenNotes();
			// Registered here because "create" also fires for every existing file while the vault loads.
			this.registerEvent(this.app.vault.on("create", (f) => {
				refresh(f);
				if (isSheetFile(f)) rescanNotes();
			}));
			void this.links.indexAll();
			void this.noteRefs.indexAll();
		});
	}

	/**
	 * `![[file.xlsx#Sheet!A1:D10]]` as a table. Obsidian's embed registry isn't in its public API, so if it's missing or
	 * another plugin already claims .xlsx embeds, embeds just keep Obsidian's default look.
	 */
	private registerEmbeds(): void {
		const registry = (this.app as unknown as { embedRegistry?: EmbedRegistry }).embedRegistry;
		if (!registry?.registerExtension) return;
		for (const ext of SHEET_EXTENSIONS) {
			if (registry.isExtensionRegistered(ext)) continue;
			registry.registerExtension(ext, (ctx, file, subpath) => new XlsxEmbed(this, ctx, file, subpath));
			this.register(() => registry.unregisterExtension(ext));
		}
	}

	/**
	 * Redraws notes and canvases that were open before Ingot was turned on (or updated): Obsidian only asks for embeds
	 * and `cell:` values while drawing a note. Not in Obsidian's public API; without it, they show once reopened.
	 */
	private async redrawOpenNotes(): Promise<void> {
		const leaves: WorkspaceLeaf[] = [];
		this.app.workspace.iterateAllLeaves((leaf) => {
			leaves.push(leaf); // Returning push's number would stop after the first.
		});
		for (const leaf of leaves) {
			const { view } = leaf;
			if (!(view instanceof TextFileView) || !["markdown", "canvas"].includes(view.getViewType())) continue;
			// A note can also show a spreadsheet through another note it embeds.
			if (!(view.getViewData().includes("![[") || LINKED.test(view.getViewData())) && view.getViewType() === "markdown") continue;
			try {
				await view.save();
				await (leaf as unknown as { rebuildView?: () => Promise<void> }).rebuildView?.();
			} catch (e) {
				console.error("Ingot: couldn't redraw an open note", e);
			}
		}
	}

	/** Shows a workbook's new contents wherever it's shown: cell values in notes, its links. */
	private sheetChanged(f: TAbstractFile): void {
		if (!isSheetFile(f)) return;
		this.workbooks.forget(f.path);
		for (const cell of this.liveCells) if (cell.file?.path === f.path) void cell.update();
		this.refreshEditors();
		void this.links.update(f);
	}

	/** A password-protected workbook was just unlocked: what it holds can be shown everywhere it was locked. */
	unlocked(file: TFile): void {
		this.sheetChanged(file);
		this.app.workspace.trigger(UNLOCKED, file);
	}

	/** Creates "Untitled spreadsheet.xlsx" (numbered if taken) where new notes go, or in the given folder, and opens it. */
	async newSpreadsheet(folder?: TFolder): Promise<void> {
		const parent = folder ?? this.app.fileManager.getNewFileParent(this.app.workspace.getActiveFile()?.path ?? "");
		const base = parent.isRoot() ? "" : `${parent.path}/`;
		let path = `${base}Untitled spreadsheet.xlsx`;
		for (let n = 1; this.app.vault.getAbstractFileByPath(path); n++) path = `${base}Untitled spreadsheet ${n}.xlsx`;
		try {
			const bytes = await blankWorkbook();
			const file = await this.app.vault.createBinary(path, bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
			await this.app.workspace.getLeaf(false).openFile(file);
		} catch (e) {
			new Notice(`Couldn't create ${path}: ${(e as Error).message}`);
		}
	}

	onunload(): void {
		this.editor.clear();
		revokeWorkerUrl();
		stopChartWorker();
	}

	async showLinkedCells(): Promise<void> {
		const { workspace } = this.app;
		let leaf = workspace.getLeavesOfType(VIEW_TYPE_LINKED_CELLS)[0];
		if (!leaf) {
			leaf = workspace.getRightLeaf(false) ?? workspace.getLeaf(true);
			await leaf.setViewState({ type: VIEW_TYPE_LINKED_CELLS, active: true });
		}
		await workspace.revealLeaf(leaf);
	}

	/**
	 * Opens the formula graph of a workbook, beside it on desktop or in a new tab on phones; with a cell, traces what feeds
	 * it and what it feeds. Reuses a graph already showing that workbook.
	 */
	async showGraph(file: TFile, cell?: { sheet: string; ref: string }): Promise<void> {
		const { workspace } = this.app;
		let leaf = workspace.getLeavesOfType(VIEW_TYPE_GRAPH).find((l) => l.view instanceof FormulaGraphView && l.view.getState().file === file.path);
		if (!leaf) {
			leaf = Platform.isMobile ? workspace.getLeaf("tab") : workspace.getLeaf("split", "vertical");
			await leaf.setViewState({ type: VIEW_TYPE_GRAPH, state: { file: file.path }, active: true });
		}
		await workspace.revealLeaf(leaf);
		if (cell && leaf.view instanceof FormulaGraphView && !leaf.view.traceCell(cell.sheet, cell.ref)) {
			new Notice(`No formula reads ${cell.sheet}!${cell.ref}, and it has no formula of its own.`);
		}
	}

	/** Re-marks the cells notes point at in every open spreadsheet. */
	refreshMarks(): void {
		for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX)) {
			if (leaf.view instanceof XlsxView) leaf.view.applyMarks();
		}
	}

	/** Shows a `cell:` spec's value in an element; returns the workbook it read, if any. */
	fillCell(el: HTMLElement, spec: string, sourcePath: string, isCurrent: () => boolean = () => true): Promise<TFile | null> {
		return fillCell(this, el, spec, sourcePath, isCurrent);
	}

	private refreshEditors(): void {
		this.cellVersion++;
		this.app.workspace.iterateAllLeaves((leaf) => {
			if (!(leaf.view instanceof MarkdownView)) return;
			// editor.cm is Obsidian's CodeMirror view; it isn't in the public types.
			const cm = (leaf.view.editor as unknown as { cm?: EditorView }).cm;
			cm?.dispatch({ effects: refreshCells.of(null) });
		});
	}

	track(cell: LiveCell, on: boolean): void {
		if (on) this.liveCells.add(cell);
		else this.liveCells.delete(cell);
	}
}
