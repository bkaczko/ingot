import { MarkdownPostProcessorContext, MarkdownRenderChild, Notice, Plugin, TAbstractFile, TFile, debounce } from "obsidian";
import { Workbook, cellLabels, cellSubpath, findSheet, indexToCol, labelText, parseTarget, readWorkbook } from "./xlsx";
import { VIEW_TYPE_XLSX, XlsxView } from "./view";
import { LinkIndex } from "./links";
import { NoteRefIndex } from "./note-refs";
import { LinkedCellsView, VIEW_TYPE_LINKED_CELLS } from "./linked-cells";

const parseXml = (xml: string): Document => new DOMParser().parseFromString(xml, "text/xml");

/** Parsed workbooks kept in memory; older ones are dropped and re-read when needed. */
const MAX_CACHED_WORKBOOKS = 8;

/** Parsed workbooks, reused until the file changes on disk. */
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
		return this.plugin.app.vault.readBinary(file).then((data) => readWorkbook(data, parseXml));
	}

	forget(path: string): void {
		this.entries.delete(path);
	}
}

const CELL_PREFIX = "cell:";

export default class IngotPlugin extends Plugin {
	workbooks = new WorkbookCache(this);
	links = new LinkIndex(this);
	noteRefs = new NoteRefIndex(this);
	/** Inline cell values currently on screen, so they can refresh when their workbook changes. */
	private liveCells = new Set<LiveCell>();

	async onload(): Promise<void> {
		this.registerView(VIEW_TYPE_XLSX, (leaf) => new XlsxView(leaf, this));
		this.registerView(VIEW_TYPE_LINKED_CELLS, (leaf) => new LinkedCellsView(leaf, this));
		this.addCommand({ id: "show-linked-cells", name: "Show linked cells", callback: () => void this.showLinkedCells() });
		this.addRibbonIcon("table", "Ingot: linked cells", () => void this.showLinkedCells());
		try {
			this.registerExtensions(["xlsx"], VIEW_TYPE_XLSX);
		} catch {
			new Notice("Ingot: another plugin already opens .xlsx files. Disable it to open spreadsheets with Ingot.");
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

		// Hovering a link in the grid shows Obsidian's page preview (with the usual modifier-key setting).
		this.registerHoverLinkSource(VIEW_TYPE_XLSX, { display: "Ingot spreadsheets", defaultMod: true });

		const refresh = (f: TAbstractFile) => {
			if (!(f instanceof TFile) || f.extension !== "xlsx") return;
			this.workbooks.forget(f.path);
			for (const cell of this.liveCells) if (cell.file?.path === f.path) void cell.update();
			void this.links.update(f);
		};
		// Notes that point at a workbook by name only find it once it exists, so re-check them when workbooks come and go.
		const rescanNotes = debounce(() => void this.noteRefs.indexAll(), 500, true);
		this.registerEvent(this.app.vault.on("modify", refresh));
		this.registerEvent(this.app.vault.on("rename", (f, oldPath) => {
			this.workbooks.forget(oldPath);
			if (oldPath.endsWith(".xlsx")) {
				this.links.remove(oldPath);
				rescanNotes();
			}
			refresh(f);
			this.noteRefs.remove(oldPath);
			if (f instanceof TFile && f.extension === "md") void this.noteRefs.scan(f);
		}));
		this.registerEvent(this.app.vault.on("delete", (f) => {
			if (f.path.endsWith(".xlsx")) {
				this.workbooks.forget(f.path);
				this.links.remove(f.path);
				rescanNotes();
			}
			this.noteRefs.remove(f.path);
		}));
		this.registerEvent(this.app.metadataCache.on("resolved", () => this.links.onResolved()));
		this.registerEvent(this.app.metadataCache.on("changed", (f, data) => void this.noteRefs.scan(f, true, data)));
		this.app.workspace.onLayoutReady(() => {
			// Registered here because "create" also fires for every existing file while the vault loads.
			this.registerEvent(this.app.vault.on("create", (f) => {
				refresh(f);
				if (f instanceof TFile && f.extension === "xlsx") rescanNotes();
			}));
			void this.links.indexAll();
			void this.noteRefs.indexAll();
		});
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

	/** Re-marks the cells notes point at in every open spreadsheet. */
	refreshMarks(): void {
		for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE_XLSX)) {
			if (leaf.view instanceof XlsxView) leaf.view.applyMarks();
		}
	}

	track(cell: LiveCell, on: boolean): void {
		if (on) this.liveCells.add(cell);
		else this.liveCells.delete(cell);
	}
}

class LiveCell extends MarkdownRenderChild {
	file: TFile | null = null;
	private valueEl: HTMLElement;
	/** Updates can overlap when the file changes quickly; only the latest one may write. */
	private generation = 0;

	constructor(private plugin: IngotPlugin, codeEl: HTMLElement, private spec: string, private ctx: MarkdownPostProcessorContext) {
		const span = createSpan({ cls: "ingot-cell" });
		codeEl.replaceWith(span);
		super(span);
		this.valueEl = span;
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
		const hash = this.spec.indexOf("#");
		const path = hash >= 0 ? this.spec.slice(0, hash) : this.spec;
		const target = parseTarget(hash >= 0 ? this.spec.slice(hash + 1) : "");
		this.file = this.plugin.app.metadataCache.getFirstLinkpathDest(path.trim(), this.ctx.sourcePath);
		const el = this.valueEl;
		const fail = (msg: string) => {
			if (gen !== this.generation) return;
			el.empty();
			el.addClass("is-error");
			el.setText(`⚠ ${this.spec}`);
			el.setAttr("aria-label", msg);
		};
		if (!this.file) return fail(`No spreadsheet found at "${path}"`);
		if (!target) return fail("Write it as `cell: file.xlsx#Sheet!B4`");
		try {
			const wb = await this.plugin.workbooks.get(this.file);
			const sheet = findSheet(wb, target.sheet);
			if (!sheet) return fail(`No sheet named "${target.sheet}"`);
			const ref = `${indexToCol(target.start.col)}${target.start.row}`;
			const cell = sheet.cells.get(ref);
			if (gen !== this.generation) return;
			if (cell && cell.value === null && cell.formula) return fail("This formula hasn't been calculated yet: open and save the file in Excel");
			el.removeClass("is-error");
			el.setText(cell?.text ?? "");
			const label = labelText(cellLabels(sheet, ref));
			el.setAttr("aria-label", `${label ? `${label}\n` : ""}${this.file.name} › ${sheet.name}!${ref}${cell?.formula ? `  =${cell.formula}` : ""}`);
			el.onclick = (evt) => {
				evt.preventDefault();
				void this.plugin.app.workspace.openLinkText(`${this.file!.path}#${cellSubpath(sheet.name, ref)}`, this.ctx.sourcePath, evt.ctrlKey || evt.metaKey);
			};
		} catch (e) {
			fail((e as Error).message);
		}
	}
}
