import { Notice, TFile } from "obsidian";
import { indexToCol, parseTarget } from "./xlsx";
import type IngotPlugin from "./main";
import { LINKED, isSheetFile } from "./files";
import { relinked, withoutFences } from "./note-links";

/** A note pointing at a cell: `[[Budget.xlsx#Budget!E10]]`, `![[...]]` or `` `cell: Budget.xlsx#Budget!E10` ``. */
export interface NoteRef {
	note: string;
	workbook: string;
	/** As written; undefined means the first sheet. */
	sheet?: string;
	/** Top-left cell, e.g. "E10". */
	ref: string;
	/** For a `cell:` value, the workbook as the note writes it. */
	book?: string;
}

const CELL_CODE = /`\s*cell:\s*([^`]+)`/gi;
/**
 * Which notes point at which cells, so the grid can mark them. Links come from Obsidian's metadata cache; `cell:` values
 * are inline code, which the cache doesn't index, so those are found by scanning the note's text.
 */
export class NoteRefIndex {
	private byNote = new Map<string, NoteRef[]>();
	/** Those notes' files: when a folder moves, a note can have its new path before this index hears of it. */
	private files = new Map<string, TFile>();

	constructor(private plugin: IngotPlugin) {}

	async indexAll(): Promise<void> {
		for (const f of this.plugin.app.vault.getMarkdownFiles()) await this.scan(f, false);
		this.plugin.refreshMarks();
	}

	async scan(file: TFile, notify = true, text?: string): Promise<void> {
		const { metadataCache, vault } = this.plugin.app;
		const refs: NoteRef[] = [];
		const add = (spec: string, code = false) => {
			const hash = spec.indexOf("#");
			if (hash < 0) return;
			const book = spec.slice(0, hash).trim(), dest = metadataCache.getFirstLinkpathDest(book, file.path);
			// A value that finds nothing now keeps the workbook it had, which may be on its way to another folder.
			const held = code ? this.moved.get(file)?.get(book) : undefined;
			const workbook = held ? held.path : isSheetFile(dest) ? dest.path : code ? this.byNote.get(file.path)?.find((r) => r.book === book)?.workbook : undefined;
			if (!workbook) return;
			const t = parseTarget(spec.slice(hash + 1));
			if (t) refs.push({ note: file.path, workbook, sheet: t.sheet, ref: `${indexToCol(t.start.col)}${t.start.row}`, ...(code ? { book } : {}) });
		};
		const content = text ?? await vault.cachedRead(file);
		// Links to non-markdown files must include the extension, so a note without ".xlsx" or ".csv" can't point at a cell.
		if (LINKED.test(content)) {
			const cache = metadataCache.getFileCache(file);
			for (const l of [...(cache?.links ?? []), ...(cache?.embeds ?? [])]) add(l.link);
			for (const m of withoutFences(content).matchAll(CELL_CODE)) if (m[1]) add(m[1], true);
		}

		const before = JSON.stringify(this.byNote.get(file.path) ?? []);
		if (refs.length) this.byNote.set(file.path, refs);
		else this.byNote.delete(file.path);
		if (refs.length) this.files.set(file.path, file);
		else this.files.delete(file.path);
		if (notify && before !== JSON.stringify(refs)) this.plugin.refreshMarks();
	}

	remove(path: string): void {
		this.files.delete(path);
		if (this.byNote.delete(path)) this.plugin.refreshMarks();
	}

	/**
	 * After a sheet is renamed, notes that point at its cells point at its new name: links, embeds and `cell:` values,
	 * as Obsidian updates links when a file is renamed. Returns how many notes changed.
	 */
	async renameSheet(workbook: string, from: string, to: string): Promise<number> {
		const { metadataCache, vault } = this.plugin.app;
		const notes = [...this.byNote].filter(([, refs]) => refs.some((r) => r.workbook === workbook && r.sheet?.toLowerCase() === from.toLowerCase())).map(([note]) => note);
		let changed = 0;
		for (const path of notes) {
			const note = vault.getFileByPath(path);
			if (!note) continue;
			// Inside a link's or cell value's target: "Book.xlsx#Sheet!A1" or "#'Sheet'!A1".
			const fix = (spec: string) => {
				const hash = spec.indexOf("#");
				if (hash < 0 || metadataCache.getFirstLinkpathDest(spec.slice(0, hash).trim(), path)?.path !== workbook) return spec;
				const rest = spec.slice(hash + 1), bang = rest.lastIndexOf("!");
				if (bang < 0) return spec;
				const sheet = rest.slice(0, bang), quoted = /^'.*'$/.test(sheet);
				if (sheet.replace(/^'(.*)'$/, "$1").replace(/''/g, "'").toLowerCase() !== from.toLowerCase()) return spec;
				const name = quoted || to.includes("'") ? `'${to.replace(/'/g, "''")}'` : to;
				return `${spec.slice(0, hash + 1)}${name}${rest.slice(bang)}`;
			};
			let did = false;
			await vault.process(note, (text) => {
				const out = relinked(text, to, fix);
				did = out !== text;
				return out;
			});
			if (did) {
				changed++;
				// Until the note is looked at again, so that undoing at once finds it.
				this.byNote.set(path, (this.byNote.get(path) ?? []).map((r) => (r.workbook === workbook && r.sheet?.toLowerCase() === from.toLowerCase() ? { ...r, sheet: to } : r)));
			}
		}
		return changed;
	}

	/** A note got another path: what it points at is kept until it's read again. */
	renameNote(from: string, note: TFile): void {
		const refs = this.byNote.get(from), to = note.path;
		if (!refs) return;
		this.byNote.delete(from);
		this.files.delete(from);
		this.files.set(to, note);
		const moved = refs.map((r) => ({ ...r, note: to }));
		this.byNote.set(to, moved);
		// From its new folder, a value can find another workbook of that name.
		for (const r of moved) this.keep(note, r);
		this.update();
		this.plugin.refreshMarks();
	}

	/** Notes whose `cell:` values may need another path: each workbook as they write it, and the file that is. */
	private moved = new Map<TFile, Map<string, TFile>>();
	private queued = false;

	/** Notes that a value in a note means a workbook, whatever its name finds by now. What it meant first counts. */
	private hold(note: TFile, book: string, file: TFile): void {
		const books = this.moved.get(note) ?? new Map<string, TFile>();
		if (!books.has(book)) this.moved.set(note, books.set(book, file));
	}

	/** Holds a value that finds another workbook now than the one it was for, if that's still there. */
	private keep(note: TFile, r: NoteRef, taken?: Set<TFile>): void {
		if (!r.book) return;
		const { metadataCache, vault } = this.plugin.app, finds = metadataCache.getFirstLinkpathDest(r.book, note.path);
		if (finds?.path === r.workbook || (taken && !(finds && taken.has(finds)))) return;
		const file = vault.getFileByPath(r.workbook);
		if (file) this.hold(note, r.book, file);
	}

	/** The files that moved since the notes' values were last checked for having found one of them by mistake. */
	private arrived = new Set<TFile>();

	private checkArrived(): void {
		const arrived = this.arrived, names = new Set([...arrived].map((f) => f.name.toLowerCase()));
		this.arrived = new Set();
		for (const [path, refs] of this.byNote) {
			const note = this.files.get(path);
			for (const r of refs) if (note && r.book && names.has(r.book.slice(r.book.lastIndexOf("/") + 1).toLowerCase())) this.keep(note, r, arrived);
		}
		this.update();
	}

	/**
	 * After a workbook is moved or renamed, `cell:` values in notes that no longer find theirs are given its path; Obsidian
	 * does this for links, but doesn't look inside code.
	 */
	moveWorkbook(from: string, file: TFile): void {
		// Noted at once: the notes are gone through again soon, and by then these values point at nothing.
		for (const [path, refs] of this.byNote) {
			const note = this.files.get(path);
			for (const r of refs) {
				if (r.workbook !== from) continue;
				r.workbook = file.path;
				if (r.book && note) this.hold(note, r.book, file);
			}
		}
		this.update();
		// It may have taken the name of another. Looked at once for all that move at once: a folder can hold hundreds.
		if (!this.arrived.size) queueMicrotask(() => this.checkArrived());
		this.arrived.add(file);
	}

	/** Rewrites the notes held, all that moved at once together. */
	private update(): void {
		if (!this.moved.size || this.queued) return;
		this.queued = true;
		const { metadataCache, vault, fileManager } = this.plugin.app;
		const { updateQueue } = fileManager as unknown as { updateQueue?: { queue?: (run: () => Promise<void>) => Promise<void> } };
		// Obsidian puts links' new text where they were before the move, so a note mustn't change until it's done: its own
		// queue waits for that, and for its question whether to update links. It isn't in the public API; without it, notes with links are left.
		const after = typeof updateQueue?.queue === "function";
		const run = async () => {
			const found = new Set<TFile>(), names = new Map<string, number>();
			for (const f of vault.getFiles()) names.set(f.name.toLowerCase(), (names.get(f.name.toLowerCase()) ?? 0) + 1);
			let changed = 0, failed: Error | undefined;
			// Notes held while this runs come after these, also one that's been done.
			for (const note of this.moved.keys()) {
				const cache = metadataCache.getFileCache(note);
				if (vault.getFileByPath(note.path) !== note || (!after && (cache?.links?.length || cache?.embeds?.length || cache?.frontmatterLinks?.length))) {
					this.moved.delete(note);
					continue;
				}
				try {
					if (await this.rewrite(note, (f) => names.get(f.name.toLowerCase()) === 1, found)) changed++;
				} catch (e) {
					this.moved.delete(note);
					failed ??= e instanceof Error ? e : new Error(String(e));
				}
			}
			this.queued = false;
			if (changed) new Notice(`Updated cell values in ${changed === 1 ? "1 note" : `${changed} notes`} to find ${found.size === 1 ? [...found][0]!.name : `${found.size} workbooks`}.`);
			if (failed) throw failed;
		};
		(after ? updateQueue.queue!(run) : Promise.resolve().then(run)).catch((e: Error) => {
			new Notice(`Couldn't update the cell values in some notes: ${e.message}`);
		});
	}

	/** Gives a note's `cell:` values the workbooks' paths, where they don't find them any more. */
	private async rewrite(note: TFile, alone: (f: TFile) => boolean, found: Set<TFile>): Promise<boolean> {
		const { metadataCache, vault } = this.plugin.app;
		let did = false;
		await vault.process(note, (text) => {
			const books = this.moved.get(note) ?? new Map<string, TFile>(), now = new Map<string, string>();
			this.moved.delete(note);
			for (const [book, file] of books) {
				if (!isSheetFile(file) || metadataCache.getFirstLinkpathDest(book, note.path) === file) continue;
				// A path stays a path, and a name on its own a name if no other file has it. Not a path from the note's folder:
				// that would point at nothing once the note moves. A # or ` in it would end it early.
				const path = !book.includes("/") && alone(file) && metadataCache.getFirstLinkpathDest(file.name, note.path) === file ? file.name : file.path;
				if (!/[#`]/.test(path)) now.set(book, path);
			}
			if (!now.size) return text;
			// All at once, as two workbooks can have swapped names.
			const out = relinked(text, "", (spec) => {
				const hash = spec.indexOf("#"), book = spec.slice(0, Math.max(hash, 0)).trim(), path = now.get(book);
				if (path === undefined) return spec;
				found.add(books.get(book)!);
				return `${path}${spec.slice(hash)}`;
			}, true);
			did = out !== text;
			// Until the note is read again, so that moving one again at once finds it.
			for (const r of this.byNote.get(note.path) ?? []) {
				const path = r.book && now.get(r.book);
				if (path) Object.assign(r, { workbook: books.get(r.book!)!.path, book: path });
			}
			return out;
		});
		return did;
	}

	/** Whether any note points at a workbook's cells. */
	pointAt(workbook: string): boolean {
		return [...this.byNote.values()].some((refs) => refs.some((r) => r.workbook === workbook));
	}

	/** Notes pointing at cells of one sheet, keyed by cell reference. */
	refsFor(workbook: string, sheet: string, firstSheet: string): Map<string, string[]> {
		const out = new Map<string, string[]>();
		for (const refs of this.byNote.values()) {
			for (const r of refs) {
				if (r.workbook !== workbook || (r.sheet ?? firstSheet).toLowerCase() !== sheet.toLowerCase()) continue;
				const notes = out.get(r.ref) ?? [];
				if (!notes.includes(r.note)) notes.push(r.note);
				out.set(r.ref, notes);
			}
		}
		return out;
	}
}
