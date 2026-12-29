import { TFile } from "obsidian";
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
}

const CELL_CODE = /`cell:\s*([^`]+)`/gi;
/**
 * Which notes point at which cells, so the grid can mark them. Links come from Obsidian's metadata cache; `cell:` values
 * are inline code, which the cache doesn't index, so those are found by scanning the note's text.
 */
export class NoteRefIndex {
	private byNote = new Map<string, NoteRef[]>();

	constructor(private plugin: IngotPlugin) {}

	async indexAll(): Promise<void> {
		for (const f of this.plugin.app.vault.getMarkdownFiles()) await this.scan(f, false);
		this.plugin.refreshMarks();
	}

	async scan(file: TFile, notify = true, text?: string): Promise<void> {
		const { metadataCache, vault } = this.plugin.app;
		const refs: NoteRef[] = [];
		const add = (spec: string) => {
			const hash = spec.indexOf("#");
			if (hash < 0) return;
			const dest = metadataCache.getFirstLinkpathDest(spec.slice(0, hash).trim(), file.path);
			if (!isSheetFile(dest)) return;
			const t = parseTarget(spec.slice(hash + 1));
			if (t) refs.push({ note: file.path, workbook: dest.path, sheet: t.sheet, ref: `${indexToCol(t.start.col)}${t.start.row}` });
		};
		const content = text ?? await vault.cachedRead(file);
		// Links to non-markdown files must include the extension, so a note without ".xlsx" or ".csv" can't point at a cell.
		if (LINKED.test(content)) {
			const cache = metadataCache.getFileCache(file);
			for (const l of [...(cache?.links ?? []), ...(cache?.embeds ?? [])]) add(l.link);
			for (const m of withoutFences(content).matchAll(CELL_CODE)) if (m[1]) add(m[1]);
		}

		const before = JSON.stringify(this.byNote.get(file.path) ?? []);
		if (refs.length) this.byNote.set(file.path, refs);
		else this.byNote.delete(file.path);
		if (notify && before !== JSON.stringify(refs)) this.plugin.refreshMarks();
	}

	remove(path: string): void {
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
