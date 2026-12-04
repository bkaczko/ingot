import { TFile } from "obsidian";
import { indexToCol, parseTarget } from "./xlsx";
import type IngotPlugin from "./main";
import { isSheetFile } from "./files";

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
/** Fenced code blocks, where `cell:` is just text. */
const FENCED = /^(```|~~~)[^\n]*\n[\s\S]*?^\1/gm;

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
		if (/\.(xlsx|xlsm|csv|tsv)/i.test(content)) {
			const cache = metadataCache.getFileCache(file);
			for (const l of [...(cache?.links ?? []), ...(cache?.embeds ?? [])]) add(l.link);
			for (const m of content.replace(FENCED, "").matchAll(CELL_CODE)) if (m[1]) add(m[1]);
		}

		const before = JSON.stringify(this.byNote.get(file.path) ?? []);
		if (refs.length) this.byNote.set(file.path, refs);
		else this.byNote.delete(file.path);
		if (notify && before !== JSON.stringify(refs)) this.plugin.refreshMarks();
	}

	remove(path: string): void {
		if (this.byNote.delete(path)) this.plugin.refreshMarks();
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
