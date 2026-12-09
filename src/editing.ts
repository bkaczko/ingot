import { Notice, TFile } from "obsidian";
import { isEngineGap, resultEdits, toFileFormula } from "./calc";
import { CalcClient, CalcTimeout } from "./calc-client";
import { CellEdit, applyEdits } from "./xlsx-write";
import { CellValue, parseA1 } from "./xlsx";
import type IngotPlugin from "./main";
import { isCsv, readSheetFile, writeSheetFile } from "./files";

const parseXml = (xml: string): Document => new DOMParser().parseFromString(xml, "text/xml");
const serialize = (doc: Document): string => new XMLSerializer().serializeToString(doc);

/** Saves kept per workbook for undo. Each is a full copy of the file, so the list is short. */
const UNDO_DEPTH = 20;

/**
 * Applies cell edits to .xlsx (and .csv) files: recalculates with IronCalc in a worker, then saves only the changed cells. Edits to
 * the same file run one at a time, in order. A workbook too heavy to recalculate in time is still edited; the file then
 * asks the spreadsheet app to recalculate when it opens it.
 */
export class WorkbookEditor {
	private calcs = new Map<string, { mtime: number; client: CalcClient }>();
	/** Workbooks whose recalculation timed out this session; edits to them skip it. */
	private tooSlow = new Set<string>();
	private undoStack = new Map<string, Uint8Array[]>();
	private redoStack = new Map<string, Uint8Array[]>();
	/** A fingerprint of each file as Ingot last saved it, to tell when it's changed outside Ingot since. */
	private written = new Map<string, number>();
	private queue: Promise<unknown> = Promise.resolve();

	constructor(private plugin: IngotPlugin) {}

	/** Sets a cell as if typed: "12", "Groceries", "=SUM(B2:B4)", or "" to clear it. */
	edit(file: TFile, sheet: string, ref: string, input: string): Promise<void> {
		return this.editMany(file, sheet, [{ ref, input }]);
	}

	/** Sets several cells of one sheet as if typed (a paste, a cleared range, a fill), as one save and one undo step. */
	editMany(file: TFile, sheet: string, inputs: CellInput[]): Promise<void> {
		return this.enqueue(() => this.apply(file, sheet, inputs));
	}

	undo(file: TFile): Promise<boolean> {
		return this.enqueue(() => this.restore(file, this.undoStack, this.redoStack));
	}

	redo(file: TFile): Promise<boolean> {
		return this.enqueue(() => this.restore(file, this.redoStack, this.undoStack));
	}

	/** Puts back the file saved on top of `from`, keeping the current one on `to` so the step can be reversed. False if there's nothing to put back. */
	private async restore(file: TFile, from: Map<string, Uint8Array[]>, to: Map<string, Uint8Array[]>): Promise<boolean> {
		if (!from.get(file.path)?.length) return false;
		// Putting back an old copy would undo a change made outside Ingot (Sync, another app), so the steps go instead.
		if (await this.changedOutside(file)) {
			new Notice(`${file.basename} changed outside Ingot, so there's nothing to ${from === this.undoStack ? "undo" : "redo"}.`);
			return true; // the user's been told, so not "Nothing to undo" as well
		}
		const prev = from.get(file.path)!.pop()!;
		push(to, file.path, await readSheetFile(this.plugin.app.vault, file));
		this.forget(file.path);
		await this.write(file, prev);
		return true;
	}

	/** Saves a whole new copy of a file (a structural change such as inserted rows) as one undo step. */
	replace(file: TFile, make: (before: Uint8Array) => Promise<Uint8Array>): Promise<void> {
		return this.enqueue(async () => {
			await this.changedOutside(file);
			const before = await readSheetFile(this.plugin.app.vault, file);
			const after = await make(before);
			this.forget(file.path);
			this.saved(file.path, before);
			await this.write(file, after);
		});
	}

	/** Saves the file and notes what it now holds. */
	private async write(file: TFile, bytes: Uint8Array): Promise<void> {
		const { vault } = this.plugin.app;
		await writeSheetFile(vault, file, bytes);
		this.written.set(file.path, fingerprint(new Uint8Array(await vault.readBinary(file))));
	}

	/** Whether the file differs from what Ingot last saved; if so its undo and redo steps are dropped, as they'd undo that change. */
	private async changedOutside(file: TFile): Promise<boolean> {
		const last = this.written.get(file.path);
		if (last === undefined) return false;
		if (fingerprint(new Uint8Array(await this.plugin.app.vault.readBinary(file))) === last) return false;
		this.undoStack.delete(file.path);
		this.redoStack.delete(file.path);
		this.written.delete(file.path);
		return true;
	}

	private saved(path: string, before: Uint8Array): void {
		push(this.undoStack, path, before);
		this.redoStack.delete(path);
	}

	forget(path: string): void {
		this.calcs.get(path)?.client.terminate();
		this.calcs.delete(path);
	}

	/** Lets go of everything kept for a deleted file: its recalculation worker and its undo steps. */
	drop(path: string): void {
		this.forget(path);
		this.undoStack.delete(path);
		this.redoStack.delete(path);
		this.written.delete(path);
	}

	/** Carries a renamed file's undo steps over to its new path. */
	rename(oldPath: string, path: string): void {
		this.forget(oldPath);
		for (const stack of [this.undoStack, this.redoStack]) {
			const steps = stack.get(oldPath);
			stack.delete(oldPath);
			if (steps) stack.set(path, steps);
		}
		const last = this.written.get(oldPath);
		this.written.delete(oldPath);
		if (last !== undefined) this.written.set(path, last);
	}

	clear(): void {
		for (const path of [...this.calcs.keys()]) this.forget(path);
		this.undoStack.clear();
		this.redoStack.clear();
		this.written.clear();
	}

	private enqueue<T>(job: () => Promise<T>): Promise<T> {
		const run = this.queue.then(job, job);
		this.queue = run.catch(() => undefined);
		return run;
	}

	private async apply(file: TFile, sheet: string, inputs: CellInput[]): Promise<void> {
		for (const { ref } of inputs) if (!parseA1(ref)) throw new Error(`"${ref}" isn't a cell reference.`);
		const { vault } = this.plugin.app;
		await this.changedOutside(file);
		const before = await readSheetFile(vault, file);
		const wb = await this.plugin.workbooks.get(file);
		const target = wb.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase());
		if (!target) throw new Error(`No sheet named "${sheet}".`);
		// Clearing a cell that's already empty changes nothing.
		const todo = inputs.map((i) => ({ ...i, input: i.input.trim() })).filter((i) => i.input !== "" || target.cells.has(i.ref) || !!i.style);
		if (!todo.length) return;
		const typed = new Set(todo.map((i) => i.ref));
		// A CSV file's cells have no formats; the decimals a number was read with ("12.50") don't carry over to what's typed.
		const styleFor = (t: CellInput) => (t.style !== undefined ? { style: t.style } : isCsv(file) ? { style: 0 } : {});

		const edits: CellEdit[] = [];
		let recalculated = false;
		let stale = false;
		if (!this.tooSlow.has(file.path)) {
			try {
				// The calculator mirrors the file; reload it if the file changed outside Ingot.
				let entry = this.calcs.get(file.path);
				if (!entry || entry.mtime !== file.stat.mtime || entry.client.dead) {
					this.forget(file.path);
					entry = { mtime: file.stat.mtime, client: new CalcClient() };
					this.calcs.set(file.path, entry);
					await entry.client.load(wb);
				}
				const r = await entry.client.set(target.name, todo.map(({ ref, input }) => ({ ref, input })));
				let unknown = false;
				todo.forEach((t, i) => {
					const v = r.values?.[i];
					const e = { ...editFor(target.name, t.ref, t.input, v?.value ?? null, !!v?.isError), ...styleFor(t) };
					unknown ||= e.formula !== undefined && e.value === null && !!v?.isError;
					edits.push(e);
				});
				// A formula IronCalc can't calculate: saved without a result, and the spreadsheet app fills it in.
				if (unknown) new Notice("Ingot can't calculate a formula here yet. It's saved, and your spreadsheet app will calculate it when it next opens the file.");
				const results = resultEdits(r.changed ?? [], wb, (s, cell) => s === target.name && typed.has(cell));
				edits.push(...results.edits);
				stale = results.stale;
				recalculated = true;
			} catch (e) {
				this.forget(file.path);
				edits.length = 0;
				if (e instanceof CalcTimeout) {
					this.tooSlow.add(file.path);
					new Notice(`${file.basename} is too heavy for Ingot to recalculate. Your edits are saved; totals here may be out of date until the file is opened in a spreadsheet app.`, 12000);
				} else {
					new Notice(`Ingot couldn't recalculate ${file.basename} (${(e as Error).message}). Your edit is saved without recalculating.`);
				}
			}
		}
		if (!recalculated) for (const t of todo) edits.push({ ...editFor(target.name, t.ref, t.input, parseTyped(t.input), false), ...styleFor(t) });

		let after: Uint8Array;
		try {
			after = await applyEdits(before, edits, parseXml, serialize, { recalcOnOpen: !recalculated || stale });
		} catch (e) {
			this.forget(file.path); // the calculator already took the edit
			throw e;
		}
		this.saved(file.path, before);
		await this.write(file, after);
		const entry = this.calcs.get(file.path);
		if (entry) entry.mtime = file.stat.mtime;
	}
}

export interface CellInput {
	ref: string;
	/** As typed: "12", "Groceries", "=SUM(B2:B4)", or "" to clear. */
	input: string;
	/** A format from the file's style list to give the cell (pasting cells copied in the same workbook). */
	style?: number;
}

/** FNV-1a over the bytes, with the length: enough to tell one saved copy of a file from another. */
function fingerprint(bytes: Uint8Array): number {
	let h = 0x811c9dc5 ^ bytes.length;
	for (let i = 0; i < bytes.length; i++) h = Math.imul(h ^ bytes[i]!, 0x01000193);
	return h >>> 0;
}

function push(stacks: Map<string, Uint8Array[]>, path: string, bytes: Uint8Array): void {
	const stack = stacks.get(path) ?? [];
	stack.push(bytes);
	if (stack.length > UNDO_DEPTH) stack.shift();
	stacks.set(path, stack);
}

/** The edit for the typed cell itself. */
function editFor(sheet: string, ref: string, typed: string, value: CellValue, isError: boolean): CellEdit {
	if (typed === "") return { sheet, ref, value: null };
	if (!typed.startsWith("=")) return { sheet, ref, value };
	const unknown = isError && isEngineGap(value, null);
	return { sheet, ref, formula: toFileFormula(typed.slice(1)), value: unknown ? null : value };
}

/** A typed value without the calculator: numbers, TRUE/FALSE, or text. Formulas are saved without a result. */
function parseTyped(typed: string): CellValue {
	if (typed === "" || typed.startsWith("=")) return null;
	if (/^-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(typed)) return Number(typed.replace(/,/g, ""));
	if (/^(true|false)$/i.test(typed)) return typed.toLowerCase() === "true";
	return typed;
}
