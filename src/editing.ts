import { Notice, TFile } from "obsidian";
import { isEngineGap, resultEdits, toFileFormula } from "./calc";
import { CalcClient, CalcTimeout } from "./calc-client";
import { CellEdit, applyEdits } from "./xlsx-write";
import { CellValue, parseA1 } from "./xlsx";
import type IngotPlugin from "./main";

const parseXml = (xml: string): Document => new DOMParser().parseFromString(xml, "text/xml");
const serialize = (doc: Document): string => new XMLSerializer().serializeToString(doc);

/** Saves kept per workbook for undo. Each is a full copy of the file, so the list is short. */
const UNDO_DEPTH = 20;

/**
 * Applies cell edits to .xlsx files: recalculates with IronCalc in a worker, then saves only the changed cells. Edits to
 * the same file run one at a time, in order. A workbook too heavy to recalculate in time is still edited; the file then
 * asks the spreadsheet app to recalculate when it opens it.
 */
export class WorkbookEditor {
	private calcs = new Map<string, { mtime: number; client: CalcClient }>();
	/** Workbooks whose recalculation timed out this session; edits to them skip it. */
	private tooSlow = new Set<string>();
	private undoStack = new Map<string, Uint8Array[]>();
	private queue: Promise<unknown> = Promise.resolve();

	constructor(private plugin: IngotPlugin) {}

	/** Sets a cell as if typed: "12", "Groceries", "=SUM(B2:B4)", or "" to clear it. */
	edit(file: TFile, sheet: string, ref: string, input: string): Promise<void> {
		return this.enqueue(() => this.apply(file, sheet, ref, input));
	}

	undo(file: TFile): Promise<boolean> {
		return this.enqueue(async () => {
			const prev = this.undoStack.get(file.path)?.pop();
			if (!prev) return false;
			this.forget(file.path);
			await this.plugin.app.vault.modifyBinary(file, toArrayBuffer(prev));
			return true;
		});
	}

	forget(path: string): void {
		this.calcs.get(path)?.client.terminate();
		this.calcs.delete(path);
	}

	clear(): void {
		for (const path of [...this.calcs.keys()]) this.forget(path);
		this.undoStack.clear();
	}

	private enqueue<T>(job: () => Promise<T>): Promise<T> {
		const run = this.queue.then(job, job);
		this.queue = run.catch(() => undefined);
		return run;
	}

	private async apply(file: TFile, sheet: string, ref: string, input: string): Promise<void> {
		if (!parseA1(ref)) throw new Error(`"${ref}" isn't a cell reference.`);
		const { vault } = this.plugin.app;
		const before = new Uint8Array(await vault.readBinary(file));
		const wb = await this.plugin.workbooks.get(file);
		const target = wb.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase());
		if (!target) throw new Error(`No sheet named "${sheet}".`);
		const old = target.cells.get(ref);
		const trimmed = input.trim();
		if (trimmed === "" && !old) return; // clearing an empty cell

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
				const r = await entry.client.set(target.name, ref, input);
				edits.push(editFor(target.name, ref, trimmed, r.value ?? null, !!r.isError));
				const results = resultEdits(r.changed ?? [], wb, (s, cell) => s === target.name && cell === ref);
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
		if (!recalculated) edits.push(editFor(target.name, ref, trimmed, parseTyped(trimmed), false));

		let after: Uint8Array;
		try {
			after = await applyEdits(before, edits, parseXml, serialize, { recalcOnOpen: !recalculated || stale });
		} catch (e) {
			this.forget(file.path); // the calculator already took the edit
			throw e;
		}
		const stack = this.undoStack.get(file.path) ?? [];
		stack.push(before);
		if (stack.length > UNDO_DEPTH) stack.shift();
		this.undoStack.set(file.path, stack);
		await vault.modifyBinary(file, toArrayBuffer(after));
		const entry = this.calcs.get(file.path);
		if (entry) entry.mtime = file.stat.mtime;
	}
}

/** The edit for the typed cell itself. */
function editFor(sheet: string, ref: string, typed: string, value: CellValue, isError: boolean): CellEdit {
	if (typed === "") return { sheet, ref, value: null };
	if (!typed.startsWith("=")) return { sheet, ref, value };
	// A formula IronCalc can't calculate: save it without a result, and the spreadsheet app fills it in.
	const unknown = isError && isEngineGap(value, null);
	if (unknown) new Notice("Ingot can't calculate this formula yet. It's saved, and your spreadsheet app will calculate it when it next opens the file.");
	return { sheet, ref, formula: toFileFormula(typed.slice(1)), value: unknown ? null : value };
}

/** A typed value without the calculator: numbers, TRUE/FALSE, or text. Formulas are saved without a result. */
function parseTyped(typed: string): CellValue {
	if (typed === "" || typed.startsWith("=")) return null;
	if (/^-?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$/.test(typed)) return Number(typed.replace(/,/g, ""));
	if (/^(true|false)$/i.test(typed)) return typed.toLowerCase() === "true";
	return typed;
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}
