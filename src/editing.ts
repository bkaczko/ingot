import { Notice, TFile } from "obsidian";
import { type ArrayResult, RANDOM, type Recalculated, VOLATILE, withTable, completeFormula, inputFor, isEngineGap, isOwnError, movedEdits, resultEdits, roundsDifferently, toFileFormula } from "./calc";
import { CalcClient, CalcTimeout } from "./calc-client";
import { ChangedMeanwhile, fingerprint, guarded, onNewest } from "./newest";
import { CellEdit, applyEdits, stampSaved } from "./xlsx-write";
import { forgetLabels, CellValue, Workbook, parseA1, readWorkbook, styleIndex } from "./xlsx";
import type IngotPlugin from "./main";
import { csvStyle, isCsv, isOdsFile, readSheetFile, setSavePassword, writeSheetFile } from "./files";
import { parseXml, serializeXml as serialize } from "./xml";
import { CsvStyle, CsvWidths, csvWidths, shiftShort, withoutAdded } from "./csv";
import { legacyIntersect } from "./file-formula";
import { Shift, parseRefBody, upperRefs } from "./refs";
import { saveResults } from "./structure";
import { boolText, formatNumber } from "./format";
import { applyNumberFormats, cellFormats, type RichRun } from "./styles";
import { Typed, isFractionFormat, isPercentFormat, typedValue } from "./typed";

/** Saves kept per workbook for undo, as many as Excel keeps. */
const UNDO_DEPTH = 100;
/** Each is a full copy of the file, so a big workbook keeps fewer: at most this many bytes, and always the last 20. */
const UNDO_BYTES = 256 * 1024 * 1024;
const UNDO_KEPT = 20;

/** A file as it was, and the size a CSV file had (see csvSizes). */
interface Step {
	bytes: Uint8Array;
	own?: CsvWidths;
	/** Putting it back moves rows or columns. */
	moves?: boolean;
}

/** Looks at what a cell just typed in comes to, `evaluate` working formulas out with it there: why it isn't saved, or null. */
export type Judge = (value: CellValue, isError: boolean, evaluate: (formulas: string[]) => Promise<CellValue[] | null>) => Promise<string | null>;

/** Whether a formula typed over another is that one changed, not a new one: it has the old one in it, or half of it or more is as it was. */
function edited(was: string, now: string): boolean {
	if (now.includes(was)) return true;
	const short = Math.min(was.length, now.length);
	let a = 0, z = 0;
	while (a < short && was[a] === now[a]) a++;
	while (z < short - a && was[was.length - 1 - z] === now[now.length - 1 - z]) z++;
	return (a + z) * 2 >= Math.max(was.length, now.length);
}

/** What's typed isn't saved, as the cell's own check doesn't let it in. */
export class Refused extends Error {}

/**
 * Applies cell edits to .xlsx (and .csv) files: recalculates with IronCalc in a worker, then saves only the changed cells. Edits to
 * the same file run one at a time, in order. A workbook too heavy to recalculate in time is still edited; the file then
 * asks the spreadsheet app to recalculate when it opens it.
 */
export class WorkbookEditor {
	private calcs = new Map<string, CalcEntry>();
	/** Workbooks whose recalculation timed out this session; edits to them skip it. */
	private tooSlow = new Set<string>();
	private undoStack = new Map<string, Step[]>();
	private redoStack = new Map<string, Step[]>();
	/** A fingerprint of each file as Ingot last saved it, to tell when it's changed outside Ingot since. */
	private written = new Map<string, number>();
	/** Each CSV file's own size, before typing here added to it. */
	private csvSizes = new Map<string, CsvWidths>();
	/** How each CSV file is written, which a file that's been emptied no longer shows. */
	private csvStyles = new Map<string, CsvStyle>();
	private queue: Promise<unknown> = Promise.resolve();
	private jobs = 0;
	/** The file `replace` is making a new copy of, and what it held. */
	private changing: { file: TFile; before: Uint8Array } | null = null;
	/** Per file, changes that move rows or columns: those waiting to be saved, and how many have been. */
	private moves = new Map<string, { waiting: number; done: number }>();

	constructor(private plugin: IngotPlugin) {}

	/** Sets a cell as if typed: "12", "Groceries", "=SUM(B2:B4)", or "" to clear it. */
	edit(file: TFile, sheet: string, ref: string, input: string, judge?: Judge): Promise<void> {
		return this.enqueue(() => this.apply(file, sheet, [{ ref, input }], undefined, undefined, judge));
	}

	/**
	 * Works out formulas (conditional formatting's) in the workbook's calculator, starting it if need be. Null when it
	 * can't: the workbook is too slow to calculate, the engine failed, or `wb`, read when the file was saved at `mtime`,
	 * isn't what's in the file any more (the calculator would go on from it, and the next edit's results be wrong).
	 */
	async evaluate(file: TFile, wb: Workbook, mtime: number, formulas: string[], sheet?: string): Promise<CellValue[] | null> {
		if (this.tooSlow.has(file.path) || !formulas.length || mtime !== file.stat.mtime) return null;
		let entry = this.calcs.get(file.path);
		try {
			if (!entry || entry.mtime !== file.stat.mtime || entry.client.dead) {
				this.forget(file.path);
				entry = { mtime: file.stat.mtime, client: new CalcClient() };
				this.calcs.set(file.path, entry);
				await (entry.ready = loadCalc(entry, wb));
			}
			return (await entry.client.evaluate(formulas, sheet)).results ?? null;
		} catch {
			// An edit may have stopped this calculator and started its own meanwhile, which stays.
			if (this.calcs.get(file.path) === entry) this.forget(file.path);
			return null;
		}
	}

	/**
	 * As Excel does when it opens a file: works out again the formulas that use TODAY() or NOW(), and those that depend
	 * on them, and puts their results in `wb` to be shown. Nothing is saved. Only cells IronCalc agreed with as the file
	 * was saved change. True when some did.
	 */
	freshen(file: TFile, wb: Workbook): Promise<boolean> {
		if (wb.csv || wb.date1904 || freshened.has(wb) || this.tooSlow.has(file.path)) return Promise.resolve(false);
		freshened.add(wb);
		const now = heldAt(wb);
		if (now === null) return Promise.resolve(false);
		return this.enqueue(async () => {
			if ((await this.plugin.workbooks.get(file)) !== wb) return false;
			// A calculator already started (for conditional formatting, say) went on from the file's moment to now as it
			// started: its results are the ones to show.
			const had = this.calcs.get(file.path);
			let changed: Recalculated[];
			if (had && had.mtime === file.stat.mtime && !had.client.dead) {
				try {
					await had.ready;
				} catch {
					return false;
				}
				if (this.calcs.get(file.path) !== had || !had.fresh) return false;
				changed = had.fresh;
			} else changed = [];
			try {
				if (!had || this.calcs.get(file.path) !== had || had.mtime !== file.stat.mtime || had.client.dead) {
					this.forget(file.path);
					const entry: CalcEntry = { mtime: file.stat.mtime, client: new CalcClient() };
					this.calcs.set(file.path, entry);
					await entry.client.load(wb, now);
					changed = (await entry.client.thaw()).changed ?? [];
					entry.fresh = changed;
				}
				let any = false;
				for (const c of changed) {
					const cell = c.trusted ? wb.sheets.find((s) => s.name === c.sheet)?.cells.get(c.ref) : undefined;
					if (!cell) continue;
					cell.value = c.value;
					cell.text = typeof c.value === "number" ? formatNumber(c.value, wb.styles?.[cell.style ?? 0]?.fmt ?? "General", wb.date1904) : typeof c.value === "boolean" ? boolText(c.value) : c.value ?? "";
					any = true;
				}
				if (any) for (const s of wb.sheets) forgetLabels(s);
				return any;
			} catch (e) {
				this.forget(file.path);
				if (e instanceof CalcTimeout) this.tooSlow.add(file.path);
				return false;
			}
		});
	}

	/** Sets several cells of one sheet as if typed (a paste, a cleared range, a fill), as one save and one undo step. */
	editMany(file: TFile, sheet: string, inputs: CellInput[], check?: (wb: Workbook) => void, also?: (bytes: Uint8Array) => Promise<Uint8Array>): Promise<void> {
		return this.enqueue(() => this.apply(file, sheet, inputs, check, also));
	}

	/** The newest undo step of a file, to join later steps to with joinSteps. */
	lastStep(path: string): object | undefined {
		const stack = this.undoStack.get(path);
		return stack?.[stack.length - 1];
	}

	/** Makes the steps saved after `step` part of it, so that one undo takes them all back. */
	joinSteps(path: string, step: object | undefined): void {
		const stack = this.undoStack.get(path);
		// Only the one step just after it: a save from elsewhere in between stays a step of its own.
		const i = step && stack ? stack.indexOf(step as Step) : -1;
		if (i >= 0 && i === stack!.length - 2) stack!.pop();
	}

	undo(file: TFile): Promise<boolean> {
		return this.restoring(file, this.undoStack, this.redoStack);
	}

	redo(file: TFile): Promise<boolean> {
		return this.restoring(file, this.redoStack, this.undoStack);
	}

	/** A save is under way or waiting, so what's on screen may be about to change. */
	get busy(): boolean {
		return this.jobs > 0;
	}

	/** How many times rows or columns of a file have moved; null while they're about to. */
	layout(path: string, soFar = false): number | null {
		const m = this.moves.get(path);
		return m?.waiting && !soFar ? null : m?.done ?? 0;
	}

	/** Runs a job that moves rows or columns. It calls `landing` just before it saves. */
	private async moving<T>(path: string, job: (landing: () => void) => Promise<T>): Promise<T> {
		const m = this.moves.get(path) ?? { waiting: 0, done: 0 };
		this.moves.set(path, m);
		m.waiting++;
		let landed = false;
		try {
			// Once, though a save redone on a newer copy of the file gets here again.
			return await this.enqueue(() => job(() => { if (!landed) m.done++; landed = true; }));
		} catch (e) {
			if (landed) m.done--;
			throw e;
		} finally {
			m.waiting--;
		}
	}

	private restoring(file: TFile, from: Map<string, Step[]>, to: Map<string, Step[]>): Promise<boolean> {
		// Which step it will be isn't known until the saves ahead of it are done.
		const run = (landing?: () => void) => this.restore(file, from, to, landing);
		return this.layout(file.path) === null || from.get(file.path)?.some((s) => s.moves) ? this.moving(file.path, run) : this.enqueue(() => run());
	}

	/** Puts back the file saved on top of `from`, keeping the current one on `to` so the step can be reversed. False if there's nothing to put back. */
	private async restore(file: TFile, from: Map<string, Step[]>, to: Map<string, Step[]>, landing?: () => void): Promise<boolean> {
		if (!from.get(file.path)?.length) return false;
		// Putting back an old copy would undo a change made outside Ingot (Sync, another app), so the steps go instead.
		const was = await this.onDisk(file);
		const outside = () => {
			new Notice(`${file.basename} changed outside Ingot, so there's nothing to ${from === this.undoStack ? "undo" : "redo"}.`);
			return true; // the user's been told, so not "Nothing to undo" as well
		};
		if (await this.changedOutside(file)) return outside();
		const stack = from.get(file.path)!;
		const step = stack[stack.length - 1]!;
		const current: Step = { bytes: await this.snapshot(file, await readSheetFile(this.plugin.app.vault, file)), own: this.csvSizes.get(file.path), moves: step.moves };
		// Notes follow a sheet's name back, too.
		const names = async () => (this.plugin.noteRefs.pointAt(file.path) ? (await this.plugin.workbooks.get(file)).sheets.map((s) => s.name) : []);
		const had = await names();
		this.forget(file.path);
		if (step.moves) landing?.();
		try {
			await this.write(file, step.bytes, was);
		} catch (e) {
			if (e instanceof ChangedMeanwhile && await this.changedOutside(file)) return outside();
			throw e;
		}
		if (step.own) this.csvSizes.set(file.path, step.own);
		else this.csvSizes.delete(file.path);
		// Only once it's saved, so that a step that couldn't be saved can be tried again.
		stack.pop();
		push(to, file.path, current);
		try {
			const now = await names(), at = now.findIndex((n, i) => n !== had[i]);
			if (now.length === had.length && at >= 0 && now.every((n, i) => i === at || n === had[i])) await this.plugin.noteRefs.renameSheet(file.path, had[at]!, now[at]!);
		} catch {
			// The file is back as it was; a link that didn't follow says so itself.
		}
		return true;
	}

	/**
	 * A workbook after a change to its cells made outside the usual editing (merging empties cells), with the results of
	 * the formulas the change affects worked out again. A formula IronCalc can't work out keeps its value.
	 */
	recalculated(before: Uint8Array, after: Uint8Array): Promise<Uint8Array> {
		return this.reworked(before, after);
	}

	/**
	 * A workbook just given hidden rows, or shown again, with the results of the formulas that leave hidden rows out
	 * (SUBTOTAL 101-111, AGGREGATE) and of those that read them worked out again, as Excel does on Hide.
	 */
	async afterHiding(bytes: Uint8Array): Promise<Uint8Array> {
		return this.changing ? this.reworked(this.changing.before, bytes, undefined, /\b(?:SUBTOTAL|AGGREGATE)\s*\(/i) : bytes;
	}

	/**
	 * A workbook after a change to the whole file (rows moved, a sheet deleted), with its formulas' results worked out
	 * again, as Excel does at once: left as they were, they'd show what they came to before. `from` says where a cell
	 * was before the change ("Sheet!A1"), or null for a new one; one IronCalc disagreed with the file on there keeps its
	 * value. `only`: leave it when no formula has this. A .csv file saves no results: they're worked out as it's read.
	 */
	async reworked(before: Uint8Array, after: Uint8Array, from: (sheet: string, ref: string) => string | null = (sheet, ref) => `${sheet}!${ref}`, only?: RegExp): Promise<Uint8Array> {
		const file = this.changing?.file;
		if (file && (isCsv(file) || this.tooSlow.has(file.path))) return after;
		const now = await readWorkbook(after, parseXml);
		const named = !!only && now.names.some((n) => only.test(n.formula));
		if (!now.sheets.some((s) => [...s.cells.values()].some((c) => c.formula && (!only || named || only.test(c.formula))))) return after;
		// The calculator already on the file, if there is one, knows which results it agreed with.
		const had = file ? this.calcs.get(file.path) : undefined;
		const live = had && had.mtime === file!.stat.mtime && !had.client.dead ? had : undefined;
		const mine: CalcClient[] = [];
		const load = async (wb: Workbook) => {
			const client = new CalcClient();
			mine.push(client);
			await client.load(wb, wb.date1904 ? undefined : heldAt(wb) ?? undefined);
			return client;
		};
		let working: Notice | null = null;
		const slow = window.setTimeout(() => { working = new Notice(`Recalculating ${file?.basename ?? ""}…`, 0); }, 3000);
		try {
			const [was, is] = await Promise.all([
				live ? (live.ready ?? Promise.resolve()).then(() => live.client) : readWorkbook(before, parseXml).then(load),
				load(now),
			]);
			const [a, b] = await Promise.all([was.results(false), is.results(true)]);
			const edits = movedEdits(a.changed ?? [], b.changed ?? [], now, from);
			const out = edits.length ? await saveResults(after, edits, parseXml, serialize) : after;
			// Array formulas that fill more or fewer cells now, unless Ingot and Excel didn't agree on them before.
			const trusted = new Map((a.changed ?? []).map((c) => [`${c.sheet}!${c.ref}`, c.trusted]));
			const arrays = (b.arrays ?? []).filter((x) => { if (x.big) return false; const was = from(x.sheet, x.ref); return was === null ? x.trusted : trusted.get(was) !== false; });
			return arrays.length ? await applyEdits(out, [], parseXml, serialize, { arrays }) : out;
		} catch (e) {
			if (file && e instanceof CalcTimeout) {
				this.tooSlow.add(file.path);
				new Notice(`${file.basename} is too heavy for Ingot to recalculate. Your change is saved; totals here may be out of date until the file is opened in a spreadsheet app.`, 12000);
			}
			return after;
		} finally {
			window.clearTimeout(slow);
			(working as Notice | null)?.hide();
			for (const c of mine) c.terminate();
		}
	}

	/** Saves a whole new copy of a file (formatting, or the rows or columns in `shift` inserted or deleted) as one undo step. */
	replace(file: TFile, make: (before: Uint8Array) => Promise<Uint8Array>, shift?: Shift): Promise<void> {
		const job = (landing?: () => void) => this.onNewest(file, async (was) => {
			const before = await readSheetFile(this.plugin.app.vault, file);
			const undo = await this.snapshot(file, before);
			this.changing = { file, before };
			const after = await make(before).finally(() => { this.changing = null; });
			if (after === before) return; // nothing to change, so no step to undo either
			this.forget(file.path);
			const own = shift?.axis === "col" && isCsv(file) ? await csvWidths(before, parseXml) : null;
			landing?.();
			await this.write(file, after, was, own ? (w) => ({ ...w, rows: own.rows, short: shiftShort(own.short, shift!) }) : undefined, shift);
			this.saved(file.path, undo, !!shift);
			this.csvSizes.delete(file.path);
		});
		return shift ? this.moving(file.path, job) : this.enqueue(() => job());
	}

	/**
	 * Saves the workbook with a new password, or with "" none. Not an undo step: undo and redo keep the password the
	 * workbook has now, as in Excel.
	 */
	setPassword(file: TFile, password: string): Promise<void> {
		return this.enqueue(() => this.onNewest(file, async (was) => {
			const bytes = await readSheetFile(this.plugin.app.vault, file);
			const putBack = setSavePassword(file, password);
			try {
				await this.write(file, bytes, was);
			} catch (e) {
				putBack();
				throw e;
			}
		}));
	}

	/** The file's fingerprint as it is now. */
	private async onDisk(file: TFile): Promise<number> {
		return fingerprint(new Uint8Array(await this.plugin.app.vault.readBinary(file)));
	}

	/**
	 * Runs a save of the file, given its fingerprint as it starts. A change from outside that lands before it's written
	 * would be lost under it, so the save is then worked out again on that newer copy.
	 */
	private onNewest(file: TFile, save: (was: number) => Promise<void>): Promise<void> {
		return onNewest(async () => {
			const was = await this.onDisk(file);
			await this.changedOutside(file);
			await save(was);
		}, () => this.reread(file.path));
	}

	/** Lets go of what's kept of a file's contents: its time may not have moved on yet though it changed. */
	private reread(path: string): void {
		this.forget(path);
		this.plugin.workbooks.forget(path);
		this.csvSizes.delete(path);
		this.csvStyles.delete(path);
	}

	/** Saves the file, if it still has the fingerprint `was`, and notes what it now holds. */
	private async write(file: TFile, bytes: Uint8Array, was: number, fit?: (widths: CsvWidths) => CsvWidths, shift?: Shift): Promise<void> {
		const { vault } = this.plugin.app;
		const style = isCsv(file) ? this.csvStyles.get(file.path) ?? await csvStyle(vault, file) : undefined;
		try {
			await writeSheetFile(guarded(vault, was, (now) => this.written.set(file.path, now)), file, bytes, style, fit, shift);
		} catch (e) {
			this.forget(file.path); // the calculator may already have the change
			throw e;
		}
		if (style) this.csvStyles.set(file.path, style);
	}

	/** Whether the file differs from what Ingot last saved; if so its undo and redo steps are dropped, as they'd undo that change. */
	private async changedOutside(file: TFile): Promise<boolean> {
		const last = this.written.get(file.path);
		if (last === undefined) return false;
		if (await this.onDisk(file) === last) return false;
		this.undoStack.delete(file.path);
		this.redoStack.delete(file.path);
		this.written.delete(file.path);
		this.reread(file.path);
		return true;
	}

	/**
	 * What an undo step keeps of the file: its .xlsx copy, or for an .ods file the file itself, put back as it was. An
	 * .ods file is saved by comparing, which can't take back inserted or deleted rows.
	 */
	private async snapshot(file: TFile, xlsx: Uint8Array): Promise<Uint8Array> {
		return isOdsFile(file) ? new Uint8Array(await this.plugin.app.vault.readBinary(file)) : xlsx;
	}

		private saved(path: string, before: Uint8Array, moves = false): void {
		push(this.undoStack, path, { bytes: before, own: this.csvSizes.get(path), moves });
		this.redoStack.delete(path);
	}

	forget(path: string): void {
		this.calcs.get(path)?.client.terminate();
		this.calcs.delete(path);
	}

	/** Waits for the saves under way, however they end. */
	async idle(): Promise<void> {
		await this.queue;
	}

	/** Lets go of everything kept for a deleted file: its recalculation worker and its undo steps. */
	drop(path: string): void {
		this.forget(path);
		this.undoStack.delete(path);
		this.redoStack.delete(path);
		this.written.delete(path);
		this.csvSizes.delete(path);
		this.csvStyles.delete(path);
		this.tooSlow.delete(path);
	}

	/** Carries a renamed file's undo steps over to its new path. */
	rename(oldPath: string, path: string): void {
		// Its calculator goes with it, as it may be in the middle of something.
		const calc = this.calcs.get(oldPath);
		this.calcs.delete(oldPath);
		if (calc) this.calcs.set(path, calc);
		for (const stack of [this.undoStack, this.redoStack]) {
			const steps = stack.get(oldPath);
			stack.delete(oldPath);
			if (steps) stack.set(path, steps);
		}
		this.csvSizes.delete(oldPath);
		const style = this.csvStyles.get(oldPath);
		this.csvStyles.delete(oldPath);
		// A .csv file renamed to .tsv is read as tabs from now on.
		if (style && extension(oldPath) === extension(path)) this.csvStyles.set(path, style);
		const moves = this.moves.get(oldPath);
		this.moves.delete(oldPath);
		if (moves) this.moves.set(path, moves);
		const last = this.written.get(oldPath);
		this.written.delete(oldPath);
		if (last !== undefined) this.written.set(path, last);
		// Still too slow under its new name; a new file under the old name is another workbook.
		if (this.tooSlow.delete(oldPath)) this.tooSlow.add(path);
	}

	clear(): void {
		for (const path of [...this.calcs.keys()]) this.forget(path);
		this.undoStack.clear();
		this.redoStack.clear();
		this.written.clear();
		this.csvSizes.clear();
		this.csvStyles.clear();
	}

	private enqueue<T>(job: () => Promise<T>): Promise<T> {
		this.jobs++;
		const run = this.queue.then(job, job).finally(() => { this.jobs--; });
		this.queue = run.catch(() => undefined);
		return run;
	}

	/** `check` sees the workbook once every earlier save is done, and throws to stop this one. */
	/** `also` changes the file further in the same save, e.g. moving notes along with sorted cells. */
	private apply(file: TFile, sheet: string, inputs: CellInput[], check?: (wb: Workbook) => void, also?: (bytes: Uint8Array) => Promise<Uint8Array>, judge?: Judge): Promise<void> {
		return this.onNewest(file, (was) => this.applyTo(file, was, sheet, inputs, check, also, judge));
	}

	private async applyTo(file: TFile, was: number, sheet: string, inputs: CellInput[], check?: (wb: Workbook) => void, also?: (bytes: Uint8Array) => Promise<Uint8Array>, judge?: Judge): Promise<void> {
		for (const { ref } of inputs) if (!parseA1(ref)) throw new Error(`"${ref}" isn't a cell reference.`);
		const { vault } = this.plugin.app;
		const before = await readSheetFile(vault, file);
		const undo = await this.snapshot(file, before);
		const wb = await this.plugin.workbooks.get(file);
		check?.(wb);
		const target = wb.sheets.find((s) => s.name.toLowerCase() === sheet.toLowerCase());
		if (!target) throw new Error(`No sheet named "${sheet}".`);
		// Clearing a cell that's already empty changes nothing.
		const csv = isCsv(file);
		const literal = inputs.filter((i) => i.value === undefined).map((i) => i.ref);
		const formats = !csv && literal.length && wb.styles?.some((s) => s.fmt === "@" || isFractionFormat(s.fmt) || isPercentFormat(s.fmt)) ? await cellFormats(before, target.name, literal, wb.styles, parseXml) : new Map<string, string>();
		const notFormulas: string[] = [];
		const todo = inputs.map((i): Todo => {
			const base: { ref: string; style?: number; legacy?: boolean; array?: boolean } = { ref: i.ref, style: i.style, ...(i.legacy ? { legacy: true } : {}), ...(i.array ? { array: true } : {}) };
			// A table's headings are text, as typed or shown.
			if (isHeading(wb, target.name, i.ref)) {
				const shown = typeof i.value === "number" ? formatNumber(i.value, wb.styles?.[i.style ?? 0]?.fmt ?? "General", wb.date1904) : typeof i.value === "boolean" ? String(i.value).toUpperCase() : i.value ?? (i.value === null ? "" : i.input.trim());
				return { ...base, formula: "", value: shown || null };
			}
			if (i.value !== undefined) return { ...base, formula: "", value: i.value === "" ? null : i.value, ...(i.rich && typeof i.value === "string" ? { rich: i.rich } : {}), ...(i.error ? { error: true } : {}), ...(i.vm ? { vm: i.vm } : {}) };
			const input = i.input.trim();
			if (input.startsWith("=") && input.length > 1) {
				const whole = csv ? input.slice(1) : completeFormula(input.slice(1));
				const formula = whole === null ? null : withTable(whole, tableAt(wb, target.name, i.ref));
				// An old formula that reads its own row of a range (=IF(A:A>1,1,0)) goes on doing so when it's changed. In Excel
				// it's shown with the @ that says so.
				const had = target.cells.get(i.ref);
				if (formula !== null && !csv && !i.array && had?.formula && !had.spill && legacyIntersect(had.formula) !== had.formula && legacyIntersect(formula) !== formula && edited(had.formula, formula)) base.legacy = true;
				if (formula !== null) return { ...base, formula: `=${formula}`, value: null };
				notFormulas.push(i.ref);
				return { ...base, formula: "", value: input };
			}
			return { ...base, formula: "", ...typedValue(i.input, { csv, text: formats.get(i.ref) === "@", fraction: isFractionFormat(formats.get(i.ref)), percent: !i.pasted && isPercentFormat(formats.get(i.ref)), date1904: wb.date1904 }) };
		}).filter((t) => t.formula || t.value !== null || target.cells.has(t.ref) || !!t.style || (t.style !== undefined && styleIndex(target, t.ref) !== 0));
		// Empty cells pasted on empty ones may still bring their checks or rules along.
		if (!todo.length && !also) return;
		if (notFormulas[0]) new Notice(`What's typed in ${notFormulas[0]} isn't a formula Excel can read, so it's kept as text.`);
		const typed = new Set(todo.map((i) => i.ref));
		// A CSV file's cells have no formats; the decimals a number was read with ("12.50") don't carry over to what's typed.
		const styleFor = (t: Todo) => {
			if (csv && !t.formula && t.value === null) return { style: 0 };
			return t.style !== undefined ? { style: t.style } : csv ? { style: 0 } : {};
		};

		const edits: CellEdit[] = [];
		let arrays: ArrayResult[] = [];
		let recalculated = !todo.length;
		let stale = false;
		// Saved with the moment TODAY() and NOW() were worked out at, which the file's save time tells the next opening.
		let dated = false;
		if (todo.length && !this.tooSlow.has(file.path)) {
			// A heavy workbook takes a while: a note says so, until it's done.
			let working: Notice | null = null;
			const slow = window.setTimeout(() => { working = new Notice(`Recalculating ${file.basename}…`, 0); }, 3000);
			try {
				// The calculator mirrors the file; reload it if the file changed outside Ingot.
				let entry = this.calcs.get(file.path);
				if (!entry || entry.mtime !== file.stat.mtime || entry.client.dead) {
					this.forget(file.path);
					entry = { mtime: file.stat.mtime, client: new CalcClient() };
					this.calcs.set(file.path, entry);
					await (entry.ready = loadCalc(entry, wb));
				}
				const r = await entry.client.set(target.name, todo.map((t) => ({ ref: t.ref, input: (t.legacy ? `=${legacyIntersect(t.formula.slice(1))}` : t.formula) || (inputFor(t.calc ?? t.value) ?? "") })));
				const first = r.values?.[0];
				const why = judge && first ? await judge(first.value, first.isError, async (list) => (await entry.client.evaluate(list, target.name)).results ?? null) : null;
				if (why) throw new Refused(why);
				let unknown = false;
				// A .csv file has nowhere to say which cells a formula fills; an old formula fills only its own.
				const old = new Set(todo.filter((t) => t.legacy).map((t) => t.ref));
				if (!csv) arrays = (r.arrays ?? []).filter((x) => x.trusted && !(x.sheet === target.name && old.has(x.ref)));
				if (!csv && r.arrays?.some((x) => x.big && x.sheet === target.name && typed.has(x.ref))) new Notice("This formula fills more cells than Ingot shows, so only its first result is here. Your spreadsheet app fills in the rest when it opens the file.");
				const filling = new Set(arrays.filter((x) => x.sheet === target.name).map((x) => x.ref));
				todo.forEach((t, i) => {
					if (t.formula && filling.has(t.ref)) t.array = true;
					const v = r.values?.[i];
					const e = { ...editFor(target.name, t, v?.value ?? null, !!v?.isError), ...styleFor(t) };
					unknown ||= e.formula !== undefined && e.value === null && !!v?.isError;
					edits.push(e);
				});
				// A formula IronCalc can't calculate: saved without a result, and the spreadsheet app fills it in.
				if (unknown) new Notice("Ingot can't calculate a formula here. It's saved, and your spreadsheet app will work it out when it next opens the file, if it knows the functions in it.");
				// TODAY() and NOW() as of now, as Excel saves them, the first time the file is saved after it opened; a cell
				// this edit worked out again has its newer result.
				const again = new Set((r.changed ?? []).map((c) => `${c.sheet}!${c.ref}`));
				const fresh = (entry.fresh ?? []).filter((c) => !again.has(`${c.sheet}!${c.ref}`));
				const results = resultEdits([...fresh, ...(r.changed ?? [])], wb, (s, cell) => s === target.name && typed.has(cell));
				for (const e of results.edits) edits.push(e);
				stale = results.stale;
				recalculated = true;
				if (entry.fresh) {
					entry.fresh = undefined;
					entry.thawed = true;
				}
				dated = !!entry.thawed;
			} catch (e) {
				this.forget(file.path);
				if (e instanceof Refused) throw e;
				edits.length = 0;
				arrays = [];
				if (e instanceof CalcTimeout) {
					this.tooSlow.add(file.path);
					new Notice(`${file.basename} is too heavy for Ingot to recalculate. Your edits are saved; totals here may be out of date until the file is opened in a spreadsheet app.`, 12000);
				} else {
					new Notice(`Ingot couldn't recalculate ${file.basename} (${(e as Error).message}). Your edit is saved without recalculating.`);
				}
			} finally {
				window.clearTimeout(slow);
				(working as Notice | null)?.hide();
			}
		}
		if (!recalculated) for (const t of todo) edits.push({ ...editFor(target.name, t, null, false), ...styleFor(t) });

		let after: Uint8Array;
		try {
			after = await applyEdits(before, edits, parseXml, serialize, {
				arrays,
				// IronCalc counts days from 1900, so in a workbook that counts from 1904 the spreadsheet app has the last word.
				recalcOnOpen: !recalculated || stale || todo.some((t) => roundsDifferently(t.formula)) || (wb.date1904 && todo.some((t) => t.formula)),
			});
			// A date, time or percentage typed into a cell with no format shows as one, rather than as the number underneath.
			const formats = new Map(todo.filter((t) => t.numFmt && t.style === undefined).map((t) => [t.ref, t.numFmt!]));
			if (!csv && formats.size) after = await applyNumberFormats(after, target.name, formats, parseXml, serialize);
			if (also) after = await also(after);
			if (dated && !csv) after = await stampSaved(after, parseXml, serialize);
		} catch (e) {
			this.forget(file.path); // the calculator already took the edit
			throw e;
		}
		const own = csv ? this.csvSizes.get(file.path) ?? await csvWidths(before, parseXml) : null;
		await this.write(file, after, was, own ? (w) => withoutAdded(w, own) : undefined);
		if (own) this.csvSizes.set(file.path, own);
		this.saved(file.path, undo);
		const entry = this.calcs.get(file.path);
		// The calculator knows a table's columns by the headings it was opened with.
		const heads = (wb.tables ?? []).filter((t) => t.sheet === target.name).map((t) => t.ref.split("$").join("").split(":").map(parseA1));
		const renamed = todo.some((t) => { const p = parseA1(t.ref); return p && heads.some(([a, b]) => a && p.row === a.row && p.col >= a.col && p.col <= (b ?? a).col); });
		if (entry && renamed) this.forget(file.path);
		else if (entry) entry.mtime = file.stat.mtime;
	}
}

export interface CellInput {
	ref: string;
	/** As typed: "12", "Groceries", "=SUM(B2:B4)", or "" to clear. */
	input: string;
	/** `input` came from another app: a number pasted in a cell that shows percentages is that number, as in Excel. */
	pasted?: boolean;
	/** The exact value to give the cell, not read as if typed (pasting a copied cell); null clears it. `input` is then ignored. */
	value?: CellValue;
	/** A format from the file's style list to give the cell (pasting cells copied in the same workbook). */
	style?: number;
	/** The looks of the parts of a text `value` (rich text moved or copied); kept only while they spell it out. */
	rich?: RichRun[];
	/** A formula moved or copied from a cell that didn't spill, kept as Excel had it (an old formula, read with @). */
	legacy?: boolean;
	/** A formula moved or copied from an array formula, worked out over whole ranges as it was. */
	array?: boolean;
	/** `value` is an error (#N/A and the like) to keep as one: Paste special › Values of a cell showing an error. */
	error?: boolean;
	/** A picture in the cell or a linked data type, moved or copied with `value`: the file's number for it. */
	vm?: string;
}

/** A cell about to change: a formula ("=A1*2"), or else a value. */
interface Todo extends Typed {
	ref: string;
	style?: number;
	formula: string;
	rich?: RichRun[];
	legacy?: boolean;
	array?: boolean;
	error?: boolean;
	vm?: string;
}

const extension = (path: string) => path.slice(path.lastIndexOf(".") + 1).toLowerCase();

/** The name of the table a cell is in. */
function tableAt(wb: Workbook, sheet: string, ref: string): string | undefined {
	const p = parseA1(ref);
	return p ? wb.tables?.find((t) => {
		const r = parseRefBody(t.ref);
		return t.sheet === sheet && r && p.row >= (r.r1 ?? 1) && p.row <= (r.r2 ?? Infinity) && p.col >= (r.c1 ?? 1) && p.col <= (r.c2 ?? Infinity);
	})?.name : undefined;
}

/** Whether a cell is a table's heading. */
export function isHeading(wb: Workbook, sheet: string, ref: string): boolean {
	const p = parseA1(ref);
	return !!p && !!wb.tables?.some((t) => {
		const r = parseRefBody(t.ref);
		return t.sheet === sheet && t.headerRows > 0 && r && p.row === r.r1 && p.col >= r.c1! && p.col <= r.c2!;
	});
}

function push(stacks: Map<string, Step[]>, path: string, step: Step): void {
	const stack = stacks.get(path) ?? [];
	stack.push(step);
	if (stack.length > UNDO_DEPTH) stack.shift();
	let bytes = stack.reduce((n, s) => n + s.bytes.length, 0);
	while (stack.length > UNDO_KEPT && bytes > UNDO_BYTES) bytes -= stack.shift()!.bytes.length;
	stacks.set(path, stack);
}

/** Workbooks already worked out again on opening. */
const freshened = new WeakSet<Workbook>();

/** A workbook's calculator, and the TODAY() and NOW() cells it worked out again when it started that aren't saved yet. */
interface CalcEntry {
	mtime: number;
	client: CalcClient;
	fresh?: Recalculated[];
	/** Its start (loadCalc), for whoever finds it still starting. */
	ready?: Promise<void>;
	/** It started at the moment the file was saved and then went on to now (so its results are as of now). */
	thawed?: boolean;
}

/**
 * Starts a calculator on the workbook as Excel opens a file: at the moment TODAY() and NOW() were last worked out, so its
 * results can be checked against the saved ones, and then on to now. Without that moment, at now.
 */
async function loadCalc(entry: CalcEntry, wb: Workbook): Promise<void> {
	const now = wb.csv || wb.date1904 ? null : heldAt(wb);
	if (now === null) {
		await entry.client.load(wb);
		return;
	}
	await entry.client.load(wb, now);
	entry.fresh = (await entry.client.thaw()).changed ?? [];
}


/**
 * The moment a workbook's TODAY() and NOW() were last worked out, as a date serial in this time zone; null when it has
 * none. A cell that's just =NOW() holds it; otherwise it's when the file was saved.
 */
function heldAt(wb: Workbook): number | null {
	let any = false, random = false;
	for (const s of wb.sheets) {
		for (const c of s.cells.values()) {
			if (!c.formula) continue;
			if (RANDOM.test(c.formula) && !c.spill) random = true;
			if (!VOLATILE.test(c.formula)) continue;
			if (/^\s*NOW\s*\(\s*\)\s*$/i.test(c.formula) && typeof c.value === "number") return c.value;
			any = true;
		}
	}
	if (any && wb.savedAt !== undefined) return (wb.savedAt - new Date(wb.savedAt).getTimezoneOffset() * 60000) / 86400000 + 25569;
	// Random numbers only need holding at the ones saved; any moment does (TODAY() without one is as before: now).
	return random ? (Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000 + 25569 : null;
}

/** The edit for the typed cell itself. `result` is what its formula came to. */
function editFor(sheet: string, t: Todo, result: CellValue, isError: boolean): CellEdit {
	if (!t.formula) return { sheet, ref: t.ref, value: t.value, ...(t.rich ? { rich: t.rich } : {}), ...(t.error ? { error: true } : {}), ...(t.vm ? { vm: t.vm } : {}) };
	const unknown = isError && isEngineGap(result, null) && !isOwnError(t.formula, result);
	return { sheet, ref: t.ref, formula: toFileFormula(upperRefs(t.formula.slice(1))), value: unknown ? null : result, ...(t.legacy ? { legacy: true } : {}), ...(t.array ? { array: true } : {}) };
}
