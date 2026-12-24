import code from "worker:./calc-worker";
import type { ArrayResult, Recalculated } from "./calc";
import type { PivotData } from "./pivot-data";
import type { CellValue, DataTable, DefinedName, LinkedBook, TableDef, Workbook } from "./xlsx";

type Request =
	| { type: "load"; frozen?: number; timeZone: string; sheets: { name: string; hiddenRows?: number[]; filters?: [number, number][]; merges?: { r1: number; c1: number; r2: number; c2: number }[]; dataTables?: DataTable[]; cells: [string, CellValue, string | null, string | null, boolean][] }[]; names: DefinedName[]; date1904: boolean; links?: (LinkedBook | null)[]; pivots?: PivotData[]; tables?: TableDef[] }
	| { type: "set"; sheet: string; inputs: { ref: string; input: string }[] }
	| { type: "evaluate"; formulas: string[]; sheet?: string }
	| { type: "thaw" }
	| { type: "results"; values: boolean };

export type CalcRequest = Request & { id: number };

export interface CalcResponse {
	id: number;
	ok: boolean;
	error?: string;
	/** Each set cell's new value, in the order given. */
	values?: { value: CellValue; isError: boolean }[];
	changed?: Recalculated[];
	/** Formulas whose results fill other cells than they did. */
	arrays?: ArrayResult[];
	/** Each formula's result, for "evaluate"; null for an error. */
	results?: CellValue[];
}

export class CalcTimeout extends Error {}

/** Longest Ingot waits for a recalculation before saving the edit without it (a "Recalculating…" notice shows meanwhile). */
const LIMIT_MS = 30_000;

let url: string | null = null;

/** Lets go of the worker's script URL, when the plugin unloads; workers already running keep going. */
export function revokeWorkerUrl(): void {
	if (url) URL.revokeObjectURL(url);
	url = null;
}

/** One workbook's calculator, in its own worker. */
export class CalcClient {
	private worker: Worker;
	private nextId = 1;
	private pending = new Map<number, { resolve: (r: CalcResponse) => void; reject: (e: Error) => void }>();
	dead = false;

	constructor() {
		url ??= URL.createObjectURL(new Blob([code], { type: "text/javascript" }));
		this.worker = new Worker(url);
		this.worker.onmessage = (evt: MessageEvent<CalcResponse>) => {
			const p = this.pending.get(evt.data.id);
			this.pending.delete(evt.data.id);
			if (!p) return;
			if (evt.data.ok) p.resolve(evt.data);
			else p.reject(new Error(evt.data.error ?? "Calculation failed."));
		};
		this.worker.onerror = (evt) => this.fail(new Error(evt.message || "The calculation engine stopped."));
	}

	/** `frozen`: the moment TODAY() and NOW() stand for until thawed. */
	load(wb: Workbook, frozen?: number): Promise<CalcResponse> {
		return this.send({
			type: "load",
			...(frozen !== undefined ? { frozen } : {}),
			timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone || "UTC",
			names: wb.names,
			date1904: wb.date1904,
			links: wb.links,
			pivots: wb.pivots,
			tables: wb.tables,
			// The range a formula's results fill goes too: the calculator reads dynamic arrays (GROUPBY's too) by it.
			sheets: wb.sheets.map((s) => ({ name: s.name, hiddenRows: [...s.hiddenRows ?? []], filters: s.filters, merges: s.merges, dataTables: s.dataTables, cells: [...s.cells].map(([ref, c]): [string, CellValue, string | null, string | null, boolean] => [ref, c.value, c.formula ?? null, c.spill ?? null, !!c.dynamic]) })),
		});
	}

	set(sheet: string, inputs: { ref: string; input: string }[]): Promise<CalcResponse> {
		return this.send({ type: "set", sheet, inputs });
	}

	evaluate(formulas: string[], sheet?: string): Promise<CalcResponse> {
		return this.send({ type: "evaluate", formulas, sheet });
	}

	/** Every formula cell, in `changed`: whether it's trusted, and with `values` its result. */
	results(values: boolean): Promise<CalcResponse> {
		return this.send({ type: "results", values });
	}

	thaw(): Promise<CalcResponse> {
		return this.send({ type: "thaw" });
	}

	terminate(): void {
		this.fail(new Error("Stopped."));
	}

	private send(req: Request): Promise<CalcResponse> {
		if (this.dead) return Promise.reject(new Error("The calculation engine stopped."));
		const id = this.nextId++;
		return new Promise((resolve, reject) => {
			const timer = window.setTimeout(() => this.fail(new CalcTimeout("Recalculating this workbook takes too long.")), LIMIT_MS);
			this.pending.set(id, {
				resolve: (r) => { window.clearTimeout(timer); resolve(r); },
				reject: (e) => { window.clearTimeout(timer); reject(e); },
			});
			this.worker.postMessage({ ...req, id });
		});
	}

	private fail(err: Error): void {
		this.dead = true;
		this.worker.terminate();
		for (const p of this.pending.values()) p.reject(err);
		this.pending.clear();
	}
}
