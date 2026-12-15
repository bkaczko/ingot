import code from "worker:./chart-worker";
import type { ChartResult } from "./chart-read";

export interface ChartRequest { id: number; data: Uint8Array }
export interface ChartResponse { id: number; charts: ChartResult[]; error?: string }

/** Longest Ingot waits for a workbook's charts, from when the worker starts on them. */
const LIMIT_MS = 30_000;

let url: string | null = null;
let worker: Worker | null = null;
let nextId = 1;
/** Readings waiting for the worker, at most one per file: a newer one replaces it. */
const queue = new Map<string, { data: Uint8Array; done: (charts: ChartResult[] | null) => void }>();
/** The reading the worker is on. */
let current: { id: number; done: (charts: ChartResult[] | null) => void; timer: number } | null = null;

function finish(charts: ChartResult[] | null): void {
	const c = current;
	current = null;
	if (c) {
		window.clearTimeout(c.timer);
		c.done(charts);
	}
	next();
}

function stop(): void {
	worker?.terminate();
	worker = null;
}

function next(): void {
	if (current) return;
	const first = queue.entries().next();
	if (first.done) return;
	const [key, job] = first.value;
	queue.delete(key);
	if (!worker) {
		url ??= URL.createObjectURL(new Blob([code], { type: "text/javascript" }));
		worker = new Worker(url);
		worker.onmessage = (evt: MessageEvent<ChartResponse>) => {
			if (evt.data.id === current?.id) finish(evt.data.error ? null : evt.data.charts);
		};
		worker.onerror = () => {
			stop();
			finish(null);
		};
	}
	const id = nextId++;
	// A workbook that takes too long stops the worker; the next reading starts a new one.
	current = { id, done: job.done, timer: window.setTimeout(() => { stop(); finish(null); }, LIMIT_MS) };
	worker.postMessage({ id, data: job.data } satisfies ChartRequest);
}

/** Reads a workbook's charts in the chart worker, started the first time it's needed. Null when they couldn't be read
 *  (too slow, or the file was mid-change), or a newer reading of the same file came in first: keep what's shown. */
export function readChartsInWorker(key: string, data: Uint8Array): Promise<ChartResult[] | null> {
	return new Promise((resolve) => {
		queue.get(key)?.done(null);
		queue.set(key, { data, done: resolve });
		next();
	});
}

/** Stops the chart worker and lets go of its script, when the plugin unloads. */
export function stopChartWorker(): void {
	for (const job of queue.values()) job.done(null);
	queue.clear();
	stop();
	finish(null);
	if (url) URL.revokeObjectURL(url);
	url = null;
}
