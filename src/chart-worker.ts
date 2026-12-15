// Reads charts off the main thread (see chart-read.ts).
import { readCharts } from "./chart-read";
import type { ChartRequest, ChartResponse } from "./chart-client";

self.onmessage = async (evt: MessageEvent<ChartRequest>) => {
	const { id, data } = evt.data;
	let reply: ChartResponse;
	try {
		reply = { id, charts: await readCharts(data) };
	} catch (e) {
		reply = { id, charts: [], error: (e as Error).message };
	}
	self.postMessage(reply);
};
