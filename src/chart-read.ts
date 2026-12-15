// Reads a workbook's charts into ECharts options, with the converter in src/chart-convert (from excel-chart-echarts).
// It runs in its own worker (chart-worker.ts): a big workbook takes long enough to read that it would freeze Obsidian.
import { ChartResult, convertXlsx } from "ingot-chart-convert";
import { hasCharts } from "./chart-detect";

export type { ChartResult };
export { hasCharts };

/** The workbook's charts, with their data read from the cells, so they show edits as Excel would. None for a file without
 *  charts. */
export async function readCharts(data: Uint8Array): Promise<ChartResult[]> {
	if (!hasCharts(data)) return [];
	return (await convertXlsx(data, { preferCells: true })).charts;
}
