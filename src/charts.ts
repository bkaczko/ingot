// Excel charts, drawn over the grid where the file places them. chart-read.ts turns the chart XML into ECharts options,
// in a worker, and ECharts draws them here as SVG. Charts are only drawn: changing one is left to Excel, and the file's
// chart parts are saved as they were.
import { BarChart, CustomChart, LineChart, PieChart, RadarChart, ScatterChart } from "echarts/charts";
import { GridComponent, LegendComponent, MarkLineComponent, RadarComponent, TitleComponent } from "echarts/components";
import * as echarts from "echarts/core";
import { SVGRenderer } from "echarts/renderers";
import { ChartOption, prepare } from "ingot-chart-convert";
import type { ChartResult } from "./chart-read";

echarts.use([BarChart, LineChart, PieChart, ScatterChart, RadarChart, CustomChart, GridComponent, LegendComponent, TitleComponent, MarkLineComponent, RadarComponent, SVGRenderer]);

export type { ChartResult };

/** The kinds of series Ingot draws. The converter also makes treemaps, sunbursts, box plots and maps for Excel 2016's
 *  newer chart types, which are rare; those show what they are instead. */
const DRAWN = new Set(["bar", "line", "pie", "scatter", "radar", "custom"]);

/** Why a chart isn't drawn, or null when it is. */
export function notDrawn(chart: ChartResult): string | null {
	if (!chart.option) return "This chart couldn't be read.";
	const series = chart.option.series;
	const types = (Array.isArray(series) ? series : [series]).map((s) => (s as { type?: string } | undefined)?.type).filter((t): t is string => !!t);
	if (types.some((t) => !DRAWN.has(t))) return "Ingot can't draw this kind of chart yet. Excel shows it.";
	return null;
}

/** Draws a chart into an element, at the chart's size. Returns what frees it. */
export function drawChart(el: HTMLElement, chart: ChartResult): () => void {
	const why = notDrawn(chart);
	if (why || !chart.option) {
		el.addClass("ingot-chart-missing");
		if (chart.title) el.createDiv({ cls: "ingot-chart-title", text: chart.title });
		el.createDiv({ text: why ?? "" });
		return () => el.empty();
	}
	let instance: echarts.ECharts | null = null;
	try {
		instance = echarts.init(el, undefined, { renderer: "svg", width: chart.width, height: chart.height });
		const option: ChartOption = { ...prepare(chart.option), animation: false };
		// Values show on the chart as its labels say; Ingot has no tooltips.
		delete option.tooltip;
		instance.setOption(option);
	} catch {
		// A chart ECharts can't draw doesn't stop the sheet from showing.
		instance?.dispose();
		el.empty();
		return drawChart(el, { ...chart, option: null });
	}
	const drawn = instance;
	return () => drawn.dispose();
}
