// Excel charts, drawn over the grid where the file places them. chart-read.ts turns the chart XML into ECharts options,
// in a worker, and ECharts draws them here as SVG. The pencil on a chart changes its part through chart-edit.ts; other
// charts' parts are saved as they were.
import { BarChart, BoxplotChart, CustomChart, HeatmapChart, LineChart, MapChart, PieChart, RadarChart, ScatterChart, SunburstChart, TreemapChart } from "echarts/charts";
import { GridComponent, LegendComponent, MarkLineComponent, RadarComponent, TitleComponent, VisualMapContinuousComponent, VisualMapPiecewiseComponent } from "echarts/components";
import * as echarts from "echarts/core";
import { CanvasRenderer, SVGRenderer } from "echarts/renderers";
import { Bar3DChart, Line3DChart, SurfaceChart } from "echarts-gl/charts";
import { Grid3DComponent } from "echarts-gl/components";
import { solidOption } from "./chart-3d";
import { ChartOption, prepare } from "ingot-chart-convert";
import type { ChartResult } from "./chart-read";

echarts.use([BarChart, LineChart, PieChart, ScatterChart, RadarChart, CustomChart, TreemapChart, SunburstChart, BoxplotChart, HeatmapChart, MapChart, GridComponent, LegendComponent, TitleComponent, MarkLineComponent, RadarComponent, VisualMapPiecewiseComponent, VisualMapContinuousComponent, SVGRenderer]);
echarts.use([CanvasRenderer, Bar3DChart, Line3DChart, SurfaceChart, Grid3DComponent] as Parameters<typeof echarts.use>[0]);

export type { ChartResult };

/** The kinds of series Ingot draws (a surface chart as a heatmap, seen from above). A region map is drawn from the
 *  outlines Excel saved in the chart; one without them shows what it is instead. */
const DRAWN = new Set(["bar", "line", "pie", "scatter", "radar", "custom", "treemap", "sunburst", "boxplot", "heatmap", "map"]);
/** The name each chart's outlines are registered under, so drawing it again doesn't register them again. */
const mapNames = new WeakMap<object, string>();
let maps = 0;

/** Why a chart isn't drawn, or null when it is. */
export function notDrawn(chart: ChartResult): string | null {
	if (!chart.option) return "This chart couldn't be read.";
	const series = chart.option.series;
	const types = (Array.isArray(series) ? series : [series]).map((s) => (s as { type?: string } | undefined)?.type).filter((t): t is string => !!t);
	if (types.some((t) => !DRAWN.has(t)) || (types.includes("map") && !chart.option["x-geojson"])) return "Ingot can't draw this kind of chart yet. Excel shows it.";
	return null;
}

/** A treemap's or sunburst's shapes as drawn, each branch before the shapes inside it (the order Excel numbers them in),
 *  named by their path ("HR / Salary") with the colour each is drawn in. Undefined for other charts. */
export function chartShapes(chart: ChartResult): { name: string; color: string }[] | undefined {
	const series = chart.option?.series;
	const first = (Array.isArray(series) ? series[0] : series) as { type?: string; data?: unknown } | undefined;
	if (!first || (first.type !== "treemap" && first.type !== "sunburst") || !Array.isArray(first.data)) return undefined;
	const out: { name: string; color: string }[] = [];
	type Node = { name?: unknown; itemStyle?: { color?: unknown }; children?: unknown };
	const walk = (nodes: unknown[], path: string[]) => {
		for (const n of nodes as Node[]) {
			const here = [...path, typeof n.name === "string" || typeof n.name === "number" ? String(n.name) : ""];
			out.push({ name: here.join(" / "), color: typeof n.itemStyle?.color === "string" ? n.itemStyle.color.toLowerCase() : "" });
			if (Array.isArray(n.children)) walk(n.children, here);
		}
	};
	walk(first.data, []);
	return out;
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
	const solid = drawSolid(el, chart);
	if (solid) return solid;
	let instance: echarts.ECharts | null = null;
	try {
		instance = echarts.init(el, undefined, { renderer: "svg", width: chart.width, height: chart.height });
		const option: ChartOption = { ...prepare(chart.option), animation: false };
		const shapes = chart.option["x-geojson"];
		if (shapes) {
			// Each chart's own outlines, under a name of its own.
			let name = mapNames.get(shapes);
			if (!name) {
				name = `ingot-map-${++maps}`;
				echarts.registerMap(name, shapes as Parameters<typeof echarts.registerMap>[1]);
				mapNames.set(shapes, name);
			}
			const series = Array.isArray(option.series) ? option.series : [option.series];
			for (const s of series) if ((s as { type?: string }).type === "map") (s as { map?: string }).map = name;
		}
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

/** Browsers give a page only so many WebGL contexts (about 16), so only this many 3-D charts draw in 3-D at once. */
const MAX_SOLID = 8;
let solids = 0;
let webgl: boolean | null = null;

/** Draws a 3-D chart in 3-D, or returns null to draw it flat: no WebGL, too many already, or a kind echarts-gl can't. */
function drawSolid(el: HTMLElement, chart: ChartResult): (() => void) | null {
	if (!chart.option?.["x-3d"] || solids >= MAX_SOLID) return null;
	if (webgl === null) {
		try {
			const gl = createEl("canvas").getContext("webgl");
			webgl = !!gl;
			gl?.getExtension("WEBGL_lose_context")?.loseContext();
		} catch {
			webgl = false;
		}
	}
	if (!webgl) return null;
	const option = solidOption(prepare(chart.option));
	if (!option) return null;
	let instance: echarts.ECharts | null = null;
	try {
		instance = echarts.init(el, undefined, { renderer: "canvas", width: chart.width, height: chart.height });
		instance.setOption({ ...option, animation: false });
	} catch {
		instance?.dispose();
		el.empty();
		return null;
	}
	solids++;
	const drawn = instance;
	return () => {
		solids--;
		// Hand the WebGL context back now rather than when the page is collected.
		const canvases = Array.from(el.querySelectorAll("canvas"));
		drawn.dispose();
		for (const canvas of canvases) canvas.getContext("webgl")?.getExtension("WEBGL_lose_context")?.loseContext();
	};
}
