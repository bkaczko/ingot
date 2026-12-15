// The chart converter in src/chart-convert (from excel-chart-echarts) is type-checked on its own, with
// tsconfig.charts.json; Ingot's code sees it through these declarations.
declare module "ingot-chart-convert" {
	/** An ECharts option, as the converter makes it. */
	export type ChartOption = Record<string, unknown>;
	export interface AnchorCorner { col: number; row: number; x: number; y: number }
	export interface ChartResult {
		/** The chart's part in the file: "xl/charts/chart1.xml". */
		part: string;
		/** The sheet the chart is on; null for a chart that no sheet shows. */
		sheet: string | null;
		/** Where it's anchored: "B2:H15" for a chart that spans cells, "B2" for one placed at a cell. */
		anchor: string | null;
		/** Its top-left corner: a cell (from 1) and how far into it, in pixels; and for a chart that spans cells, its
		 *  bottom-right corner likewise. */
		from?: AnchorCorner;
		to?: AnchorCorner;
		name: string | null;
		title: string | null;
		/** Its size in pixels. */
		width: number;
		height: number;
		types: string[];
		warnings: string[];
		option: ChartOption | null;
	}
	export interface ConvertResult {
		charts: ChartResult[];
		warnings: string[];
	}
	export function convertXlsx(src: Uint8Array | ArrayBuffer, opts?: { preferCells?: boolean }): Promise<ConvertResult>;
	/** Turns the converter's number-format hints into ECharts formatter functions. */
	export function prepare(option: ChartOption): ChartOption;
}
