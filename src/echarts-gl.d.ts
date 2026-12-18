// echarts-gl 2.x ships no types: the installers Ingot uses, for echarts.use().
declare module "echarts-gl/charts" {
	export const Bar3DChart: unknown;
	export const Line3DChart: unknown;
	export const SurfaceChart: unknown;
}
declare module "echarts-gl/components" {
	export const Grid3DComponent: unknown;
}
