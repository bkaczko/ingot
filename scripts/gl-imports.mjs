// echarts-gl, which draws 3-D charts, imports ECharts' and zrender's files without the ".js" that their package
// exports now ask for. Shared by esbuild.config.mjs and the test and script runners.
export const glImports = {
	name: 'gl-imports',
	setup(build) {
		build.onResolve({ filter: /^(echarts|zrender)\/lib\// }, (args) => {
			if (!/[\\/]echarts-gl[\\/]/.test(args.importer) || args.path.endsWith('.js')) return undefined;
			return build.resolve(args.path + '.js', { kind: args.kind, resolveDir: args.resolveDir });
		});
	},
};
