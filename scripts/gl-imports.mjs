import { readFile } from 'fs/promises';

// Some of SheetJS's loops don't end on damaged .xls and .xlsb files, which would freeze Obsidian: it reads a formula
// until it lands exactly on its end, and a text for as long as the file says, however little is left of it.
// A list is read for as many items as the file says too, so well past the end it stops.
const SHEETJS = [
	['while(target != blob.l) {', 'while(target > blob.l) {'],
	['var o="", oI/*:: :number = 0*/, oR, oo=[], w, vv, i, loc;\n', 'var o="", oI, oR, oo=[], w, vv, i, loc;\n\tif(typeof t === "string" && size > this.length - this.l) size = Math.max(0, this.length - this.l);\n\tif(this.l > this.length + 65536) throw new Error("read past the end");\n'],
	['while((w=__readUInt8(this, this.l + size++))!==0)', 'while((w=__readUInt8(this, this.l + size++)))'],
	['while((w=__readUInt16LE(this,this.l +size))!==0)', 'while((w=__readUInt16LE(this,this.l +size)))'],
	['var dwSizeStrRun = data.read_shift(4);\n', 'var dwSizeStrRun = Math.min(data.read_shift(4), Math.max(0, data.length - data.l) >> 2);\n'],
	['for(i = 0; i != size; ++i)', 'for(i = 0; i < size; ++i)'],
	// A file's sectors, and its folders, that go round in a circle.
	['for(j=start; j>=0;) {', 'for(j=start; j>=0 && !chkd[j];) {'],
	['for(; j < q.length; ++j) {\n', 'for(; j < q.length; ++j) {\n\t\tif(j > pl * pl + pl) throw new Error("endless folders");\n'],
	['if(j != dad[j]) do {', 'var hops = 0; if(j != dad[j]) do {\n\t\t\tif(++hops > pl) throw new Error("endless folders");'],
];

// echarts-gl, which draws 3-D charts, imports ECharts' and zrender's files without the ".js" that their package
// exports now ask for. And SheetJS with the loops above mended. Shared by esbuild.config.mjs and the test and script runners.
export const glImports = {
	name: 'gl-imports',
	setup(build) {
		build.onLoad({ filter: /[\\/]node_modules[\\/]xlsx[\\/]xlsx\.mjs$/ }, async (args) => {
			let contents = await readFile(args.path, 'utf8');
			for (const [from, to] of SHEETJS) {
				if (contents.split(from).length !== 2) throw new Error(`SheetJS has changed: "${from}" isn't there once`);
				contents = contents.replace(from, () => to);
			}
			return { contents, loader: 'js' };
		});
		build.onResolve({ filter: /^(echarts|zrender)\/lib\// }, (args) => {
			if (!/[\\/]echarts-gl[\\/]/.test(args.importer) || args.path.endsWith('.js')) return undefined;
			return build.resolve(args.path + '.js', { kind: args.kind, resolveDir: args.resolveDir });
		});
	},
};
