// Excel's 3-D charts in 3-D, with echarts-gl. The converter draws each one flat and adds how Excel views it (x-3d); this
// turns that flat drawing into a 3-D one. charts.ts falls back to the flat one where WebGL isn't there.
// Excel puts categories along the floor, series along the depth and values up: echarts-gl's x, y and z.

/** How Excel views a 3-D chart: the <c:view3D> settings and the chart group's own. */
export interface View3D {
	kind: "bar" | "line" | "area" | "pie" | "surface";
	rotX: number;
	rotY: number;
	perspective: number;
	rAngAx: boolean;
	depth: number;
	grouping: string;
	bar: string;
	wireframe: boolean;
	gapWidth: number;
}

type Obj = { [key: string]: unknown };

/** Reading the flat drawing's option, which is plain JSON from the converter. */
const obj = (v: unknown): Obj | undefined => (v !== null && typeof v === "object" && !Array.isArray(v) ? (v as Obj) : undefined);
const at = (v: unknown, ...keys: string[]): unknown => keys.reduce<unknown>((a, k) => obj(a)?.[k], v);
const text = (v: unknown): string | undefined => (typeof v === "string" ? v : undefined);
const number = (v: unknown): number | undefined => (typeof v === "number" && Number.isFinite(v) ? v : undefined);
const texts = (v: unknown): string[] => (Array.isArray(v) ? v.map((x) => (typeof x === "string" ? x : typeof x === "number" ? String(x) : "")) : []);

/** The 3-D option for a chart the converter drew flat, or null to keep the flat one. */
export function solidOption(option: Obj): Obj | null {
	const view = obj(option["x-3d"]) as View3D | undefined;
	if (!view) return null;
	const series = (Array.isArray(option.series) ? option.series : [option.series]).map(obj).filter((s): s is Obj => !!s);
	if (!series.length) return null;
	if (view.kind === "pie") return pie(option, view, series[0]!);
	// Excel's horizontal 3-D bars lie along the floor; echarts-gl's bars only stand up.
	if (view.kind === "bar" && view.bar === "bar") return null;
	const x = first(option.xAxis), y = first(option.yAxis);
	const flatSurface = view.kind === "surface";
	const cats = texts(x?.data ?? (flatSurface ? undefined : y?.data));
	const names = flatSurface ? texts(y?.data) : series.map((s) => text(s.name) ?? "");
	if (!cats.length) return null;
	let xAxis3D: Obj = { type: "category", data: cats, ...axisLook(x) };
	let yAxis3D: Obj = { type: "category", data: names.length ? names : [""], ...axisLook(null), axisLabel: { show: view.kind !== "surface" && names.length > 1, ...labelColor(x) } };
	let zAxis3D: Obj = { type: "value", ...valueAxis(flatSurface ? null : y), ...axisLook(flatSurface ? null : y) };
	const out: Obj = { ...common(option), grid3D: { ...grid(view, cats.length, Math.max(names.length, 1)), ...room(option) } };
	if (view.kind === "surface") return surface(out, option, view, series[0]!, cats, names, axisLook(x));
	const stacked = view.grouping === "stacked" || view.grouping === "percentStacked";
	const values = series.map((s) => (Array.isArray(s.data) ? s.data : []).map(num));
	if (view.grouping === "percentStacked") {
		const totals = cats.map((_, k) => values.reduce((t, v) => t + Math.abs(v[k] ?? 0), 0));
		values.forEach((v) => v.forEach((n, k) => (v[k] = n === null || !totals[k] ? n : (n / totals[k]) * 100)));
		zAxis3D = { ...zAxis3D, min: 0, max: 100 };
	}
	if (stacked) yAxis3D = { ...yAxis3D, data: [""], axisLabel: { show: false } };
	// An area's curtain runs smoothly between categories, which a category axis would snap to.
	if (view.kind === "area") xAxis3D = numbered(xAxis3D, cats);
	Object.assign(out, { xAxis3D, yAxis3D, zAxis3D });
	const base = cats.map(() => 0);
	out.series = series.map((s, si) => {
		const color = colorOf(s);
		const depth = stacked ? 0 : si;
		if (view.kind === "bar") {
			return {
				type: "bar3D", name: s.name, shading: "lambert", itemStyle: { color }, ...(stacked ? { stack: "all" } : {}),
				barSize: barSize(view, cats.length, stacked ? 1 : names.length),
				data: values[si]!.map((v, k) => [k, depth, v ?? "-"]),
			};
		}
		if (view.kind === "line") return { type: "line3D", name: s.name, lineStyle: { color, width: 4 }, data: values[si]!.map((v, k) => [k, depth, v ?? 0]) };
		// An area: a curtain from the floor (or the series below it) up to the values.
		const from = base.slice(), to = values[si]!.map((v, k) => from[k]! + (v ?? 0));
		if (stacked) to.forEach((t, k) => (base[k] = t));
		return {
			type: "surface", name: s.name, parametric: true, shading: "lambert", itemStyle: { color }, wireframe: { show: false },
			parametricEquation: {
				u: { min: 0, max: Math.max(cats.length - 1, 0.001), step: Math.max(cats.length - 1, 1) / 64 },
				v: { min: 0, max: 1, step: 1 },
				x: (u: number) => u,
				y: () => depth,
				z: (u: number, v: number) => between(from, u) + v * (between(to, u) - between(from, u)),
			},
		};
	});
	return out;
}

/** What every 3-D chart shares with its flat drawing: background, title, legend, text. */
function common(option: Obj): Obj {
	const rest = { ...option };
	for (const k of ["series", "xAxis", "yAxis", "grid", "visualMap", "tooltip", "x-3d"]) delete rest[k];
	return rest;
}

/** Excel's view: rotX tilts the floor towards you, rotY turns the chart; right-angle axes draw without perspective. */
function grid(view: View3D, cats: number, depths: number): Obj {
	const width = 100, depth = view.kind === "pie" ? 100 : Math.min(100, Math.max(20, (width * depths * view.depth) / 100 / Math.max(cats, 1) * 1.5));
	return {
		boxWidth: width, boxDepth: depth, boxHeight: 60,
		top: 0, bottom: 0,
		viewControl: {
			alpha: view.rotX, beta: view.rotY, rotateSensitivity: 0, zoomSensitivity: 0, panSensitivity: 0, autoRotate: false,
			projection: view.rAngAx || view.perspective === 0 ? "orthographic" : "perspective",
			distance: 260, orthographicSize: 180,
		},
		light: { main: { intensity: 1.1, alpha: 40, beta: 30 }, ambient: { intensity: 0.45 } },
		axisPointer: { show: false },
		environment: "none",
	};
}

/** The room the flat drawing leaves for the title and legend, for the 3-D box to keep clear of. */
function room(option: Obj): Obj {
	const flat = obj(option.grid), legend = obj(option.legend);
	const side = (k: string) => number(flat?.[k]) ?? 16;
	let left = side("left"), right = side("right"), top = side("top"), bottom = side("bottom");
	if (!flat && legend?.show) {
		const pos = text(legend._pos) ?? (legend.right !== undefined ? "r" : legend.left !== undefined && legend.orient === "vertical" ? "l" : legend.bottom !== undefined ? "b" : "t");
		if (pos === "r" || pos === "tr") right = 130; else if (pos === "l") left = 130; else if (pos === "b") bottom = 40; else top = 48;
	}
	if (!flat && option.title) top = Math.max(top, 50);
	// The 3-D area clips what's outside it, axis labels too: it takes all the room but the legend's and the title's,
	// and the box sits well inside it.
	const legendSide = (n: number) => (n >= 100 ? n : 0);
	return { left: legendSide(left), right: legendSide(right), top: top >= 40 ? top : 0, bottom: bottom >= 40 ? bottom : 0, width: "auto", height: "auto" };
}

function first(axis: unknown): Obj | null {
	return obj(Array.isArray(axis) ? (axis as unknown[])[0] : axis) ?? null;
}

function labelColor(axis: Obj | null): Obj {
	const color = text(at(axis, "axisLabel", "color")) ?? "#595959";
	return { textStyle: { color, fontSize: Math.min(number(at(axis, "axisLabel", "fontSize")) ?? 12, 12) } };
}

function axisLook(axis: Obj | null): Obj {
	const line = text(at(axis, "axisLine", "lineStyle", "color")) ?? "#868686";
	return {
		name: "",
		axisLine: { lineStyle: { color: line } },
		axisTick: { show: false },
		axisLabel: { show: at(axis, "axisLabel", "show") !== false, ...labelColor(axis) },
		splitLine: { show: !!at(axis, "splitLine", "show"), lineStyle: { color: text(at(axis, "splitLine", "lineStyle", "color")) ?? "#d9d9d9" } },
	};
}

function valueAxis(axis: Obj | null): Obj {
	const out: Obj = {};
	const min = number(axis?.min), max = number(axis?.max), interval = number(axis?.interval);
	if (min !== undefined) out.min = min;
	if (max !== undefined) out.max = max;
	// The flat drawing's steps crowd a 3-D box's shorter side: at most five.
	if (interval && interval > 0 && min !== undefined && max !== undefined) {
		let step = interval;
		while ((max - min) / step > 5) step *= 2;
		out.interval = step;
	}
	return out;
}

function num(d: unknown): number | null {
	return number(obj(d)?.value ?? d) ?? null;
}

function colorOf(s: Obj): string {
	return text(at(s, "itemStyle", "color")) ?? text(at(s, "lineStyle", "color")) ?? text(at(s, "areaStyle", "color")) ?? "#4F81BD";
}

/** A bar's width and depth as a share of its cell, from Excel's gap width. */
function barSize(view: View3D, cats: number, depths: number): number[] {
	const share = 1 / (1 + Math.min(Math.max(view.gapWidth, 0), 500) / 100);
	return [(100 / Math.max(cats, 1)) * share, (100 / Math.max(depths, 1)) * 0.6];
}

/** A series' value between two categories, along a straight line. */
function between(values: number[], u: number): number {
	const k = Math.min(Math.floor(u), values.length - 1), t = u - k;
	const a = values[k] ?? 0, b = values[k + 1] ?? a;
	return a + (b - a) * t;
}

/** A category axis as a value axis from 0 to the last category, labelled with the categories. */
function numbered(axis: Obj, cats: string[]): Obj {
	return { ...axis, type: "value", data: undefined, min: 0, max: Math.max(cats.length - 1, 1), interval: 1, axisLabel: { ...obj(axis.axisLabel), formatter: (v: number) => cats[Math.round(v)] ?? "" } };
}

/** A 3-D surface over categories and series, coloured by the value bands Excel's legend lists. Each cell is cut finer
 *  so the bands meet sharply, as Excel draws them; a wireframe one is its grid lines alone, in the bands' colours. */
function surface(out: Obj, option: Obj, view: View3D, flat: Obj, catNames: string[], rowNames: string[], look: Obj): Obj {
	const cats = catNames.length, rows = rowNames.length;
	const grid = new Map<string, number>();
	for (const p of Array.isArray(flat.data) ? (flat.data as unknown[]) : []) {
		if (!Array.isArray(p)) continue;
		const [k, si, v] = (p as unknown[]).map(number);
		if (k !== undefined && si !== undefined && v !== undefined) grid.set(`${k},${si}`, v);
	}
	const value = (k: number, si: number) => grid.get(`${k},${si}`);
	out.xAxis3D = numbered({ ...look }, catNames);
	out.yAxis3D = { ...numbered(axisLook(null), rowNames), axisLabel: { show: true, ...labelColor(null), formatter: (v: number) => rowNames[Math.round(v)] ?? "" } };
	out.zAxis3D = { type: "value", ...axisLook(null) };
	const bands = obj(option.visualMap);
	if (view.wireframe) {
		const lines: Obj[] = [];
		for (let si = 0; si < rows; si++) lines.push(gridLine(Array.from({ length: cats }, (_, k) => [k, si, value(k, si)])));
		for (let k = 0; k < cats; k++) lines.push(gridLine(Array.from({ length: rows }, (_, si) => [k, si, value(k, si)])));
		out.series = lines;
		out.visualMap = bands ? { ...bands, seriesIndex: lines.map((_, i) => i) } : undefined;
		return out;
	}
	const CUT = Math.max(2, Math.min(12, Math.floor(120 / Math.max(cats, rows))));
	const data: (number | string)[][] = [];
	const ny = (rows - 1) * CUT + 1, nx = (cats - 1) * CUT + 1;
	for (let j = 0; j < Math.max(ny, 1); j++) {
		for (let i = 0; i < Math.max(nx, 1); i++) {
			const x = i / CUT, y = j / CUT;
			const k = Math.min(Math.floor(x), cats - 2), si = Math.min(Math.floor(y), rows - 2);
			const corners = [value(k, si), value(k + 1, si), value(k, si + 1), value(k + 1, si + 1)];
			let z: number | string = "-";
			const [a, b, c, d] = corners;
			if (cats < 2 || rows < 2) z = value(Math.round(x), Math.round(y)) ?? "-";
			else if (a !== undefined && b !== undefined && c !== undefined && d !== undefined) {
				const tx = x - k, ty = y - si;
				z = a * (1 - tx) * (1 - ty) + b * tx * (1 - ty) + c * (1 - tx) * ty + d * tx * ty;
			}
			data.push([x, y, z]);
		}
	}
	out.visualMap = bands ? { ...bands, seriesIndex: 0 } : undefined;
	out.series = [{
		type: "surface", name: "", shading: "lambert", data, dataShape: [Math.max(ny, 1), Math.max(nx, 1)],
		wireframe: { show: false },
	}];
	return out;
}

/** One line of a wireframe surface: through its points, leaving gaps at empty cells. */
function gridLine(points: (number | undefined)[][]): Obj {
	return { type: "line3D", name: "", lineStyle: { width: 1.5 }, data: points.map(([x, y, z]) => [x, y, z ?? "-"]) };
}

/** A 3-D pie: each slice a solid wedge, as Excel tilts it by rotX. */
function pie(option: Obj, view: View3D, flat: Obj): Obj | null {
	const points = Array.isArray(flat.data) ? (flat.data as unknown[]) : [];
	const slices = points.map((d) => ({ name: text(obj(d)?.name) ?? "", value: num(d) ?? 0, color: text(at(d, "itemStyle", "color")) })).filter((d) => d.value > 0);
	const total = slices.reduce((t, d) => t + d.value, 0);
	if (!total) return null;
	const out: Obj = {
		...common(option),
		grid3D: { ...grid({ ...view, rAngAx: view.perspective === 0 }, 1, 1), ...room(option), show: false, boxHeight: 20 },
		xAxis3D: { min: -1, max: 1, show: false }, yAxis3D: { min: -1, max: 1, show: false }, zAxis3D: { min: 0, max: 1, show: false },
	};
	// Excel starts at twelve o'clock and goes clockwise.
	let start = Math.PI / 2;
	out.series = slices.map((d, i) => {
		const sweep = (d.value / total) * Math.PI * 2, from = start - sweep, to = start;
		start = from;
		return {
			type: "surface", name: d.name, parametric: true, shading: "lambert", wireframe: { show: false },
			itemStyle: { color: d.color ?? ["#4F81BD", "#C0504D", "#9BBB59", "#8064A2", "#4BACC6", "#F79646"][i % 6] },
			parametricEquation: wedge(from, to, 0.3),
		};
	});
	return out;
}

/** A wedge of a cylinder of radius 1 and height `h`, from angle `a` to `b`, as one closed parametric surface: u goes
 *  round the wedge (its two flat ends at either edge), v round its cross-section (bottom, outside, top, back in). */
function wedge(a: number, b: number, h: number): Obj {
	const END = 0.15;
	const angle = (u: number) => (u < END ? a : u > 1 + END ? b : a + ((u - END) / 1) * (b - a));
	const reach = (u: number) => (u < END ? u / END : u > 1 + END ? (1 + 2 * END - u) / END : 1);
	const radius = (u: number, v: number) => reach(u) * (v < 1 ? v : v < 2 ? 1 : v < 3 ? 3 - v : 0);
	const height = (v: number) => (v < 1 ? 0 : v < 2 ? (v - 1) * h : v < 3 ? h : (4 - v) * h);
	return {
		u: { min: 0, max: 1 + 2 * END, step: (1 + 2 * END) / Math.max(8, Math.ceil(((b - a) / (Math.PI * 2)) * 72)) },
		v: { min: 0, max: 4, step: 1 },
		x: (u: number, v: number) => radius(u, v) * Math.cos(angle(u)),
		y: (u: number, v: number) => radius(u, v) * Math.sin(angle(u)),
		z: (_u: number, v: number) => height(v),
	};
}
