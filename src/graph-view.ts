// The formula graph of a workbook, drawn like Obsidian's graph view: a force layout on a canvas, grouped and colored by
// sheet. Blocks (filled circles) are runs of one formula, inputs (rings) the typed values they read, diamonds numbers
// typed into two or more formulas. Select a node to see its formula and trace what feeds it and what it feeds.
import { ItemView, Notice, Platform, TFile, WorkspaceLeaf, setIcon } from "obsidian";
import { Simulation, SimulationLinkDatum, SimulationNodeDatum, forceCollide, forceLink, forceManyBody, forceSimulation, forceX, forceY } from "d3-force";
import type IngotPlugin from "./main";
import { FormulaGraph, GraphNode, buildGraph, levels, nodeAt, sheetDetail, sheetGraph, traced } from "./graph";
import { cellSubpath } from "./xlsx";
import { VIEW_TYPE_XLSX } from "./view";

export const VIEW_TYPE_GRAPH = "ingot-formula-graph";

interface GraphState {
	file?: string;
	/** Node id to trace from, or null for the whole workbook. */
	focus?: string | null;
	/** "sheets" for one node per sheet, "blocks" for every block; unset picks by size. */
	level?: "sheets" | "blocks" | null;
	/** One sheet's blocks, opened from the sheet overview. */
	sheet?: string | null;
	depth?: number;
}

interface SimNode extends SimulationNodeDatum {
	id: string;
	node: GraphNode;
	r: number;
	color: string;
}

type SimLink = SimulationLinkDatum<SimNode> & { source: SimNode; target: SimNode };

/** Obsidian's accent palette, one color per sheet in order. */
const PALETTE = ["--color-blue", "--color-green", "--color-orange", "--color-purple", "--color-cyan", "--color-pink", "--color-yellow", "--color-red"];

export class FormulaGraphView extends ItemView {
	private file: TFile | null = null;
	private graph: FormulaGraph | null = null;
	private focus: string | null = null;
	private level: "sheets" | "blocks" | null = null;
	/** Laid out once and not animated: too many nodes to step smoothly. */
	private still = false;
	private focusSheet: string | null = null;
	/** The graph on screen: the whole workbook, its sheets, one sheet, or a trace. */
	private display: FormulaGraph = { nodes: [], edges: [] };
	private depth = 2;
	private selected: string | null = null;

	private canvas!: HTMLCanvasElement;
	private ctx!: CanvasRenderingContext2D;
	private toolbarEl!: HTMLElement;
	private infoEl!: HTMLElement;
	private emptyEl!: HTMLElement;
	private sim: Simulation<SimNode, SimLink> | null = null;
	private simNodes: SimNode[] = [];
	private simLinks: SimLink[] = [];
	private byId = new Map<string, SimNode>();
	/** Positions kept across rebuilds (a save, a new focus) so the picture doesn't jump. */
	private positions = new Map<string, { x: number; y: number }>();
	private view = { x: 0, y: 0, k: 1 };
	private frame = 0;
	/** The window `frame` was asked of. */
	private frameWin: Window = window;
	/** Set once the user pans or zooms; until then, resizing the pane refits the picture. */
	private moved = false;
	private shownKey = "";
	/** Whether the layout flows top to bottom (a tall pane) rather than left to right. */
	private down = false;
	private colors = { edge: "", text: "", muted: "", accent: "", bg: "", warn: "", error: "", font: "" };
	private sheetColor = new Map<string, string>();
	/** Which side of its node each label went last time it was drawn. */
	private labelSide = new Map<string, number>();

	constructor(leaf: WorkspaceLeaf, private plugin: IngotPlugin) {
		super(leaf);
		this.navigation = true;
	}

	getViewType(): string {
		return VIEW_TYPE_GRAPH;
	}

	getDisplayText(): string {
		return this.file ? `Formulas of ${this.file.basename}` : "Formula graph";
	}

	getIcon(): string {
		return "waypoints";
	}

	getState(): Record<string, unknown> {
		return { file: this.file?.path, focus: this.focus, depth: this.depth, level: this.level, sheet: this.focusSheet };
	}

	async setState(state: GraphState, result: { history: boolean }): Promise<void> {
		const file = state.file ? this.app.vault.getAbstractFileByPath(state.file) : null;
		this.file = file instanceof TFile ? file : null;
		this.focus = state.focus ?? null;
		this.level = state.level ?? null;
		this.focusSheet = state.sheet ?? null;
		this.selected = this.focus;
		this.depth = state.depth ?? this.depth;
		await super.setState(state, result);
		await this.reloadGraph();
	}

	async onOpen(): Promise<void> {
		this.contentEl.empty();
		this.contentEl.addClass("ingot-graph-view");
		this.toolbarEl = this.contentEl.createDiv({ cls: "ingot-graph-toolbar" });
		const wrap = this.contentEl.createDiv({ cls: "ingot-graph-canvas" });
		this.canvas = wrap.createEl("canvas");
		this.ctx = this.canvas.getContext("2d")!;
		this.emptyEl = wrap.createDiv({ cls: "ingot-graph-empty" });
		this.infoEl = this.contentEl.createDiv({ cls: "ingot-graph-info" });
		this.readColors();
		this.listen();
		const resize = new ResizeObserver(() => this.resize());
		resize.observe(wrap);
		this.register(() => resize.disconnect());
		// The window it was in may never draw the next step, and the new one's screen can be sharper.
		this.registerEvent(this.app.workspace.on("layout-change", () => {
			if (this.frameWin === this.contentEl.win) return;
			this.frameWin.cancelAnimationFrame(this.frame);
			this.frameWin = this.contentEl.win;
			this.resize();
			if (this.sim && !this.still) this.animate();
		}));
		this.registerEvent(this.app.workspace.on("css-change", () => {
			this.readColors();
			this.draw();
		}));
		this.registerEvent(this.app.vault.on("modify", (f) => {
			if (f === this.file) void this.reloadGraph();
		}));
		this.registerEvent(this.app.vault.on("rename", (f) => {
			if (f === this.file) {
				(this.leaf as unknown as { updateHeader?: () => void }).updateHeader?.();
				this.renderToolbar();
			}
		}));
		this.registerEvent(this.app.vault.on("delete", (f) => {
			if (f === this.file) this.leaf.detach();
		}));
	}

	async onClose(): Promise<void> {
		this.sim?.stop();
		this.frameWin.cancelAnimationFrame(this.frame);
	}

	/** Reads the workbook and rebuilds the graph. */
	private async reloadGraph(): Promise<void> {
		if (!this.canvas) return;
		const file = this.file;
		if (!file) {
			this.graph = null;
			this.update();
			return;
		}
		try {
			const wb = await this.plugin.workbooks.get(file);
			if (file !== this.file) return;
			this.graph = buildGraph(wb);
			this.sheetColor = new Map(wb.sheets.map((s, i) => [s.name, this.paletteColor(i)]));
		} catch (e) {
			this.graph = null;
			new Notice(`Couldn't read ${file.name}: ${(e as Error).message}`);
		}
		if (this.focus && !this.graph?.nodes.some((n) => n.id === this.focus)) this.focus = null;
		if (this.focusSheet && !this.graph?.nodes.some((n) => n.sheet === this.focusSheet)) this.focusSheet = null;
		if (this.selected && !this.graph?.nodes.some((n) => n.id === this.selected)) this.selected = null;
		this.update();
	}

	/** Traces from a cell: the block or input holding it. Returns false if nothing reads it or feeds it. */
	traceCell(sheet: string, ref: string): boolean {
		const n = this.graph ? nodeAt(this.graph, sheet, ref) : undefined;
		if (!n) return false;
		this.focus = n.id;
		this.selected = n.id;
		this.update();
		return true;
	}

	/** Big workbooks (over 150 blocks and inputs, on two or more sheets) open one node per sheet. */
	private currentLevel(): "sheets" | "blocks" {
		if (this.level) return this.level;
		const g = this.graph;
		const sheets = new Set(g?.nodes.map((n) => n.sheet).filter(Boolean));
		return g && sheets.size > 1 && g.nodes.length > 150 ? "sheets" : "blocks";
	}

	private shownGraph(): FormulaGraph {
		const g = this.graph;
		if (!g) return { nodes: [], edges: [] };
		if (this.focus) {
			const keep = traced(g, this.focus, this.depth);
			return { nodes: g.nodes.filter((n) => keep.has(n.id)), edges: g.edges.filter((e) => keep.has(e.from) && keep.has(e.to)) };
		}
		if (this.focusSheet) return sheetDetail(g, this.focusSheet);
		return this.currentLevel() === "sheets" ? sheetGraph(g) : g;
	}

	private openSheet(sheet: string): void {
		this.focusSheet = sheet;
		this.selected = null;
		this.update();
	}

	/** Lays out the nodes on show (the whole workbook, or the trace around the focus). */
	private update(): void {
		this.renderToolbar();
		this.renderInfo();
		this.sim?.stop();
		const g = this.graph;
		this.display = this.shownGraph();
		const nodes = this.display.nodes;
		this.emptyEl.setText(!this.file ? "No workbook." : !g ? "" : g.nodes.length ? "" : "No formulas in this workbook.");
		this.emptyEl.toggle(!nodes.length);

		for (const n of this.simNodes) if (n.x !== undefined && n.y !== undefined) this.positions.set(n.id, { x: n.x, y: n.y });
		// Laid out like a model reads: what's typed in on the left, flowing right to the results, with each sheet in its
		// own band. Forces then untangle it within that shape.
		const sheets = [...this.sheetColor.keys()].filter((name) => nodes.some((n) => n.sheet === name));
		const level = levels(nodes.map((n) => n.id), this.display.edges);
		// A tall pane (a phone, a narrow split) flows top to bottom instead, to use its height.
		const down = this.tall();
		this.down = down;
		const anchor = (n: GraphNode) => {
			const i = sheets.indexOf(n.sheet);
			const along = (level.get(n.id) ?? 0) * (down ? 90 : 140);
			const across = i < 0 ? 0 : (i - (sheets.length - 1) / 2) * 160;
			return down ? { x: across, y: along } : { x: along, y: across };
		};
		this.simNodes = nodes.map((node) => {
			const at = this.positions.get(node.id) ?? anchor(node);
			return {
				id: node.id, node,
				r: node.kind === "constant" || node.kind === "external" ? 5 : node.kind === "sheet" ? 7 + 2.5 * Math.log2(node.cells + 1) : 4 + 2.2 * Math.log2(node.cells + 1),
				color: node.kind === "constant" ? this.colors.warn : node.kind === "external" ? this.colors.muted : this.sheetColor.get(node.sheet) ?? this.colors.muted,
				x: at.x + (Math.random() - 0.5) * 20, y: at.y + (Math.random() - 0.5) * 20,
			};
		});
		this.byId = new Map(this.simNodes.map((n) => [n.id, n]));
		this.simLinks = this.display.edges.filter((e) => this.byId.has(e.from) && this.byId.has(e.to)).map((e) => ({ source: this.byId.get(e.from)!, target: this.byId.get(e.to)! }));

		const many = this.simNodes.length > 400;
		this.sim = forceSimulation<SimNode, SimLink>(this.simNodes)
			.force("link", forceLink<SimNode, SimLink>(this.simLinks).distance(many ? 40 : 90).strength(0.3))
			.force("charge", forceManyBody<SimNode>().strength(many ? -60 : -250).distanceMax(500))
			.force("x", forceX<SimNode>((n) => anchor(n.node).x).strength(down ? 0.06 : 0.5))
			.force("y", forceY<SimNode>((n) => anchor(n.node).y).strength(down ? 0.5 : 0.06))
			// Room for the label under each node, so names don't print over each other.
			.force("collide", forceCollide<SimNode>((n) => (many ? n.r + 4 : Math.max(n.r + 18, Math.min(90, shortName(n.node).length * 3.8 + 6)))))
			.stop();
		// A new picture settles most of the way before its first frame, so it opens in place instead of flying apart and
		// can be fitted to the screen. A rebuild after a save starts from where the nodes were and just animates.
		const fresh = this.simNodes.some((n) => !this.positions.has(n.id));
		// Thousands of nodes take too long a step to animate smoothly: they're laid out once, within a time budget, and
		// then hold still.
		this.still = this.simNodes.length > 2000;
		if (this.still) {
			const t = performance.now();
			while (this.sim.alpha() > this.sim.alphaMin() && performance.now() - t < 1500) this.sim.tick();
		} else if (fresh) for (let i = 0; i < Math.min(250, 60000 / Math.max(this.simNodes.length, 1)); i++) this.sim.tick();
		// A new picture (first open, a trace, back to the whole workbook) is fitted to the screen; a save isn't.
		const key = `${this.focus}|${this.focusSheet}|${this.currentLevel()}`;
		if (fresh || key !== this.shownKey) {
			this.moved = false;
			this.fit();
		}
		this.shownKey = key;
		if (this.still) this.draw();
		else this.animate();
	}

	private animate(): void {
		this.frameWin.cancelAnimationFrame(this.frame);
		const win = this.frameWin = this.contentEl.win;
		const step = () => {
			if (!this.sim) return;
			this.sim.tick();
			this.draw();
			if (this.sim.alpha() > this.sim.alphaMin()) this.frame = win.requestAnimationFrame(step);
		};
		this.frame = win.requestAnimationFrame(step);
	}

	/** Zooms and pans so every node is on screen. */
	private fit(): void {
		const w = this.canvas.clientWidth, h = this.canvas.clientHeight;
		if (!this.simNodes.length || !w || !h) {
			this.view = { x: w / 2, y: h / 2, k: 1 };
			return;
		}
		let x1 = Infinity, y1 = Infinity, x2 = -Infinity, y2 = -Infinity;
		for (const n of this.simNodes) {
			x1 = Math.min(x1, n.x!); y1 = Math.min(y1, n.y!); x2 = Math.max(x2, n.x!); y2 = Math.max(y2, n.y!);
		}
		const k = Math.min(2, 0.9 * Math.min(w / Math.max(x2 - x1 + 170, 1), h / Math.max(y2 - y1 + 60, 1)));
		this.view = { k, x: w / 2 - k * (x1 + x2) / 2, y: h / 2 - k * (y1 + y2) / 2 };
	}

	private resize(): void {
		const ratio = this.contentEl.win.devicePixelRatio || 1;
		const w = this.canvas.parentElement!.clientWidth, h = this.canvas.parentElement!.clientHeight;
		this.canvas.width = Math.round(w * ratio);
		this.canvas.height = Math.round(h * ratio);
		this.canvas.style.setProperty("width", `${w}px`);
		this.canvas.style.setProperty("height", `${h}px`);
		// Turned sideways (or split differently) before the user moved anything: lay it out again for the new shape.
		if (!this.moved && this.graph && this.tall() !== this.down) {
			this.positions.clear();
			this.simNodes = [];
			this.update();
			return;
		}
		if (!this.moved) this.fit();
		this.draw();
	}

	private tall(): boolean {
		const box = this.canvas.parentElement;
		return !!box && box.clientHeight > box.clientWidth * 1.2;
	}

	private paletteColor(i: number): string {
		return this.cssColor(PALETTE[i % PALETTE.length]!, "#888");
	}

	/**
	 * A theme color as the canvas can use it. Themes write colors in forms a canvas can't parse (Obsidian's accent is
	 * `hsl(calc(...))`), so let the browser resolve it on an element first: computed colors always come back as rgb(). The
	 * element goes on the body, where the theme sets its colors, since this view may not be on screen yet.
	 */
	private cssColor(name: string, fallback: string): string {
		const probe = activeDocument.body.createSpan({ cls: "ingot-graph-probe" });
		probe.style.setProperty("color", `var(${name}, ${fallback})`);
		const color = getComputedStyle(probe).color;
		probe.remove();
		return color || fallback;
	}

	private readColors(): void {
		const font = getComputedStyle(activeDocument.body).getPropertyValue("--font-interface").trim() || "sans-serif";
		this.colors = {
			edge: this.cssColor("--graph-line", "#999"),
			text: this.cssColor("--text-normal", "#222"),
			muted: this.cssColor("--text-muted", "#777"),
			accent: this.cssColor("--interactive-accent", "#7f6df2"),
			bg: this.cssColor("--background-primary", "#fff"),
			warn: this.cssColor("--color-orange", "#e08a00"),
			error: this.cssColor("--text-error", "#d33"),
			font,
		};
		if (this.file && this.graph) {
			const sheets = [...this.sheetColor.keys()];
			this.sheetColor = new Map(sheets.map((s, i) => [s, this.paletteColor(i)]));
			for (const n of this.simNodes) n.color = n.node.kind === "constant" ? this.colors.warn : n.node.kind === "external" ? this.colors.muted : this.sheetColor.get(n.node.sheet) ?? this.colors.muted;
		}
	}

	private draw(): void {
		const { ctx, canvas, view, colors } = this;
		if (!ctx) return;
		const ratio = this.contentEl.win.devicePixelRatio || 1;
		ctx.setTransform(1, 0, 0, 1, 0, 0);
		ctx.clearRect(0, 0, canvas.width, canvas.height);
		ctx.setTransform(ratio * view.k, 0, 0, ratio * view.k, ratio * view.x, ratio * view.y);

		const sel = this.selected ? this.byId.get(this.selected) : undefined;
		const near = new Set<string>();
		if (sel) {
			near.add(sel.id);
			for (const l of this.simLinks) {
				if (l.source === sel) near.add(l.target.id);
				if (l.target === sel) near.add(l.source.id);
			}
		}
		const dim = (id: string) => (sel && !near.has(id) ? 0.15 : 1);

		// Edges, with an arrowhead where they meet the formula that reads them.
		ctx.lineWidth = 1 / view.k;
		for (const l of this.simLinks) {
			const a = l.source, b = l.target;
			const lit = sel && (a === sel || b === sel);
			ctx.globalAlpha = sel ? (lit ? 1 : 0.08) : 0.6;
			ctx.strokeStyle = lit ? colors.accent : colors.edge;
			ctx.fillStyle = ctx.strokeStyle;
			const dx = b.x! - a.x!, dy = b.y! - a.y!;
			const len = Math.hypot(dx, dy) || 1;
			const ux = dx / len, uy = dy / len;
			const ex = b.x! - ux * (b.r + 1), ey = b.y! - uy * (b.r + 1);
			ctx.beginPath();
			ctx.moveTo(a.x! + ux * a.r, a.y! + uy * a.r);
			ctx.lineTo(ex, ey);
			ctx.stroke();
			const s = Math.max(4, 5 / view.k);
			ctx.beginPath();
			ctx.moveTo(ex, ey);
			ctx.lineTo(ex - ux * s - uy * s * 0.5, ey - uy * s + ux * s * 0.5);
			ctx.lineTo(ex - ux * s + uy * s * 0.5, ey - uy * s - ux * s * 0.5);
			ctx.fill();
		}

		for (const n of this.simNodes) {
			ctx.globalAlpha = dim(n.id);
			const { x, y, r } = n as { x: number; y: number; r: number };
			ctx.beginPath();
			if (n.node.kind === "constant") {
				ctx.moveTo(x, y - r * 1.3); ctx.lineTo(x + r * 1.3, y); ctx.lineTo(x, y + r * 1.3); ctx.lineTo(x - r * 1.3, y); ctx.closePath();
			} else if (n.node.kind === "external") {
				ctx.rect(x - r, y - r, 2 * r, 2 * r);
			} else {
				ctx.arc(x, y, r, 0, 2 * Math.PI);
			}
			if (n.node.kind === "input") {
				ctx.fillStyle = colors.bg;
				ctx.fill();
				ctx.lineWidth = 2;
				ctx.strokeStyle = n.color;
				ctx.stroke();
			} else {
				ctx.fillStyle = n.color;
				ctx.fill();
			}
			if (n.node.dynamic) {
				ctx.setLineDash([3, 2]);
				ctx.lineWidth = 1.5;
				ctx.strokeStyle = colors.error;
				ctx.beginPath();
				ctx.arc(x, y, r + 3, 0, 2 * Math.PI);
				ctx.stroke();
				ctx.setLineDash([]);
			}
			if (n === sel) {
				ctx.lineWidth = 2.5 / view.k;
				ctx.strokeStyle = colors.accent;
				ctx.beginPath();
				ctx.arc(x, y, r + 4, 0, 2 * Math.PI);
				ctx.stroke();
			}
		}

		// The selection and its neighbors always show their labels.
		// Labels fade in as you zoom, like Obsidian's graph; a small graph always shows them.
		const fade = this.simNodes.length <= 60 ? 1 : Math.min(1, Math.max(0, (view.k - 0.6) / 0.4));
		const size = 12 / Math.max(view.k, 0.5);
		ctx.font = `${size}px ${colors.font}`;
		ctx.textAlign = "left";
		ctx.textBaseline = "top";
		ctx.fillStyle = colors.text;
		// Each label goes where it covers no other label or node: under its node if there's room, else above, right or
		// left. One with no room is left out (selecting its node shows it). The selection, its neighbors and bigger nodes
		// get the first pick, and a label keeps its side while the picture moves, so labels don't jump about.
		const w = canvas.width / ratio / view.k, h = canvas.height / ratio / view.k;
		const x0 = -view.x / view.k, y0 = -view.y / view.k;
		const shown = this.simNodes.filter((n) => n.x! > x0 - 200 && n.x! < x0 + w + 200 && n.y! > y0 - 60 && n.y! < y0 + h + 60);
		const boxes = new LabelBoxes(size * 8);
		for (const n of shown) boxes.add({ x0: n.x! - n.r, y0: n.y! - n.r, x1: n.x! + n.r, y1: n.y! + n.r });
		const rank = (n: SimNode) => (n === sel ? 1e6 : near.has(n.id) ? 1e5 : n.r);
		const lineH = size * 1.2, gap = 3, pad = size * 0.15;
		for (const n of shown.sort((a, b) => rank(b) - rank(a))) {
			const a = sel ? (near.has(n.id) ? 1 : fade * 0.15) : fade;
			if (a <= 0.01) continue;
			const text = shortName(n.node);
			const tw = ctx.measureText(text).width;
			const x = n.x!, y = n.y!, r = n.r;
			const spots = [
				{ x0: x - tw / 2, y0: y + r + gap }, // under
				{ x0: x - tw / 2, y0: y - r - gap - lineH }, // above
				{ x0: x + r + gap, y0: y - lineH / 2 }, // right
				{ x0: x - r - gap - tw, y0: y - lineH / 2 }, // left
			].map((s) => ({ ...s, x1: s.x0 + tw, y1: s.y0 + lineH }));
			const last = this.labelSide.get(n.id) ?? 0;
			const order = [last, ...[0, 1, 2, 3].filter((i) => i !== last)];
			const fits = (b: Box) => !boxes.hits({ x0: b.x0 - pad, y0: b.y0 - pad, x1: b.x1 + pad, y1: b.y1 + pad });
			let side = order.find((i) => fits(spots[i]!));
			if (side === undefined) {
				// The selection and its neighbors are always labelled, even if it means overlapping.
				if (!near.has(n.id)) continue;
				side = 0;
			}
			this.labelSide.set(n.id, side);
			const b = spots[side]!;
			boxes.add(b);
			ctx.globalAlpha = a;
			ctx.fillText(text, b.x0, b.y0);
		}
		ctx.globalAlpha = 1;
	}

	/** Pan, zoom, drag nodes, tap to select; mouse, trackpad and touch. */
	private listen(): void {
		const c = this.canvas;
		const pointers = new Map<number, { x: number; y: number }>();
		let drag: SimNode | null = null;
		let moved = 0;
		let pinch = 0;
		const local = (e: MouseEvent) => {
			const b = c.getBoundingClientRect();
			return { x: e.clientX - b.left, y: e.clientY - b.top };
		};
		const toWorld = (p: { x: number; y: number }) => ({ x: (p.x - this.view.x) / this.view.k, y: (p.y - this.view.y) / this.view.k });
		const zoomAt = (p: { x: number; y: number }, factor: number) => {
			const k = Math.min(8, Math.max(0.05, this.view.k * factor));
			const w = toWorld(p);
			this.view = { k, x: p.x - w.x * k, y: p.y - w.y * k };
			this.moved = true;
			this.draw();
		};

		c.addEventListener("pointerdown", (e) => {
			c.setPointerCapture(e.pointerId);
			pointers.set(e.pointerId, local(e));
			moved = 0;
			if (pointers.size === 1) {
				drag = this.hit(local(e));
				if (drag) {
					drag.fx = drag.x;
					drag.fy = drag.y;
				}
			} else {
				if (drag) {
					drag.fx = drag.fy = null;
					drag = null;
				}
				const [a, b] = [...pointers.values()];
				pinch = Math.hypot(a!.x - b!.x, a!.y - b!.y);
			}
		});
		c.addEventListener("pointermove", (e) => {
			const prev = pointers.get(e.pointerId);
			if (!prev) return;
			const p = local(e);
			pointers.set(e.pointerId, p);
			moved += Math.hypot(p.x - prev.x, p.y - prev.y);
			if (pointers.size === 2) {
				const [a, b] = [...pointers.values()];
				const d = Math.hypot(a!.x - b!.x, a!.y - b!.y);
				if (pinch) zoomAt({ x: (a!.x + b!.x) / 2, y: (a!.y + b!.y) / 2 }, d / pinch);
				pinch = d;
			} else if (drag && moved > 3) {
				const w = toWorld(p);
				drag.fx = w.x;
				drag.fy = w.y;
				if (this.still) {
					drag.x = w.x;
					drag.y = w.y;
					this.draw();
				} else {
					this.sim?.alphaTarget(0.2);
					if (this.sim && this.sim.alpha() < 0.2) this.sim.alpha(0.2);
					this.animate();
				}
			} else if (!drag) {
				this.view.x += p.x - prev.x;
				this.view.y += p.y - prev.y;
				this.moved = true;
				this.draw();
			}
		});
		const up = (e: PointerEvent) => {
			const p = pointers.get(e.pointerId);
			pointers.delete(e.pointerId);
			if (pointers.size) return;
			pinch = 0;
			if (drag) {
				// A node that was dragged stays where it's dropped (until the picture is laid out again); one that was only
				// tapped is let go.
				if (moved <= 3) drag.fx = drag.fy = null;
				this.sim?.alphaTarget(0);
			}
			if (moved <= 3 && p && e.type === "pointerup") {
				const hit = this.hit(p);
				this.selected = hit?.id ?? null;
				this.renderInfo();
				this.draw();
			}
			drag = null;
		};
		c.addEventListener("pointerup", up);
		c.addEventListener("pointercancel", up);
		c.addEventListener("wheel", (e) => {
			e.preventDefault();
			zoomAt(local(e), Math.exp(-e.deltaY * (e.ctrlKey ? 0.01 : 0.002)));
		}, { passive: false });
		c.addEventListener("dblclick", (e) => {
			const hit = this.hit(local(e));
			if (hit?.node.kind === "sheet") this.openSheet(hit.node.sheet);
			else if (hit) void this.openInSheet(hit.node);
		});
	}

	private hit(p: { x: number; y: number }): SimNode | null {
		const x = (p.x - this.view.x) / this.view.k, y = (p.y - this.view.y) / this.view.k;
		const slop = (Platform.isMobile ? 14 : 4) / this.view.k;
		let best: SimNode | null = null, bestD = Infinity;
		for (const n of this.simNodes) {
			const d = Math.hypot(n.x! - x, n.y! - y) - n.r;
			if (d < slop && d < bestD) {
				best = n;
				bestD = d;
			}
		}
		return best;
	}

	private renderToolbar(): void {
		const bar = this.toolbarEl;
		if (!bar) return;
		bar.empty();
		const g = this.graph;
		const back = (text: string, go: () => void) => {
			const b = bar.createEl("button", { cls: "ingot-graph-button", text });
			b.onclick = go;
		};
		if (this.focus && g) {
			back(this.focusSheet ? `Back to ${this.focusSheet}` : "Whole workbook", () => {
				this.focus = null;
				this.update();
			});
			const node = g.nodes.find((n) => n.id === this.focus);
			bar.createSpan({ cls: "ingot-graph-title", text: `Tracing ${node ? displayName(node) : this.focus}` });
			const depth = bar.createEl("label", { cls: "ingot-graph-depth", text: "Steps " });
			const slider = depth.createEl("input", { attr: { type: "range", min: "1", max: "6", step: "1", "aria-label": "Steps to trace" } });
			// On a phone or tablet its drag is its own, not a swipe that opens Obsidian's sidebar.
			slider.dataset.ignoreSwipe = "true";
			slider.value = String(this.depth);
			const shown = depth.createSpan({ text: String(this.depth) });
			slider.oninput = () => shown.setText(slider.value);
			slider.onchange = () => {
				this.depth = Number(slider.value);
				this.update();
			};
		} else if (this.focusSheet && g) {
			back("All sheets", () => {
				this.focusSheet = null;
				this.selected = null;
				this.update();
			});
			const blocks = g.nodes.filter((n) => n.kind === "block" && n.sheet === this.focusSheet);
			bar.createSpan({ cls: "ingot-graph-title", text: `${this.focusSheet}: ${blocks.length} block${blocks.length === 1 ? "" : "s"}, and what they read or feed on other sheets` });
		} else if (g) {
			const blocks = g.nodes.filter((n) => n.kind === "block");
			const formulas = blocks.reduce((s, n) => s + n.cells, 0);
			bar.createSpan({ cls: "ingot-graph-title", text: `${formulas} formula${formulas === 1 ? "" : "s"} in ${blocks.length} block${blocks.length === 1 ? "" : "s"}` });
			if (new Set(g.nodes.map((n) => n.sheet).filter(Boolean)).size > 1) {
				const levels = bar.createDiv({ cls: "ingot-graph-levels" });
				for (const [value, text] of [["sheets", "Sheets"], ["blocks", "Blocks"]] as const) {
					const b = levels.createEl("button", { text, cls: this.currentLevel() === value ? "is-active" : "" });
					b.onclick = () => {
						this.level = value;
						this.selected = null;
						this.update();
					};
				}
			}
		}
		// A key to the sheet colours, while there are few enough for the colours to tell them apart.
		const shown = new Set(g ? this.shownGraph().nodes.filter((n) => n.kind !== "sheet").map((n) => n.sheet).filter(Boolean) : []);
		if (shown.size > 1 && shown.size <= 8) {
			const legend = bar.createDiv({ cls: "ingot-graph-legend" });
			for (const [sheet, color] of this.sheetColor) {
				if (!shown.has(sheet)) continue;
				const chip = legend.createSpan({ cls: "ingot-graph-chip", text: sheet });
				chip.style.setProperty("--chip-color", color);
			}
		}
		const fit = bar.createEl("button", { cls: "ingot-graph-fit clickable-icon", attr: { "aria-label": "Fit to view" } });
		setIcon(fit, "maximize");
		fit.onclick = () => {
			this.moved = false;
			this.fit();
			this.draw();
		};
	}

	private renderInfo(): void {
		const el = this.infoEl;
		if (!el) return;
		el.empty();
		const g = this.graph;
		const n = g && this.selected ? g.nodes.find((x) => x.id === this.selected) ?? this.display.nodes.find((x) => x.id === this.selected) : undefined;
		if (!g || !n) {
			const sheets = this.display.nodes.some((x) => x.kind === "sheet");
			el.setText(!g?.nodes.length ? "" : sheets ? (Platform.isMobile ? "Tap a sheet to see it." : "Select a sheet to see it. Double-click to open its formulas.") : Platform.isMobile ? "Tap a circle to see its formula." : "Select a circle to see its formula. Double-click to open it in the sheet.");
			return;
		}
		if (n.kind === "sheet") {
			el.createDiv({ cls: "ingot-graph-head" }).createSpan({ cls: "ingot-graph-name", text: n.sheet });
			const blocks = g.nodes.filter((x) => x.kind === "block" && x.sheet === n.sheet).length;
			const from = this.display.edges.filter((e) => e.to === n.id).map((e) => e.from.replace(/^sheet:/, ""));
			const to = this.display.edges.filter((e) => e.from === n.id).map((e) => e.to.replace(/^sheet:/, ""));
			el.createDiv({ cls: "ingot-graph-meta", text: `${n.cells} formula${n.cells === 1 ? "" : "s"} in ${blocks} block${blocks === 1 ? "" : "s"}` });
			if (from.length) el.createDiv({ cls: "ingot-graph-meta", text: `Reads ${from.join(", ")}` });
			if (to.length) el.createDiv({ cls: "ingot-graph-meta", text: `Feeds ${to.join(", ")}` });
			const actions = el.createDiv({ cls: "ingot-graph-actions" });
			const show = actions.createEl("button", { cls: "mod-cta", text: "Show its formulas" });
			show.onclick = () => this.openSheet(n.sheet);
			return;
		}
		const head = el.createDiv({ cls: "ingot-graph-head" });
		head.createSpan({ cls: "ingot-graph-name", text: n.label || displayName(n) });
		if (n.label) head.createSpan({ cls: "ingot-graph-where", text: displayName(n) });
		const reads = g.edges.filter((e) => e.to === n.id).length;
		const feeds = g.edges.filter((e) => e.from === n.id).length;
		const kind = n.kind === "block" ? (n.cells > 1 ? `${n.cells} cells, one formula` : "Formula") : n.kind === "input" ? (n.cells > 1 ? `${n.cells} typed values` : "Typed value") : n.kind === "constant" ? (n.id.startsWith("name:") ? `Named value = ${n.label}` : "Number typed into formulas") : "Another workbook";
		el.createDiv({ cls: "ingot-graph-meta", text: `${kind} · reads ${reads} · feeds ${feeds}` });
		if (n.formula) el.createDiv({ cls: "ingot-formula", text: `=${n.formula}` });
		if (n.hardcoded?.length) el.createDiv({ cls: "ingot-graph-note", text: `Typed-in number${n.hardcoded.length > 1 ? "s" : ""}: ${n.hardcoded.join(", ")}` });
		if (n.kind === "constant" && !n.id.startsWith("name:")) el.createDiv({ cls: "ingot-graph-note", text: `${n.label}. If it's one value (a rate, a target), it could live in one cell they all read.` });
		if (n.dynamic) el.createDiv({ cls: "ingot-graph-warning", text: "Picks its cells while calculating (INDIRECT, OFFSET or a table column), so some of what feeds it isn't drawn." });
		const actions = el.createDiv({ cls: "ingot-graph-actions" });
		if (n.kind === "block" || n.kind === "input") {
			const open = actions.createEl("button", { cls: "mod-cta", text: "Open in sheet" });
			open.onclick = () => void this.openInSheet(n);
		}
		if (this.focus !== n.id) {
			const trace = actions.createEl("button", { text: "Trace" });
			trace.onclick = () => {
				this.focus = n.id;
				this.update();
			};
		}
	}

	/** Shows the node's cells in the spreadsheet, in a tab already showing it if there is one. */
	private async openInSheet(n: GraphNode): Promise<void> {
		if (!this.file || (n.kind !== "block" && n.kind !== "input")) return;
		const subpath = `#${cellSubpath(n.sheet, n.range)}`;
		const { workspace } = this.app;
		const open = workspace.getLeavesOfType(VIEW_TYPE_XLSX).find((l) => (l.view as { file?: TFile }).file === this.file);
		if (open) {
			open.setEphemeralState({ subpath });
			await workspace.revealLeaf(open);
			return;
		}
		const leaf = Platform.isMobile ? workspace.getLeaf("tab") : workspace.getLeaf("split", "vertical");
		await leaf.openFile(this.file, { eState: { subpath } });
	}
}

/** "Budget!B2:B40". */
function displayName(n: GraphNode): string {
	return n.kind === "block" || n.kind === "input" ? `${n.sheet}!${n.range}` : n.kind === "sheet" ? n.sheet : n.range;
}

interface Box { x0: number; y0: number; x1: number; y1: number }

/** Rectangles already drawn, in a grid so checking a new one only looks at those nearby. */
class LabelBoxes {
	private cells = new Map<string, Box[]>();
	constructor(private size: number) {}

	private keys(b: Box): string[] {
		const out: string[] = [];
		for (let i = Math.floor(b.x0 / this.size); i <= Math.floor(b.x1 / this.size); i++) {
			for (let j = Math.floor(b.y0 / this.size); j <= Math.floor(b.y1 / this.size); j++) out.push(`${i},${j}`);
		}
		return out;
	}

	add(b: Box): void {
		for (const k of this.keys(b)) {
			const list = this.cells.get(k);
			if (list) list.push(b);
			else this.cells.set(k, [b]);
		}
	}

	hits(b: Box): boolean {
		for (const k of this.keys(b)) {
			for (const o of this.cells.get(k) ?? []) if (b.x0 < o.x1 && o.x0 < b.x1 && b.y0 < o.y1 && o.y0 < b.y1) return true;
		}
		return false;
	}
}

/** What's written under a node: its label if it has one, else where it is. */
function shortName(n: GraphNode): string {
	const s = n.label && n.kind !== "constant" ? n.label : n.kind === "block" || n.kind === "input" ? n.range : n.range;
	return s.length > 28 ? `${s.slice(0, 27)}…` : s;
}
