// Real finger input on the formula graph, in the Obsidian Android app: taps, drags and pinches go through Android's own
// touch system (UiAutomator2), not events made up inside the page. Runs only on Android.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

interface Scene {
	/** CSS pixels from the page's top left to the canvas. */
	canvas: { x: number; y: number; w: number; h: number };
	ratio: number;
	view: { x: number; y: number; k: number };
	nodes: { id: string; x: number; y: number }[];
	selected: string | null;
}

const scene = () => browser.executeObsidian(({ app }) => {
	const v = app.workspace.getLeavesOfType("ingot-formula-graph").map((l) => l.view as any).find((x) => x.getState().file === "Finance/Rental model.xlsx");
	const b = (v.canvas as HTMLCanvasElement).getBoundingClientRect();
	return {
		canvas: { x: b.left, y: b.top, w: b.width, h: b.height }, ratio: window.devicePixelRatio,
		view: { ...v.view }, selected: v.selected as string | null,
		nodes: v.simNodes.map((n: any) => ({ id: n.id as string, x: n.x as number, y: n.y as number })),
	} as Scene;
});

/** Runs real touches in device pixels, outside the web page. */
async function touch(actions: Parameters<typeof browser.performActions>[0]): Promise<void> {
	const web = await browser.getContext();
	await browser.switchContext("NATIVE_APP");
	try {
		await browser.performActions(actions);
		await browser.releaseActions();
	} finally {
		await browser.switchContext(web as string);
	}
	await browser.pause(700);
}

/** Where the page's top left sits on the device screen, in device pixels. Obsidian's page sits in the outermost WebView,
 * which can take a moment to show up in Android's view tree. */
async function webOrigin(): Promise<{ x: number; y: number }> {
	const web = await browser.getContext();
	await browser.switchContext("NATIVE_APP");
	try {
		for (let i = 0; ; i++) {
			const views = await browser.$$("//android.webkit.WebView");
			const id = views.length ? await views[0]!.elementId : undefined;
			if (id) {
				const rect = await browser.getElementRect(id);
				return { x: rect.x, y: rect.y };
			}
			if (i >= 20) throw new Error("Obsidian's WebView isn't in Android's view tree");
			await browser.pause(500);
		}
	} finally {
		await browser.switchContext(web as string);
	}
}

describe("Touch on the formula graph (Android)", function () {
	/** Where the page's top left sits on the device screen, in device pixels. */
	let origin = { x: 0, y: 0 };

	before(async function () {
		if (device() !== "android") this.skip();
		await obsidianPage.resetVault();
		await browser.executeObsidian(async ({ app }) => {
			await (app as any).plugins.plugins.ingot.saveData({ askedAboutGraph: true });
			const file = app.vault.getFileByPath("Finance/Rental model.xlsx")!;
			await (app as any).plugins.plugins.ingot.showGraph(file);
			await (window as any).__ingotSettle(2500);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
		});
		origin = await webOrigin();
	});

	const toDevice = (s: Scene, worldX: number, worldY: number) => ({
		x: Math.round(origin.x + (s.canvas.x + s.view.x + worldX * s.view.k) * s.ratio),
		y: Math.round(origin.y + (s.canvas.y + s.view.y + worldY * s.view.k) * s.ratio),
	});
	const finger = (id: string, path: { x: number; y: number }[], hold = 80) => ({
		type: "pointer" as const, id, parameters: { pointerType: "touch" as const },
		actions: [
			{ type: "pointerMove" as const, duration: 0, x: path[0]!.x, y: path[0]!.y },
			{ type: "pointerDown" as const, button: 0 },
			{ type: "pause" as const, duration: hold },
			...path.slice(1).map((p) => ({ type: "pointerMove" as const, duration: 250, x: p.x, y: p.y })),
			{ type: "pointerUp" as const, button: 0 },
		],
	});

	it("a tap selects the node under the finger", async function () {
		const s = await scene();
		const target = s.nodes.find((n) => n.id === "Cash flow!B8:K8")!;
		await touch([finger("f1", [toDevice(s, target.x, target.y)])]);
		expect((await scene()).selected).toBe("Cash flow!B8:K8");
	});

	it("a tap on empty space clears the selection", async function () {
		const s = await scene();
		const p = { x: Math.round(origin.x + (s.canvas.x + 8) * s.ratio), y: Math.round(origin.y + (s.canvas.y + s.canvas.h - 8) * s.ratio) };
		await touch([finger("f1", [p])]);
		expect((await scene()).selected).toBeNull();
	});

	it("dragging empty space pans the picture", async function () {
		const s = await scene();
		// Start away from the screen's edges: Android's back gesture claims swipes that begin there.
		const start = { x: Math.round(origin.x + (s.canvas.x + s.canvas.w * 0.3) * s.ratio), y: Math.round(origin.y + (s.canvas.y + s.canvas.h - 40) * s.ratio) };
		await touch([finger("f1", [start, { x: start.x + 200, y: start.y - 150 }])]);
		const after = await scene();
		// 200 device pixels right and 150 up, in CSS pixels.
		expect(after.view.x - s.view.x).toBeGreaterThan(150 / s.ratio * 0.8);
		expect(s.view.y - after.view.y).toBeGreaterThan(100 / s.ratio * 0.8);
	});

	it("pinching out zooms in", async function () {
		const s = await scene();
		const cx = Math.round(origin.x + (s.canvas.x + s.canvas.w / 2) * s.ratio), cy = Math.round(origin.y + (s.canvas.y + s.canvas.h / 2) * s.ratio);
		await touch([
			finger("f1", [{ x: cx - 60, y: cy }, { x: cx - 260, y: cy }], 0),
			finger("f2", [{ x: cx + 60, y: cy }, { x: cx + 260, y: cy }], 0),
		]);
		expect((await scene()).view.k).toBeGreaterThan(s.view.k * 1.5);
	});

	it("dragging a node moves it, and it stays where it's dropped", async function () {
		// Back to the whole picture after the zoom above.
		await browser.executeObsidian(({ app }) => {
			const v = app.workspace.getLeavesOfType("ingot-formula-graph").map((l) => l.view as any).find((x) => x.getState().file === "Finance/Rental model.xlsx");
			v.moved = false;
			v.fit();
			v.draw();
		});
		const s = await scene();
		const n = s.nodes.find((x) => x.id === "Summary!B4")!;
		const from = toDevice(s, n.x, n.y);
		await touch([finger("f1", [from, { x: from.x + 120, y: from.y + 120 }], 150)]);
		await browser.pause(1500); // let the layout settle: the node shouldn't spring back
		const moved = (await scene()).nodes.find((x) => x.id === "Summary!B4")!;
		expect(Math.hypot(moved.x - n.x, moved.y - n.y)).toBeGreaterThan(20);
	});
});

describe("Touch on the grid (Android)", function () {
	before(async function () {
		if (device() !== "android") this.skip();
	});

	it("dragging a column letter's edge with a finger resizes the column", async function () {
		await obsidianPage.resetVault();
		const where = await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(1200);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const th = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid thead tr:first-child th:nth-child(4)")!;
			const grip = th.querySelector<HTMLElement>(".ingot-col-grip")!.getBoundingClientRect();
			return { x: grip.left + grip.width / 2, y: grip.top + grip.height / 2, width: th.getBoundingClientRect().width, ratio: window.devicePixelRatio };
		});
		const origin = await webOrigin();
		const from = { x: Math.round(origin.x + where.x * where.ratio), y: Math.round(origin.y + where.y * where.ratio) };
		await touch([{
			type: "pointer", id: "f1", parameters: { pointerType: "touch" },
			actions: [
				{ type: "pointerMove", duration: 0, x: from.x, y: from.y },
				{ type: "pointerDown", button: 0 },
				{ type: "pause", duration: 100 },
				{ type: "pointerMove", duration: 300, x: from.x + Math.round(60 * where.ratio), y: from.y },
				{ type: "pointerUp", button: 0 },
			],
		}]);
		await browser.pause(1500);
		const saved = await browser.executeObsidian(async ({ app }) => {
			const wb = await (app as any).plugins.plugins.ingot.workbooks.get(app.vault.getAbstractFileByPath("Finance/Budget.xlsx"));
			return (wb.sheets[0].widths?.get(3) ?? null) as number | null;
		});
		expect(saved).not.toBeNull();
		expect(Math.abs(saved! - (where.width + 60))).toBeLessThanOrEqual(4);
	});

	it("dragging a row number's edge with a finger resizes the row", async function () {
		await obsidianPage.resetVault();
		const where = await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(1200);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const th = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid tbody tr[data-row='3'] > th")!;
			const grip = th.querySelector<HTMLElement>(".ingot-row-grip")!.getBoundingClientRect();
			return { x: grip.left + grip.width / 2, y: grip.top + grip.height / 2, height: th.getBoundingClientRect().height, ratio: window.devicePixelRatio };
		});
		const origin = await webOrigin();
		const from = { x: Math.round(origin.x + where.x * where.ratio), y: Math.round(origin.y + where.y * where.ratio) };
		await touch([{
			type: "pointer", id: "f1", parameters: { pointerType: "touch" },
			actions: [
				{ type: "pointerMove", duration: 0, x: from.x, y: from.y },
				{ type: "pointerDown", button: 0 },
				{ type: "pause", duration: 100 },
				{ type: "pointerMove", duration: 300, x: from.x, y: from.y + Math.round(30 * where.ratio) },
				{ type: "pointerUp", button: 0 },
			],
		}]);
		await browser.pause(1500);
		const saved = await browser.executeObsidian(async ({ app }) => {
			const wb = await (app as any).plugins.plugins.ingot.workbooks.get(app.vault.getAbstractFileByPath("Finance/Budget.xlsx"));
			return (wb.sheets[0].heights?.get(3) ?? null) as number | null;
		});
		expect(saved).not.toBeNull();
		expect(Math.abs(saved! - (where.height + 30))).toBeLessThanOrEqual(4);
	});
});
