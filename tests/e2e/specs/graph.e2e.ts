// The formula graph in a real Obsidian: it opens beside a workbook, draws its blocks and inputs, traces a selected cell,
// and opens a node's cells in the sheet.
import { mkdirSync } from "fs";
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

describe("Formula graph", function () {
	before(async function () {
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
		mkdirSync(".e2e-output/graph", { recursive: true });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("draws a workbook's formulas as blocks, inputs and repeated numbers", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const file = app.vault.getFileByPath("Finance/Rental model.xlsx")!;
			await app.workspace.getLeaf(false).openFile(file);
			await (app as any).plugins.plugins.ingot.showGraph(file);
			await (window as any).__ingotSettle(1500);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const view = app.workspace.getLeavesOfType("ingot-formula-graph")[0]?.view as any;
			const kinds: Record<string, number> = {};
			for (const n of view.simNodes) kinds[n.node.kind] = (kinds[n.node.kind] ?? 0) + 1;
			const canvas = view.canvas as HTMLCanvasElement;
			// Every node should sit inside the canvas after fitting.
			const inside = view.simNodes.every((n: any) => {
				const x = n.x * view.view.k + view.view.x, y = n.y * view.view.k + view.view.y;
				return x >= 0 && y >= 0 && x <= canvas.clientWidth && y <= canvas.clientHeight;
			});
			// Count drawn pixels rather than trusting a screenshot: Android's emulator can't capture canvases.
			const px = view.ctx.getImageData(0, 0, canvas.width, canvas.height).data as Uint8ClampedArray;
			let painted = 0;
			for (let i = 3; i < px.length; i += 4) if (px[i]! > 0) painted++;
			const accent = view.colors.accent as string;
			return { kinds, links: view.simLinks.length, title: view.toolbarEl.innerText, inside, size: [canvas.clientWidth, canvas.clientHeight], painted, accent };
		});
		expect(r.kinds).toEqual({ block: 14, input: 7, constant: 2 });
		expect(r.links).toBeGreaterThan(20);
		expect(r.title).toContain("85 formulas in 14 blocks");
		expect(r.inside).toBe(true);
		expect(r.size[1]).toBeGreaterThan(150);
		expect(r.painted).toBeGreaterThan(5000);
		expect(r.accent).toMatch(/^rgb/); // a color the canvas understands
		await browser.saveScreenshot(`.e2e-output/graph/${device()}-whole.png`);
	});

	it("traces a cell and opens a node in the sheet", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const file = app.vault.getFileByPath("Finance/Rental model.xlsx")!;
			await app.workspace.getLeaf(false).openFile(file);
			const plugin = (app as any).plugins.plugins.ingot;
			await plugin.showGraph(file, { sheet: "Cash flow", ref: "E8" });
			await (window as any).__ingotSettle(1500);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const view = app.workspace.getLeavesOfType("ingot-formula-graph")[0]?.view as any;
			const shown = view.simNodes.map((n: any) => n.id).sort();
			const info = view.infoEl.innerText as string;
			return { shown, info, title: view.toolbarEl.innerText as string };
		});
		expect(r.title).toContain("Tracing Cash flow!B8:K8");
		// Two steps back and two on: NOI and debt service, what feeds them, and the tax and summary rows it feeds.
		expect(r.shown).toEqual(expect.arrayContaining(["Cash flow!B6:K6", "Cash flow!B7:K7", "Cash flow!B9:K9", "Summary!B1", "Summary!B4", "Assumptions!B5"]));
		expect(r.shown).not.toContain("Summary!B2"); // fed by NOI, a sibling: not part of the trace
		expect(r.info).toContain("=B6-B7");
		await browser.saveScreenshot(`.e2e-output/graph/${device()}-trace.png`);

		const opened = await browser.executeObsidian(async ({ app }) => {
			const view = app.workspace.getLeavesOfType("ingot-formula-graph")[0]?.view as any;
			[...view.infoEl.querySelectorAll("button")].find((b: HTMLElement) => b.innerText === "Open in sheet")!.click();
			await (window as any).__ingotSettle(800);
			const sheet = app.workspace.getLeavesOfType("ingot-xlsx").map((l) => l.view.containerEl.querySelector(".ingot-cellinfo")?.textContent ?? "");
			return sheet.join(" | ");
		});
		expect(opened).toContain("Cash flow!B8");
	});

	it("the trace button in the sheet opens the graph", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Rental model.xlsx#Summary!B5", "", false);
			await (window as any).__ingotSettle(800);
			(document.querySelector(".workspace-leaf.mod-active [data-ref=B5]") as HTMLElement).click();
			(document.querySelector(".workspace-leaf.mod-active .ingot-trace") as HTMLElement).click();
			await (window as any).__ingotSettle(1500);
			const view = app.workspace.getLeavesOfType("ingot-formula-graph")[0]?.view as any;
			view.selected = "Summary!B5";
			view.renderInfo();
			return view.infoEl.innerText as string;
		});
		expect(r).toContain("INDIRECT");
	});

	it("opens a big workbook one node per sheet, then one sheet's formulas", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const file = app.vault.getFileByPath("Finance/Annual plan.xlsx")!;
			const t = performance.now();
			await (app as any).plugins.plugins.ingot.showGraph(file);
			const view = app.workspace.getLeavesOfType("ingot-formula-graph").map((l) => l.view as any).find((v) => v.getState().file === file.path);
			for (let i = 0; i < 100 && !view.simNodes.length; i++) await sleep(50);
			const opened = performance.now() - t;
			await (window as any).__ingotSettle(500);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const overview = { nodes: view.simNodes.map((n: any) => n.node.kind), links: view.simLinks.length, all: view.graph.nodes.length };
			// Select the Mar sheet and open its formulas, as a tap and the button would.
			view.selected = "sheet:Mar";
			view.renderInfo();
			const info = view.infoEl.innerText as string;
			const button = [...view.infoEl.querySelectorAll("button")].find((b: HTMLElement) => b.innerText === "Show its formulas");
			if (!button) return { opened, overview, info, detail: { sheets: [], title: "" } };
			button.click();
			await (window as any).__ingotSettle(800);
			const detail = { sheets: [...new Set(view.simNodes.map((n: any) => n.node.sheet))].sort(), title: view.toolbarEl.innerText as string };
			return { opened, overview, info, detail };
		});
		expect(r.overview.all).toBeGreaterThan(300);
		expect(r.overview.nodes).toHaveLength(14); // Rates, Jan..Dec, Year
		expect(r.overview.nodes.every((k: string) => k === "sheet")).toBe(true);
		expect(r.overview.links).toBe(24); // Rates feeds each month; each month feeds Year
		expect(r.opened).toBeLessThan(3000);
		expect(r.info).toContain("Reads Rates");
		expect(r.info).toContain("Feeds Year");
		expect(r.detail.sheets).toEqual(["Mar", "Rates", "Year"]);
		expect(r.detail.title).toContain("All sheets");
		await browser.saveScreenshot(`.e2e-output/graph/${device()}-sheet-detail.png`);
	});
});
