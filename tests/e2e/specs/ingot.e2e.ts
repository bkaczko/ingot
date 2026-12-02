// Ingot in a real Obsidian: the grid, cell links, live values and tables in notes, the linked-cells panel, and editing.
// Runs on every configured device; the vault is reset before each test.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";

describe("Ingot", function () {
	before(async function () {
		// Collect uncaught errors for the final check.
		await browser.executeObsidian(() => {
			const w = window as any;
			w.__ingotErrors = [];
			window.addEventListener("error", (e) => w.__ingotErrors.push(String(e.message)));
			window.addEventListener("unhandledrejection", (e) => w.__ingotErrors.push(String(e.reason)));
		});
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
		await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Q1 money review", "", false);
		});
	});

	it("loads without errors", async function () {
		const loaded = await browser.executeObsidian(({ app }) => !!(app as any).plugins.plugins.ingot);
		expect(loaded).toBe(true);
	});

	it("opens a cell link in the grid, labels the cell and marks cells that notes mention", async function () {
		const grid = await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!F4", "", false);
			await sleep(800);
			(document.querySelector("[data-ref=F4]") as HTMLElement).click();
			return {
				bar: (document.querySelector(".ingot-cellinfo") as HTMLElement | null)?.innerText ?? "",
				marked: [...document.querySelectorAll<HTMLElement>(".ingot-has-notes")].map((e) => e.dataset.ref),
				links: document.querySelectorAll(".ingot-grid a.internal-link").length,
				tabs: [...document.querySelectorAll<HTMLElement>(".ingot-tab")].map((e) => e.innerText),
			};
		});
		expect(grid.bar).toContain("Groceries · Avg/mo");
		expect(grid.bar).toContain("=AVERAGE(B4:D4)");
		expect(grid.bar).toContain("Mentioned in Q1 money review");
		expect(grid.marked).toEqual(expect.arrayContaining(["E2", "E5", "E10", "E11", "F4"]));
		expect(grid.links).toBeGreaterThanOrEqual(5);
		expect(grid.tabs).toEqual(["Budget", "Net Worth"]);
	});

	for (const mode of ["preview", "source"] as const) {
		const where = mode === "preview" ? "Reading view" : "Live Preview";

		it(`shows live cell values in ${where}`, async function () {
			const got = await browser.executeObsidian(async ({ app }, mode) => {
				const leaf = app.workspace.getLeaf(false);
				await leaf.setViewState({ type: "markdown", state: { file: "Q1 money review.md", mode, source: false } });
				const view = leaf.view as any;
				if (mode === "source") view.editor.setCursor({ line: 0, ch: 0 });
				const root = mode === "source" ? ".cm-content" : ".markdown-preview-view";
				// Wait for the values rather than a fixed time: slower machines take longer to render.
				const read = () => [...view.containerEl.querySelectorAll(`${root} .ingot-cell`)].map((e: HTMLElement) => e.innerText);
				for (let i = 0; i < 50 && !(read().length >= 6 && read().every((t) => t)); i++) await sleep(100);
				return read();
			}, mode);
			expect(got.slice(0, 5)).toEqual(["$18,850.00", "$10,000.50", "53.1%", "$54,110.34", "-$510.48"]);
			expect(got[5]).toMatch(/^⚠/);
		});

		it(`renders embedded ranges as tables and single cells inline in ${where}`, async function () {
			const embeds = await browser.executeObsidian(async ({ app }, mode) => {
				const leaf = app.workspace.getLeaf(false);
				await leaf.setViewState({ type: "markdown", state: { file: "Q1 money review.md", mode, source: false } });
				const view = leaf.view as any;
				if (mode === "source") view.editor.setCursor({ line: 0, ch: 0 });
				const root = mode === "source" ? ".cm-content" : ".markdown-preview-view";
				const read = () => [...view.containerEl.querySelectorAll(`${root} .ingot-embed`)].map((e: HTMLElement) => ({ rows: e.querySelectorAll("tr").length, text: e.innerText.split("\n")[0] }));
				for (let i = 0; i < 50 && !(read().length >= 2 && read()[0]!.rows > 0 && read()[1]!.text); i++) await sleep(100);
				return read();
			}, mode);
			expect(embeds[0]?.rows).toBe(11);
			expect(embeds[1]?.text).toBe("$54,110.34");
		});
	}

	it("lists a note's cells in the linked cells panel and adds cell links to the link index", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			(app as any).commands.executeCommandById("ingot:show-linked-cells");
			await app.workspace.openLinkText("Groceries plan", "", false);
			await sleep(1000);
			return {
				panel: (document.querySelector(".ingot-linked-cells") as HTMLElement | null)?.innerText ?? "",
				links: Object.keys(app.metadataCache.resolvedLinks["Finance/Budget.xlsx"] ?? {}),
			};
		});
		// The panel opens in the right sidebar, which phones show only when it's swiped open; check the content either way.
		expect(r.panel).toContain("Budget!G4");
		expect(r.panel).toContain("Budget!G5");
		expect(r.links).toContain("Groceries plan.md");
	});

	it("saves a typed value, recalculates totals, moves down on Enter, and undoes", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await sleep(800);
			const grid = document.querySelector(".ingot-grid-wrap")!;
			(document.querySelector("td[data-ref=B4]") as HTMLElement).click();
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "6", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "-600";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await sleep(1500);
			let s = (await p.workbooks.get(f)).sheets[0];
			const after = { B4: s.cells.get("B4").text, E4: s.cells.get("E4").text, E10: s.cells.get("E10").text, moved: (document.querySelector(".is-highlighted") as HTMLElement | null)?.dataset.ref };
			await p.editor.undo(f);
			await sleep(1000);
			s = (await p.workbooks.get(f)).sheets[0];
			return { after, undone: { B4: s.cells.get("B4").text, E10: s.cells.get("E10").text } };
		});
		expect(r.after).toEqual({ B4: "-$600.00", E4: "-$1,619.05", E10: "$9,912.90", moved: "B5" });
		expect(r.undone).toEqual({ B4: "-$512.40", E10: "$10,000.50" });
	});

	it("keeps what you're typing when the file changes underneath (a sync)", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx") as any;
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await sleep(800);
			(document.querySelector("td[data-ref=B4]") as HTMLElement).click();
			document.querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			let blurred = false;
			input.addEventListener("blur", () => { blurred = true; });
			input.value = "-777";
			await sleep(100);
			// A machine without window focus (CI) can end the edit on its own; then only the save can be checked.
			const focusedBefore = !blurred && document.activeElement === input;
			// Another device saves the same file while the cell is still being typed in.
			await app.vault.modifyBinary(f, await app.vault.readBinary(f));
			await sleep(800);
			const still = document.querySelector<HTMLInputElement>(".ingot-input");
			const kept = still === input && input.value === "-777";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await sleep(1500);
			return { kept, focusedBefore, saved: (await p.workbooks.get(f)).sheets[0].cells.get("B4").text };
		});
		// Typing needs a focused window; some CI machines never give Obsidian focus, so the edit ends before it starts.
		if (!r.focusedBefore) this.skip();
		// The text box must survive the change (redrawing used to close it mid-typing), and the value must save.
		expect(r.kept).toBe(true);
		expect(r.saved).toBe("-$777.00");
	});

	it("creates a new spreadsheet", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			(app as any).commands.executeCommandById("ingot:new-spreadsheet");
			await sleep(1500);
			const file = app.workspace.getActiveFile();
			return { path: file?.path ?? "", grid: !!document.querySelector(".workspace-leaf.mod-active .ingot-grid") };
		});
		expect(r.path).toMatch(/\.xlsx$/);
		expect(r.grid).toBe(true);
	});

	it("raised no uncaught errors", async function () {
		const errors = await browser.executeObsidian(() => (window as any).__ingotErrors ?? []);
		expect(errors).toEqual([]);
	});
});
