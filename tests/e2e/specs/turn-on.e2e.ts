// Turning Ingot on (or updating it, which turns it off and on) while notes are already open.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";

describe("Turning Ingot on with notes open", function () {
	before(async function () {
		await browser.executeObsidian(async ({ plugins }) => {
			const w = window as any;
			w.__ingotErrors = [];
			window.addEventListener("error", (e) => w.__ingotErrors.push(String(e.message)));
			window.addEventListener("unhandledrejection", (e) => w.__ingotErrors.push(String(e.reason)));
			await (plugins as any).ingot.saveData({ askedAboutGraph: true });
			/** Waits for something to be true, up to 10 seconds; returns whether it was. */
			w.__until = async (check: () => boolean) => {
				for (let i = 0; i < 100 && !check(); i++) await sleep(100);
				return check();
			};
		});
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
		await browser.executeObsidian(async ({ app }) => {
			const plugins = (app as any).plugins;
			app.workspace.detachLeavesOfType("markdown");
			app.workspace.detachLeavesOfType("canvas");
			await plugins.disablePlugin("ingot");
		});
	});

	afterEach(async function () {
		await browser.executeObsidian(async ({ app }) => {
			const plugins = (app as any).plugins;
			if (!plugins.plugins.ingot) await plugins.enablePlugin("ingot");
		});
	});

	for (const mode of ["source", "preview"] as const) {
		const where = mode === "preview" ? "Reading view" : "Live Preview";

		it(`shows tables and cell values in a note open in ${where}`, async function () {
			const r = await browser.executeObsidian(async ({ app }, mode) => {
				const leaf = app.workspace.getLeaf(false);
				await leaf.setViewState({ type: "markdown", active: true, state: { file: "Q1 money review.md", mode, source: false } });
				const root = mode === "source" ? ".cm-content" : ".markdown-preview-view";
				const all = (sel: string) => [...leaf.view.containerEl.querySelectorAll<HTMLElement>(`${root} ${sel}`)];
				const box = () => all(".file-embed").length;
				await (window as any).__until(() => box() > 0);
				const before = { boxes: box(), ingot: all(".ingot-embed, .ingot-cell").length };
				await (app as any).plugins.enablePlugin("ingot");
				await (window as any).__until(() => all(".ingot-embed tr").length >= 11 && all("span.ingot-cell").length >= 6 && all("span.ingot-cell").every((e) => e.innerText));
				const state = leaf.getViewState().state as any;
				return { before, boxes: box(), rows: all(".ingot-embed tr").length, first: all("span.ingot-cell")[0]?.innerText, state: { file: state.file, mode: state.mode, source: state.source } };
			}, mode);
			expect(r.before.boxes).toBeGreaterThan(0);
			expect(r.before.ingot).toBe(0);
			expect(r.boxes).toBe(0);
			expect(r.rows).toBe(11);
			expect(r.first).toBe("$18,850.00");
			expect(r.state).toEqual({ file: "Q1 money review.md", mode, source: false });
		});
	}

	it("shows a whole dropped-in spreadsheet, and one inside another note or a canvas", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const until = (window as any).__until;
			await app.vault.create("Dropped.md", "Here:\n\n![[Finance/Budget.xlsx]]\n");
			await app.vault.create("Outer.md", "Inside:\n\n![[Dropped]]\n");
			await app.vault.create("Board.canvas", JSON.stringify({ nodes: [{ id: "a", type: "file", file: "Dropped.md", x: 0, y: 0, width: 600, height: 500 }], edges: [] }));
			const open = async (file: string, type: string) => {
				const leaf = app.workspace.getLeaf("tab");
				await leaf.setViewState({ type, active: true, state: { file, mode: "source", source: false } });
				await sleep(1000);
				return leaf;
			};
			const leaves = [await open("Dropped.md", "markdown"), await open("Outer.md", "markdown"), await open("Board.canvas", "canvas")];
			const rows = (leaf: (typeof leaves)[number]) => leaf.view.containerEl.querySelectorAll(".ingot-embed tr").length;
			const before = leaves.map(rows);
			await (app as any).plugins.enablePlugin("ingot");
			await until(() => rows(leaves[2]!) > 0);
			const active = leaves.indexOf(app.workspace.getMostRecentLeaf()!);
			// Tabs in the background only draw once they're brought to the front.
			const after: number[] = [];
			for (const leaf of leaves) {
				await app.workspace.revealLeaf(leaf);
				await until(() => rows(leaf) > 0);
				after.push(rows(leaf));
			}
			leaves.forEach((l) => l.detach());
			return { before, after, active };
		});
		expect(r.before).toEqual([0, 0, 0]);
		expect(r.active).toBe(2);
		for (const n of r.after) expect(n).toBeGreaterThanOrEqual(10);
	});

	it("keeps what was just typed, the cursor and the file as they were", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const leaf = app.workspace.getLeaf(false);
			await leaf.setViewState({ type: "markdown", active: true, state: { file: "Q1 money review.md", mode: "source", source: false } });
			const file = app.vault.getFileByPath("Q1 money review.md")!;
			const original = await app.vault.read(file);
			const editor = (leaf.view as any).editor;
			editor.replaceRange("typed just now ", { line: 2, ch: 2 });
			editor.setCursor({ line: 2, ch: 17 });
			await (app as any).plugins.enablePlugin("ingot");
			await (window as any).__until(() => leaf.view.containerEl.querySelectorAll(".ingot-embed tr").length >= 11);
			await sleep(2500);
			const now = (leaf.view as any).editor;
			return { redrawn: leaf.view.containerEl.querySelectorAll(".ingot-embed tr").length, saved: await app.vault.read(file), shown: now.getValue(), expected: original.replace("- Q1 income", "- typed just now Q1 income"), cursor: { line: now.getCursor().line, ch: now.getCursor().ch } };
		});
		expect(r.redrawn).toBe(11);
		expect(r.expected).toContain("typed just now");
		expect(r.saved).toBe(r.expected);
		expect(r.shown).toBe(r.expected);
		expect(r.cursor).toEqual({ line: 2, ch: 17 });
	});

	it("leaves notes without spreadsheets alone, and doesn't rewrite files", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			await app.vault.create("Plain.md", "Nothing to see.\n");
			const plain = app.workspace.getLeaf(false);
			await plain.setViewState({ type: "markdown", active: true, state: { file: "Plain.md", mode: "source", source: false } });
			const other = app.workspace.getLeaf("split");
			await other.setViewState({ type: "markdown", state: { file: "Q1 money review.md", mode: "source", source: false } });
			await sleep(500);
			const view = plain.view;
			const mtime = () => app.vault.getFileByPath("Q1 money review.md")!.stat.mtime;
			const before = mtime();
			await (app as any).plugins.enablePlugin("ingot");
			await (window as any).__until(() => other.view.containerEl.querySelectorAll(".ingot-embed tr").length >= 11);
			await sleep(2500);
			const out = { redrawn: other.view.containerEl.querySelectorAll(".ingot-embed tr").length, same: plain.view === view, rewritten: mtime() !== before };
			other.detach();
			return out;
		});
		expect(r).toEqual({ redrawn: 11, same: true, rewritten: false });
	});

	it("keeps working after an update: tables redraw and follow the file", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const plugins = (app as any).plugins;
			const until = (window as any).__until;
			await plugins.enablePlugin("ingot");
			const leaf = app.workspace.getLeaf(false);
			await leaf.setViewState({ type: "markdown", active: true, state: { file: "Q1 money review.md", mode: "source", source: false } });
			const table = () => leaf.view.containerEl.querySelector<HTMLElement>(".ingot-embed-table");
			await until(() => !!table());
			await plugins.disablePlugin("ingot");
			await plugins.enablePlugin("ingot");
			await until(() => !!table() && leaf.view.containerEl.querySelectorAll("span.ingot-cell").length >= 6);
			const f = app.vault.getFileByPath("Finance/Budget.xlsx")!;
			await plugins.plugins.ingot.editor.edit(f, "Budget", "B4", "-600");
			await until(() => !!table()?.innerText.includes("-$600.00"));
			return { tables: leaf.view.containerEl.querySelectorAll(".ingot-embed-table").length, text: table()?.innerText ?? "" };
		});
		expect(r.tables).toBe(1);
		expect(r.text).toContain("-$600.00");
	});

	it("raised no uncaught errors", async function () {
		const errors = await browser.executeObsidian(() => (window as any).__ingotErrors ?? []);
		expect(errors).toEqual([]);
	});
});
