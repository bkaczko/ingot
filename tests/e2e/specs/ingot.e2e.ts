// Ingot in a real Obsidian: the grid, cell links, live values and tables in notes, the linked-cells panel, and editing.
// Runs on every configured device; the vault is reset before each test.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";

/** A workbook with one sheet, "Ledger", of `rows` rows: a row number and an amount. */
async function longBook(rows: number): Promise<Uint8Array> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"><sheets><sheet name="Ledger" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	const body: string[] = [];
	for (let r = 1; r <= rows; r++) body.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c><c r="B${r}"><v>${(r * 7) % 1000}</v></c></row>`);
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${body.join("")}</sheetData></worksheet>`);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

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
			await (window as any).__ingotSettle(800);
			(document.querySelector("[data-ref=F4]") as HTMLElement).click();
			return {
				bar: (document.querySelector(".ingot-cellinfo") as HTMLElement | null)?.innerText ?? "",
				marked: [...document.querySelectorAll<HTMLElement>(".ingot-has-notes")].map((e) => e.dataset.ref),
				links: document.querySelectorAll(".ingot-grid a.internal-link").length,
				tabs: [...document.querySelectorAll<HTMLElement>(".ingot-tab")].map((e) => e.innerText),
				padding: getComputedStyle(document.querySelector(".ingot-view")!).padding,
			};
		});
		// The grid runs to the pane's edges: Obsidian's default view padding is off.
		expect(grid.padding).toBe("0px");
		expect(grid.bar).toContain("Groceries · Avg/mo");
		expect(grid.bar).toContain("=AVERAGE(B4:D4)");
		expect(grid.bar).toContain("Mentioned in Q1 money review");
		expect(grid.marked).toEqual(expect.arrayContaining(["E2", "E5", "E10", "E11", "F4"]));
		expect(grid.links).toBeGreaterThanOrEqual(5);
		expect(grid.tabs).toEqual(["Budget", "Net Worth"]);
	});

	it("opens a link to a cell past the sheet's data at that cell, in the middle of the view", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!T60", "", false);
			await (window as any).__ingotSettle(800);
			const wrap = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!.getBoundingClientRect();
			const td = document.querySelector<HTMLElement>(".workspace-leaf.mod-active td[data-ref=T60]");
			const box = td?.getBoundingClientRect();
			return { found: !!td, selected: !!td?.hasClass("is-highlighted"), inView: !!box && box.left >= wrap.left && box.right <= wrap.right && box.top >= wrap.top && box.bottom <= wrap.bottom, centered: !!box && Math.abs((box.top + box.bottom) / 2 - (wrap.top + wrap.bottom) / 2) <= 40 };
		});
		expect(r).toEqual({ found: true, selected: true, inView: true, centered: true });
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
			await (window as any).__ingotSettle(1000);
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
			await (window as any).__ingotSettle(800);
			const grid = document.querySelector(".ingot-grid-wrap")!;
			(document.querySelector("td[data-ref=B4]") as HTMLElement).click();
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "6", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "-600";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await (window as any).__ingotSettle(1500);
			let s = (await p.workbooks.get(f)).sheets[0];
			const after = { B4: s.cells.get("B4").text, E4: s.cells.get("E4").text, E10: s.cells.get("E10").text, moved: (document.querySelector(".is-highlighted") as HTMLElement | null)?.dataset.ref };
			await p.editor.undo(f);
			await (window as any).__ingotSettle(1000);
			s = (await p.workbooks.get(f)).sheets[0];
			return { after, undone: { B4: s.cells.get("B4").text, E10: s.cells.get("E10").text } };
		});
		expect(r.after).toEqual({ B4: "-$600.00", E4: "-$1,619.05", E10: "$9,912.90", moved: "B5" });
		expect(r.undone).toEqual({ B4: "-$512.40", E10: "$10,000.50" });
	});

	it("won't undo past a change made outside Ingot", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx") as any;
			const orig = await app.vault.readBinary(f);
			await p.editor.edit(f, "Budget", "B4", "-600");
			await p.editor.edit(f, "Budget", "B4", "-700");
			// Another app (or Sync) puts the file back as it was.
			await app.vault.modifyBinary(f, orig);
			await (window as any).__ingotSettle(800);
			const undone = await p.editor.undo(f);
			await (window as any).__ingotSettle(800);
			const B4 = (await p.workbooks.get(f)).sheets[0].cells.get("B4").text;
			const again = await p.editor.undo(f);
			const same = new Uint8Array(await app.vault.readBinary(f)).every((b: number, i: number) => b === new Uint8Array(orig)[i]);
			return { undone, B4, again, same };
		});
		expect(r).toEqual({ undone: true, B4: "-$512.40", again: false, same: true });
	});

	it("won't save over a file with a damaged part", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const orig = new Uint8Array(await app.vault.readBinary(app.vault.getAbstractFileByPath("Finance/Budget.xlsx") as any));
			return btoa(Array.from(orig, (b) => String.fromCharCode(b)).join(""));
		});
		const zip = await JSZip.loadAsync(Buffer.from(r, "base64"));
		const sheet = Object.keys(zip.files).find((n) => /^xl\/worksheets\/[^/]+\.xml$/.test(n))!;
		const xml = await zip.file(sheet)!.async("string");
		zip.file(sheet, xml.replace("</worksheet>", "<broken></worksheet>"));
		const damaged = await zip.generateAsync({ type: "base64" });
		const out = await browser.executeObsidian(async ({ app }, b64) => {
			const p = (app as any).plugins.plugins.ingot;
			const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
			const f = await app.vault.createBinary("Damaged.xlsx", bytes.buffer);
			let refused = "";
			try {
				await p.editor.edit(f, "Budget", "B4", "-600");
			} catch (e) {
				refused = (e as Error).message;
			}
			const now = new Uint8Array(await app.vault.readBinary(f));
			const same = now.length === bytes.length && now.every((b, i) => b === bytes[i]);
			await app.vault.delete(f);
			return { refused, same };
		}, damaged);
		expect(out.refused).toContain("isn't valid XML");
		expect(out.same).toBe(true);
	});

	it("keeps what you're typing when the file changes underneath (a sync)", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx") as any;
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await (window as any).__ingotSettle(800);
			(document.querySelector("td[data-ref=B4]") as HTMLElement).click();
			document.querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			let blurred = false;
			input.addEventListener("blur", () => { blurred = true; });
			input.value = "-777";
			await (window as any).__ingotSettle(100);
			// A machine without window focus (CI) can end the edit on its own; then only the save can be checked.
			const focusedBefore = !blurred && document.activeElement === input;
			// Another device saves the same file while the cell is still being typed in.
			await app.vault.modifyBinary(f, await app.vault.readBinary(f));
			await (window as any).__ingotSettle(800);
			const still = document.querySelector<HTMLInputElement>(".ingot-input");
			const kept = still === input && input.value === "-777";
			// Losing window focus mid-test (another test window took it) ends the edit too, which isn't what's checked here.
			const lostFocus = blurred && !document.hasFocus();
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await (window as any).__ingotSettle(1500);
			return { kept, focusedBefore, lostFocus, saved: (await p.workbooks.get(f)).sheets[0].cells.get("B4").text };
		});
		// Typing needs a focused window; some CI machines never give Obsidian focus, so the edit ends before it starts.
		if (!r.focusedBefore || r.lostFocus) this.skip();
		// The text box must survive the change (redrawing used to close it mid-typing), and the value must save.
		expect(r.kept).toBe(true);
		expect(r.saved).toBe("-$777.00");
	});

	it("creates a new spreadsheet", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			(app as any).commands.executeCommandById("ingot:new-spreadsheet");
			await (window as any).__ingotSettle(1500);
			const file = app.workspace.getActiveFile();
			return { path: file?.path ?? "", grid: !!document.querySelector(".workspace-leaf.mod-active .ingot-grid") };
		});
		expect(r.path).toMatch(/\.xlsx$/);
		expect(r.grid).toBe(true);
	});

	it("scrolls a sheet of 30,000 rows, jumps to a far cell, and keeps its place after a save", async function () {
		const book = Buffer.from(await longBook(30_000)).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const p = (app as any).plugins.plugins.ingot;
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			// WebDriver may run this again after a hiccup, so the file may already be there.
			const f = app.vault.getAbstractFileByPath("Finance/Ledger.xlsx") ?? await app.vault.createBinary("Finance/Ledger.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Ledger.xlsx#Ledger!B25000", "", false);
			/** Waits for something to appear: slow machines (CI runners) draw rows later than a fixed pause allows. */
			const until = async <T>(get: () => T | null | undefined, ms = 8000): Promise<T | null> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return null;
			};
			await until(() => document.querySelector(".workspace-leaf.mod-active .ingot-grid-wrap .is-highlighted"));
			const grid = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const drawn = () => grid.querySelectorAll("tbody tr:not(.ingot-spacer)").length;
			const bar = () => (document.querySelector(".workspace-leaf.mod-active .ingot-cellinfo") as HTMLElement).innerText;
			const jumped = { selected: grid.querySelector<HTMLElement>(".is-highlighted")?.dataset.ref, bar: bar(), drawn: drawn() };
			// Arrow keys walk past the rows drawn so far.
			const drawnFrom = new Set<string | undefined>();
			for (let i = 0; i < 80; i++) {
				grid.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
				drawnFrom.add(grid.querySelector<HTMLElement>("tbody tr:not(.ingot-spacer)")?.dataset.row);
			}
			await (window as any).__ingotSettle(100);
			const walked = grid.querySelector<HTMLElement>(".is-highlighted")?.dataset.ref;
			// To the bottom: the last row is there, just past the data.
			grid.scrollTop = grid.scrollHeight;
			await until(() => grid.querySelector("td[data-ref=B30020]"));
			const ths = [...grid.querySelectorAll<HTMLElement>("tbody tr:not(.ingot-spacer) th")].map((e) => Number(e.innerText));
			const bottom = { last: Math.max(...ths), drawn: drawn() };
			// Type into a far cell: once saved, the grid stays where it was.
			(await until(() => grid.querySelector<HTMLElement>("td[data-ref=B29990]")))!.click();
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "7", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "42";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await (window as any).__ingotSettle(2500);
			const g2 = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const saved = {
				value: (await p.workbooks.get(f)).sheets[0].cells.get("B29990")?.text,
				shown: g2.querySelector<HTMLElement>("td[data-ref=B29990]")?.innerText,
				selected: g2.querySelector<HTMLElement>(".is-highlighted")?.dataset.ref,
			};
			return { jumped, walked, batches: (app as any).isMobile ? 0 : drawnFrom.size, bottom, saved };
		}, book);
		expect(r.jumped.selected).toBe("B25000");
		expect(r.jumped.bar).toContain("Ledger!B25000");
		expect(r.jumped.drawn).toBeLessThan(300);
		expect(r.walked).toBe("B25080");
		// Rows come a batch at a time: with an older installer each change costs Obsidian over 80 MB.
		expect(r.batches).toBeLessThan(10);
		expect(r.bottom.last).toBe(30_020);
		expect(r.bottom.drawn).toBeLessThan(300);
		expect(r.saved).toEqual({ value: "42", shown: "42", selected: "B29991" });
	});

	it("selects a range, copies it, pastes it with formulas moved, fills down, clears, and undoes and redoes", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await (window as any).__ingotSettle(800);
			// Each save redraws the grid, so look it up every time.
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const bar = () => (document.querySelector(".workspace-leaf.mod-active .ingot-cellinfo") as HTMLElement).innerText;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, ...o }));
			const sheet = async () => (await p.workbooks.get(f)).sheets[0];
			// Drag from E4 to F5 with the mouse.
			td("E4").dispatchEvent(new PointerEvent("pointerdown", { pointerType: "mouse", button: 0, bubbles: true }));
			td("F5").dispatchEvent(new PointerEvent("pointerenter", { pointerType: "mouse" }));
			window.dispatchEvent(new PointerEvent("pointerup", { pointerType: "mouse" }));
			const dragged = { bar: bar(), shaded: [...grid().querySelectorAll<HTMLElement>(".is-in-range")].map((e) => e.dataset.ref) };
			// Copy it, and paste three columns right: the formulas should point three columns right too.
			const copy = new ClipboardEvent("copy", { clipboardData: new DataTransfer(), bubbles: true });
			grid().dispatchEvent(copy);
			const text = copy.clipboardData!.getData("text/plain");
			const html = copy.clipboardData!.getData("text/html");
			td("H4").click();
			const paste = new DataTransfer();
			paste.setData("text/plain", text);
			grid().dispatchEvent(new ClipboardEvent("paste", { clipboardData: paste, bubbles: true }));
			await (window as any).__ingotSettle(1500);
			let s = await sheet();
			const pasted = { H4: s.cells.get("H4")?.formula, I5: s.cells.get("I5")?.formula, H4value: s.cells.get("H4")?.text };
			// Text from another app comes in as typed.
			td("K2").click();
			const other = new DataTransfer();
			other.setData("text/plain", "1\t2\n3\t=K2+L2\n");
			grid().dispatchEvent(new ClipboardEvent("paste", { clipboardData: other, bubbles: true }));
			await (window as any).__ingotSettle(1500);
			s = await sheet();
			const outside = { K2: s.cells.get("K2")?.value, L3: s.cells.get("L3")?.value };
			// Shift+arrows stretch the selection; Ctrl+D fills the top row down through it.
			td("K2").click();
			grid().focus();
			key("ArrowDown", { shiftKey: true });
			key("ArrowDown", { shiftKey: true });
			key("d", { ...(window as any).__ingotMod });
			await (window as any).__ingotSettle(1500);
			s = await sheet();
			const filled = { K3: s.cells.get("K3")?.value, K4: s.cells.get("K4")?.value };
			// Delete empties the whole selection.
			// Saves take longer on a slow machine, so wait for each change to land rather than a fixed time.
			const k4 = async () => (await sheet()).cells.get("K4")?.value ?? null;
			const settle = async (want: unknown) => {
				for (let t = 0; t < 40 && (await k4()) !== want; t++) await sleep(250);
			};
			key("Backspace");
			await settle(null);
			s = await sheet();
			const cleared = ["K2", "K3", "K4"].map((ref) => s.cells.get(ref)?.value ?? null);
			key("z", { ...(window as any).__ingotMod });
			await settle(1);
			const undone = await k4();
			key("z", { ...(window as any).__ingotMod, shiftKey: true });
			await settle(null);
			const redone = await k4();
			return { dragged, text, html: html.includes("<table>"), pasted, outside, filled, cleared, undone, redone };
		});
		expect(r.dragged.bar).toContain("Budget!E4:F5");
		expect(r.dragged.bar).toContain("Sum");
		expect(r.dragged.shaded.sort()).toEqual(["E4", "E5", "F4", "F5"]);
		expect(r.text.split("\n")).toHaveLength(2);
		expect(r.html).toBe(true);
		expect(r.pasted.H4).toBe("SUM(E4:G4)");
		expect(r.pasted.I5).toBe("AVERAGE(E5:G5)");
		// Formats come along: the totals are currency.
		expect(r.pasted.H4value).toMatch(/^-\$[\d,]+\.\d\d$/);
		expect(r.outside).toEqual({ K2: 1, L3: 3 });
		expect(r.filled).toEqual({ K3: 1, K4: 1 });
		expect(r.cleared).toEqual([null, null, null]);
		expect(r.undone).toBe(1);
		expect(r.redone).toBeNull();
	});

	it("inserts and deletes rows and columns from the cell menu, freezes the top rows, and finds and replaces", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const sheet = async () => (await p.workbooks.get(f)).sheets[0];
			const menu = async (ref: string, title: string) => {
				td(ref).click();
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 50, clientY: 50 }));
				await (window as any).__ingotSettle(200);
				const items = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")];
				const titles = items.map((i) => i.innerText.trim());
				const item = items.find((i) => i.innerText.trim() === title);
				if (!item) {
					document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape" }));
					throw new Error(`No menu item "${title}" in ${titles.join(", ")}`);
				}
				item.click();
				await (window as any).__ingotSettle(1500);
			};
			// E4 is SUM(B4:D4) and E10 adds up column E.
			await menu("B5", "Insert row above");
			let s = await sheet();
			const inserted = { E5: s.cells.get("E5")?.formula ?? null, E6: s.cells.get("E6")?.formula, E11: s.cells.get("E11")?.formula };
			await menu("C6", "Delete column C");
			s = await sheet();
			const deleted = { D6: s.cells.get("D6")?.formula, D11: s.cells.get("D11")?.formula };
			// Freeze the header row, then scroll: it stays in view.
			await menu("A2", "Freeze row above");
			s = await sheet();
			const frozenRow = grid().querySelector("thead tr.ingot-frozen-row th")?.textContent;
			// Find (Ctrl+F) across sheets, then replace.
			grid().focus();
			document.dispatchEvent(new KeyboardEvent("keydown", { key: "f", ...(window as any).__ingotMod, bubbles: true }));
			await (window as any).__ingotSettle(200);
			const input = document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-find-input")!;
			input.value = "groceries";
			input.dispatchEvent(new Event("input"));
			await (window as any).__ingotSettle(200);
			const found = { count: (document.querySelector(".workspace-leaf.mod-active .ingot-find-count") as HTMLElement).innerText, selected: grid().querySelector<HTMLElement>(".is-highlighted")?.dataset.ref };
			const replaceWith = document.querySelectorAll<HTMLInputElement>(".workspace-leaf.mod-active .ingot-find-input")[1]!;
			replaceWith.value = "Food";
			[...document.querySelectorAll<HTMLButtonElement>(".workspace-leaf.mod-active .ingot-find button")].find((b) => b.innerText === "Replace all")!.click();
			await (window as any).__ingotSettle(1500);
			s = await sheet();
			const replaced = [...s.cells.values()].filter((c: any) => typeof c.value === "string" && /food/i.test(c.value)).length;
			const left = [...s.cells.values()].filter((c: any) => typeof c.value === "string" && /groceries/i.test(c.value)).length;
			return { inserted, deleted, frozen: s.frozen, frozenRow, found, replaced, left };
		});
		expect(r.inserted).toEqual({ E5: null, E6: "SUM(B6:D6)", E11: "SUM(E2:E9)" });
		expect(r.deleted).toEqual({ D6: "SUM(B6:C6)", D11: "SUM(D2:D9)" });
		expect(r.frozen).toEqual({ rows: 1, cols: 0 });
		expect(r.frozenRow).toBe("1");
		expect(r.found.count).toMatch(/^1 of \d+$/);
		expect(r.found.selected).toBe("A4");
		expect(r.replaced).toBeGreaterThan(0);
		expect(r.left).toBe(0);
	});

	it("raised no uncaught errors", async function () {
		const errors = await browser.executeObsidian(() => (window as any).__ingotErrors ?? []);
		expect(errors).toEqual([]);
	});
});
