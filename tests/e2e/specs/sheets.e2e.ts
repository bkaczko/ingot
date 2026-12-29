// The sheet tabs: adding a sheet with +, renaming one by double-clicking its tab, moving, hiding and deleting from its
// menu, and undoing. Each change is saved into the file, and references to a renamed sheet follow it.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import JSZip from "jszip";

describe("Sheet tabs", function () {
	before(async function () {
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
	});

	it("adds, renames, moves, hides, deletes and undoes sheets from the tabs", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Sheets.xlsx", bytes.buffer);
			const note = await app.vault.create("Links.md", "Total: `cell: Sheets.xlsx#Budget!D2`\n\n![[Sheets.xlsx#Budget!A1:B3]]\n\n[[Sheets.xlsx#Net Worth!B1]]\n");
			await app.workspace.openLinkText("Sheets.xlsx", "", false);
			const p = (plugins as any).ingot;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const view = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view");
			const tabs = () => Array.from(view()?.querySelectorAll<HTMLElement>(".ingot-tab") ?? []).map((t) => t.textContent + (t.hasClass("is-active") ? "*" : ""));
			const tab = (name: string) => Array.from(view()!.querySelectorAll<HTMLElement>(".ingot-tab")).find((t) => t.textContent === name)!;
			const settle = async () => {
				await p.editor.idle();
				await (window as any).__ingotSettle(300);
			};
			const menu = async (name: string, item: string) => {
				tab(name).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 50, clientY: 50 }));
				const el = await until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu-item")).find((m) => m.innerText.trim() === item));
				el!.click();
				await settle();
			};
			const out: Record<string, unknown> = {};
			try {
			// The note's links are indexed before the rename.
			await until(() => (p.noteRefs.refsFor(file.path, "Budget", "Budget").size ?? 0) > 0);
			await until(() => tabs().length === 2);
			out.start = tabs();
			// + adds Sheet3 after the sheet showing, and shows it.
			view()!.querySelector<HTMLElement>(".ingot-tab-add")!.click();
			await settle();
			await until(() => tabs().length === 3);
			out.added = tabs();
			// Double-clicking a tab renames it; a name another sheet has is refused in the window.
			tab("Budget").dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
			const input = await until(() => document.querySelector<HTMLInputElement>(".modal .ingot-sheet-name"));
			input!.value = "net worth";
			input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await (window as any).__ingotSettle(200);
			out.refused = document.querySelector(".modal .ingot-sheet-error")?.textContent;
			input!.value = "Q1 Budget";
			input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await settle();
			await until(() => tabs().some((t) => t.startsWith("Q1 Budget")));
			out.renamed = tabs();
			out.note = await app.vault.read(note);
			await menu("Sheet3", "Move right");
			await until(() => tabs().at(-1)?.startsWith("Sheet3"));
			out.moved = tabs();
			await menu("Q1 Budget", "Hide");
			await until(() => !tabs().some((t) => t.startsWith("Q1 Budget")));
			out.hidden = tabs();
			await menu("Sheet3", "Unhide Q1 Budget");
			await until(() => tabs().some((t) => t.startsWith("Q1 Budget")));
			// Sheet3 is empty: deleted without asking.
			await menu("Sheet3", "Delete");
			await until(() => tabs().length === 2);
			out.deleted = tabs();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			// Undo brings Sheet3 back.
			out.undone = await p.editor.undo(file);
			await settle();
			await until(() => tabs().length === 3);
			out.afterUndo = tabs();
			} catch (e) {
				out.failed = `${(e as Error).message} | tabs ${tabs().join(",")} | menu ${Array.from(document.querySelectorAll(".menu-item")).map((m) => (m as HTMLElement).innerText.trim()).join(",")} | add ${!!view()?.querySelector(".ingot-tab-add")} | ${Object.keys(out).join(",")}`;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.errors).toEqual([]);
		expect(r.start).toEqual(["Budget*", "Net Worth"]);
		expect(r.added).toEqual(["Budget", "Sheet3*", "Net Worth"]);
		expect(r.refused).toMatch(/already a sheet/);
		expect(r.renamed).toEqual(["Q1 Budget*", "Sheet3", "Net Worth"]);
		expect(r.note).toBe("Total: `cell: Sheets.xlsx#Q1 Budget!D2`\n\n![[Sheets.xlsx#Q1 Budget!A1:B3]]\n\n[[Sheets.xlsx#Net Worth!B1]]\n");
		expect(r.moved).toEqual(["Q1 Budget", "Net Worth", "Sheet3*"]);
		expect(r.hidden).toEqual(["Net Worth", "Sheet3*"]);
		expect(r.deleted).toEqual(["Q1 Budget", "Net Worth*"]);
		expect(r.undone).toBe(true);
		expect((r.afterUndo as string[]).map((t) => t.replace("*", ""))).toEqual(["Q1 Budget", "Net Worth", "Sheet3"]);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved as number[]));
		const s2 = await zip.file("xl/worksheets/sheet2.xml")!.async("string");
		expect(s2).toContain("SUM('Q1 Budget'!D2:D4)");
		expect(await zip.file("xl/charts/chart1.xml")!.async("string")).toContain("'Q1 Budget'!$B$2:$B$4");
	});
	it("deletes a sheet with pivot tables and slicers, and undo brings them back", async function () {
		const book = readFileSync("tests/fixtures/pivot-slicer.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("PivotSheets.xlsx", bytes.buffer);
			await app.workspace.openLinkText("PivotSheets.xlsx", "", false);
			const p = (plugins as any).ingot;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const view = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view");
			const tabs = () => Array.from(view()?.querySelectorAll<HTMLElement>(".ingot-tab") ?? []).map((t) => t.textContent);
			const saved = async () => Array.from(new Uint8Array(await app.vault.readBinary(file)));
			const out: Record<string, unknown> = {};
			try {
				await until(() => tabs().length === 3);
				const tab = Array.from(view()!.querySelectorAll<HTMLElement>(".ingot-tab")).find((t) => t.textContent === "Pie Charts")!;
				tab.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 50, clientY: 50 }));
				(await until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu-item")).find((m) => m.innerText.trim() === "Delete")))!.click();
				// It has cells: Ingot asks first.
				(await until(() => Array.from(document.querySelectorAll<HTMLButtonElement>(".modal button")).find((b) => b.innerText.trim() === "Delete")))!.click();
				await p.editor.idle();
				await until(() => tabs().length === 2);
				out.deleted = tabs();
				out.parts = await saved();
				out.undone = await p.editor.undo(file);
				await p.editor.idle();
				await until(() => tabs().length === 3);
				out.back = tabs();
				out.partsBack = await saved();
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.deleted).toEqual(["Raw Data", "Game Progression "]);
		// Its two pivot tables and their slicers' caches go; the other sheet's pivot table stays.
		const parts = async (bytes: unknown) => Object.keys((await JSZip.loadAsync(new Uint8Array(bytes as number[]))).files).filter((n) => /slicerCache|pivotTable\d/.test(n)).sort();
		expect(await parts(r.parts)).toEqual(["xl/pivotTables/_rels/pivotTable3.xml.rels", "xl/pivotTables/pivotTable3.xml"]);
		expect(r.undone).toBe(true);
		expect(r.back).toEqual(["Pie Charts", "Raw Data", "Game Progression "]);
		expect((await parts(r.partsBack)).length).toBe(8);
		expect(r.errors).toEqual([]);
	});

	it("merges, merges and centers, and unmerges cells from the cell menu", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Merge.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Merge.xlsx#Budget!A6", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, ...o }));
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const items = () => [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim());
			const choose = async (ref: string, title: string) => {
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No "${title}" in ${items().join(", ")}`);
				item.click();
				await settle();
			};
			const merges = async () => (await p.workbooks.get(file)).sheets[0].merges ?? [];
			const out: Record<string, unknown> = {};
			try {
				// A6:C6 is "Paid on", a date and nothing: merging needs no asking, but empties B6.
				if (!td("A6").hasClass("is-highlighted")) td("A6").click();
				grid().focus();
				key("ArrowRight", { shiftKey: true });
				key("ArrowRight", { shiftKey: true });
				await choose("A6", "Merge cells");
				const confirm = await (async () => {
					for (let t = 0; t < 30; t++) {
						const b = [...document.querySelectorAll<HTMLElement>(".modal button")].find((x) => x.innerText.trim() === "Merge");
						if (b) return b;
						await (window as any).__ingotSettle(100);
					}
					return null;
				})();
				out.asked = !!confirm;
				confirm?.click();
				await settle();
				out.merged = await merges();
				out.b6 = (await p.workbooks.get(file)).sheets[0].cells.get("B6")?.value ?? null;
				out.box = !!td("A6").querySelector(".ingot-merge-box");
				// One selected cell inside a merge offers Unmerge.
				td("A6").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				out.menu = items().filter((i) => /merge/i.test(i));
				document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
				document.querySelectorAll(".menu").forEach((m) => m.remove());
				await choose("A6", "Unmerge cells");
				out.unmerged = await merges();
				// Undo brings the merge back, then B6.
				await p.editor.undo(file);
				await settle();
				out.undone = await merges();
				await p.editor.undo(file);
				await settle();
				out.b6back = (await p.workbooks.get(file)).sheets[0].cells.get("B6")?.value ?? null;
				// Merge and center on two empty cells: no question, and centred.
				td("D9").click();
				grid().focus();
				key("ArrowRight", { shiftKey: true });
				await choose("D9", "Merge and center");
				const wb = await p.workbooks.get(file);
				out.centered = { merges: wb.sheets[0].merges, align: wb.styles[wb.sheets[0].blank?.get("D9") ?? wb.sheets[0].cells.get("D9")?.style ?? 0]?.align ?? null };
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.asked).toBe(true);
		expect(r.merged).toEqual([{ r1: 6, c1: 1, r2: 6, c2: 3 }]);
		expect(r.b6).toBeNull();
		expect(r.box).toBe(true);
		expect(r.menu).toEqual(["Unmerge cells"]);
		expect(r.unmerged).toEqual([]);
		expect(r.undone).toEqual([{ r1: 6, c1: 1, r2: 6, c2: 3 }]);
		expect(r.b6back).not.toBeNull();
		expect(r.centered).toEqual({ merges: [{ r1: 9, c1: 4, r2: 9, c2: 5 }], align: "center" });
		expect(r.errors).toEqual([]);
	});
	it("sorts the block around a cell, leaving its headings, and moves formulas with their rows", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Sort.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Sort.xlsx#Budget!B3", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const choose = async (ref: string, title: string) => {
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No "${title}"`);
				item.click();
				await settle();
			};
			const col = async (letter: string) => {
				const s = (await p.workbooks.get(file)).sheets[0];
				return [1, 2, 3, 4].map((row) => { const c = s.cells.get(`${letter}${row}`); return c?.formula ? `=${c.formula}` : c?.value ?? null; });
			};
			const out: Record<string, unknown> = {};
			try {
				if (!td("B3").hasClass("is-highlighted")) td("B3").click();
				await choose("B3", "Sort A to Z");
				const wb = await p.workbooks.get(file);
				out.up = { a: await col("A"), b: await col("B"), d: await col("D"), dv: wb.sheets[0].cells.get("D2")?.value, notes: [...(wb.sheets[0].comments?.keys() ?? [])] };
				await choose("B3", "Sort Z to A");
				out.down = await col("A");
				await p.editor.undo(file);
				await settle();
				out.undone = await col("A");
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.up).toEqual({ a: ["Category", "Fun", "Food", "Rent"], b: ["Jan", 200, 420.5, 1500], d: ["Jan", "=SUM(B2:C2)", "=SUM(B3:C3)", "=SUM(B4:C4)"].map((x, i) => (i ? x : "Total")), dv: 460, notes: ["A4"] }); // Rent's note went with it
		expect(r.down).toEqual(["Category", "Rent", "Food", "Fun"]);
		expect(r.undone).toEqual(["Category", "Fun", "Food", "Rent"]);
		expect(r.errors).toEqual([]);
	});
	it("adds filters, filters a column from its button, sorts from it, and removes the filters", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Filter.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Filter.xlsx#Budget!B3", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const choose = async (ref: string, title: string) => {
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No "${title}"`);
				item.click();
				await settle();
			};
			const modalButton = (text: string) => [...document.querySelectorAll<HTMLElement>(".modal button")].find((b) => b.innerText.trim() === text)!;
			const sheet = async () => (await p.workbooks.get(file)).sheets[0];
			const out: Record<string, unknown> = {};
			try {
				if (!td("B3").hasClass("is-highlighted")) td("B3").click();
				await choose("B3", "Add filters");
				out.buttons = [...grid().querySelectorAll<HTMLElement>(".ingot-filter-btn")].map((b) => b.closest("td")!.dataset.ref);
				// Category's button: untick Food.
				td("A1").querySelector<HTMLElement>(".ingot-filter-btn")!.click();
				await (window as any).__ingotSettle(400);
				out.listed = [...document.querySelectorAll<HTMLElement>(".ingot-filter-item")].map((l) => l.innerText.trim());
				const food = [...document.querySelectorAll<HTMLElement>(".ingot-filter-item")].find((l) => l.innerText.trim() === "Food")!.querySelector("input")!;
				food.click();
				modalButton("OK").click();
				await settle();
				out.hidden = [...((await sheet()).hiddenRows ?? [])];
				out.active = !!td("A1").querySelector(".ingot-filter-btn.is-active");
				out.rowGone = td("A3").closest("tr")!.hasClass("is-hidden-row");
				// Sort Z to A from Jan's button.
				td("B1").querySelector<HTMLElement>(".ingot-filter-btn")!.click();
				await (window as any).__ingotSettle(400);
				out.others = document.querySelectorAll(".ingot-filter-item").length;
				modalButton("Sort Z to A").click();
				await settle();
				const s = await sheet();
				out.sorted = [2, 3, 4].map((row) => s.cells.get(`A${row}`)?.value);
				await choose("B3", "Remove filters");
				const after = await sheet();
				out.removed = { filters: after.autoFilters ?? null, hidden: after.hiddenRows?.size ?? 0, buttons: grid().querySelectorAll(".ingot-filter-btn").length };
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.buttons).toEqual(["A1", "B1", "C1", "D1", "E1"]);
		expect(r.listed).toEqual(["(Select all)", "Food", "Fun", "Rent"]);
		expect(r.hidden).toEqual([3]);
		// The next column's list leaves out the hidden row's value: (Select all) and two more.
		expect(r.others).toBe(3);
		expect(r.active).toBe(true);
		expect(r.rowGone).toBe(true);
		expect(r.sorted).toEqual(["Rent", "Food", "Fun"]);
		expect(r.removed).toEqual({ filters: null, hidden: 0, buttons: 0 });
		expect(r.errors).toEqual([]);
	});
	it("drags the fill handle down and right to continue series and move formulas", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Fill.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Fill.xlsx#Budget!D3:D4", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(600);
			};
			const drag = async (to: string) => {
				td(to).scrollIntoView({ block: "nearest", inline: "nearest" });
				await (window as any).__ingotSettle(200);
				const h = grid().querySelector<HTMLElement>(".ingot-fill-handle")!;
				const at = (el: HTMLElement) => { const b = el.getBoundingClientRect(); return { clientX: b.left + b.width / 2, clientY: b.top + b.height / 2 }; };
				const opts = { bubbles: true, cancelable: true, pointerId: 7, pointerType: "mouse", button: 0, isPrimary: true };
				h.dispatchEvent(new PointerEvent("pointerdown", { ...opts, ...at(h) }));
				h.dispatchEvent(new PointerEvent("pointermove", { ...opts, ...at(td(to)) }));
				const marked = grid().querySelectorAll(".is-fill-target").length;
				h.dispatchEvent(new PointerEvent("pointerup", { ...opts, ...at(td(to)) }));
				await settle();
				return marked;
			};
			const cell = async (ref: string) => { const c = (await p.workbooks.get(file)).sheets[0].cells.get(ref); return c?.formula ? `=${c.formula}` : c?.value ?? null; };
			const out: Record<string, unknown> = {};
			try {
				// The link selected D3:D4, two formulas: dragging down to D6 moves them on.
				const key = (k: string) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, shiftKey: true, bubbles: true }));
				grid().focus();
				key("ArrowDown");
				await (window as any).__ingotSettle(200);
				out.handle = !!td("D4").querySelector(".ingot-fill-handle");
				out.marked = await drag("D6");
				out.down = [await cell("D5"), await cell("D6")];
				// Two typed numbers continue their step to the right.
				const wb = await p.workbooks.get(file);
				await p.editor.editMany(file, "Budget", [{ ref: "G1", input: "2" }, { ref: "H1", input: "4" }]);
				await settle();
				await app.workspace.openLinkText("Fill.xlsx#Budget!G1", "", false);
				await settle();
				grid().focus();
				key("ArrowRight");
				await (window as any).__ingotSettle(200);
				await drag("J1");
				out.right = [await cell("I1"), await cell("J1")];
				out.sheets = wb.sheets.length;
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.handle).toBe(true);
		expect(r.marked).toBe(2);
		expect(r.down).toEqual(["=SUM(B5:C5)", "=SUM(B6:C6)"]);
		expect(r.right).toEqual([6, 8]);
		expect(r.errors).toEqual([]);
	});
	it("a moved workbook's cell values and links in one note are both updated, and nothing else in it changes", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const p = (plugins as any).ingot, wait = (ms: number) => (window as any).__ingotSettle(ms), vault = app.vault as any;
			const was = vault.getConfig("alwaysUpdateLinks"), out: Record<string, string> = {};
			try {
				for (const always of [true, false]) {
					vault.setConfig("alwaysUpdateLinks", always);
					const dir = always ? "A" : "B";
					await app.vault.createFolder(dir);
					await app.vault.createFolder(`${dir} much longer folder`);
					const file = await app.vault.createBinary(`${dir}/Both${dir}.xlsx`, Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
					const at = `${dir}/Both${dir}.xlsx#Budget!D2`;
					const note = await app.vault.create(`Both ${dir}.md`, `Total \`cell: ${at}\` today.\n\nSee [[${at}]] and \`cell: ${at}\` here, [[${at}|x]] too.\n`);
					for (let t = 0; t < 100 && !((p.noteRefs.refsFor(file.path, "Budget", "Budget") as Map<string, string[]>).size && app.metadataCache.getFileCache(note)?.links?.length === 2); t++) await wait(100);
					await wait(500);
					const moved = app.fileManager.renameFile(file, `${dir} much longer folder/Both${dir}.xlsx`);
					if (!always) {
						// Obsidian asks first; "Just once" updates the links this time.
						let ask: HTMLElement | undefined;
						for (let t = 0; t < 50 && !ask; t++) {
							await wait(100);
							ask = [...document.querySelectorAll<HTMLElement>(".modal button")].find((b) => /once/i.test(b.innerText));
						}
						out.asked = String(!!ask);
						out.before = String((await app.vault.read(note)).includes(`cell: ${at}`));
						ask?.click();
					}
					await moved;
					for (let t = 0; t < 50 && (await app.vault.read(note)).includes(`cell: ${dir}/`); t++) await wait(100);
					await wait(300);
					out[dir] = await app.vault.read(note);
				}
			} finally {
				vault.setConfig("alwaysUpdateLinks", was);
			}
			return out;
		}, book);
		for (const dir of ["A", "B"]) {
			const cell = `\`cell: ${dir} much longer folder/Both${dir}.xlsx#Budget!D2\``;
			// Obsidian writes a link its own way: by path or by name.
			expect((r[dir] ?? "").replace(/\[\[[^\]|]*Both[AB]\.xlsx#Budget!D2/g, "[[LINK")).toBe(`Total ${cell} today.\n\nSee [[LINK]] and ${cell} here, [[LINK|x]] too.\n`);
		}
		expect([r.asked, r.before]).toEqual(["true", "true"]);
	});

	it("Replace all changes the rest and leaves an array formula's cells", async function () {
		const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
		const path = "xl/worksheets/sheet1.xml", xml = await zip.file(path)!.async("string");
		zip.file(path, xml.replace("</sheetData>", '<row r="40"><c r="A40"><f t="array" ref="A40:A41">B40:B41*70</f><v>70</v></c><c r="B40"><v>1</v></c><c r="C40"><v>70</v></c></row><row r="41"><c r="A41"><v>140</v></c><c r="B41"><v>2</v></c><c r="C41"><v>705</v></c></row></sheetData>'));
		const book = await zip.generateAsync({ type: "base64" });
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const p = (plugins as any).ingot, wait = (ms: number) => (window as any).__ingotSettle(ms);
			const file = await app.vault.createBinary("Arrays.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			await app.workspace.openLinkText("Arrays.xlsx", "", false);
			const leaf = ".workspace-leaf.mod-active";
			for (let t = 0; t < 100 && !document.querySelector(`${leaf} td[data-ref="A1"]`); t++) await wait(100);
			document.querySelector<HTMLElement>(`${leaf} .ingot-grid`)!.focus();
			document.dispatchEvent(new KeyboardEvent("keydown", { key: "f", ...(window as any).__ingotMod, bubbles: true }));
			await wait(200);
			const [find, put] = [...document.querySelectorAll<HTMLInputElement>(`${leaf} .ingot-find-input`)];
			find!.value = "70";
			find!.dispatchEvent(new Event("input"));
			await wait(200);
			put!.value = "9";
			[...document.querySelectorAll<HTMLButtonElement>(`${leaf} .ingot-find button`)].find((b) => b.innerText === "Replace all")!.click();
			await wait(300);
			await p.editor.idle();
			await wait(300);
			const said = () => [...document.querySelectorAll<HTMLElement>(".notice")].map((n) => n.textContent ?? "").find((t) => t.includes("Replaced")) ?? "";
			for (let t = 0; t < 50 && !said(); t++) await wait(100);
			const cells = (await p.workbooks.get(file)).sheets[0].cells;
			return { formula: cells.get("A40").formula, C: [cells.get("C40").value, cells.get("C41").value], notice: said() };
		}, book);
		expect(r.formula).toBe("B40:B41*70");
		expect(r.C).toEqual([9, 95]);
		expect(r.notice).toContain("1 cell of an array formula or data table can't be changed here.");
	});

	it("moving a workbook, or a folder with it and a note, updates cell values in notes", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)), p = (plugins as any).ingot;
			const until = async <T>(get: () => Promise<T> | T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = await get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			await app.vault.createFolder("Old");
			await app.vault.createFolder("New");
			const file = await app.vault.createBinary("Old/Mine.xlsx", bytes.buffer);
			const seen: string[] = [];
			const ref = app.vault.on("rename", (f: any, was: string) => seen.push(`${was} > ${f.path}`));
			const text = "`cell: Old/Mine.xlsx#Budget!D2` and `cell: Mine.xlsx#Budget!B2`\n\n```\n`cell: Old/Mine.xlsx#Budget!D2`\n```\n";
			const note = await app.vault.create("Old/Points.md", text);
			const points = () => (p.noteRefs.refsFor(file.path, "Budget", "Budget") as Map<string, string[]>).size;
			await until(() => points() === 2);
			// Moved: the path follows, the name on its own still finds it.
			await app.fileManager.renameFile(file, "New/Mine.xlsx");
			await until(async () => (await app.vault.read(note)).includes("New/Mine"));
			const moved = await app.vault.read(note);
			await until(() => points() === 2);
			// Renamed: both follow.
			await app.fileManager.renameFile(file, "New/Yours.xlsx");
			await until(async () => (await app.vault.read(note)).includes("cell: Yours"));
			const renamed = await app.vault.read(note);
			await until(() => points() === 2);
			// The note and the workbook moved at once, with their folder.
			await app.fileManager.renameFile(note, "New/Points.md");
			await until(() => points() === 2);
			await app.fileManager.renameFile(app.vault.getFolderByPath("New")!, "Newer");
			await until(async () => (await app.vault.read(note)).includes("Newer/"));
			const folder = await app.vault.read(note);
			const marked = await until(() => points() === 2);
			app.vault.offref(ref);
			if (!marked) throw new Error(`Not found after the folder moved: ${seen.join(", ")} ${JSON.stringify([...p.noteRefs.byNote])}`);
			return { moved, renamed, folder, marked, at: note.path };
		}, book);
		const fence = "\n\n```\n`cell: Old/Mine.xlsx#Budget!D2`\n```\n";
		expect(r).toEqual({
			moved: "`cell: New/Mine.xlsx#Budget!D2` and `cell: Mine.xlsx#Budget!B2`" + fence,
			renamed: "`cell: New/Yours.xlsx#Budget!D2` and `cell: Yours.xlsx#Budget!B2`" + fence,
			folder: "`cell: Newer/Yours.xlsx#Budget!D2` and `cell: Yours.xlsx#Budget!B2`" + fence,
			marked: true, at: "Newer/Points.md",
		});
	});

	it("cell values keep their workbooks when two swap names, another takes a name, or the note moves", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const p = (plugins as any).ingot, wait = (ms: number) => (window as any).__ingotSettle(ms), files = app.fileManager;
			for (const dir of ["Swap", "Swap/P", "Swap/Q"]) await app.vault.createFolder(dir);
			const make = (path: string) => app.vault.createBinary(`Swap/${path}`, Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const one = await make("One.xlsx"), two = await make("Two.xlsx"), mine = await make("P/Own.xlsx"), other = await make("Q/Other.xlsx");
			const note = await app.vault.create("Swap/P/Swap.md", "`cell: One.xlsx#Budget!A1` `cell: Two.xlsx#Budget!B1` `cell: Own.xlsx#Budget!C1`\n");
			const points = (file: { path: string }) => [...(p.noteRefs.refsFor(file.path, "Budget", "Budget") as Map<string, string[]>).keys()].join();
			const settled = async (text: string) => {
				for (let t = 0; t < 100 && !((await app.vault.read(note)).includes(text) && points(one) === "A1" && points(two) === "B1" && points(mine) === "C1"); t++) await wait(100);
				await wait(700);
				return { text: (await app.vault.read(note)).trim(), points: [one, two, mine, other].map(points) };
			};
			await settled("One.xlsx");
			await Promise.all([files.renameFile(one, "Swap/Three.xlsx"), files.renameFile(two, "Swap/One.xlsx"), files.renameFile(one, "Swap/Two.xlsx")]);
			const swapped = await settled("cell: Two.xlsx#Budget!A1");
			// Now the name on its own could be either.
			await files.renameFile(other, "Swap/Q/Own.xlsx");
			await wait(1000);
			await files.renameFile(note, "Swap/Q/Swap.md");
			const moved = await settled("cell: Swap/P/Own.xlsx#Budget!C1");
			return { swapped, moved };
		}, book);
		const swap = "`cell: Two.xlsx#Budget!A1` `cell: One.xlsx#Budget!B1`", points = ["A1", "B1", "C1", ""];
		expect(r).toEqual({
			swapped: { text: `${swap} \`cell: Own.xlsx#Budget!C1\``, points },
			moved: { text: `${swap} \`cell: Swap/P/Own.xlsx#Budget!C1\``, points },
		});
	});

	it("pastes cells from another app with their formats and merged cells", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Paste.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Paste.xlsx#Budget!G10", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const out: Record<string, unknown> = {};
			try {
				const html = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>.xl1 {font-weight:700; background:#FFFF00; mso-number-format:"0\\.00";} .xl2 {color:red; text-align:center;}</style></head><body><table><tr><td class="xl1" x:num="3.5">3.50</td><td class="xl2" colspan="2">Merged</td></tr><tr><td>x</td><td style="font-style:italic">y</td><td>z</td></tr></table></body></html>`;
				const dt = new DataTransfer();
				dt.setData("text/plain", "3.50\tMerged\t\nx\ty\tz");
				dt.setData("text/html", html);
				grid().focus();
				grid().dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(600);
				const wb = await p.workbooks.get(file);
				const s = wb.sheets[0];
				const st = (ref: string) => wb.styles[s.cells.get(ref)?.style ?? 0] ?? {};
				out.values = ["G10", "H10", "G11", "H11", "I11"].map((ref) => s.cells.get(ref)?.value ?? null);
				out.g10 = { bold: !!st("G10").bold, fill: st("G10").fill, fmt: st("G10").fmt, text: s.cells.get("G10")?.text };
				out.h10 = { color: st("H10").color, align: st("H10").align };
				out.h11 = !!st("H11").italic;
				out.merges = s.merges;
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.values).toEqual([3.5, "Merged", "x", "y", "z"]);
		expect(r.g10).toEqual({ bold: true, fill: "#ffff00", fmt: "0.00", text: "3.50" });
		expect(r.h10).toEqual({ color: "#ff0000", align: "center" });
		expect(r.h11).toBe(true);
		expect(r.merges).toEqual([{ r1: 10, c1: 8, r2: 10, c2: 9 }]);
		expect(r.errors).toEqual([]);
	});
});
