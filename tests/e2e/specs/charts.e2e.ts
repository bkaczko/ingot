// Excel charts drawn over the grid, in a real Obsidian: where they sit, that they follow edits, and on a long sheet.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { mkdirSync, readFileSync } from "fs";
import { decodePng } from "../png";
import { chartKindsBook, mapCache, mapChartEx, treeChartEx, withChartEx } from "../../chart-kinds";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

/** The fixture with a bar chart at G2 (tests/fixtures/openpyxl-budget.xlsx), as base64. With `longAt`, the sheet runs
 *  to 1,500 rows, so it's drawn a stretch at a time, and the chart sits at that row instead. */
async function chartBook(longAt?: number, opts: { offset?: boolean; frozenRows?: number; keepAt?: boolean } = {}): Promise<string> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
	if (opts.offset) {
		// 30 pixels into column G and 15 into row 2, as Excel writes a chart dragged off a cell's corner.
		const drawing = await zip.file("xl/drawings/drawing1.xml")!.async("string");
		zip.file("xl/drawings/drawing1.xml", drawing.replace("<colOff>0</colOff>", `<colOff>${30 * 9525}</colOff>`).replace("<rowOff>0</rowOff>", `<rowOff>${15 * 9525}</rowOff>`));
	}
	if (opts.frozenRows) {
		const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		zip.file("xl/worksheets/sheet1.xml", sheet.replace('<sheetView workbookViewId="0">', `<sheetView workbookViewId="0"><pane ySplit="${opts.frozenRows}" topLeftCell="A${opts.frozenRows + 1}" activePane="bottomLeft" state="frozen"/>`));
	}
	if (longAt) {
		const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		const rows: string[] = [];
		for (let r = 20; r <= 1500; r++) rows.push(`<row r="${r}"><c r="A${r}"><v>${r}</v></c></row>`);
		zip.file("xl/worksheets/sheet1.xml", sheet.replace("</sheetData>", `${rows.join("")}</sheetData>`).replace(/<dimension ref="[^"]*"\s*\/>/, ""));
		const drawing = await zip.file("xl/drawings/drawing1.xml")!.async("string");
		if (!opts.keepAt) zip.file("xl/drawings/drawing1.xml", drawing.replace("<row>1</row>", `<row>${longAt - 1}</row>`));
	}
	return Buffer.from(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })).toString("base64");
}

describe("Charts", function () {
	before(async function () {
		mkdirSync(".e2e-output/charts", { recursive: true });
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

	it("draws a chart at its cell, and redraws it when its cells change", async function () {
		const book = await chartBook();
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Finance/Chart.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Chart.xlsx#Budget!A1", "", false);
			const until = async <T>(get: () => T, ms = 8000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const chart = () => grid().querySelector<HTMLElement>(".ingot-chart");
			await until(() => chart()?.querySelector("svg"));
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const el = chart()!;
			const box = el.getBoundingClientRect();
			const g = grid().querySelector<HTMLElement>("thead th:nth-child(8)")!.getBoundingClientRect(); // column G
			const row2 = grid().querySelector<HTMLElement>("tr[data-row='2']")!.getBoundingClientRect();
			// The bars: the series' colour, wider than the legend's 25-pixel swatch (a short bar can be as low as the swatch).
			const bars = () => [...chart()!.querySelectorAll<SVGPathElement>("svg path")].filter((p) => p.getAttribute("fill")?.toUpperCase() === "#4F81BD" && p.getBoundingClientRect().width > 30);
			const heights = () => bars().map((p) => Math.round(p.getBoundingClientRect().height)).sort((a, b) => a - b);
			const before = { left: Math.round(box.left - g.left), top: Math.round(box.top - row2.top), width: Math.round(box.width), height: Math.round(box.height), heights: heights(), labels: chart()!.innerText };
			// Under the column letters as the grid scrolls: the headers are drawn over it.
			const zHead = getComputedStyle(grid().querySelector("thead th")!).zIndex;
			// Type a much bigger February food bill into B3.
			grid().querySelector<HTMLElement>("td[data-ref=B3]")!.click();
			grid().dispatchEvent(new KeyboardEvent("keydown", { key: "3", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "3000";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const was = JSON.stringify(before.heights);
			await until(() => JSON.stringify(heights()) !== was && heights().length === 3);
			return { before, after: heights(), charts: grid().querySelectorAll(".ingot-chart").length, zHead, errors: (window as any).__ingotErrors };
		}, book);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-chart.png`);
		expect(r.errors).toEqual([]);
		expect(r.charts).toBe(1);
		expect(Math.abs(r.before.left)).toBeLessThanOrEqual(2);
		expect(Math.abs(r.before.top)).toBeLessThanOrEqual(2);
		// 5,400,000 by 2,700,000 EMU in the file: 567 by 283 pixels, plus the border.
		expect(Math.abs(r.before.width - 569)).toBeLessThanOrEqual(2);
		expect(Math.abs(r.before.height - 285)).toBeLessThanOrEqual(2);
		expect(r.before.heights.length).toBe(3);
		expect(r.before.labels).toContain("Jan");
		// Rent (1,500) was the tallest bar; 3,000 for food is now, twice its height.
		expect(r.after.length).toBe(3);
		expect(Math.abs(r.after[2]! / r.after[1]! - 2)).toBeLessThan(0.1);
		expect(Number(r.zHead)).toBeGreaterThan(0);
	});

	it("places a chart far down a long sheet, and shows it in the dark theme", async function () {
		const book = await chartBook(1200);
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Finance/Long chart.xlsx", bytes.buffer);
			(app as any).changeTheme?.("obsidian");
			await app.workspace.openLinkText("Finance/Long chart.xlsx#Budget!G1200", "", false);
			const until = async <T>(get: () => T, ms = 8000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			await until(() => grid().querySelector(".ingot-chart svg:not(.svg-icon)"));
			await (window as any).__ingotSettle(300);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const el = grid().querySelector<HTMLElement>(".ingot-chart")!;
			const row = grid().querySelector<HTMLElement>("tr[data-row='1200']")!.getBoundingClientRect();
			return { windowed: !!grid().querySelector("table.is-windowed"), top: Math.round(el.getBoundingClientRect().top - row.top), errors: (window as any).__ingotErrors };
		}, book);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-long-dark.png`);
		await browser.executeObsidian(({ app }) => { (app as any).changeTheme?.("moonstone"); });
		expect(r.errors).toEqual([]);
		expect(r.windowed).toBe(true);
		expect(Math.abs(r.top)).toBeLessThanOrEqual(2);
	});

	it("places a chart as far into its cell as Excel does, keeps it with frozen rows, and lets taps through to the cells", async function () {
		const book = await chartBook(400, { offset: true, frozenRows: 3, keepAt: true });
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Finance/Frozen chart.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Frozen chart.xlsx#Budget!A1", "", false);
			const until = async <T>(get: () => T, ms = 8000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			await until(() => grid().querySelector(".ingot-chart svg:not(.svg-icon)"));
			await (window as any).__ingotSettle(300);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const chart = grid().querySelector<HTMLElement>(".ingot-chart")!;
			const box = chart.getBoundingClientRect();
			const g = grid().querySelector<HTMLElement>("thead th:nth-child(8)")!.getBoundingClientRect();
			const row2 = grid().querySelector<HTMLElement>("tr[data-row='2']")!.getBoundingClientRect();
			// The cell under the chart is what a tap there reaches.
			grid().scrollLeft += box.left - grid().getBoundingClientRect().left - 80; // on a phone it starts off screen
			await (window as any).__ingotSettle(200);
			const seen = chart.getBoundingClientRect();
			const under = document.elementFromPoint(seen.left + 10, seen.top + 10);
			// Its part in the frozen rows is pinned with them.
			const pane = grid().querySelector<HTMLElement>(".ingot-chart-pane.is-frozen-row")!;
			const pinned = pane.getBoundingClientRect();
			// Frozen cells cover the chart's own Edit chart button there, so the pinned copy's takes the tap.
			const wrapRight = grid().getBoundingClientRect().right;
			grid().scrollLeft += Math.max(0, pane.getBoundingClientRect().right - wrapRight + 40);
			await (window as any).__ingotSettle(300);
			const pencil = pane.querySelector<HTMLElement>(".ingot-chart-edit")!.getBoundingClientRect();
			const tapped = document.elementFromPoint(pencil.left + pencil.width / 2, pencil.top + pencil.height / 2)?.closest<HTMLElement>(".ingot-chart-edit");
			tapped?.click();
			const editOpened = !!(await until(() => document.querySelector(".modal .ingot-chart-form")));
			Array.from(document.querySelectorAll<HTMLButtonElement>(".modal button")).find((b) => b.textContent === "Cancel")?.click();
			await until(() => !document.querySelector(".modal .ingot-chart-form"));
			await (window as any).__ingotSettle(300);
			grid().scrollTop = 3000;
			await (window as any).__ingotSettle(300);
			const scrolled = pane.getBoundingClientRect();
			const head = grid().querySelector<HTMLElement>("thead tr.is-last-frozen > th")!.getBoundingClientRect().bottom;
			// Scrolled sideways past the row numbers (as far as the sheet goes), it stays under them. Painted solid red, to
			// look for in a screenshot.
			const side = grid().querySelector<HTMLElement>("tbody tr[data-row] th")!.getBoundingClientRect().right;
			grid().scrollLeft += scrolled.left - side + 60;
			const style = document.createElement("style");
			style.id = "ingot-test-red";
			style.textContent = ".ingot-chart, .ingot-chart-pane { background: #ff0000 !important; } .ingot-chart > *, .ingot-chart-pane > * { visibility: hidden; }";
			document.head.appendChild(style);
			await (window as any).__ingotSettle(300);
			const now = pane.getBoundingClientRect(), wrap = grid().getBoundingClientRect();
			const band = { left: wrap.left, side, right: Math.min(wrap.right, innerWidth), top: Math.max(now.top, wrap.top), bottom: Math.min(head, wrap.bottom), below: Math.min(now.bottom, wrap.bottom), w: innerWidth };
			return { editOpened, band, dx: Math.round(box.left - g.left), dy: Math.round(box.top - row2.top), under: (under as HTMLElement | null)?.closest("td")?.dataset.ref ?? under?.className, moved: Math.round(scrolled.top - pinned.top), paneTop: Math.round(pinned.top - box.top), errors: (window as any).__ingotErrors };
		}, book);
		const shot = decodePng(Buffer.from(await browser.takeScreenshot(), "base64")), k = shot.width / r.band.w;
		await browser.execute(() => document.getElementById("ingot-test-red")?.remove());
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-frozen.png`);
		const red = (x0: number, x1: number, y0 = r.band.top, y1 = r.band.bottom) => {
			let n = 0;
			for (let y = Math.ceil(y0 * k) + 2; y < Math.floor(y1 * k) - 2; y++) {
				for (let x = Math.ceil(x0 * k); x < Math.floor(x1 * k); x++) {
					const [cr, cg, cb] = shot.px(x, y);
					if (cr > 200 && cg < 60 && cb < 60) n++;
				}
			}
			return n;
		};
		expect(r.editOpened).toBe(true);
		expect(red(r.band.left, r.band.side - 1)).toBe(0); // none over the row numbers
		expect(red(r.band.side + 1, r.band.right)).toBeGreaterThan(100); // and it is there
		expect(r.errors).toEqual([]);
		expect(Math.abs(r.dx - 30)).toBeLessThanOrEqual(2);
		expect(Math.abs(r.dy - 15)).toBeLessThanOrEqual(2);
		expect(r.under).toMatch(/^[G-Z][0-9]+$/);
		expect(r.moved).toBe(0);
		expect(r.paneTop).toBe(0); // the pinned part lies over the chart
		expect(red(r.band.left, r.band.right, r.band.bottom, r.band.below)).toBe(0); // and ends with the frozen rows
	});

	it("puts charts in place in a tab that was redrawn in the background", async function () {
		const book = await chartBook();
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Finance/Behind.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(true);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const until = async <T>(get: () => T, ms = 8000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			await until(() => view.contentEl.querySelector(".ingot-chart svg:not(.svg-icon)"));
			// Another tab comes to the front, and the workbook changes (a sync) while its tab is hidden.
			const note = await app.vault.create("Other.md", "Other");
			await app.workspace.getLeaf(true).openFile(note);
			await (window as any).__ingotSettle(200);
			const hidden = view.contentEl.getBoundingClientRect().height === 0;
			await app.vault.modifyBinary(file, bytes.buffer);
			await view.reloading;
			await (window as any).__ingotSettle(1500);
			app.workspace.setActiveLeaf(leaf, { focus: true });
			await (window as any).__ingotSettle(500);
			const grid = view.contentEl.querySelector(".ingot-grid-wrap") as HTMLElement;
			const box = grid.querySelector<HTMLElement>(".ingot-chart")!.getBoundingClientRect();
			const g = grid.querySelector<HTMLElement>("thead th:nth-child(8)")!.getBoundingClientRect();
			const row2 = grid.querySelector<HTMLElement>("tr[data-row='2']")!.getBoundingClientRect();
			return { hidden, dx: Math.round(box.left - g.left), dy: Math.round(box.top - row2.top), errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.hidden).toBe(true);
		expect(Math.abs(r.dx)).toBeLessThanOrEqual(2);
		expect(Math.abs(r.dy)).toBeLessThanOrEqual(2);
	});

	it("draws treemap, sunburst and box charts, and a chart sheet in its own tab", async function () {
		const book = Buffer.from(await chartKindsBook(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")))).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Finance/Kinds.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(true);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const until = async <T>(get: () => T, ms = 8000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const el = view.contentEl as HTMLElement;
			await until(() => el.querySelectorAll(".ingot-grid-wrap .ingot-chart svg:not(.svg-icon)").length >= 5);
			const drawn = el.querySelectorAll(".ingot-grid-wrap .ingot-chart svg:not(.svg-icon)").length;
			const missing = el.querySelectorAll(".ingot-chart-missing").length;
			const tabs = Array.from(el.querySelectorAll<HTMLElement>(".ingot-tab")).map((t) => t.textContent);
			el.querySelectorAll<HTMLElement>(".ingot-tab")[1]!.click();
			const sheetChart = await until(() => el.querySelector<HTMLElement>(".ingot-chartsheet .ingot-chart svg:not(.svg-icon)"));
			const box = el.querySelector<HTMLElement>(".ingot-chartsheet .ingot-chart")?.getBoundingClientRect();
			const page = el.getBoundingClientRect();
			const active = el.querySelector(".ingot-tab.is-active")?.textContent;
			const grid = !!el.querySelector(".ingot-grid-wrap");
			el.querySelectorAll<HTMLElement>(".ingot-tab")[2]!.click();
			await until(() => el.querySelector(".ingot-grid-wrap"));
			const back = el.querySelector(".ingot-tab.is-active")?.textContent;
			// An edit in a workbook with a chart sheet updates the cells on screen, not the whole grid: a phone that redraws
			// after every edit runs out of memory.
			const table = el.querySelector("table.ingot-grid");
			el.querySelector<HTMLElement>("td[data-ref=A1]")!.click();
			el.querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "7", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "77";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const typed = await until(() => el.querySelector<HTMLElement>("td[data-ref=A1]")?.innerText.trim() === "77");
			await (window as any).__ingotSettle(1500);
			const patched = el.querySelector("table.ingot-grid") === table;
			const tabsAfter = Array.from(el.querySelectorAll<HTMLElement>(".ingot-tab")).map((t) => t.textContent);
			return { drawn, missing, tabs, sheetChart: !!sheetChart, fits: !!box && box.width > 200 && box.right <= page.right + 1, active, grid, back, typed, patched, tabsAfter, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.drawn).toBe(5); // the bar chart, the three newer kinds and the surface chart
		expect(r.missing).toBe(0);
		expect(r.tabs).toEqual(["Budget", "Chart1", "Net Worth"]);
		expect(r.sheetChart).toBe(true);
		expect(r.fits).toBe(true);
		expect(r.active).toBe("Chart1");
		expect(r.grid).toBe(false);
		expect(r.back).toBe("Net Worth");
		expect(r.typed).toBe(true);
		expect(r.patched).toBe(true);
		expect(r.tabsAfter).toEqual(["Budget", "Chart1", "Net Worth"]);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-kinds.png`);
	});

	it("edits a chart's title, kind and data from its button, refuses a wrong range, and undoes", async function () {
		const book = await chartBook();
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Finance/Edit.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Edit.xlsx#Budget!A1", "", false);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const chartEl = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-chart:not(.ingot-chart-pane)");
			const button = await until(() => chartEl()?.querySelector<HTMLButtonElement>(".ingot-chart-edit"));
			const buttonClickable = !!button && getComputedStyle(button).pointerEvents === "auto";
			// The button is the topmost thing at its own centre, so a click or tap lands on it.
			button!.scrollIntoView({ block: "center", inline: "center" });
			await (window as any).__ingotSettle(300);
			const box = button!.getBoundingClientRect();
			const hit = document.elementFromPoint(box.left + box.width / 2, box.top + box.height / 2);
			const onTop = hit?.closest(".ingot-chart-edit") === button;
			const hitWas = `${hit?.tagName}.${hit?.className} at ${Math.round(box.left)},${Math.round(box.top)} of ${innerWidth}x${innerHeight}`;
			button!.click();
			let modal = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
			// Cancel leaves the file as it was, after a change typed (on phones the window animates closed, and a
			// button that also submitted the form would save).
			const mtime0 = file.stat.mtime;
			const titleInput = modal!.querySelector<HTMLInputElement>(".ingot-chart-title-input")!;
			titleInput.value = "Not saved";
			titleInput.dispatchEvent(new Event("input", { bubbles: true }));
			Array.from(modal!.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === "Cancel")!.click();
			await until(() => !document.querySelector(".modal .ingot-chart-form"));
			await (window as any).__ingotSettle(1000);
			await (plugins as any).ingot.editor.idle();
			const cancelKept = file.stat.mtime === mtime0;
			button!.click();
			modal = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
			const setInput = (el: HTMLInputElement | HTMLSelectElement, v: string) => {
				el.value = v;
				el.dispatchEvent(new Event(el instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
			};
			const title = modal!.querySelector<HTMLInputElement>(".ingot-chart-title-input")!;
			const kind = modal!.querySelector<HTMLSelectElement>(".ingot-chart-kind")!;
			const data = modal!.querySelector<HTMLInputElement>(".ingot-chart-data")!;
			const before = { title: title.value, kind: kind.value, data: data.value };
			const save = () => Array.from(modal!.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === "Save")!.click();
			// A wrong range: the window stays open and says why, and the file is untouched.
			setInput(data, "Nowhere!A1:B2");
			const mtime = file.stat.mtime;
			save();
			const why = await until(() => modal!.querySelector(".ingot-chart-error")?.textContent ?? "");
			const stillOpen = !!document.querySelector(".modal .ingot-chart-form");
			const untouched = file.stat.mtime === mtime;
			setInput(title, "Spending by month");
			setInput(kind, "line");
			setInput(data, "Budget!A1:C4");
			save();
			const closed = await until(() => !document.querySelector(".modal .ingot-chart-form"));
			// The chart is drawn again from the saved file: a line per month.
			const redrawn = await until(() => {
				const el = chartEl();
				return el?.getAttribute("aria-label") === "Spending by month" && el.querySelectorAll("path").length > 0 ? el : null;
			});
			await (plugins as any).ingot.editor.idle();
			const zip = await (window as any).JSZip?.loadAsync?.(await app.vault.readBinary(file));
			const raw = new Uint8Array(await app.vault.readBinary(file));
			// Undo puts the column chart back.
			const undone = await (plugins as any).ingot.editor.undo(file);
			const backLabel = await until(() => chartEl()?.getAttribute("aria-label") !== "Spending by month" ? chartEl()!.getAttribute("aria-label") : "");
			return { cancelKept, hitWas, buttonClickable, onTop, before, why, stillOpen, untouched, closed, redrawn: !!redrawn, saved: Array.from(raw), undone, backLabel, hadZip: !!zip, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.cancelKept).toBe(true);
		expect(r.buttonClickable).toBe(true);
		expect(r.onTop ? true : r.hitWas).toBe(true);
		expect(r.before).toEqual({ title: "", kind: "column", data: "Budget!B1:B4" });
		expect(r.why).toContain("no sheet named");
		expect(r.stillOpen).toBe(true);
		expect(r.untouched).toBe(true);
		expect(r.closed).toBe(true);
		expect(r.redrawn).toBe(true);
		const chart = await (await JSZip.loadAsync(new Uint8Array(r.saved))).file("xl/charts/chart1.xml")!.async("string");
		expect(chart).toContain("<lineChart>");
		expect(chart).toContain("Spending by month");
		expect(chart).toContain("Budget!$C$2:$C$4");
		expect(r.undone).toBe(true);
		expect(r.backLabel).not.toBe("Spending by month");
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-edited.png`);
	});

	it("inserts a chart of the cells around the one picked, from the cell menu, and undoes", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Insert.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Insert.xlsx#Budget!B3", "", false);
			const p = (plugins as any).ingot;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const charts = () => document.querySelectorAll(".workspace-leaf.mod-active .ingot-chart:not(.ingot-chart-pane)").length;
			await until(() => charts() === 1);
			const td = (ref: string) => document.querySelector<HTMLElement>(`.workspace-leaf.mod-active td[data-ref=${ref}]`)!;
			if (!td("B3").hasClass("is-highlighted")) td("B3").click();
			td("B3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
			await (window as any).__ingotSettle(300);
			const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Insert chart");
			item?.click();
			const modal = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
			const heading = document.querySelector(".modal .modal-title")?.textContent;
			const data = modal!.querySelector<HTMLInputElement>(".ingot-chart-data")!.value;
			const set = (el: HTMLInputElement | HTMLSelectElement, v: string) => {
				el.value = v;
				el.dispatchEvent(new Event(el instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
			};
			set(modal!.querySelector<HTMLInputElement>(".ingot-chart-title-input")!, "Jan and Feb");
			set(modal!.querySelector<HTMLSelectElement>(".ingot-chart-kind")!, "line");
			set(modal!.querySelector<HTMLInputElement>(".ingot-chart-data")!, "Budget!A1:C4");
			Array.from(modal!.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === "Insert")!.click();
			const closed = await until(() => !document.querySelector(".modal .ingot-chart-form"));
			const drawn = await until(() => [...document.querySelectorAll<HTMLElement>(".workspace-leaf.mod-active .ingot-chart:not(.ingot-chart-pane)")].some((el) => el.getAttribute("aria-label") === "Jan and Feb" && el.querySelectorAll("path").length > 0));
			await p.editor.idle();
			const saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			const undone = await p.editor.undo(file);
			const back = await until(() => charts() === 1);
			return { item: !!item, heading, data, closed, drawn, saved, undone, back, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.item).toBe(true);
		expect(r.heading).toBe("Insert chart");
		// The block around B3: the headings, three rows, and the total and share columns.
		expect(r.data).toBe("Budget!A1:E4");
		expect(r.closed).toBe(true);
		expect(r.drawn).toBe(true);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved));
		const chart = await zip.file("xl/charts/chart2.xml")!.async("string");
		expect(chart).toContain("<c:lineChart>");
		expect(chart).toContain("Budget!$C$2:$C$4");
		expect(r.undone).toBe(true);
		expect(r.back).toBe(true);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-inserted.png`);
	});

	it("inserts a combo with a second axis, then draws its series other ways and adds a trendline, from its button", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Combo.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Combo.xlsx#Budget!B3", "", false);
			const p = (plugins as any).ingot;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const chart = (title: string) => [...document.querySelectorAll<HTMLElement>(".workspace-leaf.mod-active .ingot-chart:not(.ingot-chart-pane)")].find((el) => el.getAttribute("aria-label") === title && el.querySelectorAll("path").length > 0);
			const set = (el: HTMLInputElement | HTMLSelectElement, v: string) => {
				el.value = v;
				el.dispatchEvent(new Event(el instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
			};
			const form = () => document.querySelector<HTMLElement>(".modal .ingot-chart-form");
			const press = (text: string) => Array.from(form()!.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === text)!.click();
			await until(() => document.querySelector(".workspace-leaf.mod-active .ingot-chart"));
			const td = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active td[data-ref=B3]")!;
			if (!td().hasClass("is-highlighted")) td().click();
			td().dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
			await (window as any).__ingotSettle(300);
			[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Insert chart")!.click();
			await until(form);
			set(form()!.querySelector<HTMLInputElement>(".ingot-chart-title-input")!, "Both");
			set(form()!.querySelector<HTMLSelectElement>(".ingot-chart-kind")!, "combo");
			set(form()!.querySelector<HTMLInputElement>(".ingot-chart-data")!, "Budget!A1:C4");
			press("Insert");
			await until(() => !form());
			await until(() => chart("Both"));
			await p.editor.idle();
			const inserted = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			// The window shows it as it is.
			chart("Both")!.querySelector<HTMLButtonElement>(".ingot-chart-edit")!.click();
			await until(form);
			const all = <T extends Element>(cls: string) => [...form()!.querySelectorAll<T>(cls)];
			const kinds = () => all<HTMLSelectElement>(".ingot-chart-series-kind"), sides = () => all<HTMLSelectElement>(".ingot-chart-series-axis");
			const shown = { kind: form()!.querySelector<HTMLSelectElement>(".ingot-chart-kind")!.value, kinds: kinds().map((e) => e.value), sides: sides().map((e) => e.value), max2: !!form()!.querySelector(".ingot-chart-max2") };
			const box = document.querySelector<HTMLElement>(".modal")!.getBoundingClientRect();
			const inside = [...kinds(), ...sides()].every((e) => { const b = e.getBoundingClientRect(); return b.left >= box.left - 1 && b.right <= box.right + 1; });
			// The trendline's order shows only for a polynomial.
			const order = form()!.querySelector<HTMLInputElement>(".ingot-chart-trend-order")!;
			const hidden = order.offsetParent === null;
			set(form()!.querySelector<HTMLSelectElement>(".ingot-chart-trendline")!, "poly");
			const showing = order.offsetParent !== null;
			// Every series on the second axis is refused, and the window stays open to fix it.
			set(sides()[0]!, "second");
			press("Save");
			const why = await until(() => form()?.querySelector(".ingot-chart-error")?.textContent ?? "");
			set(sides()[0]!, "main");
			set(kinds()[0]!, "area");
			press("Save");
			const closed = await until(() => !form());
			await p.editor.idle();
			const saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return { inserted, shown, inside, hidden, showing, why, closed, saved, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		const part = async (bytes: number[]) => (await JSZip.loadAsync(new Uint8Array(bytes))).file("xl/charts/chart2.xml")!.async("string");
		const made = await part(r.inserted);
		expect(made).toContain("<c:barChart>");
		expect(made).toContain("<c:lineChart>");
		expect(made).toContain('<c:crosses val="max"/>');
		expect(r.shown).toEqual({ kind: "combo", kinds: ["column", "line"], sides: ["main", "second"], max2: true });
		expect(r.inside).toBe(true);
		expect(r.hidden).toBe(true);
		expect(r.showing).toBe(true);
		expect(r.why).toContain("at least one series on the main axis");
		expect(r.closed).toBe(true);
		const saved = await part(r.saved);
		expect(saved).toContain("<c:areaChart>");
		expect(saved).not.toContain("<c:barChart>");
		expect(saved.split('<c:trendlineType val="poly"/><c:order val="2"/>').length).toBe(3);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-combo.png`);
	});

	it("changes the cells a treemap draws from, from its button", async function () {
		const book = Buffer.from(await chartKindsBook(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")))).toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Finance/Treemap.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Treemap.xlsx#Budget!A1", "", false);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const root = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap");
			await until(() => (root()?.querySelectorAll(".ingot-chart svg:not(.svg-icon)").length ?? 0) >= 5);
			const buttons = Array.from(root()!.querySelectorAll<HTMLButtonElement>(".ingot-chart-edit"));
			// The treemap: a data box, and its kind in the kind list.
			let modal: HTMLElement | null = null, at = -1;
			for (const [i, b] of buttons.entries()) {
				b.click();
				modal = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
				if (modal?.querySelector(".ingot-chart-data") && modal.querySelector<HTMLSelectElement>(".ingot-chart-kind")?.value === "treemap") { at = i; break; }
				Array.from(modal!.querySelectorAll<HTMLButtonElement>("button")).find((x) => x.textContent === "Cancel")!.click();
				await until(() => !document.querySelector(".modal .ingot-chart-form"));
			}
			const data = modal!.querySelector<HTMLInputElement>(".ingot-chart-data")!;
			const before = data.value;
			data.value = "Budget!A1:B3";
			data.dispatchEvent(new Event("input", { bubbles: true }));
			// Its look too: a colour for each of its three boxes, labels and a legend.
			const colours = modal!.querySelectorAll(".ingot-chart-color").length;
			const legend = modal!.querySelector<HTMLSelectElement>(".ingot-chart-legend")!;
			legend.value = "bottom";
			legend.dispatchEvent(new Event("change", { bubbles: true }));
			Array.from(modal!.querySelectorAll<HTMLButtonElement>("button")).find((x) => x.textContent === "Save")!.click();
			const closed = await until(() => !document.querySelector(".modal .ingot-chart-form"));
			await (plugins as any).ingot.editor.idle();
			await until(() => (root()?.querySelectorAll(".ingot-chart svg:not(.svg-icon)").length ?? 0) >= 5);
			const saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return { at, before, colours, closed, saved, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.at).toBeGreaterThan(-1);
		expect(r.colours).toBe(3);
		expect(r.before).toBe("Budget!A1:B4");
		expect(r.closed).toBe(true);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved));
		expect(await zip.file("xl/workbook.xml")!.async("string")).toContain("Budget!$B$2:$B$3");
		expect(await zip.file("xl/charts/chartEx1.xml")!.async("string")).toContain('<cx:legend pos="b"');
	});

	it("colours one shape of a treemap, and changes a map's legend, labels and colour scale, from their buttons", async function () {
		const plain = await chartKindsBook(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")));
		const withTree = await withChartEx(plain, treeChartEx("treemap"));
		const withMap = await withChartEx(withTree, mapChartEx({ cache: mapCache(), legend: '<cx:legend pos="r" align="min" overlay="0"/>' }), "xl/charts/chartEx2.xml");
		const book = Buffer.from(withMap).toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Finance/Shapes.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Shapes.xlsx#Budget!A1", "", false);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const root = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap");
			const ready = () => until(() => (root()?.querySelectorAll(".ingot-chart svg:not(.svg-icon)").length ?? 0) >= 5);
			await ready();
			const cancel = async (modal: HTMLElement) => {
				Array.from(modal.querySelectorAll<HTMLButtonElement>("button")).find((x) => x.textContent === "Cancel")!.click();
				await until(() => !document.querySelector(".modal .ingot-chart-form"));
			};
			/** Opens each chart's window until one matches. */
			const open = async (match: (m: HTMLElement) => boolean): Promise<HTMLElement | null> => {
				for (const b of Array.from(root()!.querySelectorAll<HTMLButtonElement>(".ingot-chart-edit"))) {
					b.click();
					const modal = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
					if (modal && match(modal)) return modal;
					if (modal) await cancel(modal);
				}
				return null;
			};
			const set = (el: HTMLInputElement | HTMLSelectElement, v: string) => {
				el.value = v;
				el.dispatchEvent(new Event("input", { bubbles: true }));
				el.dispatchEvent(new Event("change", { bubbles: true }));
			};
			const save = async (modal: HTMLElement) => {
				Array.from(modal.querySelectorAll<HTMLButtonElement>("button")).find((x) => x.textContent === "Save")!.click();
				const closed = await until(() => !document.querySelector(".modal .ingot-chart-form"));
				await (plugins as any).ingot.editor.idle();
				await ready();
				return closed;
			};
			// The treemap: a colour for each shape, each branch before the shapes inside it.
			const tree = await open((m) => m.querySelectorAll(".ingot-chart-color").length === 15);
			const names = Array.from(tree!.querySelectorAll(".ingot-chart-color")).map((c) => c.closest(".setting-item")!.querySelector(".setting-item-name")!.textContent);
			set(tree!.querySelectorAll<HTMLInputElement>(".ingot-chart-color input")[3]!, "#00b050");
			const treeClosed = await save(tree!);
			// The map: its cells can't change, its look can.
			const map = await open((m) => !!m.querySelector(".ingot-chart-scale"));
			const why = map!.querySelector(".ingot-chart-why")?.textContent ?? "";
			set(map!.querySelector<HTMLSelectElement>(".ingot-chart-legend")!, "bottom");
			set(map!.querySelector<HTMLSelectElement>(".ingot-chart-map-labels")!, "none");
			set(map!.querySelector<HTMLSelectElement>(".ingot-chart-scale")!, "3");
			set(map!.querySelector<HTMLInputElement>(".ingot-chart-scale-mid")!, "25%");
			set(map!.querySelectorAll<HTMLInputElement>(".ingot-chart-color input")[2]!, "#c00000");
			const mapClosed = await save(map!);
			const saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return { names: names.slice(0, 4), treeClosed, why, mapClosed, saved, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.names).toEqual(["HR", "HR / Salary", "HR / Salary / Recruiters", "HR / Salary / Managers"]);
		expect(r.treeClosed).toBe(true);
		expect(r.why).toContain("Bing");
		expect(r.mapClosed).toBe(true);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved));
		expect(await zip.file("xl/charts/chartEx1.xml")!.async("string")).toContain('<cx:dataPt idx="3"><cx:spPr><a:solidFill><a:srgbClr val="00B050"/>');
		const map = await zip.file("xl/charts/chartEx2.xml")!.async("string");
		expect(map).toContain('<cx:legend pos="b"');
		expect(map).toContain('<cx:regionLabelLayout val="none"/>');
		expect(map).toContain('<cx:valueColorPositions count="3"><cx:min><cx:extremeValue/></cx:min><cx:mid><cx:percent val="25"/></cx:mid>');
		expect(map).toContain('<cx:maxColor><a:srgbClr val="C00000"/></cx:maxColor>');
	});

	it("won't edit a chart on a protected sheet", async function () {
		const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
		const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		zip.file("xl/worksheets/sheet1.xml", sheet.replace("</sheetData>", '</sheetData><sheetProtection sheet="1" objects="1"/>'));
		const book = Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Locked chart.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Locked chart.xlsx", "", false);
			let button: HTMLButtonElement | null = null;
			for (let t = 0; t < 10000 && !button; t += 100) {
				button = document.querySelector<HTMLButtonElement>(".workspace-leaf.mod-active .ingot-chart .ingot-chart-edit");
				await (window as any).__ingotSettle(100);
			}
			button?.click();
			await (window as any).__ingotSettle(500);
			return { found: !!button, modal: !!document.querySelector(".modal .ingot-chart-form"), notice: Array.from(document.querySelectorAll(".notice")).map((n) => n.textContent).join(" ") };
		}, book);
		expect(r.found).toBe(true);
		expect(r.modal).toBe(false);
		expect(r.notice).toContain("protected");
	});

	it("shows the Edit chart window, fitting the screen", async function () {
		const book = await chartBook();
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Window.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Window.xlsx", "", false);
			let button: HTMLButtonElement | null = null;
			for (let t = 0; t < 10000 && !button; t += 100) {
				button = document.querySelector<HTMLButtonElement>(".workspace-leaf.mod-active .ingot-chart .ingot-chart-edit");
				await (window as any).__ingotSettle(100);
			}
			button!.click();
			await (window as any).__ingotSettle(500);
			const modal = document.querySelector<HTMLElement>(".modal")!;
			const box = modal.getBoundingClientRect();
			const inputs = Array.from(modal.querySelectorAll<HTMLElement>("input, select, button")).map((e) => e.getBoundingClientRect()).filter((b) => b.width > 0);
			return { fits: box.left >= 0 && box.right <= innerWidth + 1, inside: inputs.every((b) => b.left >= box.left - 1 && b.right <= box.right + 1), focused: document.activeElement?.classList.contains("ingot-chart-title-input") ?? false };
		}, book);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-edit-window.png`);
		expect(r.fits).toBe(true);
		expect(r.inside).toBe(true);
		if (device() === "desktop") expect(r.focused).toBe(true);
		await browser.keys("Escape");
	});
});
