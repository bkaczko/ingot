// Excel charts drawn over the grid, in a real Obsidian: where they sit, that they follow edits, and on a long sheet.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { mkdirSync, readFileSync } from "fs";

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
			await until(() => grid().querySelector(".ingot-chart svg"));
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
			await until(() => grid().querySelector(".ingot-chart svg"));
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
			grid().scrollTop = 3000;
			await (window as any).__ingotSettle(300);
			const scrolled = chart.getBoundingClientRect();
			// Scrolled sideways past the row numbers (as far as the sheet goes), it's cut off where they end rather than covering them.
			const side = grid().querySelector<HTMLElement>("tbody tr[data-row] th")!.getBoundingClientRect().right;
			grid().scrollLeft += scrolled.left - side + 60;
			await (window as any).__ingotSettle(300);
			const clip = getComputedStyle(chart).clipPath, cut = Number(/(-?[\d.]+)px\)$/.exec(clip)?.[1] ?? NaN);
			const at = chart.getBoundingClientRect().left, visible = Math.round(at + cut - Math.max(side, at));
			return { visible, clip, dx: Math.round(box.left - g.left), dy: Math.round(box.top - row2.top), under: (under as HTMLElement | null)?.closest("td")?.dataset.ref ?? under?.className, moved: Math.round(scrolled.top - box.top), errors: (window as any).__ingotErrors };
		}, book);
		await browser.saveScreenshot(`.e2e-output/charts/${device()}-frozen.png`);
		expect(r.errors).toEqual([]);
		expect(Math.abs(r.dx - 30)).toBeLessThanOrEqual(2);
		expect(Math.abs(r.dy - 15)).toBeLessThanOrEqual(2);
		expect(r.under).toMatch(/^[G-Z][0-9]+$/);
		expect(r.moved).toBe(0);
		expect(Math.abs(r.visible)).toBeLessThanOrEqual(2);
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
			await until(() => view.contentEl.querySelector(".ingot-chart svg"));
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
});
