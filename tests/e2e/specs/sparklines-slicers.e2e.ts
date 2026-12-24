// Sparklines and slicers made in a real Obsidian from the cell menu, and a timeline and a grouped chart changed.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "../../small-book";
import { timelineBook } from "../../timeline-book";

const b64 = (b: Uint8Array) => Buffer.from(b).toString("base64");
const DATA = rowsXml({ 1: { A: "Item", B: "Jan", C: "Feb", D: "Mar" }, 2: { A: "Rent", B: 5, C: 6, D: 7 }, 3: { A: "Food", B: 6, C: -7, D: 2 }, 4: { A: "Fun", B: 8, C: 5, D: 4 } });

describe("sparklines and slicers", function () {
	before(async function () {
		// What each test does over and over: open a book, and pick from a cell's menu.
		await browser.executeObsidian(({ app }) => {
			const w = window as any;
			w.__until = async (get: () => unknown, ms = 10000) => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await w.__ingotSettle(100);
				}
				return get();
			};
			w.__open = async (name: string, data: string, sheet: string) => {
				const file = await app.vault.createBinary(name, Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
				await app.workspace.openLinkText(`${name}#${sheet}!A1`, "", false);
				const view = app.workspace.getMostRecentLeaf()!.view as any;
				await w.__until(() => view.contentEl.querySelector("td[data-ref=A1]"));
				return { file, view, root: view.contentEl as HTMLElement };
			};
			w.__menu = async (root: HTMLElement, from: string, to: string, title: string) => {
				const td = (ref: string) => root.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
				td(from).dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
				if (to !== from) td(to).dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0, shiftKey: true }));
				td(to).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 100, clientY: 100 }));
				const item = await w.__until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === title));
				item.click();
			};
		});
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("inserts sparklines beside the cells selected, changes them and clears them", async function () {
		const r = await browser.executeObsidian(async ({ app, plugins }, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { file, view, root } = await w.__open("Sparks.xlsx", data, "S");
			const field = (cls: string) => document.querySelector<HTMLInputElement>(`.modal .${cls}`)!;
			const press = (text: string) => Array.from(document.querySelectorAll<HTMLElement>(".modal button")).find((b) => b.textContent === text)!.click();
			const drawn = () => root.querySelectorAll("td.ingot-sparkline").length;
			await w.__menu(root, "B2", "D4", "Insert sparklines…");
			await w.__until(() => field("ingot-sparkline-at"));
			out.offered = [field("ingot-sparkline-data").value, field("ingot-sparkline-at").value];
			field("ingot-sparkline-at").value = "E2:E3";
			field("ingot-sparkline-at").dispatchEvent(new Event("input"));
			press("Insert");
			out.refused = await w.__until(() => document.querySelector(".modal .ingot-chart-error")?.textContent);
			field("ingot-sparkline-at").value = "E2:E4";
			field("ingot-sparkline-at").dispatchEvent(new Event("input"));
			press("Insert");
			await w.__until(() => drawn() === 3);
			out.drawn = drawn();
			// The window closes once the file is saved, a little after they're drawn.
			out.closed = await w.__until(() => !document.querySelector(".modal"));
			await w.__menu(root, "E3", "E3", "Edit sparklines…");
			const kind = await w.__until(() => field("ingot-sparkline-kind"));
			kind.value = "column";
			kind.dispatchEvent(new Event("change"));
			press("Save");
			out.changed = await w.__until(() => view.workbook.sheets[0].sparklines?.[0]?.type === "column");
			await (plugins as any).ingot.editor.idle();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			await w.__menu(root, "E3", "E3", "Clear sparklines");
			await w.__until(() => drawn() === 2);
			out.one = drawn();
			await w.__menu(root, "E2", "E2", "Clear sparkline group");
			await w.__until(() => drawn() === 0);
			out.none = drawn();
			return out;
		}, b64(await smallBook({ S: DATA })));
		expect(r.offered).toEqual(["B2:D4", "E2:E4"]);
		expect(r.refused).toMatch(/not 2/);
		expect([r.closed, r.changed]).toEqual([true, true]);
		expect([r.drawn, r.one, r.none]).toEqual([3, 2, 0]);
		expect(await (await JSZip.loadAsync(new Uint8Array(r.saved as number[]))).file("xl/worksheets/sheet1.xml")!.async("string")).toMatch(/<x14:sparklineGroup [^>]*type="column"/);
	});

	it("inserts a slicer for a table's column, which filters the table and can be deleted", async function () {
		const r = await browser.executeObsidian(async (_, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const opened = await w.__open("Slicer.xlsx", data, "S"), view = opened.view, root = opened.root as HTMLElement;
			await w.__menu(root, "A2", "A2", "Insert slicer…");
			await w.__until(() => document.querySelector(".modal .ingot-slicer-field"));
			out.fields = document.querySelectorAll(".modal .ingot-slicer-field").length;
			Array.from(document.querySelectorAll<HTMLElement>(".modal button")).find((b) => b.textContent === "Insert")!.click();
			const buttons = () => Array.from(root.querySelectorAll<HTMLElement>(".ingot-chart:not(.ingot-chart-pane) .ingot-slicer-item"));
			await w.__until(() => buttons().length);
			out.buttons = buttons().map((b) => b.getAttribute("aria-label"));
			buttons().find((b) => b.getAttribute("aria-label") === "Food")!.click();
			await w.__until(() => view.workbook.sheets[0].hiddenRows?.size === 2);
			out.hidden = [...view.workbook.sheets[0].hiddenRows].sort();
			const shown = await w.__until(() => view.chartsShown.find((x: any) => x.el.querySelector(".ingot-slicer-item")));
			view.deleteObject(shown);
			await w.__until(() => !view.pictures.length);
			out.left = view.pictures.length;
			return out;
		}, b64(await smallBook({ S: DATA + TABLE_PART }, salesTable("A1:D4", ["Item", "Jan", "Feb", "Mar"]))));
		expect(r).toEqual({ fields: 4, buttons: ["Food", "Fun", "Rent"], hidden: [2, 4], left: 0 });
	});

	it("deletes a timeline from its menu, and its pivot table shows every date again", async function () {
		const book = await timelineBook();
		const sheet = /<sheet name="([^"]*)" sheetId="\d+"[^>]*\/><\/sheets>/.exec(await (await JSZip.loadAsync(book)).file("xl/workbook.xml")!.async("string"))![1]!;
		const r = await browser.executeObsidian(async ({ app }, data, sheet) => {
			const w = window as any;
			const { file, view, root } = await w.__open("Timeline.xlsx", data, sheet);
			const total = () => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get("B6")?.value;
			const pic = await w.__until(() => root.querySelector(".ingot-picture:not(.ingot-chart-pane)"));
			const before = total();
			const box = pic.getBoundingClientRect();
			pic.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: box.left + 5, clientY: box.top + 5 }));
			const item = await w.__until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === "Delete"));
			item.click();
			await w.__until(() => !view.pictures.length && total() !== before);
			return { before, after: total(), left: view.pictures.length, saved: Array.from(new Uint8Array(await app.vault.readBinary(file))) };
		}, b64(book), sheet);
		expect([r.before, r.after, r.left]).toEqual([5, 10, 0]);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved as number[]));
		expect(Object.values(zip.files).filter((f) => !f.dir && /timeline/i.test(f.name))).toEqual([]);
	});
});
