// Pictures over the cells, and Excel hyperlinks, in a real Obsidian.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import { tableSlicerBook } from "../../slicer-book";

const b64 = (f: string) => readFileSync(`tests/fixtures/${f}`).toString("base64");

describe("pictures and hyperlinks", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("draws a sheet's picture where the file puts it, and follows links", async function () {
		const r = await browser.executeObsidian(async ({ app }, files) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const open = async (name: string, data: string) => {
				const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
				const file = await app.vault.createBinary(name, bytes.buffer);
				const leaf = app.workspace.getLeaf(false);
				await leaf.openFile(file);
				return leaf.view as any;
			};
			const out: Record<string, unknown> = {};
			let view = await open("Picture.xlsx", files.picture);
			const img = await until(() => (view.contentEl as HTMLElement).querySelector<HTMLImageElement>(".ingot-picture img"));
			await until(() => img?.complete && img.naturalWidth);
			const td = (ref: string) => (view.contentEl as HTMLElement).querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const box = img!.getBoundingClientRect(), c2 = td("C2").getBoundingClientRect();
			out.picture = { w: Math.round(box.width), h: Math.round(box.height), dx: Math.round(box.left - c2.left), dy: Math.round(box.top - c2.top), natural: img!.naturalWidth };

			view = await open("Links.xlsx", files.inner);
			await until(() => td("A1")?.innerText.trim());
			td("A5").dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			const button = await until(() => (view.contentEl as HTMLElement).querySelector<HTMLElement>(".ingot-open-link"));
			button!.click();
			await until(() => view.workbook.sheets[view.sheetIndex].name === "Data Sheet");
			out.followed = [view.workbook.sheets[view.sheetIndex].name, view.highlight];

			view = await open("Web.xlsx", files.web);
			await until(() => td("A1")?.innerText.trim());
			const opened: string[] = [];
			const was = window.open;
			window.open = ((url: string) => { opened.push(url); return null; }) as typeof window.open;
			td("A1").dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0, ctrlKey: true, metaKey: true }));
			window.open = was;
			out.opened = opened;
			return out;
		}, { picture: b64("picture.xlsx"), inner: b64("hyperlinks-internal.xlsx"), web: b64("hyperlinks-web.xlsx") });
		const p = r.picture as Record<string, number>;
		expect(p.w).toBe(200);
		expect(p.h).toBe(80);
		expect(p.natural).toBeGreaterThan(0);
		expect(Math.abs(p.dx! - 8)).toBeLessThanOrEqual(1);
		expect(Math.abs(p.dy! - 5)).toBeLessThanOrEqual(1);
		expect(r.followed).toEqual(["Data Sheet", "D5"]);
		expect(r.opened).toEqual(["http://www.perl.org/"]);
	});
	it("draws shapes and a table's slicer, and filters the table from the slicer", async function () {
		const book = Buffer.from(await tableSlicerBook()).toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Slicer.xlsx", bytes.buffer);
			await app.workspace.getLeaf(false).openFile(file);
			const leaf = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active")!;
			const buttons = () => [...leaf().querySelectorAll<HTMLButtonElement>(".ingot-slicer-item")];
			const pressed = () => buttons().filter((b) => b.getAttribute("aria-pressed") === "true").map((b) => b.getAttribute("aria-label"));
			await until(() => buttons().length === 3);
			const before = { pressed: pressed(), hidden: [...leaf().querySelectorAll("tr")].length };
			// A hidden row's cells still have text (innerText of an undrawn element is its text), so go by what's drawn.
			const shown = () => [...leaf().querySelectorAll<HTMLElement>("td[data-ref^=A]")].filter((td) => td.offsetParent !== null).map((td) => td.innerText.trim()).filter(Boolean);
			const shownBefore = shown();
			// The button is the topmost thing at its centre, so a click lands on it and not the cells beneath.
			const pear = buttons().find((b) => b.getAttribute("aria-label") === "Pear")!;
			pear.scrollIntoView({ block: "center", inline: "center" });
			await (window as any).__ingotSettle(300);
			const box = pear.getBoundingClientRect();
			const onTop = document.elementFromPoint(box.left + box.width / 2, box.top + box.height / 2) === pear;
			pear.click();
			await (plugins as any).ingot.editor.idle();
			const after = await until(() => (pressed().join() === "Pear" ? pressed() : null));
			const shownAfter = await until(() => (shown().join() === "Fruit,Pear" ? shown() : null));
			return { before, shownBefore, onTop, after, shownAfter, errors: (window as any).__ingotErrors ?? [] };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r.before.pressed).toEqual(["Apple"]);
		expect(r.shownBefore).toEqual(["Fruit", "Apple", "Apple"]);
		expect(r.onTop).toBe(true);
		expect(r.after).toEqual(["Pear"]);
		expect(r.shownAfter).toEqual(["Fruit", "Pear"]);
	});
	it("refreshes pivot tables, and filters a pivot table from its slicer", async function () {
		const r = await browser.executeObsidian(async ({ app, plugins }, files) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const open = async (name: string, data: string) => {
				const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
				const file = await app.vault.createBinary(name, bytes.buffer);
				const leaf = app.workspace.getLeaf(false);
				await leaf.openFile(file);
				return leaf.view as any;
			};
			const text = (view: any, ref: string) => (view.contentEl as HTMLElement).querySelector<HTMLElement>(`td[data-ref=${ref}]`)?.innerText.trim() ?? "";
			const tab = (view: any, name: string) => [...(view.contentEl as HTMLElement).querySelectorAll<HTMLElement>(".ingot-tab")].find((t) => t.textContent?.trim() === name)!.click();
			const out: Record<string, unknown> = {};

			// A pivot table saved before its source changed: Refresh works its value out again.
			let view = await open("Stale.xlsx", files.stale);
			await until(() => view.contentEl.querySelector(".ingot-tab"));
			tab(view, "Sheet2");
			out.staleBefore = await until(() => text(view, "C4"));
			view.refreshPivotTables();
			await (plugins as any).ingot.editor.idle();
			out.staleAfter = await until(() => (text(view, "C4") === "101" ? "101" : null)) ?? text(view, "C4");

			// A pivot table's slicer: picking another team adds its events to the count.
			view = await open("PivotSlicer.xlsx", files.slicer);
			const leaf = () => view.contentEl as HTMLElement;
			const buttons = () => [...leaf().querySelectorAll<HTMLButtonElement>("[data-slicer-cache=Slicer_Team] .ingot-slicer-item")];
			await until(() => buttons().length);
			// The first pivot table's total, wherever its rows now put it.
			const total = () => {
				for (let r = 4; r < 20; r++) if (text(view, `A${r}`) === "Grand Total") return text(view, `B${r}`);
				return "";
			};
			out.totalBefore = await until(total);
			const pressed = () => buttons().filter((b) => b.getAttribute("aria-pressed") === "true").map((b) => b.getAttribute("aria-label"));
			out.pressedBefore = pressed();
			const other = buttons().find((b) => b.getAttribute("aria-pressed") !== "true" && !b.disabled)!;
			other.dispatchEvent(new MouseEvent("click", { bubbles: true, ctrlKey: true, metaKey: true }));
			await (plugins as any).ingot.editor.idle();
			out.totalAfter = await until(() => (total() && total() !== out.totalBefore ? total() : null)) ?? total();
			// The slicer is drawn again once the pivot table is; its buttons can lag its total.
			out.pressedAfter = await until(() => (pressed().length > (out.pressedBefore as string[]).length ? pressed() : null)) ?? pressed();
			out.errors = (window as any).__ingotErrors ?? [];
			return out;
		}, { stale: b64("pivot-stale.xlsx"), slicer: b64("pivot-slicer.xlsx") });
		expect(r.errors).toEqual([]);
		expect(r.staleBefore).toBe("100");
		expect(r.staleAfter).toBe("101");
		expect(r.totalBefore).toBe("25");
		expect(Number(r.totalAfter)).toBeGreaterThan(25);
		expect((r.pressedAfter as string[]).length).toBe((r.pressedBefore as string[]).length + 1);
	});
});
