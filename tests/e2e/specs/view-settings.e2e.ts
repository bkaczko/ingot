// How a sheet's view is set in its file, in a real Obsidian: the zoom it was saved at, and its headings turned off.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { insertShape } from "../../../src/shape-insert";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { rowsXml, smallBook } from "../../small-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const b64 = (b: Uint8Array) => Buffer.from(b).toString("base64");
const ROWS = rowsXml(Object.fromEntries(Array.from({ length: 60 }, (_, i) => [i + 1, { A: `Row ${i + 1}`, B: i + 1, F: i }])));
const COLS = `<cols><col min="1" max="6" width="13.7109375" customWidth="1"/></cols>`;
const PANE = `<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>`;

/** Sheet Big saved at 150% with a frozen row and column and a box over C5:D8, Plain at the usual zoom, and Bare with no headings. */
async function book(): Promise<Uint8Array> {
	const view = (attrs: string, inner = "") => `<sheetViews><sheetView${attrs} workbookViewId="0">${inner}</sheetView></sheetViews>`;
	const b = await smallBook({ Big: view(` zoomScale="150" zoomScaleNormal="150"`, PANE) + COLS + ROWS, Plain: COLS + ROWS, Bare: view(` showRowColHeaders="0"`) + COLS + ROWS });
	return insertShape(b, "Big", { row: 5, col: 3 }, { kind: "rect", text: "Box", fill: "#4472c4", outline: null }, parseXml, serialize);
}

describe("a sheet's zoom and headings", function () {
	let data = "";

	before(async function () {
		data = b64(await book());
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
			w.__open = async (data: string, sheet: string) => {
				const file = app.vault.getFileByPath("View.xlsx") ?? await app.vault.createBinary("View.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
				await app.workspace.openLinkText(`View.xlsx#${sheet}!A1`, "", false);
				const view = app.workspace.getMostRecentLeaf()!.view as any;
				await w.__until(() => view.contentEl.querySelector("td[data-ref=A1]"));
				await w.__ingotSettle(500);
				return { file, view, root: view.contentEl as HTMLElement };
			};
			w.__menu = async (root: HTMLElement, ref: string, title: string) => {
				const td = root.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
				td.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
				td.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 100, clientY: 100 }));
				const item = await w.__until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === title));
				item.click();
			};
		});
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("opens a sheet at the zoom it was saved at, with drawings and frozen cells in line, and doesn't write to the file", async function () {
		const r = await browser.executeObsidian(async ({ obsidian }, data) => {
			const w = window as any;
			const measure = (root: HTMLElement) => {
				const at = (s: string) => root.querySelector<HTMLElement>(s)!.getBoundingClientRect();
				const c5 = at("td[data-ref=C5]"), b2 = at("td[data-ref=B2]"), box = root.querySelector<HTMLElement>(".ingot-picture:not(.ingot-chart-pane)")?.getBoundingClientRect();
				return {
					width: c5.width, height: c5.height, font: parseFloat(getComputedStyle(root.querySelector("td[data-ref=B2]")!).fontSize),
					headGap: Math.abs(root.querySelectorAll<HTMLElement>("thead tr:first-child > *")[2]!.getBoundingClientRect().left - b2.left),
					box: box ? { dx: box.left - c5.left, dy: box.top - c5.top, w: box.width } : null,
				};
			};
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open(data, "Plain");
			const mtime = file.stat.mtime, plain = measure(root);
			await w.__open(data, "Big");
			const big = measure(root), opened = view.zoom;
			// Scrolled to a far cell by a link: it's on screen, below the frozen row.
			await view.app.workspace.openLinkText("View.xlsx#Big!B55", "", false);
			await w.__ingotSettle(500);
			const far = root.querySelector<HTMLElement>("td[data-ref=B55]")!.getBoundingClientRect(), wrap = root.querySelector<HTMLElement>(".ingot-grid-wrap")!.getBoundingClientRect();
			const a1 = root.querySelector<HTMLElement>("td[data-ref=A1]")!.getBoundingClientRect();
			const hit = document.elementFromPoint(far.left + far.width / 2, far.top + far.height / 2)?.closest("td")?.getAttribute("data-ref");
			return { phone: obsidian.Platform.isPhone, plain, big, opened, shown: far.top >= a1.bottom - 1 && far.bottom <= wrap.bottom + 1, frozen: a1.top >= wrap.top - 1 && a1.top < wrap.top + 60, hit, same: file.stat.mtime === mtime };
		}, data);
		// A phone keeps it within 125%.
		const zoom = r.phone ? 1.25 : 1.5;
		expect(r.opened).toBe(zoom);
		expect(Math.abs(r.big.width / r.plain.width - zoom)).toBeLessThan(0.03);
		expect(Math.abs(r.big.height / r.plain.height - zoom)).toBeLessThan(0.08);
		expect(Math.abs(r.big.font / r.plain.font - zoom)).toBeLessThan(0.03);
		expect(r.big.headGap).toBeLessThan(1.5);
		expect(Math.abs(r.big.box!.dx)).toBeLessThan(2);
		expect(Math.abs(r.big.box!.dy)).toBeLessThan(2);
		expect(Math.abs(r.big.box!.w - 192 * zoom)).toBeLessThan(2);
		expect([r.shown, r.frozen, r.hit, r.same]).toEqual([true, true, "B55", true]);
	});

	it("drags a drawing by the sheet's own pixels at a zoom, and Zoom in the cell menu is saved in the file, but not from a phone", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const w = window as any;
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open(data, "Big");
			const box = () => root.querySelector<HTMLElement>(".ingot-picture:not(.ingot-chart-pane)")!;
			const fire = (el: Element, type: string, x: number, y: number) => el.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", button: 0, clientX: x, clientY: y }));
			const zoom = view.zoom, before = { ...view.pictures[0].from };
			const at = box().getBoundingClientRect(), x = at.left + 20, y = at.top + 20;
			fire(box(), "pointerdown", x, y);
			fire(box(), "pointermove", x + 10 * zoom, y + 5 * zoom);
			fire(box(), "pointermove", x + 20 * zoom, y + 10 * zoom);
			fire(box(), "pointerup", x + 20 * zoom, y + 10 * zoom);
			await w.__until(() => view.pictures[0].from.x !== before.x);
			await w.__ingotSettle(500);
			const moved = { ...view.pictures[0].from }, mtime = file.stat.mtime;
			await w.__menu(root, "B3", "Zoom…");
			const pick = await w.__until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === "75%"));
			pick.click();
			await w.__until(() => view.zoom === 0.75);
			await w.__ingotSettle(500);
			const out = { before, moved, zoom: view.zoom, same: file.stat.mtime === mtime, saved: Array.from(new Uint8Array(await app.vault.readBinary(file))) };
			if (out.same) return { ...out, phone: true, undone: 1.5 };
			view.undoRedo(false);
			await w.__until(() => view.zoom === 1.5);
			return { ...out, phone: false, undone: view.zoom };
		}, data);
		expect(r.before).toEqual({ col: 3, row: 5, x: 0, y: 0 });
		expect(r.moved).toEqual({ col: 3, row: 5, x: 20, y: 10 });
		const phone = await browser.executeObsidian(({ obsidian }) => obsidian.Platform.isPhone);
		expect([r.zoom, r.phone, r.undone]).toEqual([0.75, phone, 1.5]);
		expect(await (await JSZip.loadAsync(new Uint8Array(r.saved as number[]))).file("xl/worksheets/sheet1.xml")!.async("string")).toContain(`zoomScale="${phone ? 150 : 75}"`);
	});

	it("hides the headings of a sheet that has them off, and shows and hides them from the cell menu, saved in the file", async function () {
		const r = await browser.executeObsidian(async ({ app, plugins }, data) => {
			const w = window as any;
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open(data, "Bare");
			const seen = () => {
				const head = root.querySelector<HTMLElement>("thead tr:first-child > *:nth-child(2)")!.getBoundingClientRect(), num = root.querySelector<HTMLElement>("tbody tr[data-row='3'] > *:first-child")!.getBoundingClientRect();
				return head.height > 4 && num.width > 4;
			};
			const saved = async () => {
				await (plugins as any).ingot.editor.idle();
				await w.__ingotSettle(300);
				return Array.from(new Uint8Array(await app.vault.readBinary(file)));
			};
			const out: Record<string, unknown> = {}, mtime = file.stat.mtime;
			out.opened = seen();
			// The cells start at the grid's edge, and can still be selected.
			const td = root.querySelector<HTMLElement>("td[data-ref=B3]")!, a = root.querySelector<HTMLElement>("td[data-ref=A3]")!.getBoundingClientRect();
			out.edge = a.left - root.querySelector<HTMLElement>("table.ingot-grid")!.getBoundingClientRect().left;
			const b = td.getBoundingClientRect();
			out.hit = document.elementFromPoint(b.left + b.width / 2, b.top + b.height / 2)?.closest("td")?.getAttribute("data-ref");
			out.untouched = file.stat.mtime === mtime;
			await w.__menu(root, "B3", "Show headings");
			await w.__until(seen);
			out.shown = seen();
			out.shownFile = await saved();
			await w.__menu(root, "B3", "Hide headings");
			await w.__until(() => !seen());
			out.hidden = !seen();
			out.hiddenFile = await saved();
			out.other = !view.workbook.sheets[1].headingsOff;
			return out;
		}, data);
		const sheet = async (bytes: unknown) => (await JSZip.loadAsync(new Uint8Array(bytes as number[]))).file("xl/worksheets/sheet3.xml")!.async("string");
		expect([r.opened, r.hit, r.untouched, r.shown, r.hidden, r.other]).toEqual([false, "B3", true, true, true, true]);
		expect(r.edge as number).toBeLessThan(3);
		expect(await sheet(r.shownFile)).not.toContain("showRowColHeaders");
		expect(await sheet(r.hiddenFile)).toContain(`showRowColHeaders="0"`);
	});
});
