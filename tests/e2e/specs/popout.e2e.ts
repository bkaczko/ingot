// A workbook in a pop-out window, in a real Obsidian: it draws and takes the mouse by itself, whatever the main window does.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { rowsXml, smallBook } from "../../small-book";

describe("a workbook in a pop-out window", function () {
	beforeEach(async function () {
		// Phones and tablets have no pop-out windows.
		if (await browser.executeObsidian(({ obsidian }) => obsidian.Platform.isMobile)) this.skip();
		await obsidianPage.resetVault();
	});

	it("draws rows as it scrolls while the main window is hidden, and ends a drag when the mouse is let go", async function () {
		const rows = rowsXml(Object.fromEntries(Array.from({ length: 3000 }, (_, i) => [i + 1, { A: `a${i + 1}`, B: i }])));
		const book = Buffer.from(await smallBook({ S: rows })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const until = async (get: () => unknown) => {
				for (let t = 0; t < 80 && !get(); t++) await new Promise((done) => setTimeout(done, 100));
				return !!get();
			};
			const file = await app.vault.createBinary("Popped.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.openPopoutLeaf();
			await leaf.openFile(file);
			const view = leaf.view as any, el = view.contentEl as HTMLElement, win = el.win;
			const cell = (ref: string) => el.querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const out: Record<string, unknown> = { popped: win !== window, drawn: await until(() => cell("A4")) };
			const send = (on: EventTarget, type: string) => on.dispatchEvent(new (win as any).PointerEvent(type, { bubbles: type !== "pointerenter", button: 0, pointerType: "mouse" }));
			const picked = () => `${view.highlight}:${view.extent}`;
			send(cell("A2")!, "pointerdown");
			const one = picked();
			send(cell("B3")!, "pointerenter");
			const dragged = picked();
			send(cell("B3")!, "pointerup");
			send(cell("B4")!, "pointerenter");
			out.drags = dragged !== one;
			out.letGo = picked() === dragged;
			const main = (window as any).electron.remote.getCurrentWindow();
			main.hide();
			try {
				out.hidden = await until(() => document.visibilityState === "hidden");
				await new Promise((done) => setTimeout(done, 1000)); // it may still draw a last frame
				const grid = view.gridEl as HTMLElement;
				grid.scrollTop = 20000;
				out.scrolled = await until(() => {
					const g = grid.getBoundingClientRect();
					return Array.from(el.querySelectorAll("tr[data-row]")).some((tr) => tr.getBoundingClientRect().top > g.top + 50 && tr.getBoundingClientRect().bottom < g.bottom);
				});
			} finally {
				main.show();
				leaf.detach();
			}
			return out;
		}, book);
		console.log(JSON.stringify(r));
		expect(r).toEqual({ popped: true, drawn: true, drags: true, letGo: true, hidden: true, scrolled: true });
	});

	it("draws what was waiting when it's moved back to the main window", async function () {
		const book = Buffer.from(await smallBook({ S: rowsXml(Object.fromEntries(Array.from({ length: 3000 }, (_, i) => [i + 1, { A: `a${i + 1}` }]))) })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const wait = (ms: number) => new Promise((done) => setTimeout(done, ms));
			const until = async (get: () => unknown) => {
				for (let t = 0; t < 80 && !get(); t++) await wait(100);
				return !!get();
			};
			const ws = app.workspace as any;
			const stay = ws.getLeaf("tab");
			await stay.openFile(await app.vault.create("Stay.md", "x"));
			const file = await app.vault.createBinary("Moved.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = ws.openPopoutLeaf();
			await leaf.openFile(file);
			const view = leaf.view, el = view.contentEl as HTMLElement;
			const cell = () => el.querySelector<HTMLElement>("td[data-ref=A1]");
			const out: Record<string, unknown> = { drawn: await until(cell), popped: el.win !== window };
			// As if its window drew no more frames once these were asked for.
			const win = el.win as any, ask = win.requestAnimationFrame;
			win.requestAnimationFrame = () => 1;
			const gone = cell()!.cloneNode(true) as HTMLElement; // a cell redrawn since
			view.shrinkText(gone, 0);
			view.layoutMergesSoon();
			view.gridEl.dispatchEvent(new win.Event("scroll"));
			out.waiting = [view.shrinking.size, !!view.mergeFrame, view.pending];
			win.requestAnimationFrame = ask;
			leaf.parent.removeChild(leaf);
			stay.parent.insertChild(0, leaf);
			ws.setActiveLeaf(leaf, { focus: true });
			out.back = await until(() => el.win === window);
			await until(() => !view.shrinking.size && !view.mergeFrame && !view.pending);
			out.left = [view.shrinking.size, !!view.mergeFrame, view.pending];
			leaf.detach();
			return out;
		}, book);
		console.log(JSON.stringify(r));
		expect(r).toEqual({ drawn: true, popped: true, waiting: [1, true, true], back: true, left: [0, false, false] });
	});
});
