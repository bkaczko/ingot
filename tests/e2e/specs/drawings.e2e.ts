// Charts and pictures on a sheet, in a real Obsidian: picked, moved, resized, deleted and inserted, by mouse and finger.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { decodePng } from "../png";
import { readFileSync } from "fs";

const b64 = (f: string) => readFileSync(`tests/fixtures/${f}`).toString("base64");
const drawingOf = async (bytes: number[]) => (await JSZip.loadAsync(new Uint8Array(bytes))).file("xl/drawings/drawing1.xml")?.async("string") ?? null;

describe("charts and pictures", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("picks a picture, moves and resizes it by mouse, deletes it, and undo brings it back", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Picture.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const root = view.contentEl as HTMLElement;
			const pic = () => root.querySelector<HTMLElement>(".ingot-chart.ingot-picture:not(.ingot-chart-pane)");
			await until(() => pic()?.querySelector("img")?.complete);
			const saved = async () => Array.from(new Uint8Array(await app.vault.readBinary(file)));
			const fire = (el: Element, type: string, x: number, y: number, o: PointerEventInit = {}) => el.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", button: 0, clientX: x, clientY: y, ...o }));
			const out: Record<string, unknown> = {};

			// A click picks it: a frame with eight handles.
			let box = pic()!.getBoundingClientRect();
			fire(pic()!, "pointerdown", box.left + 20, box.top + 20);
			fire(pic()!, "pointerup", box.left + 20, box.top + 20);
			out.picked = [pic()!.hasClass("is-picked"), pic()!.querySelectorAll(".ingot-object-handle").length];

			// Dragged one column right and one row down, as tall as it's drawn.
			const down = root.querySelector<HTMLElement>("tr[data-row='2']")!.getBoundingClientRect().height;
			const mtime = file.stat.mtime;
			fire(pic()!, "pointerdown", box.left + 20, box.top + 20);
			fire(pic()!, "pointermove", box.left + 52, box.top + 30);
			fire(pic()!, "pointermove", box.left + 84, box.top + 20 + down);
			fire(pic()!, "pointerup", box.left + 84, box.top + 20 + down);
			await until(() => file.stat.mtime !== mtime && view.pictures?.[0]?.from?.col === 4);
			out.moved = view.pictures[0].from;
			out.movedFile = await saved();
			out.stillPicked = !!(await until(() => pic()?.hasClass("is-picked")));

			// The bottom right handle, 100 pixels right: a picture keeps its shape.
			box = pic()!.getBoundingClientRect();
			const handle = pic()!.querySelector<HTMLElement>(".ingot-object-handle.is-se")!;
			fire(handle, "pointerdown", box.right - 2, box.bottom - 2);
			fire(handle, "pointermove", box.right + 98, box.bottom - 2);
			fire(handle, "pointerup", box.right + 98, box.bottom - 2);
			await until(() => view.pictures?.[0]?.width === 300);
			out.size = [view.pictures[0].width, view.pictures[0].height];

			// Delete deletes it; undo brings it back.
			const grid = root.querySelector<HTMLElement>(".ingot-grid-wrap")!;
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
			await until(() => view.pictures?.length === 0 && !pic());
			out.deleted = view.pictures.length;
			out.deletedFile = await saved();
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, metaKey: true, bubbles: true }));
			await until(() => view.pictures?.length === 1 && pic());
			out.undone = view.pictures.length;

			// A click on a cell lets it go.
			fire(pic()!, "pointerdown", pic()!.getBoundingClientRect().left + 5, pic()!.getBoundingClientRect().top + 5);
			fire(pic()!, "pointerup", pic()!.getBoundingClientRect().left + 5, pic()!.getBoundingClientRect().top + 5);
			const a1 = root.querySelector<HTMLElement>("td[data-ref=A1]")!;
			fire(a1, "pointerdown", a1.getBoundingClientRect().left + 2, a1.getBoundingClientRect().top + 2);
			out.letGo = !pic()!.hasClass("is-picked");
			return out;
		}, b64("picture.xlsx"));
		expect(r.picked).toEqual([true, 8]);
		expect(r.moved).toEqual({ col: 4, row: 3, x: 8, y: 5 });
		expect(await drawingOf(r.movedFile as number[])).toMatch(/<xdr:from><xdr:col>3<\/xdr:col><xdr:colOff>76200<\/xdr:colOff><xdr:row>2<\/xdr:row><xdr:rowOff>47625<\/xdr:rowOff><\/xdr:from>/);
		expect(r.stillPicked).toBe(true);
		expect(r.size).toEqual([300, 120]);
		expect(r.deleted).toBe(0);
		expect(await drawingOf(r.deletedFile as number[])).toBeNull();
		expect(r.undone).toBe(1);
		expect(r.letGo).toBe(true);
	});

	it("a finger taps a chart to pick it and drags it; its menu deletes it", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Budget.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const root = view.contentEl as HTMLElement;
			const chart = () => root.querySelector<HTMLElement>(".ingot-chart.is-movable:not(.ingot-picture)");
			await until(() => chart()?.querySelector("svg:not(.svg-icon)"));
			const touch = (el: Element, type: string, x: number, y: number) => el.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: 7, pointerType: "touch", isPrimary: true, clientX: x, clientY: y }));
			const out: Record<string, unknown> = {};
			const box = chart()!.getBoundingClientRect();
			// A swipe over it doesn't pick it; a tap does.
			touch(chart()!, "pointerdown", box.left + 40, box.top + 40);
			touch(chart()!, "pointerup", box.left + 40, box.top + 140);
			out.swiped = chart()!.hasClass("is-picked");
			touch(chart()!, "pointerdown", box.left + 40, box.top + 40);
			touch(chart()!, "pointerup", box.left + 41, box.top + 41);
			out.tapped = chart()!.hasClass("is-picked");
			out.touchAction = getComputedStyle(chart()!).touchAction;
			// Picked, a finger drags it one column right.
			const mtime = file.stat.mtime;
			touch(chart()!, "pointerdown", box.left + 40, box.top + 40);
			touch(chart()!, "pointermove", box.left + 70, box.top + 40);
			touch(chart()!, "pointermove", box.left + 104, box.top + 40);
			touch(chart()!, "pointerup", box.left + 104, box.top + 40);
			await until(() => file.stat.mtime !== mtime && view.charts?.list?.[0]?.anchor === "H2");
			out.anchor = view.charts.list[0].anchor;
			// Its menu button: Delete.
			const more = await until(() => chart()?.querySelector<HTMLElement>(".ingot-object-more"));
			more!.click();
			const item = await until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === "Delete"));
			out.menu = Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).map((i) => i.textContent?.trim());
			item!.click();
			await until(() => !chart() && view.charts?.list?.length === 0);
			out.left = root.querySelectorAll(".ingot-chart").length;
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return out;
		}, b64("openpyxl-budget.xlsx"));
		expect(r.swiped).toBe(false);
		expect(r.tapped).toBe(true);
		expect(r.touchAction).toBe("none");
		expect(r.anchor).toBe("H2");
		expect(r.menu).toEqual(["Delete", "Bring to front", "Send to back"]);
		expect(r.left).toBe(0);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved as number[]));
		expect(zip.file("xl/charts/chart1.xml")).toBeNull();
	});

	it("inserts a picture from the vault at the selected cell", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			// A 40 by 30 picture to insert.
			const canvas = document.createElement("canvas");
			canvas.width = 40;
			canvas.height = 30;
			canvas.getContext("2d")!.fillRect(0, 0, 40, 30);
			const png = await new Promise<Blob>((done) => canvas.toBlob((b) => done(b!), "image/png"));
			if (!app.vault.getAbstractFileByPath("Pictures")) await app.vault.createFolder("Pictures");
			await app.vault.createBinary("Pictures/dot.png", await png.arrayBuffer());
			const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Budget.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const root = view.contentEl as HTMLElement;
			await until(() => root.querySelector("td[data-ref=B9]"));
			const b9 = root.querySelector<HTMLElement>("td[data-ref=B9]")!;
			b9.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			b9.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 200, clientY: 200 }));
			const item = await until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === "Insert picture"));
			item!.click();
			const choice = await until(() => Array.from(document.querySelectorAll<HTMLElement>(".prompt .suggestion-item")).find((i) => i.textContent?.includes("dot.png")));
			choice!.click();
			await until(() => view.pictures?.length === 1);
			const p = view.pictures[0];
			return { from: p.from, size: [p.width, p.height], shown: !!root.querySelector(".ingot-picture img"), saved: Array.from(new Uint8Array(await app.vault.readBinary(file))) };
		}, b64("openpyxl-budget.xlsx"));
		expect(r.from).toEqual({ col: 2, row: 9, x: 0, y: 0 });
		expect(r.size).toEqual([40, 30]);
		expect(r.shown).toBe(true);
		const zip = await JSZip.loadAsync(new Uint8Array(r.saved as number[]));
		expect(zip.file("xl/media/image1.png")).not.toBeNull();
		expect(await zip.file("xl/drawings/drawing1.xml")!.async("string")).toMatch(/<(?:xdr:)?twoCellAnchor [^>]*editAs="oneCell"><(?:xdr:)?from><(?:xdr:)?col>1<\/(?:xdr:)?col><(?:xdr:)?colOff>0<\/(?:xdr:)?colOff><(?:xdr:)?row>8<\/(?:xdr:)?row>/);
	});

	it("shows a picture placed past the cells in use", async function () {
		const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/picture.xlsx"));
		const drawing = await zip.file("xl/drawings/drawing1.xml")!.async("string");
		zip.file("xl/drawings/drawing1.xml", drawing.replace(/<xdr:col>\d+</g, "<xdr:col>30<").replace(/<xdr:row>\d+</g, "<xdr:row>90<"));
		const shown = await browser.executeObsidian(async ({ app }, data) => {
			const file = await app.vault.createBinary("Far.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
			await app.workspace.getLeaf(false).openFile(file);
			const pic = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-picture img");
			for (let t = 0; t < 100 && !pic()?.offsetWidth; t++) await (window as any).__ingotSettle(100);
			return [pic()?.offsetWidth, pic()?.offsetHeight];
		}, Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64"));
		expect(shown).toEqual([200, 80]);
	});

	it("refuses to move a picture on a sheet that protects its objects", async function () {
		const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/picture.xlsx"));
		const sheet = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		zip.file("xl/worksheets/sheet1.xml", sheet.replace("<pageMargins", `<sheetProtection sheet="1" objects="1"/><pageMargins`));
		const book = Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Locked.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const root = view.contentEl as HTMLElement;
			const pic = () => root.querySelector<HTMLElement>(".ingot-chart.ingot-picture:not(.ingot-chart-pane)");
			await until(() => pic()?.querySelector("img")?.complete);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const before = pic()!.getBoundingClientRect();
			const fire = (type: string, x: number) => pic()!.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", button: 0, clientX: x, clientY: before.top + 10 }));
			fire("pointerdown", before.left + 10);
			fire("pointermove", before.left + 60);
			fire("pointerup", before.left + 60);
			await (window as any).__ingotSettle(300);
			return { notice: document.querySelector(".notice")?.textContent ?? "", back: Math.round(pic()!.getBoundingClientRect().left - before.left) };
		}, book);
		expect(r.notice).toContain("This sheet is protected");
		expect(r.back).toBe(0);
	});

	it("shows and prints a photo taken turned the right way up, and saves what's being typed when Obsidian quits", async function () {
		const r = await browser.executeObsidian(async ({ app, obsidian }, book, photo) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const raw = (s: string) => Uint8Array.from(atob(s), (ch) => ch.charCodeAt(0)).buffer;
			await app.vault.createBinary("photo.jpg", raw(photo));
			const file = await app.vault.createBinary("Photo.xlsx", raw(book));
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const root = view.contentEl as HTMLElement;
			const a1 = await until(() => root.querySelector<HTMLElement>("td[data-ref=A1]"));
			a1!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			a1!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 200, clientY: 200 }));
			(await until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === "Insert picture")))!.click();
			(await until(() => Array.from(document.querySelectorAll<HTMLElement>(".prompt .suggestion-item")).find((i) => i.textContent?.includes("photo.jpg"))))!.click();
			const pic = await until(() => { const i = root.querySelector<HTMLImageElement>(".ingot-picture img"); return i?.complete && i.naturalWidth ? i : null; });
			const box = pic!.closest(".ingot-picture")!.getBoundingClientRect(), img = pic!.getBoundingClientRect();
			document.querySelectorAll(".notice").forEach((n) => n.remove());

			let printed: { box: number[]; img: number[]; transform: string } | null = null;
			if (!obsidian.Platform.isMobile) {
				const desc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow")!;
				Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", {
					configurable: true,
					get(this: HTMLIFrameElement) {
						const win = desc.get!.call(this) as Window | null;
						if (win && this.classList.contains("ingot-print-frame")) win.print = () => {
							const el = win.document.querySelector<HTMLElement>(".ingot-print-object img")!, b = el.parentElement!.getBoundingClientRect(), i = el.getBoundingClientRect();
							printed = { box: [b.width, b.height], img: [i.width, i.height, i.left - b.left, i.top - b.top], transform: el.style.transform };
						};
						return win;
					},
				});
				try {
					view.printSheet();
					await until(() => printed);
				} finally {
					Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", desc);
				}
			}
			// Dragged wider by the handle on its right, it fills the box as it goes; let go of, it's as it was.
			const shown = view.chartsShown.find((s: any) => s.kind === "picture"), grip = shown.el as HTMLElement;
			const fits = () => { const b = grip.getBoundingClientRect(), i = grip.querySelector("img")!.getBoundingClientRect(); return [b.width, b.height, i.width, i.height, i.left - b.left, i.top - b.top]; };
			const drag = (type: string, x: number) => grip.dispatchEvent(new PointerEvent(type, { bubbles: false, pointerId: 1, pointerType: "mouse", button: 0, clientX: x, clientY: 0 }));
			const start = new PointerEvent("pointerdown", { pointerId: 1, pointerType: "mouse", button: 0, clientX: 0, clientY: 0 });
			Object.defineProperty(start, "currentTarget", { value: grip });
			view.dragObject(shown, start, "e");
			drag("pointermove", 60);
			const dragged = fits();
			drag("pointercancel", 60);
			const back = fits();
			return { dragged, back, left: box.left, top: box.top, box: [box.width, box.height], img: [img.width, img.height, img.left - box.left, img.top - box.top], dpr: window.devicePixelRatio, printed: printed as { box: number[]; img: number[]; transform: string } | null, mobile: obsidian.Platform.isMobile };
		}, b64("ironcalc-budget.xlsx"), b64("photo-turned.jpg"));
		const near = (got: number[], want: number[]) => got.forEach((n, i) => expect(Math.abs(n - want[i]!)).toBeLessThan(1));
		near(r.box, [150, 300]);
		near(r.img, [150, 300, 0, 0]);
		near(r.dragged, [210, 300, 210, 300, 0, 0]);
		near(r.back, [150, 300, 150, 300, 0, 0]);
		if (!r.mobile) {
			near(r.printed!.box, [150, 300]);
			near(r.printed!.img, [150, 300, 0, 0]);
			expect(r.printed!.transform).toContain("rotate(90deg)");
		}
		// Red above blue, its yellow corner at the top right, as the photo was taken.
		const shot = decodePng(Buffer.from(await browser.takeScreenshot(), "base64"));
		const at = (x: number, y: number) => { const [a, b, c] = shot.px(Math.round((r.left + x) * r.dpr), Math.round((r.top + y) * r.dpr)); return a > 200 && b > 200 && c < 90 ? "yellow" : a > 150 && c < 90 ? "red" : c > 150 && a < 90 ? "blue" : `${a},${b},${c}`; };
		expect([at(60, 100), at(135, 30), at(60, 30), at(60, 200)]).toEqual(["red", "yellow", "red", "blue"]);

		const saved = await browser.executeObsidian(async ({ app }) => {
			const view = app.workspace.getLeaf(false).view as any, file = view.file;
			view.startEdit(view.workbook.sheets[view.sheetIndex], "H3", "typed as it quit");
			const typing = !!document.querySelector(".ingot-input");
			// Obsidian waits for what's been added here before it closes.
			const waits: Promise<unknown>[] = [];
			(app.workspace as any).trigger("quit", { add: (f: () => Promise<unknown>) => waits.push(f()), addPromise: (p: Promise<unknown>) => waits.push(p), isEmpty: () => !waits.length });
			await Promise.all(waits);
			return { typing, waited: waits.length, bytes: Array.from(new Uint8Array(await app.vault.adapter.readBinary(file.path))) };
		});
		expect(saved.typing).toBe(true);
		expect(saved.waited).toBeGreaterThan(0);
		const zip = await JSZip.loadAsync(new Uint8Array(saved.bytes));
		const parts = await Promise.all(Object.keys(zip.files).filter((f) => /sheet1\.xml$|sharedStrings\.xml$/.test(f)).map((f) => zip.file(f)!.async("string")));
		expect(parts.join("")).toContain("typed as it quit");
		expect(parts.join("")).toMatch(/<c r="H3"/);
	});
});
