// Pictures over the cells, and Excel hyperlinks, in a real Obsidian.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";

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
});
