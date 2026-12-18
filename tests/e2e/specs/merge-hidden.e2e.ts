// Merged cells drawn as one, and hidden rows, columns and sheets left out, in a real Obsidian; Hide saves into the file.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import JSZip from "jszip";

async function book(): Promise<string> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const ws = "xl/worksheets/sheet1.xml", wb = "xl/workbook.xml";
	let x = await zip.file(ws)!.async("string");
	// H2:H4 with row 3 hidden, and I1 adding up the rows that show.
	const put = (row: number, cell: string) => { x = x.replace(new RegExp(`(<row r="${row}"[^>]*>[\\s\\S]*?)</row>`), `$1${cell}</row>`); };
	put(1, '<c r="I1"><f>SUBTOTAL(109,H2:H4)</f><v>30</v></c>');
	put(2, '<c r="H2"><v>10</v></c>');
	put(3, '<c r="H3"><v>1000</v></c>');
	put(4, '<c r="H4"><v>20</v></c>');
	x = x.replace(/<row r="3"/, '<row r="3" hidden="1"').replace(/<sheetData/, '<cols><col min="3" max="3" width="12" hidden="1" customWidth="1"/></cols><sheetData').replace(/<\/sheetData>/, '</sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>');
	zip.file(ws, x);
	zip.file(wb, (await zip.file(wb)!.async("string")).replace(/(<sheet [^>]*name="Summary")/, '$1 state="hidden"'));
	return (await zip.generateAsync({ type: "nodebuffer" })).toString("base64");
}

describe("merged cells and hidden rows, columns and sheets", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("draws a merge as one cell, leaves hidden ones out, and saves Hide into the file", async function () {
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Merged.xlsx", bytes.buffer);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const el = () => view.contentEl as HTMLElement;
			const td = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			await until(() => td("A2")?.innerText.trim());
			await until(() => td("A1")?.querySelector<HTMLElement>(".ingot-merge-box")?.style.width);
			const head = (i: number) => (el().querySelector("thead tr")!.children[i] as HTMLElement).getBoundingClientRect().width;
			const box = td("A1")!.querySelector<HTMLElement>(".ingot-merge-box")!;
			const out: Record<string, unknown> = {
				boxText: box.innerText.trim(),
				boxWidth: Math.round(box.getBoundingClientRect().width),
				spanWidth: Math.round(head(1) + head(2)),
				coverText: td("B1")!.innerText.trim(),
				coverClass: td("B1")!.classList.contains("ingot-merge-cover"),
				row3Height: td("A3")!.getBoundingClientRect().height,
				colCWidth: Math.round(td("C2")!.getBoundingClientRect().width),
				tabs: [...el().querySelectorAll(".ingot-tab")].map((t) => (t as HTMLElement).innerText),
			};
			td("B1")!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			td("B1")!.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, pointerType: "mouse", button: 0 }));
			await (window as any).__ingotSettle(200);
			out.selected = view.highlight;
			await view.hideLines(view.workbook.sheets[0], "row", [2], true);
			out.row2Hidden = await until(() => td("A2")?.getBoundingClientRect().height === 0);
			out.subtotal = await until(() => td("I1")?.innerText.trim() === "20") ? "20" : td("I1")?.innerText.trim();
			// Phones have undo and redo buttons; a desktop has Ctrl+Z, and the commands.
			const undo = el().querySelector<HTMLElement>(".ingot-undo");
			out.undoButton = !!undo;
			if (undo) {
				undo.click();
				out.undone = await until(() => (td("A2")?.getBoundingClientRect().height ?? 0) > 0);
				el().querySelector<HTMLElement>(".ingot-redo")!.click();
				out.redone = await until(() => td("A2")?.getBoundingClientRect().height === 0);
			}
			out.saved = new Uint8Array(await app.vault.readBinary(file)).length;
			return out;
		}, await book());
		expect(r.boxText).toBe("Category");
		expect(Math.abs((r.boxWidth as number) - (r.spanWidth as number))).toBeLessThanOrEqual(2);
		expect(r.coverText).toBe("");
		expect(r.coverClass).toBe(true);
		expect(r.row3Height).toBe(0);
		expect(r.colCWidth).toBeLessThanOrEqual(1);
		expect(r.tabs).toEqual(["Budget"]);
		expect(r.selected).toBe("A1");
		expect(r.row2Hidden).toBe(true);
		expect(r.subtotal).toBe("20");
		const mobile = !String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop").startsWith("desktop");
		expect(r.undoButton).toBe(mobile);
		if (mobile) {
			expect(r.undone).toBe(true);
			expect(r.redone).toBe(true);
		}
		const saved = await JSZip.loadAsync(Buffer.from(await browser.executeObsidian(async ({ app }) => {
			const b = new Uint8Array(await app.vault.adapter.readBinary("Merged.xlsx"));
			let s = "";
			for (const x of b) s += String.fromCharCode(x);
			return btoa(s);
		}), "base64"));
		expect(await saved.file("xl/worksheets/sheet1.xml")!.async("string")).toMatch(/<row r="2"[^>]*hidden="1"/);
	});
});
