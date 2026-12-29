// A wide sheet (400 columns) in a real Obsidian: only the columns in view are drawn, scrolling sideways draws the rest,
// the arrow keys walk past what's drawn, and an edit far to the right is saved.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
import { readWorkbook } from "../../../src/xlsx";

const COLS = 400, ROWS = 60;
const colName = (n: number) => {
	let s = "";
	for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
	return s;
};

async function book(ROWS_: number = ROWS, merges: string[] = []): Promise<string> {
	const rows: string[] = [];
	for (let r = 1; r <= ROWS_; r++) {
		const cells: string[] = [];
		for (let c = 1; c <= COLS; c++) cells.push(`<c r="${colName(c)}${r}"><v>${r * 1000 + c}</v></c>`);
		rows.push(`<row r="${r}">${cells.join("")}</row>`);
	}
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"><sheets><sheet name="Wide" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" xSplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>${merges.length ? '<cols><col min="110" max="110" width="40" customWidth="1"/></cols>' : ""}<sheetData>${rows.join("")}</sheetData>${merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : ""}</worksheet>`);
	return (await zip.generateAsync({ type: "nodebuffer" })).toString("base64");
}

describe("wide sheets", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("draws only the columns in view, and the rest as it scrolls sideways", async function () {
		await browser.setTimeout({ script: 120000 });
		const far = colName(COLS), right = colName(102);
		const r = await browser.executeObsidian(async ({ app }, book, far, right) => {
			const until = async <T>(get: () => T, ms = 15000): Promise<T> => {
				for (let t = 0; t < ms; t += 50) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(50);
				}
				return get();
			};
			const file = await app.vault.createBinary("Wide.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const t0 = performance.now();
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const el = () => (leaf.view as any).contentEl as HTMLElement;
			const td = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref="${ref}"]`);
			const wrap = () => el().querySelector<HTMLElement>(".ingot-grid-wrap")!;
			await until(() => td("B2")?.innerText.trim());
			const openMs = performance.now() - t0;
			const drawn = el().querySelectorAll("td[data-ref]").length;
			const farDrawnAtFirst = !!td(`${far}2`);
			const tableWidth = el().querySelector<HTMLElement>("table.ingot-grid")!.getBoundingClientRect().width;

			// Scrolled to the far right: the last column is drawn, with its letters, and the frozen column A stays.
			wrap().scrollLeft = wrap().scrollWidth;
			const farText = await until(() => td(`${far}5`)?.innerText.trim());
			const farHead = Array.from(el().querySelectorAll("thead th")).some((th) => th.textContent === far);
			const frozenA = td("A5")?.hasClass("is-frozen-col") ?? false;
			const aLeft = td("A5")!.getBoundingClientRect().left - wrap().getBoundingClientRect().left;
			const widthAfter = el().querySelector<HTMLElement>("table.ingot-grid")!.getBoundingClientRect().width;

			// Back to the left, then the arrow keys walk 100 columns right, past what was drawn.
			wrap().scrollLeft = 0;
			await until(() => td("B2"));
			td("B2")!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, pointerType: "mouse" }));
			// Drawing more columns redraws every row, so that's done a few columns at a time.
			let redraws = 0, row = td("B2")!.parentElement;
			for (let i = 0; i < 100; i++) {
				wrap().dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
				const now = el().querySelector<HTMLElement>('tr[data-row="2"]');
				if (now !== row) redraws++;
				row = now;
			}
			await (window as any).__ingotSettle(300);
			const walked = td(`${right}2`)?.hasClass("is-highlighted") ?? false;
			const scrolled = wrap().scrollLeft;

			// Escape lets go of a range whose first cell is no longer drawn.
			const press = (key: string, more = {}) => wrap().dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, ...more }));
			for (let i = 0; i < 60; i++) press("ArrowRight", { shiftKey: true });
			const shaded = el().querySelectorAll(".is-in-range").length, startGone = !td(`${right}2`);
			press("Escape");
			const escaped = [shaded > 0, startGone, el().querySelectorAll(".is-in-range").length, el().querySelector(".ingot-ref")?.textContent];
			(leaf.view as any).reveal(2, "nearest", 102);

			// Typing there saves.
			wrap().dispatchEvent(new KeyboardEvent("keydown", { key: "7", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "7";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await until(() => td(`${right}2`)?.innerText.trim() === "7");
			await (window as any).__ingotSettle(1500);
			const saved = new Uint8Array(await app.vault.readBinary(file));
			let b64 = "";
			for (let i = 0; i < saved.length; i += 0x8000) b64 += String.fromCharCode(...saved.subarray(i, i + 0x8000));
			return { openMs, drawn, farDrawnAtFirst, tableWidth, widthAfter, farText, farHead, frozenA, aLeft, walked, escaped, redraws, scrolled, saved: btoa(b64) };
		}, await book(), far, right);
		expect(r.farDrawnAtFirst).toBe(false);
		expect(r.drawn).toBeLessThan(ROWS * 80);
		expect(r.tableWidth).toBeGreaterThan(COLS * 40);
		expect(Math.abs(r.widthAfter - r.tableWidth)).toBeLessThanOrEqual(2);
		expect(r.farText).toBe(String(5000 + COLS));
		expect(r.farHead).toBe(true);
		expect(r.frozenA).toBe(true);
		expect(r.aLeft).toBeLessThan(60);
		expect(r.walked).toBe(true);
		expect(r.escaped).toEqual([true, true, 0, `Wide!${right}2`]);
		expect(r.redraws).toBeGreaterThan(0);
		expect(r.redraws).toBeLessThan(30);
		expect(r.scrolled).toBeGreaterThan(1000);
		expect(r.openMs).toBeLessThan(5000);
		const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
		const wb = await readWorkbook(Buffer.from(r.saved, "base64"), parseXml);
		expect(wb.sheets[0]!.cells.get(`${right}2`)?.value).toBe(7);
		expect(wb.sheets[0]!.cells.get(`${far}60`)?.value).toBe(60000 + COLS);
	});

	it("shows merged cells whose first cell is far out of view, and types into them", async function () {
		await browser.setTimeout({ script: 120000 });
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const until = async <T>(get: () => T, ms = 15000): Promise<T> => {
				for (let t = 0; t < ms; t += 50) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(50);
				}
				return get();
			};
			const file = await app.vault.createBinary("Wide merges.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const el = () => (leaf.view as any).contentEl as HTMLElement;
			const td = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref="${ref}"]`);
			const wrap = () => el().querySelector<HTMLElement>(".ingot-grid-wrap")!;
			// The boxes showing a merge's contents, and where each lies in the sheet, whatever's scrolled.
			const boxes = (text: string) => Array.from(el().querySelectorAll<HTMLElement>(".ingot-merge-box")).filter((b) => b.textContent!.trim() === text).map((b) => {
				const at = b.getBoundingClientRect(), from = wrap().getBoundingClientRect();
				return [at.left - from.left + wrap().scrollLeft, at.top - from.top + wrap().scrollTop, at.width, at.height].map(Math.round);
			});
			const settle = () => (window as any).__ingotSettle(200);
			await until(() => boxes("5002")[0]?.[2]! > 1000);
			await settle();
			const wide0 = boxes("5002"), tall0 = boxes("10004");
			wrap().scrollLeft = 7000;
			await until(() => !td("B5"));
			await settle();
			const wide1 = boxes("5002");
			wrap().scrollLeft = 0;
			await until(() => td("B5"));
			await settle();
			const wide2 = boxes("5002");
			wrap().scrollTop = 3000;
			await until(() => !td("D10"));
			await settle();
			const tall1 = boxes("10004");
			wrap().scrollTop = 0;
			await until(() => td("D10"));
			// Typing into the wide one from its far part.
			wrap().scrollLeft = 7000;
			await until(() => !td("B5"));
			await settle();
			const cover = Array.from(el().querySelectorAll<HTMLElement>('tr[data-row="5"] td.ingot-merge-cover')).at(-3)!;
			cover.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, pointerType: "mouse" }));
			const picked = el().querySelector(".ingot-ref")?.textContent ?? "", lit = !!el().querySelector("td.is-highlighted > .ingot-merge-box");
			wrap().dispatchEvent(new KeyboardEvent("keydown", { key: "9", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input");
			if (input) {
				input.value = "9";
				input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			}
			await until(() => boxes("9").length);
			await (window as any).__ingotSettle(1000);
			const saved = new Uint8Array(await app.vault.readBinary(file));
			let b64 = "";
			for (let i = 0; i < saved.length; i += 0x8000) b64 += String.fromCharCode(...saved.subarray(i, i + 0x8000));
			return { wide0, wide1, wide2, tall0, tall1, picked, lit, typed: boxes("9").length, saved: btoa(b64) };
		}, await book(300, ["B5:GR5", "D10:E200"]));
		console.log(JSON.stringify({ ...r, saved: "" }));
		const near = (a: number[][], b: number[][]) => {
			expect([a.length, b.length]).toEqual([1, 1]);
			for (let i = 0; i < 4; i++) expect(Math.abs(a[0]![i]! - b[0]![i]!)).toBeLessThanOrEqual(2);
		};
		near(r.wide1, r.wide0);
		near(r.wide2, r.wide0);
		near(r.tall1, r.tall0);
		expect(r.picked).toBe("Wide!B5");
		expect(r.lit).toBe(true);
		expect(r.typed).toBe(1);
		const wb = await readWorkbook(Buffer.from(r.saved, "base64"), (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document);
		expect(wb.sheets[0]!.cells.get("B5")?.value).toBe(9);
	});
});
