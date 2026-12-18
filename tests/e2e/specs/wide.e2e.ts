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

async function book(): Promise<string> {
	const rows: string[] = [];
	for (let r = 1; r <= ROWS; r++) {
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
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" xSplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetData>${rows.join("")}</sheetData></worksheet>`);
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
			for (let i = 0; i < 100; i++) wrap().dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
			await (window as any).__ingotSettle(300);
			const walked = td(`${right}2`)?.hasClass("is-highlighted") ?? false;
			const scrolled = wrap().scrollLeft;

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
			return { openMs, drawn, farDrawnAtFirst, tableWidth, widthAfter, farText, farHead, frozenA, aLeft, walked, scrolled, saved: btoa(b64) };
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
		expect(r.scrolled).toBeGreaterThan(1000);
		expect(r.openMs).toBeLessThan(5000);
		const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;
		const wb = await readWorkbook(Buffer.from(r.saved, "base64"), parseXml);
		expect(wb.sheets[0]!.cells.get(`${right}2`)?.value).toBe(7);
		expect(wb.sheets[0]!.cells.get(`${far}60`)?.value).toBe(60000 + COLS);
	});
});
