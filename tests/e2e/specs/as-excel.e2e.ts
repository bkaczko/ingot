// Results that fill cells, checks by formula, whole columns, Shrink to fit and typing kept, in a real Obsidian.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { rowsXml, smallBook } from "../../small-book";

const STYLES = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment shrinkToFit="1"/></xf></cellXfs></styleSheet>';

async function book(): Promise<string> {
	const cells = rowsXml({ 1: { A: 3 }, 2: { A: 1 }, 3: { A: 2 } })
		.replace('<c r="A3"><v>2</v></c>', '<c r="A3"><v>2</v></c><c r="F3" s="1" t="inlineStr"><is><t>A very long text that cannot fit in its cell</t></is></c><c r="G3" t="inlineStr"><is><t>x</t></is></c>');
	const bytes = await smallBook({ S: `<cols><col min="6" max="6" width="10" customWidth="1"/></cols>${cells}<dataValidations count="1"><dataValidation type="custom" allowBlank="1" showErrorMessage="1" sqref="D1:D3"><formula1>D1&gt;A1</formula1></dataValidation></dataValidations>` }, {
		wbRels: [["rId9", "styles", "styles.xml"]], parts: { "xl/styles.xml": STYLES },
		types: '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
	});
	return Buffer.from(bytes).toString("base64");
}

describe("as in Excel", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("draws only the rows in view of a big sheet, wrapping text in the heights the file sets", async function () {
		const styles = STYLES.replace('<cellXfs count="2">', '<cellXfs count="3">').replace("</cellXfs>", '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>');
		const long = "Words that go on for much longer than one line of a column this wide, and then some more of them";
		const cells = (r: number) => "BCDEFGHIJKLMNO".split("").map((c) => `<c r="${c}${r}"><v>${r}</v></c>`).join("");
		const sheet = (wrapped: string, rows: number) => `<cols><col min="1" max="1" width="20" customWidth="1"/></cols><sheetData>${Array.from({ length: rows }, (_, i) => `<row r="${i + 1}"${i % 9 ? "" : wrapped}>${i % 9 ? "" : `<c r="A${i + 1}" s="2" t="inlineStr"><is><t>${long}</t></is></c>`}${cells(i + 1)}</row>`).join("")}</sheetData>`;
		const bytes = await smallBook({ Set: sheet(' ht="33" customHeight="1"', 250), Grows: sheet("", 120) }, {
			wbRels: [["rId9", "styles", "styles.xml"]], parts: { "xl/styles.xml": styles },
			types: '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
		});
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const file = await app.vault.createBinary("Big.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const el = (leaf.view as any).contentEl as HTMLElement, settle = (window as any).__ingotSettle;
			const row = (r: number) => el.querySelector<HTMLElement>(`tr[data-row="${r}"]`);
			const lines = (r: number) => {
				const td = row(r)!.querySelector<HTMLElement>("td")!, range = document.createRange();
				range.selectNodeContents(td);
				return new Set(Array.from(range.getClientRects()).filter((b) => b.width > 1).map((b) => Math.round(b.top))).size;
			};
			for (let i = 0; i < 100 && !row(10); i++) await settle(50);
			await settle(300);
			const set = { cells: el.querySelectorAll(".ingot-grid td").length < 3000, height: Math.round(row(10)!.offsetHeight), lines: lines(10) > 1 };
			const grid = el.querySelector<HTMLElement>(".ingot-grid-wrap")!;
			grid.scrollTop = 200 * row(3)!.offsetHeight;
			await settle(400);
			const box = grid.getBoundingClientRect(), shown = Array.from(grid.querySelectorAll<HTMLElement>("tbody tr[data-row]")).filter((t) => t.getBoundingClientRect().bottom > box.top + 60 && t.getBoundingClientRect().top < box.bottom);
			const far = Number(shown[0]?.dataset.row) > 150;
			Array.from(el.querySelectorAll<HTMLElement>(".ingot-tab")).find((t) => t.textContent?.includes("Grows"))!.click();
			for (let i = 0; i < 100 && row(10)?.querySelector("td")?.textContent === "" ; i++) await settle(50);
			await settle(400);
			return { set, far, grows: row(10)!.offsetHeight > row(11)!.offsetHeight * 1.5 };
		}, Buffer.from(bytes).toString("base64"));
		console.log(JSON.stringify(r));
		expect(r).toEqual({ set: { cells: true, height: 44, lines: true }, far: true, grows: true });
	});

	it("shows whole the numbers that Excel fits in a column, in line with their heading", async function () {
		const styles = STYLES.replace('<cellXfs count="2">', '<cellXfs count="3">').replace("</cellXfs>", '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right"/></xf></cellXfs>');
		const rows = rowsXml({ 2: { A: 1234 }, 3: { A: 123456 }, 4: { A: 12345678 }, 5: { A: -1234.56 }, 6: { B: 123456789012 }, 7: { A: 0.333333333333333 }, 8: { A: 1234567.891 } }).replace("<sheetData>", '<sheetData><row r="1"><c r="A1" s="2" t="inlineStr"><is><t>Total</t></is></c></row>');
		// 9.14 is Excel's own width for a column, 64 pixels, which holds 8 digits.
		const bytes = await smallBook({ S: `<cols><col min="1" max="1" width="9.140625" customWidth="1"/><col min="2" max="2" width="5" customWidth="1"/></cols>${rows}` }, {
			wbRels: [["rId9", "styles", "styles.xml"]], parts: { "xl/styles.xml": styles },
			types: '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
		});
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const file = await app.vault.createBinary("Narrow.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const td = (ref: string) => (leaf.view as any).contentEl.querySelector(`td[data-ref=${ref}]`) as HTMLElement;
			for (let i = 0; i < 100 && td("A4")?.textContent !== "12345678"; i++) await (window as any).__ingotSettle(50);
			await (window as any).__ingotSettle(400);
			const box = (ref: string) => {
				const range = document.createRange();
				range.selectNodeContents(td(ref));
				return range.getBoundingClientRect();
			};
			const size = (ref: string) => parseFloat(getComputedStyle(td(ref)).fontSize);
			const shown = {
				width: Math.round(td("A4").getBoundingClientRect().width),
				cut: ["A2", "A3", "A4", "A5", "B6"].map((ref) => td(ref).scrollWidth > td(ref).clientWidth),
				usual: size("A2") === size("A1"), least: size("A4") / size("A2"), tooLong: size("B6") === size("A2"),
				rounded: [/^0\.3{4,8}$/.test(td("A7").textContent!), /^(1234567\.9|1234568)$/.test(td("A8").textContent!), td("A7").scrollWidth <= td("A7").clientWidth],
				inLine: ["A2", "A3", "A4", "A5", "A7"].every((ref) => Math.abs(box(ref).right - box("A1").right) < 1),
			};
			// Apple's font doesn't narrow as much as it shrinks: like letters a set distance apart.
			(leaf.view as any).contentEl.querySelector(".ingot-grid").style.letterSpacing = "2px";
			for (const ref of ["A4", "A5"]) {
				td(ref).style.fontSize = "";
				(leaf.view as any).shrinkText(td(ref), 0.5);
			}
			await (window as any).__ingotSettle(400);
			return { ...shown, spaced: [size("A4") < size("A2"), ...["A4", "A5"].map((ref) => box(ref).width <= td(ref).clientWidth - 4)] };
		}, Buffer.from(bytes).toString("base64"));
		console.log(JSON.stringify(r));
		await browser.saveScreenshot(`.e2e-output/narrow-${String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop")}.png`);
		expect(r).toEqual({ width: r.width, cut: [false, false, false, false, true], usual: true, least: r.least, tooLong: true, rounded: [true, true, true], inLine: true, spaced: [true, true, true] });
		expect(r.least).toBeGreaterThan(0.7);
	});

	it("fills cells with a formula's results, checks by formula, formats a whole column, shrinks text to fit", async function () {
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const file = await app.vault.createBinary("Excel.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const settle = (ms: number) => (window as any).__ingotSettle(ms) as Promise<void>;
			const until = async <T>(get: () => T, ms = 15000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await settle(100);
				}
				return get();
			};
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const td = (ref: string) => (view.contentEl as HTMLElement).querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const text = (ref: string) => td(ref)?.textContent?.trim() ?? "";
			await until(() => text("A1") === "3");
			const out: Record<string, unknown> = {};
			const shrunk = await until(() => parseFloat(getComputedStyle(td("F3")!).fontSize) < parseFloat(getComputedStyle(td("G3")!).fontSize) * 0.8);
			const range = document.createRange();
			range.selectNodeContents(td("F3")!);
			out.shrunk = shrunk && range.getBoundingClientRect().width <= td("F3")!.getBoundingClientRect().width;
			view.save(file, view.workbook.sheets[0], "B1", "=SORT(A1:A3)");
			out.sorted = await until(() => text("B3") === "3" && [1, 2, 3].map((n) => text(`B${n}`)).join());
			view.save(file, view.workbook.sheets[0], "A1", "0");
			out.resorted = await until(() => text("B1") === "0" && [1, 2, 3].map((n) => text(`B${n}`)).join());
			view.save(file, view.workbook.sheets[0], "D1", "-5");
			await settle(1500);
			out.refused = text("D1");
			view.save(file, view.workbook.sheets[0], "D1", "5");
			out.taken = await until(() => text("D1") === "5" && text("D1"));
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			return out;
		}, await book());
		console.log(JSON.stringify(r));
		expect(r).toEqual({ shrunk: true, sorted: "1,2,3", resorted: "0,1,2", refused: "", taken: "5" });
	});

	it("offers back what was being typed when Obsidian closed", async function () {
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const file = await app.vault.createBinary("Kept.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const until = async <T>(get: () => T, ms = 15000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			// As an earlier run of Obsidian left it.
			app.saveLocalStorage("ingot-unsaved", { "Kept.xlsx": { sheet: "S", ref: "A5", text: "half typed", run: "earlier", at: Date.now() } });
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			const button = await until(() => [...document.querySelectorAll<HTMLElement>(".notice button")].find((b) => b.textContent === "Put it back"));
			button?.click();
			const text = await until(() => (view.contentEl as HTMLElement).querySelector("td[data-ref=A5]")?.textContent?.trim());
			return { offered: !!button, text, left: app.loadLocalStorage("ingot-unsaved") };
		}, await book());
		expect(r).toEqual({ offered: true, text: "half typed", left: null });
	});
});
