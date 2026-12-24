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
