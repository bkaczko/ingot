// Conditional formatting and dropdown lists in a real Obsidian.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import JSZip from "jszip";

async function book(): Promise<string> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const ws = "xl/worksheets/sheet1.xml", st = "xl/styles.xml";
	zip.file(ws, (await zip.file(ws)!.async("string")).replace("</sheetData>", '</sheetData>'
		+ '<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1000</formula></cfRule></conditionalFormatting>'
		+ '<conditionalFormatting sqref="A2:A4"><cfRule type="expression" dxfId="0" priority="2"><formula>$D2&lt;500</formula></cfRule></conditionalFormatting>'
		+ '<conditionalFormatting sqref="C2:C4"><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>'
		+ '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="E2:E4"><formula1>"Yes,No"</formula1></dataValidation></dataValidations>'));
	zip.file(st, (await zip.file(st)!.async("string")).replace(/<dxfs[^>]*\/>|(?=<tableStyles)|(?=<\/styleSheet>)/, '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>'));
	return (await zip.generateAsync({ type: "nodebuffer" })).toString("base64");
}

describe("conditional formatting and dropdowns", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("colours cells by their rules, formula rules too, and picks from a dropdown", async function () {
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Rules.xlsx", bytes.buffer);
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
			const bg = (ref: string) => td(ref) ? getComputedStyle(td(ref)!).backgroundColor : "";
			await until(() => td("A2")?.innerText.trim());
			const out: Record<string, unknown> = { B2: bg("B2"), B3: bg("B3") };
			// The formula rule comes back from the engine: D4 (460) is under 500.
			out.A4 = await until(() => bg("A4") === "rgb(255, 199, 206)" && bg("A4"));
			out.A2 = bg("A2");
			out.bar = td("C3")!.classList.contains("ingot-cf-bar");
			td("E2")!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			const arrow = await until(() => td("E2")!.querySelector<HTMLElement>(".ingot-dropdown"));
			out.arrow = !!arrow;
			arrow!.click();
			const item = await until(() => [...document.querySelectorAll<HTMLElement>(".menu-item")].find((m) => m.innerText.trim() === "No"));
			out.items = [...document.querySelectorAll<HTMLElement>(".menu-item")].map((m) => m.innerText.trim());
			item!.click();
			out.picked = await until(() => td("E2")?.innerText.trim() === "No");
			// Something not in the list is refused.
			view.save(file, view.workbook.sheets[0], "E3", "Bogus");
			await (window as any).__ingotSettle(800);
			out.refused = td("E3")?.innerText.trim() === "";
			return out;
		}, await book());
		console.log(JSON.stringify(r));
		expect(r.B2).toBe("rgb(255, 199, 206)");
		expect(r.B3).not.toBe("rgb(255, 199, 206)");
		expect(r.A4).toBe("rgb(255, 199, 206)");
		expect(r.A2).not.toBe("rgb(255, 199, 206)");
		expect(r.bar).toBe(true);
		expect(r.arrow).toBe(true);
		expect(r.items).toEqual(["Yes", "No"]);
		expect(r.picked).toBe(true);
		expect(r.refused).toBe(true);
	});
});
