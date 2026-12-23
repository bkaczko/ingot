// Another country's way of typing and showing formulas, numbers and dates (Settings › Ingot).
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";

const b64 = (f: string) => readFileSync(`tests/fixtures/${f}`).toString("base64");

describe("locales", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("types and shows German formulas, numbers and dates, and saves them as Excel keeps them", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			const settle = (ms: number) => w.__ingotSettle(ms);
			const tab = (app as any).setting.pluginTabs.find((t: any) => t.plugin === p);
			const defs = tab?.getSettingDefinitions?.() ?? [];
			await tab.setControlValue("locale", "de");
			const bytes = Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Report.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			await settle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true }));
			const type = async (ref: string, value: string) => {
				td(ref).click();
				key("x");
				const input = document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input")!;
				input.value = value;
				input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
				await settle(1500);
			};
			const out: Record<string, unknown> = { defs: defs.map((d: any) => d.control?.key), shownB3: td("B3").innerText.trim() };
			await type("G1", "=summe(1,5;B3)");
			await type("G2", "1.234,5");
			await type("G3", "25.12.2026");
			await type("G4", "wahr");
			const sheet = (await p.workbooks.get(file)).sheets[0];
			const cell = (ref: string) => { const c = sheet.cells.get(ref); return [c?.formula ?? null, c?.value, td(ref).innerText.trim()]; };
			out.cells = ["G1", "G2", "G3", "G4"].map(cell);
			// Editing again shows the formula in German.
			td("G1").click();
			key("F2");
			const editor = document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input");
			out.editing = editor?.value;
			editor?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
			// The rules, checks and names windows show and read formulas and numbers the same way.
			const v = leaf.view as any;
			out.dialog = [v.dialogFormula("SUM(1.5,B3)"), v.storedFormula("=summe(1,5;B3)"), v.ruleNumber("1,5"), v.dialogNumber("2.5"), v.ruleNumber(v.dialogNumber("1.234")), v.validationSpec({ type: "decimal", operator: "between", value1: "1,5", value2: "=MAX(2,5;B3)", allowBlank: true, arrow: true, errorStyle: "stop", errorTitle: "", error: "" }), v.validationSpec({ type: "whole", operator: "between", value1: "1.000", value2: "5.000", allowBlank: true, arrow: true, errorStyle: "stop", errorTitle: "", error: "" }), v.validationSpec({ type: "list", operator: "between", value1: "Ja; Nein", value2: "", allowBlank: true, arrow: true, errorStyle: "stop", errorTitle: "", error: "" })];
			await tab.setControlValue("locale", "en-US");
			for (let t = 0; t < 100 && td("B3")?.innerText.trim() !== "1,234.50"; t++) await settle(100);
			out.after = [td("G1")?.innerText.trim(), td("B3")?.innerText.trim()];
			return out;
		}, b64("print.xlsx"));
		expect(r.defs).toEqual(["locale"]);
		expect(r.shownB3).toBe("1.234,50");
		expect(r.cells).toEqual([["SUM(1.5,B3)", 1236, "1236"], [null, 1234.5, "1234,5"], [null, 46381, "2026-12-25"], [null, true, "WAHR"]]);
		expect(r.editing).toBe("=SUMME(1,5;B3)");
		const [shown, stored, num, dnum, stop, spec, whole, list] = r.dialog as [string, string, number, string, number, { formula1: string; formula2: string }, { formula1: string; formula2: string }, { formula1: string }];
		expect([shown, stored, num, dnum, stop, spec.formula1, spec.formula2]).toEqual(["=SUMME(1,5;B3)", "SUM(1.5,B3)", 1.5, "2,5", 1.234, "1.5", "MAX(2.5,B3)"]);
		// German numbers in the validation window as cells take them (1.000 is a thousand), and list items split by ";".
		expect([whole.formula1, whole.formula2, list.formula1]).toEqual(["1000", "5000", '"Ja,Nein"']);
		expect(r.after).toEqual(["1236", "1,234.50"]);
	});
});
