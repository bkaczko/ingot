// Conditional formatting and dropdown lists in a real Obsidian.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { TABLE_PART, rowsXml, salesTable, smallBook } from "../../small-book";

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

	it("shows the arrow for a list a formula works out, grows a table typed under, and moves merged cells with a cut", async function () {
		const rows = rowsXml({
			1: { A: "Item", B: "Qty", C: "Twice", J: "Merged" }, 2: { A: "a", B: 1, C: ["B2*2", 2] }, 3: { A: "b", B: 2, C: ["B3*2", 4] }, 4: { A: "c", B: 3, C: ["B4*2", 6] },
			6: { G: "A2:A4" }, 8: { E: ["SUM(B2:B4)", 6] },
		});
		const data = Buffer.from(await smallBook({
			S: `${rows}<mergeCells count="1"><mergeCell ref="J1:K2"/></mergeCells><dataValidations count="3"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="H1"><formula1>OFFSET($A$1,1,0,COUNTA($A:$A)-1)</formula1></dataValidation><dataValidation type="whole" operator="lessThan" allowBlank="1" showErrorMessage="1" sqref="H3"><formula1>SUM($B$2:$B$3)</formula1></dataValidation><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="H6"><formula1>INDIRECT($G$6&amp;"")</formula1></dataValidation></dataValidations>${TABLE_PART}`,
		}, salesTable("A1:C4", ["Item", "Qty", "Twice"], { Twice: "B2*2" }))).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const file = await app.vault.createBinary("Grow.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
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
			const view = leaf.view as any, el = () => view.contentEl as HTMLElement;
			const td = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const press = (ref: string) => {
				for (const type of ["pointerdown", "pointerup"]) (type === "pointerup" ? window : td(ref)!).dispatchEvent(new PointerEvent(type, { bubbles: true, pointerType: "mouse", button: 0 }));
			};
			const value = (ref: string) => view.workbook.sheets[0].cells.get(ref)?.value ?? null;
			const formula = (ref: string) => view.workbook.sheets[0].cells.get(ref)?.formula ?? null;
			const items = async () => {
				press("H1");
				const arrow = await until(() => td("H1")!.querySelector<HTMLElement>(".ingot-dropdown"));
				if (!arrow) return null;
				document.querySelectorAll(".menu").forEach((m) => m.remove());
				arrow.click();
				await until(() => document.querySelector(".menu-item"));
				const list = [...document.querySelectorAll<HTMLElement>(".menu-item")].map((m) => m.innerText.trim());
				document.body.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
				document.querySelectorAll(".menu").forEach((m) => m.remove());
				return list;
			};
			await until(() => td("A2")?.innerText.trim());
			const out: Record<string, unknown> = { before: await items() };
			view.save(file, view.workbook.sheets[0], "A5", "d");
			out.grew = await until(() => view.workbook.tables?.[0]?.ref === "A1:C5");
			out.formulas = [await until(() => formula("C5")), formula("E8")];
			view.save(file, view.workbook.sheets[0], "B5", "10");
			await until(() => value("C5") === 20);
			out.values = [value("C5"), value("E8")];
			out.after = await items();
			// A list that can no longer be worked out loses its arrow.
			press("H6");
			const arrow = () => !!td("H6")!.querySelector(".ingot-dropdown");
			out.arrow = [await until(arrow)];
			view.save(file, view.workbook.sheets[0], "G6", "nowhere");
			await until(() => value("G6") === "nowhere" && !arrow());
			(out.arrow as boolean[]).push(arrow());
			// A limit that's a sum: 3 or more is refused.
			press("H3");
			await until(() => view.worked?.ref === "H3");
			view.save(file, view.workbook.sheets[0], "H3", "5");
			await (window as any).__ingotSettle(800);
			out.refused = value("H3");
			// Typed one straight after another, each row joins.
			for (const ref of ["A6", "A7"]) view.save(file, view.workbook.sheets[0], ref, ref);
			out.quick = await until(() => view.workbook.tables?.[0]?.ref === "A1:C7");
			// Undone (the growing, then the typing) and typed again at once, it joins again.
			view.undoRedo(false);
			view.undoRedo(false);
			out.undone = await until(() => view.workbook.tables?.[0]?.ref === "A1:C6" && value("A7") === null);
			view.save(file, view.workbook.sheets[0], "A7", "again");
			out.again = await until(() => view.workbook.tables?.[0]?.ref === "A1:C7" && value("A7"));
			// The calculator isn't started from a copy of the workbook that's older than the file.
			const { editor } = view.plugin, old = view.workbook, was = view.shown.mtime;
			view.save(file, view.workbook.sheets[0], "B7", "4");
			await until(() => value("B7") === 4);
			out.stale = [await editor.evaluate(file, old, was, ["SUM(S!B2:B7)"], "S"), await editor.evaluate(file, view.workbook, view.shown.mtime, ["SUM(S!B2:B7)"], "S")];
			// Cut and pasted, the merge goes along.
			press("J1");
			const grid = el().querySelector<HTMLElement>(".ingot-grid-wrap")!;
			const clip = (type: string, text = "") => {
				const box = new DataTransfer();
				if (text) box.setData("text/plain", text);
				grid.dispatchEvent(new ClipboardEvent(type, { clipboardData: box, bubbles: true, cancelable: true }));
				return box.getData("text/plain");
			};
			const text = clip("cut");
			press("E1");
			clip("paste", text);
			await until(() => value("E1") === "Merged");
			out.merges = (view.workbook.sheets[0].merges ?? []).map((m: any) => `${m.r1},${m.c1},${m.r2},${m.c2}`);
			out.left = value("J1");
			return out;
		}, data);
		console.log(JSON.stringify(r));
		expect(r).toEqual({ before: ["a", "b", "c"], grew: true, formulas: ["B5*2", "SUM(B2:B5)"], values: [20, 16], after: ["a", "b", "c", "d"], arrow: [true, false], refused: null, quick: true, undone: true, again: "again", stale: [null, [20]], merges: ["1,5,2,6"], left: null });
	});

	it("adds rules by standard deviation and with icons picked one by one, spills a formula, and hides gridlines and zeros", async function () {
		const rows = rowsXml({ 1: { A: 10, C: 3 }, 2: { A: 11, C: 1 }, 3: { A: 12, C: 0 }, 4: { A: 60, C: 2 } });
		const zip = await JSZip.loadAsync(await smallBook({ S: rows }));
		const part = "xl/worksheets/sheet1.xml";
		zip.file(part, (await zip.file(part)!.async("string")).replace("<sheetData>", '<sheetViews><sheetView showGridLines="0" showZeros="0" workbookViewId="0"/></sheetViews><sheetData>'));
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const w = window as any;
			const file = await app.vault.createBinary("Looks.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await w.__ingotSettle(100);
				}
				return get();
			};
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any, el = () => view.contentEl as HTMLElement;
			const td = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const press = (ref: string, shiftKey = false) => td(ref)!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0, shiftKey }));
			const modal = () => [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
			const open = async () => {
				press("A1");
				press("A4", true);
				td("A4")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				const item = await until(() => [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => /^Conditional formatting…/.test(i.innerText.trim())));
				item!.click();
				await until(() => modal());
				// With rules there already, the list of them comes first.
				const add = [...modal().querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === "New rule");
				if (add) {
					add.click();
					await until(() => modal()?.innerText.includes("Format cells that"));
				}
			};
			const pick = async (label: string, value: string) => {
				const row = [...modal().querySelectorAll<HTMLElement>(".setting-item")].find((x) => x.querySelector(".setting-item-name")?.textContent === label);
				const select = row?.querySelector("select") ?? modal().querySelector<HTMLSelectElement>(`select[aria-label="${label}"]`);
				if (!select || ![...select.options].some((o) => o.value === value)) throw new Error(`No ${label} = ${value} in ${select ? [...select.options].map((o) => o.value).join() : modal().innerText}`);
				select.value = value;
				select.dispatchEvent(new Event("change"));
				await w.__ingotSettle(100);
			};
			const save = async () => {
				[...modal().querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === "Save")!.click();
				await until(() => !document.querySelector(".modal"));
				await view.plugin.editor.idle();
				await w.__ingotSettle(500);
			};
			await until(() => td("A4")?.innerText.trim());
			const line = (ref: string) => getComputedStyle(td(ref)!).borderBottomColor;
			const out: Record<string, unknown> = { plain: [line("B2"), td("C3")!.innerText.trim(), td("C2")!.innerText.trim()] };
			try {
				await open();
				await pick("Format cells that", "above");
				await pick("By", "1");
				await save();
				out.deviation = await until(() => getComputedStyle(td("A4")!).backgroundColor !== getComputedStyle(td("A1")!).backgroundColor);
				await open();
				await pick("Format cells that", "iconSet");
				await pick("Icon 3", "3Stars|2");
				await save();
				out.icons = await until(() => ["A1", "A4"].map((ref) => td(ref)!.querySelector(".ingot-cf-icon")?.textContent ?? "").join() !== "," && ["A1", "A4"].map((ref) => !!td(ref)!.querySelector(".ingot-cf-icon")));
				view.save(file, view.workbook.sheets[0], "E1", "=SORT(C1:C4)");
				await until(() => td("E4")?.innerText.trim() === "3");
				out.spill = ["E1", "E2", "E3", "E4"].map((ref) => td(ref)!.innerText.trim());
				view.save(file, view.workbook.sheets[0], "E3", "in the way");
				out.blocked = await until(() => td("E1")?.innerText.trim() === "#SPILL!");
			} catch (e) {
				out.failed = (e as Error).message;
			}
			return out;
		}, Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64"));
		console.log(JSON.stringify(r));
		expect(r).toEqual({ plain: ["rgba(0, 0, 0, 0)", "", "1"], deviation: true, icons: [true, true], spill: ["", "1", "2", "3"], blocked: true });
	});
});
