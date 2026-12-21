// Duplicating a sheet, the Rules Manager, a table's design and new threaded comments, from Ingot's menus in a real
// Obsidian. Each change is saved into the file.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import JSZip from "jszip";

/** The budget with two formatting rules on B2:B4 and one on A2:A4. */
async function ruled(): Promise<string> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const ws = "xl/worksheets/sheet1.xml", st = "xl/styles.xml";
	zip.file(ws, (await zip.file(ws)!.async("string")).replace("</sheetData>", "</sheetData>"
		+ '<conditionalFormatting sqref="B2:B4"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>1000</formula></cfRule><cfRule type="cellIs" dxfId="0" priority="2" operator="lessThan"><formula>300</formula></cfRule></conditionalFormatting>'
		+ '<conditionalFormatting sqref="A2:A4"><cfRule type="expression" dxfId="0" priority="3"><formula>$D2&lt;500</formula></cfRule></conditionalFormatting>'));
	zip.file(st, (await zip.file(st)!.async("string")).replace(/<dxfs[^>]*\/>|(?=<tableStyles)|(?=<\/styleSheet>)/, '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>'));
	return (await zip.generateAsync({ type: "nodebuffer" })).toString("base64");
}

describe("Table design, rules, comments and sheet copies", function () {
	before(async function () {
		await browser.executeObsidian(() => {
			const w = window as any;
			w.__ingotErrors = [];
			window.addEventListener("error", (e) => w.__ingotErrors.push(String(e.message)));
			window.addEventListener("unhandledrejection", (e) => w.__ingotErrors.push(String(e.reason)));
		});
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("duplicates a sheet from its tab, after it, with its chart and note", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Copy.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Copy.xlsx", "", false);
			const p = (plugins as any).ingot;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const view = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view");
			const tabs = () => Array.from(view()?.querySelectorAll<HTMLElement>(".ingot-tab") ?? []).map((t) => t.textContent + (t.hasClass("is-active") ? "*" : ""));
			const tab = (name: string) => Array.from(view()!.querySelectorAll<HTMLElement>(".ingot-tab")).find((t) => t.textContent === name)!;
			const out: Record<string, unknown> = {};
			try {
				await until(() => tabs().length === 2);
				tab("Budget").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 50, clientY: 50 }));
				const item = await until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu-item")).find((m) => m.innerText.trim() === "Duplicate"));
				item!.click();
				await p.editor.idle();
				await until(() => tabs().length === 3);
				out.tabs = tabs();
				const wb = await p.workbooks.get(file);
				const copy = wb.sheets[1];
				out.cells = [copy.cells.get("A2")?.value, copy.cells.get("D2")?.formula];
				out.note = copy.comments?.get("A1")?.text === wb.sheets[0].comments?.get("A1")?.text;
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.tabs).toEqual(["Budget", "Budget (2)*", "Net Worth"]);
		expect(r.cells).toEqual(["Rent", "SUM(B2:C2)"]);
		expect(r.note).toBe(true);
		expect(r.errors).toEqual([]);
	});

	it("lists the rules on the selection, and deletes one of them", async function () {
		const book = await ruled();
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Rules.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Rules.xlsx", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const leaf = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active")!;
			const td = (ref: string) => leaf().querySelector<HTMLElement>(`.ingot-grid td[data-ref=${ref}]`)!;
			const out: Record<string, unknown> = {};
			try {
				if ((app.workspace as any).activeLeaf.view.highlight !== "B3") td("B3").click();
				td("B3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Manage rules…")!.click();
				await (window as any).__ingotSettle(400);
				const rows = () => [...document.querySelectorAll<HTMLElement>(".modal .ingot-rule")];
				out.listed = rows().map((x) => x.querySelector(".setting-item-name")?.textContent);
				rows()[1]!.querySelector<HTMLElement>('[aria-label="Delete rule"]')!.click();
				await p.editor.idle();
				await (window as any).__ingotSettle(800);
				const wb = await p.workbooks.get(file);
				out.left = wb.sheets[0].conditions.flatMap((b: { rules: { type: string; operator?: string; priority: number }[] }) => b.rules.map((x) => `${x.priority} ${x.operator ?? x.type}`)).sort();
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.listed).toEqual(["Cell value greater than 1000", "Cell value less than 300"]);
		expect(r.left).toEqual(["1 greaterThan", "2 expression"]);
		expect(r.errors).toEqual([]);
	});

	it("makes a table, turns on its totals row, and starts a threaded comment", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Design.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Design.xlsx", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const leaf = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active")!;
			const td = (ref: string) => leaf().querySelector<HTMLElement>(`.ingot-grid td[data-ref=${ref}]`)!;
			const items = () => [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim());
			const cellMenu = async (ref: string) => {
				if ((app.workspace as any).activeLeaf.view.highlight !== ref) td(ref).click();
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
			};
			const choose = async (title: string) => {
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}" in ${items().join(", ")}`);
				item.click();
				await (window as any).__ingotSettle(400);
			};
			const settle = async () => {
				await p.editor.idle();
				await (window as any).__ingotSettle(800);
			};
			const out: Record<string, unknown> = {};
			try {
				await cellMenu("B2");
				await choose("Format as table");
				await settle();
				await cellMenu("B2");
				await choose("Design Table1…");
				out.options = items();
				await choose("Totals row");
				await settle();
				const wb = await p.workbooks.get(file);
				out.table = { ref: wb.tables[0].ref, totals: wb.tables[0].totalsRows };
				out.total = [wb.sheets[0].cells.get("A5")?.value, wb.sheets[0].cells.get("E5")?.formula];
				// A new threaded comment on C3, signed with a name.
				await cellMenu("C3");
				out.commentItems = items().filter((i) => /comment|note/i.test(i));
				await choose("New comment");
				const name = document.querySelector<HTMLInputElement>(".modal input.ingot-reply-author")!;
				name.value = "Brogan";
				name.dispatchEvent(new Event("input", { bubbles: true }));
				document.querySelector<HTMLTextAreaElement>(".modal textarea.ingot-comment-input")!.value = "Is food right?";
				document.querySelector<HTMLElement>(".modal button.mod-cta")!.click();
				await settle();
				const thread = (await p.workbooks.get(file)).sheets[0].comments?.get("C3")?.thread;
				out.thread = thread?.map((t: { author?: string; text: string }) => ({ author: t.author, text: t.text }));
				await cellMenu("C3");
				out.after = items().filter((i) => /comment|note|thread/i.test(i));
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.options).toEqual(expect.arrayContaining(["Header row", "Totals row", "Banded rows", "Filter buttons", "Resize table…", "Table style…"]));
		expect(r.table).toEqual({ ref: "A1:E5", totals: 1 });
		expect((r.total as unknown[])[0]).toBe("Total");
		expect((r.total as unknown[])[1]).toMatch(/^SUBTOTAL\(10[39],Table1\[Share\]\)$/);
		expect(r.commentItems).toEqual(["New comment", "New note"]);
		expect(r.thread).toEqual([{ author: "Brogan", text: "Is food right?" }]);
		expect(r.after).toEqual(expect.arrayContaining(["Reply to comment", "Resolve thread", "Delete thread"]));
		expect(r.errors).toEqual([]);
	});
});
