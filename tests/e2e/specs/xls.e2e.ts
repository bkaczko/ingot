// Old .xls workbooks in a real Obsidian: shown with their values, never changed, and converted to .xlsx to edit.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

describe(".xls files", function () {
	before(async function () {
		await browser.executeObsidian(async ({ plugins }) => {
			const w = window as any;
			w.__ingotErrors = [];
			window.addEventListener("error", (e) => w.__ingotErrors.push(String(e.message)));
			window.addEventListener("unhandledrejection", (e) => w.__ingotErrors.push(String(e.reason)));
			await (plugins as any).ingot.saveData({ askedAboutGraph: true });
		});
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("shows an .xls file read-only, refuses edits, and converts it to .xlsx to edit", async function () {
		// tests/fixtures/budget.xls: openpyxl-budget.xlsx saved as .xls by LibreOffice.
		const book = readFileSync("tests/fixtures/budget.xls").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Budget.xls", bytes.buffer);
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
			const el = () => (leaf.view as any).contentEl as HTMLElement;
			const cellText = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref=${ref}]`)?.innerText.trim() ?? "";
			const opened = await until(() => cellText("A2") === "Rent");
			const amount = cellText("B2"), share = cellText("E2");
			const info = el().querySelector(".ingot-cellinfo")?.textContent ?? "";
			const convertShown = !!el().querySelector(".ingot-convert");
			const before = new Uint8Array(await app.vault.readBinary(file)).join(",");
			el().querySelector<HTMLElement>("td[data-ref=A2]")!.click();
			el().querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "X", bubbles: true }));
			el().querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
			await (window as any).__ingotSettle(500);
			await (plugins as any).ingot.editor.idle();
			const editing = !!document.querySelector(".workspace-leaf.mod-active .ingot-input");
			const notice = Array.from(document.querySelectorAll(".notice")).map((n) => n.textContent).join(" ");
			const unchanged = new Uint8Array(await app.vault.readBinary(file)).join(",") === before;
			// In a note.
			await app.vault.create("Note.md", "Rent is `cell: Budget.xls#Budget!B2`.\n");
			const noteLeaf = app.workspace.getLeaf("split");
			await noteLeaf.openFile(app.vault.getAbstractFileByPath("Note.md") as any, { state: { mode: "preview" } } as any);
			const noteEl = (noteLeaf.view as any).containerEl as HTMLElement;
			const live = await until(() => Array.from(noteEl.querySelectorAll<HTMLElement>(".ingot-cell")).map((c) => c.textContent ?? "").find((t) => /1,500/.test(t)) ?? "");
			noteLeaf.detach();
			el().querySelector<HTMLButtonElement>(".ingot-convert")!.click();
			const converted = await until(() => (leaf.view as any).file?.path === "Budget.xlsx");
			await until(() => cellText("A2") === "Rent");
			el().querySelector<HTMLElement>("td[data-ref=A2]")!.click();
			el().querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "H", bubbles: true }));
			const input = await until(() => document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input"));
			input!.value = "Housing";
			input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const editedCopy = await until(() => cellText("A2") === "Housing");
			await (plugins as any).ingot.editor.idle();
			const xlsStill = new Uint8Array(await app.vault.readBinary(file)).join(",") === before;
			// A damaged .xls file says so.
			const broken = await app.vault.createBinary("Broken.xls", new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, ...new Array(600).fill(7)]).buffer);
			const brokenLeaf = app.workspace.getLeaf(false);
			await brokenLeaf.openFile(broken);
			const damaged = await until(() => (brokenLeaf.view as any).contentEl.querySelector(".ingot-error")?.textContent ?? "");
			return { opened, amount, share, info, convertShown, editing, notice, unchanged, live, converted, editedCopy, xlsStill, damaged, errors: (window as any).__ingotErrors };
		}, book);
		await browser.saveScreenshot(`.e2e-output/${device()}-xls.png`);
		expect(r.errors).toEqual([]);
		expect(r.opened).toBe(true);
		expect(r.amount).toContain("1,500");
		expect(r.share).toContain("%");
		expect(r.info.toLowerCase()).toContain(".xls");
		expect(r.convertShown).toBe(true);
		expect(r.editing).toBe(false);
		expect(r.notice).toContain("Convert Budget.xls to .xlsx");
		expect(r.unchanged).toBe(true);
		expect(r.live).toContain("1,500");
		expect(r.converted).toBe(true);
		expect(r.editedCopy).toBe(true);
		expect(r.xlsStill).toBe(true);
		expect(r.damaged).toContain("damaged");
	});
});
