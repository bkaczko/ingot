// Update links: the values a workbook keeps of the workbooks it links to, read again from those in the vault.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { linkedBook, linkingBook } from "../../link-book";

const b64 = (bytes: Uint8Array) => Buffer.from(bytes).toString("base64");

describe("update links", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("reads a linked workbook again, by its path or by its name, as one undo step", async function () {
		const files = { a: b64(await linkingBook("../Data/LinkB.xlsx")), byName: b64(await linkingBook("file:///C:\\Work\\Twin.xlsx")), missing: b64(await linkingBook("Nowhere.xlsx")), b: b64(await linkedBook()) };
		const r = await browser.executeObsidian(async ({ app }, files) => {
			const until = async <T>(get: () => T, ms = 15000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = (s: string) => Uint8Array.from(atob(s), (ch) => ch.charCodeAt(0)).buffer;
			for (const folder of ["Reports", "Data", "Old"]) await app.vault.createFolder(folder).catch(() => undefined);
			const b = await app.vault.createBinary("Data/LinkB.xlsx", bytes(files.b));
			await app.vault.createBinary("Data/Twin.xlsx", bytes(files.b));
			await app.vault.createBinary("Old/Twin.xlsx", bytes(files.b));
			const notices = () => Array.from(document.querySelectorAll<HTMLElement>(".notice")).map((n) => n.innerText).join("\n");
			const open = async (name: string, data: string) => {
				const file = await app.vault.createBinary(name, bytes(data));
				const leaf = app.workspace.getLeaf(false);
				await leaf.openFile(file);
				const view = leaf.view as any;
				await until(() => view.workbook?.sheets[0]?.cells.get("A1"));
				return view;
			};
			const values = (view: any) => ["A1", "A2", "A3", "A4", "A5", "A6"].map((ref) => view.workbook.sheets[0].cells.get(ref)?.value ?? null);
			const out: Record<string, unknown> = {};

			// By its path from the workbook's folder.
			let view = await open("Reports/A.xlsx", files.a);
			out.before = values(view);
			(app as any).commands.executeCommandById("ingot:update-links");
			await until(() => view.workbook.sheets[0].cells.get("A1")?.value === 11);
			out.after = values(view);
			out.notice = notices();
			view.undoRedo(false);
			await until(() => view.workbook.sheets[0].cells.get("A1")?.value === 10);
			out.undone = values(view);

			// By name: two files have it, so it asks which.
			view = await open("Reports/ByName.xlsx", files.byName);
			(app as any).commands.executeCommandById("ingot:update-links");
			const items = await until(() => document.querySelectorAll<HTMLElement>(".prompt .suggestion-item").length && Array.from(document.querySelectorAll<HTMLElement>(".prompt .suggestion-item")));
			out.choices = (items || []).map((i) => i.innerText.trim());
			(items || []).find((i) => i.innerText.includes("Old/Twin.xlsx"))?.click();
			await until(() => view.workbook.sheets[0].cells.get("A1")?.value === 11);
			out.byName = values(view)[0];

			// Not in the vault.
			view = await open("Reports/Missing.xlsx", files.missing);
			(app as any).commands.executeCommandById("ingot:update-links");
			await until(() => notices().includes("Nowhere.xlsx"));
			out.missing = notices();
			out.missingKept = values(view)[0];

			// The linked workbook changes: an offer to update.
			view = await open("Reports/A again.xlsx", files.a);
			await app.vault.modifyBinary(b, bytes(files.b));
			const button = await until(() => Array.from(document.querySelectorAll<HTMLButtonElement>(".notice button")).find((x) => x.innerText.includes("Update links")));
			out.offered = !!button;
			button?.click();
			await until(() => view.workbook.sheets[0].cells.get("A1")?.value === 11);
			out.offerUpdated = values(view)[0];
			return out;
		}, files);
		expect(r.before).toEqual([10, 60, 1, 0, 60, 120]);
		expect(r.after).toEqual([11, 61, 4, "new", 61, 122]);
		expect(r.notice).toContain("Updated links: 4 values changed.");
		expect(r.undone).toEqual([10, 60, 1, 0, 60, 120]);
		expect(r.choices).toEqual(["Data/Twin.xlsx", "Old/Twin.xlsx"]);
		expect(r.byName).toBe(11);
		expect(r.missing).toContain("Couldn't find Nowhere.xlsx in the vault. Its values stay as Excel last saved them.");
		expect(r.missingKept).toBe(10);
		expect(r.offered).toBe(true);
		expect(r.offerUpdated).toBe(11);
	});
});
