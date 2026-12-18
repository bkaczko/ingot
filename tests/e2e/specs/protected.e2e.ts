// A password-protected workbook in a real Obsidian: asked for its password, opened with it, and saved encrypted again.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import { DOMParser } from "@xmldom/xmldom";
import { decryptWorkbook, encryptWorkbook, newKey } from "../../../src/crypt/office";
import { readCompound, writeCompound } from "../../../src/crypt/cfb";
import { readWorkbook } from "../../../src/xlsx";

// tests/fixtures/encrypted-budget.xlsx: openpyxl-budget.xlsx, encrypted by LibreOffice with this password.
const PASSWORD = "s3cret pässword";
const parseXml = (s: string) => new DOMParser().parseFromString(s, "text/xml") as unknown as Document;

describe("Password-protected workbooks", function () {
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

	it("asks for the password, opens with it, and saves edits encrypted with the same password", async function () {
		const book = readFileSync("tests/fixtures/encrypted-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app }, args) => {
			const [book, password] = args;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Finance/Locked.xlsx", bytes.buffer);
			await app.vault.create("Locked note.md", "![[Finance/Locked.xlsx#Budget!A1:B3]]\n");
			// The note's embed, beside the workbook.
			await app.workspace.getLeaf("split").openFile(app.vault.getAbstractFileByPath("Locked note.md") as any);
			const embedBefore = await until(() => document.querySelector<HTMLElement>(".ingot-embed .ingot-error")?.innerText ?? "");
			await app.workspace.getLeaf("tab").openFile(file);
			const el = (app.workspace.activeLeaf!.view as any).contentEl as HTMLElement;
			const form = await until(() => el.querySelector<HTMLFormElement>("form.ingot-unlock"));
			const title = form?.querySelector<HTMLElement>(".ingot-unlock-title")?.innerText;
			const input = form!.querySelector<HTMLInputElement>("input")!;
			const inputType = input.type;
			input.value = "wrong";
			form!.requestSubmit();
			const wrong = await until(() => form!.querySelector(".ingot-unlock-note.mod-warning")?.textContent ?? "");
			input.value = password;
			form!.requestSubmit();
			const opened = await until(() => el.querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() === "Rent");
			const embedAfter = await until(() => document.querySelector<HTMLElement>(".ingot-embed td")?.innerText ? document.querySelector<HTMLElement>(".ingot-embed")!.innerText : "");

			el.querySelector<HTMLElement>("td[data-ref=B2]")!.click();
			el.querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "1", bubbles: true }));
			const cell = document.querySelector<HTMLInputElement>(".ingot-input")!;
			cell.value = "1234";
			cell.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const typed = await until(() => (el.querySelector<HTMLElement>("td[data-ref=B2]")?.innerText ?? "").includes("1,234"));
			await (window as any).__ingotSettle(2000);
			const saved = new Uint8Array(await app.vault.readBinary(file));
			let b64 = "";
			for (let i = 0; i < saved.length; i += 0x8000) b64 += String.fromCharCode(...saved.subarray(i, i + 0x8000));

			// Opened again this session: no password asked.
			app.workspace.getLeavesOfType("ingot-xlsx").forEach((l) => l.detach());
			const leaf = app.workspace.getLeaf("tab");
			await leaf.openFile(file);
			const el2 = (leaf.view as any).contentEl as HTMLElement;
			const reopened = await until(() => (el2.querySelector<HTMLElement>("td[data-ref=B2]")?.innerText ?? "").includes("1,234"));
			const askedAgain = !!el2.querySelector("form.ingot-unlock");
			return { embedBefore, title, inputType, wrong, opened, embedAfter, typed, saved: btoa(b64), reopened, askedAgain, errors: (window as any).__ingotErrors };
		}, [book, PASSWORD] as const);

		expect(r.errors).toEqual([]);
		expect(r.embedBefore).toContain("password-protected");
		expect(r.title).toBe("Locked.xlsx is password-protected.");
		expect(r.inputType).toBe("password");
		expect(r.wrong).toContain("isn't right");
		expect(r.opened).toBe(true);
		expect(r.embedAfter).toContain("Rent");
		expect(r.typed).toBe(true);
		expect(r.reopened).toBe(true);
		expect(r.askedAgain).toBe(false);

		// On disk it's still encrypted, and the password opens it with the edit in it.
		const saved = new Uint8Array(Buffer.from(r.saved, "base64"));
		expect(Buffer.from(saved.subarray(0, 4)).toString("hex")).toBe("d0cf11e0");
		const { xlsx } = await decryptWorkbook(saved, PASSWORD);
		const wb = await readWorkbook(xlsx, parseXml);
		expect(wb.sheets[0]!.cells.get("B2")?.value).toBe(1234);
		expect(wb.sheets[0]!.cells.get("A2")?.text).toBe("Rent");
	});

	it("handles undo, a rename, a password changed elsewhere, a disguised .xls and a damaged file", async function () {
		const fixtureBytes = new Uint8Array(readFileSync("tests/fixtures/encrypted-budget-agile.xlsx"));
		const { xlsx, key } = await decryptWorkbook(fixtureBytes, PASSWORD);
		const others = new Map([...key.streams]);
		// The same workbook with another password, as if changed in Excel on another computer.
		const changed = Buffer.from(await encryptWorkbook(xlsx, newKey("other pw", others, "SHA-512", 1000))).toString("base64");
		// An old .xls file named .xlsx, and an encrypted workbook cut short.
		const xls = Buffer.from(writeCompound(new Map([["Workbook", new Uint8Array(4000)]]))).toString("base64");
		const streams = readCompound(fixtureBytes);
		streams.set("EncryptedPackage", streams.get("EncryptedPackage")!.subarray(0, 900));
		const damaged = Buffer.from(writeCompound(streams)).toString("base64");
		const book = fixtureBytes.length ? Buffer.from(fixtureBytes).toString("base64") : "";

		await browser.setTimeout({ script: 120000 });
		const r = await browser.executeObsidian(async ({ app, plugins }, args) => {
			const [book, password, changed, xls, damaged] = args;
			const bytes = (b64: string) => Uint8Array.from(atob(b64), (ch) => ch.charCodeAt(0)).buffer;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const open = async (path: string) => {
				// Phones have no tabs to open another in: the file opens in place.
				const leaf = app.workspace.getLeaf(false);
				await leaf.openFile(app.vault.getAbstractFileByPath(path) as any);
				return (leaf.view as any).contentEl as HTMLElement;
			};
			// The view showing a file, looked up each time.
			const viewOf = (path: string) => (app.workspace.getLeavesOfType("ingot-xlsx").find((l) => (l.view as any).file?.path === path)?.view as any)?.contentEl as HTMLElement | undefined ?? document.createElement("div");
			const unlock = async (el: HTMLElement | (() => HTMLElement), pw: string) => {
				const at = () => (typeof el === "function" ? el() : el);
				const form = await until(() => at().querySelector<HTMLFormElement>("form.ingot-unlock"), 5000);
				if (!form) return false;
				form.querySelector("input")!.value = pw;
				form.requestSubmit();
				return true;
			};
			const cellText = (el: HTMLElement, ref: string) => el.querySelector<HTMLElement>(`td[data-ref=${ref}]`)?.innerText.trim() ?? "";
			const signature = async (path: string) => Array.from(new Uint8Array(await app.vault.readBinary(app.vault.getAbstractFileByPath(path) as any)).subarray(0, 4)).map((b) => b.toString(16)).join("");

			const file = await app.vault.createBinary("Locked.xlsx", bytes(book));
			let el = await open("Locked.xlsx");
			await unlock(el, password);
			await until(() => cellText(el, "A2") === "Rent");
			// An edit, then undo: both saved encrypted.
			el.querySelector<HTMLElement>("td[data-ref=A2]")!.click();
			el.querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "H", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".ingot-input")!;
			input.value = "Housing";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const edited = await until(() => cellText(el, "A2") === "Housing");
			await (window as any).__ingotSettle(1500);
			const afterEdit = await signature("Locked.xlsx");
			const undone = await (plugins as any).ingot.editor.undo(file);
			const backToRent = await until(() => cellText(el, "A2") === "Rent");
			const afterUndo = await signature("Locked.xlsx");

			// Renamed: still unlocked.
			await app.fileManager.renameFile(file, "Renamed.xlsx");
			// Read afresh, as opening it again would: no password asked.
			const renamedOpen = await (plugins as any).ingot.workbooks.read(file).then((wb: any) => wb.sheets[0].cells.get("A2")?.text === "Rent", () => false);

			// Changed elsewhere with another password: asks again, and the new password opens it.
			await app.vault.modifyBinary(file, bytes(changed));
			const askedAfterChange = !!(await until(() => viewOf("Renamed.xlsx").querySelector("form.ingot-unlock")));
			await unlock(() => viewOf("Renamed.xlsx"), "other pw");
			const reopenedWithNew = await until(() => cellText(viewOf("Renamed.xlsx"), "A2") === "Rent");

			await app.vault.createBinary("Old.xlsx", bytes(xls));
			const oldEl = await open("Old.xlsx");
			const oldMessage = await until(() => oldEl.querySelector<HTMLElement>(".ingot-error")?.innerText ?? "");
			await app.vault.createBinary("Damaged.xlsx", bytes(damaged));
			const dEl = await open("Damaged.xlsx");
			await unlock(dEl, password);
			const damagedMessage = await until(() => dEl.querySelector(".ingot-unlock-note.mod-warning")?.textContent ?? "");
			return { edited, afterEdit, undone, backToRent, afterUndo, renamedOpen, askedAfterChange, reopenedWithNew, oldMessage, damagedMessage, errors: (window as any).__ingotErrors };
		}, [book, PASSWORD, changed, xls, damaged] as const);

		expect(r.errors).toEqual([]);
		expect(r.edited).toBe(true);
		expect(r.afterEdit).toBe("d0cf11e0");
		expect(r.undone).toBe(true);
		expect(r.backToRent).toBe(true);
		expect(r.afterUndo).toBe("d0cf11e0");
		expect(r.renamedOpen).toBe(true);
		expect(r.askedAfterChange).toBe(true);
		expect(r.reopenedWithNew).toBe(true);
		expect(r.oldMessage).toContain(".xls");
		expect(r.damagedMessage).toContain("damaged");
	});

	it("sets, changes and removes a workbook's password, and opens a password-protected .xls file", async function () {
		const plain = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const xls = readFileSync("tests/fixtures/poi-cryptoapi-freedom.xls").toString("base64");
		await browser.setTimeout({ script: 120000 });
		const r = await browser.executeObsidian(async ({ app }, args) => {
			const [plain, xls] = args;
			const bytes = (b64: string) => Uint8Array.from(atob(b64), (ch) => ch.charCodeAt(0)).buffer;
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const b64 = async (path: string) => {
				const data = new Uint8Array(await app.vault.readBinary(app.vault.getAbstractFileByPath(path) as any));
				let text = "";
				for (const b of data) text += String.fromCharCode(b);
				return btoa(text);
			};
			const button = (label: string) => Array.from(document.querySelectorAll<HTMLButtonElement>(".modal button")).find((b) => b.textContent === label);
			// Opens the password window from the command, types the passwords and presses a button.
			const passwordWindow = async (first: string, second: string, press: string) => {
				// The last window gone first: on phones it slides away for a moment.
				await until(() => !document.querySelector(".modal"));
				(app as any).commands.executeCommandById("ingot:set-password");
				const inputs = await until(() => {
					const found = document.querySelectorAll<HTMLInputElement>(".modal input.ingot-password-input");
					return found.length === 2 ? found : null;
				});
				const title = document.querySelector<HTMLElement>(".modal .modal-title")?.innerText ?? "";
				const remove = !!button("Remove password");
				inputs![0]!.value = first;
				inputs![1]!.value = second;
				button(press)!.click();
				await (window as any).__ingotSettle(300);
				const warning = document.querySelector<HTMLElement>(".modal .ingot-password-note.mod-warning")?.innerText ?? "";
				return { title, remove, warning };
			};
			const leaf = app.workspace.getLeaf(false);
			const file = await app.vault.createBinary("Plain.xlsx", bytes(plain));
			await leaf.openFile(file);
			const el = (leaf.view as any).contentEl as HTMLElement;
			await until(() => el.querySelector("td[data-ref=A2]"));
			const mismatch = await passwordWindow("one", "two", "Save");
			button("Cancel")?.click();
			await (window as any).__ingotSettle(300);
			const set = await passwordWindow("first pw", "first pw", "Save");
			await (window as any).__ingotSettle(1500);
			const afterSet = await b64("Plain.xlsx");
			const stillShown = !!el.querySelector("td[data-ref=A2]");
			const changed = await passwordWindow("second pw", "second pw", "Save");
			await (window as any).__ingotSettle(1500);
			const afterChange = await b64("Plain.xlsx");
			const removed = await passwordWindow("", "", "Remove password");
			await (window as any).__ingotSettle(1500);
			const afterRemove = await b64("Plain.xlsx");

			const old = await app.vault.createBinary("Old locked.xls", bytes(xls));
			await leaf.openFile(old);
			const xel = (leaf.view as any).contentEl as HTMLElement;
			const form = await until(() => xel.querySelector<HTMLFormElement>("form.ingot-unlock"));
			const xlsNote = form?.querySelector<HTMLElement>(".ingot-unlock-note")?.innerText ?? "";
			form!.querySelector("input")!.value = "Freedom";
			form!.requestSubmit();
			const xlsWrong = await until(() => form!.querySelector(".ingot-unlock-note.mod-warning")?.textContent ?? "");
			form!.querySelector("input")!.value = "freedom";
			form!.requestSubmit();
			const xlsOpened = await until(() => xel.querySelector<HTMLElement>("td[data-ref=A1]")?.innerText.trim() === "hello there!");
			const noPasswordForXls = !(app as any).commands.findCommand("ingot:set-password")?.checkCallback?.(true);
			return { mismatch, set, afterSet, stillShown, changed, afterChange, removed, afterRemove, xlsNote, xlsWrong, xlsOpened, noPasswordForXls, errors: (window as any).__ingotErrors };
		}, [plain, xls] as const);

		const decrypt = async (b64: string, password: string) => {
			const { xlsx } = await decryptWorkbook(new Uint8Array(Buffer.from(b64, "base64")), password);
			return (await readWorkbook(xlsx, parseXml)).sheets[0]!.cells.get("A2")?.text;
		};
		expect(r.errors).toEqual([]);
		expect(r.mismatch.warning).toContain("don't match");
		expect(r.mismatch.remove).toBe(false);
		expect(r.set.title).toContain("Plain.xlsx");
		expect(await decrypt(r.afterSet, "first pw")).toBe("Rent");
		expect(r.stillShown).toBe(true);
		expect(r.changed.remove).toBe(true);
		await expect(decrypt(r.afterChange, "first pw")).rejects.toThrow();
		expect(await decrypt(r.afterChange, "second pw")).toBe("Rent");
		expect(Buffer.from(r.afterRemove, "base64").subarray(0, 4).toString("hex")).toBe("504b0304");
		expect(r.xlsNote).toContain("Convert to .xlsx");
		expect(r.xlsWrong).toContain("isn't right");
		expect(r.xlsOpened).toBe(true);
		expect(r.noPasswordForXls).toBe(true);
	});

	it("opens a password-protected .ods file (LibreOffice 24.2+ and older) with its password, and saves it encrypted again", async function () {
		await browser.setTimeout({ script: 120000 });
		for (const name of ["libreoffice-password.ods", "libreoffice-password-odf13.ods"]) {
			const book = readFileSync(`tests/fixtures/${name}`).toString("base64");
			const r = await browser.executeObsidian(async ({ app }, book, name) => {
				const until = async <T>(get: () => T, ms = 30000): Promise<T> => {
					for (let t = 0; t < ms; t += 100) {
						const v = get();
						if (v) return v;
						await (window as any).__ingotSettle(100);
					}
					return get();
				};
				const file = await app.vault.createBinary(name, Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
				const leaf = app.workspace.getLeaf("tab");
				await leaf.openFile(file);
				const el = (leaf.view as any).contentEl as HTMLElement;
				const form = await until(() => el.querySelector<HTMLFormElement>("form.ingot-unlock"));
				const input = form!.querySelector<HTMLInputElement>("input")!;
				input.value = "wrong";
				form!.requestSubmit();
				const wrong = await until(() => form!.querySelector(".ingot-unlock-note.mod-warning")?.textContent ?? "");
				input.value = "ingot-test";
				form!.requestSubmit();
				const opened = await until(() => el.querySelector<HTMLElement>("td[data-ref=B1]")?.innerText.trim() === "42");
				el.querySelector<HTMLElement>("td[data-ref=B1]")!.click();
				el.querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "7", bubbles: true }));
				const cell = document.querySelector<HTMLInputElement>(".ingot-input")!;
				cell.value = "7";
				cell.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
				const recalculated = await until(() => el.querySelector<HTMLElement>("td[data-ref=C1]")?.innerText.trim() === "14");
				await (window as any).__ingotSettle(2000);
				const saved = new Uint8Array(await app.vault.readBinary(file));
				let b64 = "";
				for (let i = 0; i < saved.length; i += 0x8000) b64 += String.fromCharCode(...saved.subarray(i, i + 0x8000));
				leaf.detach();
				return { wrong, opened, recalculated, saved: btoa(b64), errors: (window as any).__ingotErrors };
			}, book, name);
			expect(r.wrong).toContain("isn't right");
			expect(r.opened).toBe(true);
			expect(r.recalculated).toBe(true);
			const { unlockOds, decryptOds } = await import("../../../src/crypt/odf");
			const { odsToXlsx } = await import("../../../src/ods");
			const saved = Buffer.from(r.saved, "base64");
			await expect(unlockOds(saved, "wrong")).rejects.toThrow();
			const wb = await readWorkbook(await odsToXlsx(await decryptOds(saved, await unlockOds(saved, "ingot-test")), parseXml), parseXml);
			expect(wb.sheets[0]!.cells.get("B1")?.value).toBe(7);
			expect(wb.sheets[0]!.cells.get("C1")?.value).toBe(14);
			expect(r.errors).toEqual([]);
		}
	});
});
