// .ods files in a real Obsidian: shown with their values and formats, edited and saved into the file, and converted to .xlsx.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

describe(".ods files", function () {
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

	it("edits an .ods file in place, undoes, inserts a row, freezes and comments, shows it in notes, refuses what it can't save, and converts it to .xlsx", async function () {
		const book = readFileSync("tests/fixtures/budget.ods").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Budget.ods", bytes.buffer);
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
			const viewType = leaf.view.getViewType();
			const amount = cellText("B2");
			const info = el().querySelector(".ingot-cellinfo")?.textContent ?? "";
			const formatShown = !!el().querySelector(".ingot-format");
			// Typing into a cell saves it into the .ods file.
			el().querySelector<HTMLElement>("td[data-ref=A2]")!.click();
			el().querySelector(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "H", bubbles: true }));
			const input = await until(() => document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input"));
			input!.value = "Housing";
			input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const edited = await until(() => cellText("A2") === "Housing");
			await (plugins as any).ingot.editor.idle();
			const saved = new Uint8Array(await app.vault.readBinary(file));
			// Still an OpenDocument file: its type stored first.
			const stillOds = new TextDecoder().decode(saved.subarray(30, 84)) === "mimetypeapplication/vnd.oasis.opendocument.spreadsheet";
			// Read again from the file, in a fresh view.
			const again = app.workspace.getLeaf("split");
			await again.openFile(file);
			leaf.detach();
			const el2 = () => (again.view as any).contentEl as HTMLElement;
			const reread = await until(() => el2().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() === "Housing");
			// Undo puts the file's contents back.
			await (plugins as any).ingot.editor.undo(file);
			const undone = await until(() => el2().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() === "Rent");
			// Inserting a row moves the cells below it, in the .ods file; undo puts the file back exactly as it was.
			const now = new Uint8Array(await app.vault.readBinary(file)).join(",");
			const view = again.view as any;
			await view.restructure(view.workbook.sheets[0], { sheet: view.workbook.sheets[0].name, axis: "row", at: 2, count: 1 });
			await (plugins as any).ingot.editor.idle();
			const inserted = await until(() => el2().querySelector<HTMLElement>("td[data-ref=A3]")?.innerText.trim() === "Rent")
				&& (el2().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() ?? "") === ""
				&& new TextDecoder().decode(new Uint8Array(await app.vault.readBinary(file)).subarray(30, 84)) === "mimetypeapplication/vnd.oasis.opendocument.spreadsheet";
			await (plugins as any).ingot.editor.undo(file);
			await (plugins as any).ingot.editor.idle();
			const notice = Array.from(document.querySelectorAll(".notice")).map((n) => n.textContent).join(" ");
			const untouched = await until(() => el2().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() === "Rent")
				&& new Uint8Array(await app.vault.readBinary(file)).join(",") === now;
			// Freezing the top row and adding a comment are saved into the .ods file, and read back from it in a fresh view.
			await view.freeze(view.workbook.sheets[0], 1, 0);
			await (plugins as any).ingot.editor.idle();
			await view.comment(view.workbook.sheets[0], "C2", "Checked");
			await (plugins as any).ingot.editor.idle();
			// Merging cells, a filter showing only Rent and Fun, and a new chart are saved into the .ods file too.
			await view.mergeCells(view.workbook.sheets[0], { r1: 8, c1: 1, r2: 9, c2: 3 }, true, false);
			await (plugins as any).ingot.editor.idle();
			await view.changeFilter(view.workbook.sheets[0], { range: { r1: 1, c1: 1, r2: 4, c2: 3 }, columns: new Map() }, { add: true });
			await (plugins as any).ingot.editor.idle();
			const af = await until(() => view.workbook.sheets[0].autoFilters?.[0]);
			await view.changeFilter(view.workbook.sheets[0], af, { columns: new Map([[1, { values: ["Rent", "Fun"], blank: false }]]) });
			await (plugins as any).ingot.editor.idle();
			view.newChart(view.workbook.sheets[0], { r1: 1, c1: 1, r2: 4, c2: 3 });
			const chartForm = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
			const title = chartForm!.querySelector<HTMLInputElement>(".ingot-chart-title-input")!;
			title.value = "Spend";
			title.dispatchEvent(new Event("input", { bubbles: true }));
			Array.from(chartForm!.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === "Insert")!.click();
			const chartSaved = await until(() => !document.querySelector(".modal .ingot-chart-form"));
			await (plugins as any).ingot.editor.idle();
			// Sheets: the + after the tabs adds one, which is then renamed.
			const plus = await until(() => el2().querySelector<HTMLElement>(".ingot-tab-add"));
			plus?.click();
			await until(() => view.workbook.sheets.length === 3);
			await (plugins as any).ingot.editor.idle();
			await view.changeSheet({ kind: "rename", sheet: view.workbook.sheets[1].name, name: "Extra" }, "Extra");
			await (plugins as any).ingot.editor.idle();
			const third = app.workspace.getLeaf("split");
			await third.openFile(file);
			const wb3 = await until(() => (third.view as any).workbook);
			const thirdEl = (third.view as any).contentEl as HTMLElement;
			const spend = await until(() => [...thirdEl.querySelectorAll<HTMLElement>(".ingot-chart:not(.ingot-chart-pane)")].some((el) => el.getAttribute("aria-label") === "Spend"));
			const s3 = wb3?.sheets[0];
			const kept = {
				frozen: s3.frozen, comment: s3.comments?.get("C2")?.text, ods: new TextDecoder().decode(new Uint8Array(await app.vault.readBinary(file)).subarray(30, 84)),
				merged: (s3.merges ?? []).some((m: any) => m.r1 === 8 && m.c1 === 1 && m.r2 === 9 && m.c2 === 3),
				filter: [...(s3.autoFilters?.[0]?.columns.get(1)?.values ?? [])], hidden: [...(s3.hiddenRows ?? [])], chart: chartSaved && spend,
				sheets: wb3.sheets.map((x: any) => x.name),
			};
			third.detach();
			// In a note: a live value and a table.
			await app.vault.create("Note.md", "Rent is `cell: Budget.ods#Budget!B2`.\n\n![[Budget.ods#Budget!A1:C3]]\n");
			const noteLeaf = app.workspace.getLeaf("split");
			await noteLeaf.openFile(app.vault.getAbstractFileByPath("Note.md") as any, { state: { mode: "preview" } } as any);
			const noteEl = (noteLeaf.view as any).containerEl as HTMLElement;
			const live = await until(() => Array.from(noteEl.querySelectorAll<HTMLElement>(".ingot-cell")).map((c) => c.textContent ?? "").find((t) => /1,500/.test(t)) ?? "");
			const table = await until(() => noteEl.querySelector("table")?.textContent ?? "");
			noteLeaf.detach();
			// The command still saves a copy as .xlsx.
			app.workspace.setActiveLeaf(again, { focus: true });
			(app as any).commands.executeCommandById("ingot:convert-to-xlsx");
			const converted = await until(() => !!app.vault.getAbstractFileByPath("Budget.xlsx"));
			return { opened, viewType, amount, info, formatShown, edited, stillOds, reread, undone, inserted, notice, untouched, kept, live, table, converted, errors: (window as any).__ingotErrors };
		}, book);
		await browser.saveScreenshot(`.e2e-output/${device()}-ods.png`);
		expect(r.errors).toEqual([]);
		expect(r.opened).toBe(true);
		expect(r.viewType).toBe("ingot-xlsx");
		expect(r.amount).toContain("1,500");
		expect(r.info.toLowerCase()).not.toContain("read-only");
		expect(r.formatShown).toBe(true);
		expect(r.edited).toBe(true);
		expect(r.stillOds).toBe(true);
		expect(r.reread).toBe(true);
		expect(r.undone).toBe(true);
		expect(r.inserted).toBe(true);
		expect(r.notice).not.toContain("can't");
		expect(r.untouched).toBe(true);
		expect(r.kept).toEqual({ frozen: { rows: 1, cols: 0 }, comment: "Checked", ods: "mimetypeapplication/vnd.oasis.opendocument.spreadsheet", merged: true, filter: ["Rent", "Fun"], hidden: [3], chart: true, sheets: ["Budget", "Extra", "Net Worth"] });
		expect(r.live).toContain("1,500");
		expect(r.table).toContain("Rent");
		expect(r.converted).toBe(true);
	});

	it("says why a damaged .ods file can't be shown, and asks for a password-protected one's password", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const zipOf = async (files: Record<string, string>) => {
				// A stored (uncompressed) zip, built by hand so the test needs nothing in the page.
				const enc = new TextEncoder();
				const parts: Uint8Array[] = [], central: Uint8Array[] = [];
				let offset = 0;
				const crcTable = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
				const crc = (b: Uint8Array) => { let c = 0xffffffff; for (const x of b) c = crcTable[(c ^ x) & 0xff]! ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
				for (const [name, text] of Object.entries(files)) {
					const n = enc.encode(name), d = enc.encode(text), c = crc(d);
					const h = new DataView(new ArrayBuffer(30));
					h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);
					const ch = new DataView(new ArrayBuffer(46));
					ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint32(16, c, true); ch.setUint32(20, d.length, true); ch.setUint32(24, d.length, true); ch.setUint16(28, n.length, true); ch.setUint32(42, offset, true);
					parts.push(new Uint8Array(h.buffer), n, d);
					central.push(new Uint8Array(ch.buffer), n);
					offset += 30 + n.length + d.length;
				}
				const size = central.reduce((a, b) => a + b.length, 0);
				const end = new DataView(new ArrayBuffer(22));
				end.setUint32(0, 0x06054b50, true); end.setUint16(8, Object.keys(files).length, true); end.setUint16(10, Object.keys(files).length, true); end.setUint32(12, size, true); end.setUint32(16, offset, true);
				const all = [...parts, ...central, new Uint8Array(end.buffer)];
				const out = new Uint8Array(all.reduce((a, b) => a + b.length, 0));
				let at = 0;
				for (const p of all) { out.set(p, at); at += p.length; }
				return out.buffer;
			};
			const message = async (name: string, data: ArrayBuffer) => {
				const file = await app.vault.createBinary(name, data);
				const leaf = app.workspace.getLeaf(false);
				await leaf.openFile(file);
				for (let t = 0; t < 8000; t += 100) {
					const el = (leaf.view as any).contentEl as HTMLElement;
					const text = el.querySelector(".ingot-error")?.textContent;
					if (text) return text as string;
					if (el.querySelector("form.ingot-unlock")) return "asks for its password";
					await (window as any).__ingotSettle(100);
				}
				return "";
			};
			return {
				locked: await message("Locked.ods", await zipOf({ mimetype: "application/vnd.oasis.opendocument.spreadsheet", "META-INF/manifest.xml": '<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data/></manifest:file-entry></manifest:manifest>', "content.xml": "x" })),
				damaged: await message("Damaged.ods", new Uint8Array([80, 75, 3, 4, 1, 2, 3]).buffer),
				broken: await message("Broken.ods", await zipOf({ mimetype: "application/vnd.oasis.opendocument.spreadsheet", "content.xml": "<office:document-content xmlns:office='urn:oasis:names:tc:opendocument:xmlns:office:1.0'><office:body><office:spreadsheet><unclosed></office:spreadsheet>" })),
				errors: (window as any).__ingotErrors,
			};
		});
		expect(r.locked).toBe("asks for its password");
		expect(r.damaged).toContain("damaged");
		expect(r.broken).toContain("damaged");
	});

	it("sets, changes and removes an .ods file's password, and changes a LibreOffice chart's title and kind", async function () {
		const book = readFileSync("tests/fixtures/libreoffice-pictures-charts.ods").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Charts.ods", bytes.buffer);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const ingot = { ingot: (plugins as any).ingot };
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const el = () => (leaf.view as any).contentEl as HTMLElement;
			await until(() => el().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() === "Jan");
			// The command and the file menu's item are offered for an .ods file.
			const offered = !!(app as any).commands.findCommand("ingot:set-password")?.checkCallback?.(true);
			// An encrypted .ods file is a zip of its type, its manifest and one encrypted part.
			const encrypted = async () => new TextDecoder("latin1").decode(new Uint8Array(await app.vault.readBinary(file))).includes("encrypted-package");
			await ingot.ingot.editor.setPassword(file, "first pw");
			await ingot.ingot.editor.idle();
			const locked = await encrypted();
			// Unlocked for this session: it still shows, and an edit is saved with the password.
			const again = app.workspace.getLeaf("split");
			await again.openFile(file);
			const el2 = () => (again.view as any).contentEl as HTMLElement;
			const shows = await until(() => el2().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim() === "Jan");
			await ingot.ingot.editor.setPassword(file, "second pw");
			await ingot.ingot.editor.idle();
			const changed = await encrypted();
			await ingot.ingot.editor.setPassword(file, "");
			await ingot.ingot.editor.idle();
			const removed = !(await encrypted());
			again.detach();
			// Edit chart on one of LibreOffice's charts: a new title and kind, saved into its chart object.
			const chartEl = await until(() => Array.from(el().querySelectorAll<HTMLElement>(".ingot-chart:not(.ingot-chart-pane)")).find((c) => c.getAttribute("aria-label") === "Sales and costs"));
			const button = chartEl?.querySelector<HTMLButtonElement>(".ingot-chart-edit");
			button?.click();
			const modal = await until(() => document.querySelector<HTMLElement>(".modal .ingot-chart-form"));
			const colours = !!modal?.querySelector(".ingot-chart-color, .ingot-chart-labels, .ingot-chart-min");
			const setInput = (input: HTMLInputElement | HTMLSelectElement, v: string) => {
				input.value = v;
				input.dispatchEvent(new Event(input instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
			};
			setInput(modal!.querySelector<HTMLInputElement>(".ingot-chart-title-input")!, "Sales 2026");
			setInput(modal!.querySelector<HTMLSelectElement>(".ingot-chart-kind")!, "line");
			Array.from(modal!.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === "Save")!.click();
			const closed = await until(() => !document.querySelector(".modal .ingot-chart-form"));
			await ingot.ingot.editor.idle();
			const third = app.workspace.getLeaf("split");
			await third.openFile(file);
			const el3 = () => (third.view as any).contentEl as HTMLElement;
			const retitled = await until(() => Array.from(el3().querySelectorAll<HTMLElement>(".ingot-chart:not(.ingot-chart-pane)")).some((c) => c.getAttribute("aria-label") === "Sales 2026"));
			const notice = Array.from(document.querySelectorAll(".notice")).map((n) => n.textContent).join(" ");
			return { offered, locked, shows, changed, removed, button: !!button, colours, closed, retitled, notice, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.errors).toEqual([]);
		expect(r).toMatchObject({ offered: true, locked: true, shows: true, changed: true, removed: true, button: true, colours: false, closed: true, retitled: true });
		expect(r.notice).not.toContain("Couldn't");
	});

	it("adds a dropdown and a formatting rule, deletes a picture and copies the sheet in an .ods file", async function () {
		const book = readFileSync("tests/fixtures/libreoffice-pictures-charts.ods").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Rules.ods", bytes.buffer);
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const idle = () => (plugins as any).ingot.editor.idle();
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			await until(() => view.contentEl.querySelector("td[data-ref=A2]")?.innerText.trim() === "Jan");
			const setInput = (input: HTMLInputElement | HTMLSelectElement, v: string) => {
				input.value = v;
				input.dispatchEvent(new Event(input instanceof HTMLSelectElement ? "change" : "input", { bubbles: true }));
			};
			const save = async (modal: HTMLElement) => {
				Array.from(modal.querySelectorAll<HTMLButtonElement>("button")).find((b) => b.textContent === "Save")!.click();
				const closed = await until(() => !document.querySelector(".modal"));
				await idle();
				return closed;
			};
			// A rule: B2:B4 over 1, as the window first offers it (red fill and text).
			view.newCondition(view.workbook.sheets[0], { r1: 2, c1: 2, r2: 4, c2: 2 });
			let modal = (await until(() => document.querySelector<HTMLElement>(".modal")))!;
			setInput(modal.querySelector<HTMLInputElement>("input[aria-label=Value]")!, "1");
			const ruled = await save(modal);
			// A check: a dropdown of Yes and No, in D2:D4.
			view.editValidation(view.workbook.sheets[0], { r1: 2, c1: 4, r2: 4, c2: 4 });
			modal = (await until(() => document.querySelector<HTMLElement>(".modal")))!;
			setInput(modal.querySelector<HTMLSelectElement>("select")!, "list");
			setInput((await until(() => document.querySelector<HTMLInputElement>(".modal input[aria-label=Source]")))!, "Yes,No");
			const checked = await save(modal);
			// A picture deleted.
			const pictures = () => view.chartsShown.filter((x: any) => x.kind === "picture");
			const count = (await until(() => pictures().length)) as number;
			view.deleteObject(pictures()[0]);
			await idle();
			const fewer = await until(() => pictures().length === count - 1);
			// A copy of the sheet, with its rule and check.
			const first = view.workbook.sheets[0].name;
			await view.duplicateSheet(first);
			await idle();
			const again = app.workspace.getLeaf("split");
			await again.openFile(file);
			const wb = await until(() => (again.view as any).workbook);
			const sheets = wb.sheets.filter((s: any) => s.name.startsWith(first));
			const notice = Array.from(document.querySelectorAll(".notice")).map((n) => n.textContent).join(" ");
			return {
				ruled, checked, fewer, notice, names: sheets.map((s: any) => s.name.slice(first.length)),
				rules: sheets.map((s: any) => (s.conditions ?? []).filter((c: any) => c.rules.some((x: any) => x.type === "cellIs" && x.operator === "greaterThan" && x.formulas[0] === "1")).length),
				lists: sheets.map((s: any) => (s.validations ?? []).filter((v: any) => v.type === "list" && v.formula1 === '"Yes,No"').length),
				errors: (window as any).__ingotErrors,
			};
		}, book);
		expect(r.errors).toEqual([]);
		expect(r).toMatchObject({ ruled: true, checked: true, fewer: true, names: ["", " (2)"], rules: [1, 1], lists: [1, 1] });
		expect(r.notice).not.toContain("can't");
		expect(r.notice).not.toContain("Couldn't");
	});
});
