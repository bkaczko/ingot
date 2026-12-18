// What's typed, copied, moved or left alone in a spreadsheet is what ends up in the file. Each of these once wasn't.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";

/** A workbook with a sheet, "Data", and a protected one, "Locked". Formats: 1 date, 2 "31-Mar", 3 time, 4 Text, 5 date and time, 6 unlocked. */
async function book(): Promise<string> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const type = "application/vnd.openxmlformats-officedocument.spreadsheetml";
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="${type}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${type}.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Locked" sheetId="2" r:id="rId2"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/styles.xml", `<?xml version="1.0"?><styleSheet xmlns="${main}"><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="7">${[0, 14, 16, 20, 49, 22].map((id) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0"/>`).join("")}<xf numFmtId="0" fontId="0" fillId="0" borderId="0" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>`);
	const text = (ref: string, v: string, s = 0) => `<c r="${ref}" s="${s}" t="inlineStr"><is><t xml:space="preserve">${v}</t></is></c>`;
	const num = (ref: string, v: number, s = 0) => `<c r="${ref}" s="${s}"><v>${v}</v></c>`;
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="${main}"><sheetData>`
		+ `<row r="1">${num("A1", 46112, 1)}${num("B1", 46112.4375, 5)}${num("C1", 46112, 2)}${num("D1", 0.4375, 3)}${text("E1", "00123")}${num("F1", 1234.56789)}</row>`
		+ `<row r="2">${text("A2", "line one\nline two")}${text("B2", "keep")}</row>`
		+ `<row r="3"><c r="A3" s="4"/></row>`
		+ `</sheetData></worksheet>`);
	zip.file("xl/worksheets/sheet2.xml", `<?xml version="1.0"?><worksheet xmlns="${main}"><sheetData><row r="1">${num("A1", 1)}<c r="D1" s="6"/></row><row r="2"><c r="D2" s="6"/></row></sheetData><sheetProtection sheet="1"/></worksheet>`);
	return zip.generateAsync({ type: "base64" });
}

describe("Ingot and your data", function () {
	let data = "";

	before(async function () {
		data = await book();
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
		await browser.executeObsidian(async ({ app }, data) => {
			const w = window as any;
			const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
			const old = app.vault.getAbstractFileByPath("Data.xlsx");
			if (old) await app.vault.delete(old);
			await app.vault.createBinary("Data.xlsx", bytes.buffer);
			w.$open = async (ref: string) => { await app.workspace.openLinkText(`Data.xlsx#${ref}`, "", false); await w.__ingotSettle(800); };
			w.$grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			w.$td = (ref: string) => w.$grid().querySelector(`td[data-ref=${ref}]`) as HTMLElement;
			// On phones, a tap on the cell that's already selected edits it.
			w.$select = (ref: string) => { if (!w.$td(ref).classList.contains("is-highlighted") || w.$grid().querySelector(".is-in-range")) w.$td(ref).click(); };
			w.$key = (key: string, o: KeyboardEventInit = {}) => w.$grid().dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true, ...o }));
			w.$clip = (type: string, text = "") => {
				const d = new DataTransfer();
				if (text) d.setData("text/plain", text);
				const e = new ClipboardEvent(type, { clipboardData: d, bubbles: true, cancelable: true });
				w.$grid().dispatchEvent(e);
				return d.getData("text/plain");
			};
			w.$file = () => app.vault.getAbstractFileByPath("Data.xlsx");
			w.$sheet = async (i = 0) => (await (app as any).plugins.plugins.ingot.workbooks.get(w.$file())).sheets[i];
			w.$cell = async (ref: string, i = 0) => { const c = (await w.$sheet(i)).cells.get(ref); return c ? [c.value, c.text] : null; };
			w.$type = async (ref: string, value: string) => {
				w.$select(ref);
				w.$key("x");
				const input = document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input")!;
				input.value = value;
				input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
				await w.__ingotSettle(1500);
			};
		}, data);
	});

	it("saves what's typed, in a workbook and in a .csv file", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			const typed = ["+1 555 123 4567", "- milk", "2026-04-01", "10:30", "50%", "$5"];
			await w.$open("Data!A1");
			await w.$type("G1", typed[0]!);
			await w.$type("G2", typed[1]!);
			await w.$type("G3", typed[2]!);
			await w.$type("G4", typed[3]!);
			await w.$type("G5", typed[4]!);
			await w.$type("G6", typed[5]!);
			await w.$type("A3", "00123"); // formatted as Text
			const xlsx: unknown[] = [];
			for (const ref of ["G1", "G2", "G3", "G4", "G5", "G6", "A3"]) xlsx.push(await w.$cell(ref));
			const f = await app.vault.create("people.csv", "when,code,,\nx,y,,\n");
			await p.editor.editMany(f, "people", [{ ref: "A2", input: "2026-04-01" }, { ref: "B2", input: "02135" }, { ref: "A3", input: "+1 555 123 4567" }, { ref: "B3", input: "1.50" }]);
			await p.editor.edit(f, "people", "C3", "=B3*2");
			const csv = await app.vault.read(f);
			await p.editor.edit(f, "people", "H9", "far");
			await p.editor.edit(f, "people", "H9", "");
			const cleared = await app.vault.read(f);
			// Undo puts a file back in its own style, with its empty columns and short rows.
			const steps: string[] = [];
			const now = async () => { steps.push(await app.vault.read(f)); };
			const reset = async (text: string) => { await app.vault.modify(f, text); await w.__ingotSettle(300); };
			await reset("a;b\r\n1;2\r\n");
			await p.editor.editMany(f, "people", ["A1", "B1", "A2", "B2"].map((ref) => ({ ref, input: "" })));
			await p.editor.undo(f);
			await now();
			await reset("a,b,,\n1,2,,\n,,,\n");
			await p.editor.edit(f, "people", "A1", "c");
			await p.editor.edit(f, "people", "F9", "far");
			await p.editor.undo(f);
			await p.editor.undo(f);
			await p.editor.edit(f, "people", "B1", "9");
			await now();
			await reset("a,b\n1,2\n");
			await p.editor.edit(f, "people", "D8", "far");
			await p.editor.edit(f, "people", "A1", "z");
			await p.editor.undo(f);
			await p.editor.edit(f, "people", "D8", "");
			await now();
			await reset("a;b\n1;2;3\n4;5;6\n");
			await app.workspace.getLeaf(true).openFile(f);
			await w.__ingotSettle(800);
			const view = app.workspace.getLeavesOfType("ingot-xlsx").map((l: any) => l.view).find((v: any) => v.file === f);
			await view.restructure(view.workbook.sheets[0], { sheet: "people", axis: "col", at: 2, count: -1 });
			await now();
			await reset("a,b,c\n1\n");
			await w.__ingotSettle(800);
			await view.restructure(view.workbook.sheets[0], { sheet: "people", axis: "col", at: 2, count: -1 });
			await now();
			await p.editor.undo(f);
			await now();
			view.leaf.detach();
			await app.vault.delete(f);
			return { xlsx, csv, same: cleared === csv, steps };
		});
		expect(r.xlsx).toEqual([["+1 555 123 4567", "+1 555 123 4567"], ["- milk", "- milk"], [46113, "2026-04-01"], [0.4375, "10:30"], [0.5, "50%"], [5, "5"], ["00123", "00123"]]);
		expect(r.same).toBe(true);
		expect(r.steps).toEqual(["a;b\r\n1;2\r\n", "a,9,,\n1,2,,\n,,,\n", "a,b\n1,2\n", "a;\n1;3\n4;6\n", "a,c\n1\n", "a,b,c\n1\n"]);
		expect(r.csv).toBe("when,code,,\n2026-04-01,02135,,\n+1 555 123 4567,1.50,=B3*2,\n");
	});

	it("keeps a formula typed here up to date", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("Data!A1");
			await w.$type("H1", "1");
			await w.$type("H2", "=H1*2");
			const first = await w.$cell("H2");
			await w.$type("H1", "10");
			return { first, then: await w.$cell("H2"), shown: w.$td("H2").innerText };
		});
		expect(r).toEqual({ first: [2, "2"], then: [20, "20"], shown: "20" });
	});

	it("copies, fills, cuts and replaces dates, times and text exactly", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("Data!A1");
			const row = async (n: number) => { const out: unknown[] = []; for (const c of "ABCDEF") out.push((await w.$cell(`${c}${n}`))); return out; };
			const was = await row(1);
			w.$select("A1");
			for (let i = 0; i < 5; i++) w.$key("ArrowRight", { shiftKey: true });
			const text = w.$clip("copy");
			w.$select("A5");
			w.$clip("paste", text);
			await w.__ingotSettle(1500);
			const copied = await row(5);
			// Fill down a row.
			w.$select("A5");
			for (let i = 0; i < 5; i++) w.$key("ArrowRight", { shiftKey: true });
			w.$key("ArrowDown", { shiftKey: true });
			w.$grid().focus();
			w.$grid().dispatchEvent(new KeyboardEvent("keydown", { key: "d", bubbles: true, cancelable: true, ...w.__ingotMod }));
			await w.__ingotSettle(1500);
			const filled = await row(6);
			// Cut the first row to row 8.
			w.$select("A1");
			for (let i = 0; i < 5; i++) w.$key("ArrowRight", { shiftKey: true });
			const cutText = w.$clip("cut");
			w.$select("A8");
			w.$clip("paste", cutText);
			await w.__ingotSettle(1500);
			return { was, copied, filled, cut: await row(8), left: await row(1) };
		});
		expect(r.copied).toEqual(r.was);
		expect(r.filled).toEqual(r.was);
		expect(r.cut).toEqual(r.was);
		expect(r.left).toEqual([null, null, null, null, null, null]);
	});

	it("doesn't empty cells that were cut when they can't be pasted, or have changed", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			await w.$open("Data!B2");
			w.$select("B2");
			let text = w.$clip("cut");
			// Onto a protected sheet: refused.
			await w.$open("Locked!C3");
			w.$select("C3");
			w.$clip("paste", text);
			await w.__ingotSettle(1500);
			const locked = [await w.$cell("B2"), await w.$cell("C3", 1)];
			// Cut, then something else lands in that cell before the paste.
			await w.$open("Data!B2");
			w.$select("B2");
			text = w.$clip("cut");
			await p.editor.edit(w.$file(), "Data", "B2", "new");
			await w.__ingotSettle(1500);
			w.$select("D6");
			w.$clip("paste", text);
			await w.__ingotSettle(1500);
			const changed = [await w.$cell("B2"), await w.$cell("D6")];
			// And a plain cut to another place still moves it.
			w.$select("B2");
			text = w.$clip("cut");
			w.$select("D6");
			w.$clip("paste", text);
			await w.__ingotSettle(1500);
			const moved = [await w.$cell("B2"), await w.$cell("D6")];
			// Pasting a cut again while the first paste is still saving doesn't empty what's typed there meanwhile.
			w.$select("D6");
			text = w.$clip("cut");
			w.$select("F8");
			w.$clip("paste", text);
			void p.editor.edit(w.$file(), "Data", "D6", "newer");
			w.$select("G9");
			w.$clip("paste", text);
			await w.__ingotSettle(2000);
			// Nor does pasting a cut whose cells are being typed over.
			const twice = [await w.$cell("D6"), await w.$cell("F8")];
			w.$select("F8");
			text = w.$clip("cut");
			void p.editor.edit(w.$file(), "Data", "F8", "newest");
			w.$select("G9");
			w.$clip("paste", text);
			await w.__ingotSettle(2000);
			const during = [await w.$cell("F8"), await w.$cell("G9")];
			// What's typed there after the paste, while other saves are under way, stays.
			void p.editor.edit(w.$file(), "Data", "H8", "1");
			w.$select("F8");
			text = w.$clip("cut");
			w.$select("G9");
			w.$clip("paste", text);
			await new Promise((done) => window.setTimeout(done, 20));
			void p.editor.edit(w.$file(), "Data", "F8", "last");
			await w.__ingotSettle(2500);
			return { locked, changed, moved, twice, during, after: [await w.$cell("F8"), await w.$cell("G9")] };
		});
		expect(r.locked).toEqual([["keep", "keep"], null]);
		expect(r.changed).toEqual([["new", "new"], null]);
		expect(r.moved).toEqual([null, ["new", "new"]]);
		expect(r.during).toEqual([["newest", "newest"], ["new", "new"]]); // G9 has the text of the second paste, above
		expect(r.after).toEqual([["last", "last"], ["newest", "newest"]]);
		expect(r.twice).toEqual([["newer", "newer"], ["new", "new"]]);
	});

	it("keeps a cell's line breaks when it's opened and left", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("Data!A2");
			w.$select("A2");
			w.$grid().focus();
			w.$key("F2");
			const box = () => document.querySelector<HTMLTextAreaElement>(".workspace-leaf.mod-active .ingot-input")!;
			const renaming = !!document.querySelector(".modal, .view-header-title:focus");
			const opened = { renaming, tag: box().tagName, value: box().value };
			box().blur();
			await w.__ingotSettle(1500);
			const left = await w.$cell("A2");
			w.$select("A2");
			w.$grid().focus();
			w.$key("F2");
			box().value += " more";
			box().dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await w.__ingotSettle(1500);
			return { opened, left: left[0], edited: (await w.$cell("A2"))[0] };
		});
		expect(r).toEqual({ opened: { renaming: false, tag: "TEXTAREA", value: "line one\nline two" }, left: "line one\nline two", edited: "line one\nline two more" });
	});

	it("leaves nothing behind when a save fails", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			const f = w.$file();
			await p.editor.editMany(f, "Data", [{ ref: "H1", input: "1" }, { ref: "H2", input: "=H1+J1" }]);
			const vault = app.vault as any;
			const real = vault.modifyBinary;
			const fail = async (job: () => Promise<unknown>) => {
				vault.modifyBinary = () => Promise.reject(new Error("locked"));
				try { await job(); return "saved"; } catch (e) { return (e as Error).message; } finally { vault.modifyBinary = real; }
			};
			const failed = await fail(() => p.editor.edit(f, "Data", "H1", "1000"));
			await p.editor.edit(f, "Data", "J1", "2");
			const total = await w.$cell("H2");
			const undoFailed = await fail(() => p.editor.undo(f));
			const undone: unknown[] = [];
			while (await p.editor.undo(f)) undone.push([await w.$cell("H1"), await w.$cell("J1")]);
			return { failed, total, undoFailed, undone };
		});
		expect(r).toEqual({ failed: "locked", total: [3, "3"], undoFailed: "locked", undone: [[[1, "1"], null], [null, null]] });
	});

	it("saves what's being typed when another sheet opens, and moves formulas typed in lowercase", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("Data!B2");
			const hush = (e: Event) => e.stopImmediatePropagation();
			document.addEventListener("blur", hush, true);
			w.$select("B2");
			w.$key("x");
			document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input")!.value = "typed";
			[...document.querySelectorAll<HTMLElement>(".workspace-leaf.mod-active .ingot-tab")][1]!.click();
			await w.__ingotSettle(1500);
			document.removeEventListener("blur", hush, true);
			const saved = await w.$cell("B2");
			const locked = w.$td("A1").innerText;
			await w.$open("Data!H1");
			await w.$type("H1", "=f1*2");
			return { saved, locked, formula: (await w.$sheet()).cells.get("H1").formula };
		});
		expect(r).toEqual({ saved: ["typed", "typed"], locked: "1", formula: "F1*2" });
	});

	it("saves what's being typed when another cell is tapped, even on an iPhone, which leaves the text box focused", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("B2");
			const boxes = () => [...w.$grid().querySelectorAll(".is-editing, .is-highlighted")].map((el: any) => el.dataset.ref);
			// Only a finger's own events: the mouse events that move the focus elsewhere don't come.
			const tap = (ref: string) => { for (const type of ["pointerdown", "pointerup"]) w.$td(ref).dispatchEvent(new PointerEvent(type, { pointerType: "touch", button: 0, bubbles: true })); };
			const edit = () => w.$td("B2").dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
			edit();
			w.$grid().querySelector(".ingot-input").value = "typed";
			tap("B2"); // in the text box: keeps typing
			const same = { input: !!w.$grid().querySelector(".ingot-input"), focused: document.activeElement?.className };
			tap("D4");
			const after = { input: !!w.$grid().querySelector(".ingot-input"), boxes: boxes() };
			await w.__ingotSettle(1500);
			const saved = { cell: await w.$cell("B2"), boxes: boxes() };
			// Nothing typed: the edit ends all the same.
			tap("B2");
			if (!w.$grid().querySelector(".ingot-input")) edit();
			tap("E5");
			const untyped = { input: !!w.$grid().querySelector(".ingot-input"), boxes: boxes() };
			await w.__ingotSettle(800);
			return { same, after, saved, untyped, later: { cell: await w.$cell("B2"), boxes: boxes() } };
		});
		expect(r).toEqual({
			same: { input: true, focused: "ingot-input" },
			after: { input: false, boxes: ["D4"] },
			saved: { cell: ["typed", "typed"], boxes: ["D4"] },
			untyped: { input: false, boxes: ["E5"] },
			later: { cell: ["typed", "typed"], boxes: ["E5"] },
		});
	});

	it("saves what's being typed when another file opens in the tab, and shows that file", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			await w.$open("Data!B2");
			// WebKit (iPhone and iPad) doesn't tell a text box that's removed that it lost focus.
			const hush = (e: Event) => e.stopImmediatePropagation();
			document.addEventListener("blur", hush, true);
			w.$select("B2");
			w.$key("x");
			document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input")!.value = "typed";
			const leaf = app.workspace.getMostRecentLeaf()!;
			await leaf.openFile(app.vault.getAbstractFileByPath("Finance/Budget.xlsx") as any);
			await w.__ingotSettle(1500);
			document.removeEventListener("blur", hush, true);
			return { saved: await w.$cell("B2"), cells: w.$grid()?.querySelectorAll("td").length ?? 0, budget: !!w.$td("E10")?.innerText, other: (app.workspace.getMostRecentLeaf()!.view as any).file.path };
		});
		expect(r.saved).toEqual(["typed", "typed"]);
		expect(r.other).toBe("Finance/Budget.xlsx");
		expect(r.cells).toBeGreaterThan(10);
		expect(r.budget).toBe(true);
	});

	it("goes by what was just typed while it's still being saved", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			const quick = (ref: string, value: string) => {
				w.$select(ref);
				w.$key("x");
				const input = document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input")!;
				input.value = value;
				input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			};
			const settle = () => w.__ingotSettle(1000);
			await w.$open("Data!A1");
			await w.$type("H1", "1");
			// Typed over and back again.
			quick("H1", "2");
			quick("H1", "1");
			await settle();
			const back = await w.$cell("H1");
			// Copied, and filled down.
			quick("H1", "5");
			w.$select("H1");
			const copied = w.$clip("copy");
			w.$key("ArrowDown", { shiftKey: true });
			w.$grid().focus();
			w.$grid().dispatchEvent(new KeyboardEvent("keydown", { key: "d", bubbles: true, cancelable: true, ...w.__ingotMod }));
			await settle();
			const filled = await w.$cell("H2");
			// Cleared.
			quick("J1", "gone");
			w.$select("J1");
			w.$key("ArrowDown", { shiftKey: true });
			w.$key("Delete");
			await settle();
			const cleared = await w.$cell("J1");
			// A cell typed into while a row above it is being deleted.
			await w.$type("B4", "four");
			await w.$type("B5", "five");
			const view = app.workspace.getMostRecentLeaf()!.view as any;
			const moving = view.restructure(view.workbook.sheets[0], { sheet: "Data", axis: "row", at: 3, count: -1 });
			w.$select("B4");
			w.$key("x");
			const box = !!document.querySelector(".workspace-leaf.mod-active .ingot-input");
			w.$key("ArrowDown", { shiftKey: true });
			w.$key("Delete");
			await moving;
			await settle();
			const rows = [await w.$cell("B3"), await w.$cell("B4")];
			await w.$type("B3", "FOUR");
			w.$key("z", w.__ingotMod);
			await settle();
			w.$key("z", w.__ingotMod);
			await settle();
			await w.$type("B4", "Four");
			const undone = [await w.$cell("B3"), await w.$cell("B4"), await w.$cell("B5")];
			// Closed in the middle of it.
			await w.$type("H3", "=H1*2");
			quick("H1", "50");
			await app.workspace.getMostRecentLeaf()!.openFile(app.vault.getAbstractFileByPath("Finance/Budget.xlsx") as any);
			await settle();
			return { back, copied, filled, cleared, box, rows, undone, total: await w.$cell("H3"), worker: p.editor.calcs.has("Data.xlsx") };
		});
		expect(r).toEqual({ back: [1, "1"], copied: "5", filled: [5, "5"], cleared: null, box: false, rows: [["four", "four"], ["five", "five"]], undone: [null, ["Four", "Four"], ["five", "five"]], total: [100, "100"], worker: false });
	});

	it("keeps empty cells unlocked, moves a cut that ends in one, and lets an input method finish", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("Locked!D1");
			w.$select("D1");
			w.$key("ArrowDown", { shiftKey: true });
			w.$grid().focus();
			w.$grid().dispatchEvent(new KeyboardEvent("keydown", { key: "d", bubbles: true, cancelable: true, ...w.__ingotMod }));
			await w.__ingotSettle(1500);
			await w.$type("D2", "still open");
			const unlocked = await w.$cell("D2", 1);
			await w.$open("Data!A1");
			await w.$type("K1", "1");
			w.$select("K1");
			w.$key("ArrowDown", { shiftKey: true });
			const text = w.$clip("cut");
			w.$select("L1");
			w.$clip("paste", text);
			await w.__ingotSettle(1500);
			const cut = [text, await w.$cell("K1"), await w.$cell("L1")];
			w.$select("M1");
			w.$key("x");
			const box = () => document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input");
			box()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, isComposing: true }));
			const typing = !!box();
			box()!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
			return { unlocked, cut, typing };
		});
		expect(r).toEqual({ unlocked: ["still open", "still open"], cut: ["1\n", null, [1, "1"]], typing: true });
	});

	it("keeps the grid still while cells are selected, however much the bar says about them", async function () {
		const tops = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("Data!A1");
			await w.$type("C3", "=SUM(F1,F1,F1,F1,F1,F1,F1,F1,F1,F1,F1,F1,F1,F1,F1,F1)");
			const leaf = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view")!;
			leaf.style.width = "300px";
			const at = (ref: string) => { w.$select(ref); return w.$grid().getBoundingClientRect().top as number; };
			const tops = [at("H9"), at("B2"), at("C3"), at("F4")];
			leaf.style.width = "";
			return tops;
		});
		expect(tops.map((t) => Math.round(t - tops[0]!))).toEqual([0, 0, 0, 0]);
	});

	it("on a phone, keeps the sheet tabs hidden until the keyboard has gone", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			if (!document.body.classList.contains("is-phone")) return null;
			await w.$open("B2");
			const view = w.$grid().parentElement as HTMLElement;
			const tabs = () => getComputedStyle(view.querySelector(".ingot-tabs")!).display !== "none";
			const frames = async (n: number) => { for (let i = 0; i < n; i++) await new Promise((f) => requestAnimationFrame(f)); };
			const tap = (ref: string) => { for (const type of ["pointerdown", "pointerup"]) w.$td(ref).dispatchEvent(new PointerEvent(type, { pointerType: "touch", button: 0, bubbles: true })); };
			const out: any = { before: tabs() };
			tap("B2");
			await frames(3);
			out.typing = tabs();
			tap("D4");
			await frames(3);
			out.going = tabs();
			// Typing again before they're back keeps them hidden.
			tap("D4");
			await sleep(1000);
			out.again = tabs();
			tap("E5");
			await sleep(1000);
			out.gone = tabs();
			return out;
		});
		if (r) expect(r).toEqual({ before: true, typing: false, going: false, again: false, gone: true });
	});

	it("keeps the grid still while a cell is edited, and doesn't draw it again when nothing was typed", async function () {
		const r = await browser.executeObsidian(async () => {
			const w = window as any;
			await w.$open("B2");
			const where = () => ["A1", "B2", "C2", "F1", "B5"].map((ref) => { const b = w.$td(ref).getBoundingClientRect(); return [b.left, b.top, b.width, b.height].map((n: number) => Math.round(n)).join(" "); });
			const before = where(), other = w.$td("F1"), grid = w.$grid();
			w.$td("B2").dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
			const input = grid.querySelector(".ingot-input"), box = input.getBoundingClientRect(), cell = w.$td("B2").getBoundingClientRect();
			const at = document.elementFromPoint(box.left + box.width - 4, box.top + box.height / 2);
			await sleep(600);
			const during = where();
			input.blur();
			input.dispatchEvent(new FocusEvent("blur")); // a window without focus (CI) doesn't send its own
			const after = where(), text = w.$td("B2").textContent, kept = w.$td("F1") === other;
			await w.__ingotSettle(800);
			return { before, during, after, text, kept, style: [w.$td("B2").style.minWidth, w.$td("B2").style.height], covers: box.width >= 120 && Math.abs(box.left - cell.left) < 2 && Math.abs(box.height - cell.height) < 3, onTop: at === input };
		});
		expect(r.during).toEqual(r.before);
		expect(r.after).toEqual(r.before);
		expect({ text: r.text, kept: r.kept, style: r.style, covers: r.covers, onTop: r.onTop }).toEqual({ text: "keep", kept: true, style: ["", ""], covers: true, onTop: true });
	});

	it("keeps frozen cells that a note mentions in place", async function () {
		const places = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			if (!app.vault.getAbstractFileByPath("Mentions.md")) await app.vault.create("Mentions.md", "[[Data.xlsx#Data!A1]] [[Data.xlsx#Data!B1]] [[Data.xlsx#Data!A2]]");
			await w.__ingotSettle(1500);
			await w.$open("Data!F1");
			const view = app.workspace.getLeavesOfType("ingot-xlsx").map((l) => l.view as any).find((v) => v.file?.path === "Data.xlsx");
			await view.freeze((await (app as any).plugins.plugins.ingot.workbooks.get(view.file)).sheets[0], 1, 1);
			await w.__ingotSettle(1500);
			return ["A1", "B1", "A2"].map((ref) => {
				const td = w.$grid().querySelector(`td[data-ref=${ref}]`) as HTMLElement;
				return [td.hasClass("ingot-has-notes"), getComputedStyle(td).position];
			});
		});
		expect(places).toEqual([[true, "sticky"], [true, "sticky"], [true, "sticky"]]);
	});

	it("starts another sheet at its top, and find stays put when it jumps to one", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const w = window as any;
			await w.$open("Locked!A1");
			const view = app.workspace.getLeavesOfType("ingot-xlsx").map((l) => l.view as any).find((v) => v.file?.path === "Data.xlsx");
			const tab = (i: number) => document.querySelectorAll<HTMLElement>(".workspace-leaf.mod-active .ingot-tab")[i]!.click();
			w.$grid().style.maxHeight = "150px";
			w.$grid().scrollTop = 200;
			const before = w.$grid().scrollTop > 0;
			tab(0);
			const top = w.$grid().scrollTop;
			tab(1);
			view.openFind();
			const boxes = () => [...document.querySelectorAll<HTMLInputElement>(".workspace-leaf.mod-active .ingot-find-input")];
			const [find, replace] = boxes();
			replace!.value = "new";
			find!.value = "k";
			find!.dispatchEvent(new Event("input", { bubbles: true }));
			const [f, p] = boxes();
			const out = { before, top, sheet: view.sheetIndex, selected: view.highlight, find: f!.value, caret: [f!.selectionStart, f!.selectionEnd], focused: document.activeElement === f, replace: p!.value };
			w.$grid().style.maxHeight = "";
			view.findHost().close();
			return out;
		});
		expect(r).toEqual({ before: true, top: 0, sheet: 0, selected: "B2", find: "k", caret: [1, 1], focused: true, replace: "new" });
	});

	it("works out a what-if data table again when what it depends on changes", async function () {
		const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
		const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
		const type = "application/vnd.openxmlformats-officedocument.spreadsheetml";
		const zip = new JSZip();
		zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/></Types>`);
		zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
		zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="What if" sheetId="1" r:id="rId1"/></sheets></workbook>`);
		zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
		// C2 = A2*B2; B5:B7 puts A5:A7 into A2 and shows C2 (through B4) for each.
		zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="${main}"><sheetData>`
			+ '<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>2</v></c><c r="C2"><f>A2*B2</f><v>2</v></c></row>'
			+ '<row r="4"><c r="B4"><f>C2</f><v>2</v></c></row>'
			+ '<row r="5"><c r="A5"><v>1</v></c><c r="B5"><f t="dataTable" ref="B5:B7" dt2D="0" dtr="0" r1="A2"/><v>2</v></c></row>'
			+ '<row r="6"><c r="A6"><v>2</v></c><c r="B6"><v>4</v></c></row>'
			+ '<row r="7"><c r="A7"><v>3</v></c><c r="B7"><v>6</v></c></row>'
			+ "</sheetData></worksheet>");
		const bytes = await zip.generateAsync({ type: "base64" });
		const r = await browser.executeObsidian(async ({ app }, bytes) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = await app.vault.createBinary("What if.xlsx", Uint8Array.from(atob(bytes), (c) => c.charCodeAt(0)).buffer);
			await p.editor.edit(f, "What if", "B2", "3");
			const wb = await p.workbooks.get(f);
			return ["B5", "B6", "B7", "A2"].map((ref) => wb.sheets[0].cells.get(ref)?.value);
		}, bytes);
		expect(r).toEqual([3, 6, 9, 1]);
	});
});
