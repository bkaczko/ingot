// Tab colour, Protect sheet, Insert link, Ctrl+arrow, double-clicking the fill handle and Paste special, from the menus
// and keys, each saved into the file as Excel writes it.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { readFileSync } from "fs";

/** One sheet, "Data": A1:A5 numbers, B1 =A1*2, C1 text, A8 a number below a gap. */
async function book(): Promise<string> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
	const type = "application/vnd.openxmlformats-officedocument.spreadsheetml";
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${type}.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId3" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/styles.xml", `<?xml version="1.0"?><styleSheet xmlns="${main}"><fonts count="2"><font><sz val="11"/></font><font><b/><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" applyFont="1"/></cellXfs></styleSheet>`);
	const num = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`;
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="${main}"><sheetData>`
		+ `<row r="1">${num("A1", 1)}<c r="B1" s="1"><f>A1*2</f><v>2</v></c><c r="C1" t="inlineStr"><is><t>site</t></is></c></row>`
		+ [2, 3, 4, 5].map((r) => `<row r="${r}">${num(`A${r}`, r)}</row>`).join("")
		+ `<row r="8">${num("A8", 8)}</row>`
		+ `</sheetData></worksheet>`);
	return zip.generateAsync({ type: "base64" });
}

describe("Sheet settings, links, keys and Paste special", function () {
	let data = "";

	before(async function () {
		data = await book();
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("sets a tab colour, inserts a link, protects the sheet, jumps with Ctrl+arrow, fills by double-click and pastes values", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			const bytes = Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
			const old = app.vault.getAbstractFileByPath("Props.xlsx");
			if (old) await app.vault.delete(old);
			const f = await app.vault.createBinary("Props.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Props.xlsx#Data!A1", "", false);
			await w.__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const view = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view")!;
			const grid = () => view().querySelector<HTMLElement>(".ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, ...o }));
			const select = (ref: string) => { if (!td(ref).hasClass("is-highlighted") || grid().querySelector(".is-in-range")) td(ref).click(); };
			const settle = async () => { await p.editor.idle(); await w.__ingotSettle(800); };
			const choose = async (title: string) => {
				await w.__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}" in ${[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim()).join(", ")}`);
				item.click();
			};
			const cellMenu = (ref: string) => td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
			const sheet = async () => (await p.workbooks.get(f)).sheets[0];
			const out: Record<string, unknown> = {};

			// Ctrl+Down: to the end of A1:A5, then on to A8; Ctrl+Shift+Right selects to the end of row 1.
			select("A1");
			grid().focus();
			key("ArrowDown", { ...w.__ingotMod });
			const first = view().querySelector(".is-highlighted")?.getAttribute("data-ref");
			key("ArrowDown", { ...w.__ingotMod });
			out.jumps = [first, view().querySelector(".is-highlighted")?.getAttribute("data-ref")];
			select("A1");
			key("ArrowRight", { ...w.__ingotMod, shiftKey: true });
			out.selected = [...grid().querySelectorAll(".is-in-range")].map((el) => el.getAttribute("data-ref"));

			// Double-clicking B1's fill handle fills =A1*2 down as far as column A goes.
			select("B1");
			await w.__ingotSettle(200);
			td("B1").querySelector<HTMLElement>(".ingot-fill-handle")!.dispatchEvent(new MouseEvent("dblclick", { bubbles: true }));
			await settle();
			const s1 = await sheet();
			out.filled = ["B2", "B5", "B6"].map((ref) => s1.cells.get(ref)?.formula ?? null);

			// Paste special › Values: B1:B2's results, without their formulas or bold.
			select("B1");
			key("ArrowDown", { shiftKey: true });
			const d = new DataTransfer();
			grid().dispatchEvent(new ClipboardEvent("copy", { clipboardData: d, bubbles: true, cancelable: true }));
			const copied = d.getData("text/plain");
			const clip = navigator.clipboard as any;
			clip.readText = async () => copied;
			clip.read = async () => [];
			select("D1");
			cellMenu("D1");
			await choose("Paste special…");
			await choose("Values");
			await settle();
			const s2 = await sheet();
			out.values = ["D1", "D2"].map((ref) => [s2.cells.get(ref)?.value, s2.cells.get(ref)?.formula ?? null, s2.cells.get(ref)?.style ?? 0]);

			// Paste special › Formats: B1's bold onto A2, whose number stays.
			select("B1");
			const d2 = new DataTransfer();
			grid().dispatchEvent(new ClipboardEvent("copy", { clipboardData: d2, bubbles: true, cancelable: true }));
			const copied2 = d2.getData("text/plain");
			clip.readText = async () => copied2;
			select("A2");
			cellMenu("A2");
			await choose("Paste special…");
			await choose("Formats");
			await settle();
			const s3 = await sheet();
			out.formats = [s3.cells.get("A2")?.value, s3.cells.get("A2")?.formula ?? null, s3.cells.get("A2")?.style];

			// The tab's menu › Tab color › Green.
			view().querySelector<HTMLElement>(".ingot-tab")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 50, clientY: 50 }));
			await choose("Tab color…");
			await choose("Green");
			await settle();
			out.tab = [(await sheet()).tabColor === "#00b050", view().querySelector(".ingot-tab")?.hasClass("has-color")];

			// Insert link on C1.
			select("C1");
			cellMenu("C1");
			await choose("Insert link…");
			await w.__ingotSettle(300);
			const inputs = [...document.querySelectorAll<HTMLInputElement>(".modal input")];
			inputs[0]!.value = "https://example.com";
			inputs[0]!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await settle();
			out.link = [(await sheet()).hyperlinks?.get("C1"), td("C1").hasClass("ingot-hyperlink"), (await sheet()).cells.get("C1")?.value];

			// Protect sheet with a password; typing in a locked cell is then refused.
			cellMenu("A1");
			await choose("Protect sheet…");
			await w.__ingotSettle(300);
			const pw = [...document.querySelectorAll<HTMLInputElement>(".modal input[type=password]")];
			pw[0]!.value = "pw";
			pw[1]!.value = "pw";
			pw[1]!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await settle();
			const pass = (await sheet()).protection?.password;
			out.protect = [pass?.kind === "hashed" && pass.algorithm === "SHA-512", !!(await sheet()).protection];
			select("A1");
			key("9");
			await w.__ingotSettle(300);
			out.refused = !document.querySelector(".workspace-leaf.mod-active .ingot-input") && [...document.querySelectorAll(".notice")].some((n) => /locked/.test(n.textContent ?? ""));
			return out;
		}, data);
		expect(r.jumps).toEqual(["A5", "A8"]);
		expect(r.selected).toContain("C1");
		expect(r.filled).toEqual(["A2*2", "A5*2", null]);
		expect(r.values).toEqual([[2, null, 0], [4, null, 0]]);
		expect(r.formats).toEqual([2, null, 1]);
		expect(r.tab).toEqual([true, true]);
		expect(r.link).toEqual([{ url: "https://example.com" }, true, "site"]);
		expect(r.protect).toEqual([true, true]);
		expect(r.refused).toBe(true);
	});

	it("in an .ods file: colours a tab, changes a link and groups rows, saved as LibreOffice keeps them", async function () {
		const ods = readFileSync("tests/fixtures/libreoffice-props.ods").toString("base64");
		const r = await browser.executeObsidian(async ({ app }, ods) => {
			const w = window as any;
			const p = (app as any).plugins.plugins.ingot;
			const bytes = Uint8Array.from(atob(ods), (c) => c.charCodeAt(0));
			const old = app.vault.getAbstractFileByPath("Props.ods");
			if (old) await app.vault.delete(old);
			const f = await app.vault.createBinary("Props.ods", bytes.buffer);
			await app.workspace.openLinkText("Props.ods#S!A1", "", false);
			await w.__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const view = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view")!;
			const grid = () => view().querySelector<HTMLElement>(".ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const select = (ref: string) => { if (!td(ref).hasClass("is-highlighted") || grid().querySelector(".is-in-range")) td(ref).click(); };
			const settle = async () => { await p.editor.idle(); await w.__ingotSettle(800); };
			const items = () => [...document.querySelectorAll<HTMLElement>(".menu .menu-item")];
			const choose = async (title: string | RegExp) => {
				await w.__ingotSettle(300);
				const item = items().find((i) => (typeof title === "string" ? i.innerText.trim() === title : title.test(i.innerText.trim())));
				if (!item) throw new Error(`No menu item "${title}" in ${items().map((i) => i.innerText.trim()).join(", ")}`);
				item.click();
			};
			const cellMenu = (ref: string) => td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
			const sheet = async () => (await p.workbooks.get(f)).sheets[0];
			const out: Record<string, unknown> = {};
			out.read = [(await sheet()).tabColor, td("A1").hasClass("ingot-hyperlink")];

			view().querySelector<HTMLElement>(".ingot-tab")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 50, clientY: 50 }));
			await choose("Tab color…");
			await choose("Red");
			await settle();

			select("A1");
			cellMenu("A1");
			await choose("Edit link…");
			await w.__ingotSettle(300);
			const input = document.querySelector<HTMLInputElement>(".modal input")!;
			input.value = "https://ingot.test/x";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await settle();

			select("A8");
			grid().focus();
			grid().dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", shiftKey: true, bubbles: true }));
			cellMenu("A9");
			await choose(/^Group rows 8.9$/);
			await settle();

			// A link on a number is refused up front: LibreOffice keeps links only on text.
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			select("A4");
			cellMenu("A4");
			await choose("Insert link…");
			await w.__ingotSettle(300);
			out.refused = !document.querySelector(".modal input") && [...document.querySelectorAll(".notice")].some((n) => /only be on text/.test(n.textContent ?? ""));

			const s = await sheet();
			out.after = [s.tabColor, s.hyperlinks?.get("A1")?.url, s.outline?.rows.get(8), s.outline?.rows.get(9)];
			const saved = new Uint8Array(await app.vault.readBinary(f));
			let bin = "";
			for (const b of saved) bin += String.fromCharCode(b);
			out.file = btoa(bin);
			return out;
		}, ods);
		const xml = await (await JSZip.loadAsync(Buffer.from(r.file as string, "base64"))).file("content.xml")!.async("string");
		expect(r.read).toEqual(["#00b050", true]);
		expect(r.after).toEqual(["#ff0000", "https://ingot.test/x", 1, 1]);
		expect(r.refused).toBe(true);
		expect(xml).toContain('table:tab-color="#ff0000"');
		expect(xml).toContain('<text:a xlink:href="https://ingot.test/x" xlink:type="simple">site</text:a>');
		// Rows 8 and 9 join the group of rows 5 to 7 beside them, as in Excel: the group now ends after row 9.
		expect(xml).toMatch(/<text:p>9<\/text:p><\/table:table-cell>(?:(?!<table:table-row[ >]).)*<\/table:table-row><\/table:table-row-group><\/table:table>/);
	});
});
