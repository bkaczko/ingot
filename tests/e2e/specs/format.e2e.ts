// Formatting cells, resizing columns, and .csv files, in a real Obsidian. Runs on every configured device; dragging a
// column's edge with a mouse runs on desktop only (touch.e2e.ts drags it with a finger on Android).
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { readFileSync } from "fs";

/** A long sheet (drawn a stretch at a time) where every 10th row is tall and every 25th is a thin spacer. */
async function tallRows(rows: number): Promise<Uint8Array> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"><sheets><sheet name="Tall" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	const body: string[] = [];
	for (let r = 1; r <= rows; r++) {
		const ht = r % 25 === 0 ? ' ht="6" customHeight="1"' : r % 10 === 0 ? ' ht="45" customHeight="1"' : "";
		body.push(r % 25 === 0 ? `<row r="${r}"${ht}/>` : `<row r="${r}"${ht}><c r="A${r}"><v>${r}</v></c></row>`);
	}
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${body.join("")}</sheetData></worksheet>`);
	return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

describe("Formatting, column widths and CSV files", function () {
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

	it("formats cells from the keyboard and the format menu, and undoes", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, ...o }));
			const style = async (ref: string) => {
				const wb = await p.workbooks.get(f);
				const s = wb.sheets[0];
				return wb.styles[s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0];
			};
			const choose = async (title: string) => {
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}" in ${[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim()).join(", ")}`);
				item.click();
			};
			const formatButton = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-format")!;

			// Select B4:C5 and press Ctrl+B.
			// The link selected it already; tapping a selected cell on a phone would start editing it.
			if (!td("B4").hasClass("is-highlighted")) td("B4").click();
			grid().focus();
			key("ArrowDown", { shiftKey: true });
			key("ArrowRight", { shiftKey: true });
			key("b", { ...(window as any).__ingotMod });
			await (window as any).__ingotSettle(1500);
			const bold = { file: (await style("C5")).bold, shown: getComputedStyle(td("C5")).fontWeight, outside: (await style("D4")).bold ?? null };

			// Fill colour from the format button's menu.
			formatButton().click();
			await choose("Fill color…");
			await choose("Light yellow");
			await (window as any).__ingotSettle(1500);
			const fill = { file: (await style("B4")).fill, shown: getComputedStyle(td("B4")).backgroundColor };

			// A number format, then undo it.
			const before = td("B4").innerText;
			formatButton().click();
			await choose("Number format…");
			await choose("Percent (12%)");
			await (window as any).__ingotSettle(1500);
			const percent = td("B4").innerText;
			grid().focus();
			key("z", { ...(window as any).__ingotMod });
			await (window as any).__ingotSettle(1500);
			const undone = td("B4").innerText;

			// Right-click › Format… › Clear formatting.
			td("B4").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
			await choose("Format…");
			await choose("Clear formatting");
			await (window as any).__ingotSettle(1500);
			const cleared = await style("B4");
			return { bold, fill, before, percent, undone, cleared: { bold: cleared?.bold ?? null, fill: cleared?.fill ?? null } };
		});
		expect(r.bold).toEqual({ file: true, shown: "700", outside: null });
		expect(r.fill).toEqual({ file: "#fff2cc", shown: "rgb(255, 242, 204)" });
		expect(r.percent).toMatch(/%$/);
		expect(r.undone).toBe(r.before);
		expect(r.cleared).toEqual({ bold: null, fill: null });
	});

	it("sets a custom number format and colour, vertical alignment, text direction and indent", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const style = async (ref: string) => {
				const wb = await p.workbooks.get(f);
				const s = wb.sheets[0];
				return wb.styles[s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0];
			};
			const choose = async (title: string) => {
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}" in ${[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim()).join(", ")}`);
				item.click();
			};
			const formatButton = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-format")!;
			// Types into the open window's text box and presses Save.
			const fill = async (text: string) => {
				await (window as any).__ingotSettle(300);
				const modal = document.querySelector<HTMLElement>(".modal")!;
				const input = modal.querySelector<HTMLInputElement>("input[type=text]")!;
				input.value = text;
				input.dispatchEvent(new Event("input", { bubbles: true }));
				const preview = modal.querySelector<HTMLElement>(".ingot-format-preview")?.innerText ?? null;
				[...modal.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText === "Save")!.click();
				await (window as any).__ingotSettle(1500);
				return preview;
			};
			if (!td("B4").hasClass("is-highlighted")) td("B4").click();

			formatButton().click();
			await choose("Number format…");
			await choose("Custom…");
			const preview = await fill('#,##0.0" kg"');
			const custom = { file: (await style("B4")).fmt, shown: td("B4").innerText };

			formatButton().click();
			await choose("Fill color…");
			await choose("Custom…");
			await fill("#1f77b4");
			const color = { file: (await style("B4")).fill, shown: getComputedStyle(td("B4")).backgroundColor };

			formatButton().click();
			await choose("Vertical alignment…");
			await choose("Top");
			await (window as any).__ingotSettle(1500);
			formatButton().click();
			await choose("Text direction…");
			await choose("Up (90°)");
			await (window as any).__ingotSettle(1500);
			formatButton().click();
			await choose("Increase indent");
			await (window as any).__ingotSettle(1500);
			const s = await style("B4");
			const turned = td("B4").querySelector<HTMLElement>(".ingot-turned");
			return {
				preview, custom, color,
				file: { valign: s.valign, rotate: s.rotate, indent: s.indent },
				shown: { valign: getComputedStyle(td("B4")).verticalAlign, writing: turned ? getComputedStyle(turned).writingMode : null, indented: parseFloat(getComputedStyle(td("B4")).paddingLeft) > 8 },
			};
		});
		expect({ preview: r.preview, shown: r.custom.shown }).toEqual({ preview: expect.stringMatching(/shows as -?[\d,]+\.\d kg$/), shown: expect.stringMatching(/ kg$/) });
		expect(r.custom.file).toBe('#,##0.0" kg"');
		expect(r.color).toEqual({ file: "#1f77b4", shown: "rgb(31, 119, 180)" });
		expect(r.file).toEqual({ valign: "top", rotate: 90, indent: 1 });
		expect(r.shown).toEqual({ valign: "top", writing: "vertical-rl", indented: true });
	});

	it("changes the font, draws a diagonal border, and adds, edits and deletes a comment", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const leaf = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active")!;
			const td = (ref: string) => leaf().querySelector<HTMLElement>(`.ingot-grid td[data-ref=${ref}]`)!;
			const sheet = async () => (await p.workbooks.get(f)).sheets[0];
			const style = async (ref: string) => {
				const wb = await p.workbooks.get(f);
				const s = wb.sheets[0];
				return wb.styles[s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0];
			};
			const items = () => [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim());
			const choose = async (title: string) => {
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}" in ${items().join(", ")}`);
				item.click();
			};
			const cellMenu = (ref: string) => {
				// On a phone a second tap on the selected cell edits it, so tap only to select.
				if ((app.workspace as any).activeLeaf.view.highlight !== ref) td(ref).click();
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
			};
			const writeComment = async (text: string) => {
				await (window as any).__ingotSettle(300);
				const area = document.querySelector<HTMLTextAreaElement>(".modal textarea.ingot-comment-input")!;
				area.value = text;
				document.querySelector<HTMLElement>(".modal button.mod-cta")!.click();
				await (window as any).__ingotSettle(1500);
			};

			// Format… › Font… › Georgia.
			cellMenu("B4");
			await choose("Format…");
			await choose("Font…");
			await choose("Georgia");
			await (window as any).__ingotSettle(1500);
			const font = { file: (await style("B4")).font ?? null, shown: getComputedStyle(td("B4")).fontFamily };

			// Format… › Borders… › Diagonal down border.
			cellMenu("C5");
			await choose("Format…");
			await choose("Borders…");
			await choose("Diagonal down border");
			await (window as any).__ingotSettle(1500);
			const diagonal = { file: (await style("C5")).diagonal ?? null, shown: getComputedStyle(td("C5"), "::before").backgroundImage };

			// Add a note, then edit it, then delete it.
			cellMenu("D4");
			const fresh = items();
			await choose("New note");
			await writeComment("Check with the landlord");
			const added = { file: (await sheet()).comments?.get("D4")?.text ?? null, marked: td("D4").classList.contains("ingot-commented"), shown: leaf().querySelector<HTMLElement>(".ingot-comment")?.innerText ?? null };
			cellMenu("D4");
			const commented = items();
			await choose("Edit note");
			await writeComment("Check with the landlord before March");
			const edited = (await sheet()).comments?.get("D4")?.text ?? null;
			cellMenu("D4");
			await choose("Delete note");
			await (window as any).__ingotSettle(1500);
			const deleted = { file: (await sheet()).comments?.get("D4") ?? null, marked: td("D4").classList.contains("ingot-commented") };
			return { font, diagonal, fresh: fresh.includes("New note") && fresh.includes("New comment") && !fresh.includes("Delete note"), commented: commented.includes("Edit note") && commented.includes("Delete note") && !commented.includes("New comment"), added, edited, deleted, errors: (window as any).__ingotErrors };
		});
		expect(r.font.file).toBe("Georgia");
		expect(r.font.shown).toMatch(/^"?Georgia"?,/);
		expect(r.diagonal.file).toMatchObject({ down: true });
		expect(r.diagonal.shown).toContain("linear-gradient");
		expect(r.fresh).toBe(true);
		expect(r.commented).toBe(true);
		expect(r.added).toEqual({ file: "Check with the landlord", marked: true, shown: "Check with the landlord" });
		expect(r.edited).toBe("Check with the landlord before March");
		expect(r.deleted).toEqual({ file: null, marked: false });
		expect(r.errors).toEqual([]);
	});

	it("on a protected sheet, changes only what Excel would allow", async function () {
		// Budget with B2 unlocked, protected so that rows can be inserted but not deleted, and cells not formatted.
		const zip = await JSZip.loadAsync(readFileSync("tests/e2e/vault/Finance/Budget.xlsx"));
		const styles = await zip.file("xl/styles.xml")!.async("string");
		const n = Number(/<cellXfs count="(\d+)"/.exec(styles)![1]);
		zip.file("xl/styles.xml", styles.replace(/<cellXfs count="\d+">(.*?)<\/cellXfs>/, (_m, xfs: string) => `<cellXfs count="${n + 1}">${xfs}<xf xfId="0" borderId="0" fillId="0" fontId="0" numFmtId="164" applyProtection="1"><protection locked="0"/></xf></cellXfs>`));
		const sheet1 = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		zip.file("xl/worksheets/sheet1.xml", sheet1.replace(/<c r="B2" s="\d+"/, `<c r="B2" s="${n}"`).replace("</sheetData>", '</sheetData><sheetProtection sheet="1" objects="1" scenarios="1" insertRows="0"/>'));
		const book = Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const p = (app as any).plugins.plugins.ingot;
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const f = app.vault.getAbstractFileByPath("Finance/Protected.xlsx") ?? await app.vault.createBinary("Finance/Protected.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Protected.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(800);
			// Dismissed as a tap does it: from Obsidian 1.16 a phone shows one at a time, and one only taken off the page still counts.
			const dismiss = () => document.querySelectorAll<HTMLElement>(".notice").forEach((x) => x.click());
			dismiss();
			const leaf = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active")!;
			const td = (ref: string) => leaf().querySelector<HTMLElement>(`.ingot-grid td[data-ref=${ref}]`)!;
			const grid = () => leaf().querySelector<HTMLElement>(".ingot-grid-wrap")!;
			const cell = async (ref: string) => (await p.workbooks.get(f)).sheets[0].cells.get(ref);
			const notices = () => {
				const out = [...document.querySelectorAll<HTMLElement>(".notice")].map((x) => x.innerText.trim());
				dismiss();
				return out;
			};
			const choose = async (title: string) => {
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}"`);
				item.click();
			};
			const cellMenu = (ref: string) => {
				if ((app.workspace as any).activeLeaf.view.highlight !== ref) td(ref).click();
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
			};

			cellMenu("C2");
			await choose("Clear");
			await (window as any).__ingotSettle(1200);
			const locked = { notices: notices(), value: (await cell("C2"))?.value ?? null };
			cellMenu("B2");
			await choose("Clear");
			await (window as any).__ingotSettle(1500);
			const unlocked = { notices: notices(), value: (await cell("B2"))?.value ?? null };
			td("C3").click();
			grid().focus();
			grid().dispatchEvent(new KeyboardEvent("keydown", { key: "b", ...(window as any).__ingotMod, bubbles: true }));
			await (window as any).__ingotSettle(1200);
			const wb = await p.workbooks.get(f);
			const bold = { notices: notices(), bold: wb.styles[(await cell("C3"))?.style ?? 0]?.bold ?? null };
			cellMenu("C3");
			await choose("New note");
			await (window as any).__ingotSettle(500);
			const comment = { notices: notices(), modal: !!document.querySelector(".modal .ingot-comment-input") };
			document.querySelector<HTMLElement>(".modal-close-button")?.click();
			const a5 = (await cell("A5"))?.value;
			td("A5").click();
			cellMenu("A5");
			await choose("Insert row above");
			await (window as any).__ingotSettle(1500);
			const inserted = { notices: notices(), moved: (await cell("A6"))?.value === a5 };
			cellMenu("A7");
			await choose("Delete row 7");
			await (window as any).__ingotSettle(1200);
			const deleted = { notices: notices(), rows: (await p.workbooks.get(f)).sheets[0].rows };
			return { locked, unlocked, bold, comment, inserted, deleted, rows: wb.sheets[0].rows, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.locked.notices).toEqual(["C2 is locked on a protected sheet. Unprotect the sheet in Excel to change it."]);
		expect(r.locked.value).toBe(6200);
		expect(r.unlocked).toEqual({ notices: [], value: null });
		expect(r.bold).toEqual({ notices: ["This sheet is protected. Unprotect it in Excel to format cells."], bold: null });
		expect(r.comment).toEqual({ notices: ["This sheet is protected. Unprotect it in Excel to change comments."], modal: false });
		expect(r.inserted).toEqual({ notices: [], moved: true });
		expect(r.deleted.notices).toEqual(["This sheet is protected. Unprotect it in Excel to delete rows."]);
		expect(r.deleted.rows).toBe(r.rows + 1);
		expect(r.errors).toEqual([]);
	});

	it("replies to, edits, resolves and deletes a threaded comment", async function () {
		// Budget with a threaded comment on B2, as Excel 365 saves one: the thread, its author and the note copy.
		const zip = await JSZip.loadAsync(readFileSync("tests/e2e/vault/Finance/Budget.xlsx"));
		const NS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
		const top = "{FB8EA27E-C1B6-4481-B034-193455CC7425}", pid = "{4A73A60B-EAFA-41CF-BAF3-B061059D7A5C}";
		zip.file("xl/threadedComments/threadedComment1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="${NS}"><threadedComment ref="B2" dT="2026-03-24T09:25:49.80" personId="${pid}" id="${top}"><text>Is rent right?</text></threadedComment></ThreadedComments>`);
		zip.file("xl/persons/person.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="${NS}"><person displayName="Sam" id="${pid}" userId="5008b16217855fa4" providerId="Windows Live"/></personList>`);
		zip.file("xl/comments1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>tc=${top}</author></authors><commentList><comment ref="B2" authorId="0"><text><t>[Threaded comment]</t></text></comment></commentList></comments>`);
		zip.file("xl/worksheets/_rels/sheet1.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>`);
		const rels = await zip.file("xl/_rels/workbook.xml.rels")!.async("string");
		zip.file("xl/_rels/workbook.xml.rels", rels.replace("</Relationships>", '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>'));
		const book = Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const p = (app as any).plugins.plugins.ingot;
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const f = app.vault.getAbstractFileByPath("Finance/Thread.xlsx") ?? await app.vault.createBinary("Finance/Thread.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Thread.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((x) => x.remove());
			const leaf = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active")!;
			const td = (ref: string) => leaf().querySelector<HTMLElement>(`.ingot-grid td[data-ref=${ref}]`)!;
			const items = () => [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].map((i) => i.innerText.trim());
			if ((app.workspace as any).activeLeaf.view.highlight !== "B2") td("B2").click();
			td("B2").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
			await (window as any).__ingotSettle(300);
			const menu = items();
			[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Reply to comment")!.click();
			await (window as any).__ingotSettle(400);
			const shown = document.querySelector<HTMLElement>(".modal .ingot-thread")?.innerText ?? "";
			const name = document.querySelector<HTMLInputElement>(".modal input.ingot-reply-author")!;
			name.value = "Brogan";
			name.dispatchEvent(new Event("input", { bubbles: true }));
			document.querySelector<HTMLTextAreaElement>(".modal textarea.ingot-comment-input")!.value = "Checked with the lease.";
			document.querySelector<HTMLElement>(".modal button.mod-cta")!.click();
			await (window as any).__ingotSettle(1500);
			const comment = async () => (await p.workbooks.get(f)).sheets[0].comments?.get("B2");
			const texts = async () => (await comment())?.thread?.map((t: { author?: string; text: string }) => ({ author: t.author, text: t.text }));
			const thread = await texts();
			const openMenu = async () => {
				td("B2").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				return items();
			};
			const choose = async (title: string) => {
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title)!.click();
				await (window as any).__ingotSettle(1500);
			};
			// Edit the reply from the thread window.
			await openMenu();
			[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Reply to comment")!.click();
			await (window as any).__ingotSettle(400);
			const entries = document.querySelectorAll<HTMLElement>(".modal .ingot-thread-entry");
			const firstHasDelete = !!entries[0]?.querySelector('[aria-label="Delete"]');
			entries[1]!.querySelector<HTMLElement>('[aria-label="Edit"]')!.click();
			await (window as any).__ingotSettle(400);
			// The newest window: the thread window may still be closing.
			const modal = [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
			modal.querySelector<HTMLTextAreaElement>("textarea.ingot-comment-input")!.value = "Checked with the lease twice.";
			modal.querySelector<HTMLElement>("button.mod-cta")!.click();
			await (window as any).__ingotSettle(1500);
			const edited = await texts();
			// Resolve, which takes away Reply; then reopen and delete the thread.
			await openMenu();
			await choose("Resolve thread");
			const resolved = (await comment())?.resolved;
			const resolvedMenu = await openMenu();
			await choose("Reopen thread");
			const reopened = (await comment())?.resolved ?? null;
			await openMenu();
			await choose("Delete thread");
			const deleted = await comment();
			return { menu, shown, thread, firstHasDelete, edited, resolved, resolvedMenu, reopened, deleted: deleted ?? null, notices: [...document.querySelectorAll<HTMLElement>(".notice")].map((x) => x.innerText.trim()), author: await p.replyAuthor(), errors: (window as any).__ingotErrors };
		}, book);
		expect(r.menu).toContain("Reply to comment");
		expect(r.menu).not.toContain("Edit note");
		expect(r.shown).toContain("Is rent right?");
		expect(r.thread).toEqual([{ author: "Sam", text: "Is rent right?" }, { author: "Brogan", text: "Checked with the lease." }]);
		expect(r.firstHasDelete).toBe(false);
		expect(r.edited).toEqual([{ author: "Sam", text: "Is rent right?" }, { author: "Brogan", text: "Checked with the lease twice." }]);
		expect(r.resolved).toBe(true);
		expect(r.resolvedMenu).toContain("Reopen thread");
		expect(r.resolvedMenu).not.toContain("Reply to comment");
		expect(r.reopened).toBeNull();
		expect(r.deleted).toBeNull();
		expect(r.notices).toEqual([]);
		expect(r.author).toBe("Brogan");
		expect(r.errors).toEqual([]);
	});

	it("resizes a column by dragging its edge, and saves the width", async function () {
		if (!device().startsWith("desktop")) this.skip();
		await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
		});
		const head = ".workspace-leaf.mod-active .ingot-grid thead tr:first-child th:nth-child(4)";
		const start = (await $(head).getSize()).width;
		const grip = await $(`${head} .ingot-col-grip`);
		await browser.action("pointer", { parameters: { pointerType: "mouse" } })
			.move({ origin: grip }).down().pause(50)
			.move({ origin: "pointer", x: 40, y: 0, duration: 100 })
			.move({ origin: "pointer", x: 40, y: 0, duration: 100 })
			.up().perform();
		// Wait for the save: slow on a busy test machine.
		const saved = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			for (let t = 0; t < 10000; t += 250) {
				await (window as any).__ingotSettle(250);
				const wb = await p.workbooks.get(app.vault.getAbstractFileByPath("Finance/Budget.xlsx"));
				const w = wb.sheets[0].widths?.get(3);
				if (w !== undefined) return w as number;
			}
			return null;
		});
		const after = (await $(head).getSize()).width;
		expect(saved).not.toBeNull();
		expect(Math.abs(saved! - (start + 80))).toBeLessThanOrEqual(3);
		expect(Math.abs(after - saved!)).toBeLessThanOrEqual(2);
		// Clicking the edge doesn't select the column.
		expect(await $$(".workspace-leaf.mod-active .is-in-range").length).toBe(0);
	});

	it("adds borders and changes the font size from the format menu", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const f = app.vault.getAbstractFileByPath("Finance/Budget.xlsx");
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!A2", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, ...o }));
			const choose = async (title: string) => {
				await (window as any).__ingotSettle(300);
				const item = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}"`);
				item.click();
			};
			const formatButton = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-format")!;
			const style = async (ref: string) => {
				const wb = await p.workbooks.get(f);
				const s = wb.sheets[0];
				return wb.styles[s.cells.get(ref)?.style ?? s.blank?.get(ref) ?? 0];
			};
			// The link selected it already; tapping a selected cell on a phone would start editing it.
			if (!td("A2").hasClass("is-highlighted")) td("A2").click();
			grid().focus();
			key("ArrowDown", { shiftKey: true });
			key("ArrowRight", { shiftKey: true });
			const sizeBefore = parseFloat(getComputedStyle(td("A2")).fontSize);
			formatButton().click();
			await choose("Borders…");
			await choose("Outside borders");
			await (window as any).__ingotSettle(1500);
			// A 1px line comes out a little thinner on a high-density screen, where it's rounded to whole device pixels.
			const edge = (ref: string, side: string) => parseFloat(getComputedStyle(td(ref), "::before").getPropertyValue(`border-${side}-width`)) > 0.5;
			const borders = { file: (await style("A2")).border, top: edge("A2", "top"), left: edge("A2", "left"), inner: edge("A2", "bottom"), corner: edge("B3", "bottom") };
			formatButton().click();
			await choose("Font size…");
			await choose("16");
			await (window as any).__ingotSettle(1500);
			return { borders, size: (await style("B3")).size, sizeBefore, sizeAfter: parseFloat(getComputedStyle(td("B3")).fontSize) };
		});
		expect(r.borders.file).toEqual({ top: { style: "thin" }, left: { style: "thin" } });
		expect([r.borders.top, r.borders.left, r.borders.inner, r.borders.corner]).toEqual([true, true, false, true]);
		expect(r.size).toBe(16);
		expect(r.sizeAfter).toBeGreaterThan(r.sizeBefore * 1.3);
	});

	it("resizes a row by dragging its number's edge, and saves the height", async function () {
		if (!device().startsWith("desktop")) this.skip();
		await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
		});
		const head = ".workspace-leaf.mod-active .ingot-grid tbody tr[data-row='3'] > th";
		const start = (await $(head).getSize()).height;
		const grip = await $(`${head} .ingot-row-grip`);
		await browser.action("pointer", { parameters: { pointerType: "mouse" } })
			.move({ origin: grip }).down().pause(50)
			.move({ origin: "pointer", x: 0, y: 15, duration: 100 })
			.move({ origin: "pointer", x: 0, y: 15, duration: 100 })
			.up().perform();
		await browser.pause(1500);
		const saved = await browser.executeObsidian(async ({ app }) => {
			const wb = await (app as any).plugins.plugins.ingot.workbooks.get(app.vault.getAbstractFileByPath("Finance/Budget.xlsx"));
			return (wb.sheets[0].heights?.get(3) ?? null) as number | null;
		});
		const after = (await $(head).getSize()).height;
		expect(saved).not.toBeNull();
		expect(Math.abs(saved! - (start + 30))).toBeLessThanOrEqual(3);
		expect(Math.abs(after - saved!)).toBeLessThanOrEqual(2);
		expect(await $$(".workspace-leaf.mod-active .is-in-range").length).toBe(0);
	});

	it("places the rows of a long sheet by their heights", async function () {
		const book = Buffer.from(await tallRows(5000)).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			if (!app.vault.getAbstractFileByPath("Finance/Tall.xlsx")) await app.vault.createBinary("Finance/Tall.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Finance/Tall.xlsx#Tall!A3999", "", false);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const until = async <T>(get: () => T | null | undefined, ms = 8000): Promise<T | null> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return null;
			};
			const visible = (el: HTMLElement | null) => {
				if (!el) return false;
				const g = grid().getBoundingClientRect(), b = el.getBoundingClientRect();
				return b.top >= g.top - 1 && b.bottom <= g.bottom + 1;
			};
			const target = await until(() => grid().querySelector<HTMLElement>("td[data-ref=A3999]"));
			await (window as any).__ingotSettle(500);
			const jumped = visible(target);
			const tall = grid().querySelector<HTMLElement>("tr[data-row='3990']")?.getBoundingClientRect().height ?? 0;
			const thin = grid().querySelector<HTMLElement>("tr[data-row='3975']")?.getBoundingClientRect().height ?? 99;
			// At the very bottom, the last row ends where the grid does: the spacers add up.
			grid().scrollTop = grid().scrollHeight;
			// Wait for the rows at the bottom to be drawn: slow on a busy test machine.
			const lastDrawn = () => {
				const drawn = grid().querySelectorAll<HTMLElement>("tbody tr[data-row]");
				return drawn[drawn.length - 1];
			};
			await until(() => visible(lastDrawn() ?? null) ? lastDrawn() : null);
			await (window as any).__ingotSettle(300);
			const lastRow = lastDrawn();
			const last = Number(lastRow?.dataset.row ?? 0);
			const gap = lastRow ? Math.abs(grid().getBoundingClientRect().bottom - lastRow.getBoundingClientRect().bottom) : -1;
			// Partway up, the row drawn just under the column letters is the one the rows' heights add up to.
			grid().scrollTop = 40_000;
			const g = grid().getBoundingClientRect();
			const head = (grid().querySelector("thead th") as HTMLElement).getBoundingClientRect().bottom;
			const rowUnderHead = () => (document.elementFromPoint(g.left + 80, head + 4)?.closest("tr[data-row]") as HTMLElement | null);
			await until(rowUnderHead);
			await (window as any).__ingotSettle(300);
			const at = rowUnderHead();
			const plain = grid().querySelector<HTMLElement>("tbody tr[data-row]:not(.ingot-sized)")!.getBoundingClientRect().height;
			let expected = 1;
			for (let y = 0; ; expected++) {
				const h = expected % 25 === 0 ? 8 : expected % 10 === 0 ? 60 : plain;
				if (y + h > grid().scrollTop + 4) break;
				y += h;
			}
			return { jumped, tall, thin, gap, last, atRow: Number(at?.dataset.row ?? 0), expected };
		}, book);
		expect(r.jumped).toBe(true);
		expect(Math.abs(r.tall - 60)).toBeLessThanOrEqual(1);
		expect(r.thin).toBeLessThanOrEqual(9);
		expect(r.last).toBe(5019); // the last row with data (4999) and 20 empty ones to type into
		expect(r.gap).toBeGreaterThanOrEqual(0);
		expect(r.gap).toBeLessThanOrEqual(30);
		expect(Math.abs(r.atRow - r.expected)).toBeLessThanOrEqual(1);
	});

	it("opens a CSV file, calculates its formulas, and saves an edit as CSV", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const p = (app as any).plugins.plugins.ingot;
			const text = "﻿Name;Amount;Code\r\nAna;1,5;007\r\nBo;12.50;x\r\nTotal;=SUM(B2:B3);\r\n";
			await app.vault.createFolder("Data");
			const file = await app.vault.create("Data/people.csv", text);
			await app.workspace.openLinkText("Data/people.csv#people!B3", "", false);
			await (window as any).__ingotSettle(1000);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const shown = { B3: td("B3").innerText, B4: td("B4").innerText, C2: td("C2").innerText, tab: (document.querySelector(".workspace-leaf.mod-active .ingot-tab") as HTMLElement).innerText };
			const formatButton = !!document.querySelector(".workspace-leaf.mod-active .ingot-format");
			const grips = document.querySelectorAll(".workspace-leaf.mod-active .ingot-col-grip").length;
			// Type 20 into B3.
			td("B3").click();
			grid().focus();
			grid().dispatchEvent(new KeyboardEvent("keydown", { key: "2", bubbles: true }));
			const input = document.querySelector<HTMLInputElement>(".workspace-leaf.mod-active .ingot-input")!;
			input.value = "20";
			input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			// Wait for the total to be calculated again: slow on a phone.
			for (let i = 0; i < 40 && td("B4").innerText !== "20"; i++) await sleep(250);
			await (window as any).__ingotSettle(500);
			// Read the bytes: Obsidian's text read drops the byte order mark.
			const saved = new TextDecoder("utf-8", { ignoreBOM: true }).decode(await app.vault.readBinary(file));
			const total = td("B4").innerText;
			// Ctrl+B says a CSV file can't keep formatting.
			grid().dispatchEvent(new KeyboardEvent("keydown", { key: "b", ...(window as any).__ingotMod, bubbles: true }));
			await (window as any).__ingotSettle(200);
			const notice = [...document.querySelectorAll<HTMLElement>(".notice")].map((n) => n.innerText).join(" ");
			const wb = await p.workbooks.get(file);
			// Convert it: a copy as .xlsx opens in its place, and the CSV file stays as it was.
			(app as any).commands.executeCommandById("ingot:convert-to-xlsx");
			for (let i = 0; i < 65 && !/\.xlsx$/.test(app.workspace.getActiveFile()?.path ?? ""); i++) await new Promise((done) => window.setTimeout(done, 200));
			await (window as any).__ingotSettle(2000);
			const active = app.workspace.getActiveFile();
			const copy = active ? await p.workbooks.get(active) : null;
			const converted = {
				path: active?.path ?? "", B4: copy?.sheets[0].cells.get("B4")?.value ?? null, formula: copy?.sheets[0].cells.get("B4")?.formula ?? null,
				format: !!document.querySelector(".workspace-leaf.mod-active .ingot-format"),
				csvSame: new TextDecoder("utf-8", { ignoreBOM: true }).decode(await app.vault.readBinary(file)) === saved,
			};
			return { shown, formatButton, grips, saved, total, notice, sheet: wb.sheets[0].name, converted };
		});
		expect(r.shown).toEqual({ B3: "12.50", B4: "12.5", C2: "007", tab: "people" });
		expect(r.formatButton).toBe(false);
		expect(r.grips).toBe(0);
		expect(r.saved).toBe("﻿Name;Amount;Code\r\nAna;1,5;007\r\nBo;20;x\r\nTotal;=SUM(B2:B3);\r\n");
		expect(r.total).toBe("20");
		expect(r.notice).toContain("can't keep formatting");
		expect(r.sheet).toBe("people");
		expect(r.converted).toEqual({ path: "Data/people.xlsx", B4: 20, formula: "SUM(B2:B3)", format: true, csvSame: true });
	});

	it("follows the theme: light or dark, and its accent colour", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			// Any message Ingot shows meanwhile, to tell why a colour didn't save if this ever fails.
			const notices: string[] = [];
			const watch = new MutationObserver((changes) => changes.forEach((c) => c.addedNodes.forEach((n) => { if (n instanceof HTMLElement && n.matches(".notice")) notices.push(n.textContent ?? ""); })));
			watch.observe(document.body, { childList: true, subtree: true });
			const settle = (window as any).__ingotSettle;
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await settle(800);
			const view = app.workspace.getLeavesOfType("ingot-xlsx")[0]!.view as any;
			const td = (ref: string) => view.contentEl.querySelector(`td[data-ref=${ref}]`) as HTMLElement;
			// Waits for the color to show, as a slow machine (CI) can take longer to change themes or save.
			const theme = async (name: string, color = "") => {
				(app as any).changeTheme(name);
				await settle(300);
				for (let i = 0; i < 50 && td("B4").style.color !== color; i++) await sleep(100);
				return td("B4").style.color;
			};
			await theme("obsidian");
			await view.format(view.workbook.sheets[0], { color: "#000000" }, { r1: 4, c1: 2, r2: 4, c2: 2 });
			await settle(1000);
			// Black text is left to the theme on a dark background, where it couldn't be read.
			const colors = [td("B4").style.color, await theme("moonstone", "rgb(0, 0, 0)"), await theme("obsidian")];
			const saved = (view.styleOf(view.workbook.sheets[0], "B4", view.workbook.sheets[0].cells.get("B4")) as any)?.color;
			document.body.style.setProperty("--interactive-accent", "rgb(255, 0, 0)");
			td("B5").addClass("is-in-range");
			const tint = getComputedStyle(td("B5")).backgroundImage;
			td("B5").addClass("is-match");
			document.body.style.setProperty("--color-yellow", "rgb(0, 0, 255)");
			const match = getComputedStyle(td("B5")).backgroundImage;
			document.body.style.removeProperty("--interactive-accent");
			document.body.style.removeProperty("--color-yellow");
			const icon = document.querySelector(".ingot-logo path");
			watch.disconnect();
			return { notices, colors, saved, tint, match, icon: icon ? getComputedStyle(icon).stroke === getComputedStyle(icon.closest("svg")!).color : null };
		});
		expect({ saved: r.saved, notices: r.notices }).toEqual({ saved: "#000000", notices: [] });
		expect(r.colors).toEqual(["", "rgb(0, 0, 0)", ""]);
		expect(r.tint).toMatch(/rgb\(255, 0, 0\) 15%|srgb 1 0 0 \/ 0\.15/);
		expect(r.match).toMatch(/rgb\(0, 0, 255\) 30%|srgb 0 0 1 \/ 0\.3/);
		expect(r.icon).not.toBe(false);
	});

	it("raised no uncaught errors", async function () {
		const errors = await browser.executeObsidian(() => (window as any).__ingotErrors as string[]);
		expect(errors).toEqual([]);
	});
});
