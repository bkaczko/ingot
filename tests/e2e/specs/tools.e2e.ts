// Rich text in a cell, find's options, the Sort window, and filtering a column by a condition, its top items or its
// average, in a real Obsidian. Runs on every configured device.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { readFileSync } from "fs";

/** A workbook whose cells hold rich text: A1 a shared string, B1 an inline one, C1 a plain string. */
async function richBook(): Promise<string> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="Notes" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`);
	zip.file("xl/sharedStrings.xml", `<?xml version="1.0"?><sst ${ns}><si><r><rPr><b/><color rgb="FFFF0000"/></rPr><t xml:space="preserve">Due </t></r><r><t>today</t></r></si><si><t>plain</t></si></sst>`);
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="1">`
		+ `<c r="A1" t="s"><v>0</v></c>`
		+ `<c r="B1" t="inlineStr"><is><r><t xml:space="preserve">x</t></r><r><rPr><i/><vertAlign val="superscript"/></rPr><t>2</t></r></is></c>`
		+ `<c r="C1" t="s"><v>1</v></c></row></sheetData></worksheet>`);
	return Buffer.from(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })).toString("base64");
}

/** A workbook saved on 15 March 2023 whose A1 is =TODAY() and B1 =A1+1, with the values they had then. */
async function todayBook(rule = false): Promise<string> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/><Relationship Id="r2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`);
	zip.file("docProps/core.xml", `<?xml version="1.0"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:modified xsi:type="dcterms:W3CDTF">2023-03-15T12:00:00Z</dcterms:modified></cp:coreProperties>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="Days" sheetId="1" r:id="rId1"/></sheets></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="1"><c r="A1"><f>TODAY()</f><v>45000</v></c><c r="B1"><f>A1+1</f><v>45001</v></c><c r="C1"><v>7</v></c></row></sheetData>${rule ? '<conditionalFormatting sqref="C1"><cfRule type="expression" priority="1"><formula>$C$1&gt;5</formula></cfRule></conditionalFormatting>' : ""}</worksheet>`);
	return Buffer.from(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })).toString("base64");
}

/** A workbook whose A2:A5 are dates (today, 40 days ago, today, today) and B2:B5 text, yellow but for B4, filtered to yellow. */
async function colourBook(): Promise<string> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
	const today = Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000) + 25569;
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="Days" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Days!$A$1:$B$5</definedName></definedNames></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/styles.xml", `<?xml version="1.0"?><styleSheet ${ns}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf numFmtId="14" applyNumberFormat="1"/><xf fillId="2" applyFill="1"/></cellXfs><dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf></dxfs></styleSheet>`);
	const row = (r: number, day: number, yellow: boolean, hidden = false) => `<row r="${r}"${hidden ? ' hidden="1"' : ""}><c r="A${r}" s="1"><v>${day}</v></c><c r="B${r}" t="inlineStr"${yellow ? ' s="2"' : ""}><is><t>b${r}</t></is></c></row>`;
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Day</t></is></c><c r="B1" t="inlineStr"><is><t>Name</t></is></c></row>${row(2, today, true)}${row(3, today - 40, true)}${row(4, today, false, true)}${row(5, today, true)}</sheetData><autoFilter ref="A1:B5"><filterColumn colId="1"><colorFilter dxfId="0"/></filterColumn></autoFilter></worksheet>`);
	return Buffer.from(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })).toString("base64");
}

/** A formula rule colours a name yellow when its score is over 10: only the calculation engine can say which. */
async function ruleBook(): Promise<string> {
	const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
	const ns = `xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"`;
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	zip.file("xl/workbook.xml", `<?xml version="1.0"?><workbook ${ns} xmlns:r="${rel}"><sheets><sheet name="Scores" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Scores!$A$1:$B$5</definedName></definedNames></workbook>`);
	zip.file("xl/_rels/workbook.xml.rels", `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`);
	zip.file("xl/styles.xml", `<?xml version="1.0"?><styleSheet ${ns}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf></dxfs></styleSheet>`);
	const row = (r: number, score: number) => `<row r="${r}"><c r="A${r}" t="inlineStr"><is><t>n${r}</t></is></c><c r="B${r}"><v>${score}</v></c></row>`;
	zip.file("xl/worksheets/sheet1.xml", `<?xml version="1.0"?><worksheet ${ns}><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Score</t></is></c></row>${row(2, 5)}${row(3, 20)}${row(4, 3)}${row(5, 30)}</sheetData><autoFilter ref="A1:B5"/><conditionalFormatting sqref="A2:A5"><cfRule type="expression" dxfId="0" priority="1"><formula>$B2&gt;10</formula></cfRule></conditionalFormatting></worksheet>`);
	return Buffer.from(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })).toString("base64");
}

describe("Rich text, find options, the Sort window and condition filters", function () {
	before(async function () {
		await browser.executeObsidian(() => {
			const w = window as any;
			w.__ingotErrors = [];
			window.addEventListener("error", (e) => w.__ingotErrors.push(String(e.message)));
			window.addEventListener("unhandledrejection", (e) => w.__ingotErrors.push(String(e.reason)));
			// A dialog's dropdowns; on a phone Obsidian puts a one-option copy beside each, showing its choice.
			w.__ingotDropdowns = (el: HTMLElement) => [...el.querySelectorAll<HTMLSelectElement>("select")].filter((s) => s.options.length > 1);
		});
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("sorts only rows a filter shows, types with AltGr, keeps pasted Text, fills one row from above, and undoes a move to another sheet at once", async function () {
		// Budget's rows 2-4 are Rent, Food, Fun; the filter shows Rent and Fun, hiding Food in row 3.
		const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/openpyxl-budget.xlsx"));
		const sheet1 = await zip.file("xl/worksheets/sheet1.xml")!.async("string");
		zip.file("xl/worksheets/sheet1.xml", sheet1.replace('<row r="3">', '<row r="3" hidden="1">').replace("</sheetData>", '</sheetData><autoFilter ref="A1:E4"><filterColumn colId="0"><filters><filter val="Rent"/><filter val="Fun"/></filters></filterColumn></autoFilter>'));
		const book = Buffer.from(await zip.generateAsync({ type: "uint8array" })).toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Fixes.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Fixes.xlsx#Budget!A2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, cancelable: true, ...o }));
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const sheet = async (n = 0) => (await p.workbooks.get(file)).sheets[n];
			const out: Record<string, unknown> = {};
			try {
				// Sort A to Z on Category: Fun and Rent swap; Food stays hidden in row 3.
				if (!td("A2").hasClass("is-highlighted")) td("A2").click();
				td("A2").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Sort A to Z")!.click();
				await settle();
				let s = await sheet();
				out.sorted = [2, 3, 4].map((row) => s.cells.get(`A${row}`)?.value);
				out.hidden = [...(s.hiddenRows ?? [])];
				// AltGr+Q is @ on a German keyboard: it starts editing, as typing does.
				td("G2").click();
				grid().focus();
				key("@", { ctrlKey: true, altKey: true, modifierAltGraph: true } as KeyboardEventInit);
				const input = grid().querySelector<HTMLInputElement>("td.is-editing input, td.is-editing textarea");
				out.altGr = input?.value ?? null;
				input?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
				await (window as any).__ingotSettle(200);
				// A cell copied from Excel formatted as Text stays text.
				td("G3").click();
				const paste = new DataTransfer();
				paste.setData("text/plain", "007");
				paste.setData("text/html", `<table><tr><td style='mso-number-format:"\\@"'>007</td></tr></table>`);
				grid().dispatchEvent(new ClipboardEvent("paste", { clipboardData: paste, bubbles: true }));
				await settle();
				out.text = (await sheet()).cells.get("G3")?.value;
				// Mod+D on one cell copies the one above.
				td("G4").click();
				grid().focus();
				key("d", { ...(window as any).__ingotMod });
				await settle();
				// Saves take longer on a slow machine: wait for it to land.
				for (let t = 0; t < 40 && (await sheet()).cells.get("G4")?.value === undefined; t++) await (window as any).__ingotSettle(250);
				out.filled = (await sheet()).cells.get("G4")?.value;
				// Cut G4, paste it on the other sheet, and one undo puts it back where it was.
				// (On a phone a tap on the selected cell edits it.)
				if (!td("G4").hasClass("is-highlighted")) td("G4").click();
				const cut = new ClipboardEvent("cut", { clipboardData: new DataTransfer(), bubbles: true });
				grid().dispatchEvent(cut);
				const tabs = [...document.querySelectorAll<HTMLElement>(".workspace-leaf.mod-active .ingot-tab")];
				tabs.find((t) => t.innerText.trim() === "Net Worth")!.click();
				await (window as any).__ingotSettle(500);
				td("H9").click();
				const moved = new DataTransfer();
				moved.setData("text/plain", cut.clipboardData!.getData("text/plain"));
				grid().dispatchEvent(new ClipboardEvent("paste", { clipboardData: moved, bubbles: true }));
				await settle();
				out.moved = [(await sheet(0)).cells.get("G4")?.value ?? null, (await sheet(1)).cells.get("H9")?.value ?? null];
				grid().focus();
				key("z", { ...(window as any).__ingotMod });
				await settle();
				out.undone = [(await sheet(0)).cells.get("G4")?.value ?? null, (await sheet(1)).cells.get("H9")?.value ?? null];
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.sorted).toEqual(["Fun", "Food", "Rent"]);
		expect(r.hidden).toEqual([3]);
		expect(r.altGr).toBe("@");
		expect(r.text).toBe("007");
		expect(r.filled).toBe("007");
		expect(r.moved).toEqual([null, "007"]);
		expect(r.undone).toEqual(["007", null]);
		expect(r.errors).toEqual([]);
	});

	it("shows each run of rich text in its own font, shared and inline strings alike", async function () {
		const book = await richBook();
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Rich.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Rich.xlsx", "", false);
			await (window as any).__ingotSettle(800);
			const grid = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const spans = (ref: string) => [...grid.querySelectorAll<HTMLElement>(`td[data-ref=${ref}] span`)].filter((s) => !s.children.length).map((s) => {
				const st = getComputedStyle(s);
				return { text: s.textContent, bold: Number(st.fontWeight) >= 600, italic: st.fontStyle === "italic", color: st.color, up: st.verticalAlign };
			});
			const td = (ref: string) => grid.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			return { a1: spans("A1"), b1: spans("B1"), c1: { text: td("C1").innerText.trim(), spans: td("C1").querySelectorAll("span").length } };
		}, book);
		expect(r.a1.map((s) => s.text)).toEqual(["Due ", "today"]);
		expect(r.a1[0]).toMatchObject({ bold: true, color: "rgb(255, 0, 0)" });
		expect(r.a1[1]).toMatchObject({ bold: false });
		expect(r.b1.map((s) => s.text)).toEqual(["x", "2"]);
		expect(r.b1[1]).toMatchObject({ italic: true, up: "super" });
		expect(r.b1[0]).toMatchObject({ italic: false });
		expect(r.c1).toEqual({ text: "plain", spans: 0 });
	});

	it("finds with match case, the entire cell, and this sheet only", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("Find.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Find.xlsx#Budget!A1", "", false);
			await (window as any).__ingotSettle(800);
			const leaf = ".workspace-leaf.mod-active";
			const grid = document.querySelector<HTMLElement>(`${leaf} .ingot-grid-wrap`)!;
			grid.focus();
			document.dispatchEvent(new KeyboardEvent("keydown", { key: "f", ...(window as any).__ingotMod, bubbles: true }));
			await (window as any).__ingotSettle(200);
			const input = document.querySelector<HTMLInputElement>(`${leaf} .ingot-find-input`)!;
			const count = () => document.querySelector<HTMLElement>(`${leaf} .ingot-find-count`)!.innerText.trim();
			const option = (label: string) => document.querySelector<HTMLElement>(`${leaf} .ingot-find-option[aria-label="${label}"]`)!;
			const flip = async (label: string) => {
				option(label).click();
				await (window as any).__ingotSettle(150);
			};
			// "Total" heads column D of Budget; "Budget total" is on Net Worth.
			input.value = "total";
			input.dispatchEvent(new Event("input"));
			await (window as any).__ingotSettle(200);
			const out: Record<string, unknown> = { any: count() };
			await flip("Match case");
			out.matchCase = count();
			out.pressed = option("Match case").getAttribute("aria-pressed");
			await flip("Match case");
			await flip("Match entire cell contents");
			out.wholeCell = count();
			await flip("Match entire cell contents");
			await flip("This sheet only");
			out.thisSheet = count();
			await flip("This sheet only");
			out.back = count();
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r).toEqual({ any: "1 of 2", matchCase: "1 of 1", pressed: "true", wholeCell: "1 of 1", thisSheet: "1 of 1", back: "1 of 2", errors: [] });
	});

	it("sorts by levels from the Sort window, guessing the headings", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Levels.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Levels.xlsx#Budget!B3", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const dropdowns = (el: HTMLElement): HTMLSelectElement[] => (window as any).__ingotDropdowns(el);
			const out: Record<string, unknown> = {};
			try {
				if (!td("B3").hasClass("is-highlighted")) td("B3").click();
				td("B3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Custom sort…")!.click();
				await (window as any).__ingotSettle(300);
				const modal = [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				out.header = modal.querySelector<HTMLElement>(".checkbox-container")!.hasClass("is-enabled");
				const button = (text: string) => [...modal.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === text)!;
				const pick = (select: HTMLSelectElement, text: (o: HTMLOptionElement) => boolean) => {
					select.value = [...select.options].find(text)!.value;
					select.dispatchEvent(new Event("change"));
				};
				let selects = dropdowns(modal);
				out.columns = [...selects[0]!.options].map((o) => o.text);
				// Sort by Feb, smallest first, then add a level and sort it by Category, Z to A.
				pick(selects[0]!, (o) => o.text.startsWith("Feb"));
				button("Add level").click();
				await (window as any).__ingotSettle(100);
				selects = dropdowns(modal);
				out.levels = selects.length / 2;
				pick(selects[2]!, (o) => o.text.startsWith("Category"));
				pick(selects[3]!, (o) => o.value === "desc");
				button("Sort").click();
				await settle();
				const s = (await p.workbooks.get(file)).sheets[0];
				out.sorted = [1, 2, 3, 4].map((row) => s.cells.get(`A${row}`)?.value);
				out.feb = [2, 3, 4].map((row) => s.cells.get(`C${row}`)?.value);
			} catch (e) {
				out.failed = `${(e as Error).message} | modals: ${[...document.querySelectorAll<HTMLElement>(".modal")].map((m) => `${m.className}:${[...m.querySelectorAll("select")].map((s) => [...s.options].map((o) => o.text).join("/")).join(" ; ")}`).join(", ")}`;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.header).toBe(true);
		expect(r.columns).toEqual(["Category (column A)", "Jan (column B)", "Feb (column C)", "Total (column D)", "Share (column E)"]);
		expect(r.levels).toBe(2);
		expect(r.sorted).toEqual(["Category", "Fun", "Food", "Rent"]);
		expect(r.feb).toEqual([260, 380.25, 1500]);
		expect(r.errors).toEqual([]);
	});

	it("filters a column by a condition, its top items and its average, and clears a filter", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Conditions.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Conditions.xlsx#Budget!B3", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const hidden = async () => [...((await p.workbooks.get(file)).sheets[0].hiddenRows ?? [])].sort();
			const set = (el: HTMLInputElement | HTMLSelectElement, value: string) => {
				el.value = value;
				el.dispatchEvent(new Event("input"));
				el.dispatchEvent(new Event("change"));
			};
			/** Opens a column's filter, picks how to filter it, fills it in with `fill`, and presses `press`. */
			const filter = async (ref: string, by: string, fill: (selects: HTMLSelectElement[], texts: HTMLInputElement[], number: HTMLInputElement) => void, press = "OK") => {
				td(ref).querySelector<HTMLElement>(".ingot-filter-btn")!.click();
				await (window as any).__ingotSettle(400);
				const modal = [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				const selects = dropdowns(modal);
				set(selects[0]!, by);
				fill(selects, [...modal.querySelectorAll<HTMLInputElement>('input[type="text"]')], modal.querySelector<HTMLInputElement>('input[type="number"]')!);
				[...modal.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === press)!.click();
				await settle();
			};
			const dropdowns = (el: HTMLElement): HTMLSelectElement[] => (window as any).__ingotDropdowns(el);
			const out: Record<string, unknown> = {};
			try {
				if (!td("B3").hasClass("is-highlighted")) td("B3").click();
				td("B3").dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Add filters")!.click();
				await settle();
				// Category begins with F: Food and Fun.
				await filter("A1", "custom", (s, t) => { set(s[1]!, "begins"); set(t[0]!, "F"); });
				out.begins = await hidden();
				out.active = !!td("A1").querySelector(".ingot-filter-btn.is-active");
				// It opens again on the condition, and Clear filter shows every row.
				td("A1").querySelector<HTMLElement>(".ingot-filter-btn")!.click();
				await (window as any).__ingotSettle(400);
				const again = [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				out.reopened = { by: dropdowns(again)[0]!.value, kind: dropdowns(again)[1]!.value, text: again.querySelector<HTMLInputElement>('input[type="text"]')!.value };
				[...again.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === "Clear filter")!.click();
				await settle();
				out.cleared = await hidden();
				// Jan above 300 and below 1,000, typed with a thousands separator: Food.
				await filter("B1", "custom", (s, t) => { set(s[1]!, "greaterThan"); set(t[0]!, "300"); set(s[2]!, "and"); set(s[3]!, "lessThan"); set(t[1]!, "1,000"); });
				out.between = await hidden();
				// Jan's top 1: Rent.
				await filter("B1", "top10", (s, _t, n) => { set(s[4]!, "top"); set(n, "1"); set(s[5]!, "items"); });
				out.top = await hidden();
				// Jan below its average (706.83): Food and Fun.
				await filter("B1", "belowAverage", () => {});
				out.below = await hidden();
				// A condition with nothing to compare with is refused, and the dialog stays open.
				await filter("B1", "custom", (s, t) => { set(s[1]!, "greaterThan"); set(t[0]!, ""); });
				out.refused = document.querySelector<HTMLElement>(".modal .ingot-sheet-error")?.innerText.trim();
				document.querySelector<HTMLElement>(".modal-close-button")?.click();
				await settle();
				out.unchanged = await hidden();
			} catch (e) {
				out.failed = `${(e as Error).message} | modals: ${[...document.querySelectorAll<HTMLElement>(".modal")].map((m) => `${m.className}:${[...m.querySelectorAll("select")].map((s) => [...s.options].map((o) => o.text).join("/")).join(" ; ")}`).join(", ")}`;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.begins).toEqual([2]);
		expect(r.active).toBe(true);
		expect(r.reopened).toEqual({ by: "custom", kind: "begins", text: "F" });
		expect(r.cleared).toEqual([]);
		expect(r.between).toEqual([2, 4]);
		expect(r.top).toEqual([3, 4]);
		expect(r.below).toEqual([2]);
		expect(r.refused).toBe("Type a value to compare with.");
		expect(r.unchanged).toEqual([2]);
		expect(r.errors).toEqual([]);
	});

	it("filters by a date period and by colour, working with a colour filter saved by Excel", async function () {
		const book = await colourBook();
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Colours.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Colours.xlsx", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
			};
			const hidden = async () => [...((await p.workbooks.get(file)).sheets[0].hiddenRows ?? [])].sort();
			const set = (el: HTMLInputElement | HTMLSelectElement, value: string) => {
				el.value = value;
				el.dispatchEvent(new Event("input"));
				el.dispatchEvent(new Event("change"));
			};
			const dropdowns = (el: HTMLElement): HTMLSelectElement[] => (window as any).__ingotDropdowns(el);
			const open = async (ref: string) => {
				td(ref).querySelector<HTMLElement>(".ingot-filter-btn")!.click();
				await (window as any).__ingotSettle(400);
				return [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
			};
			const ok = async (modal: HTMLElement) => {
				[...modal.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === "OK")!.click();
				await settle();
			};
			const out: Record<string, unknown> = {};
			try {
				out.opened = await hidden();
				// Day: today. The colour filter Excel saved on Name still hides B4's row.
				let m = await open("A1");
				out.offered = [...dropdowns(m)[0]!.options].map((o) => o.value);
				set(dropdowns(m)[0]!, "period");
				set(dropdowns(m).find((s) => [...s.options].some((o) => o.value === "thisMonth"))!, "today");
				await ok(m);
				out.today = await hidden();
				// Name: no fill, in place of yellow.
				m = await open("B1");
				out.reopened = { by: dropdowns(m)[0]!.value, picked: [...m.querySelectorAll<HTMLElement>(".ingot-filter-item")].find((l) => l.querySelector<HTMLInputElement>('input[type="radio"]')?.checked)?.innerText.trim() };
				set(dropdowns(m)[0]!, "color");
				const plain = [...m.querySelectorAll<HTMLElement>(".ingot-filter-item")].find((l) => l.innerText.trim() === "No fill")!.querySelector<HTMLInputElement>("input")!;
				plain.checked = true;
				plain.dispatchEvent(new Event("change"));
				await ok(m);
				out.plain = await hidden();
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.opened).toEqual([4]);
		// The date column has no colours, so only a date period is offered beside the usual kinds.
		expect(r.offered).toEqual(["values", "custom", "top10", "aboveAverage", "belowAverage", "period"]);
		expect(r.today).toEqual([3, 4]);
		expect(r.reopened).toEqual({ by: "color", picked: "Cell colour #FFFF00" });
		expect(r.plain).toEqual([2, 3, 5]);
		expect(r.errors).toEqual([]);
	});

	it("works out TODAY() again on opening, as Excel does, without saving", async function () {
		const book = await todayBook();
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Today.xlsx", bytes.buffer);
			const mtime = file.stat.mtime;
			await app.workspace.openLinkText("Today.xlsx", "", false);
			await (window as any).__ingotSettle(2500);
			const grid = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const shown = (ref: string) => grid.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!.innerText.trim();
			const today = Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000) + 25569;
			return { a1: shown("A1"), b1: shown("B1"), c1: shown("C1"), today, saved: file.stat.mtime === mtime };
		}, book);
		expect(r.a1).toBe(String(r.today));
		expect(r.b1).toBe(String(r.today + 1));
		expect(r.c1).toBe("7");
		expect(r.saved).toBe(true);
	});

	it("works out TODAY() again on opening when the sheet has a formula rule too", async function () {
		const book = await todayBook(true);
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			await app.vault.createBinary("TodayRule.xlsx", bytes.buffer);
			await app.workspace.openLinkText("TodayRule.xlsx", "", false);
			await (window as any).__ingotSettle(3000);
			const grid = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const shown = (ref: string) => grid.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!.innerText.trim();
			const today = Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000) + 25569;
			return { a1: shown("A1"), today, errors: (window as any).__ingotErrors };
		}, book);
		expect(r.a1).toBe(String(r.today));
		expect(r.errors).toEqual([]);
	});

	it("filters by a colour a formula rule gives, opened before the rule is worked out", async function () {
		const book = await ruleBook();
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Rule.xlsx", bytes.buffer);
			const p = (plugins as any).ingot;
			const out: Record<string, unknown> = {};
			try {
				await app.workspace.openLinkText("Rule.xlsx", "", false);
				// The filter button as soon as it's drawn, without waiting for the engine.
				let btn: HTMLElement | null = null;
				for (let i = 0; i < 200 && !btn; i++) {
					btn = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap td[data-ref=A1] .ingot-filter-btn");
					if (!btn) await new Promise((res) => setTimeout(res, 10));
				}
				// The filter window opens once the rule is worked out: a new one, not one another test left open.
				const before = new Set(document.querySelectorAll(".modal"));
				btn!.click();
				let m: HTMLElement | undefined;
				for (let i = 0; i < 500 && !m; i++) {
					m = [...document.querySelectorAll<HTMLElement>(".modal")].filter((x) => !before.has(x)).pop();
					if (!m) await new Promise((res) => setTimeout(res, 10));
				}
				const by = (window as any).__ingotDropdowns(m!)[0] as HTMLSelectElement;
				out.offered = [...by.options].map((o) => o.value);
				by.value = "color";
				by.dispatchEvent(new Event("input"));
				by.dispatchEvent(new Event("change"));
				await (window as any).__ingotSettle(200);
				// The colour choices: the list's radio buttons (the values' list has checkboxes).
				const items = [...m!.querySelectorAll<HTMLElement>(".ingot-filter-item")].filter((l) => l.querySelector('input[type="radio"]'));
				out.colours = items.map((l) => (l.textContent ?? "").trim());
				const yellow = items.find((l) => (l.textContent ?? "").trim() === "Cell colour #FFFF00")?.querySelector<HTMLInputElement>("input");
				if (!yellow) throw new Error(`no yellow among ${JSON.stringify(out.colours)}`);
				yellow.checked = true;
				yellow.dispatchEvent(new Event("change"));
				[...m!.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === "OK")!.click();
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(500);
				out.hidden = [...((await p.workbooks.get(file)).sheets[0].hiddenRows ?? [])].sort();
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.offered).toContain("color");
		expect([...(r.colours as string[])].sort()).toEqual(["Cell colour #FFFF00", "No fill"]);
		expect(r.hidden).toEqual([2, 4]);
		expect(r.errors).toEqual([]);
	});

	it("saves TODAY() as of today with the file's save time, so it's right the next time the file opens", async function () {
		const book = await todayBook();
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const p = (plugins as any).ingot;
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Today2.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Today2.xlsx", "", false);
			await (window as any).__ingotSettle(2500);
			// An edit away from the dates: the save takes TODAY() as of now too.
			await p.editor.edit(file, "Days", "C1", "8");
			await p.editor.idle();
			const wb = await p.workbooks.get(file);
			const today = Math.floor((Date.now() - new Date().getTimezoneOffset() * 60000) / 86400000) + 25569;
			const cells = wb.sheets[0].cells;
			const savedAt = wb.savedAt as number;
			return { a1: cells.get("A1")?.value, b1: cells.get("B1")?.value, c1: cells.get("C1")?.value, today, fresh: Math.abs(Date.now() - savedAt) < 10 * 60000 };
		}, book);
		expect(r.a1).toBe(r.today);
		expect(r.b1).toBe(r.today + 1);
		expect(r.c1).toBe(8);
		expect(r.fresh).toBe(true);
	});

	it("groups rows, collapses and expands the group from its button, and ungroups", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Groups.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Groups.xlsx#Budget!A2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const rowHead = (r: number) => grid().querySelector<HTMLElement>(`tr[data-row="${r}"] > th`)!;
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(600);
			};
			const sheet = async () => (await p.workbooks.get(file)).sheets[0];
			const out: Record<string, unknown> = {};
			try {
				rowHead(2).click();
				rowHead(3).dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: true }));
				rowHead(3).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 30, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				const items = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")];
				out.menu = items.map((i) => i.innerText.trim()).filter((t) => /group/i.test(t));
				items.find((i) => i.innerText.trim() === "Group rows 2–3")!.click();
				await settle();
				out.levels = [...((await sheet()).outline?.rows ?? [])];
				const button = () => rowHead(4).querySelector<HTMLElement>(".ingot-outline-btn");
				out.button = button()?.getAttribute("aria-label");
				button()!.click();
				await settle();
				out.collapsed = { hidden: [...((await sheet()).hiddenRows ?? [])].sort(), shown: grid().querySelector<HTMLElement>('tr[data-row="2"]')!.hasClass("is-hidden-row"), label: button()?.getAttribute("aria-label") };
				button()!.click();
				await settle();
				out.expanded = [...((await sheet()).hiddenRows ?? [])];
				rowHead(2).click();
				rowHead(3).dispatchEvent(new MouseEvent("click", { bubbles: true, shiftKey: true }));
				rowHead(3).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 30, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Ungroup rows 2–3")!.click();
				await settle();
				out.ungrouped = { levels: (await sheet()).outline?.rows.size ?? 0, button: !!button() };
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.menu).toEqual(["Group rows 2–3"]);
		expect(r.levels).toEqual([[2, 1], [3, 1]]);
		expect(r.button).toBe("Collapse rows 2–3");
		expect(r.collapsed).toEqual({ hidden: [2, 3], shown: true, label: "Expand rows 2–3" });
		expect(r.expanded).toEqual([]);
		expect(r.ungrouped).toEqual({ levels: 0, button: false });
		expect(r.errors).toEqual([]);
	});

	it("makes a table, renames it, checks cells with a list, adds a formatting rule and names a cell from the menu", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Rules.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Rules.xlsx#Budget!B2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
			const key = (k: string, o: KeyboardEventInit = {}) => grid().dispatchEvent(new KeyboardEvent("keydown", { key: k, bubbles: true, ...o }));
			const settle = async () => {
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(700);
			};
			const set = (el: HTMLInputElement | HTMLSelectElement, value: string) => {
				el.value = value;
				el.dispatchEvent(new Event("input"));
				el.dispatchEvent(new Event("change"));
			};
			const menu = async (ref: string, title: string) => {
				td(ref).dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				const items = [...document.querySelectorAll<HTMLElement>(".menu .menu-item")];
				const item = items.find((i) => i.innerText.trim() === title);
				if (!item) throw new Error(`No menu item "${title}" in ${items.map((i) => i.innerText.trim()).join(", ")}`);
				item.click();
				await (window as any).__ingotSettle(400);
				return [...document.querySelectorAll<HTMLElement>(".modal")].pop();
			};
			const press = async (modal: HTMLElement, text: string) => {
				[...modal.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === text)!.click();
				await settle();
			};
			const input = (modal: HTMLElement, label: string) => modal.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;
			const dropdowns = (el: HTMLElement): HTMLSelectElement[] => (window as any).__ingotDropdowns(el);
			const wb = async () => p.workbooks.get(file);
			const out: Record<string, unknown> = {};
			try {
				// Format as table over the block around B2.
				await menu("B2", "Format as table");
				await settle();
				out.table = (await wb()).tables?.map((t: any) => [t.name, t.ref, t.columns.join(",")]);
				// Rename it.
				let modal = (await menu("B3", "Rename table Table1…"))!;
				set(modal.querySelector<HTMLInputElement>("input")!, "Spend");
				await press(modal, "Save");
				out.renamed = (await wb()).tables?.map((t: any) => t.name);
				// A list on G2.
				await app.workspace.openLinkText("Rules.xlsx#Budget!G2", "", false);
				await (window as any).__ingotSettle(400);
				modal = (await menu("G2", "Data validation…"))!;
				set(dropdowns(modal)[0]!, "list");
				await (window as any).__ingotSettle(200);
				modal = [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				set(input(modal, "Source"), "Yes, No");
				await press(modal, "Save");
				const g2 = (await wb()).sheets[0].validations?.find((v: any) => v.ranges.some((x: any) => x.r1 === 2 && x.c1 === 7));
				out.list = g2 ? [g2.type, g2.formula1] : null;
				// Fill B2:B4 red where it's over 1000.
				await app.workspace.openLinkText("Rules.xlsx#Budget!B2", "", false);
				await (window as any).__ingotSettle(400);
				grid().focus();
				key("ArrowDown", { shiftKey: true });
				key("ArrowDown", { shiftKey: true });
				modal = (await menu("B4", "Conditional formatting…"))!;
				set(input(modal, "Value"), "1000");
				await press(modal, "Save");
				const rules = (await wb()).sheets[0].conditions ?? [];
				out.rule = rules.flatMap((b: any) => b.rules.filter((x: any) => x.type === "cellIs").map((x: any) => [x.operator, x.formulas.join(","), b.ranges.length]));
				out.fills = ["B2", "B3"].map((ref) => getComputedStyle(td(ref)).backgroundColor);
				// Name B2.
				await app.workspace.openLinkText("Rules.xlsx#Budget!B2", "", false);
				await (window as any).__ingotSettle(400);
				modal = (await menu("B2", "Define name…"))!;
				out.refersTo = input(modal, "Refers to").value;
				set(input(modal, "Name"), "Rent");
				await press(modal, "Save");
				out.names = (await wb()).names.map((n: any) => [n.name, n.formula]);
				modal = (await menu("B2", "Names…"))!;
				out.listed = [...modal.querySelectorAll<HTMLElement>(".setting-item-name")].map((e) => e.innerText.trim()).filter(Boolean);
				modal.querySelector<HTMLElement>(".modal-close-button")?.click();
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.table).toEqual([["Table1", "A1:E4", "Category,Jan,Feb,Total,Share"]]);
		expect(r.renamed).toEqual(["Spend"]);
		expect(r.list).toEqual(["list", '"Yes,No"']);
		expect(r.rule).toEqual([["greaterThan", "1000", 1]]);
		expect((r.fills as string[])[0]).not.toBe((r.fills as string[])[1]);
		expect(r.refersTo).toBe("=Budget!$B$2");
		expect(r.names).toContainEqual(["Rent", "Budget!$B$2"]);
		expect(r.listed).toContain("Rent");
		expect(r.errors).toEqual([]);
	});

	it("makes a pivot table on a new sheet from the Insert pivot table window", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Pivot.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Pivot.xlsx#Budget!B2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const out: Record<string, unknown> = {};
			try {
				td("B2")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Insert pivot table…")!.click();
				await (window as any).__ingotSettle(400);
				const modal = [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				const selects = (window as any).__ingotDropdowns(modal) as HTMLSelectElement[];
				out.picked = selects.map((x) => x.options[x.selectedIndex]?.text);
				[...modal.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === "Save")!.click();
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(1200);
				const wb = await p.workbooks.get(file);
				const s = wb.sheets.find((x: any) => x.name === "Sheet3");
				out.sheets = wb.sheets.map((x: any) => x.name);
				out.cells = s ? ["A3", "B3", "A4", "B4", "A7", "B7"].map((ref) => s.cells.get(ref)?.value ?? null) : null;
				out.shown = td("A3")?.innerText.trim() ?? null;
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.picked).toEqual(["Category", "All", "Label", "Sum", "Jan", "As they are", "Compact", "At the top"]);
		expect(r.sheets).toEqual(["Budget", "Sheet3", "Net Worth"]);
		expect(r.cells).toEqual(["Row Labels", "Sum of Jan", "Food", 420.5, "Grand Total", 2120.5]);
		expect(r.shown).toBe("Row Labels");
		expect(r.errors).toEqual([]);
	});

	it("makes a pivot table with two row fields and a filter", async function () {
		const book = readFileSync("tests/fixtures/openpyxl-budget.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Pivot2.xlsx", bytes.buffer);
			await app.workspace.openLinkText("Pivot2.xlsx#Budget!B2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const out: Record<string, unknown> = {};
			try {
				td("B2")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Insert pivot table…")!.click();
				await (window as any).__ingotSettle(400);
				const modal = () => [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				const press = (text: string) => [...modal().querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === text)!.click();
				press("Add row field");
				await (window as any).__ingotSettle(200);
				press("Add filter");
				await (window as any).__ingotSettle(200);
				const selects = (window as any).__ingotDropdowns(modal()) as HTMLSelectElement[];
				out.picked = selects.map((x) => x.options[x.selectedIndex]?.text);
				press("Save");
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(1200);
				const wb = await p.workbooks.get(file);
				const s = wb.sheets.find((x: any) => x.name === "Sheet3");
				out.cells = s ? ["A1", "B1", "A3", "B3", "A4", "B4", "A5", "B5", "A10", "B10"].map((ref) => s.cells.get(ref)?.value ?? null) : null;
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.picked).toEqual(["Category", "All", "Label", "Jan", "All", "Label", "Sum", "Jan", "As they are", "Feb", "Compact", "At the top"]);
		// Category, then Jan within it, compact as Excel lays it out; the filter above, showing (All).
		expect(r.cells).toEqual(["Feb", "(All)", "Row Labels", "Sum of Jan", "Food", 420.5, 420.5, 420.5, "Grand Total", 2120.5]);
		expect(r.errors).toEqual([]);
	});

	it("groups a pivot table's dates by year and month from its window", async function () {
		const book = readFileSync("tests/fixtures/pivot-dates.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("PivotDates.xlsx", bytes.buffer);
			await app.workspace.openLinkText("PivotDates.xlsx#Net Worth!J2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const out: Record<string, unknown> = {};
			try {
				td("J2")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Insert pivot table…")!.click();
				await (window as any).__ingotSettle(400);
				const modal = () => [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				const press = (text: string) => [...modal().querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === text)!.click();
				const dropdowns = () => (window as any).__ingotDropdowns(modal()) as HTMLSelectElement[];
				const choose = async (at: number, text: string) => {
					const x = dropdowns()[at]!;
					x.value = [...x.options].find((o) => o.text === text)!.value;
					x.dispatchEvent(new Event("change", { bubbles: true }));
					await (window as any).__ingotSettle(200);
				};
				out.offered = [...dropdowns()[0]!.options].map((o) => o.text);
				await choose(0, "Date (years)");
				press("Add row field");
				await (window as any).__ingotSettle(200);
				await choose(3, "Date (months)");
				// A value is summed as it is, not by its groups.
				out.values = [...dropdowns()[7]!.options].map((o) => o.text);
				await choose(7, "Amt");
				press("Save");
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(1200);
				const wb = await p.workbooks.get(file);
				const s = wb.sheets.find((x: any) => x.name === "Sheet4");
				out.cells = s ? ["A3", "B3", "A4", "B4", "A5", "B5", "A8", "B8", "A12", "B12"].map((ref) => s.cells.get(ref)?.value ?? null) : null;
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		expect(r.offered).toEqual(["Date", "Date (years)", "Date (quarters)", "Date (months)", "Date (days)", "Region", "Amt"]);
		expect(r.values).toEqual(["Date", "Region", "Amt"]);
		expect(r.cells).toEqual(["Row Labels", "Sum of Amt", "2024", 15, "Jan", 3, "2025", 112, "Grand Total", 127]);
		expect(r.errors).toEqual([]);
	});

	it("filters a pivot table's items, adds a calculated field and collapses an item", async function () {
		const book = readFileSync("tests/fixtures/pivot-dates.xlsx").toString("base64");
		const r = await browser.executeObsidian(async ({ app, plugins }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("PivotMore.xlsx", bytes.buffer);
			await app.workspace.openLinkText("PivotMore.xlsx#Net Worth!J2", "", false);
			const p = (plugins as any).ingot;
			await (window as any).__ingotSettle(800);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			const td = (ref: string) => grid().querySelector<HTMLElement>(`td[data-ref=${ref}]`);
			const out: Record<string, unknown> = {};
			try {
				td("J2")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Insert pivot table…")!.click();
				await (window as any).__ingotSettle(400);
				const modal = () => [...document.querySelectorAll<HTMLElement>(".modal")].pop()!;
				const press = (text: string) => [...modal().querySelectorAll<HTMLButtonElement>("button")].find((b) => b.innerText.trim() === text)!.click();
				const dropdowns = () => (window as any).__ingotDropdowns(modal()) as HTMLSelectElement[];
				const choose = async (at: number, text: string) => {
					const x = dropdowns()[at]!;
					x.value = [...x.options].find((o) => o.text === text)!.value;
					x.dispatchEvent(new Event("change", { bubbles: true }));
					await (window as any).__ingotSettle(200);
				};
				await choose(0, "Date (years)");
				await choose(1, "Top items");
				const type = (label: string, text: string) => {
					const box = [...modal().querySelectorAll<HTMLInputElement>(`input[aria-label="${label}"]`)].pop()!;
					box.value = text;
					box.dispatchEvent(new Event("input", { bubbles: true }));
				};
				type("Filter by", "1");
				press("Add row field");
				await (window as any).__ingotSettle(200);
				await choose(3, "Region");
				press("Add calculated field");
				await (window as any).__ingotSettle(200);
				type("Name", "Twice");
				type("Formula", "=Amt*2");
				const value = dropdowns().findIndex((x) => [...x.options].some((o) => o.text === "Amt") && ![...x.options].some((o) => o.text === "Date (years)"));
				await choose(value, "Amt");
				// Region's own, the last of the two; the top filter's choice of value sits between them now.
				const sorted = dropdowns().map((x, i) => ([...x.options].some((o) => o.text === "Sum of Amt, smallest first") ? i : -1)).filter((i) => i >= 0);
				await choose(sorted[sorted.length - 1]!, "Sum of Amt, smallest first");
				press("Save");
				await (window as any).__ingotSettle(300);
				await p.editor.idle();
				await (window as any).__ingotSettle(1200);
				const cells = async () => { const s = (await p.workbooks.get(file)).sheets.find((x: any) => x.name === "Sheet4"); return s ? ["A5", "B5", "C5", "A6", "B6", "A7", "A8", "B8"].map((ref) => s.cells.get(ref)?.value ?? null) : null; };
				out.cells = await cells();
				td("A5")!.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 60, clientY: 60 }));
				await (window as any).__ingotSettle(300);
				[...document.querySelectorAll<HTMLElement>(".menu .menu-item")].find((i) => i.innerText.trim() === "Collapse or expand pivot item")!.click();
				await (window as any).__ingotSettle(400);
				await p.editor.idle();
				await (window as any).__ingotSettle(1000);
				out.shut = await cells();
			} catch (e) {
				out.failed = (e as Error).message;
			}
			out.errors = (window as any).__ingotErrors;
			return out;
		}, book);
		expect(r.failed).toBeUndefined();
		// 2025 is the top year; its regions inside it, the smallest first, then collapsed.
		expect(r.cells).toEqual(["2025", 112, 224, "S", 32, "N", "Grand Total", 112]);
		expect(r.shut).toEqual(["2025", 112, 224, "Grand Total", 112, null, null, null]);
		expect(r.errors).toEqual([]);
	});

	it("raised no uncaught errors", async function () {
		const errors = await browser.executeObsidian(() => (window as any).__ingotErrors ?? []);
		expect(errors).toEqual([]);
	});
});
