// Merged cells drawn as one, and hidden rows, columns and sheets left out, in a real Obsidian; Hide saves into the file.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { readFileSync } from "fs";
import JSZip from "jszip";
import { NS, rowsXml, smallBook } from "../../small-book";

async function book(): Promise<string> {
	const zip = await JSZip.loadAsync(readFileSync("tests/fixtures/ironcalc-budget.xlsx"));
	const ws = "xl/worksheets/sheet1.xml", wb = "xl/workbook.xml";
	let x = await zip.file(ws)!.async("string");
	// H2:H4 with row 3 hidden, and I1 adding up the rows that show.
	const put = (row: number, cell: string) => { x = x.replace(new RegExp(`(<row r="${row}"[^>]*>[\\s\\S]*?)</row>`), `$1${cell}</row>`); };
	put(1, '<c r="I1"><f>SUBTOTAL(109,H2:H4)</f><v>30</v></c>');
	put(2, '<c r="H2"><v>10</v></c>');
	put(3, '<c r="H3"><v>1000</v></c>');
	put(4, '<c r="H4"><v>20</v></c>');
	x = x.replace(/<row r="3"/, '<row r="3" hidden="1"').replace(/<sheetData/, '<cols><col min="3" max="3" width="12" hidden="1" customWidth="1"/></cols><sheetData').replace(/<\/sheetData>/, '</sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>');
	zip.file(ws, x);
	zip.file(wb, (await zip.file(wb)!.async("string")).replace(/(<sheet [^>]*name="Summary")/, '$1 state="hidden"'));
	return (await zip.generateAsync({ type: "nodebuffer" })).toString("base64");
}

describe("merged cells and hidden rows, columns and sheets", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("draws a merge as one cell, leaves hidden ones out, and saves Hide into the file", async function () {
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const bytes = Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Merged.xlsx", bytes.buffer);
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
			await until(() => td("A2")?.innerText.trim());
			await until(() => td("A1")?.querySelector<HTMLElement>(".ingot-merge-box")?.style.width);
			const head = (i: number) => (el().querySelector("thead tr")!.children[i] as HTMLElement).getBoundingClientRect().width;
			const box = td("A1")!.querySelector<HTMLElement>(".ingot-merge-box")!;
			const out: Record<string, unknown> = {
				boxText: box.innerText.trim(),
				boxWidth: Math.round(box.getBoundingClientRect().width),
				spanWidth: Math.round(head(1) + head(2)),
				coverText: td("B1")!.innerText.trim(),
				coverClass: td("B1")!.classList.contains("ingot-merge-cover"),
				row3Height: td("A3")!.getBoundingClientRect().height,
				colCWidth: Math.round(td("C2")!.getBoundingClientRect().width),
				tabs: [...el().querySelectorAll(".ingot-tab")].map((t) => (t as HTMLElement).innerText),
			};
			td("B1")!.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			td("B1")!.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, pointerType: "mouse", button: 0 }));
			await (window as any).__ingotSettle(200);
			out.selected = view.highlight;
			// The fill handle is at the merge's corner, not its first cell's, and the text box covers the merge.
			const whole = td("A1")!.querySelector(".ingot-merge-box")!.getBoundingClientRect(), dot = td("A1")!.querySelector(".ingot-fill-handle")!.getBoundingClientRect();
			out.corner = Math.abs(dot.right - whole.right) <= 2 && Math.abs(dot.bottom - whole.bottom) <= 2;
			view.startEdit(view.workbook.sheets[0], "A1");
			const over = el().querySelector<HTMLInputElement>(".ingot-input")!;
			out.covers = Math.abs(over.getBoundingClientRect().width - whole.width) <= 2;
			over.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
			await (window as any).__ingotSettle(200);
			// A second tap, still not on the merge's first cell, edits it on a phone or tablet.
			const tap = (type: string) => td("B1")!.dispatchEvent(new PointerEvent(type, { bubbles: true, pointerType: "touch", button: 0 }));
			tap("pointerdown");
			tap("pointerup");
			const typing = el().querySelector<HTMLInputElement>(".ingot-input");
			out.tapped = typing?.value ?? null;
			typing?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
			await (window as any).__ingotSettle(200);
			await view.hideLines(view.workbook.sheets[0], "row", [2], true);
			out.row2Hidden = await until(() => td("A2")?.getBoundingClientRect().height === 0);
			out.subtotal = await until(() => td("I1")?.innerText.trim() === "20") ? "20" : td("I1")?.innerText.trim();
			// Phones have undo and redo buttons; a desktop has Ctrl+Z, and the commands.
			const undo = el().querySelector<HTMLElement>(".ingot-undo");
			out.undoButton = !!undo;
			if (undo) {
				undo.click();
				out.undone = await until(() => (td("A2")?.getBoundingClientRect().height ?? 0) > 0);
				el().querySelector<HTMLElement>(".ingot-redo")!.click();
				out.redone = await until(() => td("A2")?.getBoundingClientRect().height === 0);
			}
			out.saved = new Uint8Array(await app.vault.readBinary(file)).length;
			return out;
		}, await book());
		expect(r.boxText).toBe("Category");
		expect(Math.abs((r.boxWidth as number) - (r.spanWidth as number))).toBeLessThanOrEqual(2);
		expect(r.coverText).toBe("");
		expect(r.coverClass).toBe(true);
		expect(r.row3Height).toBe(0);
		expect(r.colCWidth).toBeLessThanOrEqual(1);
		expect(r.tabs).toEqual(["Budget"]);
		expect(r.selected).toBe("A1");
		expect([r.corner, r.covers]).toEqual([true, true]);
		expect(r.row2Hidden).toBe(true);
		expect(r.subtotal).toBe("20");
		const mobile = !String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop").startsWith("desktop");
		expect(r.tapped).toBe(mobile ? "Category" : null);
		expect(r.undoButton).toBe(mobile);
		if (mobile) {
			expect(r.undone).toBe(true);
			expect(r.redone).toBe(true);
		}
		const saved = await JSZip.loadAsync(Buffer.from(await browser.executeObsidian(async ({ app }) => {
			const b = new Uint8Array(await app.vault.adapter.readBinary("Merged.xlsx"));
			let s = "";
			for (const x of b) s += String.fromCharCode(x);
			return btoa(s);
		}), "base64"));
		expect(await saved.file("xl/worksheets/sheet1.xml")!.async("string")).toMatch(/<row r="2"[^>]*hidden="1"/);
	});

	it("shows a merge where frozen rows and columns cross, and types in all of it, also when it was scrolled away", async function () {
		const rows = Object.fromEntries(Array.from({ length: 400 }, (_, i) => [i + 1, { F: i + 1 } as Record<string, string | number>]));
		rows[2]!.A = "Title";
		rows[20]!.A = "Tall";
		const book = await smallBook({ S: `<sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="4" topLeftCell="C5" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>${rowsXml(rows)}<mergeCells count="2"><mergeCell ref="A2:B4"/><mergeCell ref="A20:B300"/></mergeCells>` });
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const settle = (ms: number) => (window as any).__ingotSettle(ms);
			const file = await app.vault.createBinary("Crossing.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any, el = view.contentEl as HTMLElement;
			const box = (ref: string) => el.querySelector<HTMLElement>(`td[data-ref=${ref}] > .ingot-merge-box`);
			for (let t = 0; t < 100 && !box("A2")?.style.width; t++) await settle(100);
			// The merge's own cell is on top all over it, not the cells it covers.
			const onTop = (over: HTMLElement, owner: Element) => {
				const at = over.getBoundingClientRect();
				return [0.1, 0.5, 0.9].every((y) => [0.1, 0.5, 0.9].every((x) => owner.contains(document.elementFromPoint(at.left + at.width * x, at.top + at.height * y))));
			};
			box("A2")!.style.pointerEvents = "auto"; // it lets the mouse through, which would hide it from elementFromPoint
			const out: Record<string, unknown> = { shown: onTop(box("A2")!, box("A2")!) };
			box("A2")!.style.pointerEvents = "";
			const type = async (ref: string) => {
				const whole = ref === "A2" ? box(ref)!.getBoundingClientRect() : null;
				view.startEdit(view.currentSheet(), ref);
				await settle(100);
				const input = el.querySelector<HTMLInputElement>(".ingot-input")!, at = input.getBoundingClientRect();
				const got = { onTop: onTop(input, input), width: Math.round(at.width), height: Math.round(at.height), whole: !whole || (Math.abs(whole.width - at.width) <= 2 && Math.abs(whole.height - at.height) <= 2) };
				input.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
				await settle(300);
				return got;
			};
			out.title = await type("A2");
			view.gridEl.scrollTop = view.gridEl.scrollHeight * 0.9;
			await settle(500);
			out.gone = !el.querySelector("td[data-ref=A20]");
			out.tall = await type("A20");
			out.row = el.querySelector("td[data-ref=F20]")!.getBoundingClientRect().height;
			return out;
		}, Buffer.from(book).toString("base64")) as any;
		console.log(JSON.stringify(r));
		expect([r.shown, r.title.onTop, r.title.whole, r.gone]).toEqual([true, true, true, true]);
		expect(r.tall.height).toBeGreaterThan(3 * r.row);
	});

	it("makes a merge that ends past the frozen rows and columns smaller as the sheet scrolls, so it covers nothing else", async function () {
		const book = async (count: number) => {
			const rows = Object.fromEntries(Array.from({ length: count }, (_, i) => [i + 1, { H: i + 1, ...(i > 5 ? { A: `a${i + 1}` } : {}) } as Record<string, string | number>]));
			rows[2]!.A = "Tall";
			rows[1]!.A = "Wide";
			return Buffer.from(await smallBook({ S: `<sheetViews><sheetView workbookViewId="0"><pane xSplit="2" ySplit="3" topLeftCell="C4" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>${rowsXml(rows)}<mergeCells count="2"><mergeCell ref="A1:F1"/><mergeCell ref="A2:B6"/></mergeCells>` })).toString("base64");
		};
		for (const count of [60, 3000]) {
			const r = await browser.executeObsidian(async ({ app }, book, name) => {
				const settle = (ms: number) => (window as any).__ingotSettle(ms);
				const file = await app.vault.createBinary(name, Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
				const leaf = app.workspace.getLeaf(false);
				await leaf.openFile(file);
				const view = leaf.view as any, el = view.contentEl as HTMLElement, grid = () => view.gridEl as HTMLElement;
				const rect = (ref: string) => el.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!.getBoundingClientRect();
				const box = (ref: string) => el.querySelector<HTMLElement>(`td[data-ref=${ref}] > .ingot-merge-box`)!;
				for (let t = 0; t < 100 && !box("A2")?.style.width; t++) await settle(100);
				const near = (a: number, b: number) => Math.abs(a - b) <= 2;
				const size = (ref: string) => box(ref).getBoundingClientRect();
				const whole = () => [near(size("A1").right, rect("F1").right), near(size("A2").bottom, rect("A6").bottom)];
				const out: Record<string, unknown> = { before: whole() };
				grid().scrollTop = 30;
				grid().scrollLeft = 40;
				await settle(300);
				out.partly = whole();
				grid().scrollTop = 400;
				grid().scrollLeft = grid().scrollWidth;
				await settle(500);
				out.gone = [near(size("A1").right, Math.max(rect("B1").right, rect("F1").right)), near(size("A2").bottom, rect("A3").bottom)];
				grid().scrollTop = 0;
				grid().scrollLeft = 0;
				await settle(500);
				out.back = whole();
				return out;
			}, await book(count), `Crossing ${count}.xlsx`);
			console.log(JSON.stringify(r));
			expect(r).toEqual({ before: [true, true], partly: [true, true], gone: [true, true], back: [true, true] });
		}
	});

	it("keeps a merge whole as the sheet scrolls when the frozen rows or columns it starts in are hidden", async function () {
		const rows = rowsXml(Object.fromEntries(Array.from({ length: 3000 }, (_, i) => [i + 1, { H: i + 1, ...(i === 0 ? { F: "Tall" } : i === 2 ? { A: "Wide" } : {}) } as Record<string, string | number>])), { 1: ' hidden="1"' });
		const book = Buffer.from(await smallBook({ S: `<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><cols><col min="1" max="1" width="12" hidden="1" customWidth="1"/><col min="2" max="12" width="30" customWidth="1"/></cols>${rows}<mergeCells count="2"><mergeCell ref="F1:F2000"/><mergeCell ref="A3:D3"/></mergeCells>` })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const settle = (ms: number) => (window as any).__ingotSettle(ms);
			const file = await app.vault.createBinary("Hidden frozen.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any, el = view.contentEl as HTMLElement;
			const box = (ref: string) => el.querySelector<HTMLElement>(`td[data-ref=${ref}] > .ingot-merge-box`);
			for (let t = 0; t < 100 && !(box("F2")?.style.width && box("B3")?.style.width); t++) await settle(100);
			const sizes = () => [box("F2")!.getBoundingClientRect().height, box("B3")!.getBoundingClientRect().width].map(Math.round);
			const before = sizes(), grid = view.gridEl as HTMLElement;
			grid.scrollTop = 40;
			grid.scrollLeft = 60;
			await settle(400);
			return { before, after: sizes(), scrolled: [grid.scrollTop, grid.scrollLeft].map(Math.round) };
		}, book);
		console.log(JSON.stringify(r));
		expect(r.scrolled).toEqual([40, 60]);
		r.after.forEach((n, i) => expect(Math.abs(n - r.before[i]!)).toBeLessThanOrEqual(2));
	});

	it("pastes merged cells without touching rows a filter hides or what formats cover, and copies a column on its own", async function () {
		const rows = rowsXml({
			1: { A: "Title" }, 2: { A: 1, B: 2, C: 3 }, 3: { A: 4, B: 5, C: 6 },
			6: { E: "Kind", F: "Note" }, 7: { E: "x", F: "f7" }, 8: { E: "y", F: "f8" }, 9: { E: "x", F: "f9" },
			12: { A: 10, B: 20, D: ["SUM(A12:B12)", 30] }, 14: { A: "wide" },
		}, { 8: ' hidden="1"' });
		const data = Buffer.from(await smallBook({ S: `${rows}<autoFilter ref="E6:F9"><filterColumn colId="0"><filters><filter val="x"/></filters></filterColumn></autoFilter><mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="A14:B14"/></mergeCells>` })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const file = await app.vault.createBinary("Paste.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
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
			await until(() => el().querySelector<HTMLElement>("td[data-ref=A2]")?.innerText.trim());
			const sheet = () => view.workbook.sheets[0];
			const value = (ref: string) => sheet().cells.get(ref)?.value ?? null;
			const merges = () => (sheet().merges ?? []).map((m: any) => `${m.r1},${m.c1},${m.r2},${m.c2}`).sort();
			const pick = (r1: number, c1: number, r2 = r1, c2 = c1) => view.selectRect(sheet(), { r1, c1, r2, c2 });
			const saved = async (n: number) => until(() => merges().length === n);
			const out: Record<string, unknown> = {};

			// The merged A14:B14 down the filtered list: row 8, hidden, keeps what it has.
			pick(14, 1, 14, 2);
			let clip = view.copyText(sheet(), false);
			pick(7, 5, 9, 6);
			await view.paste(sheet(), clip.text);
			await saved(4);
			out.filtered = [["E7", "F7", "E8", "F8", "E9", "F9"].map(value), merges()];

			// Only its format on cells with something in them: it's kept, and so is the sum.
			pick(12, 1);
			await view.paste(sheet(), clip.text, "", "formats");
			await saved(5);
			out.formats = ["A12", "B12", "D12"].map(value);

			// Column A by its heading, under a title merged across A1:C1.
			pick(1, 1, view.size.rows, 1);
			clip = view.copyText(sheet(), false);
			out.column = clip.text.split("\n").slice(0, 3);
			out.cut = view.copyText(sheet(), true);
			out.notice = [...document.querySelectorAll<HTMLElement>(".notice")].some((n) => /Merged cells reach past these columns/.test(n.textContent ?? ""));

			// A selection that touches a merge takes in all of it, on screen too.
			pick(1, 1, 3, 2);
			out.wide = [view.selection(), !!el().querySelector("td[data-ref=C3]")?.classList.contains("is-in-range")];
			// Merged cells pasted where they'd cut through others are refused, and nothing's lost.
			pick(14, 1);
			clip = view.copyText(sheet(), false);
			pick(7, 4);
			const mtime = file.stat.mtime;
			await view.paste(sheet(), clip.text);
			await (window as any).__ingotSettle(500);
			out.through = [value("D7"), value("E7"), [...document.querySelectorAll<HTMLElement>(".notice")].some((n) => /cut through the merged cells E7:F7/.test(n.textContent ?? "")), file.stat.mtime > mtime];
			return out;
		}, data);
		console.log(JSON.stringify(r));
		expect(r).toEqual({
			wide: [{ r1: 1, c1: 1, r2: 3, c2: 3 }, true], through: [null, "wide", true, false], filtered: [["wide", null, "y", "f8", "wide", null], ["1,1,1,3", "14,1,14,2", "7,5,7,6", "9,5,9,6"]],
			formats: [10, 20, 30], column: ["Title", "1", "4"], cut: null, notice: true,
		});
	});

	it("draws a whole column's and row's format on their empty cells", async function () {
		const styles = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${["FFFFFF00", "FF00FF00"].map((c) => `<fill><patternFill patternType="solid"><fgColor rgb="${c}"/></patternFill></fill>`).join("")}</fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="3"><xf/><xf fillId="2" applyFill="1"/><xf fillId="3" applyFill="1"/></cellXfs></styleSheet>`;
		const made = await smallBook({ S: '<cols><col min="2" max="2" width="9" style="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row><row r="3" s="2" customFormat="1"/></sheetData>' }, { wbRels: [["rId9", "styles", "styles.xml"]], parts: { "xl/styles.xml": styles } });
		const r = await browser.executeObsidian(async ({ app }, book) => {
			const file = await app.vault.createBinary("Lines.xlsx", Uint8Array.from(atob(book), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const td = (ref: string) => (leaf.view as any).contentEl.querySelector(`td[data-ref=${ref}]`) as HTMLElement | null;
			for (let t = 0; t < 10000 && !td("A1")?.innerText.trim(); t += 100) await (window as any).__ingotSettle(100);
			const plain = getComputedStyle(td("A2")!).backgroundColor;
			return ["B1", "B2", "B5", "A3", "B3"].map((ref) => { const c = getComputedStyle(td(ref)!).backgroundColor; return c === plain ? "plain" : c; });
		}, Buffer.from(made).toString("base64"));
		expect(r).toEqual(["plain", "rgb(255, 255, 0)", "rgb(255, 255, 0)", "rgb(0, 255, 0)", "rgb(0, 255, 0)"]);
	});

	it("shows a merge whose first row or column is hidden in the rest of it, and types into it there", async function () {
		const rows = rowsXml({ 1: { A: "Across" }, 3: { A: "Down", C: 1 }, 4: { C: 2 }, 5: { C: 3 } }, { 3: ' hidden="1"' });
		const data = Buffer.from(await smallBook({ S: `<cols><col min="1" max="1" width="10" hidden="1" customWidth="1"/></cols>${rows}<mergeCells count="2"><mergeCell ref="A1:C1"/><mergeCell ref="B3:B5"/></mergeCells>`.replace('r="A3"', 'r="B3"'), Long: rowsXml({ 1: { A: "Top" }, 1050: { A: "End" } }) })).toString("base64");
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const file = await app.vault.createBinary("Hidden start.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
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
			const td = (ref: string) => el().querySelector<HTMLElement>(`td[data-ref="${ref}"]`)!;
			const box = (ref: string) => td(ref)?.querySelector<HTMLElement>(".ingot-merge-box");
			await until(() => box("B1")?.style.width && box("B4")?.style.width);
			const near = (a: number, b: number) => Math.abs(a - b) <= 2;
			const look = () => {
				const across = box("B1")?.getBoundingClientRect(), down = box("B4")?.getBoundingClientRect();
				const b1 = td("B1").getBoundingClientRect(), c1 = td("C1").getBoundingClientRect(), b4 = td("B4").getBoundingClientRect(), b5 = td("B5").getBoundingClientRect();
				return [box("B1")?.innerText.trim(), box("B4")?.innerText.trim(), !!across && near(across.left, b1.left) && near(across.right, c1.right), !!down && near(down.top, b4.top) && near(down.bottom, b5.bottom)];
			};
			const before = look();
			td("C1").dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
			const picked = view.highlight;
			view.startEdit(view.workbook.sheets[0], "A1", "New");
			const typing = document.querySelector<HTMLInputElement>(".ingot-input")?.getBoundingClientRect().width ?? 0;
			document.querySelector(".ingot-input")?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			await until(() => view.workbook.sheets[0].cells.get("A1")?.value === "New" && box("B1")?.innerText.trim() === "New");
			await (window as any).__ingotSettle(200);
			const after = look();
			// On another sheet, long and with no merges, the same cell is its own.
			el().querySelectorAll<HTMLElement>(".ingot-tab")[1]!.click();
			await until(() => td("A1")?.innerText.trim() === "Top");
			view.startEdit(view.workbook.sheets[1], "B3", "Here");
			const other = document.querySelector<HTMLElement>(".ingot-input")?.parentElement?.dataset.ref ?? null;
			document.querySelector(".ingot-input")?.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
			const saved = await until(() => view.workbook.sheets[1].cells.get("B3")?.value);
			return { before, picked, typing, after, other, saved };
		}, data);
		expect(r.before).toEqual(["Across", "Down", true, true]);
		expect(r.picked).toBe("A1");
		expect(r.typing).toBeGreaterThan(20);
		expect(r.after).toEqual(["New", "Down", true, true]);
		expect([r.other, r.saved]).toEqual(["B3", "Here"]);
	});
});
