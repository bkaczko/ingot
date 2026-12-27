import { readFileSync } from "fs";
// Text boxes, shapes, lines and timelines made in a real Obsidian from the cell menu, then moved, resized, edited and
// deleted; and a slicer's settings.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { insertPivotSlicers } from "../../../src/slicer-insert";
import { insertTimeline } from "../../../src/timeline-insert";
import { createPivot } from "../../../src/pivot-create";
import { insertShape } from "../../../src/shape-insert";
import { pickedGroups } from "../../pivot-book";
import { NS, rowsXml, smallBook } from "../../small-book";
import { tableSlicerBook } from "../../slicer-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const b64 = (b: Uint8Array) => Buffer.from(b).toString("base64");
const zipOf = (bytes: unknown) => JSZip.loadAsync(new Uint8Array(bytes as number[]));
const DATA = rowsXml({ 1: { A: "Item", B: "Jan" }, 2: { A: "Rent", B: 5 } });

/** Four dates of 2024 with their fruit, and a pivot table of them on a sheet of its own. */
async function datedPivot() {
	const styles = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;
	const rows = rowsXml({ 1: { A: "When", B: "Fruit", C: "Qty" }, 2: { A: 45306, B: "Apple", C: 1 }, 3: { A: 45361, B: "Pear", C: 2 }, 4: { A: 45371, B: "Apple", C: 3 }, 5: { A: 45448, B: "Pear", C: 4 } });
	const book = await smallBook({ S: rows.replace(/<c r="A([2-9])"/g, `<c r="A$1" s="1"`) }, { wbRels: [["rId70", "styles", "styles.xml"]], parts: { "xl/styles.xml": styles }, types: `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` });
	return createPivot(book, { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 3 }, rows: [1], cols: [], values: [{ field: 2, fn: "sum" }] }, parseXml, serialize);
}

describe("inserting shapes and timelines", function () {
	before(async function () {
		await browser.executeObsidian(({ app }) => {
			const w = window as any;
			w.__until = async (get: () => unknown, ms = 10000) => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await w.__ingotSettle(100);
				}
				return get();
			};
			w.__open = async (name: string, data: string, sheet: string) => {
				const file = await app.vault.createBinary(name, Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
				await app.workspace.openLinkText(`${name}#${sheet}!A1`, "", false);
				const view = app.workspace.getMostRecentLeaf()!.view as any;
				await w.__until(() => view.contentEl.querySelector("td[data-ref=A1]"));
				return { file, view, root: view.contentEl as HTMLElement };
			};
			w.__menu = async (root: HTMLElement, ref: string, title: string) => {
				const td = root.querySelector<HTMLElement>(`td[data-ref=${ref}]`)!;
				td.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, pointerType: "mouse", button: 0 }));
				td.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 100, clientY: 100 }));
				const item = await w.__until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((i) => i.textContent?.trim() === title));
				item.click();
			};
			// The menu item of a drawn object, picked first.
			w.__object = async (view: any, title: string, i = 0) => {
				view.pickObject(view.chartsShown[i]);
				(await w.__until(() => view.contentEl.querySelector(".ingot-object-more"))).click();
				(await w.__until(() => Array.from(document.querySelectorAll<HTMLElement>(".menu .menu-item")).find((x) => x.textContent?.trim() === title))).click();
			};
			w.__press = (text: string) => Array.from(document.querySelectorAll<HTMLElement>(".modal button")).find((b) => b.textContent === text)!.click();
			w.__fire = (el: Element, type: string, x: number, y: number) => el.dispatchEvent(new PointerEvent(type, { bubbles: true, cancelable: true, pointerId: 1, pointerType: "mouse", button: 0, clientX: x, clientY: y }));
		});
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("inserts a text box with its text, moves and deletes it, and undo brings it back", async function () {
		const r = await browser.executeObsidian(async ({ app, plugins }, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open("Box.xlsx", data, "S");
			await w.__menu(root, "B3", "Insert text box…");
			const area = await w.__until(() => document.querySelector<HTMLTextAreaElement>(".modal .ingot-shape-form textarea"));
			area.value = "Due Friday";
			area.dispatchEvent(new Event("input"));
			w.__press("Insert");
			const pic = () => root.querySelector<HTMLElement>(".ingot-picture:not(.ingot-chart-pane)");
			await w.__until(() => pic()?.querySelector("img")?.complete);
			out.closed = await w.__until(() => !document.querySelector(".modal"));
			out.placed = view.pictures[0].from;
			out.text = new TextDecoder().decode(view.pictures[0].data).includes("Due Friday");
			const at = pic()!.getBoundingClientRect(), x = at.left + 10, y = at.top + 10;
			w.__fire(pic()!, "pointerdown", x, y);
			w.__fire(pic()!, "pointermove", x + 10, y + 6);
			w.__fire(pic()!, "pointermove", x + 20, y + 12);
			w.__fire(pic()!, "pointerup", x + 20, y + 12);
			await w.__until(() => view.pictures[0]?.from.x === 20);
			out.moved = view.pictures[0].from;
			await (plugins as any).ingot.editor.idle();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			const grid = root.querySelector<HTMLElement>(".ingot-grid-wrap")!;
			await w.__until(() => pic()?.hasClass("is-picked"));
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true }));
			await w.__until(() => !view.pictures.length && !pic());
			out.left = view.pictures.length;
			grid.dispatchEvent(new KeyboardEvent("keydown", { key: "z", bubbles: true, ...w.__ingotMod }));
			await w.__until(() => view.pictures.length === 1);
			out.undone = view.pictures.length;
			return out;
		}, b64(await smallBook({ S: DATA })));
		expect([r.closed, r.text, r.left, r.undone]).toEqual([true, true, 0, 1]);
		expect(r.placed).toEqual({ col: 2, row: 3, x: 0, y: 0 });
		expect(r.moved).toEqual({ col: 2, row: 3, x: 20, y: 12 });
		expect(await (await zipOf(r.saved)).file("xl/drawings/drawing1.xml")!.async("string")).toMatch(/name="TextBox 1"\/><xdr:cNvSpPr txBox="1"\/>/);
	});

	it("inserts an ellipse without a fill and a flat arrow, which can be taken hold of and made to slope", async function () {
		const r = await browser.executeObsidian(async ({ app, plugins }, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open("Shapes.xlsx", data, "S");
			const kind = async (v: string) => {
				const d = await w.__until(() => document.querySelector<HTMLSelectElement>(".modal .ingot-shape-form select"));
				d.value = v;
				d.dispatchEvent(new Event("change"));
			};
			await w.__menu(root, "D2", "Insert shape…");
			await kind("ellipse");
			document.querySelector<HTMLElement>(".modal .ingot-shape-fill .checkbox-container")!.click();
			w.__press("Insert");
			await w.__until(() => view.pictures.length === 1 && !document.querySelector(".modal"));
			await w.__menu(root, "A8", "Insert shape…");
			await kind("arrow");
			out.lineOptions = [document.querySelectorAll(".modal textarea").length, document.querySelectorAll(".modal .ingot-shape-fill").length, document.querySelectorAll(".modal .ingot-shape-outline").length];
			w.__press("Insert");
			await w.__until(() => view.pictures.length === 2 && !document.querySelector(".modal"));
			const arrow = () => view.chartsShown.find((x: any) => x.bleed).el as HTMLElement;
			await w.__until(() => arrow().querySelector("img")?.complete);
			const at = arrow().getBoundingClientRect();
			out.flat = [view.pictures[1].width, view.pictures[1].height, Math.round(at.height)];
			// A little above the line still takes hold of it.
			const x = at.left + 60, hit = document.elementFromPoint(x, at.top - 4)!;
			out.hit = arrow().contains(hit);
			w.__fire(hit, "pointerdown", x, at.top - 4);
			w.__fire(hit, "pointerup", x, at.top - 4);
			const handle = await w.__until(() => arrow().querySelector(".ingot-object-handle.is-se"));
			w.__fire(handle, "pointerdown", at.right, at.bottom);
			w.__fire(handle, "pointermove", at.right, at.bottom + 20);
			w.__fire(handle, "pointermove", at.right, at.bottom + 40);
			w.__fire(handle, "pointerup", at.right, at.bottom + 40);
			await w.__until(() => view.pictures[1].height === 40);
			out.sloped = [view.pictures[1].width, view.pictures[1].height];
			await (plugins as any).ingot.editor.idle();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return out;
		}, b64(await smallBook({ S: DATA })));
		expect(r.lineOptions).toEqual([0, 0, 1]);
		expect(r.flat).toEqual([192, 0, 0]);
		expect(r.hit).toBe(true);
		expect(r.sloped).toEqual([192, 40]);
		const xml = await (await zipOf(r.saved)).file("xl/drawings/drawing1.xml")!.async("string");
		expect(xml).toMatch(/prst="ellipse"><a:avLst\/><\/a:prstGeom><a:noFill\/>/);
		expect(xml).toMatch(/prst="straightConnector1".*<a:tailEnd type="triangle"\/>/);
	});

	it("doesn't insert on a protected sheet", async function () {
		const r = await browser.executeObsidian(async (_, data) => {
			const w = window as any;
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Locked.xlsx", data, "S");
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			await w.__menu(root, "B3", "Insert text box…");
			const notice = await w.__until(() => document.querySelector(".notice")?.textContent);
			return { notice, modal: !!document.querySelector(".modal"), pictures: view.pictures.length };
		}, b64(await smallBook({ S: `${DATA}<sheetProtection sheet="1" objects="1" scenarios="1"/>` })));
		expect(r.notice).toMatch(/protected/i);
		expect([r.modal, r.pictures]).toEqual([false, 0]);
	});

	it("inserts a timeline for a pivot table's dates, and a click on a month filters by it", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async ({ app, plugins }, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open("When.xlsx", data, sheet);
			const total = () => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get("B6")?.value;
			out.before = total();
			await w.__menu(root, "A4", "Insert timeline…");
			out.offered = (await w.__until(() => { const s = Array.from(document.querySelectorAll<HTMLElement>(".modal .ingot-timeline-form .setting-item")).flatMap((x) => x.querySelector("select") ?? []); return s.length === 2 && s; }) as HTMLSelectElement[]).map((s) => s.selectedOptions[0]!.text);
			w.__press("Insert");
			const months = () => Array.from(root.querySelectorAll<HTMLElement>(".ingot-picture:not(.ingot-chart-pane) .ingot-slicer-item"));
			await w.__until(() => months().length);
			out.months = months().length;
			months()[2]!.click();
			await w.__until(() => total() === 5);
			out.after = total();
			await (plugins as any).ingot.editor.idle();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r.offered).toEqual(["When", "Months"]);
		expect([r.before, r.months, r.after]).toEqual([10, 12, 5]);
		expect(await (await zipOf(r.saved)).file("xl/timelineCaches/timelineCache1.xml")!.async("string")).toMatch(/filterType="dateBetween"/);
	});

	it("puts a pivot table's values in rows from its fields window, then takes its row field out", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Rows.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			const setting = (name: string) => Array.from(document.querySelectorAll<HTMLElement>(".modal .setting-item")).find((s) => s.querySelector(".setting-item-name")?.textContent === name);
			await w.__menu(root, "A4", "Change pivot table fields…");
			await w.__until(() => setting("Values"));
			out.one = !!setting("Values go in");
			w.__press("Add value");
			const go = setting("Values go in")!.querySelector("select")!;
			out.was = go.value;
			go.value = "rows";
			go.dispatchEvent(new Event("change"));
			w.__press("Save");
			await w.__until(() => at("A5") === "Sum of Qty" && root.querySelector("td[data-ref=A5]")?.textContent?.trim() === "Sum of Qty");
			// Phones slide the window out, so the old one is still there for a moment.
			await w.__until(() => !document.querySelector(".modal"));
			out.rows = ["A4", "B4", "A5", "B5", "A6", "B6", "A10", "B10", "A11", "B11"].map(at);
			await w.__menu(root, "A5", "Change pivot table fields…");
			await w.__until(() => setting("Values go in"));
			out.now = setting("Values go in")!.querySelector("select")!.value;
			setting("Rows")!.querySelector<HTMLElement>(".extra-setting-button")!.click();
			w.__press("Save");
			await w.__until(() => at("A4") === "Sum of Qty");
			out.none = ["A3", "A4", "B4", "A5", "B5", "A6"].map(at);
			out.gone = await w.__until(() => !document.querySelector(".modal"));
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r.gone).toBe(true);
		expect([r.one, r.was, r.now]).toEqual([false, "cols", "rows"]);
		expect(r.rows).toEqual(["Apple", null, "Sum of Qty", 4, "Count of Qty", 2, "Total Sum of Qty", 10, "Total Count of Qty", 4]);
		expect(r.none).toEqual(["Values", "Sum of Qty", 10, "Count of Qty", 4, null]);
	});

	it("changes the fields of a pivot table with a slicer, which goes on filtering it", async function () {
		const data = readFileSync("tests/fixtures/pivot-slicer.xlsx").toString("base64");
		const r = await browser.executeObsidian(async (_, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Sliced fields.xlsx", data, "Pie Charts");
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === "Pie Charts").cells.get(ref)?.value ?? null;
			const buttons = () => [...root.querySelectorAll<HTMLButtonElement>("[data-slicer-cache=Slicer_Team] .ingot-slicer-item")];
			const pressed = () => buttons().filter((b) => b.getAttribute("aria-pressed") === "true").map((b) => b.getAttribute("aria-label"));
			await w.__until(() => buttons().length);
			await w.__menu(root, "A4", "Change pivot table fields…");
			await w.__until(() => document.querySelector(".modal .setting-item"));
			w.__press("Add value");
			w.__press("Save");
			out.changed = !!await w.__until(() => at("C4") !== null);
			await w.__until(() => !document.querySelector(".modal"));
			out.kept = pressed();
			out.before = at("B4");
			// Its slicer filters the table as it is now.
			buttons().find((b) => b.getAttribute("aria-label") === "ETV")!.click();
			out.after = await w.__until(() => at("B4") !== out.before && at("B4"));
			out.value = at("C4") !== null;
			await w.__until(() => pressed().includes("ETV"));
			out.now = pressed();
			return out;
		}, data);
		expect(r).toEqual({ changed: true, kept: ["Opp"], before: 2, after: 6, value: true, now: ["ETV"] });
	});

	it("puts groups made in Excel in a pivot table's rows from its fields window", async function () {
		const made = await pickedGroups(parseXml, serialize);
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Groups.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			await w.__menu(root, "A4", "Change pivot table fields…");
			const rows = () => Array.from(document.querySelectorAll<HTMLElement>(".modal .setting-item")).find((s) => s.querySelector(".setting-item-name")?.textContent === "Rows")?.querySelector("select");
			const pick = await w.__until(rows), option = Array.from<HTMLOptionElement>(pick.options).find((o) => o.text === "Region (group)");
			out.listed = !!option;
			pick.value = option?.value;
			pick.dispatchEvent(new Event("change"));
			w.__press("Save");
			await w.__until(() => at("A4") === "Coast");
			await w.__until(() => !document.querySelector(".modal"));
			out.cells = ["A4", "B4", "A5", "B5", "A6", "B6"].map(at);
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r).toEqual({ listed: true, cells: ["Coast", 16, "North", 15, "Grand Total", 31] });
	});

	it("groups a pivot table's numbers by range from its fields window", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Ranges.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			const setting = (name: string) => Array.from(document.querySelectorAll<HTMLElement>(".modal .setting-item")).find((s) => s.querySelector(".setting-item-name")?.textContent === name);
			const boxes = () => Array.from(setting("Grouped by")?.querySelectorAll<HTMLInputElement>("input") ?? []);
			const type = (i: number, v: string) => { const el = boxes()[i]!; el.value = v; el.dispatchEvent(new Event("input")); };
			await w.__menu(root, "A4", "Change pivot table fields…");
			const pick = await w.__until(() => setting("Rows")?.querySelector("select"));
			out.text = boxes().length;
			pick.value = Array.from<HTMLOptionElement>(pick.options).find((o) => o.text === "Qty")!.value;
			pick.dispatchEvent(new Event("change"));
			// Each box is on the window, wide enough to type in.
			const modal = document.querySelector(".modal")!.getBoundingClientRect();
			out.fit = boxes().map((b) => { const x = b.getBoundingClientRect(); return x.left >= modal.left && x.right <= modal.right + 1 && x.width >= 40; });
			type(0, "0");
			w.__press("Save");
			out.why = document.querySelector(".modal .ingot-sheet-error")?.textContent;
			// Obsidian takes no second click on a button until its first is done.
			await w.__ingotSettle(100);
			type(0, "2");
			w.__press("Save");
			await w.__until(() => at("A4") === "1-2");
			await w.__until(() => !document.querySelector(".modal"));
			out.cells = ["A4", "B4", "A5", "B5", "A6", "B6"].map(at);
			await w.__menu(root, "A4", "Change pivot table fields…");
			await w.__until(() => boxes().length);
			out.now = boxes().map((b) => b.value);
			type(1, "0");
			w.__press("Save");
			await w.__until(() => at("A4") === "0-1");
			await w.__until(() => !document.querySelector(".modal"));
			out.from = ["A4", "B4", "A5", "B5", "A6", "B6"].map(at);
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r).toEqual({ text: 0, fit: [true, true, true], why: "Group Qty by a number above 0.", cells: ["1-2", 3, "3-4", 7, "Grand Total", 10], now: ["2", "", ""], from: ["0-1", 1, "2-4", 9, "Grand Total", 10] });
	});

	it("groups a pivot table's dates by several days from its fields window", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Weeks.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			const setting = (name: string) => Array.from(document.querySelectorAll<HTMLElement>(".modal .setting-item")).find((s) => s.querySelector(".setting-item-name")?.textContent === name);
			const boxes = () => Array.from(setting("When grouped")?.querySelectorAll<HTMLInputElement>("input") ?? []);
			const type = (i: number, v: string) => { const el = boxes()[i]!; el.value = v; el.dispatchEvent(new Event("input")); };
			const choose = async (text: string) => { const pick = await w.__until(() => setting("Rows")?.querySelector("select")); pick.value = Array.from<HTMLOptionElement>(pick.options).find((o) => o.text === text)!.value; pick.dispatchEvent(new Event("change")); };
			await w.__menu(root, "A4", "Change pivot table fields…");
			await choose("When (months)");
			out.months = boxes().length;
			await choose("When (days)");
			const modal = document.querySelector(".modal")!.getBoundingClientRect();
			out.fit = boxes().map((b) => { const x = b.getBoundingClientRect(); return x.left >= modal.left && x.right <= modal.right + 1 && x.width >= 40; });
			type(0, "30");
			type(1, "2024-01-01");
			w.__press("Save");
			await w.__until(() => at("A4") === "1/1/2024 - 1/30/2024");
			await w.__until(() => !document.querySelector(".modal"));
			out.cells = ["A4", "B4", "A5", "B5", "A6", "B6"].map(at);
			await w.__menu(root, "A4", "Change pivot table fields…");
			await w.__until(() => boxes().length);
			out.now = boxes().map((b) => b.value);
			await choose("When (months)");
			w.__press("Save");
			await w.__until(() => at("A4") === "Jan");
			await w.__until(() => !document.querySelector(".modal"));
			out.back = ["A4", "B4", "A5", "B5", "A6", "B6"].map(at);
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r).toEqual({ months: 2, fit: [true, true, true], cells: ["1/1/2024 - 1/30/2024", 1, "3/1/2024 - 3/30/2024", 5, "5/30/2024 - 6/6/2024", 4], now: ["30", "2024-01-01", ""], back: ["Jan", 1, "Mar", 5, "Jun", 4] });
	});

	it("makes a calculated item from a pivot table's fields window, and takes it out again", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Mixed fruit.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			const cells = () => ["A4", "B4", "A5", "B5", "A6", "B6", "A7", "B7"].map(at);
			const item = () => Array.from(document.querySelectorAll<HTMLElement>(".modal .setting-item")).find((s) => s.querySelector(".setting-item-name")?.textContent === "Calculated items");
			const boxes = () => Array.from(item()?.querySelectorAll<HTMLInputElement>("input") ?? []);
			const type = (i: number, v: string) => { const el = boxes()[i]!; el.value = v; el.dispatchEvent(new Event("input")); };
			await w.__menu(root, "A4", "Change pivot table fields…");
			await w.__until(() => document.querySelector(".modal"));
			w.__press("Add calculated item");
			await w.__until(() => boxes().length === 2);
			const modal = document.querySelector(".modal")!.getBoundingClientRect();
			out.fit = boxes().map((b) => { const x = b.getBoundingClientRect(); return x.left >= modal.left && x.right <= modal.right + 1 && x.width >= 40; });
			type(0, "Both");
			w.__press("Save");
			out.why = document.querySelector(".modal .ingot-sheet-error")?.textContent;
			type(1, "=Apple+Pear*10");
			// Obsidian passes over a second press in the same instant.
			await w.__ingotSettle(200);
			w.__press("Save");
			await w.__until(() => at("A6") === "Both");
			await w.__until(() => !document.querySelector(".modal"));
			out.made = cells();
			await w.__menu(root, "A4", "Change pivot table fields…");
			await w.__until(() => boxes().length === 2);
			out.now = boxes().map((b) => b.value);
			item()!.querySelector<HTMLElement>("button, .clickable-icon")!.click();
			await w.__until(() => !item());
			w.__press("Save");
			await w.__until(() => at("A6") === "Grand Total");
			out.back = cells();
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r).toEqual({ fit: [true, true], why: "Fill in Both's formula, like =East+West with Fruit's own items.", made: ["Apple", 4, "Pear", 6, "Both", 64, "Grand Total", 74], now: ["Both", "Apple+Pear*10"], back: ["Apple", 4, "Pear", 6, "Grand Total", 10, null, null] });
	});

	it("groups a pivot table's items beside a slicer on them, which goes on filtering it", async function () {
		const made = await datedPivot(), book = await insertPivotSlicers(made.bytes, made.sheet, 4, 1, [1], parseXml, serialize);
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any;
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Sliced groups.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			const cells = () => ["A4", "B4", "A5", "B5", "A6", "B6"].map(at), boxes = () => Array.from(document.querySelectorAll<HTMLInputElement>(".modal .ingot-pick-items input"));
			const buttons = () => Array.from(root.querySelectorAll<HTMLElement>(".ingot-chart:not(.ingot-chart-pane) .ingot-slicer-item"));
			await w.__until(() => buttons().length);
			await w.__menu(root, "A4", "Group pivot items…");
			await w.__until(() => boxes().length);
			boxes()[1]!.click();
			w.__press("Save");
			await w.__until(() => at("A4") === "Group1" && !document.querySelector(".modal"));
			await w.__ingotSettle(300);
			const names = buttons().map((b) => b.getAttribute("aria-label")), grouped = cells();
			buttons().find((b) => b.getAttribute("aria-label") === "Pear")!.click();
			await w.__until(() => at("A5") === "Pear");
			return { names, grouped, picked: cells() };
		}, b64(book), made.sheet);
		expect(r).toEqual({ names: ["Apple", "Pear"], grouped: ["Group1", 10, "Apple", 4, "Pear", 6], picked: ["Group1", 6, "Pear", 6, "Grand Total", 6] });
	});

	it("groups a pivot table's items picked by hand, renames the group and ungroups it", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Picked.xlsx", data, sheet);
			const at = (ref: string) => view.workbook.sheets.find((s: any) => s.name === sheet).cells.get(ref)?.value ?? null;
			const boxes = () => Array.from(document.querySelectorAll<HTMLInputElement>(".modal .ingot-pick-items input")), name = () => document.querySelector<HTMLInputElement>(".modal input[aria-label='Group name']")!;
			const cells = () => ["A4", "B4", "A5", "B5", "A6", "B6", "A7", "B7"].map(at);
			await w.__menu(root, "A4", "Group pivot items…");
			await w.__until(() => boxes().length);
			out.open = [name().value, ...boxes().map((b) => `${b.parentElement!.textContent} ${b.checked}`)];
			const modal = document.querySelector(".modal")!.getBoundingClientRect(), list = document.querySelector(".modal .ingot-pick-items")!.getBoundingClientRect();
			out.fit = list.left >= modal.left && list.right <= modal.right + 1;
			boxes()[1]!.click();
			w.__press("Save");
			await w.__until(() => at("A4") === "Group1" && root.querySelector("td[data-ref=A4]")?.textContent?.includes("Group1"));
			await w.__until(() => !document.querySelector(".modal"));
			out.one = cells();
			await w.__menu(root, "A4", "Group pivot items…");
			await w.__until(() => boxes().length);
			out.again = [name().value, ...boxes().map((b) => b.checked)];
			name().value = "Fruit bowl";
			name().dispatchEvent(new Event("input"));
			w.__press("Save");
			await w.__until(() => at("A4") === "Fruit bowl" && root.querySelector("td[data-ref=A4]")?.textContent?.includes("Fruit bowl"));
			await w.__until(() => !document.querySelector(".modal"));
			out.renamed = at("A4");
			await w.__menu(root, "A4", "Group pivot items…");
			await w.__until(() => boxes().length);
			w.__press("Ungroup");
			await w.__until(() => at("A4") === "Apple");
			await w.__until(() => !document.querySelector(".modal"));
			out.none = cells();
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r).toEqual({ open: ["Group1", "Apple true", "Pear false"], fit: true, one: ["Group1", 10, "Apple", 4, "Pear", 6, "Grand Total", 10], again: ["Group1", true, true], renamed: "Fruit bowl", none: ["Apple", 4, "Pear", 6, "Grand Total", 10, null, null] });
	});

	it("edits a shape's text and colours from its menu or its pencil, and undo puts them back", async function () {
		const book = await insertShape(await smallBook({ S: DATA }), "S", { row: 3, col: 2 }, { kind: "rect", text: "Before", fill: "#4472c4", outline: "#2f528f" }, parseXml, serialize);
		const r = await browser.executeObsidian(async ({ app, plugins }, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open("Edit.xlsx", data, "S");
			await w.__until(() => view.pictures.length && view.chartsShown.length);
			const svg = () => (view.pictures.length ? new TextDecoder().decode(view.pictures[0].data) : "");
			await w.__object(view, "Edit shape…");
			const area = await w.__until(() => document.querySelector<HTMLTextAreaElement>(".modal .ingot-shape-form textarea"));
			out.text = area.value;
			area.value = "After";
			area.dispatchEvent(new Event("input"));
			const fill = document.querySelector<HTMLInputElement>(".modal .ingot-shape-fill input[type=color]")!;
			out.fill = fill.value;
			fill.value = "#ffff00";
			fill.dispatchEvent(new Event("input"));
			fill.dispatchEvent(new Event("change"));
			w.__press("Save");
			out.changed = await w.__until(() => svg().includes("After") && svg().includes("#ffff00") && !document.querySelector(".modal"));
			await (plugins as any).ingot.editor.idle();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			// Still picked, its pencil opens the same window, showing what's there now.
			(await w.__until(() => root.querySelector<HTMLElement>(".ingot-object-edit"))).click();
			out.again = (await w.__until(() => document.querySelector<HTMLTextAreaElement>(".modal .ingot-shape-form textarea"))).value;
			w.__press("Cancel");
			// A phone's window slides away.
			await w.__until(() => !document.querySelector(".modal"));
			root.querySelector<HTMLElement>(".ingot-grid-wrap")!.dispatchEvent(new KeyboardEvent("keydown", { key: "z", bubbles: true, ...w.__ingotMod }));
			out.undone = await w.__until(() => svg().includes("Before") && svg().includes("#4472c4"));
			return out;
		}, b64(book));
		expect([r.text, r.fill, r.changed, r.again, r.undone]).toEqual(["Before", "#4472c4", true, "After", true]);
		expect(await (await zipOf(r.saved)).file("xl/drawings/drawing1.xml")!.async("string")).toMatch(/val="FFFF00".*<a:t>After<\/a:t>/);
	});

	it("doesn't edit a shape on a protected sheet", async function () {
		const book = await insertShape(await smallBook({ S: `${DATA}<sheetProtection sheet="1" objects="1" scenarios="1"/>` }), "S", { row: 3, col: 2 }, { kind: "rect", text: "Kept", fill: "#4472c4", outline: null }, parseXml, serialize);
		const r = await browser.executeObsidian(async (_, data) => {
			const w = window as any;
			const { view }: { view: any } = await w.__open("Kept.xlsx", data, "S");
			await w.__until(() => view.chartsShown.length);
			document.querySelectorAll(".notice").forEach((n) => n.remove());
			await w.__object(view, "Edit shape…");
			return { notice: await w.__until(() => document.querySelector(".notice")?.textContent), modal: !!document.querySelector(".modal") };
		}, b64(book));
		expect(r.notice).toMatch(/protected.*change shapes/i);
		expect(r.modal).toBe(false);
	});

	it("changes a slicer's caption, columns, button height and style", async function () {
		const r = await browser.executeObsidian(async ({ app, plugins }, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { file, view, root }: { file: any; view: any; root: HTMLElement } = await w.__open("Look.xlsx", data, "S");
			const lefts = () => new Set(Array.from(root.querySelectorAll<HTMLElement>(".ingot-picture:not(.ingot-chart-pane) .ingot-slicer-item")).map((b) => b.style.getPropertyValue("--ingot-x"))).size;
			await w.__until(() => lefts() === 2);
			await w.__object(view, "Slicer settings…");
			const set = (cls: string, v: string, type = "input") => {
				const el = document.querySelector<HTMLInputElement>(`.modal .ingot-slicer-${cls}`)!, was = el.value;
				el.value = v;
				el.dispatchEvent(new Event(type));
				return was;
			};
			await w.__until(() => document.querySelector(".modal .ingot-slicer-caption"));
			out.was = [set("caption", "Pick one"), set("columns", "0"), set("height", "22"), set("style", "SlicerStyleDark2", "change")];
			w.__press("Save");
			out.refused = await w.__until(() => document.querySelector(".modal .ingot-chart-error")?.textContent);
			set("columns", "1");
			w.__press("Save");
			out.changed = await w.__until(() => lefts() === 1 && !document.querySelector(".modal"));
			out.name = view.pictures[0].name;
			await (plugins as any).ingot.editor.idle();
			out.saved = Array.from(new Uint8Array(await app.vault.readBinary(file)));
			return out;
		}, b64(await tableSlicerBook()));
		expect(r.was).toEqual(["Fruit", "2", "19", "SlicerStyleLight1"]);
		expect(r.refused).toMatch(/1 to 100/);
		expect([r.changed, r.name]).toEqual([true, "Pick one"]);
		expect(await (await zipOf(r.saved)).file("xl/slicers/slicer1.xml")!.async("string")).toMatch(/caption="Pick one" columnCount="1" rowHeight="279400" style="SlicerStyleDark2"/);
	});

	it("inserts a timeline of days, scrolls it, and picks a day, then a span by dragging", async function () {
		const made = await datedPivot();
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Days.xlsx", data, sheet);
			const total = () => { const c = view.workbook.sheets.find((s: any) => s.name === sheet).cells; return [4, 5, 6, 7].map((n) => (c.get(`A${n}`)?.text === "Grand Total" ? c.get(`B${n}`)?.value : undefined)).find((v) => v !== undefined); };
			await w.__menu(root, "A4", "Insert timeline…");
			const show = await w.__until(() => document.querySelector<HTMLSelectElement>(".modal .ingot-timeline-form select[aria-label=Show]"));
			show.value = "3";
			show.dispatchEvent(new Event("change"));
			w.__press("Insert");
			const el = () => root.querySelector<HTMLElement>(".ingot-picture:not(.ingot-chart-pane)")!;
			const days = () => Array.from(el()?.querySelectorAll<HTMLElement>(".ingot-slicer-item") ?? []), label = () => days()[0]?.getAttribute("aria-label");
			await w.__until(() => days().length);
			out.first = [days().length, label()];
			const [earlier, later] = Array.from(el().querySelectorAll<HTMLElement>(".ingot-strip-bar button")), slider = el().querySelector<HTMLInputElement>(".ingot-strip-bar input")!;
			later!.click();
			out.later = label();
			earlier!.click();
			slider.value = "69";
			slider.dispatchEvent(new Event("input"));
			out.slid = [days().length, label()];
			days()[0]!.click();
			await w.__until(() => total() === 2);
			// Picked and drawn again, it's still scrolled there.
			await w.__until(() => days()[1]?.getAttribute("aria-pressed") === "false");
			out.day = [total(), label()];
			const a = days()[0]!.getBoundingClientRect(), z = days()[10]!.getBoundingClientRect();
			out.wide = Math.round(a.width);
			w.__fire(days()[0]!, "pointerdown", a.left + 5, a.top + 5);
			w.__fire(days()[0]!, "pointerup", z.left + 5, z.top + 5);
			await w.__until(() => total() === 5);
			out.span = total();
			// Let go past the last day in view, it takes them all to there.
			await w.__until(() => days()[13]?.getAttribute("aria-pressed") === "false");
			const from = days()[1]!.getBoundingClientRect(), last = days()[13]!.getBoundingClientRect();
			w.__fire(days()[1]!, "pointerdown", from.left + 5, from.top + 5);
			w.__fire(days()[1]!, "pointerup", last.right + 30, last.top + 5);
			await w.__until(() => days()[0]?.getAttribute("aria-pressed") === "false");
			out.past = days().map((d) => (d.getAttribute("aria-pressed") === "true" ? 1 : 0)).join("");
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r.first).toEqual([14, "15 Jan 2024"]);
		expect(r.later).toBe("29 Jan 2024");
		expect(r.slid).toEqual([14, "10 Mar 2024"]);
		expect(r.day).toEqual([2, "10 Mar 2024"]);
		expect(r.past).toBe("01111111111111");
		// No wider than drawn, or they'd overlap and a drag would end a day early.
		expect(r.wide).toBe(28);
		expect(r.span).toBe(5);
	});

	it("scrolls a timeline's copy in the frozen rows with it while its slider is dragged", async function () {
		const made = await datedPivot();
		const zip = await JSZip.loadAsync(await insertTimeline(made.bytes, made.sheet, 4, 1, 0, 3, parseXml, serialize));
		const part = Object.keys(zip.files).filter((n) => /worksheets\/sheet\d+\.xml$/.test(n)).sort().pop()!;
		const xml = await zip.file(part)!.async("string"), pane = `<sheetViews><sheetView workbookViewId="0"><pane ySplit="5" topLeftCell="A6" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`;
		zip.file(part, /<sheetViews>/.test(xml) ? xml.replace(/<sheetViews>.*?<\/sheetViews>/s, pane) : xml.replace(/<sheetFormatPr|<cols>|<sheetData/, (m) => pane + m));
		const r = await browser.executeObsidian(async (_, data, sheet) => {
			const w = window as any;
			const { root }: { root: HTMLElement } = await w.__open("Pinned.xlsx", data, sheet);
			const own = () => root.querySelector<HTMLElement>(".ingot-picture:not(.ingot-chart-pane)")!, copy = () => root.querySelector<HTMLElement>(".ingot-picture.ingot-chart-pane");
			await w.__until(() => copy()?.querySelector("input") && own().querySelector("input"));
			const src = (el: HTMLElement) => el.querySelector("img")!.src, before = src(copy()!), slider = own().querySelector<HTMLInputElement>("input")!;
			slider.value = "20";
			slider.dispatchEvent(new Event("input"));
			const out: Record<string, unknown> = { moved: src(copy()!) !== before, same: src(copy()!) === src(own()), bar: copy()!.querySelector("input")!.value };
			// The copy covers the timeline, so its own arrows, slider and days are the ones pressed.
			const first = () => own().querySelector(".ingot-slicer-item")!.getAttribute("aria-label");
			// Clear, so the days drawn under them show.
			out.clear = [own(), copy()!].map((el) => { const c = getComputedStyle(el.querySelector(".ingot-slicer-item")!); return [c.backgroundColor, c.boxShadow, c.borderTopLeftRadius, c.paddingLeft].join(" "); });
			copy()!.querySelector<HTMLElement>(".ingot-strip-bar button")!.click();
			out.arrow = own().querySelector("input")!.value;
			const drag = copy()!.querySelector("input")!;
			drag.value = "55";
			drag.dispatchEvent(new Event("input", { bubbles: true }));
			drag.dispatchEvent(new Event("change", { bubbles: true }));
			out.slid = [own().querySelector("input")!.value, copy()!.querySelector("input")!.value, src(copy()!) === src(own()), first()];
			copy()!.querySelector<HTMLElement>(".ingot-slicer-item")!.click();
			await w.__until(() => own().querySelectorAll(".ingot-slicer-item")[1]?.getAttribute("aria-pressed") === "false");
			out.picked = Array.from(own().querySelectorAll(".ingot-slicer-item")).filter((d) => d.getAttribute("aria-pressed") === "true").length;
			return out;
		}, b64(await zip.generateAsync({ type: "uint8array" })), made.sheet);
		expect(r).toEqual({ moved: true, same: true, bar: "20", arrow: "6", clear: Array(2).fill("rgba(0, 0, 0, 0) none 0px 0px"), slid: ["55", "55", true, "25 Feb 2024"], picked: 1 });
	});

	it("drags a timeline, a shape and a column's edge on a phone or tablet without swiping the sidebar open", async function () {
		const made = await datedPivot();
		const book = await insertShape(await insertTimeline(made.bytes, made.sheet, 4, 1, 0, 3, parseXml, serialize), made.sheet, { row: 10, col: 0 }, { kind: "rect", text: "Hi", fill: "#4472c4", outline: "#2f528f" }, parseXml, serialize);
		const r = await browser.executeObsidian(async ({ app, obsidian }, data, sheet) => {
			if (!obsidian.Platform.isMobile) return null;
			const w = window as any, wait = (ms: number) => new Promise((done) => window.setTimeout(done, ms));
			const { root }: { root: HTMLElement } = await w.__open("Swipes.xlsx", data, sheet);
			const left = (app.workspace as any).leftSplit;
			left.collapse();
			await wait(600);
			await w.__until(() => root.querySelector(".ingot-strip-bar input") && root.querySelector(".ingot-shape, .ingot-chart.is-movable:not(.ingot-picture)"));
			// A quick swipe to the right, as Obsidian listens for it: does its sidebar come out?
			const opens = async (el: Element) => {
				el.scrollIntoView({ block: "nearest", inline: "nearest" });
				root.querySelectorAll<HTMLElement>("*").forEach((x) => { if (x.scrollLeft) x.scrollLeft = 0; });
				const b = el.getBoundingClientRect(), x = Math.min(b.left + b.width / 2, window.innerWidth - 90), y = b.top + b.height / 2;
				const send = (type: string, dx: number) => {
					const t = new Touch({ identifier: 7, target: el, clientX: x + dx, clientY: y });
					el.dispatchEvent(new TouchEvent(type, { bubbles: true, cancelable: true, touches: type === "touchend" ? [] : [t], changedTouches: [t] }));
				};
				send("touchstart", 0);
				for (const dx of [15, 40, 80]) { await wait(16); send("touchmove", dx); }
				send("touchend", 80);
				await wait(600);
				const open = !left.collapsed;
				left.collapse();
				await wait(500);
				return open;
			};
			const shape = Array.from(root.querySelectorAll<HTMLElement>(".ingot-chart.is-movable")).find((el) => !el.querySelector(".ingot-strip-bar"))!;
			const cell = root.querySelector('td[data-ref="A2"]') ?? root.querySelectorAll("tbody td")[2]!;
			const out: Record<string, boolean> = { cell: await opens(cell), slider: await opens(root.querySelector(".ingot-strip-bar input")!), day: await opens(root.querySelector(".ingot-slicer-item")!), edge: await opens(root.querySelector(".ingot-col-grip")!), shape: await opens(shape) };
			const b = shape.getBoundingClientRect(), at = { bubbles: true, pointerId: 1, pointerType: "touch", clientX: b.left + 20, clientY: b.top + 20 };
			shape.dispatchEvent(new PointerEvent("pointerdown", at));
			shape.dispatchEvent(new PointerEvent("pointerup", at));
			out.picked = shape.hasClass("is-picked");
			out.pickedShape = await opens(shape);
			return out;
		}, b64(book), made.sheet);
		// Over a cell or a shape not picked yet, a swipe is still Obsidian's.
		if (r) expect(r).toEqual({ cell: true, slider: false, day: false, edge: false, shape: true, picked: true, pickedShape: false });
	});

	it("picks, moves and resizes a shape by its copy in the frozen rows, and drops it past them on the rows showing", async function () {
		const rows = rowsXml(Object.fromEntries(Array.from({ length: 80 }, (_, i) => [i + 1, { A: i + 1 }])));
		const zip = await JSZip.loadAsync(await insertShape(await smallBook({ S: rows }), "S", { row: 1, col: 1 }, { kind: "rect", text: "Hi", fill: "#4472c4", outline: "#2f528f" }, parseXml, serialize));
		const part = Object.keys(zip.files).find((n) => /worksheets\/sheet\d+\.xml$/.test(n))!, xml = await zip.file(part)!.async("string");
		const pane = `<sheetViews><sheetView workbookViewId="0"><pane ySplit="8" topLeftCell="A9" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>`;
		zip.file(part, /<sheetViews>/.test(xml) ? xml.replace(/<sheetViews>.*?<\/sheetViews>/s, pane) : xml.replace(/<sheetFormatPr|<cols>|<sheetData/, (m) => pane + m));
		const r = await browser.executeObsidian(async (_, data) => {
			const w = window as any, out: Record<string, unknown> = {};
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Held.xlsx", data, "S");
			const grid = root.querySelector<HTMLElement>(".ingot-grid-wrap")!;
			const own = () => root.querySelector<HTMLElement>(".ingot-chart.ingot-picture")!, copy = () => root.querySelector<HTMLElement>(".ingot-chart-pane.is-frozen-row")!;
			await w.__until(() => copy()?.querySelector("img")?.complete);
			const rowH = root.querySelector<HTMLElement>("tbody tr[data-row='20'], tr[data-row='20']")!.offsetHeight, scrolled = rowH * 10;
			grid.scrollTop = scrolled;
			await w.__until(() => Math.abs(grid.scrollTop - scrolled) < 2);
			await w.__ingotSettle(300);
			const drag = async (el: HTMLElement, x: number, y: number, dy: number) => {
				w.__fire(el, "pointerdown", x, y);
				w.__fire(el, "pointermove", x, y + dy / 2);
				w.__fire(el, "pointermove", x, y + dy);
				out.under = Math.abs(own().getBoundingClientRect().top - at.top - (el === copy() ? dy : 0)) < 3;
				w.__fire(el, "pointerup", x, y + dy);
			};
			let at = copy().getBoundingClientRect();
			/** How far to drag it to sit 3 pixels into a row. */
			const down = (row: number) => root.querySelector<HTMLElement>(`tr[data-row="${row}"] td`)!.getBoundingClientRect().top + 3 - at.top;
			// What's under the pointer there is the copy, not the cell beneath.
			out.hit = copy().contains(document.elementFromPoint(at.left + 12, at.top + 12));
			await drag(copy(), at.left + 12, at.top + 12, down(2));
			await w.__until(() => view.pictures[0]?.from.row === 2);
			out.within = [view.pictures[0].from.row, out.under];
			await w.__until(() => copy()?.hasClass("is-picked") && copy().querySelectorAll(".ingot-object-handle").length === 8);
			out.framed = [copy().hasClass("is-picked"), Math.abs(grid.scrollTop - scrolled) < 2];
			const tall = view.pictures[0].height, handle = copy().querySelector<HTMLElement>(".ingot-object-handle.is-n")!;
			at = copy().getBoundingClientRect();
			w.__fire(handle, "pointerdown", at.left + 20, at.top);
			w.__fire(handle, "pointermove", at.left + 20, at.top - 10);
			w.__fire(handle, "pointerup", at.left + 20, at.top - 10);
			await w.__until(() => view.pictures[0]?.height !== tall);
			out.taller = Math.round(view.pictures[0].height - tall);
			await w.__until(() => copy()?.hasClass("is-picked"));
			at = copy().getBoundingClientRect();
			const far = down(22);
			await drag(copy(), at.left + 12, at.top + 12, far);
			await w.__until(() => view.pictures[0]?.from.row > 9);
			out.past = [view.pictures[0].from.row, out.under];
			await w.__until(() => !copy() && own()?.hasClass("is-picked"));
			out.free = [!copy(), Math.abs(own().getBoundingClientRect().top - at.top - far) < 3];
			return out;
		}, b64(await zip.generateAsync({ type: "uint8array" })));
		expect(r).toEqual({ hit: true, under: true, within: [2, true], framed: [true, true], taller: 10, past: [22, true], free: [true, true] });
	});

	it("drops a shape dragged down many rows on the row it was dropped on", async function () {
		const rows = rowsXml(Object.fromEntries(Array.from({ length: 40 }, (_, i) => [i + 1, { A: i + 1 }])));
		const book = await insertShape(await smallBook({ S: rows }), "S", { row: 2, col: 2 }, { kind: "rect", text: "Hi", fill: "#4472c4", outline: "#2f528f" }, parseXml, serialize);
		const r = await browser.executeObsidian(async (_, data) => {
			const w = window as any;
			const { view, root }: { view: any; root: HTMLElement } = await w.__open("Far.xlsx", data, "S");
			const pic = () => root.querySelector<HTMLElement>(".ingot-chart.ingot-picture")!;
			await w.__until(() => pic()?.querySelector("img")?.complete);
			const cell = root.querySelector<HTMLElement>("td[data-ref=B22]")!.getBoundingClientRect(), at = pic().getBoundingClientRect();
			const x = at.left + 12, y = at.top + 12, dy = cell.top + 5 - at.top;
			w.__fire(pic(), "pointerdown", x, y);
			w.__fire(pic(), "pointermove", x, y + dy / 2);
			w.__fire(pic(), "pointermove", x, y + dy);
			w.__fire(pic(), "pointerup", x, y + dy);
			await w.__until(() => view.pictures[0]?.from.row > 2);
			await w.__until(() => pic()?.hasClass("is-picked"));
			return [view.pictures[0].from.col, view.pictures[0].from.row, Math.abs(pic().getBoundingClientRect().top - at.top - dy) < 2];
		}, b64(book));
		expect(r).toEqual([2, 22, true]);
	});
});
