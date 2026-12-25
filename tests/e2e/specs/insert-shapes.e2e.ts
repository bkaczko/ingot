// Text boxes, shapes, lines and timelines made in a real Obsidian from the cell menu, then moved, resized, edited and
// deleted; and a slicer's settings.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { insertTimeline } from "../../../src/timeline-insert";
import { createPivot } from "../../../src/pivot-create";
import { insertShape } from "../../../src/shape-insert";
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
			return out;
		}, b64(made.bytes), made.sheet);
		expect(r.first).toEqual([14, "15 Jan 2024"]);
		expect(r.later).toBe("29 Jan 2024");
		expect(r.slid).toEqual([14, "10 Mar 2024"]);
		expect(r.day).toEqual([2, "10 Mar 2024"]);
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
			return { moved: src(copy()!) !== before, same: src(copy()!) === src(own()), bar: copy()!.querySelector("input")!.value };
		}, b64(await zip.generateAsync({ type: "uint8array" })), made.sheet);
		expect(r).toEqual({ moved: true, same: true, bar: "20" });
	});
});
