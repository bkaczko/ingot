// Text boxes, shapes, lines and timelines made in a real Obsidian from the cell menu, then moved, resized and deleted.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { createPivot } from "../../../src/pivot-create";
import { NS, rowsXml, smallBook } from "../../small-book";

const parseXml = (xml: string) => new DOMParser().parseFromString(xml, "text/xml") as unknown as Document;
const serialize = (d: Document) => new XMLSerializer().serializeToString(d as never);
const b64 = (b: Uint8Array) => Buffer.from(b).toString("base64");
const zipOf = (bytes: unknown) => JSZip.loadAsync(new Uint8Array(bytes as number[]));
const DATA = rowsXml({ 1: { A: "Item", B: "Jan" }, 2: { A: "Rent", B: 5 } });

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
		const styles = `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs></styleSheet>`;
		const rows = rowsXml({ 1: { A: "When", B: "Fruit", C: "Qty" }, 2: { A: 45306, B: "Apple", C: 1 }, 3: { A: 45361, B: "Pear", C: 2 }, 4: { A: 45371, B: "Apple", C: 3 }, 5: { A: 45448, B: "Pear", C: 4 } });
		const book = await smallBook({ S: rows.replace(/<c r="A([2-9])"/g, `<c r="A$1" s="1"`) }, { wbRels: [["rId70", "styles", "styles.xml"]], parts: { "xl/styles.xml": styles }, types: `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` });
		const made = await createPivot(book, { sheet: "S", rect: { r1: 1, c1: 1, r2: 5, c2: 3 }, rows: [1], cols: [], values: [{ field: 2, fn: "sum" }] }, parseXml, serialize);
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
});
