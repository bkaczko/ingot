// Print (and save as PDF): the page handed to the system's print window.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";
import { mkdirSync, readFileSync, writeFileSync } from "fs";
import { chartKindsBook } from "../../chart-kinds";
import { NS, rowsXml, smallBook } from "../../small-book";

const b64 = (f: string) => readFileSync(`tests/fixtures/${f}`).toString("base64");

describe("printing", function () {
	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	it("prints the print area, or the selection, as a table with the cells' formats", async function () {
		const r = await browser.executeObsidian(async ({ app }, files) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const bytes = Uint8Array.from(atob(files.report), (ch) => ch.charCodeAt(0));
			const file = await app.vault.createBinary("Report.xlsx", bytes.buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			await until(() => (view.contentEl as HTMLElement).querySelector("td[data-ref=A3]")?.textContent);
			// The frame's print() is caught: what it would print is kept instead.
			const printed: { title: string; html: string; frames: number; css: string }[] = [];
			const desc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow")!;
			Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", {
				configurable: true,
				get(this: HTMLIFrameElement) {
					const win = desc.get!.call(this) as Window | null;
					if (win && this.classList.contains("ingot-print-frame")) {
						win.print = () => printed.push({ title: win.document.title, html: win.document.body.innerHTML, frames: document.querySelectorAll(".ingot-print-frame").length, css: win.document.head.textContent ?? "" });
					}
					return win;
				},
			});
			const grid = () => document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
			try {
				(app as any).commands.executeCommandById("ingot:print-sheet");
				// A3:B4 selected: just those cells.
				grid().querySelector<HTMLElement>("td[data-ref=A3]")!.click();
				for (const key of ["ArrowRight", "ArrowDown"]) grid().dispatchEvent(new KeyboardEvent("keydown", { key, shiftKey: true, bubbles: true }));
				view.printSheet();
				await until(() => printed.length >= 2);
				// A picture prints where it sits on its sheet.
				const pic = await app.vault.createBinary("Picture.xlsx", Uint8Array.from(atob(files.picture), (ch) => ch.charCodeAt(0)).buffer);
				await leaf.openFile(pic);
				await until(() => (leaf.view.contentEl as HTMLElement).querySelector(".ingot-picture img"));
				(leaf.view as any).printSheet();
				await until(() => printed.length >= 3);
			} finally {
				Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", desc);
			}
			return { printed };
		}, { report: b64("print.xlsx"), picture: b64("picture.xlsx") });
		const first = (r.printed as { title: string; html: string; frames: number }[])[0]!;
		expect(first.title).toBe("Report - Report");
		expect(first.frames).toBe(1);
		// The sheet's page setup: A4 landscape, its margins, gridlines, centred, and row 1 repeated on every page.
		expect(first.css).toContain("@page { size: 11.69in 8.27in; margin: 0; }");
		expect(first.html).toContain('<div class="ingot-print-page" style="width: 11.69in; height: 8.25in;"><div class="ingot-print-area" style="inset: 1in 0.5in;">');
		expect(first.html).toContain("has-grid");
		// The table is as wide as its columns, so pictures and charts land on their cells.
		expect(first.html).toMatch(/<table class="ingot-print has-grid" style="width: \d+px;">/);
		expect(first.html).toContain("is-centered");
		// Title row 1 prints where it is on the first page, in the body; on later pages it goes on top.
		expect(/<tbody><tr data-row="1"[^>]*>.*Quarterly report/s.test(first.html)).toBe(true);
		const doc = new (await import("@xmldom/xmldom")).DOMParser().parseFromString(`<body>${first.html}</body>`, "text/html");
		const tds = Array.from(doc.getElementsByTagName("td"));
		const texts = tds.map((td) => td.textContent);
		// The print area A1:E3, without hidden column D; the title merged across A1:C1, then E1.
		expect(texts).toEqual(["Quarterly report", "", "Region", "Q1", "Q2", "Total", "North", "1,234.50", "99.00", "1,333.50"]);
		expect(tds[0]!.getAttribute("colspan")).toBe("3");
		expect(tds[0]!.getAttribute("style")).toContain("font-weight: bold");
		expect(tds[2]!.getAttribute("style")).toContain("background-color: rgb(31, 78, 121)");
		expect(tds[2]!.getAttribute("style")).toContain("--ingot-b-bottom: 2px solid");
		expect(String(tds[7]!.getAttribute("class"))).toContain("ingot-num");
		const cols = Array.from(doc.getElementsByTagName("col")).map((c) => c.getAttribute("style"));
		expect(cols.length).toBe(4);
		const second = (r.printed as { html: string }[])[1]!;
		const sel = new (await import("@xmldom/xmldom")).DOMParser().parseFromString(`<body>${second.html}</body>`, "text/html");
		expect(Array.from(sel.getElementsByTagName("td")).map((td) => td.textContent)).toEqual(["Quarterly report", "North", "1,234.50", "South", "10.00"]);
		const third = (r.printed as { html: string }[])[2]!;
		expect(third.html).toMatch(/class="ingot-print-object" style="left: \d+px; top: \d+px; width: 200px; height: 80px;"><img src="blob:/);
		// The page goes down as far as the picture does.
		expect(third.html).toMatch(/data-row="5"/);
	});
	it("prints each print area range and page break on its own page, with title columns and the headers and footers", async function () {
		const r = await browser.executeObsidian(async ({ app }, data) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			await app.vault.createFolder("Work").catch(() => undefined);
			const file = await app.vault.createBinary("Work/Pages.xlsx", Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			await until(() => (view.contentEl as HTMLElement).querySelector("td[data-ref=A3]")?.textContent);
			const printed: { html: string; css: string }[] = [];
			const desc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow")!;
			Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", {
				configurable: true,
				get(this: HTMLIFrameElement) {
					const win = desc.get!.call(this) as Window | null;
					if (win && this.classList.contains("ingot-print-frame")) {
						win.print = () => {
							// Pictures as data, so the page can be printed again outside Obsidian.
							const body = win.document.body.cloneNode(true) as HTMLElement;
							void Promise.all(Array.from(body.querySelectorAll("img")).map(async (img) => {
								const blob = await (await fetch(img.src)).blob();
								img.src = await new Promise<string>((ok) => {
									const reader = new FileReader();
									reader.onload = () => ok(String(reader.result));
									reader.readAsDataURL(blob);
								});
							})).then(() => printed.push({ html: body.innerHTML, css: win.document.head.textContent ?? "" }));
						};
					}
					return win;
				},
			});
			try {
				view.printSheet();
				await until(() => printed.length >= 1);
			} finally {
				Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", desc);
			}
			return printed[0]!;
		}, b64("print-pages.xlsx"));
		const doc = new (await import("@xmldom/xmldom")).DOMParser().parseFromString(`<body>${r.html}</body>`, "text/html");
		const divs = Array.from(doc.getElementsByTagName("div"));
		const pages = divs.filter((d) => d.getAttribute("class") === "ingot-print-page");
		// A1:D4 broken after row 2 and column B, down then across, column A and row 1 on every page; then A6:B6.
		expect(pages.map((w) => Array.from(w.getElementsByTagName("td")).map((td) => td.textContent).join(","))).toEqual([
			"Title,Q1,North,1",
			"Title,Q1,South,4,East,7",
			"Title,Q2,Q3,North,2,3",
			"Title,Q2,Q3,South,5,6,East,8,9",
			"Title,Q1,Total,12",
		]);
		expect(r.css).toContain(".ingot-print-page { position: relative; overflow: hidden; break-after: page; }");
		// The first page's own header (and no footer); then the sheet's on the rest, numbered, with the footer's picture.
		const band = (page: Element, cls: string) => Array.from(page.getElementsByTagName("div")).filter((d) => d.getAttribute("class") === `ingot-print-hf ${cls}`).map((d) => Array.from(d.getElementsByTagName("div")).map((p) => `${p.getAttribute("class")}:${p.textContent}`).join("|"));
		expect(band(pages[0]!, "is-header")).toEqual(["ingot-print-hf-center:First page"]);
		expect(band(pages[0]!, "is-footer")).toEqual([]);
		expect(band(pages[1]!, "is-header")).toEqual(["ingot-print-hf-left:Pages|ingot-print-hf-center:Sales & costs|ingot-print-hf-right:Page 2 of 5"]);
		expect(band(pages[4]!, "is-footer")).toEqual(["ingot-print-hf-left:|ingot-print-hf-center:Pages.xlsx"]);
		expect(pages[1]!.toString()).toMatch(/class="ingot-print-hf is-header" style="top: 0.3in; left: 0.7in; right: 0.7in;"/);
		const footPic = Array.from(pages[1]!.getElementsByTagName("img")).find((img) => img.getAttribute("class") === "ingot-print-hf-picture");
		expect(footPic?.getAttribute("src")).toMatch(/^data:image\/png;base64,/);
		expect(footPic?.getAttribute("style")).toBe("width: 48px; height: 24px;");
		expect(Array.from(doc.getElementsByTagName("span")).find((d) => d.textContent === "Sales & costs")?.getAttribute("style")).toMatch(/^font-size: 14pt; font-weight: bold;/);
		// Kept to print outside Obsidian too, and check the paper.
		(await import("fs")).writeFileSync(".e2e-output/print-pages.html", `<style>${r.css}</style>${r.html}`);
	});

	it("splits a long sheet, or a wide one, into pages that fit the paper, every row and column once", async function () {
		const r = await browser.executeObsidian(async ({ app }) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const lines = Array.from({ length: 150 }, (_, i) => `Row ${i + 1},${i + 1}`).join("\n");
			const file = await app.vault.create("Long.csv", lines);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const view = leaf.view as any;
			await until(() => (view.contentEl as HTMLElement).querySelector("td[data-ref=A3]")?.textContent);
			const printed: string[] = [];
			const across: string[] = [];
			const desc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow")!;
			Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", {
				configurable: true,
				get(this: HTMLIFrameElement) {
					const win = desc.get!.call(this) as Window | null;
					if (win && this.classList.contains("ingot-print-frame")) {
						win.print = () => {
							// Each page's rows, and whether its cells fit inside its margins.
							const pages = Array.from(win.document.querySelectorAll<HTMLElement>(".ingot-print-page")).map((p) => {
								const area = p.querySelector<HTMLElement>(".ingot-print-area")!, table = p.querySelector<HTMLElement>("table")!;
								const fits = table.getBoundingClientRect().bottom <= area.getBoundingClientRect().bottom + 0.5;
								return `${fits ? "" : "!"}${Array.from(p.querySelectorAll("tr")).map((tr) => tr.getAttribute("data-row")).join(" ")}`;
							});
							(printed.length ? across : printed).push(...pages);
							// Columns too, for the wide sheet.
							if (across.length) across.splice(0, across.length, ...Array.from(win.document.querySelectorAll<HTMLElement>(".ingot-print-page")).map((p) => {
								const area = p.querySelector<HTMLElement>(".ingot-print-area")!, table = p.querySelector<HTMLElement>("table")!;
								const fits = table.getBoundingClientRect().right <= area.getBoundingClientRect().right + 0.5;
								return `${fits ? "" : "!"}${Array.from(p.querySelectorAll("tr:first-child td")).length}`;
							}));
						};
					}
					return win;
				},
			});
			try {
				view.printSheet();
				await until(() => printed.length);
				const wide = await app.vault.create("Wide.csv", [0, 1].map((r) => Array.from({ length: 40 }, (_, c) => `cell ${r}-${c}`).join(",")).join("\n"));
				await leaf.openFile(wide);
				await until(() => (leaf.view.contentEl as HTMLElement).querySelector("td[data-ref=A2]")?.textContent);
				(leaf.view as any).printSheet();
				await until(() => across.length);
			} finally {
				Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", desc);
			}
			return { printed, across };
		});
		expect(r.printed.length).toBeGreaterThan(2);
		expect(r.printed.some((p) => p.startsWith("!"))).toBe(false);
		expect(r.printed.join(" ").split(" ").map(Number)).toEqual(Array.from({ length: 150 }, (_, i) => i + 1));
		// 40 columns at their own width across several pages, as Excel prints them, rather than made tiny on one.
		expect(r.across.length).toBeGreaterThan(2);
		expect(r.across.some((p) => p.startsWith("!"))).toBe(false);
		expect(r.across.map(Number).reduce((a, b) => a + b, 0)).toBe(40);
	});

	it("prints a number too wide for its cell as ####, runs long text over empty cells, and prints a chart sheet", async function () {
		const cells = await smallBook({ Fit: `<cols><col min="1" max="1" width="3" customWidth="1"/><col min="2" max="4" width="10" customWidth="1"/></cols>${rowsXml({
			1: { A: 123456789012, B: 1234.56789012 },
			2: { A: "Long text over empty cells" },
			3: { A: "Long text that has to stop", B: "Next" },
		})}` });
		const kinds = await chartKindsBook(new Uint8Array(readFileSync("tests/fixtures/openpyxl-budget.xlsx")));
		const r = await browser.executeObsidian(async ({ app }, files) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const make = (name: string, data: string) => app.vault.createBinary(name, Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer);
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(await make("Fit.xlsx", files.cells));
			const el = () => leaf.view.contentEl as HTMLElement;
			await until(() => el().querySelector("td[data-ref=B3]")?.textContent);
			interface Out { html: string; css: string; cells: Record<string, { text: string; left: number; right: number; inkRight: number; boxRight: number }>; chart: { w: number; h: number; pageW: number; pageH: number; marks: number } | null }
			const printed: Out[] = [];
			const desc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow")!;
			Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", {
				configurable: true,
				get(this: HTMLIFrameElement) {
					const win = desc.get!.call(this) as Window | null;
					if (win && this.classList.contains("ingot-print-frame")) {
						win.print = () => {
							const doc = win.document, cells: Out["cells"] = {};
							for (const td of Array.from(doc.querySelectorAll<HTMLElement>("td[data-ref]"))) {
								const range = doc.createRange();
								range.selectNodeContents(td);
								const box = td.getBoundingClientRect(), ink = range.getBoundingClientRect();
								cells[td.dataset.ref!] = { text: td.textContent ?? "", left: box.left, right: box.right, inkRight: ink.right, boxRight: (td.querySelector(".ingot-print-spill") ?? td).getBoundingClientRect().right };
							}
							const chart = doc.querySelector(".ingot-print-chart > *")?.getBoundingClientRect(), page = doc.querySelector(".ingot-print-page")!.getBoundingClientRect();
							printed.push({ html: doc.body.innerHTML, css: doc.head.textContent ?? "", cells, chart: chart ? { w: chart.width, h: chart.height, pageW: page.width, pageH: page.height, marks: doc.querySelectorAll(".ingot-print-chart path, .ingot-print-chart rect, .ingot-print-chart img").length } : null });
						};
					}
					return win;
				},
			});
			try {
				(leaf.view as any).printSheet();
				await until(() => printed.length >= 1);
				await leaf.openFile(await make("Kinds.xlsx", files.kinds));
				await until(() => el().querySelectorAll(".ingot-tab").length > 1);
				el().querySelectorAll<HTMLElement>(".ingot-tab")[1]!.click();
				await until(() => el().querySelector(".ingot-chartsheet .ingot-chart svg:not(.svg-icon)"));
				(leaf.view as any).printSheet();
				await until(() => printed.length >= 2);
			} finally {
				Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", desc);
			}
			return printed;
		}, { cells: Buffer.from(cells).toString("base64"), kinds: Buffer.from(kinds).toString("base64") });
		mkdirSync(".e2e-output", { recursive: true });
		(r as { html: string; css: string }[]).forEach((p, i) => writeFileSync(`.e2e-output/print-fit-${i + 1}.html`, `<!doctype html><style>${p.css}</style>${p.html}`));
		expect(r.length).toBe(2);
		const at = r[0]!.cells;
		expect(at.A1!.text).toMatch(/^#+$/);
		expect(at.A1!.inkRight).toBeLessThanOrEqual(at.A1!.right + 0.5);
		// Without a format it loses decimals rather than showing part of the number.
		expect(at.B1!.text).toMatch(/^1234\.5\d*$/);
		expect(at.B1!.inkRight).toBeLessThanOrEqual(at.B1!.right + 0.5);
		// Over the empty B2 and beyond; but A3 stops at B3, which holds something.
		expect(at.A2!.text).toBe("Long text over empty cells");
		expect(at.A2!.inkRight).toBeGreaterThan(at.A2!.right + 40);
		expect(at.A2!.boxRight).toBeGreaterThanOrEqual(at.A2!.inkRight - 0.5);
		expect(at.A3!.boxRight).toBeLessThanOrEqual(at.A3!.right + 0.5);
		const chart = r[1]!.chart!;
		expect(chart.pageW).toBeGreaterThan(chart.pageH);
		expect(chart.w).toBeGreaterThan(chart.pageW * 0.7);
		expect(chart.h).toBeGreaterThan(chart.pageH * 0.6);
		expect(chart.marks).toBeGreaterThan(2);
	});

	it("carries long text on to the next page, and shrinks a cell set to Shrink to fit", async function () {
		const words = Array.from({ length: 30 }, (_, i) => `word${i + 1}`).join(" ");
		const book = async (blanks: string) => {
			const rows = rowsXml({ 1: { A: "top" }, 3: { A: `Start ${words} END` }, 4: { A: "Shrunk to fit its cell", B: "Next" }, 5: { A: 123456789012345 }, 120: { A: "last" } }).replace(/<c r="(A4|A5)"/g, '<c r="$1" s="1"').replace(/(<row r="3">.*?)<\/row>/, `$1${blanks}</row>`);
			return Buffer.from(await smallBook({ Over: rows }, {
			wbRels: [["rId9", "styles", "styles.xml"]],
			parts: { "xl/styles.xml": `<styleSheet ${NS}><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment shrinkToFit="1"/></xf></cellXfs></styleSheet>` },
			types: '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
		})).toString("base64");
		};
		const print = (name: string, data: string) => browser.executeObsidian(async ({ app }, name, data) => {
			const until = async <T>(get: () => T, ms = 10000): Promise<T> => {
				for (let t = 0; t < ms; t += 100) {
					const v = get();
					if (v) return v;
					await (window as any).__ingotSettle(100);
				}
				return get();
			};
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(await app.vault.createBinary(name, Uint8Array.from(atob(data), (ch) => ch.charCodeAt(0)).buffer));
			await until(() => (leaf.view.contentEl as HTMLElement).querySelector("td[data-ref=A5]")?.textContent);
			type Page = { from: string; seen: string; cells: Record<string, { text: string; over: number }> };
			let printed: Page[] | null = null;
			const desc = Object.getOwnPropertyDescriptor(HTMLIFrameElement.prototype, "contentWindow")!;
			Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", {
				configurable: true,
				get(this: HTMLIFrameElement) {
					const win = desc.get!.call(this) as Window | null;
					if (win && this.classList.contains("ingot-print-frame")) win.print = () => {
						const doc = win.document;
						printed = Array.from(doc.querySelectorAll<HTMLElement>(".ingot-print-page")).map((el) => {
							let seen = "";
							// The letters inside the part's box, which is what prints.
							for (const box of Array.from(el.querySelectorAll<HTMLElement>(".ingot-print-spill"))) {
								const edge = box.getBoundingClientRect(), text = box.querySelector("span")!.firstChild!, range = doc.createRange();
								for (let i = 0; i < text.textContent!.length; i++) {
									range.setStart(text, i);
									range.setEnd(text, i + 1);
									const at = range.getBoundingClientRect(), mid = (at.left + at.right) / 2;
									if (mid >= edge.left && mid < edge.right) seen += text.textContent![i];
								}
							}
							const cells: Page["cells"] = {};
							for (const td of Array.from(el.querySelectorAll<HTMLElement>("td[data-ref]"))) {
								const range = doc.createRange();
								range.selectNodeContents(td);
								cells[td.dataset.ref!] = { text: td.textContent ?? "", over: range.getBoundingClientRect().right - td.getBoundingClientRect().right };
							}
							return { from: el.querySelector<HTMLElement>("tr[data-row]")!.dataset.row!, seen, cells };
						});
					};
					return win;
				},
			});
			try {
				(leaf.view as any).printSheet();
				await until(() => printed);
			} finally {
				Object.defineProperty(HTMLIFrameElement.prototype, "contentWindow", desc);
			}
			return printed as Page[] | null;
		}, name, data);
		const pages = await print("Over.xlsx", await book(""));
		// Pages of only empty cells past the last column aren't printed.
		const across = pages!.filter((p) => p.seen).length;
		expect(across).toBeGreaterThan(1);
		expect(pages!.length).toBe(new Set(pages!.map((p) => p.from)).size + across - 1);
		// Every letter once, across the pages.
		expect(pages!.map((p) => p.seen).join("")).toBe(`Start ${words} END`);
		// Over empty cells with a format of their own too.
		const formatted = await print("Formatted.xlsx", await book(Array.from({ length: 24 }, (_, i) => `<c r="${String.fromCharCode(66 + i)}3" s="1"/>`).join("")));
		expect(formatted!.map((p) => p.seen).join("")).toBe(`Start ${words} END`);
		expect(pages![0]!.cells.A4!.text).toBe("Shrunk to fit its cell");
		expect(pages![0]!.cells.A4!.over).toBeLessThanOrEqual(0.5);
		expect(pages![0]!.cells.A5!.text).toBe("123456789012345");
		expect(pages![0]!.cells.A5!.over).toBeLessThanOrEqual(0.5);
	});
});
