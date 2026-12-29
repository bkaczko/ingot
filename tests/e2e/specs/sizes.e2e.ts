// The spreadsheet view at desktop window sizes: a small laptop window, a large monitor, and a narrow pane beside a
// note. Nothing should spill out of the view, the header row and sheet tabs stay visible, and a long sheet fills the
// screen with rows. Runs on desktop only; the window size is emulated, so it doesn't depend on the screen.
import { browser, expect } from "@wdio/globals";
import { obsidianPage } from "wdio-obsidian-service";

const device = () => String((browser.requestedCapabilities as Record<string, unknown>)["ingot:device"] ?? "desktop");

async function setSize(width: number, height: number): Promise<void> {
	const page = (await (await browser.getPuppeteer()).pages()).find((p) => p.url().startsWith("app://"))!;
	const cdp = await page.createCDPSession();
	if (width) await cdp.send("Emulation.setDeviceMetricsOverride", { width, height, deviceScaleFactor: 1, mobile: false });
	else await cdp.send("Emulation.clearDeviceMetricsOverride");
	await browser.pause(600);
}

/** A sheet of `rows` rows and 30 columns, so it is both long and wide. */
async function bigBook(rows: number): Promise<string> {
	return browser.execute((rows: number) => {
		const col = (i: number) => (i >= 26 ? String.fromCharCode(64 + Math.floor(i / 26)) : "") + String.fromCharCode(65 + (i % 26));
		const lines: string[] = [];
		for (let r = 1; r <= rows; r++) {
			const cells: string[] = [];
			for (let c = 0; c < 30; c++) cells.push(`<c r="${col(c)}${r}"><v>${r * 100 + c}</v></c>`);
			lines.push(`<row r="${r}">${cells.join("")}</row>`);
		}
		return lines.join("");
	}, rows);
}

/** What spills out of the active Ingot view, and where its parts sit. */
const measure = () => browser.execute(() => {
	const view = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-view")!;
	const box = (sel: string) => view.querySelector(sel)?.getBoundingClientRect() ?? null;
	const bar = view.querySelector<HTMLElement>(".ingot-bar")!;
	const wrap = view.querySelector<HTMLElement>(".ingot-grid-wrap")!;
	const rows = [...view.querySelectorAll<HTMLElement>("tbody tr:not(.ingot-spacer)")];
	const v = view.getBoundingClientRect();
	return {
		view: { width: v.width, height: v.height, right: v.right, overflowX: view.scrollWidth - view.clientWidth },
		bar: { overflow: bar.scrollWidth - bar.clientWidth, bottom: bar.getBoundingClientRect().bottom },
		wrap: { top: wrap.getBoundingClientRect().top, bottom: wrap.getBoundingClientRect().bottom, height: wrap.clientHeight, scrollable: wrap.scrollWidth > wrap.clientWidth },
		head: box("thead th"),
		tabs: box(".ingot-tab"),
		lastRow: rows.length ? rows[rows.length - 1]!.getBoundingClientRect().bottom : 0,
		height: window.innerHeight,
	};
});

describe("Layout at desktop window sizes", function () {
	before(async function () {
		if (!device().startsWith("desktop")) this.skip();
		await browser.executeObsidian(async ({ plugins }) => { await (plugins as any).ingot.saveData({ askedAboutGraph: true }); });
	});

	beforeEach(async function () {
		await obsidianPage.resetVault();
	});

	after(async function () {
		if (device().startsWith("desktop")) await setSize(0, 0);
	});

	const open = async (path: string) => {
		await browser.executeObsidian(async ({ app }, path) => {
			await app.workspace.openLinkText(path, "", false);
			await new Promise((r) => setTimeout(r, 1000));
			document.querySelectorAll(".notice").forEach((n) => n.remove());
		}, path);
	};

	const sizes = [
		{ name: "small laptop window", width: 1024, height: 640 },
		{ name: "large monitor", width: 2560, height: 1440 },
		{ name: "4K monitor", width: 3840, height: 2160 },
	];

	for (const s of sizes) {
		it(`fits a ${s.name} (${s.width}×${s.height})`, async function () {
			await setSize(s.width, s.height);
			const rows = await bigBook(3000);
			await browser.executeObsidian(async ({ app }, rows) => {
				const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
				const files: Record<string, string> = {
					"[Content_Types].xml": `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
					"_rels/.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
					"xl/workbook.xml": `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${rel}"><sheets><sheet name="Wide" sheetId="1" r:id="rId1"/></sheets></workbook>`,
					"xl/_rels/workbook.xml.rels": `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
					"xl/worksheets/sheet1.xml": `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" xSplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/></sheetView></sheetViews><sheetData>${rows}</sheetData></worksheet>`,
				};
				// Store the parts uncompressed in a zip by hand, so the test needs nothing from the page.
				const enc = new TextEncoder();
				const crcTable = Array.from({ length: 256 }, (_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
				const crc = (b: Uint8Array) => { let c = 0xffffffff; for (const x of b) c = crcTable[(c ^ x) & 0xff]! ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
				const parts: Uint8Array[] = [], central: Uint8Array[] = [];
				let offset = 0;
				for (const [name, text] of Object.entries(files)) {
					const n = enc.encode(name), d = enc.encode(text), c = crc(d);
					const h = new DataView(new ArrayBuffer(30));
					h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint32(14, c, true); h.setUint32(18, d.length, true); h.setUint32(22, d.length, true); h.setUint16(26, n.length, true);
					parts.push(new Uint8Array(h.buffer), n, d);
					const e = new DataView(new ArrayBuffer(46));
					e.setUint32(0, 0x02014b50, true); e.setUint16(4, 20, true); e.setUint16(6, 20, true); e.setUint32(16, c, true); e.setUint32(20, d.length, true); e.setUint32(24, d.length, true); e.setUint16(28, n.length, true); e.setUint32(42, offset, true);
					central.push(new Uint8Array(e.buffer), n);
					offset += 30 + n.length + d.length;
				}
				const size = central.reduce((a, b) => a + b.length, 0);
				const end = new DataView(new ArrayBuffer(22));
				end.setUint32(0, 0x06054b50, true); end.setUint16(8, Object.keys(files).length, true); end.setUint16(10, Object.keys(files).length, true); end.setUint32(12, size, true); end.setUint32(16, offset, true);
				const all = [...parts, ...central, new Uint8Array(end.buffer)];
				const out = new Uint8Array(all.reduce((a, b) => a + b.length, 0));
				let at = 0;
				for (const b of all) { out.set(b, at); at += b.length; }
				await app.vault.createBinary("Finance/Wide.xlsx", out.buffer);
			}, rows);
			await open("Finance/Wide.xlsx");
			let r = await measure();
			expect(r.view.overflowX).toBeLessThanOrEqual(1);
			expect(r.bar.overflow).toBeLessThanOrEqual(1);
			expect(r.wrap.top).toBeGreaterThanOrEqual(r.bar.bottom - 1);
			expect(r.wrap.height).toBeGreaterThan(r.view.height * 0.5);
			expect(r.tabs!.bottom).toBeLessThanOrEqual(r.height);
			if (s.width < 2000) expect(r.wrap.scrollable).toBe(true); // 30 columns don't fit; the grid scrolls, the view doesn't
			// A long sheet draws enough rows to fill even a tall screen.
			expect(r.lastRow).toBeGreaterThanOrEqual(r.wrap.bottom);

			// Scrolled far down and right, the frozen header row and first column stay put and rows still fill the grid.
			await browser.execute(() => {
				const wrap = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
				wrap.scrollTop = wrap.scrollHeight / 2;
				wrap.scrollLeft = wrap.scrollWidth;
			});
			await browser.pause(400);
			r = await measure();
			expect(Math.abs(r.head!.top - r.wrap.top)).toBeLessThanOrEqual(2);
			expect(r.lastRow).toBeGreaterThanOrEqual(r.wrap.bottom);
			const firstCol = await browser.execute(() => {
				const wrap = document.querySelector<HTMLElement>(".workspace-leaf.mod-active .ingot-grid-wrap")!;
				const td = wrap.querySelector<HTMLElement>("tbody tr:not(.ingot-spacer) td")!;
				return { cell: td.getBoundingClientRect().left, wrap: wrap.getBoundingClientRect().left, header: wrap.querySelector("tbody th")!.getBoundingClientRect().right };
			});
			expect(Math.abs(firstCol.cell - firstCol.header)).toBeLessThanOrEqual(2);
		});
	}

	it("works in a narrow pane beside a note", async function () {
		await setSize(900, 700);
		await browser.executeObsidian(async ({ app }) => {
			await app.workspace.openLinkText("Finance/Budget.xlsx#Budget!B4", "", false);
			await new Promise((r) => setTimeout(r, 800));
			const left = app.workspace.getLeaf("split", "vertical");
			await left.openFile(app.vault.getAbstractFileByPath("Q1 money review.md") as any);
						const sheet = app.workspace.getLeavesOfType("ingot-xlsx")[0]!;
			app.workspace.leftSplit.collapse();
			app.workspace.setActiveLeaf(sheet, { focus: true });
			await new Promise((r) => setTimeout(r, 800));
			document.querySelectorAll(".notice").forEach((n) => n.remove());
		});
		const r = await measure();
		expect(r.view.width).toBeLessThan(460);
		expect(r.view.overflowX).toBeLessThanOrEqual(1);
		expect(r.bar.overflow).toBeLessThanOrEqual(1);
		expect(r.wrap.height).toBeGreaterThan(r.view.height * 0.5);
		expect(r.tabs!.bottom).toBeLessThanOrEqual(r.height);
		// Selecting and editing still work at this width.
		await $(".workspace-leaf.mod-active td[data-ref='B4']").click();
		await browser.keys("Enter");
		await expect($(".workspace-leaf.mod-active .ingot-input")).toExist();
		await browser.keys("Escape");
	});

	it("makes a long .csv file's columns wide enough for their numbers", async function () {
		const cut = await browser.executeObsidian(async ({ app }) => {
			const line = [123456, 1234567, 88888888, 1234567890, "Total"].join(",");
			const file = await app.vault.create("Long numbers.csv", Array.from({ length: 1200 }, () => line).join("\n"));
			const leaf = app.workspace.getLeaf(false);
			await leaf.openFile(file);
			const el = (leaf.view as any).contentEl as HTMLElement;
			for (let i = 0; i < 100 && !el.querySelector('td[data-ref="E2"]')?.textContent; i++) await (window as any).__ingotSettle(50);
			const cells = ["A2", "B2", "C2", "D2", "E2"].map((ref) => el.querySelector<HTMLElement>(`td[data-ref="${ref}"]`)!);
			return cells.map((td) => [td.textContent, td.scrollWidth > td.clientWidth]);
		});
		expect(cut).toEqual([["123456", false], ["1234567", false], ["88888888", false], ["1234567890", false], ["Total", false]]);
	});
});
