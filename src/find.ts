// Find and replace in a workbook: matches what cells show and the formulas behind them, on every sheet, in reading
// order (sheet by sheet, row by row).
import { setIcon } from "obsidian";
import type { Workbook } from "./xlsx";
import { parseA1 } from "./xlsx";

export interface Match {
	sheet: number;
	ref: string;
	row: number;
	col: number;
}

/** Cells whose shown text or formula contains `query`, ignoring case. */
export function findAll(wb: Workbook, query: string): Match[] {
	const q = query.toLowerCase();
	if (!q) return [];
	const out: Match[] = [];
	wb.sheets.forEach((s, i) => {
		const here: Match[] = [];
		for (const [ref, cell] of s.cells) {
			const hit = cell.text.toLowerCase().includes(q) || (cell.formula ?? "").toLowerCase().includes(q) || (typeof cell.value === "string" && cell.value.toLowerCase().includes(q));
			if (!hit) continue;
			const p = parseA1(ref);
			if (p) here.push({ sheet: i, ref, row: p.row, col: p.col });
		}
		here.sort((a, b) => a.row - b.row || a.col - b.col);
		out.push(...here);
	});
	return out;
}

/** `text` with every `query` (any case) swapped for `replacement`. */
export function replaceAll(text: string, query: string, replacement: string): string {
	if (!query) return text;
	const q = query.toLowerCase();
	let out = "";
	let i = 0;
	const low = text.toLowerCase();
	for (;;) {
		const j = low.indexOf(q, i);
		if (j < 0) return out + text.slice(i);
		out += text.slice(i, j) + replacement;
		i = j + query.length;
	}
}

export interface FindHost {
	workbook(): Workbook | null;
	/** Shows a match: switches sheet if needed, scrolls to it and selects it. */
	show(m: Match): void;
	/** Marks the matches on the sheet on screen. */
	mark(matches: Match[]): void;
	/** Replaces in the given cells of one sheet, as one step. */
	replace(sheet: number, refs: string[], query: string, replacement: string): void;
	close(): void;
}

/** The find bar above the grid. */
export class FindBar {
	el: HTMLElement;
	private input: HTMLInputElement;
	private replaceInput: HTMLInputElement;
	private count: HTMLElement;
	private matches: Match[] = [];
	private at = -1;

	/** `from`: the cell selected, so stepping carries on from there after a redraw. */
	constructor(parent: HTMLElement, before: HTMLElement | null, private host: FindHost, query = "", from?: { sheet: number; ref: string | null }) {
		this.el = createDiv({ cls: "ingot-find" });
		parent.insertBefore(this.el, before);
		const row = this.el.createDiv({ cls: "ingot-find-row" });
		this.input = row.createEl("input", { cls: "ingot-find-input", attr: { type: "search", placeholder: "Find", spellcheck: "false", "aria-label": "Find" } });
		this.input.value = query;
		this.count = row.createSpan({ cls: "ingot-find-count" });
		const button = (where: HTMLElement, icon: string, label: string, run: () => void) => {
			const b = where.createEl("button", { cls: "clickable-icon", attr: { "aria-label": label } });
			setIcon(b, icon);
			b.onclick = run;
			return b;
		};
		button(row, "arrow-up", "Previous match", () => this.step(-1));
		button(row, "arrow-down", "Next match", () => this.step(1));
		button(row, "x", "Close", () => host.close());
		const rep = this.el.createDiv({ cls: "ingot-find-row" });
		this.replaceInput = rep.createEl("input", { cls: "ingot-find-input", attr: { type: "text", placeholder: "Replace with", spellcheck: "false", "aria-label": "Replace with" } });
		rep.createEl("button", { text: "Replace" }).onclick = () => this.replaceCurrent();
		rep.createEl("button", { text: "Replace all" }).onclick = () => this.replaceEvery();

		this.input.addEventListener("input", () => this.search(true));
		const keys = (evt: KeyboardEvent) => {
			evt.stopPropagation();
			// An input method (Japanese, Chinese) uses Enter and Escape for itself.
			if (evt.isComposing) return;
			if (evt.key === "Enter") {
				evt.preventDefault();
				if (evt.target === this.replaceInput) this.replaceCurrent();
				else this.step(evt.shiftKey ? -1 : 1);
			} else if (evt.key === "Escape") {
				evt.preventDefault();
				host.close();
			}
		};
		this.input.addEventListener("keydown", keys);
		this.replaceInput.addEventListener("keydown", keys);
		this.search(false);
		if (from?.ref) {
			const i = this.matches.findIndex((m) => m.sheet === from.sheet && m.ref === from.ref);
			if (i >= 0) {
				this.at = i;
				this.update();
			}
		}
	}

	focus(): void {
		this.input.focus();
		this.input.select();
	}

	get query(): string {
		return this.input.value;
	}

	/** Runs the search again (after the file changed), keeping the place. */
	refresh(): void {
		const cur = this.matches[this.at];
		this.search(false);
		if (cur) {
			const i = this.matches.findIndex((m) => m.sheet === cur.sheet && m.ref === cur.ref);
			if (i >= 0) this.at = i;
		}
		this.update();
	}

	private search(jump: boolean): void {
		const wb = this.host.workbook();
		this.matches = wb ? findAll(wb, this.input.value) : [];
		this.at = this.matches.length ? 0 : -1;
		this.update();
		if (jump && this.matches[0]) this.host.show(this.matches[0]);
	}

	private step(d: number): void {
		if (!this.matches.length) return;
		this.at = (this.at + d + this.matches.length) % this.matches.length;
		this.update();
		this.host.show(this.matches[this.at]!);
	}

	private update(): void {
		const n = this.matches.length;
		this.count.setText(!this.input.value ? "" : n ? `${this.at + 1} of ${n}` : "No matches");
		this.host.mark(this.matches);
	}

	private replaceCurrent(): void {
		const m = this.matches[this.at];
		if (!m) return;
		this.host.replace(m.sheet, [m.ref], this.input.value, this.replaceInput.value);
	}

	private replaceEvery(): void {
		const bySheet = new Map<number, string[]>();
		for (const m of this.matches) bySheet.set(m.sheet, [...(bySheet.get(m.sheet) ?? []), m.ref]);
		for (const [sheet, refs] of bySheet) this.host.replace(sheet, refs, this.input.value, this.replaceInput.value);
	}
}
