// The find bar above the grid; the searching itself is in find-match.ts.
import { setIcon } from "obsidian";
import type { Workbook } from "./xlsx";
import { FindOptions, Match, findAll } from "./find-match";

export type { FindOptions, Match } from "./find-match";
export { findAll, findPattern, heldCells, inPicture, replaceAll, replaceRuns } from "./find-match";

export interface FindHost {
	workbook(): Workbook | null;
	/** The sheet on screen, for searching only it. */
	sheet(): number;
	/** How formulas are shown to edit, when that isn't as they're kept. */
	formulas?(): ((formula: string) => string) | undefined;
	/** Shows a match: switches sheet if needed, scrolls to it and selects it. */
	show(m: Match): void;
	/** Marks the matches on the sheet on screen. */
	mark(matches: Match[]): void;
	/** Replaces in the given cells of one sheet, as one step. */
	replace(sheet: number, refs: string[], query: string, replacement: string, options: FindOptions): void;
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
	private options: { matchCase: boolean; wholeCell: boolean; thisSheet: boolean } = { matchCase: false, wholeCell: false, thisSheet: false };

	constructor(parent: HTMLElement, before: HTMLElement | null, private host: FindHost) {
		this.el = createDiv({ cls: "ingot-find" });
		parent.insertBefore(this.el, before);
		const row = this.el.createDiv({ cls: "ingot-find-row" });
		this.input = row.createEl("input", { cls: "ingot-find-input", attr: { type: "search", placeholder: "Find", spellcheck: "false", "aria-label": "Find" } });
		this.count = row.createSpan({ cls: "ingot-find-count" });
		const button = (where: HTMLElement, icon: string, label: string, run: () => void) => {
			const b = where.createEl("button", { cls: "clickable-icon", attr: { "aria-label": label } });
			setIcon(b, icon);
			b.onclick = run;
			return b;
		};
		button(row, "arrow-up", "Previous match", () => this.step(-1));
		button(row, "arrow-down", "Next match", () => this.step(1));
		const toggle = (icon: string, label: string, key: keyof FindBar["options"]) => {
			const b = button(row, icon, label, () => {
				this.options[key] = !this.options[key];
				b.toggleClass("is-active", this.options[key]);
				b.setAttr("aria-pressed", String(this.options[key]));
				this.search(false);
			});
			b.addClass("ingot-find-option");
			b.setAttr("aria-pressed", "false");
		};
		toggle("case-sensitive", "Match case", "matchCase");
		toggle("whole-word", "Match entire cell contents", "wholeCell");
		toggle("file-spreadsheet", "This sheet only", "thisSheet");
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
	}

	focus(): void {
		this.input.focus();
		this.input.select();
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
		this.matches = wb ? findAll(wb, this.input.value, { ...this.findOptions(), shown: this.host.formulas?.() }) : [];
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

	private findOptions(): FindOptions {
		return { matchCase: this.options.matchCase, wholeCell: this.options.wholeCell, ...(this.options.thisSheet ? { sheet: this.host.sheet() } : {}) };
	}

	private replaceCurrent(): void {
		const m = this.matches[this.at];
		if (!m) return;
		this.host.replace(m.sheet, [m.ref], this.input.value, this.replaceInput.value, this.findOptions());
	}

	private replaceEvery(): void {
		const bySheet = new Map<number, string[]>();
		for (const m of this.matches) {
			const list = bySheet.get(m.sheet);
			if (list) list.push(m.ref);
			else bySheet.set(m.sheet, [m.ref]);
		}
		for (const [sheet, refs] of bySheet) this.host.replace(sheet, refs, this.input.value, this.replaceInput.value, this.findOptions());
	}
}
