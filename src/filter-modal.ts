import { App, Modal, Setting } from "obsidian";

export interface FilterChoice {
	/** The values listed, in order, and whether the column has empty cells. */
	values: string[];
	blank: boolean;
	/** What shows now: null when the column isn't filtered. */
	shown: { values: Set<string>; blank: boolean } | null;
	sort: (descending: boolean) => void;
	/** The values to show, or null to clear the column's filter. */
	apply: (keep: { values: string[]; blank: boolean } | null) => void;
}

/** A filter button's list, as in Excel: sort, search, tick the values to show, Clear filter. */
export class FilterModal extends Modal {
	constructor(app: App, private title: string, private choice: FilterChoice) {
		super(app);
	}

	onOpen(): void {
		const c = this.choice;
		this.setTitle(this.title);
		this.contentEl.addClass("ingot-filter");
		new Setting(this.contentEl)
			.addButton((b) => {
				b.setButtonText("Sort A to Z").onClick(() => { this.close(); c.sort(false); });
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Sort Z to A").onClick(() => { this.close(); c.sort(true); });
				b.buttonEl.type = "button";
			});
		const search = this.contentEl.createEl("input", { cls: "ingot-filter-search", attr: { type: "search", placeholder: "Search", "aria-label": "Search values" } });
		const list = this.contentEl.createDiv({ cls: "ingot-filter-list" });
		const lower = (v: string) => v.toLowerCase();
		const boxes: { value: string | null; row: HTMLElement; box: HTMLInputElement }[] = [];
		const row = (label: string, checked: boolean) => {
			const el = list.createEl("label", { cls: "ingot-filter-item" });
			const box = el.createEl("input", { attr: { type: "checkbox" } });
			box.checked = checked;
			el.createSpan({ text: label });
			return { el, box };
		};
		const all = row("(Select all)", true);
		for (const v of c.values) {
			const { el, box } = row(v, !c.shown || c.shown.values.has(lower(v)));
			boxes.push({ value: v, row: el, box });
		}
		if (c.blank) {
			const { el, box } = row("(Blanks)", !c.shown || c.shown.blank);
			boxes.push({ value: null, row: el, box });
		}
		const visible = () => boxes.filter((b) => b.row.style.display !== "none");
		const sync = () => {
			const v = visible();
			all.box.checked = v.length > 0 && v.every((b) => b.box.checked);
			all.box.indeterminate = !all.box.checked && v.some((b) => b.box.checked);
		};
		sync();
		all.box.addEventListener("change", () => {
			for (const b of visible()) b.box.checked = all.box.checked;
			sync();
		});
		for (const b of boxes) b.box.addEventListener("change", sync);
		search.addEventListener("input", () => {
			const q = lower(search.value.trim());
			for (const b of boxes) b.row.style.display = !q || lower(b.value ?? "(blanks)").includes(q) ? "" : "none";
			sync();
		});
		const ok = () => {
			// With a search, only the values found show, as in Excel.
			const q = search.value.trim();
			const picked = boxes.filter((b) => b.box.checked && (!q || b.row.style.display !== "none"));
			if (!picked.length) return; // as in Excel, something has to show
			this.close();
			if (picked.length === boxes.length) c.apply(null);
			else c.apply({ values: picked.flatMap((b) => (b.value === null ? [] : [b.value])), blank: picked.some((b) => b.value === null) });
		};
		new Setting(this.contentEl)
			.addButton((b) => {
				b.setButtonText("Clear filter").onClick(() => { this.close(); c.apply(null); });
				b.setDisabled(!c.shown);
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("OK").setCta().onClick(ok);
				b.buttonEl.type = "button";
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
