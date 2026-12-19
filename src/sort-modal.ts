import { App, Modal, Setting } from "obsidian";

export interface SortLevel {
	col: number;
	descending: boolean;
}

/** Excel's Sort window: levels of column and order, and whether the first row is headings. */
export class SortModal extends Modal {
	private levels: SortLevel[];

	constructor(
		app: App,
		/** The block's columns, as numbers and the names to show for them. */
		private columns: { col: number; name: (header: boolean) => string }[],
		private header: boolean,
		first: number,
		private done: (levels: SortLevel[], header: boolean) => void,
	) {
		super(app);
		this.levels = [{ col: first, descending: false }];
	}

	onOpen(): void {
		this.setTitle("Sort");
		this.draw();
	}

	private draw(): void {
		const el = this.contentEl;
		el.empty();
		new Setting(el).setName("My data has headers").addToggle((t) => t.setValue(this.header).onChange((v) => {
			this.header = v;
			this.draw();
		}));
		this.levels.forEach((level, i) => {
			const s = new Setting(el).setName(i === 0 ? "Sort by" : "Then by");
			s.addDropdown((d) => {
				for (const c of this.columns) d.addOption(String(c.col), c.name(this.header));
				d.setValue(String(level.col)).onChange((v) => { level.col = Number(v); });
			});
			s.addDropdown((d) => d.addOption("asc", "A to Z, smallest first").addOption("desc", "Z to A, largest first")
				.setValue(level.descending ? "desc" : "asc").onChange((v) => { level.descending = v === "desc"; }));
			if (this.levels.length > 1) s.addExtraButton((b) => b.setIcon("x").setTooltip("Remove this level").onClick(() => {
				this.levels.splice(i, 1);
				this.draw();
			}));
		});
		new Setting(el)
			.addButton((b) => {
				b.setButtonText("Add level").onClick(() => {
					// Excel allows 64 levels; the next column not used yet comes first.
					const used = new Set(this.levels.map((l) => l.col));
					const next = this.columns.find((c) => !used.has(c.col)) ?? this.columns[0]!;
					this.levels.push({ col: next.col, descending: false });
					this.draw();
				});
				b.buttonEl.type = "button";
				b.setDisabled(this.levels.length >= 64);
			})
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Sort").setCta().onClick(() => {
					this.close();
					this.done(this.levels.map((l) => ({ ...l })), this.header);
				});
				b.buttonEl.type = "button";
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
