import { App, Modal, Setting } from "obsidian";
import type { SlicerLook } from "./slicer-edit";
import { SLICER_STYLES } from "./slicers";

/** Insert › Slicer: which of a table's columns, or a pivot table's fields, get one. `save` answers with why they
 *  couldn't be made, or null once they were; the window stays open on a reason. */
export class SlicerModal extends Modal {
	private busy = false;

	constructor(app: App, private of: string, private fields: { field: number; name: string }[], private picked: Set<number>, private save: (fields: number[]) => Promise<string | null>) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Insert slicers");
		const form = this.contentEl.createEl("form", { cls: "ingot-slicer-form" });
		form.createEl("p", { text: `A box of buttons for each column picked, beside ${this.of}. Clicking a button filters by it.`, cls: "setting-item-description" });
		for (const f of this.fields) {
			new Setting(form).setName(f.name || "(no heading)").addToggle((t) => {
				t.setValue(this.picked.has(f.field)).onChange((v) => { if (v) this.picked.add(f.field); else this.picked.delete(f.field); });
				t.toggleEl.addClass("ingot-slicer-field");
				t.toggleEl.setAttr("aria-label", f.name);
			});
		}
		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		let saveButton: HTMLButtonElement | null = null;
		const submit = async () => {
			if (this.busy) return;
			const fields = this.fields.map((f) => f.field).filter((f) => this.picked.has(f));
			if (!fields.length) {
				error.setText("Pick at least one.");
				return;
			}
			this.busy = true;
			saveButton?.setAttr("disabled", "true");
			error.setText("");
			const why = await this.save(fields).catch((e: Error) => e.message);
			this.busy = false;
			saveButton?.removeAttribute("disabled");
			if (why) error.setText(why);
			else this.close();
		};
		form.addEventListener("submit", (evt) => {
			evt.preventDefault();
			void submit();
		});
		new Setting(form)
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Insert").setCta().onClick(() => void submit());
				b.buttonEl.type = "button";
				saveButton = b.buttonEl;
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** Slicer settings: its caption, columns, style and button height. `save` is given only what was changed, and answers as
 *  SlicerModal's does. */
export class SlicerEditModal extends Modal {
	private busy = false;

	constructor(app: App, private look: SlicerLook, private save: (change: Partial<SlicerLook>) => Promise<string | null>) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Slicer settings");
		const form = this.contentEl.createEl("form", { cls: "ingot-slicer-form" });
		const { look } = this, now = { caption: look.caption, columns: String(look.columns), height: String(look.height), style: look.style };
		const field = (key: "caption" | "columns" | "height", name: string, desc: string, mode: string) => new Setting(form).setName(name).setDesc(desc).addText((t) => {
			t.setValue(now[key]).onChange((v) => { now[key] = v; });
			t.inputEl.inputMode = mode;
			t.inputEl.addClass(`ingot-slicer-${key}`);
			t.inputEl.setAttr("aria-label", name);
		});
		field("caption", "Caption", "", "text");
		field("columns", "Columns", "How many buttons are side by side.", "numeric");
		field("height", "Button height", "In points. Excel's usual is 19.", "decimal");
		new Setting(form).setName("Style").addDropdown((d) => {
			// A style of the workbook's own is kept, and can be gone back to.
			if (!SLICER_STYLES.some((s) => s.name === look.style)) d.addOption(look.style, look.style);
			for (const s of SLICER_STYLES) d.addOption(s.name, s.label);
			d.setValue(look.style).onChange((v) => { now.style = v; });
			d.selectEl.addClass("ingot-slicer-style");
			d.selectEl.setAttr("aria-label", "Style");
		});
		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		const submit = async () => {
			if (this.busy) return;
			const change: Partial<SlicerLook> = {};
			if (now.caption !== look.caption) change.caption = now.caption;
			if (now.columns.trim() !== String(look.columns)) change.columns = now.columns.trim() ? Number(now.columns) : NaN;
			if (now.height.trim() !== String(look.height)) change.height = now.height.trim() ? Number(now.height.trim().replace(",", ".")) : NaN;
			if (now.style !== look.style) change.style = now.style;
			if (!Object.keys(change).length) {
				this.close();
				return;
			}
			this.busy = true;
			error.setText("");
			const why = await this.save(change).catch((e: Error) => e.message);
			this.busy = false;
			if (why) error.setText(why);
			else this.close();
		};
		form.addEventListener("submit", (evt) => {
			evt.preventDefault();
			void submit();
		});
		new Setting(form)
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Save").setCta().onClick(() => void submit());
				b.buttonEl.type = "button";
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
