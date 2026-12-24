import { App, Modal, Setting } from "obsidian";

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
