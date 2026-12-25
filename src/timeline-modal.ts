import { App, Modal, Setting } from "obsidian";
import { TIMELINE_LEVELS, usualLevel, type TimelineField } from "./timeline-insert";

/** Insert › Timeline: which of a pivot table's columns of dates gets one, and what it shows. `save` answers with why it
 *  couldn't be made, or null once it was; the window stays open on a reason. */
export class TimelineModal extends Modal {
	private busy = false;

	constructor(app: App, private of: string, private fields: TimelineField[], private save: (field: number, level: number) => Promise<string | null>) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Insert timeline");
		const form = this.contentEl.createEl("form", { cls: "ingot-timeline-form" });
		form.createEl("p", { text: `A strip of periods beside ${this.of}. Clicking one keeps only its dates.`, cls: "setting-item-description" });
		let field = this.fields[0]!, level = usualLevel(field);
		let show = () => {};
		new Setting(form).setName("Dates").addDropdown((d) => {
			for (const f of this.fields) d.addOption(String(f.field), f.name || "(no heading)");
			d.setValue(String(field.field)).onChange((v) => {
				field = this.fields.find((f) => String(f.field) === v)!;
				show();
			});
			d.selectEl.setAttr("aria-label", "Dates");
		});
		new Setting(form).setName("Show").addDropdown((d) => {
			TIMELINE_LEVELS.forEach((name, l) => { d.addOption(String(l), name); });
			show = () => {
				level = usualLevel(field);
				d.setValue(String(level));
			};
			show();
			d.onChange((v) => { level = Number(v); });
			d.selectEl.setAttr("aria-label", "Show");
		});
		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		const submit = async () => {
			if (this.busy) return;
			this.busy = true;
			error.setText("");
			const why = await this.save(field.field, level).catch((e: Error) => e.message);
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
				b.setButtonText("Insert").setCta().onClick(() => void submit());
				b.buttonEl.type = "button";
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
