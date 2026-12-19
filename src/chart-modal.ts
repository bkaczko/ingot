import { App, Modal, Setting } from "obsidian";
import { AnyKind, AxisChange, CHART_KINDS, ChartChange, ChartFacts, LEGEND_PLACES, LegendPlace, NEWER_KINDS_LIST } from "./chart-edit";

/** Changes a chart's title, kind, the cells it charts and its look. `save` gets only what was changed, and answers with
 *  why it couldn't be saved, or null once it was; the window stays open on a reason, so it can be fixed. */
export class ChartModal extends Modal {
	private busy = false;

	/** `inserting`: a new chart of the cells in `facts.data`, made with what's picked here (Insert chart). */
	constructor(app: App, private facts: ChartFacts, private save: (change: ChartChange) => Promise<string | null>, private inserting = false) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.inserting ? "Insert chart" : "Edit chart");
		const { facts } = this;
		let title = facts.title, kind: AnyKind | null = facts.kind, data = facts.data;
		const form = this.contentEl.createEl("form", { cls: "ingot-chart-form" });
		new Setting(form).setName("Title").setDesc("Leave it empty for no title.").addText((t) => {
			t.setValue(title).onChange((v) => (title = v));
			t.inputEl.addClass("ingot-chart-title-input");
			window.setTimeout(() => t.inputEl.focus(), 0);
		});
		if (facts.kind || (facts.current && facts.data)) {
			new Setting(form).setName("Kind").addDropdown((d) => {
				// A kind Ingot doesn't list stays as it is until another is picked.
				if (!facts.kind) d.addOption("", facts.current!);
				for (const k of facts.classicOnly ? CHART_KINDS : [...CHART_KINDS, ...NEWER_KINDS_LIST]) d.addOption(k.kind, k.label);
				d.setValue(facts.kind ?? "").onChange((v) => (kind = (v || null) as AnyKind | null));
				d.selectEl.addClass("ingot-chart-kind");
			});
			new Setting(form).setName("Data").setDesc("The cells to chart, like Budget!A1:C4. A first row or column of text names the series and labels the categories.").addText((t) => {
				t.setPlaceholder("Budget!A1:C4").setValue(data).onChange((v) => (data = v));
				t.inputEl.addClass("ingot-chart-data");
			});
		} else if (facts.dataOnly) {
			new Setting(form).setName("Data").setDesc("The cells to chart, like Budget!A1:B9: columns of labels, then the numbers. A first row of text names the series.").addText((t) => {
				t.setPlaceholder("Budget!A1:B9").setValue(data).onChange((v) => (data = v));
				t.inputEl.addClass("ingot-chart-data");
			});
		} else if (facts.why) {
			form.createDiv({ cls: "setting-item-description ingot-chart-why", text: facts.why });
		}
		const look = facts.look;
		// Excel's own colours when the file leaves them to it, for the picker to start from.
		const OFFICE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47"];
		const colors: (string | null)[] = look ? look.colors.map(() => null) : [];
		let labels = look?.labels ?? false, legend: LegendPlace = look?.legend ?? "right";
		const axes: AxisChange = {};
		if (look) {
			if (look.colors.length) new Setting(form).setName(look.slices ? "Slice colours" : "Series colours").setHeading();
			look.colors.forEach((c, i) => {
				new Setting(form).setName(c.name).addColorPicker((p) => {
					p.setValue(c.color || OFFICE[i % OFFICE.length]!).onChange((v) => (colors[i] = v));
				}).controlEl.addClass("ingot-chart-color");
			});
			new Setting(form).setName("Data labels").setDesc("Show each point's value on the chart.").addToggle((t) => {
				t.setValue(labels).onChange((v) => (labels = v));
				t.toggleEl.addClass("ingot-chart-labels");
			});
			new Setting(form).setName("Legend").addDropdown((d) => {
				for (const l of LEGEND_PLACES) d.addOption(l.place, l.label);
				d.setValue(legend).onChange((v) => (legend = v as LegendPlace));
				d.selectEl.addClass("ingot-chart-legend");
			});
			if (look.axes) {
				const was = look.axes;
				const field = (name: string, desc: string, key: keyof AxisChange, cls: string, placeholder = "") =>
					new Setting(form).setName(name).setDesc(desc).addText((t) => {
						t.setPlaceholder(placeholder).setValue(was[key]).onChange((v) => {
							if (v === was[key]) delete axes[key];
							else axes[key] = v;
						});
						t.inputEl.addClass(cls);
					});
				field("Value axis minimum", "Leave it empty for automatic.", "min", "ingot-chart-min", "Automatic");
				field("Value axis maximum", "Leave it empty for automatic.", "max", "ingot-chart-max", "Automatic");
				field("Category axis title", "Leave it empty for none.", "catTitle", "ingot-chart-cat-title");
				field("Value axis title", "Leave it empty for none.", "valTitle", "ingot-chart-val-title");
			}
		}
		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		let saveButton: HTMLButtonElement | null = null;
		const submit = async () => {
			if (this.busy) return;
			const change: ChartChange = {};
			if (this.inserting) {
				this.busy = true;
				saveButton?.setAttr("disabled", "true");
				const why = await this.save({ title, kind: kind ?? "column", data: data.trim() }).catch((e: Error) => e.message);
				this.busy = false;
				saveButton?.removeAttribute("disabled");
				if (why) error.setText(why);
				else this.close();
				return;
			}
			if (title !== facts.title) change.title = title;
			if (kind && kind !== facts.kind) change.kind = kind;
			if ((facts.kind || facts.dataOnly || facts.current) && data.trim() && data.trim() !== facts.data) change.data = data.trim();
			if (look) {
				if (colors.some((c, i) => c !== null && c !== look.colors[i]!.color)) change.colors = colors.map((c, i) => (c !== null && c !== look.colors[i]!.color ? c : null));
				if (labels !== look.labels) change.labels = labels;
				if (legend !== look.legend) change.legend = legend;
				if (Object.keys(axes).length) change.axes = { ...axes };
			}
			if (!Object.keys(change).length) {
				this.close();
				return;
			}
			this.busy = true;
			saveButton?.setAttr("disabled", "true");
			error.setText("");
			const why = await this.save(change).catch((e: Error) => e.message);
			this.busy = false;
			saveButton?.removeAttribute("disabled");
			if (why) error.setText(why);
			else this.close();
		};
		form.addEventListener("submit", (evt) => {
			evt.preventDefault();
			void submit();
		});
		// Buttons in a form submit it unless told otherwise, and on phones the form is still there while the window
		// closes: Cancel would save.
		new Setting(form)
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText(this.inserting ? "Insert" : "Save").setCta().onClick(() => void submit());
				b.buttonEl.type = "button";
				saveButton = b.buttonEl;
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
