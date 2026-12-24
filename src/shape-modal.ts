import { App, Modal, Setting } from "obsidian";
import { SHAPES, isLine, shapeColors, type NewShape, type ShapeKind } from "./shape-insert";

/** Insert › Shapes and Text box: which, its text and its colours. `save` answers with why it couldn't be made, or null
 *  once it was; the window stays open on a reason. */
export class ShapeModal extends Modal {
	private busy = false;

	constructor(app: App, private kind: ShapeKind, private save: (shape: NewShape) => Promise<string | null>) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.kind === "textBox" ? "Insert text box" : "Insert shape");
		const form = this.contentEl.createEl("form", { cls: "ingot-shape-form" });
		let text = "";
		// A colour picked stays when the kind changes; one that wasn't is the kind's own.
		const own: Partial<Record<"fill" | "outline", string>> = {}, shown = { fill: true, outline: true };
		const parts = form.createDiv();
		const draw = () => {
			parts.empty();
			const line = isLine(this.kind), usual = shapeColors(this.kind);
			if (!line) {
				const area = parts.createEl("textarea", { cls: "ingot-comment-input", attr: { rows: "3", "aria-label": "Text", placeholder: "Text" } });
				area.value = text;
				area.addEventListener("input", () => { text = area.value; });
				if (this.kind === "textBox") window.setTimeout(() => area.focus(), 0);
			}
			for (const key of line ? ["outline"] as const : ["fill", "outline"] as const) {
				const label = line ? "Colour" : key === "fill" ? "Fill" : "Outline";
				const s = new Setting(parts).setName(label);
				s.controlEl.addClass(`ingot-shape-${key}`);
				if (!line) s.addToggle((t) => {
					t.setValue(shown[key]).onChange((v) => { shown[key] = v; });
					t.toggleEl.setAttr("aria-label", label);
				});
				s.addColorPicker((p) => { p.setValue(own[key] ?? usual[key]).onChange((v) => { own[key] = v; }); });
			}
		};
		if (this.kind !== "textBox") {
			const kinds = new Setting(form).setName("Shape").addDropdown((d) => {
				for (const s of SHAPES) if (s.kind !== "textBox") d.addOption(s.kind, s.label);
				d.setValue(this.kind).onChange((v) => {
					this.kind = v as ShapeKind;
					draw();
				});
				d.selectEl.setAttr("aria-label", "Shape");
			});
			form.insertBefore(kinds.settingEl, parts);
		}
		draw();
		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		const submit = async () => {
			if (this.busy) return;
			this.busy = true;
			error.setText("");
			const line = isLine(this.kind), usual = shapeColors(this.kind);
			const why = await this.save({
				kind: this.kind, text: line ? "" : text,
				fill: !line && shown.fill ? own.fill ?? usual.fill : null,
				outline: line || shown.outline ? own.outline ?? usual.outline : null,
			}).catch((e: Error) => e.message);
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
