import { App, Modal, Setting } from "obsidian";
import type { ShapeChange, ShapeFacts } from "./shape-edit";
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

/** Edit shape: the text and colours of one on the sheet, or of one of a group's, picked by name. `save` is given only what
 *  was changed, and answers as ShapeModal's does. */
export class ShapeEditModal extends Modal {
	private busy = false;

	constructor(app: App, private shapes: ShapeFacts[], private save: (key: string, change: ShapeChange) => Promise<string | null>) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Edit shape");
		const form = this.contentEl.createEl("form", { cls: "ingot-shape-form" });
		let shape = this.shapes[0]!, text = "";
		const color: Record<"fill" | "outline", string> = { fill: "", outline: "" }, shown = { fill: true, outline: true };
		const parts = form.createDiv();
		const draw = () => {
			parts.empty();
			text = shape.text;
			if (!shape.line) {
				const area = parts.createEl("textarea", { cls: "ingot-comment-input", attr: { rows: "3", "aria-label": "Text", placeholder: "Text" } });
				area.value = text;
				area.disabled = !!shape.textWhy;
				area.addEventListener("input", () => { text = area.value; });
				if (shape.textWhy) parts.createEl("p", { text: shape.textWhy, cls: "setting-item-description" });
			}
			const usual = shapeColors(shape.line ? "line" : "rect");
			for (const key of shape.line ? ["outline"] as const : ["fill", "outline"] as const) {
				const label = shape.line ? "Colour" : key === "fill" ? "Fill" : "Outline";
				shown[key] = shape[key] !== null;
				color[key] = shape[key] ?? usual[key];
				const s = new Setting(parts).setName(label);
				s.controlEl.addClass(`ingot-shape-${key}`);
				if (!shape.line) s.addToggle((t) => {
					t.setValue(shown[key]).onChange((v) => { shown[key] = v; });
					t.toggleEl.setAttr("aria-label", label);
				});
				s.addColorPicker((p) => { p.setValue(color[key]).onChange((v) => { color[key] = v; }); });
			}
		};
		if (this.shapes.length > 1) {
			const pick = new Setting(form).setName("Shape in the group").addDropdown((d) => {
				this.shapes.forEach((s, i) => { d.addOption(String(i), s.text.trim() ? `${s.name}: ${s.text.trim().replace(/\s+/g, " ").slice(0, 30)}` : s.name); });
				d.onChange((v) => {
					shape = this.shapes[Number(v)]!;
					draw();
				});
				d.selectEl.setAttr("aria-label", "Shape in the group");
			});
			form.insertBefore(pick.settingEl, parts);
		}
		draw();
		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		const submit = async () => {
			if (this.busy) return;
			const change: ShapeChange = {};
			if (!shape.line && text !== shape.text) change.text = text;
			for (const key of ["fill", "outline"] as const) {
				const now = shown[key] ? color[key].toLowerCase() : null;
				if (!(shape.line && key === "fill") && now !== shape[key] && !(shape.line && now === shapeColors("line").outline && !shape.outline)) change[key] = now;
			}
			if (!Object.keys(change).length) {
				this.close();
				return;
			}
			this.busy = true;
			error.setText("");
			const why = await this.save(shape.key, change).catch((e: Error) => e.message);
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
