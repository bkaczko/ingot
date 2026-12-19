import { App, Modal, Setting } from "obsidian";
import { formatCodeError, formatNumber } from "./format";

/** Asks for a number format code, showing how the cell's value (or a sample) looks in it as it's typed. */
export class NumberFormatModal extends Modal {
	private saved = false;

	constructor(app: App, private code: string, private sample: number, private date1904: boolean, private done: (code: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Custom number format");
		const input = this.contentEl.createEl("input", { cls: "ingot-sheet-name", attr: { type: "text", "aria-label": "Number format", spellcheck: "false" } });
		input.value = this.code;
		const preview = this.contentEl.createDiv({ cls: "ingot-format-preview" });
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const show = () => {
			const why = formatCodeError(input.value);
			error.setText(why ?? "");
			preview.setText(why ? "" : `${this.sample} shows as ${formatNumber(this.sample, input.value, this.date1904)}`);
		};
		const save = () => {
			if (this.saved) return;
			const why = formatCodeError(input.value);
			if (why) {
				error.setText(why);
				return;
			}
			this.saved = true;
			this.close();
			this.done(input.value);
		};
		input.addEventListener("input", show);
		input.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && !evt.isComposing) {
				evt.preventDefault();
				save();
			}
		});
		show();
		buttons(this, save);
		window.setTimeout(() => {
			input.focus();
			input.select();
		}, 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** Asks for any colour: a colour well, and its "#rrggbb" to type or paste. */
export class ColorModal extends Modal {
	private saved = false;

	constructor(app: App, private title: string, private color: string, private done: (color: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.title);
		const row = this.contentEl.createDiv({ cls: "ingot-color-row" });
		const well = row.createEl("input", { attr: { type: "color", "aria-label": "Colour" } });
		const input = row.createEl("input", { cls: "ingot-sheet-name", attr: { type: "text", "aria-label": "Colour as #rrggbb", maxlength: "7", spellcheck: "false" } });
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });
		well.value = input.value = this.color;
		const hex = () => {
			const v = input.value.trim().replace(/^#?/, "#").toLowerCase();
			return /^#[0-9a-f]{6}$/.test(v) ? v : /^#[0-9a-f]{3}$/.test(v) ? `#${[...v.slice(1)].map((c) => c + c).join("")}` : null;
		};
		well.addEventListener("input", () => { input.value = well.value; error.setText(""); });
		input.addEventListener("input", () => {
			const v = hex();
			error.setText("");
			if (v) well.value = v;
		});
		const save = () => {
			if (this.saved) return;
			const v = hex();
			if (!v) {
				error.setText("Type a colour as #rrggbb, like #1f77b4.");
				return;
			}
			this.saved = true;
			this.close();
			this.done(v);
		};
		input.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && !evt.isComposing) {
				evt.preventDefault();
				save();
			}
		});
		buttons(this, save);
		window.setTimeout(() => {
			input.focus();
			input.select();
		}, 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

function buttons(modal: Modal, save: () => void): void {
	new Setting(modal.contentEl)
		.addButton((b) => {
			b.setButtonText("Cancel").onClick(() => modal.close());
			b.buttonEl.type = "button";
		})
		.addButton((b) => {
			b.setButtonText("Save").setCta().onClick(save);
			b.buttonEl.type = "button";
		});
}
