import { App, Modal, Setting } from "obsidian";

/** Asks for a sheet's name. `check` says what's wrong with one, or null; `done` gets the name it was given. */
export class SheetNameModal extends Modal {
	private saved = false;

	constructor(app: App, private title: string, private name: string, private check: (name: string) => string | null, private done: (name: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.title);
		const input = this.contentEl.createEl("input", { cls: "ingot-sheet-name", attr: { type: "text", "aria-label": "Sheet name", maxlength: "31" } });
		input.value = this.name;
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = () => {
			if (this.saved) return;
			const why = this.check(input.value.trim());
			if (why) {
				error.setText(why);
				return;
			}
			this.saved = true;
			this.close();
			this.done(input.value.trim());
		};
		input.addEventListener("input", () => error.setText(""));
		input.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && !evt.isComposing) {
				evt.preventDefault();
				save();
			}
		});
		new Setting(this.contentEl)
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Save").setCta().onClick(save);
				b.buttonEl.type = "button";
			});
		window.setTimeout(() => {
			input.focus();
			input.select();
		}, 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** Asks before something is done: `done` runs only on the button that does it. */
export class ConfirmModal extends Modal {
	constructor(app: App, private title: string, private text: string, private action: string, private done: () => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.title);
		this.contentEl.createEl("p", { text: this.text });
		new Setting(this.contentEl)
			.addButton((b) => b.setButtonText("Cancel").onClick(() => this.close()))
			// Red, as setWarning made it: setDestructive, which replaces that, needs Obsidian 1.13 and Ingot runs from 1.8.7.
			.addButton((b) => {
				b.buttonEl.addClass("mod-warning");
				b.setButtonText(this.action).onClick(() => {
					this.close();
					this.done();
				});
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
