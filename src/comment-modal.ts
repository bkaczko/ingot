import { App, Modal, Setting } from "obsidian";

/** Asks for a cell's comment text. `done` gets the text, or nothing when the modal is closed without saving. */
export class CommentModal extends Modal {
	private saved = false;

	constructor(app: App, private ref: string, private text: string, private done: (text: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.text ? `Edit comment on ${this.ref}` : `Add comment to ${this.ref}`);
		const area = this.contentEl.createEl("textarea", { cls: "ingot-comment-input", attr: { rows: "5", "aria-label": "Comment" } });
		area.value = this.text;
		const save = () => {
			if (this.saved) return;
			this.saved = true;
			this.close();
			this.done(area.value);
		};
		// Mod+Enter saves; Enter alone starts a new line, as in Excel's notes.
		area.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && (evt.metaKey || evt.ctrlKey)) {
				evt.preventDefault();
				save();
			}
		});
		new Setting(this.contentEl)
			.addButton((b) => b.setButtonText("Cancel").onClick(() => this.close()))
			.addButton((b) => b.setButtonText("Save").setCta().onClick(save));
		window.setTimeout(() => area.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
