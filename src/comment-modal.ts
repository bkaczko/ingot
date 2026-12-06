import { App, Modal, Notice, Setting } from "obsidian";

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

/** Asks for a reply to a threaded comment, and the name to sign it with. Shows the thread so far. */
export class ReplyModal extends Modal {
	private saved = false;

	constructor(app: App, private ref: string, private thread: { author?: string; text: string }[], private author: string, private done: (text: string, author: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(`Reply to the comment on ${this.ref}`);
		const list = this.contentEl.createDiv({ cls: "ingot-thread" });
		for (const t of this.thread) {
			const entry = list.createDiv({ cls: "ingot-thread-entry" });
			if (t.author) entry.createDiv({ cls: "ingot-thread-author", text: t.author });
			entry.createDiv({ text: t.text });
		}
		let name = this.author;
		new Setting(this.contentEl).setName("Your name").addText((t) => {
			t.setValue(name).onChange((v) => (name = v));
			t.inputEl.addClass("ingot-reply-author");
		});
		const area = this.contentEl.createEl("textarea", { cls: "ingot-comment-input", attr: { rows: "4", "aria-label": "Reply" } });
		const save = () => {
			if (this.saved) return;
			if (!name.trim()) {
				new Notice("Add your name: Excel shows it with the reply.");
				return;
			}
			if (!area.value.trim()) return;
			this.saved = true;
			this.close();
			this.done(area.value, name.trim());
		};
		area.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && (evt.metaKey || evt.ctrlKey)) {
				evt.preventDefault();
				save();
			}
		});
		new Setting(this.contentEl)
			.addButton((b) => b.setButtonText("Cancel").onClick(() => this.close()))
			.addButton((b) => b.setButtonText("Reply").setCta().onClick(save));
		window.setTimeout(() => (name ? area : this.contentEl.querySelector<HTMLInputElement>(".ingot-reply-author"))?.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
