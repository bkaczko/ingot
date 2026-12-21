import { App, Modal, Notice, Setting, setIcon } from "obsidian";

/** Asks for a cell's comment text. `done` gets the text, or nothing when the modal is closed without saving. */
export class CommentModal extends Modal {
	private saved = false;

	constructor(app: App, private ref: string, private text: string, private done: (text: string) => void, private kind: "comment" | "note" = "comment") {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.kind === "note" ? `${this.text ? "Edit" : "New"} note on ${this.ref}` : this.text ? `Edit comment on ${this.ref}` : `Add comment to ${this.ref}`);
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

/** What the thread window can do to one of the thread's comments. */
export interface ThreadActions {
	reply: (text: string, author: string) => void;
	edit: (id: string, text: string) => void;
	remove: (id: string) => void;
}

/** Asks for a reply to a threaded comment, and the name to sign it with. Shows the thread so far, with each comment's
 *  Edit and each reply's Delete (the whole thread is deleted from the cell's menu, as in Excel). With no thread, it
 *  starts one (Excel's New Comment). */
export class ReplyModal extends Modal {
	private saved = false;

	constructor(app: App, private ref: string, private thread: { id?: string; author?: string; text: string }[], private author: string, private actions: ThreadActions) {
		super(app);
	}

	onOpen(): void {
		const fresh = !this.thread.length;
		this.setTitle(fresh ? `New comment on ${this.ref}` : `Reply to the comment on ${this.ref}`);
		const list = this.contentEl.createDiv({ cls: "ingot-thread" });
		for (const t of this.thread) {
			const entry = list.createDiv({ cls: "ingot-thread-entry" });
			const head = entry.createDiv({ cls: "ingot-thread-head" });
			head.createSpan({ cls: "ingot-thread-author", text: t.author ?? "" });
			const id = t.id;
			if (id) {
				const button = (label: string, icon: string, run: () => void) => {
					const b = head.createEl("button", { cls: "clickable-icon ingot-thread-action", attr: { "aria-label": label } });
					setIcon(b, icon);
					b.addEventListener("click", run);
				};
				button("Edit", "pencil", () => {
					this.close();
					new CommentModal(this.app, this.ref, t.text, (text) => {
						if (text.trim()) this.actions.edit(id, text);
					}).open();
				});
				if (t !== this.thread[0]) button("Delete", "trash-2", () => {
					this.close();
					this.actions.remove(id);
				});
			}
			entry.createDiv({ text: t.text });
		}
		let name = this.author;
		new Setting(this.contentEl).setName("Your name").addText((t) => {
			t.setValue(name).onChange((v) => (name = v));
			t.inputEl.addClass("ingot-reply-author");
		});
		const area = this.contentEl.createEl("textarea", { cls: "ingot-comment-input", attr: { rows: "4", "aria-label": fresh ? "Comment" : "Reply" } });
		const save = () => {
			if (this.saved) return;
			if (!name.trim()) {
				new Notice(`Add your name: Excel shows it with the ${fresh ? "comment" : "reply"}.`);
				return;
			}
			if (!area.value.trim()) return;
			this.saved = true;
			this.close();
			this.actions.reply(area.value, name.trim());
		};
		area.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && (evt.metaKey || evt.ctrlKey)) {
				evt.preventDefault();
				save();
			}
		});
		new Setting(this.contentEl)
			.addButton((b) => b.setButtonText("Cancel").onClick(() => this.close()))
			.addButton((b) => b.setButtonText(fresh ? "Post" : "Reply").setCta().onClick(save));
		window.setTimeout(() => (name ? area : this.contentEl.querySelector<HTMLInputElement>(".ingot-reply-author"))?.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
