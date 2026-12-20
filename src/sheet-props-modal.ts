import { App, Modal, Setting } from "obsidian";
import { linkTarget } from "./sheet-props";
import type { LinkTarget } from "./sheet-props";

// Excel's own limit on a sheet password.
const MAX_PASSWORD = 255;

/** Protect Sheet: an optional password, typed twice, as Excel asks for it. */
export class ProtectSheetModal extends Modal {
	private saved = false;

	constructor(app: App, private sheet: string, private done: (password: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(`Protect ${this.sheet}`);
		this.contentEl.createEl("p", { text: "Cells stay locked unless their format unlocks them. A password is optional; without one, anyone can unprotect the sheet." });
		const field = (label: string) => this.contentEl.createEl("input", { cls: "ingot-password-input", type: "password", attr: { "aria-label": label, placeholder: label, autocomplete: "new-password", maxlength: String(MAX_PASSWORD) } });
		const first = field("Password (optional)");
		const again = field("Type the password again");
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = () => {
			if (this.saved) return;
			if (first.value !== again.value) {
				error.setText("The passwords don't match.");
				again.select();
				return;
			}
			this.saved = true;
			this.close();
			this.done(first.value);
		};
		for (const input of [first, again]) {
			input.addEventListener("input", () => error.setText(""));
			input.addEventListener("keydown", (evt) => {
				if (evt.key === "Enter" && !evt.isComposing) {
					evt.preventDefault();
					if (input === first) again.focus();
					else save();
				}
			});
		}
		new Setting(this.contentEl)
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Protect").setCta().onClick(save);
				b.buttonEl.type = "button";
			});
		window.setTimeout(() => first.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** Insert Link (or Edit Link): the address, and the text the cell shows. */
export class LinkModal extends Modal {
	private saved = false;

	constructor(app: App, private ref: string, private address: string, private text: string, private sheets: string[], private here: string, private done: (link: LinkTarget, text: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.address ? `Edit link in ${this.ref}` : `Insert link in ${this.ref}`);
		const field = (label: string, value: string) => {
			const input = this.contentEl.createEl("input", { cls: "ingot-sheet-name", attr: { type: "text", "aria-label": label, placeholder: label, spellcheck: "false" } });
			input.value = value;
			return input;
		};
		const address = field("Address: a web page, email, or a cell like Sheet2!A1", this.address);
		const text = field("Text to show (optional)", this.text);
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = () => {
			if (this.saved) return;
			const link = linkTarget(address.value, this.sheets, this.here);
			if (!link) {
				error.setText("Type a web address (https://…), an email address, or a cell, like Sheet2!A1.");
				address.select();
				return;
			}
			this.saved = true;
			this.close();
			this.done(link, text.value);
		};
		for (const input of [address, text]) {
			input.addEventListener("input", () => error.setText(""));
			input.addEventListener("keydown", (evt) => {
				if (evt.key === "Enter" && !evt.isComposing) {
					evt.preventDefault();
					save();
				}
			});
		}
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
			address.focus();
			address.select();
		}, 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
