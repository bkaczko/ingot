import { App, Modal, Setting } from "obsidian";

/** Excel refuses longer passwords. */
const MAX_LENGTH = 255;

/**
 * Asks for a workbook's new password, typed twice, or (when it has one) whether to remove it. `done` gets the new
 * password, or "" to remove it; it isn't called when the window is closed.
 */
export class PasswordModal extends Modal {
	private finished = false;

	constructor(app: App, private name: string, private hasPassword: boolean, private done: (password: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.hasPassword ? `Change the password for ${this.name}` : `Set a password for ${this.name}`);
		const field = (label: string) => this.contentEl.createEl("input", {
			cls: "ingot-password-input",
			type: "password",
			attr: { "aria-label": label, placeholder: label, autocomplete: "new-password", maxlength: String(MAX_LENGTH) },
		});
		const first = field("New password");
		const second = field("Type it again");
		const note = this.contentEl.createDiv({
			cls: "ingot-password-note",
			text: "Excel and LibreOffice ask for it to open the workbook. If it's forgotten, the workbook can't be opened, by Ingot or anyone.",
		});
		const finish = (password: string) => {
			if (this.finished) return;
			this.finished = true;
			this.close();
			this.done(password);
		};
		const save = () => {
			if (!first.value) {
				note.setText("Type a password, or close this window to leave things as they are.");
				note.addClass("mod-warning");
				first.focus();
			} else if (first.value !== second.value) {
				note.setText("The two passwords don't match. Passwords are case-sensitive.");
				note.addClass("mod-warning");
				second.focus();
			} else finish(first.value);
		};
		for (const input of [first, second]) {
			input.addEventListener("keydown", (evt) => {
				if (evt.key !== "Enter") return;
				evt.preventDefault();
				if (input === first && !second.value) second.focus();
				else save();
			});
		}
		const buttons = new Setting(this.contentEl);
		// mod-warning is what setWarning sets; setDestructive, which replaces it, needs a newer Obsidian than Ingot supports.
		if (this.hasPassword) buttons.addButton((b) => b.setButtonText("Remove password").onClick(() => finish("")).buttonEl.addClass("mod-warning"));
		buttons
			.addButton((b) => b.setButtonText("Cancel").onClick(() => this.close()))
			.addButton((b) => b.setButtonText("Save").setCta().onClick(save));
		window.setTimeout(() => first.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** Asks for a protected sheet's password, to unprotect it. `check` says whether it's right; the window stays open until it is. */
export class SheetPasswordModal extends Modal {
	constructor(app: App, private sheet: string, private check: (password: string) => boolean, private done: () => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(`Unprotect ${this.sheet}`);
		const input = this.contentEl.createEl("input", { cls: "ingot-password-input", type: "password", attr: { "aria-label": "Password", placeholder: "Password", autocomplete: "off", maxlength: String(MAX_LENGTH) } });
		const note = this.contentEl.createDiv({ cls: "ingot-password-note", text: "The password the sheet was protected with. Passwords are case-sensitive." });
		const submit = () => {
			if (this.check(input.value)) {
				this.close();
				this.done();
				return;
			}
			note.setText("That password isn't right. Passwords are case-sensitive.");
			note.addClass("mod-warning");
			input.select();
		};
		input.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter") {
				evt.preventDefault();
				submit();
			}
		});
		new Setting(this.contentEl).addButton((b) => b.setButtonText("Unprotect").setCta().onClick(submit));
		window.setTimeout(() => input.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
