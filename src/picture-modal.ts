import { App, FuzzySuggestModal, TFile } from "obsidian";

/** The kinds of picture Insert picture puts in a workbook, as Excel keeps them. */
export const PICTURE_EXTENSIONS = ["png", "jpg", "jpeg", "gif"];

/** Insert picture: a picture from the vault, found by typing part of its name. */
export class PicturePickModal extends FuzzySuggestModal<TFile> {
	constructor(app: App, private onPick: (file: TFile) => void) {
		super(app);
		this.setPlaceholder("Pick a picture to insert (.png, .jpg or .gif)");
		this.emptyStateText = "No .png, .jpg or .gif pictures in this vault.";
	}

	getItems(): TFile[] {
		return this.app.vault.getFiles().filter((f) => PICTURE_EXTENSIONS.includes(f.extension.toLowerCase()));
	}

	getItemText(file: TFile): string {
		return file.path;
	}

	onChooseItem(file: TFile): void {
		this.onPick(file);
	}
}
