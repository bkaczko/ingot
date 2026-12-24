// Saving over the newest copy of a file: a change from outside Ingot (Sync, another app) that lands while a save is being
// worked out would be written over, so the file is looked at again just before it's written, and the save redone on the
// newer copy when it differs.
import type { TFile, Vault } from "obsidian";

/** FNV-1a over the bytes, with the length: enough to tell one saved copy of a file from another. */
export function fingerprint(bytes: Uint8Array): number {
	let h = 0x811c9dc5 ^ bytes.length;
	for (let i = 0; i < bytes.length; i++) h = Math.imul(h ^ bytes[i]!, 0x01000193);
	return h >>> 0;
}

/** The file isn't as it was when a save of it began. */
export class ChangedMeanwhile extends Error {
	constructor() {
		super("the file kept changing outside Ingot while it was being saved. Try again");
	}
}

const TRIES = 4;

/** Runs a save, and again from the start (after `again`) each time the file changed under it; gives up after a few. */
export async function onNewest<T>(save: () => Promise<T>, again: () => void): Promise<T> {
	for (let n = 1; ; n++) {
		try {
			return await save();
		} catch (e) {
			if (!(e instanceof ChangedMeanwhile)) throw e;
			again();
			if (n === TRIES) throw e;
		}
	}
}

/**
 * The vault, but writing only to a file that still has the fingerprint `was`. `wrote` gets the fingerprint of what's
 * written, not of what's there after: that may already be someone else's.
 */
export function guarded(vault: Vault, was: number, wrote: (now: number) => void): Vault {
	return Object.assign(Object.create(vault) as Vault, {
		modifyBinary: async (file: TFile, data: ArrayBuffer, options?: Parameters<Vault["modifyBinary"]>[2]) => {
			if (fingerprint(new Uint8Array(await vault.readBinary(file))) !== was) throw new ChangedMeanwhile();
			await vault.modifyBinary(file, data, options);
			wrote(fingerprint(new Uint8Array(data)));
		},
	});
}

/** Saves what's still being typed in `views`, and waits for every save under way, however they end. */
export async function settle(views: { finishEdit(): void }[], editor: { idle(): Promise<void>; readonly busy: boolean }): Promise<void> {
	for (const v of views) v.finishEdit();
	// One save can lead to another (cells cut to another sheet).
	do await editor.idle(); while (editor.busy);
}
