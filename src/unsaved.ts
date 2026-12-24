// What's being typed in a cell, kept on the device until it's saved, so that it isn't lost when Obsidian is force-quit
// or a phone closes it in the background. Nothing typed in a password-protected file is kept this way.
import type { App } from "obsidian";

export interface Unsaved { sheet: string; ref: string; text: string }
interface Kept extends Unsaved { run: string; at: number }

const KEY = "ingot-unsaved";
/** This run of Obsidian: what it keeps is still being typed, not left behind. */
const RUN = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
/** What's left behind is offered for this long. */
const DAYS = 30;

type Store = Pick<App, "loadLocalStorage" | "saveLocalStorage">;

function all(app: Store): Record<string, Kept> {
	const got: unknown = app.loadLocalStorage(KEY);
	return got && typeof got === "object" ? { ...(got as Record<string, Kept>) } : {};
}

function store(app: Store, list: Record<string, Kept>): void {
	const old = Date.now() - DAYS * 86_400_000;
	for (const [path, k] of Object.entries(list)) if (!(k?.at > old)) delete list[path];
	app.saveLocalStorage(KEY, Object.keys(list).length ? list : null);
}

/** Keeps what's being typed in a file's cell; the file's last one only. */
export function keepUnsaved(app: Store, path: string, u: Unsaved, run = RUN): void {
	store(app, { ...all(app), [path]: { ...u, run, at: Date.now() } });
}

/** Lets go of what was kept for a file; with `u`, only if it's still that. */
export function dropUnsaved(app: Store, path: string, u?: Unsaved): void {
	const list = all(app), k = list[path];
	if (!k || (u && (k.sheet !== u.sheet || k.ref !== u.ref || k.text !== u.text))) return;
	delete list[path];
	store(app, list);
}

/** What an earlier run of Obsidian left unsaved in a file, if anything. */
export function leftUnsaved(app: Store, path: string, run = RUN): Unsaved | null {
	const k = all(app)[path];
	return k && k.run !== run && typeof k.text === "string" ? { sheet: k.sheet, ref: k.ref, text: k.text } : null;
}

/** Carries what's kept over to a renamed file's new path. */
export function renameUnsaved(app: Store, from: string, to: string): void {
	const list = all(app), k = list[from];
	if (!k) return;
	delete list[from];
	store(app, { ...list, [to]: k });
}
