// Which sheet a tab shows once the file has changed under it.

interface Named {
	name: string;
	hidden?: boolean;
}

/**
 * Where the sheet at `index` of `were` is among the file's sheets now (`are`): by its name, or at its own place when
 * only its name changed. `gone` when it was deleted, with the nearest sheet that isn't hidden to show instead.
 */
export function sheetAfter(were: Named[], are: Named[], index: number): { index: number; gone: boolean } {
	const name = were[index]?.name;
	if (name === undefined) return { index, gone: false };
	const at = are.findIndex((s) => s.name === name);
	if (at >= 0) return { index: at, gone: false };
	const there = are[index];
	if (there && were.length === are.length && !were.some((s) => s.name === there.name)) return { index, gone: false };
	const last = Math.max(0, are.length - 1), near = Math.min(index, last);
	for (let d = 0; d <= last; d++) for (const i of [near + d, near - d]) if (are[i] && !are[i].hidden) return { index: i, gone: true };
	return { index: near, gone: true };
}
