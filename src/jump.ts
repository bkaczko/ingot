// Ctrl+arrow (Cmd+arrow on a Mac), as in Excel: to the edge of the block of filled cells, or on to the next one.

/**
 * Where Ctrl+arrow goes from (row, col) by (dRow, dCol): along filled cells to the last of them; from an empty cell, or
 * from the last filled one, on to the next filled cell, or to the sheet's edge (`rows`, `cols`) when there's none.
 * Hidden rows and columns are passed over, as Excel does.
 */
export function jump(filled: (row: number, col: number) => boolean, row: number, col: number, dRow: number, dCol: number, rows: number, cols: number, hidden?: { rows?: Set<number>; cols?: Set<number> }): [number, number] {
	const inside = (r: number, c: number) => r >= 1 && c >= 1 && r <= rows && c <= cols;
	const step = (r: number, c: number): [number, number] | null => {
		do {
			r += dRow;
			c += dCol;
		} while (inside(r, c) && ((dRow && hidden?.rows?.has(r)) || (dCol && hidden?.cols?.has(c))));
		return inside(r, c) ? [r, c] : null;
	};
	let at: [number, number] = [row, col];
	let next = step(row, col);
	if (!next) return at;
	if (filled(row, col) && filled(...next)) {
		// Along the block to its last filled cell.
		while (next && filled(...next)) {
			at = next;
			next = step(...next);
		}
		return at;
	}
	// On to the next filled cell, or the edge.
	while (next) {
		at = next;
		if (filled(...next)) return at;
		next = step(...next);
	}
	return at;
}

/**
 * Double-click on the fill handle, as in Excel: how far down the selection (rows r1-r2, columns c1-c2) fills. It goes
 * as far as the filled cells in the column beside it (the left one, else the right one) reach, and stops before
 * anything already in the way below it. Null when there's nothing to go by.
 */
export function fillDownTo(filled: (row: number, col: number) => boolean, sel: { r1: number; c1: number; r2: number; c2: number }, rows: number): number | null {
	const beside = [sel.c1 - 1, sel.c2 + 1].find((c) => c >= 1 && filled(sel.r2 + 1, c));
	if (beside === undefined) return null;
	let end = sel.r2;
	while (end < rows && filled(end + 1, beside)) {
		let blocked = false;
		for (let c = sel.c1; c <= sel.c2 && !blocked; c++) blocked = filled(end + 1, c);
		if (blocked) break;
		end++;
	}
	return end > sel.r2 ? end : null;
}
