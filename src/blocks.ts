/** A block of cells. */
interface Block { r1: number; c1: number; r2: number; c2: number }

/** Finds the first of many blocks a cell is in without going through them all: those a few rows tall are kept by row. */
export function blockFinder<T>(blocks: T[], rect: (b: T) => Block): (row: number, col: number, ok?: (b: T) => boolean) => T | undefined {
	const byRow = new Map<number, T[]>(), tall: T[] = [];
	for (const b of blocks) {
		const { r1, r2 } = rect(b);
		if (r2 - r1 >= 64) tall.push(b);
		else for (let r = r1; r <= r2; r++) {
			const row = byRow.get(r);
			if (row) row.push(b);
			else byRow.set(r, [b]);
		}
	}
	return (row, col, ok = () => true) => {
		const has = (b: T) => {
			const at = rect(b);
			return row >= at.r1 && row <= at.r2 && col >= at.c1 && col <= at.c2 && ok(b);
		};
		return byRow.get(row)?.find(has) ?? tall.find(has);
	};
}
