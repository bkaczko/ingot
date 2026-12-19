// Outline groups (Data › Group): rows or columns given a level from 1 to 7, each group with a summary row or column
// next to it whose button collapses the group (hides it) or expands it again.

/** One group: its first and last row (or column), its level, and the row or column holding its button. */
export interface OutlineGroup {
	start: number;
	end: number;
	level: number;
	summary: number;
}

/** Excel's deepest outline level. */
export const MAX_OUTLINE = 7;

/**
 * Every group, from each line's level: a group at level L is a run of lines at level L or deeper. Its summary is the
 * line after it, or before it when summaries sit above (or left).
 */
export function outlineGroups(levels: Map<number, number>, above = false): OutlineGroup[] {
	const lines = [...levels.keys()].filter((k) => (levels.get(k) ?? 0) > 0).sort((a, b) => a - b);
	const out: OutlineGroup[] = [];
	for (let level = 1; level <= MAX_OUTLINE; level++) {
		let start = -1, prev = -1;
		const close = () => {
			if (start > 0) out.push({ start, end: prev, level, summary: above ? start - 1 : prev + 1 });
			start = -1;
		};
		for (const k of lines) {
			if ((levels.get(k) ?? 0) < level) continue;
			if (start > 0 && k !== prev + 1) close();
			if (start < 0) start = k;
			prev = k;
		}
		close();
	}
	return out.filter((g) => g.summary >= 1);
}

/** The groups whose button is on each summary line, the innermost first (groups can end at the same line). */
export function groupBySummary(groups: OutlineGroup[]): Map<number, OutlineGroup[]> {
	const out = new Map<number, OutlineGroup[]>();
	for (const g of groups) out.set(g.summary, [...(out.get(g.summary) ?? []), g]);
	for (const list of out.values()) list.sort((a, b) => b.level - a.level);
	return out;
}

/**
 * Which of the groups sharing a summary line its button works, and whether that collapses it: the innermost one still
 * open (so pressing again collapses the next one out), or, with all of them shut, the outermost, expanded.
 */
export function summaryButton(list: OutlineGroup[], shut: (g: OutlineGroup) => boolean): { group: OutlineGroup; collapse: boolean } {
	const open = list.find((g) => !shut(g));
	return open ? { group: open, collapse: true } : { group: list[list.length - 1]!, collapse: false };
}

/**
 * What collapsing or expanding a group hides and shows. Expanding shows its lines, except those in a group inside it
 * that's collapsed itself, as Excel does.
 */
export function toggleGroup(group: OutlineGroup, groups: OutlineGroup[], collapsed: Set<number>, collapse: boolean): { hide: number[]; show: number[] } {
	const lines = Array.from({ length: group.end - group.start + 1 }, (_, i) => group.start + i);
	if (collapse) return { hide: lines, show: [] };
	// (A group sharing this one's summary line is opened with it: the file can't tell them apart there.)
	const inner = groups.filter((g) => g.level > group.level && g.start >= group.start && g.end <= group.end && g.summary !== group.summary && collapsed.has(g.summary));
	const shut = new Set(inner.flatMap((g) => Array.from({ length: g.end - g.start + 1 }, (_, i) => g.start + i)));
	return { hide: [], show: lines.filter((k) => !shut.has(k)) };
}
