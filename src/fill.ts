// What dragging the fill handle puts in the new cells, as Excel's AutoFill does: numbers selected two or more at a time
// continue their trend, a date steps a day, text ending in a number counts up, day and month names carry on, formulas
// move with their cells, and anything else repeats.
import type { CellValue } from "./xlsx";

export interface FillSource {
	value: CellValue;
	/** Without the "=". */
	formula?: string;
	/** The cell's number format, to tell a date from a number. */
	fmt?: string;
	style?: number;
}

export interface FillOut {
	/** A formula, "=..."; or "" with `value` set. */
	input: string;
	value?: CellValue;
	style?: number;
}

const DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const LISTS = [DAYS, DAYS.map((d) => d.slice(0, 3)), MONTHS, MONTHS.map((m) => m.slice(0, 3))];

/** Matches the case a name was typed in: "MON", "mon" or "Mon". */
function sameCase(like: string, word: string): string {
	if (like === like.toUpperCase() && like !== like.toLowerCase()) return word.toUpperCase();
	if (like === like.toLowerCase()) return word.toLowerCase();
	return word;
}

const isDateFormat = (fmt?: string) => !!fmt && /[dmyhs]/i.test(fmt.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "")) && !/^general$/i.test(fmt);

/**
 * The cells `count` steps on from `sources` (in fill order: down or right, or up or left with them reversed), each
 * step `k` (1-based) being the source at (k-1) mod n moved `offset(k)` cells. `move` shifts a formula by that many.
 */
export function fillValues(sources: FillSource[], count: number, move: (formula: string, steps: number) => string): FillOut[] {
	const n = sources.length;
	const out: FillOut[] = [];
	if (!n) return out;
	const numbers = sources.every((s) => !s.formula && typeof s.value === "number");
	// A trend: the least-squares line through the selected numbers (a straight series when they're evenly spaced).
	let trend: ((x: number) => number) | null = null;
	if (numbers && n >= 2) {
		const ys = sources.map((s) => s.value as number);
		const mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n;
		let sxy = 0, sxx = 0;
		ys.forEach((y, x) => { sxy += (x - mx) * (y - my); sxx += (x - mx) ** 2; });
		const b = sxy / sxx, a = my - b * mx;
		trend = (x) => a + b * x;
	} else if (numbers && n === 1 && isDateFormat(sources[0]!.fmt)) {
		const v = sources[0]!.value as number;
		trend = (x) => v + x;
	}
	// Text ending in a number ("Week 1", "Q3"): the number counts on, by the step between the selected ones.
	const parts = sources.map((s) => (!s.formula && typeof s.value === "string" ? /^(.*?)(\d+)$/.exec(s.value) : null));
	const numbered = parts.every((p) => p) && parts.every((p) => p![1] === parts[0]![1]);
	const stepOf = numbered && n >= 2 ? (Number(parts[n - 1]![2]) - Number(parts[0]![2])) / (n - 1) : 1;
	// Day and month names.
	const listed = sources.map((s) => {
		if (s.formula || typeof s.value !== "string") return null;
		for (const list of LISTS) {
			const i = list.findIndex((w) => w.toLowerCase() === (s.value as string).toLowerCase());
			if (i >= 0) return { list, i };
		}
		return null;
	});
	const named = listed.every((l) => l) && listed.every((l) => l!.list === listed[0]!.list);
	const nameStep = named && n >= 2 ? listed[1]!.i - listed[0]!.i : 1;

	for (let k = 1; k <= count; k++) {
		const at = (k - 1) % n, src = sources[at]!, x = n - 1 + k;
		const style = src.style !== undefined ? { style: src.style } : {};
		if (trend) {
			const v = trend(x);
			out.push({ input: "", value: Math.round(v * 1e12) / 1e12, ...style });
		} else if (numbered) {
			const p = parts[n - 1]!;
			const digits = p[2]!;
			const next = Number(digits) + Math.round(stepOf * k);
			// Leading zeros are kept to the same width ("Item 007" → "Item 008").
			const text = digits.startsWith("0") && next >= 0 ? String(next).padStart(digits.length, "0") : String(next);
			out.push({ input: "", value: `${p[1]}${text}`, ...style });
		} else if (named) {
			const last = listed[n - 1]!, len = last.list.length;
			const word = last.list[(((last.i + nameStep * k) % len) + len) % len]!;
			out.push({ input: "", value: sameCase(src.value as string, word), ...style });
		} else if (src.formula) {
			out.push({ input: `=${move(src.formula, x - at)}`, ...style });
		} else {
			out.push({ input: "", value: src.value, ...style });
		}
	}
	return out;
}
