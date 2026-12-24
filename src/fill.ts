// What dragging the fill handle puts in the new cells, as Excel's AutoFill does: numbers selected two or more at a time
// continue their trend, a date steps a day (or by the months between those selected), a time an hour, text ending in a
// number counts on, day and month names carry on, formulas move with their cells, and anything else repeats. Filled up
// or left, they all count back.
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

/** Whether a date format shows only a time, whose "m" is minutes: "h:mm", "[h]:mm:ss", "mm:ss". */
function isTimeFormat(fmt?: string): boolean {
	if (!isDateFormat(fmt)) return false;
	const plain = fmt!.replace(/"[^"]*"|\\.|am\/pm|a\/p/gi, "").replace(/\[([hms]+)\]/gi, "$1").replace(/\[[^\]]*\]/g, "");
	return !/[dy]/i.test(plain) && !/m/i.test(plain.replace(/h+[^a-z]*m+|m+[^a-z]*s+/gi, ""));
}

/** Dates a whole number of months apart, on the same day or all at their month's end, carried on by month; else null. */
function byMonth(dates: number[], date1904: boolean): ((x: number) => number) | null {
	// Excel's calendar has a 29 February 1900, which a real one doesn't.
	if (dates.length < 2 || dates.some((d) => d < (date1904 ? 0 : 61))) return null;
	const zero = date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
	const parts = dates.map((d) => {
		const t = new Date(zero + Math.floor(d) * 86400000);
		return { month: t.getUTCFullYear() * 12 + t.getUTCMonth(), day: t.getUTCDate(), time: d - Math.floor(d) };
	});
	const length = (month: number) => new Date(Date.UTC(Math.floor(month / 12), (month % 12) + 1, 0)).getUTCDate();
	const [a, b] = [parts[0]!, parts[1]!];
	const step = b.month - a.month;
	if (!step || parts.some((p, i) => p.month !== a.month + step * i || Math.abs(p.time - a.time) > 1e-9)) return null;
	const same = parts.every((p) => p.day === a.day);
	if (!same && !parts.every((p) => p.day === length(p.month))) return null;
	return (x) => {
		const month = a.month + step * x;
		const day = same ? Math.min(a.day, length(month)) : length(month);
		return (Date.UTC(Math.floor(month / 12), month % 12, day) - zero) / 86400000 + a.time;
	};
}

/** The rows from `r1` to `r2` that `skip` leaves, as runs of rows next to each other. */
export function runsOf(r1: number, r2: number, skip: (row: number) => boolean): { r1: number; r2: number }[] {
	const out: { r1: number; r2: number }[] = [];
	for (let row = r1; row <= r2; row++) {
		if (skip(row)) continue;
		const last = out.at(-1);
		if (last?.r2 === row - 1) last.r2 = row;
		else out.push({ r1: row, r2: row });
	}
	return out;
}

/**
 * The cells `count` steps on from `sources` (in fill order: down or right, or up or left with them reversed), each
 * step `k` (1-based) being the source at (k-1) mod n moved `offset(k)` cells. `move` shifts a formula by that many
 * from the source it's in, the `from`th.
 * `back`: they're filled up or left, so one cell alone counts down.
 */
export function fillValues(sources: FillSource[], count: number, move: (formula: string, steps: number, from: number) => string, { back = false, date1904 = false } = {}): FillOut[] {
	const n = sources.length;
	const one = back ? -1 : 1;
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
		trend = (sources.every((s) => isDateFormat(s.fmt)) ? byMonth(ys, date1904) : null) ?? ((x) => a + b * x);
	} else if (numbers && n === 1 && isDateFormat(sources[0]!.fmt)) {
		const v = sources[0]!.value as number;
		// Before midnight comes the evening before, not a negative time, which can't be shown.
		if (isTimeFormat(sources[0]!.fmt)) trend = (x) => { const t = v + one * x / 24; return t < 0 ? t - Math.floor(t) : t; };
		else trend = (x) => v + one * x;
	}
	// Text ending in a number ("Week 1", "Q3"): the number counts on, by the step between the selected ones.
	const parts = sources.map((s) => (!s.formula && typeof s.value === "string" ? /^(.*?)(\d+)$/.exec(s.value) : null));
	const numbered = parts.every((p) => p) && parts.every((p) => p![1] === parts[0]![1]);
	// Exact, however long the number is (an account or tracking number).
	const nums = numbered ? parts.map((p) => BigInt(p![2]!)) : [];
	const gap = nums.length > 1 ? nums[n - 1]! - nums[0]! : BigInt(one), gaps = BigInt(Math.max(1, n - 1));
	const step = (k: number) => (gap % gaps === 0n ? (gap / gaps) * BigInt(k) : BigInt(Math.round((Number(gap) / Number(gaps)) * k)));
	// Quarters go round: Q4, then Q1.
	const quarter = numbered && /^(?:q|qtr|quarter)\s?$/i.test(parts[0]![1]!) && parts.every((p) => /^[1-4]$/.test(p![2]!));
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
	const nameStep = named && n >= 2 ? listed[1]!.i - listed[0]!.i : one;

	for (let k = 1; k <= count; k++) {
		const at = (k - 1) % n, src = sources[at]!, x = n - 1 + k;
		const style = src.style !== undefined ? { style: src.style } : {};
		if (trend) {
			const v = trend(x);
			out.push({ input: "", value: Math.round(v * 1e12) / 1e12, ...style });
		} else if (numbered) {
			const p = parts[n - 1]!;
			const digits = p[2]!;
			let next = BigInt(digits) + step(k);
			if (quarter) next = (((next - 1n) % 4n) + 4n) % 4n + 1n;
			// Past zero, Excel counts up again: "Item 1", "Item 0", "Item 1".
			if (next < 0n) next = -next;
			// Leading zeros are kept to the same width ("Item 007" → "Item 008").
			const text = digits.startsWith("0") ? String(next).padStart(digits.length, "0") : String(next);
			out.push({ input: "", value: `${p[1]}${text}`, ...style });
		} else if (named) {
			const last = listed[n - 1]!, len = last.list.length;
			const word = last.list[(((last.i + nameStep * k) % len) + len) % len]!;
			out.push({ input: "", value: sameCase(src.value as string, word), ...style });
		} else if (src.formula) {
			out.push({ input: `=${move(src.formula, x - at, at)}`, ...style });
		} else {
			out.push({ input: "", value: src.value, ...style });
		}
	}
	return out;
}
