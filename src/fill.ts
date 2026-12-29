// What dragging the fill handle puts in the new cells, as Excel's AutoFill does: numbers selected two or more at a time
// continue their trend (one counts on when something else is selected with it), a date steps a day (or by the months between those selected), a time an hour, text ending in a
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
	/** A picture in the cell, or a linked data type (Cell.vm). */
	vm?: string;
}

export interface FillOut {
	/** A formula, "=..."; or "" with `value` set. */
	input: string;
	value?: CellValue;
	style?: number;
	vm?: string;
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
export function isTimeFormat(fmt?: string): boolean {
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

/** What sort of series a cell can be part of, if any: numbers, dates, text ending in a number after the same words, or a list of names. */
function kindOf(s: FillSource): string | null {
	if (s.formula) return null;
	if (typeof s.value === "number") return isDateFormat(s.fmt) ? "date" : "number";
	if (typeof s.value !== "string") return null;
	const numbered = /^(.*?)\d+$/.exec(s.value);
	if (numbered) return `text ${numbered[1]}`;
	const list = LISTS.findIndex((l) => l.some((w) => w.toLowerCase() === (s.value as string).toLowerCase()));
	return list < 0 ? null : `list ${list}`;
}

/** The value `x` steps along a series from the first of `sources`, all of one kind. */
function seriesOf(sources: FillSource[], kind: string, one: number, date1904: boolean): (x: number) => CellValue {
	const n = sources.length;
	if (kind === "number" || kind === "date") {
		const ys = sources.map((s) => s.value as number);
		// Without the noise of the arithmetic, however large or small the numbers are.
		const size = (v: number) => (v ? Math.floor(Math.log10(Math.abs(v))) : -Infinity), most = Math.max(...ys.map(size));
		const round = (v: number) => { const at = Math.max(most, size(v)); return at === -Infinity ? v : Number(v.toFixed(Math.min(100, Math.max(0, 14 - at)))); };
		if (n === 1) {
			const v = ys[0]!;
			// Before midnight comes the evening before, not a negative time, which can't be shown.
			if (isTimeFormat(sources[0]!.fmt)) return (x) => { const t = v + one * x / 24; return round(t < 0 ? t - Math.floor(t) : t); };
			return (x) => round(v + one * x);
		}
		// A trend: the least-squares line through the selected numbers (a straight series when they're evenly spaced).
		const mx = (n - 1) / 2, my = ys.reduce((a, b) => a + b, 0) / n;
		let sxy = 0, sxx = 0;
		ys.forEach((y, x) => { sxy += (x - mx) * (y - my); sxx += (x - mx) ** 2; });
		const b = sxy / sxx, a = my - b * mx;
		// Evenly spaced numbers go on by their step without its noise, which would show many cells on.
		const step = Number(b.toFixed(Math.min(100, Math.max(0, 14 - most))));
		const even = ys.every((y, x) => round(ys[0]! + step * x) === round(y));
		const line = (kind === "date" ? byMonth(ys, date1904) : null) ?? ((x: number) => (even ? ys[0]! + step * x : a + b * x));
		return (x) => round(line(x));
	}
	const words = sources.map((s) => s.value as string);
	if (kind.startsWith("list")) {
		const list = LISTS[Number(kind.slice(5))]!;
		const at = words.map((w) => list.findIndex((l) => l.toLowerCase() === w.toLowerCase()));
		const step = n >= 2 ? at[1]! - at[0]! : one, last = at[n - 1]!;
		return (x) => sameCase(words[x % n]!, list[(((last + step * (x - n + 1)) % list.length) + list.length) % list.length]!);
	}
	// Text ending in a number ("Week 1", "Q3"): the number counts on, by the step between the selected ones.
	const parts = words.map((w) => /^(.*?)(\d+)$/.exec(w)!);
	// Exact, however long the number is (an account or tracking number).
	const nums = parts.map((p) => BigInt(p[2]!));
	const gap = n > 1 ? nums[n - 1]! - nums[0]! : BigInt(one), gaps = BigInt(Math.max(1, n - 1));
	const step = (k: number) => (gap % gaps === 0n ? (gap / gaps) * BigInt(k) : BigInt(Math.round((Number(gap) / Number(gaps)) * k)));
	// Quarters go round: Q4, then Q1.
	const quarter = /^(?:q|qtr|quarter)\s?$/i.test(parts[0]![1]!) && parts.every((p) => /^[1-4]$/.test(p[2]!));
	const [, before, digits] = parts[n - 1]!;
	return (x) => {
		let next = nums[n - 1]! + step(x - n + 1);
		if (quarter) next = (((next - 1n) % 4n) + 4n) % 4n + 1n;
		// Past zero, Excel counts up again: "Item 1", "Item 0", "Item 1".
		if (next < 0n) next = -next;
		// Leading zeros are kept to the same width ("Item 007" → "Item 008").
		return `${before}${digits!.startsWith("0") ? String(next).padStart(digits!.length, "0") : String(next)}`;
	};
}

/**
 * The cells `count` steps on from `sources` (in fill order: down or right, or up or left with them reversed), each
 * step `k` (1-based) being the source at (k-1) mod n. `move` shifts a formula by that many from the source it's in, the
 * `from`th. Cells of one kind next to each other are a series of their own, the others among them going round:
 * 1, 2, "x" gives 3, 4, "x".
 * `back`: they're filled up or left, so one cell alone counts down. `beside`: for a line of one cell, the cells next to
 * it in the selection (none given when it's all that's selected). Two of a kind side by side repeat, as in Excel, and a
 * number counts on only beside something else.
 */
export function fillValues(sources: FillSource[], count: number, move: (formula: string, steps: number, from: number) => string, { back = false, date1904 = false, beside }: { back?: boolean; date1904?: boolean; beside?: FillSource[] } = {}): FillOut[] {
	const n = sources.length;
	const out: FillOut[] = [];
	if (!n) return out;
	const kinds = sources.map(kindOf);
	if (n === 1 && (beside ? beside.some((b) => kindOf(b) === kinds[0]) : kinds[0] === "number")) kinds[0] = null;
	const runs: ({ from: number; length: number; at: (x: number) => CellValue } | null)[] = [];
	for (let i = 0; i < n;) {
		const kind = kinds[i]!;
		let to = i + 1;
		while (kind && kinds[to] === kind) to++;
		const run = kind ? { from: i, length: to - i, at: seriesOf(sources.slice(i, to), kind, back ? -1 : 1, date1904) } : null;
		for (; i < to; i++) runs.push(run);
	}
	for (let k = 1; k <= count; k++) {
		const at = (k - 1) % n, src = sources[at]!, run = runs[at];
		const style = src.style !== undefined ? { style: src.style } : {};
		if (run) out.push({ input: "", value: run.at((Math.floor((k - 1) / n) + 1) * run.length + at - run.from), ...style });
		else if (src.formula) out.push({ input: `=${move(src.formula, n - 1 + k - at, at)}`, ...style });
		else out.push({ input: "", value: src.value, ...style, ...(src.vm ? { vm: src.vm } : {}) });
	}
	return out;
}
