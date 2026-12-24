// What the rule window shows of a conditional formatting rule from a file, kept apart from the window so it can be tested.
import type { ConditionLook, Stop } from "./rules";
import type { CondRule } from "./cond";

export type RuleKind = "cellIs" | "text" | "expression" | "top" | "bottom" | "above" | "below" | "duplicateValues" | "uniqueValues" | "containsBlanks" | "notContainsBlanks" | "containsErrors" | "notContainsErrors" | "colorScale2" | "colorScale3" | "dataBar" | "timePeriod" | "iconSet";

/** Excel's "A date occurring" choices. */
export const PERIODS: [string, string][] = [["yesterday", "Yesterday"], ["today", "Today"], ["tomorrow", "Tomorrow"], ["last7Days", "In the last 7 days"], ["lastWeek", "Last week"], ["thisWeek", "This week"], ["nextWeek", "Next week"], ["lastMonth", "Last month"], ["thisMonth", "This month"], ["nextMonth", "Next month"]];

/** Excel's icon sets (2007's, then the three Excel 2010 added), by how many icons. */
export const ICON_SETS: [string, string][] = [
	["3Arrows", "3 arrows (coloured)"], ["3ArrowsGray", "3 arrows (grey)"], ["3TrafficLights1", "3 traffic lights"], ["3TrafficLights2", "3 traffic lights (rimmed)"], ["3Signs", "3 signs"],
	["3Symbols", "3 symbols (circled)"], ["3Symbols2", "3 symbols"], ["3Flags", "3 flags"], ["4Arrows", "4 arrows (coloured)"], ["4ArrowsGray", "4 arrows (grey)"], ["4RedToBlack", "Red to black"],
	["4Rating", "4 ratings"], ["4TrafficLights", "4 traffic lights"], ["5Arrows", "5 arrows (coloured)"], ["5ArrowsGray", "5 arrows (grey)"], ["5Rating", "5 ratings"], ["5Quarters", "5 quarters"],
	["3Stars", "3 stars"], ["3Triangles", "3 triangles"], ["5Boxes", "5 boxes"],
];

/** Where icons start by default, as Excel's: percentages splitting the values evenly. */
export const iconStops = (set: string): Stop[] => {
	const n = Number(set[0]);
	return Array.from({ length: n }, (_, i) => ({ type: "percent", val: String(Math.round((i * 100) / n)) }));
};

/** The kinds of stop the rule window offers; the lowest and highest values only at the ends. */
export const STOP_KINDS: [string, string][] = [["min", "Lowest value"], ["max", "Highest value"], ["num", "Number"], ["percent", "Percent"], ["percentile", "Percentile"], ["formula", "Formula"]];

/** A rule as the rule window shows it, to edit. */
export interface ConditionDraft {
	kind: RuleKind;
	operator?: string;
	textOp?: "containsText" | "notContainsText" | "beginsWith" | "endsWith";
	value1?: string;
	value2?: string;
	rank?: string;
	percent?: boolean;
	look?: ConditionLook;
	colors?: string[];
	bar?: string;
	period?: string;
	iconSet?: string;
	reverse?: boolean;
	iconOnly?: boolean;
	/** The icon at each stop, lowest first, where it isn't the set's own. */
	icons?: ({ set: string; id: number } | null)[];
	/** For "above" and "below": "equal" counts the average itself, "1", "2"… is that many standard deviations away. */
	edge?: string;
	/** A scale's, a bar's or an icon set's stops, values as typed ("=$B$1" for a formula). */
	stops?: Stop[];
	/** The rule's format has parts the window doesn't show (a border, a number format…), which it keeps. */
	keepsFormat?: boolean;
}

/** A rule from the file as the rule window shows it, or null when the window can't show all of it: those are edited
 *  in Excel. `value` writes a stored formula as typed. */
export function conditionDraft(rule: CondRule, look: ConditionLook | undefined, value: (formula: string) => string, number: (text: string) => string = (t) => t): ConditionDraft | null {
	const kinds = STOP_KINDS.map(([k]) => k);
	/** Stops as the window shows them, or null for a kind it doesn't offer (or the lowest or highest value out of place). */
	const stops = (cfvo: { type: string; val?: string }[]): Stop[] | null => {
		const out = cfvo.map((c, i) => {
			const end = i === 0 ? "min" : i === cfvo.length - 1 ? "max" : "";
			if (!kinds.includes(c.type) || ((c.type === "min" || c.type === "max") && c.type !== end)) return null;
			return c.type === "min" || c.type === "max" ? { type: c.type } : { type: c.type, val: c.type === "formula" ? value(c.val ?? "") : number(c.val ?? "") };
		});
		return out.every((x) => x) ? (out as Stop[]) : null;
	};
	switch (rule.type) {
		case "cellIs":
			if (!rule.operator || !rule.formulas.length) return null;
			return { kind: "cellIs", operator: rule.operator, value1: value(rule.formulas[0]!), value2: rule.formulas[1] !== undefined ? value(rule.formulas[1]) : "", look };
		case "containsText": case "notContainsText": case "beginsWith": case "endsWith":
			return rule.text === undefined ? null : { kind: "text", textOp: rule.type, value1: rule.text, look };
		case "expression":
			return rule.formulas[0] === undefined ? null : { kind: "expression", value1: value(rule.formulas[0]), look };
		case "top10":
			return { kind: rule.bottom ? "bottom" : "top", rank: String(rule.rank ?? 10), percent: !!rule.percent, look };
		case "aboveAverage":
			return rule.equalAverage && rule.stdDev ? null : { kind: rule.aboveAverage === false ? "below" : "above", edge: rule.equalAverage ? "equal" : rule.stdDev ? String(rule.stdDev) : "", look };
		case "duplicateValues": case "uniqueValues": case "containsBlanks": case "notContainsBlanks": case "containsErrors": case "notContainsErrors":
			return { kind: rule.type, look };
		case "colorScale": {
			const st = rule.scale && rule.scale.cfvo.length === rule.scale.colors.length ? stops(rule.scale.cfvo) : null;
			if (!st || !rule.scale) return null;
			if (st.length === 2) return { kind: "colorScale2", colors: [rule.scale.colors[0]!, "#ffeb84", rule.scale.colors[1]!], stops: [st[0]!, { type: "percentile", val: "50" }, st[1]!] };
			return st.length === 3 ? { kind: "colorScale3", colors: [...rule.scale.colors], stops: st } : null;
		}
		case "dataBar": {
			const st = rule.bar && rule.bar.cfvo.length === 2 ? stops(rule.bar.cfvo) : null;
			return st && rule.bar ? { kind: "dataBar", bar: rule.bar.color, stops: st } : null;
		}
		case "timePeriod":
			return PERIODS.some(([p]) => p === rule.timePeriod) ? { kind: "timePeriod", period: rule.timePeriod, look } : null;
		case "iconSet": {
			const s = rule.icons;
			if (!s || !ICON_SETS.some(([k]) => k === s.set) || s.cfvo.length !== Number(s.set[0]) || (s.custom && s.custom.length !== s.cfvo.length)) return null;
			// The lowest icon has everything under the others, whatever its own stop says.
			const st = s.cfvo.map((c, i): Stop | null => {
				if (!i) return { type: "percent", val: "0" };
				if (!kinds.includes(c.type)) return null;
				const val = c.type === "min" || c.type === "max" ? {} : { val: c.type === "formula" ? value(c.val ?? "") : number(c.val ?? "") };
				return { type: c.type, ...val, ...(c.gte ? {} : { gt: true }) };
			});
			if (!st.every((x): x is Stop => !!x)) return null;
			return { kind: "iconSet", iconSet: s.set, reverse: s.reverse && !s.custom, iconOnly: !s.showValue, stops: st, ...(s.custom ? { icons: s.custom.map((c) => ({ ...c })) } : {}) };
		}
		default:
			return null;
	}
}
