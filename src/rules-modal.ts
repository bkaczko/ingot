// Windows for names, data validation, conditional formatting and table names.
import { App, Modal, Setting } from "obsidian";
import type { ConditionLook, ConditionSpec, ValidationSpec } from "./rules";
import type { CondRule } from "./cond";

function buttons(el: HTMLElement, close: () => void, save: () => void, extra?: { text: string; run: () => void }): void {
	const s = new Setting(el);
	if (extra) s.addButton((b) => {
		b.buttonEl.addClass("mod-warning");
		b.setButtonText(extra.text).onClick(extra.run);
		b.buttonEl.type = "button";
	});
	s.addButton((b) => {
		b.setButtonText("Cancel").onClick(close);
		b.buttonEl.type = "button";
	}).addButton((b) => {
		b.setButtonText("Save").setCta().onClick(save);
		b.buttonEl.type = "button";
	});
}

function textInput(s: Setting, value: string, label: string, onChange: (v: string) => void, placeholder = ""): HTMLInputElement {
	let el!: HTMLInputElement;
	s.addText((t) => {
		t.setValue(value).setPlaceholder(placeholder).onChange(onChange);
		t.inputEl.setAttr("aria-label", label);
		t.inputEl.spellcheck = false;
		el = t.inputEl;
	});
	return el;
}

/** Asks for one line of text, like a table's name. `check` says what's wrong with it, or null. */
export class TextModal extends Modal {
	private saved = false;

	constructor(app: App, private title: string, private label: string, private value: string, private check: (v: string) => string | null, private done: (v: string) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.title);
		const input = this.contentEl.createEl("input", { cls: "ingot-sheet-name", attr: { type: "text", "aria-label": this.label, spellcheck: "false" } });
		input.value = this.value;
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = () => {
			if (this.saved) return;
			const why = this.check(input.value.trim());
			if (why) {
				error.setText(why);
				return;
			}
			this.saved = true;
			this.close();
			this.done(input.value.trim());
		};
		input.addEventListener("input", () => error.setText(""));
		input.addEventListener("keydown", (evt) => {
			if (evt.key === "Enter" && !evt.isComposing) {
				evt.preventDefault();
				save();
			}
		});
		buttons(this.contentEl, () => this.close(), save);
		window.setTimeout(() => { input.focus(); input.select(); }, 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

export interface NameDraft { name: string; scope: string; formula: string; comment: string }

/** Excel's New Name / Edit Name: a name, where it can be used, and what it refers to. Scope "" is the workbook. */
export class NameModal extends Modal {
	private saved = false;

	constructor(app: App, private title: string, private draft: NameDraft, private sheets: string[], private check: (d: NameDraft) => string | null, private done: (d: NameDraft) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.title);
		const el = this.contentEl;
		const d = { ...this.draft };
		const first = textInput(new Setting(el).setName("Name"), d.name, "Name", (v) => { d.name = v.trim(); error.setText(""); });
		new Setting(el).setName("Scope").addDropdown((dd) => {
			dd.addOption("", "Workbook");
			for (const s of this.sheets) dd.addOption(s, s);
			dd.setValue(d.scope).onChange((v) => { d.scope = v; });
		});
		textInput(new Setting(el).setName("Comment"), d.comment, "Comment", (v) => { d.comment = v; });
		textInput(new Setting(el).setName("Refers to").setDesc("A reference or formula, like =Budget!$B$2:$B$9"), d.formula, "Refers to", (v) => { d.formula = v.trim(); error.setText(""); }, "=Sheet1!$A$1");
		const error = el.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = () => {
			if (this.saved) return;
			const why = this.check(d);
			if (why) {
				error.setText(why);
				return;
			}
			this.saved = true;
			this.close();
			this.done(d);
		};
		buttons(el, () => this.close(), save);
		window.setTimeout(() => first.focus(), 0);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** Excel's Name Manager: every name, with buttons to add, edit and delete. */
export class NamesModal extends Modal {
	constructor(app: App, private names: { name: string; scope: string; formula: string }[], private add: () => void, private edit: (i: number) => void, private remove: (i: number) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Names");
		const el = this.contentEl;
		if (!this.names.length) el.createEl("p", { text: "This workbook has no names yet." });
		this.names.forEach((n, i) => {
			new Setting(el).setName(n.name).setDesc(`${n.scope || "Workbook"} · =${n.formula}`)
				.addExtraButton((b) => b.setIcon("pencil").setTooltip(`Edit ${n.name}`).onClick(() => { this.close(); this.edit(i); }))
				.addExtraButton((b) => b.setIcon("trash").setTooltip(`Delete ${n.name}`).onClick(() => { this.close(); this.remove(i); }));
		});
		new Setting(el).addButton((b) => {
			b.setButtonText("New name").setCta().onClick(() => { this.close(); this.add(); });
			b.buttonEl.type = "button";
		});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

const OPERATORS: [string, string][] = [
	["between", "between"], ["notBetween", "not between"], ["equal", "equal to"], ["notEqual", "not equal to"],
	["greaterThan", "greater than"], ["lessThan", "less than"], ["greaterThanOrEqual", "greater than or equal to"], ["lessThanOrEqual", "less than or equal to"],
];

export interface ValidationDraft {
	type: ValidationSpec["type"] | "any";
	operator: string;
	/** As typed: list items "a,b,c" or "=$A$1:$A$9", values or formulas. */
	value1: string;
	value2: string;
	allowBlank: boolean;
	arrow: boolean;
	errorStyle: ValidationSpec["errorStyle"];
	errorTitle: string;
	error: string;
}

/** Excel's Data Validation window. Any value with Save takes the check off the cells; so does Clear all. */
export class ValidationModal extends Modal {
	private saved = false;

	constructor(app: App, private draft: ValidationDraft, private check: (d: ValidationDraft) => string | null, private done: (d: ValidationDraft | null) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Data validation");
		this.draw();
	}

	private draw(): void {
		const el = this.contentEl;
		el.empty();
		const d = this.draft;
		new Setting(el).setName("Allow").addDropdown((dd) => {
			for (const [k, v] of [["any", "Any value"], ["whole", "Whole number"], ["decimal", "Decimal"], ["list", "List"], ["date", "Date"], ["time", "Time"], ["textLength", "Text length"], ["custom", "Custom"]]) dd.addOption(k!, v!);
			dd.setValue(d.type).onChange((v) => { d.type = v as ValidationDraft["type"]; this.draw(); });
		});
		const error = () => el.querySelector(".ingot-sheet-error");
		const clearError = () => error()?.setText("");
		if (d.type === "list") {
			textInput(new Setting(el).setName("Source").setDesc("Items with commas between, or cells, like =$A$1:$A$9"), d.value1, "Source", (v) => { d.value1 = v; clearError(); }, "Yes,No,Maybe");
			new Setting(el).setName("In-cell dropdown").addToggle((t) => t.setValue(d.arrow).onChange((v) => { d.arrow = v; }));
		} else if (d.type === "custom") {
			textInput(new Setting(el).setName("Formula").setDesc("TRUE lets the entry in, like =A1>0"), d.value1, "Formula", (v) => { d.value1 = v; clearError(); }, "=A1>0");
		} else if (d.type !== "any") {
			new Setting(el).setName("Data").addDropdown((dd) => {
				for (const [k, v] of OPERATORS) dd.addOption(k, v);
				dd.setValue(d.operator).onChange((v) => { d.operator = v; this.draw(); });
			});
			const two = d.operator === "between" || d.operator === "notBetween";
			const hint = d.type === "date" ? "2026-12-31 or =A1" : d.type === "time" ? "13:30 or =A1" : "A number or =A1";
			textInput(new Setting(el).setName(two ? "Minimum" : "Value"), d.value1, two ? "Minimum" : "Value", (v) => { d.value1 = v; clearError(); }, hint);
			if (two) textInput(new Setting(el).setName("Maximum"), d.value2, "Maximum", (v) => { d.value2 = v; clearError(); }, hint);
		}
		if (d.type !== "any") {
			new Setting(el).setName("Ignore blank").addToggle((t) => t.setValue(d.allowBlank).onChange((v) => { d.allowBlank = v; }));
			new Setting(el).setName("On a wrong entry").addDropdown((dd) => dd.addOption("stop", "Stop").addOption("warning", "Warn").addOption("information", "Tell")
				.setValue(d.errorStyle).onChange((v) => { d.errorStyle = v as ValidationDraft["errorStyle"]; }));
			textInput(new Setting(el).setName("Error title"), d.errorTitle, "Error title", (v) => { d.errorTitle = v; }).maxLength = 32;
			textInput(new Setting(el).setName("Error message"), d.error, "Error message", (v) => { d.error = v; }).maxLength = 255;
		}
		el.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = () => {
			if (this.saved) return;
			const why = d.type === "any" ? null : this.check(d);
			if (why) {
				error()?.setText(why);
				return;
			}
			this.saved = true;
			this.close();
			this.done(d.type === "any" ? null : d);
		};
		buttons(el, () => this.close(), save, { text: "Clear all", run: () => { this.saved = true; this.close(); this.done(null); } });
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

type RuleKind = "cellIs" | "text" | "expression" | "top" | "bottom" | "above" | "below" | "duplicateValues" | "uniqueValues" | "containsBlanks" | "notContainsBlanks" | "containsErrors" | "notContainsErrors" | "colorScale2" | "colorScale3" | "dataBar";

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
	/** The rule's format has parts the window doesn't show (a border, a number format…), which it keeps. */
	keepsFormat?: boolean;
}

/** A rule from the file as the rule window shows it, or null when the window can't show all of it (icon sets, dates,
 *  scales with thresholds of their own): those are edited in Excel. `value` writes a stored formula as typed. */
export function conditionDraft(rule: CondRule, look: ConditionLook | undefined, value: (formula: string) => string): ConditionDraft | null {
	const plain = (cfvo: { type: string; val?: string }[], want: string[][]) => cfvo.length === want.length && cfvo.every((c, i) => c.type === want[i]![0] && (want[i]![1] === undefined || Number(c.val) === Number(want[i]![1])));
	switch (rule.type) {
		case "cellIs":
			if (!rule.operator || !rule.formulas.length) return null;
			return { kind: "cellIs", operator: rule.operator, value1: value(rule.formulas[0]!), value2: rule.formulas[1] !== undefined ? value(rule.formulas[1]) : "", look };
		case "containsText": case "notContainsText": case "beginsWith": case "endsWith":
			return rule.text === undefined ? null : { kind: "text", textOp: rule.type, value1: rule.text, look };
		case "expression":
			return rule.formulas[0] === undefined ? null : { kind: "expression", value1: `=${rule.formulas[0]}`, look };
		case "top10":
			return { kind: rule.bottom ? "bottom" : "top", rank: String(rule.rank ?? 10), percent: !!rule.percent, look };
		case "aboveAverage":
			return rule.equalAverage || rule.stdDev ? null : { kind: rule.aboveAverage === false ? "below" : "above", look };
		case "duplicateValues": case "uniqueValues": case "containsBlanks": case "notContainsBlanks": case "containsErrors": case "notContainsErrors":
			return { kind: rule.type, look };
		case "colorScale":
			if (!rule.scale) return null;
			if (rule.scale.colors.length === 2 && plain(rule.scale.cfvo, [["min"], ["max"]])) return { kind: "colorScale2", colors: [rule.scale.colors[0]!, "#ffeb84", rule.scale.colors[1]!] };
			if (rule.scale.colors.length === 3 && plain(rule.scale.cfvo, [["min"], ["percentile", "50"], ["max"]])) return { kind: "colorScale3", colors: [...rule.scale.colors] };
			return null;
		case "dataBar":
			return rule.bar && plain(rule.bar.cfvo, [["min"], ["max"]]) ? { kind: "dataBar", bar: rule.bar.color } : null;
		default:
			return null;
	}
}

/** Excel's New Formatting Rule (and Edit Rule, given a draft), the common kinds: a condition and the format it applies. */
export class ConditionModal extends Modal {
	private saved = false;
	private kind: RuleKind = "cellIs";
	private operator = "greaterThan";
	private textOp: "containsText" | "notContainsText" | "beginsWith" | "endsWith" = "containsText";
	private value1 = "";
	private value2 = "";
	private rank = "10";
	private percent = false;
	private look: Required<Pick<ConditionLook, "fill" | "color">> & { bold: boolean; italic: boolean; useFill: boolean; useColor: boolean } = { fill: "#ffc7ce", color: "#9c0006", bold: false, italic: false, useFill: true, useColor: true };
	private colors = ["#f8696b", "#ffeb84", "#63be7b"];
	private bar = "#638ec6";

	constructor(app: App, private toFormula: (typed: string) => string | null, private done: (spec: ConditionSpec, look: ConditionLook) => void, private asNumber: (typed: string) => number | null = () => null, private draft?: ConditionDraft) {
		super(app);
		if (!draft) return;
		this.kind = draft.kind;
		if (draft.operator) this.operator = draft.operator;
		if (draft.textOp) this.textOp = draft.textOp;
		this.value1 = draft.value1 ?? "";
		this.value2 = draft.value2 ?? "";
		if (draft.rank) this.rank = draft.rank;
		this.percent = !!draft.percent;
		if (draft.colors) this.colors = [...draft.colors];
		if (draft.bar) this.bar = draft.bar;
		const l = draft.look;
		if (l) this.look = { fill: l.fill ?? this.look.fill, color: l.color ?? this.look.color, bold: !!l.bold, italic: !!l.italic, useFill: !!l.fill, useColor: !!l.color };
	}

	onOpen(): void {
		this.setTitle(this.draft ? "Edit formatting rule" : "New formatting rule");
		this.draw();
	}

	private draw(): void {
		const el = this.contentEl;
		el.empty();
		new Setting(el).setName("Format cells that").addDropdown((dd) => {
			const kinds: [RuleKind, string][] = [
				["cellIs", "have a value"], ["text", "have text"], ["expression", "make a formula TRUE"], ["top", "are in the top"], ["bottom", "are in the bottom"],
				["above", "are above average"], ["below", "are below average"], ["duplicateValues", "are repeated"], ["uniqueValues", "are unique"],
				["containsBlanks", "are blank"], ["notContainsBlanks", "aren't blank"], ["containsErrors", "hold errors"], ["notContainsErrors", "hold no errors"],
				["colorScale2", "all: 2-colour scale"], ["colorScale3", "all: 3-colour scale"], ["dataBar", "all: data bars"],
			];
			for (const [k, v] of kinds) dd.addOption(k, v);
			dd.setValue(this.kind).onChange((v) => { this.kind = v as RuleKind; this.draw(); });
		});
		const err = () => el.querySelector(".ingot-sheet-error");
		const clear = () => err()?.setText("");
		if (this.kind === "cellIs") {
			new Setting(el).setName("Value is").addDropdown((dd) => {
				for (const [k, v] of OPERATORS) dd.addOption(k, v);
				dd.setValue(this.operator).onChange((v) => { this.operator = v; this.draw(); });
			});
			const two = this.operator === "between" || this.operator === "notBetween";
			textInput(new Setting(el).setName(two ? "From" : "Value"), this.value1, two ? "From" : "Value", (v) => { this.value1 = v; clear(); }, "100 or =$B$1");
			if (two) textInput(new Setting(el).setName("To"), this.value2, "To", (v) => { this.value2 = v; clear(); }, "200");
		} else if (this.kind === "text") {
			new Setting(el).setName("Text").addDropdown((dd) => dd.addOption("containsText", "contains").addOption("notContainsText", "doesn't contain").addOption("beginsWith", "begins with").addOption("endsWith", "ends with")
				.setValue(this.textOp).onChange((v) => { this.textOp = v as typeof this.textOp; }));
			textInput(new Setting(el).setName("Words"), this.value1, "Words", (v) => { this.value1 = v; clear(); });
		} else if (this.kind === "expression") {
			textInput(new Setting(el).setName("Formula").setDesc("For the first selected cell; the others follow, like =$C2>100"), this.value1, "Formula", (v) => { this.value1 = v; clear(); }, "=$C2>100");
		} else if (this.kind === "top" || this.kind === "bottom") {
			textInput(new Setting(el).setName("How many"), this.rank, "How many", (v) => { this.rank = v; clear(); });
			new Setting(el).setName("As a percentage").addToggle((t) => t.setValue(this.percent).onChange((v) => { this.percent = v; }));
		}
		const color = (s: Setting, value: string, label: string, set: (v: string) => void) => s.addColorPicker((c) => {
			c.setValue(value).onChange(set);
			(c as unknown as { colorPickerEl?: HTMLInputElement }).colorPickerEl?.setAttr("aria-label", label);
		});
		if (this.kind === "colorScale2" || this.kind === "colorScale3") {
			const names = this.kind === "colorScale3" ? ["Lowest", "Middle", "Highest"] : ["Lowest", "Highest"];
			names.forEach((n, i) => { color(new Setting(el).setName(n), this.colors[this.kind === "colorScale2" && i === 1 ? 2 : i]!, `${n} colour`, (v) => { this.colors[this.kind === "colorScale2" && i === 1 ? 2 : i] = v; }); });
		} else if (this.kind === "dataBar") {
			color(new Setting(el).setName("Bar colour"), this.bar, "Bar colour", (v) => { this.bar = v; });
		} else {
			const fill = new Setting(el).setName("Fill").addToggle((t) => t.setValue(this.look.useFill).onChange((v) => { this.look.useFill = v; }));
			color(fill, this.look.fill, "Fill colour", (v) => { this.look.fill = v; });
			const text = new Setting(el).setName("Text colour").addToggle((t) => t.setValue(this.look.useColor).onChange((v) => { this.look.useColor = v; }));
			color(text, this.look.color, "Text colour", (v) => { this.look.color = v; });
			new Setting(el).setName("Bold").addToggle((t) => t.setValue(this.look.bold).onChange((v) => { this.look.bold = v; }));
			new Setting(el).setName("Italic").addToggle((t) => t.setValue(this.look.italic).onChange((v) => { this.look.italic = v; }));
		}
		el.createDiv({ cls: "ingot-sheet-error mod-warning" });
		buttons(el, () => this.close(), () => {
			if (this.saved) return;
			const made = this.spec();
			if (typeof made === "string") {
				err()?.setText(made);
				return;
			}
			const l = this.look;
			const look: ConditionLook = { ...(l.useFill ? { fill: l.fill } : {}), ...(l.useColor ? { color: l.color } : {}), ...(l.bold ? { bold: true } : {}), ...(l.italic ? { italic: true } : {}) };
			if (!made.scale && !look.fill && !look.color && !look.bold && !look.italic && !this.draft?.keepsFormat) {
				err()?.setText("Pick a format for the rule to apply: a fill, a text colour, bold or italic.");
				return;
			}
			this.saved = true;
			this.close();
			this.done(made.spec, look);
		});
	}

	/** The rule as saved, or why it can't be. */
	private spec(): { spec: ConditionSpec; scale: boolean } | string {
		const f = (typed: string, what: string): string | null => {
			if (!typed.trim()) return null;
			// A number, money, percent or date typed in is the number Excel compares with (50% is 0.5).
			const t = typed.trim(), n = t.startsWith("=") ? null : this.asNumber(t);
			return this.toFormula(t.startsWith("=") ? t : n !== null ? String(n) : `="${t.replace(/"/g, '""')}"`) ?? `${what} isn't a formula Ingot can read.`;
		};
		switch (this.kind) {
			case "cellIs": {
				const two = this.operator === "between" || this.operator === "notBetween";
				const a = f(this.value1, "The value"), b = two ? f(this.value2, "The second value") : "";
				if (!a || (two && !b)) return two ? "Fill in both values." : "Fill in a value.";
				for (const x of [a, b]) if (x && x.endsWith("can read.")) return x;
				return { spec: { kind: "cellIs", operator: this.operator, formulas: two ? [a, b!] : [a] }, scale: false };
			}
			case "text":
				if (!this.value1) return "Fill in the words to look for.";
				return { spec: { kind: "text", operator: this.textOp, text: this.value1 }, scale: false };
			case "expression": {
				const typed = this.value1.trim();
				if (!typed) return "Fill in a formula.";
				const x = this.toFormula(typed.startsWith("=") ? typed : `=${typed}`);
				return x === null ? "That isn't a formula Ingot can read." : { spec: { kind: "expression", formula: x }, scale: false };
			}
			case "top": case "bottom": {
				const n = Number(this.rank);
				if (!Number.isInteger(n) || n < 1 || n > (this.percent ? 100 : 1000)) return this.percent ? "Pick a whole percentage, 1 to 100." : "Pick a whole number, 1 to 1000.";
				return { spec: { kind: "top10", rank: n, percent: this.percent, bottom: this.kind === "bottom" }, scale: false };
			}
			case "above": case "below":
				return { spec: { kind: "average", below: this.kind === "below" }, scale: false };
			case "colorScale2":
				return { spec: { kind: "colorScale", colors: [this.colors[0]!, this.colors[2]!] }, scale: true };
			case "colorScale3":
				return { spec: { kind: "colorScale", colors: [...this.colors] }, scale: true };
			case "dataBar":
				return { spec: { kind: "dataBar", color: this.bar }, scale: true };
			default:
				return { spec: { kind: this.kind }, scale: false };
		}
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

export interface PivotDraft { rows: number[]; col: number; values: { field: number; fn: "sum" | "count" | "average" | "max" | "min" }[]; filters: number[] }

/** Insert › PivotTable: fields for the rows (nested, outer first), one for the columns if wanted, the values to
 *  summarise, and fields to filter by. */
export class PivotModal extends Modal {
	private saved = false;

	constructor(app: App, private source: string, private fields: string[], private draft: PivotDraft, private check: (d: PivotDraft) => string | null, private done: (d: PivotDraft) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("New pivot table");
		this.draw();
	}

	private draw(): void {
		const el = this.contentEl;
		el.empty();
		const d = this.draft;
		el.createEl("p", { text: `From ${this.source}, on a new sheet.`, cls: "setting-item-description" });
		const pick = (s: Setting, value: number, none: string | null, set: (v: number) => void) => s.addDropdown((dd) => {
			if (none) dd.addOption("-1", none);
			this.fields.forEach((f, i) => { dd.addOption(String(i), f); });
			dd.setValue(String(value)).onChange((v) => { set(Number(v)); this.draw(); });
		});
		const remove = (s: Setting, what: string, list: unknown[], i: number) => s.addExtraButton((b) => b.setIcon("x").setTooltip(`Remove this ${what}`).onClick(() => { list.splice(i, 1); this.draw(); }));
		const add = (text: string, run: () => void) => new Setting(el).addButton((b) => {
			b.setButtonText(text).onClick(() => { run(); this.draw(); });
			b.buttonEl.type = "button";
		});
		/** The first field not yet in the rows, columns or filters. */
		const free = () => Math.max(0, this.fields.findIndex((_, i) => !d.rows.includes(i) && d.col !== i && !d.filters.includes(i)));
		d.rows.forEach((r, i) => {
			const s = new Setting(el).setName(i === 0 ? "Rows" : "Then");
			pick(s, r, null, (v) => { d.rows[i] = v; });
			if (d.rows.length > 1) remove(s, "row field", d.rows, i);
		});
		add("Add row field", () => d.rows.push(free()));
		pick(new Setting(el).setName("Columns"), d.col, "None", (v) => { d.col = v; });
		d.values.forEach((v, i) => {
			const s = new Setting(el).setName(i === 0 ? "Values" : "And");
			s.addDropdown((dd) => dd.addOption("sum", "Sum").addOption("count", "Count").addOption("average", "Average").addOption("max", "Max").addOption("min", "Min")
				.setValue(v.fn).onChange((x) => { v.fn = x as typeof v.fn; }));
			pick(s, v.field, null, (x) => { v.field = x; });
			if (d.values.length > 1) remove(s, "value", d.values, i);
		});
		add("Add value", () => d.values.push({ field: d.values.at(-1)?.field ?? 0, fn: "count" }));
		d.filters.forEach((f, i) => {
			const s = new Setting(el).setName(i === 0 ? "Filters" : "And");
			pick(s, f, null, (v) => { d.filters[i] = v; });
			remove(s, "filter", d.filters, i);
		});
		add("Add filter", () => d.filters.push(free()));
		const error = el.createDiv({ cls: "ingot-sheet-error mod-warning" });
		buttons(el, () => this.close(), () => {
			if (this.saved) return;
			const why = this.check(d);
			if (why) {
				error.setText(why);
				return;
			}
			this.saved = true;
			this.close();
			this.done(d);
		});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

/** One rule as the Rules Manager lists it. */
export interface ManagedRule {
	/** What it checks, in words. */
	text: string;
	/** The cells it applies to, as typed in the window: "B2:C9 E2". */
	ranges: string;
	/** Its format, for the preview; a colour scale's colours or a data bar's colour instead. */
	look?: ConditionLook;
	scale?: string[];
	/** Edit Rule, if the rule window can show the rule. */
	edit?: () => void;
	range: () => void;
	remove: () => void;
}

/** Excel's Conditional Formatting Rules Manager: the rules on the selection (or the whole sheet), first in line at the
 *  top, each with its format, the cells it applies to, and Edit, Applies to and Delete. */
export class RulesModal extends Modal {
	private showing: "selection" | "sheet" = "selection";

	constructor(app: App, private rules: (scope: "selection" | "sheet") => ManagedRule[], private add: () => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Formatting rules");
		this.draw();
	}

	private draw(): void {
		const el = this.contentEl;
		el.empty();
		new Setting(el).setName("Show rules for").addDropdown((dd) => dd.addOption("selection", "The selection").addOption("sheet", "This sheet")
			.setValue(this.showing).onChange((v) => { this.showing = v as typeof this.showing; this.draw(); }));
		const rules = this.rules(this.showing);
		if (!rules.length) el.createEl("p", { text: this.showing === "selection" ? "No rules apply to the selection." : "This sheet has no rules.", cls: "setting-item-description" });
		const run = (fn: () => void) => () => { this.close(); fn(); };
		for (const r of rules) {
			const s = new Setting(el).setName(r.text).setDesc(`Applies to ${r.ranges}`);
			s.settingEl.addClass("ingot-rule");
			const preview = createDiv({ cls: "ingot-rule-preview", text: r.scale ? "" : "AaBbCc" });
			const l = r.look;
			if (r.scale) preview.setCssStyles({ background: r.scale.length > 1 ? `linear-gradient(to right, ${r.scale.join(", ")})` : r.scale[0]! });
			else if (l) preview.setCssStyles({ background: l.fill ?? "", color: l.color ?? "", fontWeight: l.bold ? "bold" : "", fontStyle: l.italic ? "italic" : "" });
			s.controlEl.prepend(preview);
			s.addExtraButton((b) => {
				b.setIcon("pencil").setTooltip(r.edit ? "Edit rule" : "Ingot can't show this kind of rule. Edit it in Excel.");
				if (r.edit) b.onClick(run(r.edit));
				else b.setDisabled(true);
			});
			s.addExtraButton((b) => b.setIcon("scan").setTooltip("Change the cells it applies to").onClick(run(r.range)));
			s.addExtraButton((b) => b.setIcon("trash").setTooltip("Delete rule").onClick(run(r.remove)));
		}
		new Setting(el).addButton((b) => {
			b.setButtonText("New rule").setCta().onClick(run(this.add));
			b.buttonEl.type = "button";
		});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

const OPERATOR_WORDS = new Map(OPERATORS);

/** A rule in words, as Excel's Rules Manager lists it. */
export function describeRule(rule: CondRule): string {
	const f = (s: string | undefined) => s === undefined ? "" : /^"(?:[^"]|"")*"$/.test(s) ? s : /^-?[\d.]+(?:E[+-]?\d+)?$/i.test(s) ? s : `=${s}`;
	switch (rule.type) {
		case "cellIs": {
			const op = OPERATOR_WORDS.get(rule.operator ?? "") ?? rule.operator ?? "";
			return /between/i.test(rule.operator ?? "") ? `Cell value ${op} ${f(rule.formulas[0])} and ${f(rule.formulas[1])}` : `Cell value ${op} ${f(rule.formulas[0])}`;
		}
		case "containsText": return `Cell value contains "${rule.text ?? ""}"`;
		case "notContainsText": return `Cell value doesn't contain "${rule.text ?? ""}"`;
		case "beginsWith": return `Cell value begins with "${rule.text ?? ""}"`;
		case "endsWith": return `Cell value ends with "${rule.text ?? ""}"`;
		case "expression": return `Formula: =${rule.formulas[0] ?? ""}`;
		case "top10": return `${rule.bottom ? "Bottom" : "Top"} ${rule.rank ?? 10}${rule.percent ? "%" : ""}`;
		case "aboveAverage": return rule.stdDev ? `${rule.stdDev} std dev ${rule.aboveAverage === false ? "below" : "above"} average` : `${rule.aboveAverage === false ? "Below" : "Above"}${rule.equalAverage ? " or equal to" : ""} average`;
		case "duplicateValues": return "Duplicate values";
		case "uniqueValues": return "Unique values";
		case "containsBlanks": return "Blanks";
		case "notContainsBlanks": return "No blanks";
		case "containsErrors": return "Errors";
		case "notContainsErrors": return "No errors";
		case "timePeriod": return `Dates: ${(rule.timePeriod ?? "").replace(/([A-Z])/g, " $1").toLowerCase()}`;
		case "colorScale": return `${rule.scale?.colors.length === 3 ? "3" : "2"}-colour scale`;
		case "dataBar": return "Data bar";
		case "iconSet": return "Icon set";
		default: return rule.type;
	}
}

/** Table Design › Table Styles: Excel's built-in styles as swatches, by group, and None. */
export class TableStyleModal extends Modal {
	constructor(app: App, private current: string | undefined, private styles: { group: string; names: string[] }[], private swatch: (name: string) => { header: string; headerText: string; band1: string; band2: string }, private done: (name: string | null) => void) {
		super(app);
	}

	onOpen(): void {
		this.setTitle("Table style");
		const el = this.contentEl;
		const pick = (name: string | null) => () => { this.close(); this.done(name); };
		new Setting(el).setName("None").setDesc("Plain cells, no style").addButton((b) => {
			b.setButtonText("None").onClick(pick(null));
			b.buttonEl.type = "button";
		});
		for (const g of this.styles) {
			el.createEl("h6", { text: g.group });
			const grid = el.createDiv({ cls: "ingot-table-style" });
			g.names.forEach((name, i) => {
				const s = this.swatch(name);
				const b = grid.createEl("button", { attr: { type: "button", "aria-label": `${g.group} ${i + 1}`, title: name } });
				if (name === this.current) b.addClass("is-active");
				b.createDiv({ cls: "ingot-swatch-row" }).setCssStyles({ background: s.header });
				for (const band of [s.band1, s.band2, s.band1]) b.createDiv({ cls: "ingot-swatch-row" }).setCssStyles({ background: band });
				b.addEventListener("click", pick(name));
			});
		}
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
