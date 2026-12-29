// Windows for names, data validation, conditional formatting and table names.
import type { NumberGroups } from "./pivot-numbers";
import { nextGroupName, withGroup, type PickedField, type PickedGroup } from "./pivot-picked";
import { DATE_UNITS, calcAt, calcNumber, fieldLabel, fieldUnit, groupField, isDateUnit, isoSecond, serialOf } from "./pivot-dates";
import type { DateRule } from "./pivot-dates";
import { App, Modal, Setting } from "obsidian";
import { savedStops, type ConditionLook, type ConditionSpec, type Stop, type ValidationSpec } from "./rules";
import { ICON_SETS, PERIODS, STOP_KINDS, iconStops, type ConditionDraft, type RuleKind } from "./rules-draft";
import { PIVOT_FILTERS, PIVOT_FNS, PIVOT_SHOWS, filterKind, filterText, makeFilter, valueName, type PivotCalc, type PivotCalcItem, type PivotFilter, type PivotFn, type PivotForm, type PivotSort, type PivotSubtotals, type PivotValue } from "./pivot-create";
export { conditionDraft, type ConditionDraft } from "./rules-draft";
import { iconsOf, type CondRule } from "./cond";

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
			new Setting(el).setName("On a wrong entry").addDropdown((dd) => dd.addOption("stop", "Stop").addOption("warning", "Warn").addOption("information", "Tell").addOption("none", "Do nothing")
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
	private period = "today";
	private iconSet = "3TrafficLights1";
	private reverse = false;
	private iconOnly = false;
	private edge = "";
	/** The icon picked for each stop, lowest first; null for the set's own. */
	private iconPicks: ({ set: string; id: number } | null)[] = [];
	private scaleStops: Stop[] = [{ type: "min" }, { type: "percentile", val: "50" }, { type: "max" }];
	private barStops: Stop[] = [{ type: "min" }, { type: "max" }];
	private iconStopsNow: Stop[] = iconStops("3TrafficLights1");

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
		if (draft.period) this.period = draft.period;
		if (draft.iconSet) this.iconSet = draft.iconSet;
		this.reverse = !!draft.reverse;
		this.iconOnly = !!draft.iconOnly;
		this.edge = draft.edge ?? "";
		this.iconPicks = draft.icons ? [...draft.icons] : [];
		if (draft.stops) {
			if (draft.kind === "dataBar") this.barStops = draft.stops.map((x) => ({ ...x }));
			else if (draft.kind === "iconSet") this.iconStopsNow = draft.stops.map((x) => ({ ...x }));
			else this.scaleStops = draft.stops.map((x) => ({ ...x }));
		}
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
				["timePeriod", "have a date occurring"], ["colorScale2", "all: 2-colour scale"], ["colorScale3", "all: 3-colour scale"], ["dataBar", "all: data bars"], ["iconSet", "all: icon set"],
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
		} else if (this.kind === "timePeriod") {
			new Setting(el).setName("Date is").addDropdown((dd) => {
				for (const [k, v] of PERIODS) dd.addOption(k, v);
				dd.setValue(this.period).onChange((v) => { this.period = v; });
			});
		} else if (this.kind === "above" || this.kind === "below") {
			const above = this.kind === "above";
			new Setting(el).setName("By").addDropdown((dd) => {
				dd.addOption("", "Any amount").addOption("equal", `Any amount, or equal to it`);
				for (const n of new Set(["1", "2", "3", ...(/^\d+$/.test(this.edge) ? [this.edge] : [])])) dd.addOption(n, `${n} standard deviation${n === "1" ? "" : "s"} ${above ? "above" : "below"}`);
				dd.setValue(this.edge).onChange((v) => { this.edge = v; });
			});
		} else if (this.kind === "top" || this.kind === "bottom") {
			textInput(new Setting(el).setName("How many"), this.rank, "How many", (v) => { this.rank = v; clear(); });
			new Setting(el).setName("As a percentage").addToggle((t) => t.setValue(this.percent).onChange((v) => { this.percent = v; }));
		}
		const color = (s: Setting, value: string, label: string, set: (v: string) => void) => s.addColorPicker((c) => {
			c.setValue(value).onChange(set);
			(c as unknown as { colorPickerEl?: HTMLInputElement }).colorPickerEl?.setAttr("aria-label", label);
		});
		/** A stop: its kind, and its value when the kind has one. `ends` keeps the lowest or highest value on offer. */
		const stopSetting = (name: string, st: Stop, ends: string | null, then?: (s: Setting) => void) => {
			const s = new Setting(el).setName(name).addDropdown((dd) => {
				for (const [k, v] of STOP_KINDS) if ((k !== "min" && k !== "max") || k === ends) dd.addOption(k, v);
				dd.setValue(st.type).onChange((v) => {
					st.type = v;
					st.val = v === "min" || v === "max" ? undefined : v === "formula" ? "" : (st.val ?? "");
					this.draw();
				});
			});
			if (st.type !== "min" && st.type !== "max") textInput(s, st.val ?? "", `${name} value`, (v) => { st.val = v; clear(); }, st.type === "formula" ? "=$B$1" : "0");
			then?.(s);
		};
		if (this.kind === "colorScale2" || this.kind === "colorScale3") {
			const three = this.kind === "colorScale3";
			const at = three ? [0, 1, 2] : [0, 2];
			const names = three ? ["Lowest", "Middle", "Highest"] : ["Lowest", "Highest"];
			at.forEach((k, i) => stopSetting(names[i]!, this.scaleStops[k]!, k === 0 ? "min" : k === 2 ? "max" : null, (s) => { color(s, this.colors[k]!, `${names[i]} colour`, (v) => { this.colors[k] = v; }); }));
		} else if (this.kind === "dataBar") {
			stopSetting("Shortest bar", this.barStops[0]!, "min");
			stopSetting("Longest bar", this.barStops[1]!, "max");
			color(new Setting(el).setName("Bar colour"), this.bar, "Bar colour", (v) => { this.bar = v; });
		} else if (this.kind === "iconSet") {
			new Setting(el).setName("Icons").addDropdown((dd) => {
				for (const [k, v] of ICON_SETS) dd.addOption(k, v);
				dd.setValue(this.iconSet).onChange((v) => {
					if (v[0] !== this.iconSet[0]) this.iconStopsNow = iconStops(v);
					this.iconPicks = [];
					this.iconSet = v;
					this.draw();
				});
			});
			new Setting(el).setName("Reverse the icons").addToggle((t) => t.setValue(this.reverse).onChange((v) => { this.reverse = v; this.iconPicks = []; this.draw(); }));
			new Setting(el).setName("Show the icon only").addToggle((t) => t.setValue(this.iconOnly).onChange((v) => { this.iconOnly = v; }));
			const n = this.iconStopsNow.length;
			// As in Excel, each icon can be any set's, or none.
			const pick = (s: Setting, k: number) => s.addDropdown((dd) => {
				const own = this.iconAt(k);
				for (const [set, name] of ICON_SETS) iconsOf(set).forEach((icon, id) => { dd.addOption(`${set}|${id}`, `${icon.glyph} ${name}`); });
				dd.addOption("NoIcons|0", "No icon").setValue(`${own.set}|${own.id}`).onChange((v) => {
					const [set, id] = v.split("|");
					this.iconPicks[k] = { set: set!, id: Number(id) };
				});
				dd.selectEl.addClass("ingot-icon-pick");
				dd.selectEl.setAttr("aria-label", `Icon ${n - k}`);
			});
			for (let k = n - 1; k >= 1; k--) {
				const st = this.iconStopsNow[k]!;
				stopSetting(`Icon ${n - k} (highest first)`, st, st.type === "min" || st.type === "max" ? st.type : null, (s) => {
					s.addDropdown((dd) => {
						dd.addOption("", "or more").addOption("gt", "and not equal").setValue(st.gt ? "gt" : "").onChange((v) => { st.gt = v === "gt"; });
						dd.selectEl.setAttr("aria-label", `Icon ${n - k} compares`);
					});
					pick(s, k);
				});
			}
			pick(new Setting(el).setName(`Icon ${n}, for the rest`), 0);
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
				return { spec: { kind: "average", below: this.kind === "below", ...(this.edge === "equal" ? { equal: true } : this.edge ? { stdDev: Number(this.edge) } : {}) }, scale: false };
			case "colorScale2": case "colorScale3": {
				const st = this.stops(this.kind === "colorScale3" ? this.scaleStops : [this.scaleStops[0]!, this.scaleStops[2]!]);
				if (typeof st === "string") return st;
				return { spec: { kind: "colorScale", colors: this.kind === "colorScale3" ? [...this.colors] : [this.colors[0]!, this.colors[2]!], stops: st }, scale: true };
			}
			case "dataBar": {
				const st = this.stops(this.barStops);
				return typeof st === "string" ? st : { spec: { kind: "dataBar", color: this.bar, stops: st }, scale: true };
			}
			case "timePeriod":
				return { spec: { kind: "timePeriod", period: this.period }, scale: false };
			case "iconSet": {
				const st = this.stops(this.iconStopsNow);
				if (typeof st === "string") return st;
				const icons = st.map((_, k) => this.iconAt(k)), set = this.iconSet, n = st.length;
				const own = icons.every((x, k) => x.set === set && x.id === (this.reverse ? n - 1 - k : k));
				return { spec: { kind: "iconSet", set, reverse: this.reverse && own, showValue: !this.iconOnly, stops: st, ...(own ? {} : { icons }) }, scale: true };
			}
			default:
				return { spec: { kind: this.kind }, scale: false };
		}
	}

	/** The icon at a stop, counted from the lowest: the one picked, or the set's. */
	private iconAt(k: number): { set: string; id: number } {
		return this.iconPicks[k] ?? { set: this.iconSet, id: this.reverse ? this.iconStopsNow.length - 1 - k : k };
	}

	private stops(list: Stop[]): Stop[] | string {
		return savedStops(list, this.toFormula, this.asNumber);
	}

	onClose(): void {
		this.contentEl.empty();
	}
}

export interface PivotDraft {
	rows: number[];
	cols: number[];
	values: PivotValue[];
	filters: number[];
	/** Which items its row and column fields show: by label, by a value's totals, or the top ones. */
	shows: PivotFilter[];
	/** How its fields are sorted, when not left as they are. */
	sorts: PivotSort[];
	/** Its columns of numbers grouped by range. */
	numberGroups: NumberGroups[];
	/** Its columns of dates grouped by several days, or from and up to days of their own. */
	dateRules: DateRule[];
	calculated: PivotCalc[];
	/** Calculated items: rows or columns made from a field's other items. */
	items: PivotCalcItem[];
	/** Its layout; no `subtotals` when its fields each have them their own way. */
	layout: PivotForm;
	subtotals?: PivotSubtotals;
	grandRow: boolean;
	grandCol: boolean;
	/** Several values are listed along the rows, and where among the fields there when not inside them all. */
	valuesOnRows?: boolean;
	valuesAt?: number;
}

/** Insert › PivotTable: fields for the rows (nested, outer first), for the columns if wanted, the values to
 *  summarise and how they're shown, fields to filter by, and its layout and totals. */
export class PivotModal extends Modal {
	private saved = false;

	/** `dates`: the fields that hold dates, whose years, quarters, months and days are fields too. `changing`: the name of the pivot table whose fields these are, laid out again in its place; `grouped`: its groups made in Excel, fields too; `numbers`: the fields that hold numbers, which can be grouped by range; `date1904`: how the workbook counts its dates. */
	constructor(app: App, private source: string, private fields: string[], private draft: PivotDraft, private check: (d: PivotDraft) => string | null, private done: (d: PivotDraft) => void, private dates: number[] = [], private changing?: string, private grouped: number[] = [], private numbers: number[] = [], private date1904 = false) {
		super(app);
	}

	onOpen(): void {
		this.setTitle(this.changing ? `${this.changing} fields` : "New pivot table");
		this.draw();
	}

	private draw(): void {
		const el = this.contentEl;
		el.empty();
		const d = this.draft;
		el.createEl("p", { text: this.changing ? `From ${this.source}, laid out again where it is.` : `From ${this.source}, on a new sheet.`, cls: "setting-item-description" });
		const width = this.fields.length;
		const pick = (s: Setting, value: number, grouped: boolean, set: (v: number) => void) => s.addDropdown((dd) => {
			this.fields.forEach((f, i) => {
				dd.addOption(String(i), f);
				if (grouped) for (const unit of [...DATE_UNITS].reverse()) { const n = groupField(width, i, unit); if (this.dates.includes(i) || n === value) dd.addOption(String(n), fieldLabel(this.fields, n)); }
				if (grouped) for (const n of this.grouped) if (fieldUnit(width, n).field === i) dd.addOption(String(n), fieldLabel(this.fields, n));
			});
			if (!grouped) d.calculated.forEach((_, i) => { dd.addOption(String(calcNumber(width, i)), named(calcNumber(width, i))); });
			dd.setValue(String(value)).onChange((v) => { set(Number(v)); placed(); this.draw(); });
		});
		const remove = (s: Setting, what: string, list: unknown[], i: number, then?: () => void) => s.addExtraButton((b) => b.setIcon("x").setTooltip(`Remove this ${what}`).onClick(() => { list.splice(i, 1); then?.(); this.draw(); }));
		/** Which of a row or column field's items show, as Excel's label, value and top-10 filters pick them. */
		const shown = (f: number) => {
			const has = d.shows.find((x) => x.field === f), kind = has ? filterKind(has) : -2, grouped = !!fieldUnit(width, f).unit;
			const put = (next: PivotFilter | null) => { d.shows = [...d.shows.filter((x) => x.field !== f), ...(next ? [next] : [])]; };
			const s = new Setting(el).setName("Items shown").addDropdown((dd) => {
				dd.addOption("-2", "All");
				PIVOT_FILTERS.forEach((k, i) => { if (k.by || (!grouped && !this.dates.includes(f)) || i === kind) dd.addOption(String(i), k.label); });
				if (kind === -1) dd.addOption("-1", "As set in Excel");
				dd.setValue(String(kind)).onChange((x) => { const k = Number(x); if (k !== -1) put(k < 0 ? null : makeFilter(f, k, has && kind >= 0 && PIVOT_FILTERS[k]!.by === PIVOT_FILTERS[kind]!.by ? filterText(has) : PIVOT_FILTERS[k]!.type === "count" ? "10" : "", has?.measure ?? 0)); this.draw(); });
			});
			s.settingEl.addClass("ingot-pivot-shown");
			if (has && kind >= 0) typed(s, f, has, kind);
			// By label, or by a value's totals, as Excel's More Sort Options.
			const sort = d.sorts.find((x) => x.field === f), key = (x: PivotSort) => (x.at ? "at" : `${x.measure ?? ""}:${x.down ? 1 : 0}`);
			const o = new Setting(el).setName("Sorted by").addDropdown((dd) => {
				dd.addOption("", this.changing ? "The order they're in" : "Label");
				for (const down of [false, true]) dd.addOption(key({ field: f, down }), down ? "Label, last first" : "Label, first to last");
				d.values.forEach((v, measure) => { for (const down of [true, false]) dd.addOption(key({ field: f, down, measure }), `${valueName(v.fn, named(v.field))}, ${down ? "largest" : "smallest"} first`); });
				if (sort?.at) dd.addOption("at", "As set in Excel");
				dd.setValue(sort ? key(sort) : "").onChange((x) => {
					if (x === "at") { d.sorts = [...d.sorts.filter((y) => y.field !== f), sort!]; return; }
					const [m, down] = x.split(":");
					d.sorts = [...d.sorts.filter((y) => y.field !== f), ...(x ? [{ field: f, down: down === "1", ...(m ? { measure: Number(m) } : {}) }] : [])];
				});
			});
			o.settingEl.addClass("ingot-pivot-shown");
		};
		/** Excel's Group for a field of numbers: by how many, starting and ending where (empty: the least and the most). */
		const grouping = (f: number) => {
			if (!this.numbers.includes(f)) return;
			const s = new Setting(el).setName("Grouped by"), has = () => d.numberGroups.find((g) => g.field === f);
			const box = (label: string, hint: string, value: number | undefined, set: (g: NumberGroups | undefined, v: number | undefined) => void) => s.addText((t) => {
				t.setPlaceholder(hint).setValue(value === undefined || Number.isNaN(value) ? "" : String(value)).onChange((v) => { set(has(), v.trim() ? Number(v.trim()) : undefined); });
				t.inputEl.setAttribute("aria-label", label);
				t.inputEl.inputMode = "decimal";
			});
			let start = has()?.start, end = has()?.end;
			const ends = () => ({ ...(start === undefined ? {} : { start }), ...(end === undefined ? {} : { end }) });
			const put = (g: NumberGroups | undefined) => { d.numberGroups = [...d.numberGroups.filter((x) => x.field !== f), ...(g ? [g] : [])]; };
			box("Grouped by", "Not grouped", has()?.step, (_, step) => put(step === undefined ? undefined : { field: f, step, ...ends() }));
			box("Starting at", "From: auto", start, (g, v) => { start = v; if (g) put({ field: f, step: g.step, ...ends() }); });
			box("Ending at", "To: auto", end, (g, v) => { end = v; if (g) put({ field: f, step: g.step, ...ends() }); });
			s.settingEl.addClasses(["ingot-pivot-shown", "ingot-pivot-group"]);
		};
		/** The same for dates: how many days go in a group, and the first and last day (empty: the data's own). */
		const dated = (n: number, first: boolean) => {
			const { field, unit } = fieldUnit(width, n);
			if (!isDateUnit(unit) || !this.dates.includes(field) || !first) return;
			const s = new Setting(el).setName(`${this.fields[field] ?? "Dates"} grouped`), had = d.dateRules.find((g) => g.field === field);
			let { days, start, end } = had ?? {} as Partial<DateRule>;
			const put = () => { const some = (days !== undefined && days !== 1) || start !== undefined || end !== undefined; d.dateRules = [...d.dateRules.filter((g) => g.field !== field), ...(some ? [{ field, ...(days === undefined || days === 1 ? {} : { days }), ...(start === undefined ? {} : { start }), ...(end === undefined ? {} : { end }) }] : [])]; };
			if (unit === "days") s.addText((t) => {
				t.setPlaceholder("Days in each: 1").setValue(days === undefined || Number.isNaN(days) ? "" : String(days)).onChange((v) => { days = v.trim() ? Number(v.trim()) : undefined; put(); });
				t.inputEl.setAttribute("aria-label", "Days in each group");
				t.inputEl.inputMode = "numeric";
			});
			const day = (label: string, value: number | undefined, set: (v: number | undefined) => void) => s.addText((t) => {
				t.inputEl.type = "date";
				t.inputEl.setAttribute("aria-label", label);
				t.inputEl.setAttribute("title", `${label} (empty: the data's own)`);
				t.setValue(value === undefined || !Number.isFinite(value) ? "" : isoSecond(value, this.date1904).slice(0, 10)).onChange((v) => { set(v ? serialOf(v, this.date1904) : undefined); put(); });
			});
			day("Starting at", start, (v) => { start = v; });
			day("Ending at", end, (v) => { end = v; });
			s.settingEl.addClasses(["ingot-pivot-shown", "ingot-pivot-group"]);
		};
		const firstOf = (n: number) => [...d.rows, ...d.cols].filter((x) => fieldUnit(width, x).field === fieldUnit(width, n).field).sort((a, b) => a - b)[0] === n;
		const typed = (s: Setting, f: number, has: PivotFilter, kind: number) => {
			const put = (next: PivotFilter) => { d.shows = [...d.shows.filter((x) => x.field !== f), next]; };
			const by = PIVOT_FILTERS[kind]!.by;
			let text = filterText(has), measure = has.measure ?? 0;
			s.addText((t) => { t.setValue(text).onChange((v) => { text = v; put(makeFilter(f, kind, text, measure)); }); t.inputEl.setAttribute("aria-label", "Filter by"); if (by) t.inputEl.inputMode = "decimal"; });
			if (by && d.values.length > 1) s.addDropdown((dd) => {
				d.values.forEach((v, i) => { dd.addOption(String(i), `by ${valueName(v.fn, named(v.field))}`); });
				dd.setValue(String(measure)).onChange((x) => { measure = Number(x); put(makeFilter(f, kind, text, measure)); });
			});
		};
		const named = (n: number) => d.calculated[calcAt(width, n)]?.name || (calcAt(width, n) >= 0 ? "Calculated field" : fieldLabel(this.fields, n));
		/** A field no longer in the rows or columns has no filter, and no order. */
		const placed = () => {
			const has = (x: { field: number }) => d.rows.includes(x.field) || d.cols.includes(x.field);
			d.shows = d.shows.filter(has);
			d.sorts = d.sorts.filter(has);
			// Several days in a group are the days field's; without it only the start and end stay.
			d.dateRules = d.dateRules.flatMap((g) => {
				if (g.days === undefined || [...d.rows, ...d.cols, ...d.filters].includes(groupField(width, g.field, "days"))) return [g];
				const { days: _, ...rest } = g;
				return rest.start === undefined && rest.end === undefined ? [] : [rest];
			});
		};
		const add = (text: string, run: () => void) => new Setting(el).addButton((b) => {
			b.setButtonText(text).onClick(() => { run(); this.draw(); });
			b.buttonEl.type = "button";
		});
		/** The first field not yet in the rows, columns or filters. */
		const free = () => { const used = [...d.rows, ...d.cols, ...d.filters].map((n) => fieldUnit(width, n).field); return Math.max(0, this.fields.findIndex((_, i) => !used.includes(i))); };
		d.rows.forEach((r, i) => {
			const s = new Setting(el).setName(i === 0 ? "Rows" : "Then");
			pick(s, r, true, (v) => { d.rows[i] = v; });
			remove(s, "row field", d.rows, i, placed);
			grouping(r);
			dated(r, firstOf(r));
			shown(r);
		});
		add("Add row field", () => d.rows.push(free()));
		d.cols.forEach((c, i) => {
			const s = new Setting(el).setName(i === 0 ? "Columns" : "Then");
			pick(s, c, true, (v) => { d.cols[i] = v; });
			remove(s, "column field", d.cols, i, placed);
			grouping(c);
			dated(c, firstOf(c));
			shown(c);
		});
		add("Add column field", () => d.cols.push(free()));
		d.values.forEach((v, i) => {
			const s = new Setting(el).setName(i === 0 ? "Values" : "And");
			s.addDropdown((dd) => {
				// Excel sums a calculated field, whatever is asked.
				for (const f of calcAt(width, v.field) >= 0 ? PIVOT_FNS.filter((x) => x.fn === "sum") : PIVOT_FNS) dd.addOption(f.fn, f.label);
				dd.setValue(v.fn).onChange((x) => { v.fn = x as PivotFn; });
			});
			pick(s, v.field, false, (x) => { v.field = x; if (calcAt(width, x) >= 0) v.fn = "sum"; });
			if (d.values.length > 1) remove(s, "value", d.values, i, () => {
				// Filters and orders by a value after it follow it; one by the value itself goes.
				const follow = <T extends { measure?: number }>(list: T[]) => list.flatMap((x) => (x.measure === undefined || x.measure < i ? [x] : x.measure === i ? [] : [{ ...x, measure: x.measure - 1 }]));
				d.shows = follow(d.shows);
				d.sorts = follow(d.sorts);
			});
			// Excel's Show Values As, and the row or column field it goes along.
			const as = v.show?.as ?? "normal", along = (x: string) => !!PIVOT_SHOWS.find((k) => k.as === x)?.along;
			const how = new Setting(el).setName("Shown as").addDropdown((dd) => {
				for (const k of PIVOT_SHOWS) dd.addOption(k.as, k.label);
				if (!PIVOT_SHOWS.some((k) => k.as === as)) dd.addOption(as, "As set in Excel");
				dd.setValue(as).onChange((x) => {
					v.show = x === "normal" ? undefined : along(x) ? { as: x, base: v.show?.base ?? d.rows[0] ?? d.cols[0] } : { as: x };
					this.draw();
				});
			});
			if (along(as)) how.addDropdown((dd) => {
				const placed = [...d.rows, ...d.cols];
				for (const f of placed) dd.addOption(String(f), `along ${fieldLabel(this.fields, f)}`);
				if (!placed.includes(v.show?.base ?? -1)) dd.addOption("-1", "along…");
				dd.setValue(String(placed.includes(v.show?.base ?? -1) ? v.show!.base : -1)).onChange((x) => { v.show = { as, base: Number(x) }; });
			});
		});
		d.calculated.forEach((c, i) => {
			const s = new Setting(el).setName(i === 0 ? "Calculated fields" : "And");
			s.addText((t) => { t.setPlaceholder("Name").setValue(c.name).onChange((v) => { c.name = v; }); t.inputEl.setAttribute("aria-label", "Name"); });
			s.addText((t) => { t.setPlaceholder("=Amount*2").setValue(c.formula).onChange((v) => { c.formula = v; }); t.inputEl.setAttribute("aria-label", "Formula"); });
			const at = calcNumber(width, i);
			// One that's a value stays until its value goes.
			if (!d.values.some((v) => v.field === at)) remove(s, "calculated field", d.calculated, i, () => { for (const v of d.values) if (v.field > at) v.field--; });
		});
		add("Add calculated field", () => { d.calculated.push({ name: "", formula: "" }); d.values.push({ field: calcNumber(width, d.calculated.length - 1), fn: "sum" }); });
		d.items.forEach((c, i) => {
			const s = new Setting(el).setName(i === 0 ? "Calculated items" : "And");
			s.settingEl.addClass("ingot-pivot-group");
			const of = [...new Set([...d.rows, ...d.cols, c.field])].filter((f) => f < width);
			s.addDropdown((dd) => {
				for (const f of of) dd.addOption(String(f), `in ${this.fields[f]!}`);
				dd.setValue(String(c.field)).onChange((v) => { c.field = Number(v); });
				dd.selectEl.setAttribute("aria-label", "Field of the calculated item");
			});
			s.addText((t) => { t.setPlaceholder("Name").setValue(c.name).onChange((v) => { c.name = v; }); t.inputEl.setAttribute("aria-label", "Calculated item name"); });
			s.addText((t) => { t.setPlaceholder("=East+West").setValue(c.formula).onChange((v) => { c.formula = v; }); t.inputEl.setAttribute("aria-label", "Calculated item formula"); });
			remove(s, "calculated item", d.items, i);
		});
		if ([...d.rows, ...d.cols].some((f) => f < width)) add("Add calculated item", () => { d.items.push({ field: [...d.rows, ...d.cols].find((f) => f < width)!, name: "", formula: "" }); });
		add("Add value", () => d.values.push({ field: Math.max(0, ...d.values.map((v) => v.field).filter((f) => f < width).slice(-1)), fn: "count" }));
		d.filters.forEach((f, i) => {
			const s = new Setting(el).setName(i === 0 ? "Filters" : "And");
			pick(s, f, true, (v) => { d.filters[i] = v; });
			remove(s, "filter", d.filters, i);
			grouping(f);
		});
		add("Add filter", () => d.filters.push(free()));
		if (d.values.length > 1) new Setting(el).setName("Values go in").addDropdown((dd) => dd.addOption("cols", "Columns").addOption("rows", "Rows").setValue(d.valuesOnRows ? "rows" : "cols").onChange((v) => { d.valuesOnRows = v === "rows"; d.valuesAt = undefined; }));
		new Setting(el).setName("Layout").addDropdown((dd) => dd.addOption("compact", "Compact").addOption("outline", "Outline").addOption("tabular", "Tabular").setValue(d.layout).onChange((v) => { d.layout = v as PivotForm; }));
		new Setting(el).setName("Subtotals").addDropdown((dd) => {
			if (!d.subtotals) dd.addOption("", "As each field has them");
			dd.addOption("top", "At the top").addOption("bottom", "At the bottom").addOption("off", "None").setValue(d.subtotals ?? "").onChange((v) => { d.subtotals = (v || undefined) as PivotSubtotals | undefined; });
		});
		new Setting(el).setName("Grand total row").addToggle((t) => t.setValue(d.grandRow).onChange((v) => { d.grandRow = v; }));
		new Setting(el).setName("Grand total column").addToggle((t) => t.setValue(d.grandCol).onChange((v) => { d.grandCol = v; }));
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

/** Group pivot items: the items of a pivot table's field to tick, and the group's name. `now`: the items ticked at first. */
export class PivotItemsModal extends Modal {
	private saved = false;

	constructor(app: App, private of: PickedField, private now: string[], private done: (groups: PickedGroup[]) => void) {
		super(app);
	}

	onOpen(): void {
		const { of } = this, el = this.contentEl, at = of.group, was = at === undefined ? undefined : of.groups[at];
		this.setTitle(`Group ${of.heading} items`);
		let name = was?.name ?? nextGroupName(of);
		const ticked = new Set(this.now);
		textInput(new Setting(el).setName("Group name"), name, "Group name", (v) => { name = v; });
		const list = el.createDiv({ cls: "ingot-pick-items", attr: { role: "group", "aria-label": `${of.heading} items` } });
		for (const it of of.items) {
			const row = list.createEl("label"), box = row.createEl("input", { attr: { type: "checkbox" } });
			box.checked = ticked.has(it.key);
			box.addEventListener("change", () => { if (box.checked) ticked.add(it.key); else ticked.delete(it.key); });
			row.createSpan({ text: it.label });
			const other = of.groups.find((g, i) => i !== at && g.keys.includes(it.key));
			if (other) row.createSpan({ text: `in ${other.name}`, cls: "ingot-pick-in" });
		}
		const error = el.createDiv({ cls: "ingot-sheet-error mod-warning" });
		const save = (keys: string[]) => {
			if (this.saved) return;
			const groups = withGroup(of, name, keys, at);
			if (typeof groups === "string") { error.setText(groups); return; }
			this.saved = true;
			this.close();
			this.done(groups);
		};
		buttons(el, () => this.close(), () => save(of.items.map((i) => i.key).filter((k) => ticked.has(k))), was ? { text: "Ungroup", run: () => save([]) } : undefined);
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
export function describeRule(rule: CondRule, shown: (formula: string) => string = (s) => `=${s}`): string {
	const f = (s: string | undefined) => s === undefined ? "" : /^"(?:[^"]|"")*"$/.test(s) ? s : shown(s);
	switch (rule.type) {
		case "cellIs": {
			const op = OPERATOR_WORDS.get(rule.operator ?? "") ?? rule.operator ?? "";
			return /between/i.test(rule.operator ?? "") ? `Cell value ${op} ${f(rule.formulas[0])} and ${f(rule.formulas[1])}` : `Cell value ${op} ${f(rule.formulas[0])}`;
		}
		case "containsText": return `Cell value contains "${rule.text ?? ""}"`;
		case "notContainsText": return `Cell value doesn't contain "${rule.text ?? ""}"`;
		case "beginsWith": return `Cell value begins with "${rule.text ?? ""}"`;
		case "endsWith": return `Cell value ends with "${rule.text ?? ""}"`;
		case "expression": return `Formula: ${shown(rule.formulas[0] ?? "")}`;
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
