import { App, Modal, Setting } from "obsidian";
import { PERIODS, type ColumnFilter, type FilterCondition, type FilterOp, type Period } from "./filter";

export interface FilterChoice {
	/** The values listed, in order, and whether the column has empty cells. */
	values: string[];
	blank: boolean;
	/** The column's filter now, or null when it isn't filtered. */
	now: ColumnFilter | null;
	sort: (descending: boolean) => void;
	/** The column's new filter, or null to clear it. */
	apply: (filter: ColumnFilter | null) => void;
	/** A saved condition's value as it's typed in the reader's language (1,5 in German). */
	typed?: (val: string) => string;
	/** No average, date period or icon filters (an .ods file has no form for them). */
	basic?: boolean;
	/** The column has dates, so it can be filtered by a date period. */
	dates?: boolean;
	/** The cell colours (null: no fill) and font colours its cells show, to filter by; empty when they're all alike. */
	colors?: { cell: boolean; css: string | null }[];
	/** The icons of conditional formatting its cells show (id null: no icon), to filter by. */
	icons?: { set: string; id: number | null; glyph?: string; color?: string }[];
}

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
/** A date period as Excel's Date Filters list it. */
export function periodLabel(p: Period): string {
	if (/^Q\d$/.test(p)) return `Quarter ${p.slice(1)}`;
	if (/^M\d+$/.test(p)) return MONTHS[Number(p.slice(1)) - 1]!;
	if (p === "yearToDate") return "Year to date";
	return p.replace(/([A-Z])/g, " $1").replace(/^./, (c) => c.toUpperCase()).replace(/ (\w)/g, (_m, c: string) => ` ${c.toLowerCase()}`);
}

/** Excel's Custom Filter choices: each one comparison, the text ones by wildcards. */
const CONDITIONS: [string, string][] = [
	["equals", "equal"], ["does not equal", "notEqual"], ["is greater than", "greaterThan"], ["is greater than or equal to", "greaterThanOrEqual"],
	["is less than", "lessThan"], ["is less than or equal to", "lessThanOrEqual"], ["begins with", "begins"], ["ends with", "ends"],
	["contains", "contains"], ["does not contain", "notContains"],
];

/** A saved condition as the choice shown for it: "abc*" with equals reads as "begins with abc". */
export function conditionShown(c: FilterCondition): { kind: string; text: string } {
	const plain = (s: string) => !/(^|[^~])[*?]/.test(s);
	const v = c.val;
	if (c.op === "equal" || c.op === "notEqual") {
		if (v.length > 2 && v.startsWith("*") && v.endsWith("*") && !v.endsWith("~*") && plain(v.slice(1, -1))) return { kind: c.op === "equal" ? "contains" : "notContains", text: v.slice(1, -1) };
		if (c.op === "equal" && v.length > 1 && v.endsWith("*") && !v.endsWith("~*") && plain(v.slice(0, -1))) return { kind: "begins", text: v.slice(0, -1) };
		if (c.op === "equal" && v.length > 1 && v.startsWith("*") && plain(v.slice(1))) return { kind: "ends", text: v.slice(1) };
	}
	return { kind: c.op, text: v };
}

/** A choice and its text as the condition Excel saves. */
export function conditionSaved(kind: string, text: string): FilterCondition {
	switch (kind) {
		case "begins": return { op: "equal", val: `${text}*` };
		case "ends": return { op: "equal", val: `*${text}` };
		case "contains": return { op: "equal", val: `*${text}*` };
		case "notContains": return { op: "notEqual", val: `*${text}*` };
		default: return { op: kind as FilterOp, val: text };
	}
}

/** A filter button's list, as in Excel: sort, search, tick the values to show, Clear filter. */
export class FilterModal extends Modal {
	constructor(app: App, private title: string, private choice: FilterChoice) {
		super(app);
	}

	onOpen(): void {
		const c = this.choice;
		this.setTitle(this.title);
		this.contentEl.addClass("ingot-filter");
		new Setting(this.contentEl)
			.addButton((b) => {
				b.setButtonText("Sort A to Z").onClick(() => { this.close(); c.sort(false); });
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("Sort Z to A").onClick(() => { this.close(); c.sort(true); });
				b.buttonEl.type = "button";
			});
		const now = c.now;
		let by = !now || "values" in now ? "values" : "custom" in now ? "custom" : "top10" in now ? "top10" : "dynamic" in now ? now.dynamic
			: "period" in now ? "period" : "color" in now ? "color" : "icon" in now ? "icon" : "values";
		const colors = c.colors ?? [], icons = c.icons ?? [];
		const panes: Record<string, HTMLElement> = {};
		new Setting(this.contentEl).setName("Filter by").addDropdown((d) => d
			.addOption("values", "Values").addOption("custom", "Condition")
			.addOption("top10", "Top or bottom")
			.then((d) => { if (!c.basic || by === "aboveAverage" || by === "belowAverage") d.addOption("aboveAverage", "Above average").addOption("belowAverage", "Below average"); })
			.then((d) => { if (!c.basic && (c.dates || by === "period")) d.addOption("period", "Date period"); })
			.then((d) => { if (colors.length || by === "color") d.addOption("color", "Colour"); })
			.then((d) => { if (!c.basic && (icons.length || by === "icon")) d.addOption("icon", "Icon"); })
			.setValue(by).onChange((v) => {
				by = v;
				for (const [k, el] of Object.entries(panes)) el.toggle(k === v);
			}));
		const valuesPane = panes.values = this.contentEl.createDiv();
		const customPane = panes.custom = this.contentEl.createDiv();
		const topPane = panes.top10 = this.contentEl.createDiv();
		panes.aboveAverage = this.contentEl.createDiv({ text: "Shows the rows whose number is above the column's average.", cls: "setting-item-description" });
		panes.belowAverage = this.contentEl.createDiv({ text: "Shows the rows whose number is below the column's average.", cls: "setting-item-description" });
		const periodPane = panes.period = this.contentEl.createDiv();
		const colorPane = panes.color = this.contentEl.createDiv({ cls: "ingot-filter-list" });
		const iconPane = panes.icon = this.contentEl.createDiv({ cls: "ingot-filter-list" });
		for (const [k, el] of Object.entries(panes)) el.toggle(k === by);

		// A condition, or two joined by And or Or, as Excel's Custom AutoFilter.
		const saved = now && "custom" in now ? now.custom.map(conditionShown) : [];
		const rules = [0, 1].map((i) => ({ kind: saved[i]?.kind ?? (i ? "" : "equal"), text: saved[i] ? c.typed?.(saved[i].text) ?? saved[i].text : "" }));
		let and = now && "custom" in now ? now.and : true;
		rules.forEach((rule, i) => {
			const s = new Setting(customPane).setName(i ? "" : "Show rows where the value");
			if (i) s.addDropdown((d) => d.addOption("and", "And").addOption("or", "Or").setValue(and ? "and" : "or").onChange((v) => { and = v === "and"; }));
			s.addDropdown((d) => {
				if (i) d.addOption("", "(none)");
				for (const [label, kind] of CONDITIONS) d.addOption(kind, label);
				d.setValue(rule.kind).onChange((v) => { rule.kind = v; });
			});
			s.addText((t) => t.setPlaceholder("Value; * and ? as wildcards").setValue(rule.text).onChange((v) => { rule.text = v; }));
		});

		// Top or bottom items or percent.
		const top = now && "top10" in now ? { ...now.top10 } : { top: true, percent: false, val: 10 };
		new Setting(topPane).setName("Show")
			.addDropdown((d) => d.addOption("top", "Top").addOption("bottom", "Bottom").setValue(top.top ? "top" : "bottom").onChange((v) => { top.top = v === "top"; }))
			.addText((t) => {
				t.inputEl.type = "number";
				t.inputEl.min = "1";
				t.setValue(String(top.val)).onChange((v) => { top.val = Number(v); });
			})
			.addDropdown((d) => d.addOption("items", "items").addOption("percent", "percent").setValue(top.percent ? "percent" : "items").onChange((v) => { top.percent = v === "percent"; }));
		// A date period, as of today.
		let period: Period = now && "period" in now ? now.period : "thisMonth";
		new Setting(periodPane).setName("Show dates in")
			.addDropdown((d) => {
				for (const p of PERIODS) d.addOption(p, periodLabel(p));
				d.setValue(period).onChange((v) => { period = v as Period; });
			});

		// A cell or font colour, or an icon: one of those the column shows, as Excel's Filter by Color lists them.
		const pick = <T,>(pane: HTMLElement, name: string, items: T[], isNow: (t: T) => boolean, draw: (el: HTMLElement, t: T) => void) => {
			let picked = items.find(isNow) ?? items[0];
			items.forEach((t, i) => {
				const el = pane.createEl("label", { cls: "ingot-filter-item" });
				const radio = el.createEl("input", { attr: { type: "radio", name, value: String(i) } });
				radio.checked = t === picked;
				radio.addEventListener("change", () => { if (radio.checked) picked = t; });
				draw(el, t);
			});
			return () => picked;
		};
		const color = pick(colorPane, "ingot-filter-color", colors, (k) => !!now && "color" in now && now.color.cell === k.cell && (now.color.css ?? null) === k.css, (el, k) => {
			const swatch = el.createSpan({ cls: "ingot-filter-swatch" });
			if (k.css) swatch.style.backgroundColor = k.css;
			el.createSpan({ text: k.cell ? (k.css ? `Cell colour ${k.css.toUpperCase()}` : "No fill") : (k.css ? `Font colour ${k.css.toUpperCase()}` : "Automatic font colour") });
		});
		const icon = pick(iconPane, "ingot-filter-icon", icons, (k) => !!now && "icon" in now && now.icon.id === k.id, (el, k) => {
			if (k.id === null) { el.createSpan({ text: "No icon" }); return; }
			const g = el.createSpan({ text: k.glyph ?? "?", cls: "ingot-filter-icon" });
			if (k.color) g.style.color = k.color;
			el.createSpan({ text: `Icon ${k.id + 1} of ${k.set}` });
		});
		const error = this.contentEl.createDiv({ cls: "ingot-sheet-error mod-warning" });

		const search = valuesPane.createEl("input", { cls: "ingot-filter-search", attr: { type: "search", placeholder: "Search", "aria-label": "Search values" } });
		const list = valuesPane.createDiv({ cls: "ingot-filter-list" });
		const lower = (v: string) => v.toLowerCase();
		const boxes: { value: string | null; row: HTMLElement; box: HTMLInputElement }[] = [];
		const row = (label: string, checked: boolean) => {
			const el = list.createEl("label", { cls: "ingot-filter-item" });
			const box = el.createEl("input", { attr: { type: "checkbox" } });
			box.checked = checked;
			el.createSpan({ text: label });
			return { el, box };
		};
		const all = row("(Select all)", true);
		const shown = now && "values" in now ? { values: new Set(now.values.map(lower)), blank: now.blank } : null;
		for (const v of c.values) {
			const { el, box } = row(v, !shown || shown.values.has(lower(v)));
			boxes.push({ value: v, row: el, box });
		}
		if (c.blank) {
			const { el, box } = row("(Blanks)", !shown || shown.blank);
			boxes.push({ value: null, row: el, box });
		}
		const visible = () => boxes.filter((b) => b.row.style.display !== "none");
		const sync = () => {
			const v = visible();
			all.box.checked = v.length > 0 && v.every((b) => b.box.checked);
			all.box.indeterminate = !all.box.checked && v.some((b) => b.box.checked);
		};
		sync();
		all.box.addEventListener("change", () => {
			for (const b of visible()) b.box.checked = all.box.checked;
			sync();
		});
		for (const b of boxes) b.box.addEventListener("change", sync);
		search.addEventListener("input", () => {
			const q = lower(search.value.trim());
			for (const b of boxes) b.row.setCssStyles({ display: !q || lower(b.value ?? "(blanks)").includes(q) ? "" : "none" });
			sync();
		});
		const ok = () => {
			if (by === "custom") {
				const set = rules.filter((r) => r.kind);
				if (!set.length || set.some((r) => r.text === "" && !["equal", "notEqual"].includes(r.kind))) {
					error.setText("Type a value to compare with.");
					return;
				}
				this.close();
				c.apply({ custom: set.map((r) => conditionSaved(r.kind, r.text)), and });
				return;
			}
			if (by === "top10") {
				if (!(top.val >= 1) || top.val > (top.percent ? 100 : 500)) {
					error.setText(top.percent ? "Choose a percent from 1 to 100." : "Choose a number of items from 1 to 500.");
					return;
				}
				this.close();
				c.apply({ top10: { ...top, val: Math.floor(top.val) } });
				return;
			}
			if (by === "period") {
				this.close();
				c.apply({ period });
				return;
			}
			if (by === "color" || by === "icon") {
				const k = by === "color" ? color() : undefined, i = by === "icon" ? icon() : undefined;
				if (!k && !i) return;
				this.close();
				c.apply(k ? { color: { cell: k.cell, css: k.css } } : { icon: { set: i!.set, id: i!.id } });
				return;
			}
			if (by === "aboveAverage" || by === "belowAverage") {
				this.close();
				c.apply({ dynamic: by });
				return;
			}
			// With a search, only the values found show, as in Excel.
			const q = search.value.trim();
			const picked = boxes.filter((b) => b.box.checked && (!q || b.row.style.display !== "none"));
			if (!picked.length) return; // as in Excel, something has to show
			this.close();
			if (picked.length === boxes.length) c.apply(null);
			else c.apply({ values: picked.flatMap((b) => (b.value === null ? [] : [b.value])), blank: picked.some((b) => b.value === null) });
		};
		new Setting(this.contentEl)
			.addButton((b) => {
				b.setButtonText("Clear filter").onClick(() => { this.close(); c.apply(null); });
				b.setDisabled(!now);
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText("OK").setCta().onClick(ok);
				b.buttonEl.type = "button";
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
