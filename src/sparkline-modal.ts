import { App, Modal, Setting } from "obsidian";
import { SPARKLINE_KINDS, SparklineChange, SparklineColor, SparklineKind, SparklineLook, SparklineShow, typedNumber } from "./sparkline-edit";
import type { SparklineGroup } from "./sparklines";

/** The points a sparkline can pick out, and the colour each takes, in the order Excel's Sparkline tab lists them. */
const POINTS: { show: SparklineShow; color: SparklineColor; label: string }[] = [
	{ show: "high", color: "high", label: "High point" }, { show: "low", color: "low", label: "Low point" }, { show: "negative", color: "negative", label: "Negative points" },
	{ show: "first", color: "first", label: "First point" }, { show: "last", color: "last", label: "Last point" }, { show: "markers", color: "markers", label: "Markers" },
];
const LIMITS: { type: SparklineGroup["min"]["type"]; label: string }[] = [{ type: "individual", label: "Automatic for each" }, { type: "group", label: "The same for all" }, { type: "custom", label: "A number" }];
const EMPTY: { empty: SparklineGroup["empty"]; label: string }[] = [{ empty: "gap", label: "A gap" }, { empty: "zero", label: "Zero" }, { empty: "span", label: "Joined across" }];

/** What the window starts from: a group's data and place ("" when its cells aren't one block) and its look. */
export interface SparklineFacts { data: string; at: string; look: SparklineLook }

/** Makes sparklines, or changes a group of them. `save` gets what was picked (only what changed, for a group there is)
 *  and answers with why it couldn't be saved, or null once it was; the window stays open on a reason. */
export class SparklineModal extends Modal {
	private busy = false;

	constructor(app: App, private facts: SparklineFacts, private save: (change: SparklineChange) => Promise<string | null>, private inserting = false) {
		super(app);
	}

	onOpen(): void {
		const { facts, inserting } = this, { look } = facts;
		this.setTitle(inserting ? "Insert sparklines" : "Edit sparklines");
		const form = this.contentEl.createEl("form", { cls: "ingot-chart-form" });
		let { data, at } = facts, type: SparklineKind = look.type, weight = String(look.weight), empty = look.empty, rightToLeft = look.rightToLeft;
		const show = { ...look.show }, colors = { ...look.colors };
		const limits = { min: { type: look.min.type, text: look.min.value === undefined ? "" : String(look.min.value) }, max: { type: look.max.type, text: look.max.value === undefined ? "" : String(look.max.value) } };
		// Settings only some kinds have, shown as the kind is picked: a line's width and markers.
		const lineOnly: Setting[] = [];
		const fit = () => { for (const s of lineOnly) s.settingEl.toggle(type === "line"); };

		new Setting(form).setName("Kind").addDropdown((d) => {
			for (const k of SPARKLINE_KINDS) d.addOption(k.kind, k.label);
			d.setValue(type).onChange((v) => {
				type = v as SparklineKind;
				fit();
			});
			d.selectEl.addClass("ingot-sparkline-kind");
		});
		const range = (name: string, desc: string, value: string, placeholder: string, cls: string, set: (v: string) => void) => new Setting(form).setName(name).setDesc(desc).addText((t) => {
			t.setPlaceholder(placeholder).setValue(value).onChange(set);
			t.inputEl.addClasses(["ingot-chart-data", cls]);
		});
		range("Data", !inserting && !facts.data ? "These sparklines' cells aren't one block. New ones typed here take their place." : "The cells to draw, like B2:G6: numbers only, without headings.", data, "B2:G6", "ingot-sparkline-data", (v) => (data = v));
		range("Place", "Where the sparklines go: a cell for each row or column of the data, like H2:H6.", at, "H2:H6", "ingot-sparkline-at", (v) => (at = v));

		new Setting(form).setName("Points to show").setDesc("Each kind of point in a colour of its own.").setHeading();
		const color = (s: Setting, key: SparklineColor) => s.addColorPicker((p) => { p.setValue(colors[key]).onChange((v) => (colors[key] = v)); });
		const main = new Setting(form).setName("Sparkline colour");
		color(main, "series");
		main.controlEl.addClass("ingot-sparkline-color");
		for (const point of POINTS) {
			const s = new Setting(form).setName(point.label).addToggle((t) => {
				t.setValue(show[point.show]).onChange((v) => (show[point.show] = v));
				t.toggleEl.addClass(`ingot-sparkline-${point.show}`);
			});
			color(s, point.color);
			if (point.show === "markers") lineOnly.push(s);
		}
		lineOnly.push(new Setting(form).setName("Line width").setDesc("In points.").addText((t) => {
			t.setValue(weight).onChange((v) => (weight = v));
			t.inputEl.inputMode = "decimal";
			t.inputEl.addClass("ingot-sparkline-weight");
		}));

		new Setting(form).setName("Axis").setHeading();
		const axis = new Setting(form).setName("Show axis").setDesc("A line at zero, when the data crosses it.").addToggle((t) => {
			t.setValue(show.axis).onChange((v) => (show.axis = v));
			t.toggleEl.addClass("ingot-sparkline-axis");
		});
		color(axis, "axis");
		for (const [key, name] of [["min", "Lowest value"], ["max", "Highest value"]] as const) {
			let field: HTMLInputElement | null = null;
			new Setting(form).setName(name).addDropdown((d) => {
				for (const l of LIMITS) d.addOption(l.type, l.label);
				d.setValue(limits[key].type).onChange((v) => {
					limits[key].type = v as SparklineGroup["min"]["type"];
					field?.toggle(v === "custom");
				});
				d.selectEl.addClass(`ingot-sparkline-${key}`);
			}).addText((t) => {
				t.setValue(limits[key].text).onChange((v) => (limits[key].text = v));
				t.inputEl.addClass(`ingot-sparkline-${key}-value`);
				t.inputEl.setAttr("aria-label", name);
				field = t.inputEl;
				field.toggle(limits[key].type === "custom");
			});
		}
		new Setting(form).setName("Empty cells").addDropdown((d) => {
			for (const e of EMPTY) d.addOption(e.empty, e.label);
			d.setValue(empty).onChange((v) => (empty = v as SparklineGroup["empty"]));
			d.selectEl.addClass("ingot-sparkline-empty");
		});
		new Setting(form).setName("Right to left").setDesc("Draw the first value at the right.").addToggle((t) => {
			t.setValue(rightToLeft).onChange((v) => (rightToLeft = v));
			t.toggleEl.addClass("ingot-sparkline-rtl");
		});
		fit();

		const error = form.createDiv({ cls: "ingot-chart-error mod-warning" });
		let saveButton: HTMLButtonElement | null = null;
		const limit = (key: "min" | "max"): SparklineGroup["min"] => (limits[key].type === "custom" ? { type: "custom", value: typedNumber(limits[key].text) } : { type: limits[key].type });
		const submit = async () => {
			if (this.busy) return;
			const change: SparklineChange = {};
			if (inserting || data.trim() !== facts.data || at.trim() !== facts.at) Object.assign(change, { data: data.trim(), at: at.trim() });
			if (type !== look.type) change.type = type;
			const points = Object.entries(show).filter(([k, v]) => v !== look.show[k as SparklineShow]);
			if (points.length) change.show = Object.fromEntries(points);
			const painted = Object.entries(colors).filter(([k, v]) => v.toLowerCase() !== look.colors[k as SparklineColor].toLowerCase());
			if (painted.length) change.colors = Object.fromEntries(painted);
			if (type === "line" && typedNumber(weight) !== look.weight) change.weight = typedNumber(weight);
			for (const key of ["min", "max"] as const) {
				const now = limit(key);
				if (now.type !== look[key].type || (now.type === "custom" && now.value !== look[key].value)) change[key] = now;
			}
			if (empty !== look.empty) change.empty = empty;
			if (rightToLeft !== look.rightToLeft) change.rightToLeft = rightToLeft;
			if (!Object.keys(change).length) {
				this.close();
				return;
			}
			this.busy = true;
			saveButton?.setAttr("disabled", "true");
			error.setText("");
			const why = await this.save(change).catch((e: Error) => e.message);
			this.busy = false;
			saveButton?.removeAttribute("disabled");
			if (why) error.setText(why);
			else this.close();
		};
		form.addEventListener("submit", (evt) => {
			evt.preventDefault();
			void submit();
		});
		// Not submit buttons, as in the chart window: on phones Cancel would save.
		new Setting(form)
			.addButton((b) => {
				b.setButtonText("Cancel").onClick(() => this.close());
				b.buttonEl.type = "button";
			})
			.addButton((b) => {
				b.setButtonText(inserting ? "Insert" : "Save").setCta().onClick(() => void submit());
				b.buttonEl.type = "button";
				saveButton = b.buttonEl;
			});
	}

	onClose(): void {
		this.contentEl.empty();
	}
}
