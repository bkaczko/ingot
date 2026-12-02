import { syntaxTree } from "@codemirror/language";
import { RangeSetBuilder, StateEffect } from "@codemirror/state";
import { Decoration, DecorationSet, EditorView, ViewPlugin, ViewUpdate, WidgetType } from "@codemirror/view";
import { editorInfoField, editorLivePreviewField } from "obsidian";
import type IngotPlugin from "./main";
import { CELL_PREFIX } from "./live-cell";

/** Sent to every editor when a workbook changes, so its cell values redraw. */
export const refreshCells = StateEffect.define<null>();

class CellWidget extends WidgetType {
	constructor(private plugin: IngotPlugin, private spec: string, private sourcePath: string, private version: number) {
		super();
	}

	eq(other: CellWidget): boolean {
		return other.spec === this.spec && other.sourcePath === this.sourcePath && other.version === this.version;
	}

	toDOM(): HTMLElement {
		const span = createSpan({ cls: "ingot-cell" });
		void this.plugin.fillCell(span, this.spec, this.sourcePath);
		return span;
	}

	ignoreEvent(): boolean {
		return false;
	}
}

/**
 * Shows `cell: file.xlsx#Sheet!B4` as its value in Live Preview, like the Reading view post-processor does. The raw text
 * comes back while the cursor is inside it, so it stays editable.
 */
export function cellValuesInEditor(plugin: IngotPlugin) {
	return ViewPlugin.fromClass(
		class {
			decorations: DecorationSet;

			constructor(view: EditorView) {
				this.decorations = this.build(view);
			}

			update(u: ViewUpdate): void {
				const refreshed = u.transactions.some((t) => t.effects.some((e) => e.is(refreshCells)));
				const modeChanged = u.startState.field(editorLivePreviewField) !== u.state.field(editorLivePreviewField);
				if (u.docChanged || u.viewportChanged || u.selectionSet || refreshed || modeChanged) this.decorations = this.build(u.view);
			}

			build(view: EditorView): DecorationSet {
				const builder = new RangeSetBuilder<Decoration>();
				if (!view.state.field(editorLivePreviewField)) return builder.finish();
				const sourcePath = view.state.field(editorInfoField)?.file?.path ?? "";
				const sel = view.state.selection;
				for (const { from, to } of view.visibleRanges) {
					syntaxTree(view.state).iterate({
						from,
						to,
						enter: (node) => {
							const name = node.type.name;
							if (!name.includes("inline-code") || name.includes("formatting")) return;
							const text = view.state.doc.sliceString(node.from, node.to);
							if (!text.trim().toLowerCase().startsWith(CELL_PREFIX)) return;
							// Replace only the code's text: Obsidian already hides the backticks, and overlapping its decorations drops ours.
							// The cursor test includes the backticks, so the raw text comes back as soon as the cursor reaches them.
							const start = node.from;
							const end = node.to;
							if (sel.ranges.some((r) => r.from <= end + 1 && r.to >= start - 1)) return;
							const spec = text.trim().slice(CELL_PREFIX.length).trim();
							builder.add(start, end, Decoration.replace({ widget: new CellWidget(plugin, spec, sourcePath, plugin.cellVersion) }));
						},
					});
				}
				return builder.finish();
			}
		},
		{ decorations: (v) => v.decorations },
	);
}
