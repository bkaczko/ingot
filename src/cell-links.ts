import { App } from "obsidian";
import { linksInText } from "./xlsx";

/** Writes a cell's text into `el`, turning [[links]] into clickable internal links with hover previews, like in a note. */
export function renderLinks(app: App, el: HTMLElement, text: string, sourcePath: string, hoverParent: unknown, source: string): void {
	let pos = 0;
	for (const l of linksInText(text)) {
		if (l.index > pos) el.appendText(text.slice(pos, l.index));
		const target = l.path + (l.subpath ?? "");
		const a = el.createEl("a", { cls: "internal-link", text: l.alias ?? target, attr: { "data-href": target, href: target } });
		if (!app.metadataCache.getFirstLinkpathDest(l.path, sourcePath)) a.addClass("is-unresolved");
		a.onclick = (evt) => {
			evt.preventDefault();
			evt.stopPropagation();
			void app.workspace.openLinkText(target, sourcePath, evt.ctrlKey || evt.metaKey);
		};
		a.onmouseover = (evt) => {
			app.workspace.trigger("hover-link", { event: evt, source, hoverParent, targetEl: a, linktext: target, sourcePath });
		};
		pos = l.index + l.length;
	}
	if (pos < text.length) el.appendText(text.slice(pos));
}
