/*
 * Plugin wide events between Obsidian-level features:
 *  "view-load" (view: DocxView)   a document finished rendering in a view
 *  "view-change" (view: DocxView) the user edited it (typing, formatting, undo)
 */
import { Events } from "obsidian";
import type { DocxView } from "../main";
import { pluginFeatures } from "../plugin-features";

export const bus = new Events();

pluginFeatures.push({
	name: "bus",
	onViewLoad(view: DocxView) {
		const ed = view.editor;
		if (!ed) return;
		ed.changeListeners.push(() => bus.trigger("view-change", view));
		bus.trigger("view-load", view);
	},
});
