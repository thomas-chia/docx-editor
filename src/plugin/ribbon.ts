/*
 * Obsidian side of the toolbar ribbon (src/ribbon.ts): registers the plugin's own icons
 * (src/icons.ts) so they render on every Obsidian version, and adds the vault level
 * commands to the View tab (outline of this document, search inside Word documents).
 */
import { addIcon } from "obsidian";
import { pluginFeatures } from "../plugin-features";
import { CUSTOM_ICONS, obsidianIconContent } from "../icons";

interface CommandRunner { commands?: { executeCommandById(id: string): boolean } }

pluginFeatures.push({
	name: "ribbon",
	onload() {
		for (const [id, shapes] of Object.entries(CUSTOM_ICONS)) addIcon(id, obsidianIconContent(shapes));
	},
	onViewLoad(view) {
		const ed = view.editor;
		if (!ed) return;
		const run = (cmd: string) => (view.app as unknown as CommandRunner).commands?.executeCommandById(`${view.plugin.manifest.id}:${cmd}`);
		const g = ed.group("docx-vault-group", { tab: "view", order: 30 });
		ed.button("outline", "list-tree", "Outline", () => run("show-outline"), g);
		ed.button("searchDocx", "file-search", "Search Word documents", () => run("search-docx"), g);
	},
});
