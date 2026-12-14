// Obsidian side of tracked changes: author setting and commands.
import { Setting } from "obsidian";
import { pluginFeatures } from "../plugin-features";
import { trackConfig, trackerOf } from "../features/track-changes";
import type DocxPlugin from "../main";
import type { DocxEditor } from "../editor";

const DEFAULT_AUTHOR = "Thomas Chia";

function activeTracker(plugin: DocxPlugin) {
	const view = plugin.app.workspace.activeLeaf?.view as { getViewType?: () => string; editor?: DocxEditor | null } | undefined;
	if (!view || view.getViewType?.() !== "docx-editor-view") return null;
	return trackerOf(view.editor ?? null);
}

pluginFeatures.push({
	name: "track-changes",
	defaults: { trackAuthor: DEFAULT_AUTHOR },
	onload(plugin) {
		trackConfig.author = String(plugin.settings.trackAuthor || DEFAULT_AUTHOR);
		const cmd = (id: string, name: string, fn: (t: NonNullable<ReturnType<typeof activeTracker>>) => void) =>
			plugin.addCommand({
				id, name,
				checkCallback: (check) => {
					const t = activeTracker(plugin);
					if (!t || !t.ed.editing) return false;
					if (!check) fn(t);
					return true;
				},
			});
		cmd("track-toggle", "Toggle track changes", (t) => t.toggle());
		cmd("track-next", "Go to next tracked change", (t) => t.go(1));
		cmd("track-prev", "Go to previous tracked change", (t) => t.go(-1));
		cmd("track-accept", "Accept tracked change", (t) => t.review(true));
		cmd("track-reject", "Reject tracked change", (t) => t.review(false));
		cmd("track-accept-all", "Accept all tracked changes", (t) => t.review(true, true));
		cmd("track-reject-all", "Reject all tracked changes", (t) => t.review(false, true));
	},
	settings(containerEl, plugin) {
		new Setting(containerEl).setName("Track changes author").setDesc("Name written on insertions, deletions and formatting changes you make while Track changes is on.")
			.addText((t) => t.setValue(String(plugin.settings.trackAuthor ?? DEFAULT_AUTHOR)).onChange((v) => {
				plugin.settings.trackAuthor = v.trim() || DEFAULT_AUTHOR;
				trackConfig.author = String(plugin.settings.trackAuthor);
				void plugin.saveSettings();
			}));
	},
});
