import { Setting } from "obsidian";
import { pluginFeatures } from "../plugin-features";
import { commentConfig } from "../features/comments/config";
import type DocxPlugin from "../main";

const apply = (plugin: DocxPlugin) => {
	const s = plugin.settings;
	commentConfig.author = String(s.commentAuthor ?? "").trim() || "Thomas Chia";
	commentConfig.initials = String(s.commentInitials ?? "").trim();
};

pluginFeatures.push({
	name: "comments",
	defaults: { commentAuthor: "Thomas Chia", commentInitials: "TC" },
	onload(plugin) { apply(plugin); },
	settings(containerEl, plugin) {
		const s = plugin.settings;
		new Setting(containerEl).setName("Comment author").setDesc("Name written on new comments and replies.")
			.addText((t) => t.setValue(String(s.commentAuthor ?? "")).onChange((v) => { s.commentAuthor = v; apply(plugin); void plugin.saveSettings(); }));
		new Setting(containerEl).setName("Comment initials")
			.addText((t) => t.setValue(String(s.commentInitials ?? "")).onChange((v) => { s.commentInitials = v; apply(plugin); void plugin.saveSettings(); }));
	},
});
