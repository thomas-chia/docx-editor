import { pluginFeatures } from "../plugin-features";
import { COMMANDS, tableApis } from "../features/tables";
import type { DocxEditor } from "../editor";
import type DocxPlugin from "../main";

function activeApi(plugin: DocxPlugin) {
	const view = plugin.app.workspace.getMostRecentLeaf()?.view as unknown as { editor?: DocxEditor | null } | undefined;
	const ed = view?.editor;
	return ed ? tableApis.get(ed) ?? null : null;
}

pluginFeatures.push({
	name: "tables",
	onload(plugin) {
		plugin.addCommand({
			id: "insert-table", name: "Insert table",
			checkCallback: (check) => { const api = activeApi(plugin); if (!api) return false; if (!check) api.openPicker(); return true; },
		});
		for (const c of COMMANDS) {
			plugin.addCommand({
				id: "table-" + c.cmd.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase()), name: "Table: " + c.label.toLowerCase(),
				checkCallback: (check) => { const api = activeApi(plugin); if (!api || !api.enabled(c.cmd)) return false; if (!check) api.run(c.cmd); return true; },
			});
		}
	},
});
