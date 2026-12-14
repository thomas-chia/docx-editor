// Command palette entries for the text editing tools (no default hotkeys: the editor
// handles Mod+F, Mod+Alt+F, Ctrl+H, Mod+\ and Mod+Shift+V itself).
import { pluginFeatures } from "../plugin-features";
import type DocxPlugin from "../main";
import type { DocxEditor } from "../editor";
import { tools, TextTools } from "../features/text-editing/common";

function activeEditor(plugin: DocxPlugin): DocxEditor | null {
	const view = plugin.app.workspace.activeLeaf?.view as unknown as { getViewType(): string; editor?: DocxEditor | null } | undefined;
	return view && view.getViewType() === "docx-editor-view" ? view.editor ?? null : null;
}

pluginFeatures.push({
	name: "text-editing",
	onload(plugin) {
		const cmd = (id: string, name: string, run: (t: Partial<TextTools>, ed: DocxEditor) => void, editOnly = true) => plugin.addCommand({
			id, name,
			checkCallback: (check) => {
				const ed = activeEditor(plugin);
				const t = ed ? tools.get(ed) : undefined;
				if (!ed || !t || (editOnly && !ed.editing)) return false;
				if (!check) run(t, ed);
				return true;
			},
		});
		cmd("find", "Find in Word document", (t) => t.openFind?.(false), false);
		cmd("find-replace", "Find and replace in Word document", (t) => t.openFind?.(true));
		cmd("insert-symbol", "Insert symbol in Word document", (t) => t.openSymbols?.());
		cmd("clear-formatting", "Clear formatting in Word document", (t) => t.clearFormatting?.());
		cmd("format-painter", "Format painter in Word document", (t) => t.startPainter?.(false));
	},
});
