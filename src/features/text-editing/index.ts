/*
 * Text editing tools: find and replace, rich paste, pending formatting at the caret,
 * clear formatting, format painter, insert symbol. Toolbar: Home [clear formatting]
 * [format painter] ... [find] (last, as in Word); Insert [insert symbol].
 * Shortcuts: Mod+F find, Mod+Alt+F (and Ctrl+H off Mac) replace, Mod+\ clear formatting,
 * Mod+Shift+V paste as plain text. Escape closes the find bar / cancels the painter.
 */
import "./overrides";
import { editorFeatures } from "../../editor";
import { toolGroup, toolsOf } from "./common";
import { attachFind } from "./find";
import { attachPaste } from "./paste";
import { attachPending, attachStrayText } from "./pending";
import { clearFormatting, Painter } from "./format";
import { attachSymbols } from "./symbols";
import { attachMerge } from "./merge";

editorFeatures.push({
	name: "text-editing",
	attach(ed) {
		const cleanups: (() => void)[] = [];
		const g = toolGroup(ed);
		const findBtn = ed.button("teFind", "search", "Find and replace (Mod+F)", () => { /* bound in attachFind */ }, ed.group("docx-text-tools docx-find-group", { tab: "home", order: 90 }));
		const painter = new Painter(ed);
		const paintBtn = ed.button("tePainter", "paintbrush", "Format painter (double click to keep it on)", () => painter.toggle(), g);
		paintBtn.classList.add("docx-edit-only");
		const clearBtn = ed.button("teClear", "remove-formatting", "Clear formatting (Mod+\\)", () => clearFormatting(ed), g);
		clearBtn.classList.add("docx-edit-only");
		const t = toolsOf(ed);
		const symBtn = ed.button("teSymbol", "docx-symbol", "Insert symbol", () => t.openSymbols?.(), ed.group("docx-edit-only docx-text-tools docx-symbol-group", { tab: "insert", order: 60 }));
		symBtn.classList.add("docx-edit-only");
		t.clearFormatting = () => clearFormatting(ed);

		cleanups.push(attachFind(ed, findBtn));
		cleanups.push(attachPending(ed));
		cleanups.push(attachStrayText(ed));
		cleanups.push(attachPaste(ed));
		cleanups.push(painter.bind(paintBtn));
		cleanups.push(attachSymbols(ed, symBtn));
		cleanups.push(attachMerge(ed));
		ed.keyHandlers.push((e) => {
			if (!ed.editing || !ed.mod(e) || e.shiftKey || e.altKey) return false;
			if ((e.key === "\\" || e.code === "Backslash") && ed.body.contains(e.target as Node)) {
				e.preventDefault(); e.stopPropagation();
				clearFormatting(ed);
				return true;
			}
			return false;
		});
		return () => { for (const c of cleanups) c(); };
	},
});
