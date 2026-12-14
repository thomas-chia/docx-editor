/*
 * Tables: rendering fidelity (borders, shading, table styles and conditional formatting,
 * margins, heights, text direction), structural editing in the DOM, and a save path that
 * reconciles table structure from the DOM. See render.ts, ops.ts, reconcile.ts, ui.ts.
 */
import { extensions, isW } from "../../engine";
import { editorFeatures } from "../../editor";
import { paraLayer, renderTable } from "./render";
import { serializeTable } from "./reconcile";
import { TableUI } from "./ui";

export { tableApis, COMMANDS } from "./ui";
export type { TableApi, TableCmd } from "./ui";

extensions.push({
	name: "tables",
	renderBlock(doc, el, out, part, editable) {
		if (!isW(el, "tbl")) return false;
		renderTable(doc, el, out, part, editable);
		return true;
	},
	paraLayer(doc, ctx) { paraLayer(doc, ctx); },
	serializeBlock(doc, el) {
		if (el.tagName !== "TABLE" || !el.classList.contains("docx-table")) return null;
		return serializeTable(doc, el as HTMLTableElement);
	},
});

editorFeatures.push({
	name: "tables",
	attach(ed) {
		const ui = new TableUI(ed);
		return () => ui.destroy();
	},
});
