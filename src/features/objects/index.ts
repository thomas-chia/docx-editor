/*
 * Objects: images, footnotes and endnotes, hyperlinks, text boxes, equations, charts,
 * SmartArt, embedded objects and fields. One toolbar group: Insert image, Link (Mod+K)
 * and an Insert menu (footnote, endnote, update table of contents).
 */
import { extensions } from "../../engine";
import { editorFeatures } from "../../editor";
import "./math";
import "./shapes";
import "./fields";
import "./notes";
import "./images";
import "./links";
import { flushPackage } from "./pkg";
import { pickImage } from "./images";
import { insertNote } from "./notes";
import { openLinkDialog } from "./links";
import { updateToc } from "./fields";

// writes relationships, media, content types, styles and settings; runs after the other
// objects hooks (registered last among them) so new parts already exist in the zip
extensions.push({ name: "objects-package", beforeZip: (doc) => flushPackage(doc) });

editorFeatures.push({
	name: "objects-toolbar",
	attach(ed) {
		const d = ed.root.ownerDocument;
		const g = ed.group("docx-edit-only docx-objects", { tab: "insert", order: 20 });
		ed.button("objImage", "image", "Insert image", () => pickImage(ed), g);
		ed.button("objLink", "link", "Link (Mod+K)", () => openLinkDialog(ed), g);
		const menuBtn = ed.button("objMore", "plus", "Insert note or update contents", () => toggle(), g);
		let menu: HTMLElement | null = null;
		const close = () => { menu?.remove(); menu = null; };
		const item = (label: string, fn: () => void) => {
			const b = d.createElement("button");
			b.className = "docx-menu-item";
			b.textContent = label;
			b.addEventListener("mousedown", (e) => e.preventDefault());
			b.addEventListener("click", (e) => { e.preventDefault(); close(); fn(); });
			menu!.appendChild(b);
		};
		const toggle = () => {
			if (menu) { close(); return; }
			ed.captureRange();
			menu = d.createElement("div");
			menu.className = "docx-menu docx-objects-menu";
			item("Insert footnote", () => { ed.select(ed.currentRange()!); insertNote(ed, "f"); });
			item("Insert endnote", () => { ed.select(ed.currentRange()!); insertNote(ed, "e"); });
			item("Update table of contents", () => updateToc(ed));
			ed.root.appendChild(menu);
			const r = menuBtn.getBoundingClientRect(), root = ed.root.getBoundingClientRect();
			menu.style.left = r.left - root.left + "px";
			menu.style.top = r.bottom - root.top + 2 + "px";
		};
		ed.on(d, "mousedown", (e) => { if (menu && !menu.contains(e.target as Node) && e.target !== menuBtn && !menuBtn.contains(e.target as Node)) close(); });
		return () => close();
	},
});
