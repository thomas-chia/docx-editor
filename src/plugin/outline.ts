/*
 * Outline side panel for the active Word document: headings from "Heading N" styles and
 * outline levels, click to scroll there, refreshed while you edit.
 */
import { ItemView, Platform, TFile, WorkspaceLeaf, WorkspaceMobileDrawer, WorkspaceSidedock, debounce } from "obsidian";
import { DocxView } from "../main";
import type DocxPlugin from "../main";
import { pluginFeatures } from "../plugin-features";
import { bus } from "./bus";
import { HeadingInfo, headingsOf } from "./headings";
import { scrollToEl } from "./navigate";
import { flashRange, rangeForOffsets } from "./headings";

export const VIEW_TYPE_OUTLINE = "docx-outline";

export class DocxOutlineView extends ItemView {
	target: DocxView | null = null;
	headings: HeadingInfo[] = [];
	listEl!: HTMLElement;
	refresh = debounce(() => this.render(), 250, true);

	constructor(leaf: WorkspaceLeaf, public plugin: DocxPlugin) { super(leaf); this.navigation = false; }
	getViewType(): string { return VIEW_TYPE_OUTLINE; }
	getDisplayText(): string { return "Word outline"; }
	getIcon(): string { return "list"; }

	async onOpen(): Promise<void> {
		this.contentEl.empty();
		this.contentEl.addClass("docx-outline");
		this.listEl = this.contentEl.createDiv("docx-outline-list");
		const ws = this.app.workspace;
		this.registerEvent(ws.on("active-leaf-change", (leaf) => this.track(leaf)));
		this.registerEvent(ws.on("layout-change", () => { if (this.target && !this.alive(this.target)) this.setTarget(this.pick()); }));
		this.registerEvent(bus.on("view-load", (v: unknown) => { if (v === this.target) this.render(); else if (v === this.app.workspace.getActiveViewOfType(DocxView)) this.setTarget(v as DocxView); }));
		this.registerEvent(bus.on("view-change", (v: unknown) => { if (v === this.target) this.refresh(); }));
		this.registerEvent(this.app.vault.on("rename", (f) => { if (f instanceof TFile && f === this.target?.file) this.render(); }));
		this.setTarget(this.pick());
	}
	async onClose(): Promise<void> { this.refresh.cancel(); }

	alive(v: DocxView): boolean {
		let found = false;
		this.app.workspace.iterateAllLeaves((l) => { if (l.view === v) found = true; });
		return found && !!v.editor;
	}
	pick(): DocxView | null {
		const active = this.app.workspace.getActiveViewOfType(DocxView);
		if (active) return active;
		const leaves = this.app.workspace.getLeavesOfType("docx-editor-view");
		const recent = this.app.workspace.getMostRecentLeaf();
		const v = (recent && recent.view instanceof DocxView ? recent.view : leaves[0]?.view) as DocxView | undefined;
		return v ?? null;
	}
	/** Sidebar clicks keep the current document; a different main area view replaces it. */
	track(leaf: WorkspaceLeaf | null) {
		if (!leaf) return;
		if (leaf.view instanceof DocxView) { this.setTarget(leaf.view); return; }
		if (leaf.getRoot() === this.app.workspace.rootSplit) this.setTarget(null);
	}
	setTarget(v: DocxView | null) {
		if (this.target === v) return;
		this.target = v;
		this.render();
	}

	render(): void {
		const el = this.listEl;
		if (!el) return;
		el.empty();
		const v = this.target;
		if (!v || !v.editor || !v.doc) {
			this.headings = [];
			el.createDiv({ cls: "docx-outline-empty pane-empty", text: "Open a Word document to see its headings." });
			return;
		}
		this.headings = headingsOf(v.doc, v.editor.body);
		el.createDiv({ cls: "docx-outline-title", text: v.file?.basename ?? "" });
		if (!this.headings.length) { el.createDiv({ cls: "docx-outline-empty pane-empty", text: "No headings in this document." }); return; }
		const min = Math.min(...this.headings.map((h) => h.level));
		this.headings.forEach((h, i) => {
			const item = el.createDiv({ cls: "docx-outline-item tree-item", attr: { "data-level": String(h.level), "data-index": String(i) } });
			const self = item.createDiv({ cls: "tree-item-self is-clickable", text: h.text });
			self.style.paddingLeft = 8 + (h.level - min) * 16 + "px";
			self.addEventListener("click", () => this.go(i));
		});
	}

	go(i: number) {
		const v = this.target, h = this.headings[i];
		if (!v || !v.editor || !h) return;
		const ws = this.app.workspace;
		const dock = this.leaf.getRoot();
		// on phones the outline is a drawer over the document: close it so the heading is visible
		if (Platform.isPhone && (dock === ws.rightSplit || dock === ws.leftSplit)) (dock as WorkspaceSidedock | WorkspaceMobileDrawer).collapse();
		ws.setActiveLeaf(v.leaf, { focus: true });
		let el = h.el;
		if (!el.isConnected) {
			const again = headingsOf(v.doc!, v.editor.body).find((x) => x.text === h.text);
			if (!again) { this.render(); return; }
			el = again.el;
		}
		scrollToEl(v, el, "start");
		const r = rangeForOffsets(el, 0, (el.textContent ?? "").length);
		if (r) {
			flashRange(r);
			const c = r.cloneRange(); c.collapse(true);
			if (v.editor.editing) v.editor.body.focus({ preventScroll: true });
			v.editor.select(c); v.editor.lastRange = c;
		}
	}
}

export async function showOutline(plugin: DocxPlugin): Promise<void> {
	const ws = plugin.app.workspace;
	let leaf = ws.getLeavesOfType(VIEW_TYPE_OUTLINE)[0];
	if (!leaf) {
		const right = ws.getRightLeaf(false);
		if (!right) return;
		leaf = right;
		await leaf.setViewState({ type: VIEW_TYPE_OUTLINE, active: false });
	}
	await ws.revealLeaf(leaf);
}

pluginFeatures.push({
	name: "outline",
	onload(plugin) {
		plugin.registerView(VIEW_TYPE_OUTLINE, (leaf) => new DocxOutlineView(leaf, plugin));
		plugin.addCommand({ id: "show-outline", name: "Show outline of Word document", callback: () => void showOutline(plugin) });
	},
});
