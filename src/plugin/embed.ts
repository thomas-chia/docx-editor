/*
 * ![[contract.docx]] and ![[contract.docx#Heading]] in notes: a read only preview of the
 * document (or of that heading's section).
 *
 * Primary path: app.embedRegistry.registerExtension("docx", creator). The embed registry is
 * undocumented (not in obsidian.d.ts) but is how Obsidian mounts every file embed, in Reading
 * view, Live Preview and hover popovers alike; community plugins use it. It is feature detected.
 * Fallback when it is missing or refuses: a Markdown post processor that fills
 * `.internal-embed[src*=".docx"]` in Reading view (Live Preview and hovers then show Obsidian's
 * generic file embed).
 */
import { App, Component, MarkdownPostProcessorContext, MarkdownRenderChild, TFile, debounce, parseLinktext } from "obsidian";
import { DocxDocument } from "../engine";
import type DocxPlugin from "../main";
import { pluginFeatures, viewExtensions } from "../plugin-features";
import { findHeading, headingsOf, sectionBlocks } from "./headings";

interface EmbedContext { app: App; containerEl: HTMLElement; depth?: number; displayMode?: boolean; linktext?: string; showInline?: boolean; sourcePath?: string }
type EmbedCreator = (context: EmbedContext, file: TFile, subpath?: string) => Component & { loadFile(): unknown };
interface EmbedRegistry {
	registerExtension(ext: string, creator: EmbedCreator): void;
	unregisterExtension(ext: string): void;
	isExtensionRegistered?(ext: string): boolean;
}

export class DocxEmbed extends MarkdownRenderChild {
	doc: DocxDocument | null = null;
	ro: ResizeObserver | null = null;
	loading = 0;
	constructor(public plugin: DocxPlugin, containerEl: HTMLElement, public file: TFile, public subpath: string, public sourcePath: string) {
		super(containerEl);
	}
	onload(): void {
		this.registerEvent(this.plugin.app.vault.on("modify", (f) => { if (f === this.file) this.reload(); }));
	}
	reload = debounce(() => void this.loadFile(), 400, true);

	/** Called by Obsidian's embed loader (and by the post processor fallback). */
	async loadFile(): Promise<void> {
		const run = ++this.loading;
		const host = this.containerEl;
		host.addClass("docx-embed-host");
		let data: ArrayBuffer;
		let doc: DocxDocument;
		try {
			data = await this.plugin.app.vault.readBinary(this.file);
			doc = await DocxDocument.load(data);
		} catch (e) {
			if (run !== this.loading) return;
			host.querySelector(":scope > .docx-embed")?.remove();
			host.createDiv({ cls: "docx-embed docx-embed-error", text: `Could not preview ${this.file.name}: ${String((e as Error)?.message ?? e)}` });
			return;
		}
		if (run !== this.loading) { doc.destroy(); return; }
		this.teardown();
		this.doc = doc;
		host.querySelector(":scope > .docx-embed")?.remove();
		const wrap = host.createDiv("docx-embed");
		const head = wrap.createDiv("docx-embed-header");
		const title = head.createEl("a", { cls: "docx-embed-title", text: (this.file.extension === "docx" ? this.file.basename : this.file.name) + (this.subpath ? " › " + this.subpath.replace(/^#/, "").split("#").pop() : ""), attr: { "data-href": this.file.path + this.subpath, href: this.file.path + this.subpath } });
		title.addEventListener("click", (e) => { e.preventDefault(); void this.plugin.app.workspace.openLinkText(this.file.path + this.subpath, this.sourcePath, e.ctrlKey || e.metaKey); });
		const scroller = wrap.createDiv("docx-embed-scroller");
		const page = scroller.createDiv("docx-page docx-embed-page");
		const body = doc.render(page);
		body.contentEditable = "false";
		page.querySelectorAll<HTMLElement>("[contenteditable=true]").forEach((c) => (c.contentEditable = "false"));
		if (this.subpath && !this.subpath.startsWith("#^")) {
			const h = findHeading(headingsOf(doc, body), this.subpath);
			if (!h) {
				body.empty();
				wrap.createDiv({ cls: "docx-embed-missing", text: `Heading "${this.subpath.replace(/^#/, "")}" not found in ${this.file.name}.` });
			} else {
				const keep = new Set<Element>(sectionBlocks(doc, body, h.el)); // the notes area ([data-outside]) is dropped too
				for (const c of Array.from(body.children)) if (!keep.has(c)) c.remove();
				page.querySelectorAll(".docx-header, .docx-footer").forEach((e) => e.remove());
				wrap.addClass("is-section");
			}
		}
		const fit = () => {
			const avail = scroller.clientWidth - 2;
			const w = page.offsetWidth || 816;
			const z = avail > 0 ? Math.min(1, avail / w) : 1;
			(page.style as CSSStyleDeclaration & { zoom: string }).zoom = String(Math.round(z * 1000) / 1000);
		};
		fit();
		window.requestAnimationFrame(fit);
		if (typeof ResizeObserver !== "undefined") { this.ro = new ResizeObserver(() => fit()); this.ro.observe(scroller); }
	}
	teardown() { this.ro?.disconnect(); this.ro = null; this.doc?.destroy(); this.doc = null; }
	onunload(): void { this.reload.cancel(); this.teardown(); }
}

export let embedMode: "registry" | "postprocessor" | "none" = "none";

pluginFeatures.push({
	name: "embed",
	onload(plugin) {
		const app = plugin.app as App & { embedRegistry?: EmbedRegistry };
		const reg = app.embedRegistry;
		embedMode = "none";
		const creator: EmbedCreator = (ctx, file, subpath) => new DocxEmbed(plugin, ctx.containerEl, file, subpath ?? "", ctx.sourcePath ?? "");
		const mine: string[] = [];
		if (reg && typeof reg.registerExtension === "function") {
			for (const ext of viewExtensions) {
				try {
					// another plugin that already embeds this type keeps it
					if (reg.isExtensionRegistered?.(ext)) { console.warn(`[docx-editor] .${ext} embeds already belong to another plugin`); continue; }
					reg.registerExtension(ext, creator);
					mine.push(ext);
				} catch (e) { console.warn(`[docx-editor] embed registry refused .${ext}, using the Reading view fallback`, e); }
			}
			if (mine.length) { plugin.register(() => { for (const e of mine) reg.unregisterExtension(e); }); embedMode = "registry"; }
			if (mine.length === viewExtensions.length) return;
		}
		const fallbackExts = viewExtensions.filter((e) => !mine.includes(e) && !reg?.isExtensionRegistered?.(e));
		if (!fallbackExts.length) return;
		const extRe = new RegExp(`\\.(${fallbackExts.join("|")})$`, "i");
		if (embedMode === "none") embedMode = "postprocessor";
		plugin.registerMarkdownPostProcessor((el: HTMLElement, ctx: MarkdownPostProcessorContext) => {
			for (const e of Array.from(el.querySelectorAll<HTMLElement>(".internal-embed[src]"))) {
				const src = e.getAttribute("src") ?? "";
				const { path, subpath } = parseLinktext(src);
				if (!extRe.test(path) || e.querySelector(".docx-embed")) continue;
				const file = app.metadataCache.getFirstLinkpathDest(path, ctx.sourcePath);
				if (!file) continue;
				e.empty();
				e.addClass("is-loaded");
				const child = new DocxEmbed(plugin, e, file, subpath, ctx.sourcePath);
				ctx.addChild(child);
				void child.loadFile();
			}
		});
	},
});
