/*
 * "Search Word documents": a cached text index over every .docx in the vault and an instant
 * search modal. Obsidian's own search cannot look inside .docx, so the plugin keeps its own
 * index: text is extracted straight from document.xml (docx-text.ts), cached per file with its
 * mtime and size, invalidated on modify / rename / delete and persisted in the plugin folder.
 */
import { App, Keymap, Notice, SuggestModal, TAbstractFile, TFile, debounce, normalizePath } from "obsidian";
import type DocxPlugin from "../main";
import { pluginFeatures, viewExtensions } from "../plugin-features";
import { TextBlock, extractDocxText, fold } from "./docx-text";

const CACHE_VERSION = 1;

interface Entry { mtime: number; size: number; blocks: TextBlock[]; error?: string }

export interface SearchHit {
	file: TFile;
	/** paragraph number (rendered <p> order), -1 for a file name match */
	block: number;
	heading: string;
	text: string;
	/** [start, end) ranges in text */
	matches: [number, number][];
	score: number;
	query: string;
}

export class DocxIndex {
	entries = new Map<string, Entry>();
	loaded: Promise<void> | null = null;
	building: Promise<void> | null = null;
	dirty = false;
	stats = { extracted: 0, fromCache: 0, ms: 0 };
	persistSoon = debounce(() => void this.persist(), 1500, true);

	constructor(public app: App, public dir: string) {}
	get cachePath() { return normalizePath(this.dir + "/search-index.json"); }

	async load(): Promise<void> {
		if (!this.loaded) this.loaded = (async () => {
			try {
				const a = this.app.vault.adapter;
				if (!(await a.exists(this.cachePath))) return;
				const raw = JSON.parse(await a.read(this.cachePath));
				if (raw?.version !== CACHE_VERSION) return;
				for (const [k, v] of Object.entries(raw.entries ?? {})) this.entries.set(k, v as Entry);
			} catch (e) { console.warn("[docx-editor] search cache unreadable, rebuilding", e); this.entries.clear(); }
		})();
		return this.loaded;
	}
	async persist(): Promise<void> {
		if (!this.dirty) return;
		this.dirty = false;
		const a = this.app.vault.adapter;
		if (!(await a.exists(this.dir))) await a.mkdir(this.dir);
		await a.write(this.cachePath, JSON.stringify({ version: CACHE_VERSION, entries: Object.fromEntries(this.entries) }));
	}

	/** Every file the Word view opens (.docx and whatever formats add: .docm, .dotx, .dotm, .doc), minus Word lock files. */
	docxFiles(): TFile[] { return this.app.vault.getFiles().filter((f) => viewExtensions.includes(f.extension.toLowerCase()) && !f.name.startsWith("~$")); }
	fresh(f: TFile): boolean { const e = this.entries.get(f.path); return !!e && e.mtime === f.stat.mtime && e.size === f.stat.size; }

	/** Brings the index up to date with the vault: extracts new or changed files, drops removed ones. */
	async ensure(): Promise<void> {
		await this.load();
		if (this.building) return this.building;
		this.building = (async () => {
			const t0 = Date.now();
			const files = this.docxFiles();
			const live = new Set(files.map((f) => f.path));
			for (const k of [...this.entries.keys()]) if (!live.has(k)) { this.entries.delete(k); this.dirty = true; }
			const todo = files.filter((f) => !this.fresh(f));
			this.stats.fromCache = files.length - todo.length;
			let i = 0;
			const worker = async () => { while (i < todo.length) await this.extract(todo[i++]); };
			await Promise.all([worker(), worker(), worker()]);
			this.stats.extracted += todo.length;
			this.stats.ms = Date.now() - t0;
			if (this.dirty) this.persistSoon();
		})().finally(() => { this.building = null; });
		return this.building;
	}
	async extract(f: TFile): Promise<void> {
		const stat = { mtime: f.stat.mtime, size: f.stat.size };
		try {
			const blocks = await extractDocxText(await this.app.vault.readBinary(f));
			this.entries.set(f.path, { ...stat, blocks });
		} catch (e) {
			this.entries.set(f.path, { ...stat, blocks: [], error: String((e as Error)?.message ?? e) });
		}
		this.dirty = true;
	}

	onModify(f: TAbstractFile) { if (f instanceof TFile && this.entries.delete(f.path)) { this.dirty = true; this.persistSoon(); } }
	onDelete(f: TAbstractFile) { if (this.entries.delete(f.path)) { this.dirty = true; this.persistSoon(); } }
	onRename(f: TAbstractFile, old: string) {
		const moved: [string, Entry][] = [];
		for (const [k, v] of this.entries) if (k === old || k.startsWith(old + "/")) moved.push([k, v]);
		for (const [k, v] of moved) { this.entries.delete(k); this.entries.set(f.path + k.slice(old.length), v); }
		if (moved.length) { this.dirty = true; this.persistSoon(); }
	}

	/** Phrase matches rank first, then paragraphs containing every word; headings and file names get a boost. */
	search(query: string, limit = 60): SearchHit[] {
		const q = fold(query.trim().replace(/\s+/g, " "));
		if (!q) return [];
		const terms = [...new Set(q.split(" ").filter(Boolean))];
		const hits: SearchHit[] = [];
		const byFile = this.docxFiles().sort((a, b) => a.path.localeCompare(b.path));
		for (const f of byFile) {
			const e = this.entries.get(f.path);
			const name = fold(f.extension === "docx" ? f.basename : f.name);
			if (name.includes(q) || terms.every((t) => name.includes(t))) {
				const at = name.indexOf(q);
				hits.push({ file: f, block: -1, heading: "", text: f.extension === "docx" ? f.basename : f.name, matches: at >= 0 ? [[at, at + q.length]] : terms.map((t) => [name.indexOf(t), name.indexOf(t) + t.length] as [number, number]), score: 1000, query });
			}
			if (!e) continue;
			let heading = "", perFile = 0;
			e.blocks.forEach((b, i) => {
				if (b.h) heading = b.t.trim();
				const t = fold(b.t);
				let matches: [number, number][] = [];
				let score = 0;
				for (let from = 0, k = t.indexOf(q); k !== -1; from = k + q.length, k = t.indexOf(q, from)) matches.push([k, k + q.length]);
				if (matches.length) score = 100 + Math.min(matches.length, 5);
				else if (terms.length > 1 && terms.every((x) => t.includes(x))) {
					for (const x of terms) for (let k = t.indexOf(x); k !== -1; k = t.indexOf(x, k + x.length)) matches.push([k, k + x.length]);
					matches.sort((a, b) => a[0] - b[0]);
					score = 50;
				}
				if (!score) return;
				if (b.h) score += 20;
				perFile++;
				hits.push({ file: f, block: i, heading: b.h ? "" : heading, text: b.t, matches, score: score - perFile * 0.01, query: query.trim() });
			});
		}
		hits.sort((a, b) => b.score - a.score || a.file.path.localeCompare(b.file.path) || a.block - b.block);
		return hits.slice(0, limit);
	}
}

/** A snippet of `text` around the first match, with the matches inside it. */
export function snippet(text: string, matches: [number, number][], before = 50, width = 180): { text: string; matches: [number, number][] } {
	if (!matches.length) return { text: text.slice(0, width), matches: [] };
	let start = Math.max(0, matches[0][0] - before);
	if (start > 0) { const sp = text.lastIndexOf(" ", start + 10); if (sp > start - 15 && sp >= 0 && sp < matches[0][0]) start = sp + 1; }
	const end = Math.min(text.length, start + width);
	const pre = start > 0 ? "…" : "", post = end < text.length ? "…" : "";
	const ms = matches.filter(([a, b]) => a >= start && b <= end).map(([a, b]) => [a - start + pre.length, b - start + pre.length] as [number, number]);
	return { text: pre + text.slice(start, end) + post, matches: ms };
}

function appendHighlighted(el: HTMLElement, text: string, matches: [number, number][]) {
	let pos = 0;
	for (const [a, b] of matches) {
		if (a < pos) continue;
		if (a > pos) el.appendText(text.slice(pos, a));
		el.createSpan({ cls: "suggestion-highlight docx-search-mark", text: text.slice(a, b) });
		pos = b;
	}
	if (pos < text.length) el.appendText(text.slice(pos));
}

export class DocxSearchModal extends SuggestModal<SearchHit> {
	constructor(app: App, public plugin: DocxPlugin, public index: DocxIndex) {
		super(app);
		this.limit = 60;
		this.emptyStateText = "No matches in Word documents.";
		this.setPlaceholder("Search inside Word documents");
		this.setInstructions([
			{ command: "↑↓", purpose: "to navigate" },
			{ command: "↵", purpose: "to open" },
			{ command: "mod ↵", purpose: "to open in a new tab" },
			{ command: "esc", purpose: "to dismiss" },
		]);
		this.modalEl.addClass("docx-search-modal");
	}
	async getSuggestions(query: string): Promise<SearchHit[]> {
		if (!query.trim()) return [];
		await this.index.ensure();
		return this.index.search(query, this.limit);
	}
	onNoSuggestion(): void {
		this.resultContainerEl.empty();
		const q = this.inputEl.value.trim();
		this.resultContainerEl.createDiv({ cls: "suggestion-empty", text: q ? this.emptyStateText : `Type to search ${this.index.docxFiles().length} Word documents.` });
	}
	renderSuggestion(hit: SearchHit, el: HTMLElement): void {
		el.addClass("docx-search-result");
		const top = el.createDiv("docx-search-file");
		const label = hit.file.extension === "docx" ? hit.file.basename : hit.file.name;
		if (hit.block < 0) appendHighlighted(top.createSpan("docx-search-name"), hit.text, hit.matches);
		else top.createSpan({ cls: "docx-search-name", text: label });
		const folder = hit.file.parent && !hit.file.parent.isRoot() ? hit.file.parent.path : "";
		if (folder) top.createSpan({ cls: "docx-search-path", text: folder });
		if (hit.block < 0) return;
		if (hit.heading) el.createDiv({ cls: "docx-search-heading", text: hit.heading });
		const s = snippet(hit.text, hit.matches);
		appendHighlighted(el.createDiv("docx-search-snippet"), s.text, s.matches);
	}
	onChooseSuggestion(hit: SearchHit, evt: MouseEvent | KeyboardEvent): void {
		void openHit(this.app, hit, Keymap.isModEvent(evt));
	}
}

export async function openHit(app: App, hit: SearchHit, newLeaf: boolean | "tab" | "split" | "window" = false): Promise<void> {
	const leaf = app.workspace.getLeaf(newLeaf);
	const first = hit.matches[0];
	const query = hit.block >= 0 && first ? hit.text.slice(first[0], first[1]) : "";
	const occurrence = hit.block >= 0 && first ? countBefore(fold(hit.text), fold(query), first[0]) : 0;
	await leaf.openFile(hit.file, { active: true, eState: hit.block >= 0 ? { docxMatch: { block: hit.block, query, occurrence } } : undefined });
}
function countBefore(text: string, q: string, at: number): number { let n = 0; for (let k = text.indexOf(q); k !== -1 && k < at; k = text.indexOf(q, k + 1)) n++; return n; }

let index: DocxIndex | null = null;
export function getIndex(): DocxIndex | null { return index; }

pluginFeatures.push({
	name: "search",
	onload(plugin) {
		const dir = plugin.manifest.dir ?? normalizePath(plugin.app.vault.configDir + "/plugins/" + plugin.manifest.id);
		const idx = (index = new DocxIndex(plugin.app, dir));
		Object.assign(plugin, { searchIndex: idx }); // reachable for other features and tests
		const open = () => new DocxSearchModal(plugin.app, plugin, idx).open();
		plugin.addCommand({ id: "search-docx", name: "Search Word documents", callback: open });
		plugin.addRibbonIcon("file-search", "Search Word documents", open);
		plugin.registerEvent(plugin.app.vault.on("modify", (f) => idx.onModify(f)));
		plugin.registerEvent(plugin.app.vault.on("create", (f) => idx.onModify(f)));
		plugin.registerEvent(plugin.app.vault.on("delete", (f) => idx.onDelete(f)));
		plugin.registerEvent(plugin.app.vault.on("rename", (f, old) => idx.onRename(f, old)));
		plugin.register(() => { idx.persistSoon.run(); index = null; });
		// warm the index in the background once the vault is ready, so the first search is instant
		plugin.app.workspace.onLayoutReady(() => { window.setTimeout(() => void idx.ensure().catch((e) => { console.error("[docx-editor] index", e); new Notice("Word search index failed: " + String(e)); }), 1500); });
	},
});
