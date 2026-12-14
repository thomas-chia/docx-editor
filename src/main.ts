import { App, FileView, Menu, Notice, Plugin, PluginSettingTab, Setting, TAbstractFile, TFile, TFolder, WorkspaceLeaf, normalizePath, setIcon } from "obsidian";
import { CodecContext, DocxDocument, blankDocx, isSafeUrl } from "./engine";
import { DocxEditor } from "./editor";
import { pluginFeatures, viewExtensions } from "./plugin-features";
import "./features";
import "./plugin";

export const VIEW_TYPE_DOCX = "docx-editor-view";

/** Saves of one file run one at a time (across panes), so a pane's disk check sees the other pane's write. */
const fileLocks = new Map<string, Promise<unknown>>();
function withFileLock<T>(path: string, fn: () => Promise<T>): Promise<T> {
	const prev = fileLocks.get(path) ?? Promise.resolve();
	const next = prev.catch(() => undefined).then(fn);
	fileLocks.set(path, next);
	void next.finally(() => { if (fileLocks.get(path) === next) fileLocks.delete(path); }).catch(() => undefined);
	return next;
}

export interface DocxSettings {
	[key: string]: unknown;
	openInEditMode: boolean;
	autosave: boolean;
	autosaveDelay: number;
	backups: boolean;
	maxBackups: number;
	zoom: "fit" | number;
}

const DEFAULTS: DocxSettings = {
	openInEditMode: true,
	autosave: true,
	autosaveDelay: 1500,
	backups: true,
	maxBackups: 10,
	zoom: "fit",
};

export class DocxView extends FileView {
	editor: DocxEditor | null = null;
	doc: DocxDocument | null = null;
	dirty = false;
	saving = false;
	conflict = false;
	pendingSave = false;
	backedUp = false;
	original: ArrayBuffer | null = null;
	selfWriteUntil = 0;
	/** Bytes of our last write: a late "modify" event carrying them is our own echo, not a change. */
	lastWritten: ArrayBuffer | null = null;
	/** stat right after our last write: a cheap first check before comparing bytes */
	lastWrite: { mtime: number; size: number } | null = null;
	timer: number | null = null;
	/** Size and mtime on disk when we last read or wrote the file: an autosave never overwrites a different version. */
	diskStat: { mtime: number; size: number } | null = null;
	/** Bytes found on disk by a modify event that arrived while our own save was in flight. */
	midSave: Promise<ArrayBuffer | null> | null = null;
	editing: boolean;
	pendingEState: Record<string, unknown> | null = null;

	constructor(leaf: WorkspaceLeaf, public plugin: DocxPlugin) {
		super(leaf);
		this.editing = plugin.settings.openInEditMode;
	}

	getViewType(): string { return VIEW_TYPE_DOCX; }
	getIcon(): string { return "file-text"; }
	getDisplayText(): string { return this.file ? this.file.basename : "Word document"; }
	canAcceptExtension(ext: string): boolean { return viewExtensions.includes(ext.toLowerCase()); }

	async onOpen(): Promise<void> {
		this.contentEl.addClass("docx-view");
		this.registerEvent(this.app.vault.on("modify", (f) => this.onExternalModify(f)));
	}

	async onLoadFile(file: TFile): Promise<void> {
		await this.loadFrom(file, false);
	}

	async loadFrom(file: TFile, keepScroll: boolean): Promise<void> {
		const scroll = keepScroll ? this.editor?.scroller.scrollTop ?? 0 : 0;
		const zoom = this.editor?.getZoom() ?? this.plugin.settings.zoom;
		this.teardown();
		this.contentEl.empty();
		let data: ArrayBuffer;
		try {
			data = await this.app.vault.readBinary(file);
			this.original = data;
			this.midSave = null;
			this.diskStat = await this.statOf(file);
			const ctx: CodecContext = { fileName: file.name };
			for (const f of pluginFeatures) f.openContext?.(this, ctx);
			this.doc = await DocxDocument.load(data, ctx);
		} catch (e) {
			console.error("[docx-editor] failed to open", file.path, e);
			const box = this.contentEl.createDiv({ cls: "docx-error" });
			box.createEl("h3", { text: "This Word document could not be opened" });
			box.createEl("p", { text: String((e as Error)?.message ?? e) });
			const b = box.createEl("button", { text: "Open in default app", cls: "mod-cta" });
			b.onclick = () => this.openExternal();
			const retry = box.createEl("button", { text: "Try again" });
			retry.onclick = () => void this.loadFrom(file, false);
			return;
		}
		this.editor = new DocxEditor(this.contentEl, {
			setIcon: (el, icon) => setIcon(el, icon),
			onChange: () => this.markDirty(),
			requestSave: () => void this.save(true),
			openLink: (href) => { if (isSafeUrl(href)) window.open(href, "_blank"); else new Notice("This link was not opened: only web and mail links are followed."); },
			openExternal: () => this.openExternal(),
			onModeChange: (on) => { this.editing = on; this.refreshStatus(); },
		}, { editing: this.editing, zoom });
		this.editor.load(this.doc);
		this.dirty = false;
		this.conflict = false;
		this.backedUp = false;
		this.lastWritten = null;
		this.lastWrite = null;
		this.refreshStatus();
		for (const f of pluginFeatures) try { f.onViewLoad?.(this); } catch (e) { console.error("[docx-editor]", f.name, e); }
		if (this.pendingEState) { const st = this.pendingEState; this.pendingEState = null; this.setEphemeralState(st); }
		if (scroll) window.requestAnimationFrame(() => { if (this.editor) this.editor.scroller.scrollTop = scroll; });
	}

	/** Link subpaths and other ephemeral state go to plugin features once the document is rendered. */
	setEphemeralState(state: unknown): void {
		super.setEphemeralState(state);
		if (!state || typeof state !== "object") return;
		if (!this.editor) { this.pendingEState = state as Record<string, unknown>; return; }
		for (const f of pluginFeatures) try { f.onEphemeralState?.(this, state as Record<string, unknown>); } catch (e) { console.error("[docx-editor]", f.name, e); }
	}

	teardown() {
		if (this.timer) { window.clearTimeout(this.timer); this.timer = null; }
		this.editor?.destroy();
		this.editor = null;
		this.doc?.destroy();
		this.doc = null;
	}

	/** Waits for an in-flight save, then writes edits made meanwhile. Call before the view or file goes away. */
	async flush(): Promise<void> {
		for (let i = 0; this.saving && i < 600; i++) await new Promise((r) => window.setTimeout(r, 50));
		if (this.dirty && !this.conflict) await this.save(false);
		else if (this.dirty && this.conflict) await this.keepConflictVersion();
	}

	/** The view goes away while in conflict: the user's unsaved version is kept as a backup copy, never dropped. */
	async keepConflictVersion(): Promise<void> {
		const file = this.file;
		if (!this.editor || !file) return;
		try {
			const data = await this.editor.save();
			await this.plugin.backup(file, data);
			this.dirty = false;
			new Notice(`${file.name} was closed with edits that were not saved because the file changed on disk. Your version is kept in the plugin's backups folder.`, 15000);
		} catch (e) {
			console.error("[docx-editor] could not keep the unsaved version", e);
		}
	}

	async onUnloadFile(file: TFile): Promise<void> {
		await this.flush();
		this.teardown();
		this.contentEl.empty();
	}

	async onClose(): Promise<void> {
		if (this.file) await this.flush();
		await super.onClose();
		this.teardown();
	}

	refreshStatus() {
		if (!this.editor) return;
		if (this.conflict) this.editor.setStatus("Changed on disk", "error");
		else if (this.saving) this.editor.setStatus("Saving…", "dirty");
		else if (this.dirty) this.editor.setStatus(this.plugin.settings.autosave ? "Edited" : "Unsaved", "dirty");
		else this.editor.setStatus(this.editing ? "Saved" : "Reading", "ok");
	}

	markDirty() {
		this.dirty = true;
		this.refreshStatus();
		if (!this.plugin.settings.autosave || this.conflict) return;
		if (this.timer) window.clearTimeout(this.timer);
		this.timer = window.setTimeout(() => { this.timer = null; void this.save(false); }, Math.max(300, this.plugin.settings.autosaveDelay));
	}

	async statOf(file: TFile): Promise<{ mtime: number; size: number } | null> {
		const st = await this.app.vault.adapter.stat(file.path).catch(() => null);
		return st ? { mtime: st.mtime, size: st.size } : { mtime: file.stat.mtime, size: file.stat.size };
	}

	async save(explicit: boolean): Promise<void> {
		if (!this.editor || !this.file) return;
		if (this.doc?.codec?.readOnly) { if (explicit) new Notice(this.doc.codec.readOnly); return; }
		if (!this.dirty && !explicit) return;
		if (this.conflict && !explicit) return;
		if (this.saving) { this.pendingSave = true; return; }
		if (this.timer) { window.clearTimeout(this.timer); this.timer = null; }
		this.saving = true;
		this.refreshStatus();
		const file = this.file;
		try {
			if (this.plugin.settings.backups && !this.backedUp && this.original) {
				await this.plugin.backup(file, this.original);
				this.backedUp = true;
			}
			this.dirty = false;
			const data = await this.editor.save();
			// another program (sync, a second pane) wrote the file since we read or wrote it and
			// the vault has not told us yet: do not overwrite that version, ask instead
			const wrote = await withFileLock(file.path, async () => {
				const now = await this.statOf(file);
				if (!explicit && this.diskStat && now && (now.mtime !== this.diskStat.mtime || now.size !== this.diskStat.size)) return false;
				this.selfWriteUntil = Date.now() + 3000;
				await this.app.vault.modifyBinary(file, data);
				this.diskStat = await this.statOf(file);
				return true;
			});
			if (!wrote) {
				this.dirty = true;
				this.conflict = true;
				new Notice(`${file.name} changed on disk while you had unsaved edits. Autosave is paused: save to keep your version, or run “Reload from disk” to take the other one.`, 10000);
				return;
			}
			this.lastWritten = data;
			this.lastWrite = { mtime: file.stat.mtime, size: file.stat.size };
			// no time window after the write: echoes are recognised by stat and bytes, so a real
			// external change right after our save is still noticed
			this.selfWriteUntil = 0;
			this.conflict = false;
		} catch (e) {
			this.dirty = true;
			console.error("[docx-editor] save failed", e);
			new Notice("DOCX save failed: " + String((e as Error)?.message ?? e));
		} finally {
			this.saving = false;
			this.refreshStatus();
			if (this.midSave) void this.keepMidSaveVersion(file);
		}
		if (this.pendingSave) { this.pendingSave = false; if (this.dirty) void this.save(false); }
	}

	/** A version written by someone else while our save was in flight is kept as a backup copy, never lost. */
	async keepMidSaveVersion(file: TFile): Promise<void> {
		const p = this.midSave;
		this.midSave = null;
		const other = p ? await p : null;
		if (!other || file !== this.file) return;
		const same = (a: ArrayBuffer | null, b: ArrayBuffer | null) => { if (!a || !b || a.byteLength !== b.byteLength) return false; const x = new Uint8Array(a), y = new Uint8Array(b); return x.every((v, i) => v === y[i]); };
		if (same(other, this.lastWritten) || same(other, this.original)) { this.onExternalModify(file); return; }
		const disk = await this.app.vault.readBinary(file).catch(() => null);
		if (disk && same(disk, other)) { this.onExternalModify(file); return; }
		await this.plugin.backup(file, other).catch((e) => console.error("[docx-editor] backup", e));
		new Notice(`${file.name} was changed on disk while it was being saved. Your version was written; the other version is kept in the plugin's backups folder.`, 15000);
	}

	onExternalModify(f: TAbstractFile) {
		if (!this.file || f !== this.file) return;
		if (this.saving) { if (!this.midSave) this.midSave = this.app.vault.readBinary(f as TFile).catch(() => null); return; }
		if (Date.now() < this.selfWriteUntil) return;
		const st = this.file.stat;
		if (this.lastWritten && this.lastWrite && st.mtime === this.lastWrite.mtime && st.size === this.lastWrite.size) return;
		if (this.lastWritten) { void this.ignoreOwnEcho(f as TFile); return; }
		if (!this.dirty) { void this.loadFrom(this.file, true); return; }
		this.conflict = true;
		this.refreshStatus();
		new Notice(`${this.file.name} changed on disk while you had unsaved edits. Autosave is paused: save to keep your version, or run “Reload from disk” to take the other one.`, 10000);
	}

	/** A late echo of our own save must not reload the view (undo history, password prompt). */
	async ignoreOwnEcho(f: TFile): Promise<void> {
		const mine = this.lastWritten;
		const disk = await this.app.vault.readBinary(f).catch(() => null);
		const a = mine ? new Uint8Array(mine) : null, b = disk ? new Uint8Array(disk) : null;
		const same = !!a && !!b && a.length === b.length && a.every((x, i) => x === b[i]);
		if (same || f !== this.file) return;
		this.lastWritten = null;
		this.lastWrite = null;
		// another program replaced what we wrote (a sync tool bringing back an older copy): the
		// view follows the disk, but the version we saved is kept, not silently dropped
		if (mine && !this.dirty && !this.saving) {
			await this.plugin.backup(f, mine).catch((e) => console.error("[docx-editor] backup", e));
			new Notice(`${f.name} was replaced on disk by another program and has been reloaded. The version you last saved is kept in the plugin's backups folder.`, 10000);
		}
		this.onExternalModify(f);
	}

	async reloadFromDisk(): Promise<void> {
		if (this.file) await this.loadFrom(this.file, true);
	}

	toggleEditing(): void { this.editor?.setEditing(!this.editing); }

	openExternal(): void {
		if (!this.file) return;
		const app = this.app as App & { openWithDefaultApp?: (p: string) => void };
		if (app.openWithDefaultApp) app.openWithDefaultApp(this.file.path);
		else new Notice("Opening in the default app is not supported on this platform.");
	}

	onPaneMenu(menu: Menu, source: string): void {
		super.onPaneMenu(menu, source);
		menu.addItem((i) => i.setTitle(this.editing ? "Switch to reading" : "Edit document").setIcon(this.editing ? "book-open" : "pencil").onClick(() => this.toggleEditing()));
		menu.addItem((i) => i.setTitle("Reload from disk").setIcon("refresh-cw").onClick(() => void this.reloadFromDisk()));
		menu.addItem((i) => i.setTitle("Open in default app").setIcon("external-link").onClick(() => this.openExternal()));
	}
}

export default class DocxPlugin extends Plugin {
	settings: DocxSettings = { ...DEFAULTS };

	async onload(): Promise<void> {
		await this.loadSettings();
		this.registerView(VIEW_TYPE_DOCX, (leaf) => new DocxView(leaf, this));
		this.registerExtensions(viewExtensions, VIEW_TYPE_DOCX);

		const active = () => this.app.workspace.getActiveViewOfType(DocxView);
		this.addCommand({ id: "new-docx", name: "Create new Word document", callback: () => void this.createDocx(null) });
		// left sidebar button; Obsidian lets the user hide or reorder it from the ribbon's context menu
		this.addRibbonIcon("file-plus", "New Word document", () => void this.createDocx(null));
		this.addCommand({
			id: "toggle-edit", name: "Toggle editing in Word document",
			checkCallback: (check) => { const v = active(); if (!v) return false; if (!check) v.toggleEditing(); return true; },
		});
		this.addCommand({
			id: "save", name: "Save Word document",
			checkCallback: (check) => { const v = active(); if (!v) return false; if (!check) void v.save(true); return true; },
		});
		this.addCommand({
			id: "reload", name: "Reload Word document from disk",
			checkCallback: (check) => { const v = active(); if (!v) return false; if (!check) void v.reloadFromDisk(); return true; },
		});
		this.addCommand({
			id: "open-external", name: "Open Word document in default app",
			checkCallback: (check) => { const v = active(); if (!v) return false; if (!check) v.openExternal(); return true; },
		});
		this.registerEvent(this.app.workspace.on("file-menu", (menu, file) => {
			if (file instanceof TFolder) menu.addItem((i) => i.setTitle("New Word document").setIcon("file-plus").onClick(() => void this.createDocx(file)));
		}));
		this.registerEvent(this.app.workspace.on("quit", (tasks) => {
			tasks.add(async () => {
				for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE_DOCX)) {
					const v = leaf.view;
					// flush: an autosave already in flight is waited for, then newer edits are written
					if (v instanceof DocxView) await v.flush();
				}
			});
		}));
		this.addSettingTab(new DocxSettingTab(this.app, this));
		for (const f of pluginFeatures) {
			try { await f.onload?.(this); } catch (e) { console.error("[docx-editor] feature", f.name, e); }
		}
	}

	async onunload(): Promise<void> {
		for (const leaf of this.app.workspace.getLeavesOfType(VIEW_TYPE_DOCX)) {
			const v = leaf.view;
			if (v instanceof DocxView) await v.flush();
		}
	}

	async loadSettings() {
		const defaults: DocxSettings = { ...DEFAULTS };
		for (const f of pluginFeatures) Object.assign(defaults, f.defaults ?? {});
		this.settings = Object.assign(defaults, await this.loadData());
	}
	async saveSettings() { await this.saveData(this.settings); }

	async createDocx(folder: TFolder | null): Promise<void> {
		// with no folder given, follow Obsidian's "Default location for new notes" setting
		const parent = folder ?? this.app.fileManager.getNewFileParent(this.app.workspace.getActiveFile()?.path ?? "");
		const base = parent.isRoot() ? "" : parent.path + "/";
		let path = normalizePath(base + "Untitled.docx");
		for (let n = 1; this.app.vault.getAbstractFileByPath(path); n++) path = normalizePath(`${base}Untitled ${n}.docx`);
		const file = await this.app.vault.createBinary(path, await blankDocx());
		await this.app.workspace.getLeaf(true).openFile(file);
	}

	/** Copies the file as it was when opened into the plugin's backups folder, keeping the newest few per file. */
	async backup(file: TFile, data: ArrayBuffer): Promise<void> {
		const adapter = this.app.vault.adapter;
		const dir = normalizePath(`${this.manifest.dir ?? ".obsidian/plugins/docx-editor"}/backups`);
		if (!(await adapter.exists(dir))) await adapter.mkdir(dir);
		const ext = (file.extension || "docx").toLowerCase();
		const stem = file.path.slice(0, file.path.length - (file.extension ? file.extension.length + 1 : 0)).replace(/[\\/:*?"<>|]/g, "__");
		const ts = window.moment ? window.moment().format("YYYY-MM-DD_HHmmss") : new Date().toISOString().replace(/[:.]/g, "-");
		// two backups of one file in the same second (an original and a kept version) must not overwrite each other
		let name = `${dir}/${stem}__${ts}.${ext}`;
		for (let n = 2; n < 100 && (await adapter.exists(name)); n++) name = `${dir}/${stem}__${ts}_${n}.${ext}`;
		await adapter.writeBinary(name, data);
		const listing = await adapter.list(dir);
		const mine = listing.files.filter((f) => f.slice(dir.length + 1).startsWith(stem + "__")).sort();
		while (mine.length > Math.max(1, this.settings.maxBackups)) await adapter.remove(mine.shift()!);
	}
}

class DocxSettingTab extends PluginSettingTab {
	constructor(app: App, public plugin: DocxPlugin) { super(app, plugin); }
	display(): void {
		const { containerEl } = this;
		containerEl.empty();
		const s = this.plugin.settings;
		const save = () => void this.plugin.saveSettings();
		new Setting(containerEl).setName("Open documents in edit mode").setDesc("Off opens every .docx read only until you press the pencil.")
			.addToggle((t) => t.setValue(s.openInEditMode).onChange((v) => { s.openInEditMode = v; save(); }));
		new Setting(containerEl).setName("Autosave").setDesc("Write changes back to the .docx shortly after you stop typing. Off means save with Mod+S or the save button.")
			.addToggle((t) => t.setValue(s.autosave).onChange((v) => { s.autosave = v; save(); }));
		new Setting(containerEl).setName("Autosave delay (ms)")
			.addText((t) => t.setValue(String(s.autosaveDelay)).onChange((v) => { const n = parseInt(v, 10); if (!isNaN(n)) { s.autosaveDelay = n; save(); } }));
		new Setting(containerEl).setName("Keep backups").setDesc("Before the first save of each editing session, copy the original into .obsidian/plugins/docx-editor/backups.")
			.addToggle((t) => t.setValue(s.backups).onChange((v) => { s.backups = v; save(); }));
		new Setting(containerEl).setName("Backups kept per document")
			.addText((t) => t.setValue(String(s.maxBackups)).onChange((v) => { const n = parseInt(v, 10); if (!isNaN(n)) { s.maxBackups = n; save(); } }));
		new Setting(containerEl).setName("Default zoom").setDesc("“fit” scales the page to the pane width, or a number like 1 or 1.25.")
			.addText((t) => t.setValue(String(s.zoom)).onChange((v) => { const n = parseFloat(v); s.zoom = v.trim() === "fit" || isNaN(n) ? "fit" : n; save(); }));
		for (const f of pluginFeatures) f.settings?.(containerEl, this.plugin);
	}
}
