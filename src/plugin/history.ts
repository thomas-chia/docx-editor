/*
 * Obsidian glue for backups and version comparison. The logic lives in src/history/ (tested
 * without Obsidian); this file only wires commands, menus, modals and the toolbar button.
 */
import { App, FuzzySuggestModal, Modal, Notice, TFile, normalizePath } from "obsidian";
import { pluginFeatures } from "../plugin-features";
import type DocxPlugin from "../main";
import type { DocxView } from "../main";
import { BackupEntry, listBackups, restoreBackup } from "../history/backups";
import { docxParagraphs } from "../history/text";
import { diffParagraphs } from "../history/diff";
import { renderCompare } from "../history/view";

const VIEW = "docx-editor-view"; // VIEW_TYPE_DOCX in main.ts (not imported to avoid a module cycle)

/** Same folder DocxPlugin.backup() writes to. */
export const backupDir = (plugin: DocxPlugin) => normalizePath(`${plugin.manifest.dir ?? ".obsidian/plugins/docx-editor"}/backups`);

function viewsOf(app: App, file: TFile): DocxView[] {
	return app.workspace.getLeavesOfType(VIEW).map((l) => l.view as unknown as DocxView).filter((v) => v.file === file);
}

function activeDocx(app: App): TFile | null {
	const f = app.workspace.getActiveFile();
	return f && f.extension.toLowerCase() === "docx" ? f : null;
}

/** Current bytes as shown in an open view (unsaved edits included), else the file on disk. */
async function currentBytes(app: App, file: TFile): Promise<ArrayBuffer> {
	const v = viewsOf(app, file).find((x) => x.editor);
	if (v?.editor && v.dirty) return v.editor.save();
	return app.vault.readBinary(file);
}

async function openCompare(app: App, left: () => Promise<ArrayBuffer>, right: () => Promise<ArrayBuffer>, leftLabel: string, rightLabel: string) {
	try {
		const [a, b] = await Promise.all([left(), right()]);
		const [pa, pb] = await Promise.all([docxParagraphs(a), docxParagraphs(b)]);
		new CompareModal(app, diffParagraphs(pa, pb), leftLabel, rightLabel).open();
	} catch (e) {
		console.error("[docx-editor] compare failed", e);
		new Notice("Could not compare: " + String((e as Error)?.message ?? e));
	}
}

class CompareModal extends Modal {
	constructor(app: App, public result: ReturnType<typeof diffParagraphs>, public leftLabel: string, public rightLabel: string) { super(app); }
	onOpen() {
		this.modalEl.addClass("docx-compare-modal");
		this.titleEl.setText("Compare versions");
		renderCompare(this.contentEl, this.result, { leftLabel: this.leftLabel, rightLabel: this.rightLabel, mode: "inline", onlyChanges: true });
	}
	onClose() { this.contentEl.empty(); }
}

class BackupModal extends Modal {
	entries: BackupEntry[] = [];
	constructor(app: App, public plugin: DocxPlugin, public file: TFile) { super(app); }

	async onOpen() {
		this.modalEl.addClass("docx-backup-modal");
		this.titleEl.setText("Backups of " + this.file.name);
		this.contentEl.createDiv({ cls: "docx-bk-loading", text: "Loading…" });
		try {
			this.entries = await listBackups(this.app.vault.adapter, backupDir(this.plugin), this.file.path);
		} catch (e) {
			this.entries = [];
			console.error("[docx-editor] listing backups failed", e);
		}
		this.draw();
	}

	draw() {
		const el = this.contentEl;
		el.empty();
		if (!this.entries.length) {
			el.createEl("p", { cls: "docx-bk-empty", text: "No backups yet. A backup of the original is made before the first save of each editing session." });
			return;
		}
		el.createEl("p", { cls: "docx-bk-hint", text: "Newest first. Compare shows what changed between the backup and the document now. Restore backs up the current file first." });
		const list = el.createDiv({ cls: "docx-bk-list" });
		for (const b of this.entries) {
			const row = list.createDiv({ cls: "docx-bk-row" });
			row.createSpan({ cls: "docx-bk-time", text: b.label });
			const acts = row.createDiv({ cls: "docx-bk-actions" });
			const cmp = acts.createEl("button", { text: "Compare" });
			cmp.onclick = () => void openCompare(this.app, () => this.app.vault.adapter.readBinary(b.path), () => currentBytes(this.app, this.file), "Backup " + b.label, "Current document");
			const rs = acts.createEl("button", { text: "Restore", cls: "mod-warning" });
			rs.onclick = () => this.confirm(row, b);
		}
	}

	confirm(row: HTMLElement, b: BackupEntry) {
		row.querySelector(".docx-bk-confirm")?.remove();
		const c = row.createDiv({ cls: "docx-bk-confirm" });
		c.createSpan({ text: `Replace the document with the version from ${b.label}? The current file is backed up first.` });
		const yes = c.createEl("button", { text: "Restore", cls: "mod-warning" });
		const no = c.createEl("button", { text: "Cancel" });
		no.onclick = () => c.remove();
		yes.onclick = async () => {
			yes.disabled = true;
			try {
				await restoreFile(this.plugin, this.file, b.path);
				new Notice(`Restored ${this.file.name} from the backup of ${b.label}.`);
				this.close();
			} catch (e) {
				console.error("[docx-editor] restore failed", e);
				new Notice("Restore failed: " + String((e as Error)?.message ?? e));
				yes.disabled = false;
			}
		};
	}

	onClose() { this.contentEl.empty(); }
}

export async function restoreFile(plugin: DocxPlugin, file: TFile, backupPath: string): Promise<void> {
	const app = plugin.app;
	const views = viewsOf(app, file);
	await restoreBackup({
		fs: app.vault.adapter,
		flush: async () => { for (const v of views) if (v.dirty && !v.conflict) await v.save(true); },
		readCurrent: () => app.vault.readBinary(file),
		backupCurrent: (data) => plugin.backup(file, data),
		writeCurrent: async (data) => {
			for (const v of views) { if (v.timer) { window.clearTimeout(v.timer); v.timer = null; } v.dirty = false; v.selfWriteUntil = Date.now() + 3000; }
			await app.vault.modifyBinary(file, data);
		},
		reload: async () => { for (const v of views) await v.loadFrom(file, false); },
	}, backupPath);
}

class PickDocxModal extends FuzzySuggestModal<TFile> {
	constructor(app: App, public current: TFile) {
		super(app);
		this.setPlaceholder("Pick a Word document to compare with " + current.name);
	}
	getItems(): TFile[] { return this.app.vault.getFiles().filter((f) => f.extension.toLowerCase() === "docx" && f !== this.current); }
	getItemText(f: TFile): string { return f.path; }
	onChooseItem(f: TFile): void {
		void openCompare(this.app, () => this.app.vault.readBinary(f), () => currentBytes(this.app, this.current), f.name, this.current.name);
	}
}

export function openBackups(plugin: DocxPlugin, file: TFile) { new BackupModal(plugin.app, plugin, file).open(); }
export function pickCompare(plugin: DocxPlugin, file: TFile) { new PickDocxModal(plugin.app, file).open(); }

pluginFeatures.push({
	name: "history",
	onload(plugin) {
		plugin.addCommand({
			id: "restore-backup", name: "Restore Word document from backup",
			checkCallback: (check) => { const f = activeDocx(plugin.app); if (!f) return false; if (!check) openBackups(plugin, f); return true; },
		});
		plugin.addCommand({
			id: "compare-docx", name: "Compare with another Word document…",
			checkCallback: (check) => { const f = activeDocx(plugin.app); if (!f) return false; if (!check) pickCompare(plugin, f); return true; },
		});
		// file explorer context menu and the view's pane menu (FileView passes it through file-menu)
		plugin.registerEvent(plugin.app.workspace.on("file-menu", (menu, file) => {
			if (!(file instanceof TFile) || file.extension.toLowerCase() !== "docx") return;
			menu.addItem((i) => i.setTitle("Restore from backup…").setIcon("history").onClick(() => openBackups(plugin, file)));
			menu.addItem((i) => i.setTitle("Compare with another Word document…").setIcon("git-compare").onClick(() => pickCompare(plugin, file)));
		}));
	},
	onViewLoad(view) {
		const ed = view.editor;
		if (!ed || !view.file) return;
		const g = ed.toolbar.querySelector<HTMLElement>(".docx-cm-group") ?? ed.group("docx-history-group", { tab: "review", order: 30 });
		ed.button("history", "history", "Backups and compare", () => { if (view.file) openBackups(view.plugin, view.file); }, g);
	},
});
