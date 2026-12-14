/*
 * Obsidian side of the formats feature: opens .docm/.dotx/.dotm/.doc in the DOCX view,
 * asks for document passwords, converts legacy .doc files and creates documents from
 * templates.
 */
import { App, Modal, Notice, TFile, normalizePath } from "obsidian";
import type DocxPlugin from "../main";
import type { DocxView } from "../main";
import { pluginFeatures, viewExtensions } from "../plugin-features";
import { CONVERT_EVENT } from "../formats";
import { isCfb } from "../formats/cfb";
import { templateToDocument } from "../formats/template";

viewExtensions.push("docm", "dotx", "dotm", "doc");

class PasswordModal extends Modal {
	done = false;
	constructor(app: App, public fileName: string, public error: string | undefined, public resolve: (v: string | null) => void) { super(app); }
	onOpen(): void {
		this.modalEl.addClass("docx-password-modal");
		this.titleEl.setText("Password protected document");
		const { contentEl } = this;
		contentEl.createEl("p", { text: `Enter the password to open ${this.fileName}.` });
		const input = contentEl.createEl("input", { type: "password", attr: { "aria-label": "Password", autocomplete: "off" } });
		contentEl.createDiv({ cls: "docx-password-error", text: this.error ?? "" });
		const row = contentEl.createDiv({ cls: "docx-password-buttons" });
		const cancel = row.createEl("button", { text: "Cancel" });
		const ok = row.createEl("button", { text: "Open", cls: "mod-cta" });
		const submit = () => { this.done = true; this.resolve(input.value); this.close(); };
		ok.onclick = submit;
		cancel.onclick = () => this.close();
		input.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); submit(); } });
		window.setTimeout(() => input.focus(), 0);
	}
	onClose(): void {
		this.contentEl.empty();
		if (!this.done) this.resolve(null);
	}
}

export function askPassword(app: App, fileName: string, error?: string): Promise<string | null> {
	return new Promise((resolve) => new PasswordModal(app, fileName, error, resolve).open());
}

/** A free path next to `file` with the given extension: "name.docx", "name 1.docx", … */
function siblingPath(plugin: DocxPlugin, file: TFile, ext: string): string {
	const base = file.parent && !file.parent.isRoot() ? file.parent.path + "/" : "";
	let path = normalizePath(`${base}${file.basename}.${ext}`);
	for (let n = 1; plugin.app.vault.getAbstractFileByPath(path); n++) path = normalizePath(`${base}${file.basename} ${n}.${ext}`);
	return path;
}

const toBuffer = (u: Uint8Array): ArrayBuffer => u.buffer.slice(u.byteOffset, u.byteOffset + u.byteLength) as ArrayBuffer;

async function convertLegacy(view: DocxView, docx: Uint8Array | undefined): Promise<void> {
	const file = view.file;
	if (!file || !docx) return;
	try {
		const path = siblingPath(view.plugin, file, "docx");
		const created = await view.app.vault.createBinary(path, toBuffer(docx)); // the .doc itself is never written
		new Notice(`Converted to ${created.name}`);
		await view.leaf.openFile(created);
	} catch (e) {
		new Notice("Conversion failed: " + String((e as Error)?.message ?? e));
	}
}

export async function newFromTemplate(plugin: DocxPlugin, file: TFile): Promise<void> {
	try {
		const data = new Uint8Array(await plugin.app.vault.readBinary(file));
		if (isCfb(data)) { new Notice("Password protected templates cannot be used here. Remove the password in Word first."); return; }
		const { bytes, removedMacros } = await templateToDocument(data);
		const created = await plugin.app.vault.createBinary(siblingPath(plugin, file, "docx"), toBuffer(bytes));
		new Notice(`Created ${created.name}` + (removedMacros ? ". Macros stay in the template; a .docx cannot hold them." : ""));
		await plugin.app.workspace.getLeaf(true).openFile(created);
	} catch (e) {
		new Notice("Could not create a document from this template: " + String((e as Error)?.message ?? e));
	}
}

const isTemplate = (f: TFile | null | undefined): f is TFile => !!f && /^(dotx|dotm)$/i.test(f.extension);

pluginFeatures.push({
	name: "formats",
	openContext(view, ctx) {
		ctx.askPassword = (q) => askPassword(view.app, q.fileName ?? view.file?.name ?? "this document", q.error);
	},
	onload(plugin) {
		plugin.addCommand({
			id: "new-from-template", name: "New document from template",
			checkCallback: (check) => {
				const f = plugin.app.workspace.getActiveFile();
				if (!isTemplate(f)) return false;
				if (!check) void newFromTemplate(plugin, f);
				return true;
			},
		});
		plugin.registerEvent(plugin.app.workspace.on("file-menu", (menu, file) => {
			if (file instanceof TFile && isTemplate(file)) menu.addItem((i) => i.setTitle("New document from template").setIcon("file-plus").onClick(() => void newFromTemplate(plugin, file)));
		}));
	},
	onViewLoad(view) {
		// the editor root is rebuilt on every load, so the listener never piles up
		view.editor?.root.addEventListener(CONVERT_EVENT, (e) => void convertLegacy(view, (e as CustomEvent).detail?.docx));
	},
});
