/* "Convert Word document to Markdown": writes <name>.md next to the .docx (never overwriting). */
import { Notice, TFile, normalizePath } from "obsidian";
import { DocxDocument } from "../engine";
import { DocxView } from "../main";
import type DocxPlugin from "../main";
import { pluginFeatures, viewExtensions } from "../plugin-features";
import { docxToMarkdown } from "./docx-markdown";

/** First free "<dir>/<base>.md", then "<base> 1.md", "<base> 2.md"… */
export function freeNotePath(plugin: DocxPlugin, file: TFile): string {
	const dir = file.parent && !file.parent.isRoot() ? file.parent.path + "/" : "";
	let p = normalizePath(`${dir}${file.basename}.md`);
	for (let n = 1; plugin.app.vault.getAbstractFileByPath(p); n++) p = normalizePath(`${dir}${file.basename} ${n}.md`);
	return p;
}

export async function convertToMarkdown(plugin: DocxPlugin, file: TFile, open = true): Promise<TFile | null> {
	const app = plugin.app;
	// write pending edits first so the note reflects what is on screen
	let openDoc: DocxDocument | null = null;
	for (const leaf of app.workspace.getLeavesOfType("docx-editor-view")) {
		const v = leaf.view;
		if (!(v instanceof DocxView) || v.file !== file) continue;
		if (v.dirty && !v.conflict) await v.flush();
		// a password protected document is converted from the open (decrypted) view, never prompting again
		if (v.doc?.codec && !v.dirty) openDoc = v.doc;
	}
	let doc: DocxDocument | null = null;
	try {
		try {
			doc = openDoc ?? (await DocxDocument.load(await app.vault.readBinary(file), { fileName: file.name }));
		} catch (e) {
			if (/password/i.test(String((e as Error)?.message))) { new Notice(`${file.name} is password protected. Open it, enter the password, then convert.`); return null; }
			throw e;
		}
		const mdPath = freeNotePath(plugin, file);
		const md = await docxToMarkdown(doc, {
			baseName: file.basename,
			saveImage: async (bytes, name) => {
				const path = await app.fileManager.getAvailablePathForAttachment(name, mdPath);
				const img = await app.vault.createBinary(path, bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer);
				const link = app.fileManager.generateMarkdownLink(img, mdPath);
				return link.startsWith("!") ? link : "!" + link;
			},
		});
		const note = await app.vault.create(mdPath, md);
		new Notice(`Converted to ${note.path}`);
		if (open) await app.workspace.getLeaf("tab").openFile(note, { active: true });
		return note;
	} catch (e) {
		console.error("[docx-editor] convert failed", e);
		new Notice("Could not convert " + file.name + ": " + String((e as Error)?.message ?? e));
		return null;
	} finally {
		if (doc && doc !== openDoc) doc.destroy();
	}
}

pluginFeatures.push({
	name: "convert",
	onload(plugin) {
		plugin.addCommand({
			id: "convert-to-markdown", name: "Convert Word document to Markdown",
			checkCallback: (checking) => {
				const v = plugin.app.workspace.getActiveViewOfType(DocxView);
				const f = v?.file ?? null;
				if (!f) return false;
				if (!checking) void convertToMarkdown(plugin, f);
				return true;
			},
		});
		plugin.registerEvent(plugin.app.workspace.on("file-menu", (menu, file) => {
			if (file instanceof TFile && viewExtensions.includes(file.extension.toLowerCase())) menu.addItem((i) => i.setTitle("Convert to Markdown").setIcon("file-down").onClick(() => void convertToMarkdown(plugin, file)));
		}));
	},
});
