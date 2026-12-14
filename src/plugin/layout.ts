/*
 * Obsidian side of page layout: default view setting, commands, and Export to PDF.
 * Export uses Electron's webContents.printToPDF when the renderer can reach it
 * (@electron/remote or the legacy electron.remote), printing only the paginated pages
 * through the print CSS, and writes the PDF next to the .docx through the vault.
 * Without it, Export falls back to the system print dialog (which can save as PDF).
 */
import { Notice, Setting, TFile, normalizePath } from "obsidian";
import { pluginFeatures } from "../plugin-features";
import type DocxPlugin from "../main";
import type { DocxView } from "../main";
import { layoutOf, LayoutController } from "../features/layout";

interface PrintableContents { printToPDF(opts: Record<string, unknown>): Promise<Uint8Array | ArrayBuffer> }

/** Finds the current window's webContents, if this renderer can reach it. */
export function webContents(): PrintableContents | null {
	const req = (window as unknown as { require?: (m: string) => unknown }).require;
	if (typeof req !== "function") return null;
	const tries: (() => unknown)[] = [
		() => (req("@electron/remote") as { getCurrentWebContents?: () => unknown })?.getCurrentWebContents?.(),
		() => (req("electron") as { remote?: { getCurrentWebContents?: () => unknown } })?.remote?.getCurrentWebContents?.(),
	];
	for (const t of tries) {
		try {
			const wc = t() as PrintableContents | undefined;
			if (wc && typeof wc.printToPDF === "function") return wc;
		} catch { /* not available */ }
	}
	return null;
}

export async function exportPdf(view: DocxView, c: LayoutController): Promise<void> {
	const file = view.file;
	if (!file) return;
	const wc = webContents();
	if (!wc) { new Notice("PDF export needs the desktop app; opening the print dialog instead (choose Save as PDF)."); c.print(); return; }
	const done = c.preparePrint();
	try {
		// let the print root lay out before printing
		await new Promise((r) => window.setTimeout(r, 50));
		let data: Uint8Array | ArrayBuffer;
		try {
			data = await wc.printToPDF({ printBackground: true, preferCSSPageSize: true, margins: { top: 0, bottom: 0, left: 0, right: 0 } });
		} catch {
			data = await wc.printToPDF({ printBackground: true, preferCSSPageSize: true, marginsType: 1 });
		}
		const bytes = data instanceof ArrayBuffer ? data : (data as Uint8Array).buffer.slice((data as Uint8Array).byteOffset, (data as Uint8Array).byteOffset + (data as Uint8Array).byteLength);
		const path = normalizePath(file.path.replace(/\.docx$/i, "") + ".pdf");
		const existing = view.app.vault.getAbstractFileByPath(path);
		if (existing instanceof TFile) await view.app.vault.modifyBinary(existing, bytes as ArrayBuffer);
		else await view.app.vault.createBinary(path, bytes as ArrayBuffer);
		new Notice("Saved " + path);
	} catch (e) {
		console.error("[docx-editor] PDF export failed", e);
		new Notice("PDF export failed: " + String((e as Error)?.message ?? e));
	} finally {
		done();
	}
}

pluginFeatures.push({
	name: "layout",
	defaults: { layoutView: "page" },
	onload(plugin: DocxPlugin) {
		const current = (): { view: DocxView; c: LayoutController } | null => {
			const leaf = plugin.app.workspace.activeLeaf;
			const view = leaf?.view as unknown as DocxView | undefined;
			const c = layoutOf(view?.editor);
			return view && c ? { view, c } : null;
		};
		const cmd = (id: string, name: string, fn: (x: { view: DocxView; c: LayoutController }) => void) =>
			plugin.addCommand({ id, name, checkCallback: (check) => { const x = current(); if (!x) return false; if (!check) fn(x); return true; } });
		cmd("toggle-page-view", "Toggle page view and web view", ({ c }) => c.setMode(c.mode === "page" ? "web" : "page"));
		cmd("page-setup", "Page setup", ({ c }) => void c.pageSetup());
		cmd("print", "Print Word document", ({ c }) => c.print());
		cmd("export-pdf", "Export Word document to PDF", ({ c }) => void c.exportToPdf());
	},
	onViewLoad(view: DocxView) {
		const c = layoutOf(view.editor);
		if (!c) return;
		c.exportPdf = () => exportPdf(view, c);
		if (view.plugin.settings.layoutView === "web" && c.mode === "page") c.setMode("web");
	},
	settings(containerEl: HTMLElement, plugin: DocxPlugin) {
		new Setting(containerEl).setName("Default view").setDesc("Page view shows separate pages with headers and footers; Web view is one continuous sheet.")
			.addDropdown((d) => d.addOption("page", "Page view").addOption("web", "Web view").setValue(String(plugin.settings.layoutView ?? "page"))
				.onChange((v) => { plugin.settings.layoutView = v; void plugin.saveSettings(); }));
	},
});
