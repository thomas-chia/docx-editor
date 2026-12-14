import type DocxPlugin from "./main";
import type { DocxView } from "./main";
import type { CodecContext } from "./engine";

/**
 * Obsidian-level features. Add one object per feature area to `pluginFeatures` from a
 * module in src/plugin/ and import that module in src/plugin/index.ts.
 */
export interface PluginFeature {
	name: string;
	defaults?: Record<string, unknown>;
	onload?(plugin: DocxPlugin): void | Promise<void>;
	onViewLoad?(view: DocxView): void;
	/** Fills the context passed to package codecs when a file is opened (e.g. a password prompt). */
	openContext?(view: DocxView, ctx: CodecContext): void;
	/** Ephemeral state given to the view (link subpath `{subpath: "#Heading"}`, search matches…), after the document is loaded. */
	onEphemeralState?(view: DocxView, state: Record<string, unknown>): void;
	settings?(containerEl: HTMLElement, plugin: DocxPlugin): void;
}
export const pluginFeatures: PluginFeature[] = [];

/** File extensions opened by the DOCX view. Feature modules may push more on import. */
export const viewExtensions: string[] = ["docx"];
