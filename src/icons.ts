/*
 * Icons the plugin registers itself, for toolbar commands whose Lucide name changed between
 * the Lucide copies bundled by Obsidian 1.5 to 1.8 (setIcon renders nothing for a name the
 * running Obsidian does not know). Shapes are Lucide's (ISC license, https://lucide.dev),
 * drawn on Lucide's 24 unit grid; `obsidianIconContent` scales them to the 100 unit box that
 * Obsidian's addIcon expects. Every other icon name must be canonical in both reference
 * Lucide versions: test/features/icons.test.ts enforces it.
 */
export const CUSTOM_ICONS: Record<string, string> = {
	// lucide indent-increase (0.4xx) / indent (0.2xx)
	"docx-indent": '<path d="M21 12H11"/><path d="M21 18H11"/><path d="M21 6H11"/><path d="m3 8 4 4-4 4"/>',
	// lucide indent-decrease (0.4xx) / outdent (0.2xx)
	"docx-outdent": '<path d="M21 12H11"/><path d="M21 18H11"/><path d="M21 6H11"/><path d="m7 8-4 4 4 4"/>',
	// lucide omega (added after 0.292)
	"docx-symbol": '<path d="M3 20h4.5a.5.5 0 0 0 .5-.5v-.282a.52.52 0 0 0-.247-.437 8 8 0 1 1 8.494-.001.52.52 0 0 0-.247.438v.282a.5.5 0 0 0 .5.5H21"/>',
	// lucide a-arrow-up / a-arrow-down (added after 0.292)
	"docx-grow-font": '<path d="M3.5 13h6"/><path d="m2 16 4.5-9 4.5 9"/><path d="M18 16V7"/><path d="m14 11 4-4 4 4"/>',
	"docx-shrink-font": '<path d="M3.5 13h6"/><path d="m2 16 4.5-9 4.5 9"/><path d="M18 7v9"/><path d="m14 12 4 4 4-4"/>',
	// page break: the foot of one page, a dashed break, the head of the next
	"docx-page-break": '<path d="M5 3v4a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V3"/><path d="M2 12h2"/><path d="M7 12h3"/><path d="M14 12h3"/><path d="M20 12h2"/><path d="M5 21v-4a1 1 0 0 1 1-1h12a1 1 0 0 1 1 1v4"/>',
};

/** SVG content for Obsidian's addIcon (a 0 0 100 100 view box), stroked like Lucide icons. */
export function obsidianIconContent(shapes: string): string {
	return `<g transform="scale(4.1667)" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round" style="stroke-width: var(--icon-stroke, 2px)">${shapes}</g>`;
}
