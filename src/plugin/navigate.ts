/*
 * Ephemeral state handling for the Word view: `[[file.docx#Heading]]` links arrive as
 * `{subpath: "#Heading"}` (Obsidian's openLinkText), search results as `{docxMatch: {...}}`.
 */
import type { DocxView } from "../main";
import { pluginFeatures } from "../plugin-features";
import { findHeading, flashRange, headingsOf, matchRange, rangeForOffsets } from "./headings";

export interface DocxMatchState { block: number; query: string; occurrence?: number }

/** Scrolls an element of the view to the top third of the pane. */
export function scrollToEl(view: DocxView, el: HTMLElement, where: "start" | "center" = "start"): void {
	const ed = view.editor;
	if (!ed) return;
	const sc = ed.scroller;
	const top = el.getBoundingClientRect().top - sc.getBoundingClientRect().top + sc.scrollTop;
	sc.scrollTop = Math.max(0, where === "center" ? top - sc.clientHeight / 2 : top - 24);
}

/** Selects a range in the view (caret or match), keeps it as the editor's last range and flashes it. */
export function selectInView(view: DocxView, r: Range, focus = true): void {
	const ed = view.editor;
	if (!ed) return;
	if (focus && ed.editing) ed.body.focus({ preventScroll: true });
	ed.select(r);
	ed.lastRange = r.cloneRange();
	flashRange(r);
}

export function goToHeading(view: DocxView, subpath: string): boolean {
	const ed = view.editor, doc = view.doc;
	if (!ed || !doc) return false;
	const h = findHeading(headingsOf(doc, ed.body), subpath);
	if (!h) return false;
	scrollToEl(view, h.el, "start");
	const r = rangeForOffsets(h.el, 0, (h.el.textContent ?? "").length);
	if (r) {
		flashRange(r);
		const c = r.cloneRange(); c.collapse(true);
		if (ed.editing) ed.body.focus({ preventScroll: true });
		ed.select(c); ed.lastRange = c;
	}
	view.containerEl.dataset.docxNav = "heading:" + h.text;
	return true;
}

export function goToMatch(view: DocxView, m: DocxMatchState): boolean {
	const ed = view.editor;
	if (!ed) return false;
	const r = matchRange(ed.body, m.block, m.query, m.occurrence ?? 0);
	if (!r) return false;
	const host = (r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement) as HTMLElement;
	scrollToEl(view, host, "center");
	selectInView(view, r);
	view.containerEl.dataset.docxNav = "match:" + r.toString();
	return true;
}

pluginFeatures.push({
	name: "navigate",
	onEphemeralState(view, state) {
		const m = state.docxMatch as DocxMatchState | undefined;
		if (m && typeof m.query === "string") { goToMatch(view, m); return; }
		const sub = state.subpath;
		if (typeof sub === "string" && sub.length > 1) goToHeading(view, sub);
	},
});
