/*
 * Paragraph merges across a style boundary. When Backspace / Delete joins two paragraphs
 * whose text looks different (a heading and body text, a list item and a normal paragraph),
 * Chromium rebuilds the moved runs as anonymous "style spans": the data-rid ids are lost, so
 * on save the moved text took the previous run's properties (its own bold, size, colour,
 * East Asian font were dropped) while the screen still showed the old look. Here such merges
 * move the run spans themselves and restyle them for the paragraph they now belong to, so the
 * screen shows what is saved. Merges between paragraphs that look alike stay native.
 */
import type { DocxEditor } from "../../editor";
import { atParaEnd, atParaStart, isEmptyPara } from "../formatting/common";

const LOOK = ["fontWeight", "fontStyle", "fontSize", "fontFamily", "color", "textDecorationLine", "backgroundColor", "textTransform", "fontVariant", "verticalAlign"] as const;

function sameLook(a: HTMLElement, b: HTMLElement): boolean {
	const ca = getComputedStyle(a), cb = getComputedStyle(b);
	return LOOK.every((k) => ca[k] === cb[k]);
}

function plain(ed: DocxEditor, p: Element | null): p is HTMLElement {
	if (!p || p.tagName !== "P" || !ed.body.contains(p)) return false;
	if (p.closest("[data-aid],[data-outside],.docx-header,.docx-footer")) return false;
	const host = p.parentElement?.closest<HTMLElement>("[contenteditable]");
	return !!host && host.isContentEditable;
}

function dropFillers(p: HTMLElement) {
	p.querySelectorAll("br[data-filler]").forEach((b) => b.remove());
	// a trailing <br> is the placeholder of an empty last line
	const last = p.lastChild;
	if (last && last.nodeType === 1 && (last as Element).tagName === "BR") last.remove();
}

/** Moves b's content to the end of a (or a's to the start of b when a is empty); returns the caret. */
function join(ed: DocxEditor, a: HTMLElement, b: HTMLElement, keepEmptyFirst: boolean): Range {
	const doc = ed.doc;
	const d = a.ownerDocument;
	const r = d.createRange();
	if (!keepEmptyFirst && isEmptyPara(a) && !isEmptyPara(b)) {
		// deleting an empty line keeps the next paragraph as it is (markers move with it)
		dropFillers(a);
		const first = b.firstChild;
		while (a.firstChild) b.insertBefore(a.firstChild, first);
		a.remove();
		if (first && first.parentNode === b) r.setStartBefore(first); else r.setStart(b, b.childNodes.length);
		r.collapse(true);
		return r;
	}
	dropFillers(a);
	b.querySelectorAll("br[data-filler]").forEach((x) => x.remove());
	const junction = a.lastChild;
	while (b.firstChild) a.appendChild(b.firstChild);
	b.remove();
	doc.refreshParagraph(a);
	doc.ensureFiller(a);
	const deepLast = (n: Node): Node => { while (n.lastChild && n.nodeType === 1 && (n as Element).getAttribute("contenteditable") !== "false") n = n.lastChild; return n; };
	if (!junction) r.setStart(a, 0);
	else {
		const t = deepLast(junction);
		if (t.nodeType === 3) r.setStart(t, (t as Text).length);
		else r.setStartAfter(junction);
	}
	r.collapse(true);
	return r;
}

/**
 * Deletes a selection that runs from one paragraph into a differently styled one by moving the
 * run spans (no undo step: callers record first). Returns the caret, or null when the selection
 * is not such a case (callers then delete natively).
 */
export function deleteAcrossStyles(ed: DocxEditor, r: Range | null): Range | null {
	if (!r || r.collapsed) return null;
	const pOf = (n: Node) => (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest("p") ?? null;
	const ps = pOf(r.startContainer), pe = pOf(r.endContainer);
	if (!plain(ed, ps) || !plain(ed, pe)) return null;
	if (ps === pe || ps.parentElement !== pe.parentElement || sameLook(ps, pe)) return null;
	for (let x = ps.nextElementSibling; x && x !== pe; x = x.nextElementSibling) if (!plain(ed, x) && !(x as HTMLElement).classList.contains("docx-marker")) return null;
	if (!(ps.compareDocumentPosition(pe) & 4)) return null;
	r.deleteContents();
	const caret = join(ed, ps, pe, true);
	ed.select(caret);
	ed.lastRange = caret.cloneRange();
	return caret;
}

export function attachMerge(ed: DocxEditor): () => void {
	const handler = (e: InputEvent): boolean => {
		const t = e.inputType;
		const del = t.startsWith("delete") && t !== "deleteByDrag";
		const ins = t === "insertText" || t === "insertReplacementText";
		const brk = t === "insertLineBreak" || t === "insertParagraph";
		if (!ed.editing || ed.composing || (!del && !ins && !brk)) return false;
		const sel = ed.body.ownerDocument.getSelection();
		if (!sel || !sel.rangeCount) return false;
		const r = sel.getRangeAt(0);
		const pOf = (n: Node) => (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest("p") ?? null;
		const ps = pOf(r.startContainer), pe = pOf(r.endContainer);
		if (!plain(ed, ps) || !plain(ed, pe)) return false;
		if (r.collapsed) {
			if (!del || /Word|Line|Soft|Hard/.test(t)) return false;
			let a: HTMLElement, b: HTMLElement;
			if (t === "deleteContentBackward" && atParaStart(ps, r)) { const prev = ps.previousElementSibling; if (!plain(ed, prev)) return false; a = prev; b = ps; }
			else if (t === "deleteContentForward" && atParaEnd(ps, r)) { const next = ps.nextElementSibling; if (!plain(ed, next)) return false; a = ps; b = next; }
			else return false;
			if (a.parentElement !== b.parentElement || sameLook(a, b)) return false;
			e.preventDefault();
			ed.record("delete", true);
			const caret = join(ed, a, b, false);
			ed.select(caret);
			ed.lastRange = caret.cloneRange();
			ed.changed();
			return true;
		}
		// a selection from one paragraph into a differently styled one (typed over, deleted, or
		// replaced by a line break or a new paragraph)
		if (ps === pe || ps.parentElement !== pe.parentElement || sameLook(ps, pe)) return false;
		for (let x = ps.nextElementSibling; x && x !== pe; x = x.nextElementSibling) if (!plain(ed, x) && !(x as HTMLElement).classList.contains("docx-marker")) return false;
		if (!(ps.compareDocumentPosition(pe) & 4)) return false;
		e.preventDefault();
		ed.record(del ? "delete" : brk ? "break" : "type", true);
		deleteAcrossStyles(ed, r);
		const data = e.data ?? e.dataTransfer?.getData("text/plain") ?? "";
		if ((ins && data) || brk) {
			ed.suppress = true;
			try {
				if (brk) ed.body.ownerDocument.execCommand(t);
				else ed.body.ownerDocument.execCommand("insertText", false, data);
			} finally { ed.suppress = false; }
		}
		ed.changed();
		return true;
	};
	ed.beforeInputHandlers.push(handler);
	return () => { const i = ed.beforeInputHandlers.indexOf(handler); if (i >= 0) ed.beforeInputHandlers.splice(i, 1); };
}
