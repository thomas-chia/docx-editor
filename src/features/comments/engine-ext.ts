/*
 * Engine side of comments: load the comment parts, render anchors with data attributes the
 * editor can find, clean deleted anchors from document.xml, and write the parts on save
 * (only when the comments changed, so untouched documents stay byte identical).
 */
import { extensions, isW, wAttr, wKids } from "../../engine";
import { cleanupDocumentXml, getState, isDirty, loadComments, writeComments } from "./model";
import { markerSpan, refSpan } from "./anchors";

const isRefRun = (r: Element): string | null => {
	let id: string | null = null;
	for (const k of wKids(r)) {
		if (k.localName === "rPr") continue;
		if (k.localName === "commentReference" && id === null) { id = wAttr(k, "id"); continue; }
		return null;
	}
	for (let c = r.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && !isW(c)) return null;
	return id;
};

extensions.push({
	name: "comments",
	async onLoad(doc) {
		try { await loadComments(doc); } catch (e) {
			console.error("[docx-editor] comments could not be read; they are kept untouched", e);
			delete doc.ext.comments;
		}
	},
	renderInline(doc, el, out) {
		if (!isW(el) || (el.localName !== "commentRangeStart" && el.localName !== "commentRangeEnd")) return false;
		out.appendChild(markerSpan(doc, el, el.localName === "commentRangeStart" ? "cms" : "cme", wAttr(el, "id") ?? ""));
		return true;
	},
	renderBlock(doc, el, out) {
		if (!isW(el) || (el.localName !== "commentRangeStart" && el.localName !== "commentRangeEnd")) return false;
		out.appendChild(markerSpan(doc, el, el.localName === "commentRangeStart" ? "cms" : "cme", wAttr(el, "id") ?? "", true));
		return true;
	},
	renderRun(doc, r, out) {
		if (!r.lastChild) return false;
		const id = isRefRun(r);
		if (id === null) return false;
		out.appendChild(refSpan(doc, r, id));
		return true;
	},
	afterReconcile(doc) {
		const st = getState(doc);
		if (st) cleanupDocumentXml(doc, st);
	},
	async beforeZip(doc) {
		const st = getState(doc);
		if (st && (isDirty(st) || st.written)) await writeComments(doc, st);
	},
});
