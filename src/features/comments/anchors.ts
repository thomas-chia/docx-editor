/*
 * Comment anchors in the rendered body: marker spans for commentRangeStart / End
 * (data-cms / data-cme) and the atomic reference run (data-cmref). They are real content
 * (they map to XML nodes through data-mid / data-aid), so reconcile places them on save.
 */
import { DocxDocument, W } from "../../engine";

export function markerSpan(doc: DocxDocument, node: Element, kind: "cms" | "cme", id: string, block = false): HTMLElement {
	const m = doc.h(block ? "div" : "span", "docx-marker");
	m.contentEditable = "false";
	m.dataset.mid = doc.reg(node);
	m.dataset[kind] = id;
	return m;
}

export function refSpan(doc: DocxDocument, run: Element, id: string): HTMLElement {
	const a = doc.h("span", "docx-atomic docx-cm-ref");
	a.contentEditable = "false";
	a.dataset.aid = doc.reg(run);
	a.dataset.cmref = id;
	return a;
}

/** Creates the XML nodes and DOM spans for a new comment anchor. */
export function newAnchorNodes(doc: DocxDocument, id: string, refStyle: boolean) {
	const x = doc.xml;
	const s = x.createElementNS(W, "w:commentRangeStart"); s.setAttributeNS(W, "w:id", id);
	const e = x.createElementNS(W, "w:commentRangeEnd"); e.setAttributeNS(W, "w:id", id);
	const r = x.createElementNS(W, "w:r");
	if (refStyle) {
		const rPr = x.createElementNS(W, "w:rPr");
		const rs = x.createElementNS(W, "w:rStyle"); rs.setAttributeNS(W, "w:val", "CommentReference");
		rPr.appendChild(rs); r.appendChild(rPr);
	}
	const cr = x.createElementNS(W, "w:commentReference"); cr.setAttributeNS(W, "w:id", id);
	r.appendChild(cr);
	return { start: markerSpan(doc, s, "cms", id), end: markerSpan(doc, e, "cme", id), ref: refSpan(doc, r, id) };
}

const STRUCTURAL = (e: Element) => {
	const h = e as HTMLElement;
	return e.tagName === "P" || e.tagName === "TD" || e.tagName === "TABLE" || h.classList?.contains("docx-body") || h.classList?.contains("docx-cell") || h.dataset?.pid !== undefined || h.dataset?.cid !== undefined;
};

interface Pt { parent: Node; before: Node | null }

/** Turns a range boundary into a position directly inside a paragraph (or wrapper), splitting text and run spans. */
export function boundary(node: Node, offset: number, host: HTMLElement): Pt {
	let pt: Pt;
	if (node.nodeType === 3) {
		const t = node as Text;
		if (offset <= 0) pt = { parent: t.parentNode!, before: t };
		else if (offset >= t.length) pt = { parent: t.parentNode!, before: t.nextSibling };
		else pt = { parent: t.parentNode!, before: t.splitText(offset) };
	} else pt = { parent: node, before: node.childNodes[offset] ?? null };
	// step out of atomic or marker elements
	let a = (pt.parent as Element).closest?.("[data-aid],[data-mid]") ?? null;
	while (a) {
		const up = a.parentElement?.closest("[data-aid],[data-mid]") ?? null;
		if (up && host.contains(up)) a = up; else break;
	}
	if (a && a !== host && host.contains(a)) pt = { parent: a.parentNode!, before: a.nextSibling };
	// split inline elements (run spans, stray formatting) until the parent is structural
	while (pt.parent !== host && pt.parent.nodeType === 1 && !STRUCTURAL(pt.parent as Element)) {
		const e = pt.parent as HTMLElement;
		const up = e.parentNode!;
		if (pt.before === null) pt = { parent: up, before: e.nextSibling };
		else if (pt.before === e.firstChild) pt = { parent: up, before: e };
		else {
			const e2 = e.cloneNode(false) as HTMLElement;
			for (let k: Node | null = pt.before; k; ) { const n: Node | null = k.nextSibling; e2.appendChild(k); k = n; }
			up.insertBefore(e2, e.nextSibling);
			pt = { parent: up, before: e2 };
		}
	}
	return pt;
}

/** Moves a block level position into the adjacent paragraph: start goes to the next one, end to the previous one. */
function intoParagraph(pt: Pt, isStart: boolean): Pt {
	const pe = pt.parent as HTMLElement;
	if (pe.nodeType !== 1 || !(pe.classList.contains("docx-body") || pe.classList.contains("docx-cell") || pe.tagName === "TD")) return pt;
	if (isStart) {
		for (let n = pt.before; n; n = n.nextSibling) if (n.nodeType === 1 && (n as Element).tagName === "P") return { parent: n, before: n.firstChild };
	} else {
		const prev = pt.before ? pt.before.previousSibling : pe.lastChild;
		for (let n = prev; n; n = n.previousSibling) if (n.nodeType === 1 && (n as Element).tagName === "P") return { parent: n, before: null };
	}
	return pt;
}

/** Keeps a trailing placeholder br last so the markers do not turn it into a real line break. */
function beforeTrailingBr(pt: Pt): Pt {
	if (pt.before !== null) return pt;
	const last = pt.parent.lastChild as HTMLElement | null;
	if (last && last.nodeType === 1 && last.tagName === "BR") return { parent: pt.parent, before: last };
	return pt;
}

/** Inserts the start marker, end marker and reference run around a range. */
export function insertAnchor(host: HTMLElement, range: Range, spans: { start: HTMLElement; end: HTMLElement; ref: HTMLElement }): void {
	const sc = range.startContainer, so = range.startOffset;
	let ept = beforeTrailingBr(intoParagraph(boundary(range.endContainer, range.endOffset, host), false));
	ept.parent.insertBefore(spans.end, ept.before);
	spans.end.after(spans.ref);
	let spt = intoParagraph(boundary(sc, so, host), true);
	if (spt.parent === ept.parent && spt.before === ept.before) spt = { parent: spt.parent, before: spans.end };
	spt = beforeTrailingBr(spt);
	spt.parent.insertBefore(spans.start, spt.before);
	// start must precede end
	if (spans.start.compareDocumentPosition(spans.end) & Node.DOCUMENT_POSITION_PRECEDING) {
		spans.end.before(spans.start);
	}
}

export function q(root: ParentNode, kind: "cms" | "cme" | "cmref", id: string): HTMLElement | null {
	return root.querySelector<HTMLElement>(`[data-${kind}="${CSS_ESC(id)}"]`);
}
const CSS_ESC = (s: string) => s.replace(/["\\]/g, "\\$&");

/** The highlighted range of a comment, or null when it has no anchor in the page. */
export function commentRange(root: HTMLElement, id: string): Range | null {
	const s = q(root, "cms", id), e = q(root, "cme", id), ref = q(root, "cmref", id);
	const d = root.ownerDocument;
	const r = d.createRange();
	if (s && e) {
		r.setStartAfter(s); r.setEndBefore(e);
		if (r.collapsed && s.compareDocumentPosition(e) & Node.DOCUMENT_POSITION_PRECEDING) { r.setStartAfter(e); r.setEndBefore(s); }
		return r;
	}
	const one = s ?? e ?? ref;
	if (!one) return null;
	r.setStartBefore(one); r.collapse(true);
	return r;
}

/** Removes the DOM anchors of the given comment ids. */
export function removeAnchors(root: HTMLElement, ids: string[]): void {
	for (const id of ids) for (const k of ["cms", "cme", "cmref"] as const) root.querySelectorAll(`[data-${k}="${CSS_ESC(id)}"]`).forEach((e) => e.remove());
}
