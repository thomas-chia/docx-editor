/*
 * Exact, serialization proof selection positions for undo snapshots.
 *
 * Undo restores the body with innerHTML, which rebuilds every node: live Range objects die
 * and adjacent text nodes merge (or empty ones vanish). A boundary point is therefore stored
 * as the path of element child indices from the body to its nearest element, the number of
 * element children of that element before the point, and the text offset within the run of
 * text nodes that follows them. Element structure survives the innerHTML round trip, so the
 * point resolves exactly, also in table cells and next to atomic (contenteditable=false)
 * elements such as images, where a plain character offset cannot tell "before" from "after".
 */

export interface Point { path: number[]; ei: number; t: number }
export interface SelState { anchor: Point; focus: Point }

export function encodePoint(root: Node, node: Node, offset: number): Point | null {
	let el: Element | null;
	let stop: number; // child index in el.childNodes where the point sits (text nodes: their own index)
	let t = 0;
	if (node.nodeType === 1) { el = node as Element; stop = offset; }
	else {
		el = node.parentElement;
		if (!el) return null;
		stop = Array.prototype.indexOf.call(el.childNodes, node);
		t = node.nodeType === 3 ? offset : 0;
	}
	if (!el || (el !== root && !root.contains(el))) return null;
	const kids = el.childNodes;
	let ei = 0;
	for (let i = 0; i < stop && i < kids.length; i++) if (kids[i].nodeType === 1) ei++;
	for (let i = Math.min(stop, kids.length) - 1; i >= 0 && kids[i].nodeType !== 1; i--) if (kids[i].nodeType === 3) t += (kids[i] as Text).length;
	const path: number[] = [];
	for (let e: Element = el; e !== root; e = e.parentElement!) {
		const p = e.parentElement;
		if (!p) return null;
		path.unshift(Array.prototype.indexOf.call(p.children, e));
	}
	return { path, ei, t };
}

export function decodePoint(root: Element, p: Point): { node: Node; offset: number } | null {
	let el: Element = root;
	for (const i of p.path) {
		const next = el.children[i];
		if (!next) return null;
		el = next;
	}
	const kids = el.childNodes;
	let idx = 0, seen = 0;
	while (idx < kids.length && seen < p.ei) { if (kids[idx].nodeType === 1) seen++; idx++; }
	if (seen < p.ei) return null;
	let left = p.t;
	while (idx < kids.length && kids[idx].nodeType !== 1) {
		const n = kids[idx];
		if (n.nodeType === 3) {
			const len = (n as Text).length;
			if (len > 0 && left <= len) return { node: n, offset: left };
			left -= len;
		}
		idx++;
	}
	if (left > 0) return null;
	return { node: el, offset: idx };
}

export function takeSelection(root: Element, sel: Selection | null): SelState | null {
	if (!sel || !sel.rangeCount || !sel.anchorNode || !sel.focusNode) return null;
	const anchor = encodePoint(root, sel.anchorNode, sel.anchorOffset);
	const focus = encodePoint(root, sel.focusNode, sel.focusOffset);
	return anchor && focus ? { anchor, focus } : null;
}

/** Puts the selection back, focusing the editing host (body or table cell) that holds it. */
export function restoreSelection(root: HTMLElement, s: SelState): boolean {
	const a = decodePoint(root, s.anchor), f = decodePoint(root, s.focus);
	if (!a || !f) return false;
	const startEl = (a.node.nodeType === 1 ? a.node as Element : a.node.parentElement);
	const host = startEl?.closest<HTMLElement>("[contenteditable=true]") ?? root;
	host.focus({ preventScroll: true });
	const sel = root.ownerDocument.getSelection();
	if (!sel) return false;
	sel.setBaseAndExtent(a.node, a.offset, f.node, f.offset);
	return true;
}
