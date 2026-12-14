/*
 * Tracked changes, DOM side: tracked insertion and deletion expressed purely as DOM changes
 * (revision wrappers, paragraph mark attributes), so the editor's undo snapshots and the
 * engine's reconcile handle them like any other edit.
 */
import { DocxDocument, W, runOverrides } from "../../engine";
import { DEL_KINDS, INS_KINDS, KEY_MARK, KEY_RCHANGE, mine, nextId, parseRev, revJson, tooltip } from "./config";
import { baseRPrChange } from "./xml";

export type Pos = [Node, number];

export const elOf = (n: Node | null): HTMLElement | null => (!n ? null : n.nodeType === 1 ? (n as HTMLElement) : n.parentElement);
export const hostOf = (n: Node): HTMLElement | null => elOf(n)?.closest<HTMLElement>('[contenteditable="true"]') ?? elOf(n)?.closest<HTMLElement>(".docx-body") ?? null;
export const paraOf = (n: Node): HTMLElement | null => elOf(n)?.closest<HTMLElement>("p") ?? null;
export const wrapOf = (n: Node | null): HTMLElement | null => elOf(n)?.closest<HTMLElement>("span[data-tc]") ?? null;
export const runOf = (n: Node | null): HTMLElement | null => elOf(n)?.closest<HTMLElement>("span[data-rid]") ?? null;
export const isMineIns = (w: HTMLElement | null) => !!w && w.dataset.tc === "ins" && w.dataset.tcm === "1";
export const isDelWrap = (w: HTMLElement | null) => !!w && DEL_KINDS.has(w.dataset.tc ?? "");
export const inDel = (n: Node | null): HTMLElement | null => {
	for (let w = wrapOf(n); w; w = wrapOf(w.parentNode)) if (isDelWrap(w)) return w;
	return null;
};
export const inMineIns = (n: Node | null): HTMLElement | null => {
	const w = wrapOf(n);
	return isMineIns(w) ? w : null;
};
export const indexOf = (n: Node) => Array.prototype.indexOf.call(n.parentNode!.childNodes, n) as number;

export function markOf(p: HTMLElement): ReturnType<typeof parseRev> {
	return parseRev(p.dataset[KEY_MARK]);
}

// ------------------------------------------------------------------ offsets
//
// A position model that survives DOM restructuring: text characters count one unit each,
// inline atomic elements and real line breaks one unit, and every paragraph end one unit.
// Markers, filler and placeholder breaks count nothing.

type Leaf = { n: Node; len: number; kind: "text" | "atom" | "pend" };

export function* leaves(doc: DocxDocument, root: Node): Generator<Leaf> {
	for (let c = root.firstChild; c; c = c.nextSibling) {
		if (c.nodeType === 3) { if ((c as Text).length) yield { n: c, len: (c as Text).length, kind: "text" }; continue; }
		if (c.nodeType !== 1) continue;
		const e = c as HTMLElement;
		const d = e.dataset;
		if (d.mid !== undefined || d.outside !== undefined) continue;
		if (e.tagName === "BR") {
			if (d.filler !== undefined) continue;
			const p = e.closest<HTMLElement>("p");
			if (doc.isPlaceholderBr(e, p)) continue;
			yield { n: e, len: 1, kind: "atom" };
			continue;
		}
		if (d.aid !== undefined) { yield { n: e, len: 1, kind: "atom" }; continue; }
		if (e.tagName === "TABLE" || e.classList.contains("docx-header") || e.classList.contains("docx-footer")) continue;
		yield* leaves(doc, e);
		if (e.tagName === "P") yield { n: e, len: 1, kind: "pend" };
	}
}

export function offsetOf(doc: DocxDocument, root: Node, node: Node, off: number): number {
	const r = root.ownerDocument!.createRange();
	r.setStart(node, off);
	let c = 0;
	for (const l of leaves(doc, root)) {
		if (l.kind === "text") {
			if (l.n === node) return c + off;
			if (r.comparePoint(l.n, l.len) <= 0) c += l.len; else return c;
		} else if (l.kind === "atom") {
			if (r.comparePoint(l.n.parentNode!, indexOf(l.n) + 1) <= 0) c += 1; else return c;
		} else {
			// a point exactly at the end of the paragraph's content is before its mark
			const p = l.n as HTMLElement;
			if (r.comparePoint(p, p.childNodes.length) < 0) c += 1; else return c;
		}
	}
	return c;
}

export function totalUnits(doc: DocxDocument, root: Node): number {
	let c = 0;
	for (const l of leaves(doc, root)) c += l.len;
	return c;
}

/** Position at a unit offset. Where several positions share it, 'before' takes the earliest. */
export function posAt(doc: DocxDocument, root: Node, target: number, prefer: "before" | "after"): Pos {
	let c = 0;
	let cand: Pos | null = null;
	let candP: Node | null = null;
	let lastPend = -1;
	for (const l of leaves(doc, root)) {
		if (c > target) break;
		if (l.kind === "pend") lastPend = c;
		if (l.kind === "text") {
			if (c <= target && target <= c + l.len) {
				cand = [l.n, target - c]; candP = elOf(l.n)?.closest("p") ?? null;
				if (prefer === "before") return cand;
			}
		} else if (l.kind === "atom") {
			const pi: Pos = [l.n.parentNode!, indexOf(l.n)];
			const lp = elOf(l.n)?.closest("p") ?? null;
			if (target === c) {
				if (prefer === "before") return pi;
				cand = pi; candP = lp;
			}
			if (target === c + 1) { cand = [pi[0], pi[1] + 1]; candP = lp; if (prefer === "before") return cand; }
		} else if (target === c && (!cand || candP !== l.n)) {
			cand = [l.n, 0];
			if (prefer === "before") return cand;
		}
		c += l.len;
	}
	// past the last paragraph mark (a range that ended after the last paragraph of a cell or the
	// body): the end of that paragraph, never the container itself (text typed there is stray)
	if (!cand && lastPend >= 0 && target > lastPend) return posAt(doc, root, lastPend, prefer);
	return cand ?? [root, root.childNodes.length];
}

// ------------------------------------------------------------------ splitting

/**
 * Splits the element chain from the point up to and including `upTo`, returning the point
 * between the two halves in upTo's parent. No empty halves are created.
 */
export function splitAt(node: Node, off: number, upTo: Element): Pos {
	let parent: Node, idx: number;
	if (node.nodeType === 3) {
		const t = node as Text;
		parent = t.parentNode!;
		if (off <= 0) idx = indexOf(t);
		else if (off >= t.length) idx = indexOf(t) + 1;
		else { t.splitText(off); idx = indexOf(t) + 1; }
	} else { parent = node; idx = off; }
	const stop = upTo.parentNode!;
	while (parent !== stop) {
		const el = parent as Element;
		const up = el.parentNode!;
		const at = indexOf(el);
		const before = Array.from(el.childNodes).slice(0, idx).some((n) => n.nodeType !== 3 || (n as Text).length);
		const after = Array.from(el.childNodes).slice(idx).some((n) => n.nodeType !== 3 || (n as Text).length);
		if (!before) { parent = up; idx = at; continue; }
		if (!after) { parent = up; idx = at + 1; continue; }
		const clone = el.cloneNode(false) as Element;
		while (el.childNodes.length > idx) clone.appendChild(el.childNodes[idx]);
		up.insertBefore(clone, el.nextSibling);
		parent = up; idx = at + 1;
	}
	return [parent, idx];
}

function insertAtPos(pos: Pos, n: Node) {
	const [node, off] = pos;
	if (node.nodeType === 3) {
		const t = node as Text;
		if (off <= 0) t.parentNode!.insertBefore(n, t);
		else if (off >= t.length) t.parentNode!.insertBefore(n, t.nextSibling);
		else { const rest = t.splitText(off); t.parentNode!.insertBefore(n, rest); }
	} else node.insertBefore(n, node.childNodes[off] ?? null);
}

function deepEnd(el: Node): Pos {
	if (el.nodeType === 3) return [el, (el as Text).length];
	let n: Node = el;
	while (n.lastChild && n.lastChild.nodeType === 1 && (n.lastChild as HTMLElement).tagName !== "BR" && (n.lastChild as HTMLElement).dataset.aid === undefined) n = n.lastChild;
	const last = n.lastChild;
	if (last && last.nodeType === 3) return [last, (last as Text).length];
	return [n, n.childNodes.length];
}

function hasContent(n: Node): boolean {
	for (let c = n.firstChild; c; c = c.nextSibling) {
		if (c.nodeType === 3) { if ((c as Text).length) return true; continue; }
		if (c.nodeType === 1) {
			const e = c as HTMLElement;
			if (e.tagName === "BR" || e.dataset.aid !== undefined || e.dataset.mid !== undefined) return true;
			if (hasContent(e)) return true;
		}
	}
	return false;
}

/** Removes now empty inline ancestors (runs, wrappers) of a removed node, up to the paragraph. */
function pruneEmpty(start: Node | null) {
	let e = elOf(start);
	while (e && e.tagName !== "P" && !e.classList.contains("docx-body") && !e.classList.contains("docx-cell") && (e.tagName === "SPAN" || e.tagName === "A" || e.tagName === "B" || e.tagName === "I" || e.tagName === "U") && !hasContent(e)) {
		const up = e.parentElement;
		e.remove();
		e = up;
	}
}

// ------------------------------------------------------------------ operations

export class TrackOps {
	constructor(public doc: DocxDocument) {}

	newWrapper(kind: string): HTMLElement {
		const doc = this.doc;
		const info = mine(kind);
		const x = doc.xml.createElementNS(W, "w:" + kind);
		x.setAttributeNS(W, "w:id", nextId(doc));
		x.setAttributeNS(W, "w:author", info.a);
		x.setAttributeNS(W, "w:date", info.d);
		const span = doc.h("span", "docx-tc docx-tc-" + kind);
		span.dataset.cid = doc.reg(x);
		span.dataset.tc = kind;
		span.dataset.tcm = "1";
		span.title = tooltip(kind, info.a, info.d);
		return span;
	}

	/**
	 * A new run span formatted like tpl. New text (an insertion) carries no formatting change of
	 * its own; a copy of existing text (`copy`, e.g. text put back as a deletion) keeps tpl's
	 * tracked formatting marker, so rejecting that change still restores the old look.
	 */
	runLike(tpl: HTMLElement | null, copy = false): HTMLElement {
		const s = this.doc.h("span");
		s.dataset.rid = tpl?.dataset.rid ?? "";
		if (tpl) for (const o of runOverrides) {
			if (o.key === KEY_RCHANGE && !copy) continue;
			const v = tpl.dataset[o.key];
			if (v !== undefined) s.dataset[o.key] = v;
		}
		if (tpl && !copy && baseRPrChange(this.doc, tpl)) s.dataset[KEY_RCHANGE] = "";
		if (copy && tpl?.title && tpl.dataset[KEY_RCHANGE]) s.title = tpl.title;
		return s;
	}

	/** The nearest run in the paragraph before the point, else after it. */
	neighborRun(p: HTMLElement | null, node: Node, off: number): HTMLElement | null {
		if (!p) return null;
		const r = p.ownerDocument.createRange();
		r.setStart(node, off);
		let before: HTMLElement | null = null, after: HTMLElement | null = null;
		p.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => {
			if (s.closest("[data-aid]")) return;
			if (r.comparePoint(s, 0) < 0) before = s; else if (!after) after = s;
		});
		return before ?? after;
	}

	/** If the point touches text inserted in this session, a point inside that insertion. */
	mineInsPoint(node: Node, off: number, p: HTMLElement | null): Pos | null {
		const w = inMineIns(node);
		if (w) {
			if (node.nodeType === 3 || runOf(node)) return [node, off];
			// between the runs of the wrapper
			const host = node as Element;
			const prev = host.childNodes[off - 1], next = host.childNodes[off];
			// never inside an atomic element (a comment reference, a field): it is saved verbatim
			const atomic = (n: Node | undefined) => !!n && n.nodeType === 1 && ((n as HTMLElement).dataset.aid !== undefined || (n as HTMLElement).dataset.mid !== undefined);
			if (prev && !atomic(prev)) return deepEnd(prev);
			if (next && !atomic(next)) return [next, 0];
			if (prev || next) return null; // only atomic neighbours: a new insertion run beside them
			return [node, off];
		}
		if (!p) return null;
		const x = offsetOf(this.doc, p, node, off);
		for (const pref of ["before", "after"] as const) {
			const q = posAt(this.doc, p, x, pref);
			if (inMineIns(q[0]) && (q[0].nodeType === 3 || runOf(q[0]))) return q;
		}
		return null;
	}

	/** Inserts text (or a line break when text is null) as a tracked insertion; returns the caret. */
	insertAt(node: Node, off: number, text: string | null): Pos {
		const p = paraOf(node);
		const wasEmpty = !!p && !p.textContent && !p.querySelector("[data-aid]");
		const oldBrs = wasEmpty ? Array.from(p!.querySelectorAll("br")) : [];
		let at = this.mineInsPoint(node, off, p);
		if (!at) {
			// step out of revision wrappers so insertions never nest
			let w = wrapOf(node);
			while (w) { [node, off] = splitAt(node, off, w); w = wrapOf(node); }
			const run = runOf(node);
			const tpl = run ?? this.neighborRun(p, node, off);
			if (run) [node, off] = splitAt(node, off, run);
			const wrap = this.newWrapper("ins");
			const rs = this.runLike(tpl);
			wrap.appendChild(rs);
			insertAtPos([node, off], wrap);
			this.doc.restyleSpan(rs);
			at = [rs, 0];
		}
		const caret = this.put(at, text);
		for (const b of oldBrs) if (b.isConnected) b.remove();
		return caret;
	}

	put(at: Pos, text: string | null): Pos {
		const [node, off] = at;
		const d = this.doc.hdoc;
		if (text !== null) {
			if (node.nodeType === 3) { (node as Text).insertData(off, text); return [node, off + text.length]; }
			const prev = node.childNodes[off - 1];
			if (prev && prev.nodeType === 3) { (prev as Text).appendData(text); return [prev, (prev as Text).length]; }
			const t = d.createTextNode(text);
			node.insertBefore(t, node.childNodes[off] ?? null);
			return [t, text.length];
		}
		const br = d.createElement("br");
		insertAtPos(at, br);
		const p = br.closest<HTMLElement>("p");
		if (this.doc.isPlaceholderBr(br, p)) {
			// a trailing break needs a placeholder after it to be visible; mark it as the engine's
			// filler so it is never mistaken for a second real line break
			const ph = d.createElement("br");
			ph.dataset.filler = "";
			br.parentNode!.insertBefore(ph, br.nextSibling);
		}
		return [br.parentNode!, indexOf(br) + 1];
	}

	/** Puts a node into its own run span (splitting the run around it) and returns the element to wrap. */
	isolate(n: Node): HTMLElement {
		const run = runOf(n.parentNode);
		if (!run) {
			if (n.nodeType === 3) return this.doc.isolate(n as Text);
			const e = n as HTMLElement;
			if (e.dataset.aid !== undefined) return e;
			const s = this.doc.h("span"); s.dataset.rid = "";
			e.parentNode!.insertBefore(s, e); s.appendChild(e);
			return s;
		}
		const [pa, ia] = splitAt(n.parentNode!, indexOf(n), run);
		const r2 = pa.childNodes[ia] as HTMLElement;
		splitAt(n.parentNode!, indexOf(n) + 1, r2);
		return r2;
	}

	mergeNeighbors(w: HTMLElement): HTMLElement {
		const same = (x: Node | null): x is HTMLElement => !!x && x.nodeType === 1 && (x as HTMLElement).dataset.tc === w.dataset.tc && (x as HTMLElement).dataset.tcm === "1";
		const skip = (x: Node | null, dir: "previousSibling" | "nextSibling") => { while (x && x.nodeType === 3 && !(x as Text).length) x = x[dir]; return x; };
		const prev = skip(w.previousSibling, "previousSibling");
		if (same(prev)) { while (w.firstChild) prev.appendChild(w.firstChild); w.remove(); w = prev; }
		const next = skip(w.nextSibling, "nextSibling");
		if (same(next)) { while (next.firstChild) w.appendChild(next.firstChild); next.remove(); }
		return w;
	}

	setMark(p: HTMLElement, v: string | null) {
		if (v) { p.dataset[KEY_MARK] = v; return; }
		const x = p.dataset.pid ? this.doc.nodes.get(p.dataset.pid) : undefined;
		const rPr = x ? x.getElementsByTagNameNS(W, "pPr")[0] : undefined;
		const hasXmlMark = !!rPr && Array.from(rPr.getElementsByTagNameNS(W, "rPr")).some((r) => Array.from(r.children).some((k) => ["ins", "del", "moveFrom", "moveTo"].includes(k.localName)));
		if (hasXmlMark) p.dataset[KEY_MARK] = ""; else delete p.dataset[KEY_MARK];
	}

	nextPara(p: HTMLElement): HTMLElement | null {
		let n = p.nextElementSibling as HTMLElement | null;
		while (n && n.dataset.mid !== undefined) n = n.nextElementSibling as HTMLElement | null;
		return n && n.tagName === "P" && n.dataset.aid === undefined ? n : null;
	}

	/** Joins the next paragraph into p (p's mark is gone; the next paragraph's mark survives). */
	mergeWithNext(p: HTMLElement): boolean {
		const next = this.nextPara(p);
		if (!next) { this.setMark(p, null); return false; }
		for (const br of Array.from(p.querySelectorAll<HTMLElement>("br"))) if (this.doc.isPlaceholderBr(br, p)) br.remove();
		if (hasContent(next)) for (const br of Array.from(p.querySelectorAll<HTMLElement>("br"))) if (br.dataset.filler !== undefined) br.remove();
		while (next.firstChild) p.appendChild(next.firstChild);
		const nm = next.dataset[KEY_MARK];
		next.remove();
		this.setMark(p, nm || null);
		for (const br of Array.from(p.querySelectorAll<HTMLElement>("br"))) if (br.dataset.filler !== undefined && hasContent(p) && p.lastChild !== br) br.remove();
		// the moved runs now sit in p's paragraph style: show them as they will be saved
		this.doc.refreshParagraph(p);
		this.doc.ensureFiller(p);
		return true;
	}

	/**
	 * Marks the range as deleted: live text and atoms are wrapped in a deletion, text inserted
	 * in this session is removed outright, crossed paragraph marks are marked deleted (or joined
	 * when they were inserted in this session). Returns the caret position for `mode`.
	 */
	deleteRange(range: Range | StaticRange, mode: "start" | "end"): Pos | null {
		const doc = this.doc;
		const host = hostOf(range.startContainer);
		if (!host || hostOf(range.endContainer) !== host) return null;
		let sc = range.startContainer, so = range.startOffset, ec = range.endContainer, eo = range.endOffset;
		const anchor = mode === "start" ? offsetOf(doc, host, sc, so) : totalUnits(doc, host) - offsetOf(doc, host, ec, eo);
		if (sc === ec && so === eo) return posAt(doc, host, mode === "start" ? anchor : totalUnits(doc, host) - anchor, mode === "start" ? "before" : "after");
		if (ec.nodeType === 3 && eo > 0 && eo < (ec as Text).length) (ec as Text).splitText(eo);
		if (sc.nodeType === 3 && so > 0 && so < (sc as Text).length) {
			const n = (sc as Text).splitText(so);
			if (ec === sc) { ec = n; eo -= so; }
			sc = n; so = 0;
		}
		const r = host.ownerDocument.createRange();
		r.setStart(sc, so); r.setEnd(ec, eo);
		const inside = (parent: Node, a: number, b: number) => r.comparePoint(parent, a) === 0 && r.comparePoint(parent, b) === 0;
		const items: Node[] = [];
		const paras: HTMLElement[] = [];
		for (const l of leaves(doc, host)) {
			if (l.kind === "text") { if (inside(l.n, 0, l.len)) items.push(l.n); }
			else if (l.kind === "atom") { const i = indexOf(l.n); if (inside(l.n.parentNode!, i, i + 1)) items.push(l.n); }
			else {
				const p = l.n as HTMLElement;
				if (p.contains(r.endContainer)) continue;
				if (r.comparePoint(p, p.childNodes.length) === 0 && !(r.endContainer === p && r.endOffset === p.childNodes.length) && this.nextPara(p)) paras.push(p);
			}
		}
		const touched = new Set<HTMLElement>();
		const toWrap: Node[] = [];
		for (const n of items) {
			if (inDel(n)) continue;
			const p = paraOf(n);
			if (inMineIns(n)) { const up = n.parentNode; n.parentNode!.removeChild(n); pruneEmpty(up); if (p) touched.add(p); continue; }
			if (elOf(n)?.closest("[data-aid]") && (n as HTMLElement).dataset?.aid === undefined) continue;
			toWrap.push(n);
		}
		for (const n of toWrap) {
			if (!n.isConnected) continue;
			const target = this.isolate(n);
			const w = this.newWrapper("del");
			target.parentNode!.insertBefore(w, target);
			w.appendChild(target);
			this.mergeNeighbors(w);
		}
		for (const p of paras.reverse()) {
			const m = markOf(p);
			if (m && m.m && INS_KINDS.has(m.k)) { this.mergeWithNext(p); touched.add(p); }
			else if (m && DEL_KINDS.has(m.k)) continue;
			else this.setMark(p, revJson(mine("del")));
		}
		for (const p of touched) if (p.isConnected) doc.ensureFiller(p);
		return posAt(doc, host, mode === "start" ? anchor : totalUnits(doc, host) - anchor, mode === "start" ? "before" : "after");
	}

	/**
	 * Marks content that was inserted without us (IME composition, paste, programmatic edits)
	 * as a tracked insertion: text and atoms in [from, to) of root, and the paragraph marks
	 * that fall inside it.
	 */
	wrapInserted(root: HTMLElement, from: number, to: number) {
		const doc = this.doc;
		if (to <= from) return;
		const marks: HTMLElement[] = [];
		let c = 0;
		for (const l of leaves(doc, root)) {
			if (l.kind === "pend" && c >= from && c < to) marks.push(l.n as HTMLElement);
			c += l.len;
			if (c > to) break;
		}
		const [sc, so] = posAt(doc, root, from, "after");
		let [ec, eo] = posAt(doc, root, to, "before");
		if (ec.nodeType === 3 && eo > 0 && eo < (ec as Text).length) (ec as Text).splitText(eo);
		let s0 = sc, o0 = so;
		if (sc.nodeType === 3 && so > 0 && so < (sc as Text).length) {
			s0 = (sc as Text).splitText(so); o0 = 0;
			if (ec === sc) { ec = s0; eo -= so; }
		}
		const r = root.ownerDocument.createRange();
		r.setStart(s0, o0); r.setEnd(ec, eo);
		const items: Node[] = [];
		for (const l of leaves(doc, root)) {
			if (l.kind === "text") { if (r.comparePoint(l.n, 0) === 0 && r.comparePoint(l.n, l.len) === 0) items.push(l.n); }
			else if (l.kind === "atom") { const i = indexOf(l.n); if (r.comparePoint(l.n.parentNode!, i) === 0 && r.comparePoint(l.n.parentNode!, i + 1) === 0) items.push(l.n); }
		}
		for (const n of items) {
			if (!n.isConnected || inMineIns(n)) continue;
			const target = this.isolate(n);
			for (let w = wrapOf(target); w; w = wrapOf(target)) {
				const [pa, ia] = splitAt(target.parentNode!, indexOf(target), w);
				const w2 = pa.childNodes[ia] as HTMLElement;
				splitAt(target.parentNode!, indexOf(target) + 1, w2);
				while (w2.firstChild) w2.parentNode!.insertBefore(w2.firstChild, w2);
				w2.remove();
			}
			const w = this.newWrapper("ins");
			target.parentNode!.insertBefore(w, target);
			w.appendChild(target);
			this.mergeNeighbors(w);
		}
		for (const p of marks) { const m = markOf(p); if (!(m && m.m && INS_KINDS.has(m.k))) this.setMark(p, revJson(mine("ins"))); }
	}

	/**
	 * Puts text back as a tracked deletion at a unit offset of root (text removed by a programmatic
	 * edit). `tpls[i]` is the run a text part came from (else tpl): each copy keeps its own run's
	 * formatting and tracked formatting marker.
	 */
	insertDeleted(root: HTMLElement, at: number, parts: (string | HTMLElement)[], tpl: HTMLElement | null, tpls?: (HTMLElement | null)[]) {
		if (!parts.length) return;
		let [node, off] = posAt(this.doc, root, at, "before");
		for (let w = wrapOf(node); w; w = wrapOf(node)) [node, off] = splitAt(node, off, w);
		const run = runOf(node);
		if (run) [node, off] = splitAt(node, off, run);
		const w = this.newWrapper("del");
		const t0 = tpl ?? run ?? this.neighborRun(paraOf(node), node, off);
		const spans: HTMLElement[] = [];
		for (const [i, part] of parts.entries()) {
			if (typeof part !== "string") { w.appendChild(part); continue; }
			const rs = this.runLike(tpls?.[i] ?? t0, true);
			rs.appendChild(this.doc.hdoc.createTextNode(part));
			w.appendChild(rs);
			spans.push(rs);
		}
		insertAtPos([node, off], w);
		for (const rs of spans) this.doc.restyleSpan(rs);
		this.mergeNeighbors(w);
	}
}
