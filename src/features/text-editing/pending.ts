/*
 * Pending formatting at a collapsed caret (Word style): Mod+B / I / U / Shift+X, the
 * toolbar buttons and clear formatting with no selection put an empty "pending" run at
 * the caret: a clone of the run under the caret with the override changed, holding one
 * U+200B so Chromium keeps the caret inside it. The first typed character replaces the
 * U+200B (one undo step back to before the pending run). Moving the caret away removes
 * the pending run and merges the split run back, so the paragraph HTML is restored
 * exactly. Saving while a pending run exists removes it before reconcile and puts it back
 * afterwards, so no U+200B or empty run reaches the XML.
 */
import { extensions, DocxDocument } from "../../engine";
import type { DocxEditor, Snapshot } from "../../editor";
import { ZWSP, runAtCaret, clearOverrides } from "./common";

const MARK = "pendfmt";

interface Pending { span: HTMLElement; left: HTMLElement | null; right: HTMLElement | null; snap: Snapshot }
const live = new WeakMap<HTMLElement, Pending>(); // body -> pending
const editors = new WeakMap<HTMLElement, DocxEditor>();

function textNodeOf(span: HTMLElement): Text {
	let t = span.firstChild as Text | null;
	if (!t || t.nodeType !== 3) { t = span.ownerDocument.createTextNode(ZWSP); span.insertBefore(t, span.firstChild); }
	return t;
}

function caretInto(ed: DocxEditor, t: Text, off: number) {
	const r = ed.root.ownerDocument.createRange();
	r.setStart(t, off); r.collapse(true);
	ed.select(r);
	ed.lastRange = r.cloneRange();
}

/** Splits `span` at a caret inside one of its direct text children; returns the right part. */
function splitAt(span: HTMLElement, node: Node, off: number): { left: HTMLElement | null; right: HTMLElement | null; before: Node | null } {
	const kids = Array.from(span.childNodes);
	let idx = kids.indexOf(node as ChildNode);
	if (node === span) idx = -1;
	// caret given as (span, k)
	let cut: number;
	if (node === span) cut = off;
	else if (idx < 0) return { left: span, right: null, before: span.nextSibling };
	// an element inside the run (Chromium's white-space:pre span around a typed tab): split around it
	else if (node.nodeType !== 3) cut = off <= 0 ? idx : idx + 1;
	else {
		const t = node as Text;
		if (off <= 0) cut = idx;
		else if (off >= t.length) cut = idx + 1;
		else { t.splitText(off); cut = idx + 1; }
	}
	const all = Array.from(span.childNodes);
	if (cut <= 0) return { left: null, right: null, before: span };
	if (cut >= all.length) return { left: span, right: null, before: span.nextSibling };
	const right = span.cloneNode(false) as HTMLElement;
	for (const n of all.slice(cut)) right.appendChild(n);
	span.parentNode!.insertBefore(right, span.nextSibling);
	return { left: span, right, before: right };
}

/** Removes a pending run that holds nothing typed and merges the split run back. */
export function dropPending(body: HTMLElement): void {
	const p = live.get(body);
	live.delete(body);
	if (p) {
		const sel = body.ownerDocument.getSelection();
		const inside = !!sel && sel.rangeCount > 0 && p.span.contains(sel.anchorNode);
		const c = unsplit(p);
		if (inside && c && c.node.isConnected) {
			const r = body.ownerDocument.createRange();
			r.setStart(c.node, c.off); r.collapse(true);
			sel!.removeAllRanges(); sel!.addRange(r);
		}
	}
	body.querySelectorAll<HTMLElement>("span[data-" + MARK + "]").forEach((s) => settle(s));
}

/** Undoes the split; returns where the caret was, as a position in the merged DOM. */
function unsplit(p: Pending): { node: Node; off: number } | null {
	const { span, left, right } = p;
	if (!span.isConnected) return null;
	if ((span.textContent ?? "").replace(/\u200B/g, "") !== "") { settle(span); return null; }
	const parent = span.parentNode as HTMLElement;
	const prev = span.previousSibling, next = span.nextSibling;
	span.remove();
	if (left && right && left.nextSibling === right && left.isConnected) {
		const lt = left.lastChild;
		const n = left.childNodes.length;
		while (right.firstChild) left.appendChild(right.firstChild);
		right.remove();
		if (lt && lt.nodeType === 3) { const pos = (lt as Text).length; left.normalize(); return { node: lt, off: pos }; }
		left.normalize();
		return { node: left, off: n };
	}
	if (prev && prev.nodeType === 3) { const pos = (prev as Text).length; parent.normalize(); return { node: prev, off: pos }; }
	if (prev && prev.nodeType === 1 && prev.lastChild?.nodeType === 3) return { node: prev.lastChild, off: (prev.lastChild as Text).length };
	if (next && next.nodeType === 1 && next.firstChild?.nodeType === 3) return { node: next.firstChild, off: 0 };
	if (next && next.nodeType === 3) { parent.normalize(); return { node: next, off: 0 }; }
	const idx = prev ? Array.from(parent.childNodes).indexOf(prev as ChildNode) + 1 : 0;
	return { node: parent, off: idx };
}

/** A pending run that got text: strip the U+200B and make it an ordinary run. */
function settle(span: HTMLElement) {
	if ((span.textContent ?? "").replace(/​/g, "") === "") {
		const parent = span.parentNode as Element | null;
		span.remove();
		parent?.normalize?.();
		return;
	}
	const sel = span.ownerDocument.getSelection();
	let caretNode: Node | null = null, caretOff = 0;
	if (sel && sel.rangeCount && sel.isCollapsed && span.contains(sel.anchorNode)) { caretNode = sel.anchorNode; caretOff = sel.anchorOffset; }
	span.childNodes.forEach((c) => {
		if (c.nodeType !== 3) return;
		const t = c as Text;
		const v = t.data;
		if (!v.includes(ZWSP)) return;
		if (c === caretNode) caretOff -= (v.slice(0, caretOff).match(/​/g) ?? []).length;
		t.data = v.replace(/​/g, "");
	});
	delete span.dataset[MARK];
	if (caretNode && caretNode.isConnected && caretNode.nodeType === 3) {
		const r = span.ownerDocument.createRange();
		r.setStart(caretNode, Math.max(0, Math.min(caretOff, (caretNode as Text).length)));
		r.collapse(true);
		sel!.removeAllRanges(); sel!.addRange(r);
	}
}

/**
 * Creates or updates the pending run at the caret. `change` edits the overrides of the
 * pending span (which starts as a clone of the run at the caret).
 */
export function setPending(ed: DocxEditor, change: (span: HTMLElement) => void): boolean {
	const body = ed.body;
	const r = ed.currentRange();
	if (!r || !r.collapsed || !body.contains(r.startContainer)) return false;
	const startEl = r.startContainer.nodeType === 1 ? (r.startContainer as HTMLElement) : r.startContainer.parentElement;
	if (!startEl || startEl.closest("[data-aid],[data-mid]")) return false;
	const para = startEl.closest<HTMLElement>("p");
	if (!para || !body.contains(para)) return false;
	const cur = live.get(body);
	if (cur && cur.span.isConnected && cur.span.contains(r.startContainer)) {
		change(cur.span);
		ed.doc.restyleSpan(cur.span);
		caretInto(ed, textNodeOf(cur.span), 1);
		ed.updateToolbarState();
		return true;
	}
	if (cur) dropPending(body);
	const r2 = ed.currentRange();
	if (!r2) return false;
	const snap = ed.snapshot();
	const ctx = runAtCaret(r2);
	const d = body.ownerDocument;
	const span = ctx ? (ctx.cloneNode(false) as HTMLElement) : d.createElement("span");
	if (!ctx) span.dataset.rid = "";
	span.removeAttribute("style");
	span.dataset[MARK] = "1";
	span.appendChild(d.createTextNode(ZWSP));
	change(span);
	let left: HTMLElement | null = null, right: HTMLElement | null = null;
	const inCtx = ctx && ctx.contains(r2.startContainer);
	if (ctx && inCtx) {
		const s = splitAt(ctx, r2.startContainer, r2.startOffset);
		left = s.left; right = s.right;
		ctx.parentNode!.insertBefore(span, s.before ?? null);
		if (!s.left) { /* caret at start of ctx: span goes before it */ }
	} else {
		const ins = r2.cloneRange();
		ins.insertNode(span);
	}
	ed.doc.restyleSpan(span);
	live.set(body, { span, left, right, snap });
	caretInto(ed, span.firstChild as Text, 1);
	ed.updateToolbarState();
	return true;
}

export function pendingOf(ed: DocxEditor): HTMLElement | null {
	const p = live.get(ed.body);
	return p && p.span.isConnected ? p.span : null;
}

/** Pushes the snapshot taken before the pending run, so undo skips the pending state. */
function commitUndo(ed: DocxEditor, p: Pending) {
	ed.undoStack.push(p.snap);
	if (ed.undoStack.length > 150) ed.undoStack.shift();
	ed.redoStack = [];
	ed.lastRecord = Date.now();
	ed.lastType = "type";
}

export function attachPending(ed: DocxEditor): () => void {
	const body = ed.body;
	editors.set(body, ed);
	const caretInside = (span: HTMLElement) => {
		const sel = body.ownerDocument.getSelection();
		return !!sel && sel.rangeCount > 0 && sel.isCollapsed && span.contains(sel.anchorNode);
	};
	ed.beforeInputHandlers.unshift((e) => {
		const p = live.get(body);
		if (!p) return false;
		if (!p.span.isConnected) { live.delete(body); return false; }
		if (!caretInside(p.span)) { dropPending(body); return false; }
		const t = e.inputType;
		if (t === "insertText" && e.data) {
			e.preventDefault();
			live.delete(body);
			commitUndo(ed, p);
			const tn = textNodeOf(p.span);
			tn.data = e.data;
			delete p.span.dataset[MARK];
			caretInto(ed, tn, tn.length);
			ed.changed();
			return true;
		}
		if (t === "insertCompositionText" || t === "insertFromComposition") {
			live.delete(body);
			commitUndo(ed, p);
			return false; // native insertion, U+200B is stripped on compositionend / input
		}
		dropPending(body);
		return false;
	});
	// caret movement keys: drop the pending run first so the move starts from the real caret
	ed.keyHandlers.push((e) => {
		if (!live.get(body) || ed.composing) return false;
		if (/^(Arrow|Home$|End$|Page)/.test(e.key)) dropPending(body);
		// other shortcuts (undo, redo, cut, select all...) see the document without the pending run
		else if ((e.ctrlKey || e.metaKey) && !/^[biux\\]$/i.test(e.key) && !["Control", "Meta", "Shift", "Alt"].includes(e.key)) dropPending(body);
		return false;
	});
	const onCompEnd = () => {
		window.setTimeout(() => body.querySelectorAll<HTMLElement>("span[data-" + MARK + "]").forEach((s) => {
			const pd = live.get(body);
			if (pd && pd.span === s && (s.textContent ?? "") === ZWSP) return;
			settle(s);
		}), 0);
	};
	body.addEventListener("compositionend", onCompEnd);
	const onInput = () => {
		if (ed.composing) return;
		body.querySelectorAll<HTMLElement>("span[data-" + MARK + "]").forEach((s) => {
			if ((s.textContent ?? "") !== ZWSP) { if (live.get(body)?.span === s) live.delete(body); settle(s); }
		});
	};
	body.addEventListener("input", onInput);
	const onSel = () => {
		const p = live.get(body);
		if (!p || ed.composing) return;
		if (!p.span.isConnected) { live.delete(body); return; }
		if (!caretInside(p.span)) dropPending(body);
	};
	const d = body.ownerDocument;
	d.addEventListener("selectionchange", onSel);
	// stale pending runs restored by undo snapshots taken by other code
	const onChange = () => {
		if (ed.composing) return;
		const p = live.get(body);
		body.querySelectorAll<HTMLElement>("span[data-" + MARK + "]").forEach((s) => { if (!p || p.span !== s) settle(s); });
	};
	ed.changeListeners.push(onChange);
	ed.formatHandlers.unshift((key, r) => {
		if (!r || !r.collapsed) { if (live.get(body)) dropPending(body); return false; }
		const a = "f" + key, e = "e" + key;
		return setPending(ed, (s) => { s.dataset[a] = (s.dataset[a] ?? s.dataset[e]) === "1" ? "0" : "1"; });
	});
	return () => {
		dropPending(body);
		body.removeEventListener("compositionend", onCompEnd);
		body.removeEventListener("input", onInput);
		d.removeEventListener("selectionchange", onSel);
	};
}

/** Pending clear formatting: typing after Mod+\ at a caret gives text in the paragraph style. */
export function pendingClear(ed: DocxEditor): boolean {
	return setPending(ed, (s) => { clearOverrides(s); s.dataset.fclr = "1"; });
}

// Saving while a pending run exists: take it out for reconcile, then put it back.
const parked = new WeakMap<HTMLElement, { ed: DocxEditor; attrs: [string, string][]; snap: Snapshot }>();
extensions.push({
	name: "text-editing-pending",
	beforeSerialize(_doc: DocxDocument, host: HTMLElement) {
		const p = live.get(host);
		const ed = editors.get(host);
		if (p && ed && p.span.isConnected && (p.span.textContent ?? "") === ZWSP) {
			const attrs: [string, string][] = [];
			for (const a of Array.from(p.span.attributes)) if (a.name.startsWith("data-")) attrs.push([a.name, a.value]);
			parked.set(host, { ed, attrs, snap: p.snap });
		}
		if (p) dropPending(host);
		host.querySelectorAll<HTMLElement>("span[data-" + MARK + "]").forEach((s) => settle(s));
	},
	afterReconcile(_doc: DocxDocument, host: HTMLElement) {
		const k = parked.get(host);
		if (!k) return;
		parked.delete(host);
		const ok = setPending(k.ed, (s) => {
			for (const a of Array.from(s.attributes)) if (a.name.startsWith("data-")) s.removeAttribute(a.name);
			for (const [n, v] of k.attrs) s.setAttribute(n, v);
		});
		const p = live.get(host);
		if (ok && p) p.snap = k.snap;
	},
});

/**
 * Typing at the end of a link (or another wrapper): Chromium puts the text after the wrapper,
 * outside any run span. It would show in the paragraph's plain look but be saved with the
 * previous run's formatting; put it into a run like the one it follows (without the link look
 * and pending marker), so screen and file agree.
 */
export function attachStrayText(ed: DocxEditor): () => void {
	const body = ed.body;
	const adopt = () => {
		const sel = body.ownerDocument.getSelection();
		if (!sel || !sel.rangeCount || !sel.isCollapsed) return;
		const t = sel.anchorNode;
		if (!t || t.nodeType !== 3 || !(t as Text).length) return;
		const parent = t.parentElement;
		if (!parent || !body.contains(parent) || parent.closest("span[data-rid],[data-aid],[data-mid]")) return;
		if (!parent.closest("p")) return;
		const prev = t.previousSibling;
		if (!prev || prev.nodeType !== 1) return;
		const runs = Array.from((prev as HTMLElement).querySelectorAll<HTMLElement>("span[data-rid]")).filter((r) => !r.closest("[data-aid]"));
		const tpl = (prev as HTMLElement).matches("span[data-rid]") ? (prev as HTMLElement) : runs[runs.length - 1];
		if (!tpl) return;
		const off = sel.anchorOffset;
		const span = tpl.cloneNode(false) as HTMLElement;
		span.removeAttribute("style");
		span.removeAttribute("title");
		delete span.dataset[MARK];
		delete span.dataset.flnk;
		parent.insertBefore(span, t);
		span.appendChild(t);
		ed.doc.restyleSpan(span);
		const r = body.ownerDocument.createRange();
		r.setStart(t, Math.min(off, (t as Text).length)); r.collapse(true);
		sel.removeAllRanges(); sel.addRange(r);
		ed.lastRange = r.cloneRange();
		ed.noteTyped();
	};
	const onInput = (e: Event) => { if (!ed.composing && (e as InputEvent).inputType === "insertText") adopt(); };
	const onCompEnd = () => window.setTimeout(adopt, 0);
	body.addEventListener("input", onInput);
	body.addEventListener("compositionend", onCompEnd);
	return () => { body.removeEventListener("input", onInput); body.removeEventListener("compositionend", onCompEnd); };
}
