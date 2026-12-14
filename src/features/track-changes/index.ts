/*
 * Tracked changes, editor side: the Track changes toggle, recording edits as revisions while
 * it is on, live markup, and the Review menu (accept, reject, previous, next).
 */
import { editorFeatures, DocxEditor } from "../../editor";
import { paraOverrides, runOverrides } from "../../engine";
import { KEY_MARK, KEY_PCHANGE, KEY_RCHANGE, mine, parseRev, revJson, tooltip, trackConfig, trackState } from "./config";
import { Pos, TrackOps, elOf, hostOf, inDel, inMineIns, offsetOf, paraOf, posAt, runOf, splitAt, totalUnits, wrapOf } from "./dom";
import { ParaSnap, snapAll, trackDiffs } from "./diff";
import { getPending } from "../formatting/runs";
import { Change, Reviewer, changeAt, changesIn, listChanges, rangeOf } from "./review";
import { baseRPrChange, stashParaChange } from "./xml";

export { trackConfig } from "./config";
export type { Change } from "./review";

const own = (k: string) => k === KEY_MARK || k === KEY_PCHANGE || k === KEY_RCHANGE;
/** Paragraph overrides that are not paragraph properties (section breaks belong in w:sectPr). */
const UNTRACKED_PARA = new Set(["fsect"]);
type Ov = Record<string, string>;
const sameOv = (a: Ov, b: Ov) => { const ka = Object.keys(a), kb = Object.keys(b); return ka.length === kb.length && ka.every((k) => a[k] === b[k]); };

function runOv(s: HTMLElement): Ov {
	const o: Ov = {};
	for (const r of runOverrides) if (!own(r.key) && s.dataset[r.key] !== undefined) o[r.key] = s.dataset[r.key]!;
	return o;
}
function paraOv(p: HTMLElement): Ov {
	const o: Ov = {};
	for (const r of paraOverrides) if (!own(r.key) && !UNTRACKED_PARA.has(r.key) && p.dataset[r.key] !== undefined) o[r.key] = p.dataset[r.key]!;
	return o;
}

/** The layout feature's header/footer access (absent in jsdom or without the layout feature). */
interface HfApi { hfRoots(visible: boolean): HTMLElement[]; hfChanged(el: HTMLElement): void; hfCopyOf(n: Node | null): HTMLElement | null }

export class TrackController {
	ops: TrackOps;
	rev: Reviewer;
	internal = false;
	native = false;
	pending: { spans: Map<HTMLElement, Ov>; paras: Map<HTMLElement, Ov>; texts: Map<HTMLElement, ParaSnap> } | null = null;
	comp: { host: HTMLElement; from: number; after: number } | null = null;
	menu: HTMLElement | null = null;
	badgeTimer: number | null = null;

	constructor(public ed: DocxEditor) {
		this.ops = new TrackOps(ed.doc);
		this.rev = new Reviewer(ed.doc);
	}

	get doc() { return this.ed.doc; }
	get on(): boolean { return trackState(this.doc).on; }

	setTracking(on: boolean) {
		const st = trackState(this.doc);
		if (st.on === on) return;
		st.on = on;
		this.refreshButton();
		this.ed.hooks.onChange(); // settings.xml changes on the next save
	}
	toggle() { this.setTracking(!this.on); }

	refreshButton() {
		const b = this.ed.btn.track;
		if (!b) return;
		b.classList.toggle("is-active", this.on);
		b.title = this.on ? "Track changes is on (Mod+Shift+E)" : "Track changes (Mod+Shift+E)";
		b.setAttribute("aria-label", b.title);
		b.setAttribute("aria-pressed", String(this.on));
	}

	// -------------------------------------------------------------- caret helpers

	get hfApi(): HfApi | null {
		const a = this.doc.ext.layout as Partial<HfApi> | undefined;
		return a && a.hfRoots && a.hfChanged && a.hfCopyOf ? (a as HfApi) : null;
	}

	/** The header/footer page copy holding a node (editing there is tracked too). */
	hfCopyOf(n: Node | null): HTMLElement | null { return this.hfApi?.hfCopyOf(n) ?? null; }

	/** The selection in a header or footer, else the body's current range. */
	range(): Range | null {
		const sel = this.ed.root.ownerDocument.getSelection();
		if (sel && sel.rangeCount) {
			const r = sel.getRangeAt(0);
			const c = this.hfCopyOf(r.commonAncestorContainer);
			if (c && c.contentEditable === "true") return r;
		}
		return this.ed.currentRange();
	}

	place(pos: Pos | null) {
		if (!pos) return;
		const r = this.ed.root.ownerDocument.createRange();
		r.setStart(pos[0], pos[1]);
		r.collapse(true);
		this.ed.select(r);
		if (!this.hfCopyOf(pos[0])) this.ed.lastRange = r.cloneRange();
	}

	// -------------------------------------------------------------- tracked edits

	typeText(text: string | null, target?: StaticRange | Range | null) {
		let r: StaticRange | Range | null = target ?? this.range();
		if (!r) return;
		let pos: Pos | null = [r.startContainer, r.startOffset];
		if (!r.collapsed) pos = this.ops.deleteRange(r, "end");
		if (!pos) return;
		this.place(this.ops.insertAt(pos[0], pos[1], text));
	}

	deleteTracked(r: StaticRange | Range, mode: "start" | "end") {
		this.place(this.ops.deleteRange(r, mode));
	}

	splitTracked() {
		let r = this.range();
		if (!r) return;
		if (!r.collapsed) { this.place(this.ops.deleteRange(r, "end")); r = this.range(); if (!r) return; }
		const p = paraOf(r.startContainer);
		const v = p?.dataset[KEY_MARK];
		this.native = true;
		const was = this.ed.suppress;
		this.ed.suppress = true;
		try { this.ed.root.ownerDocument.execCommand("insertParagraph"); } finally { this.ed.suppress = was; this.native = false; }
		const r2 = this.range();
		const p2 = r2 ? paraOf(r2.startContainer) : null;
		let p1 = p2?.previousElementSibling as HTMLElement | null;
		while (p1 && p1.dataset.mid !== undefined) p1 = p1.previousElementSibling as HTMLElement | null;
		if (!p || !p2 || !p1 || p1.tagName !== "P" || p1 === p2) return;
		this.ops.setMark(p1, revJson(mine("ins")));
		// explicit value: p2 is rebuilt from a clone of the original pPr, which p1's new mark may already be in
		p2.dataset[KEY_MARK] = v ?? "";
		if (r2) this.ed.lastRange = r2.cloneRange();
	}

	/** Tracking off: typing inside deleted text would make the new text deleted too; put it beside. */
	untracked(e: InputEvent): boolean {
		if (e.inputType !== "insertText" || !e.data) return false;
		const r = this.range();
		if (!r || !r.collapsed) return false;
		let w = inDel(r.startContainer);
		if (!w) return false;
		e.preventDefault();
		this.ed.record("type");
		let node: Node = r.startContainer, off = r.startOffset;
		const tpl = runOf(node);
		for (; w; w = wrapOf(node)) [node, off] = splitAt(node, off, w);
		const s = this.ops.runLike(tpl);
		const t = this.ed.root.ownerDocument.createTextNode(e.data);
		s.appendChild(t);
		node.insertBefore(s, node.childNodes[off] ?? null);
		this.doc.restyleSpan(s);
		this.place([t, t.length]);
		this.ed.changed();
		return true;
	}

	onBeforeInput(e: InputEvent): boolean {
		if (!this.ed.editing || this.native) return false;
		if (!this.on) return this.untracked(e);
		const t = e.inputType;
		if (this.ed.composing || t === "insertCompositionText") return false;
		const target = (() => { try { const rs = e.getTargetRanges(); return rs.length ? rs[0] : null; } catch { return null; } })();
		if (t === "insertText" && (this.pendingRun() || getPending(this.ed))) {
			// a pending formatting run (text editing or formatting feature) takes the character;
			// what it inserted is then marked as a tracked insertion
			const r = this.range();
			const host = r ? hostOf(r.startContainer) : null;
			if (!r || !host) return false;
			const at = offsetOf(this.doc, host, r.startContainer, r.startOffset);
			// the text editing pending run holds a U+200B that the typed character replaces
			const pend = this.pendingRun();
			const from = pend ? offsetOf(this.doc, host, pend, 0) : at;
			this.wrapAfter(host, from, totalUnits(this.doc, host) - at);
			return false;
		}
		if (t === "insertText" || t === "insertReplacementText") {
			const text = e.data ?? e.dataTransfer?.getData("text/plain") ?? "";
			e.preventDefault();
			if (!text) return true;
			this.ed.record("type");
			if (text.includes("\n")) this.insertLines(text, t === "insertReplacementText" ? target : null);
			else this.typeText(text, t === "insertReplacementText" ? target : null);
			this.ed.changed();
			return true;
		}
		if (t === "insertParagraph") {
			e.preventDefault();
			this.ed.record("break");
			this.splitTracked();
			this.ed.changed();
			return true;
		}
		if (t === "insertLineBreak") {
			e.preventDefault();
			this.ed.record("break");
			this.typeText(null);
			this.ed.changed();
			return true;
		}
		if (t.startsWith("delete")) {
			e.preventDefault();
			let r: StaticRange | Range | null = target;
			const sel = this.range();
			if (sel && !sel.collapsed) r = sel;
			if (!r || r.collapsed) r = this.fallbackRange(t);
			if (!r) return true;
			this.ed.record("delete");
			const backward = /Backward$/.test(t) || t === "deleteByCut" || t === "deleteContent" || t === "deleteByDrag";
			this.deleteTracked(r, backward ? "start" : "end");
			this.ed.changed();
			return true;
		}
		if (t === "insertFromPaste" || t === "insertFromDrop" || t.startsWith("history") || t.startsWith("format")) return false;
		return false;
	}

	/** The text editing feature's pending formatting run holding the caret, if any. */
	pendingRun(): HTMLElement | null {
		const r = this.range();
		if (!r || !r.collapsed) return null;
		return elOf(r.startContainer)?.closest<HTMLElement>("span[data-pendfmt]") ?? null;
	}

	/** Extends a collapsed selection the way the native deletion would, when no target range is given. */
	fallbackRange(t: string): Range | null {
		const sel = this.ed.root.ownerDocument.getSelection();
		const r = this.range();
		if (!sel || !r) return null;
		const back = /Backward$/.test(t);
		const gran = /Word/.test(t) ? "word" : /SoftLine/.test(t) ? "lineboundary" : /HardLine/.test(t) ? "paragraphboundary" : "character";
		const save = r.cloneRange();
		sel.removeAllRanges(); sel.addRange(save.cloneRange());
		(sel as Selection & { modify?: (a: string, d: string, g: string) => void }).modify?.("extend", back ? "backward" : "forward", gran);
		const out = sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
		sel.removeAllRanges(); sel.addRange(save);
		return out && !out.collapsed ? out : null;
	}

	insertLines(text: string, target: StaticRange | Range | null) {
		const lines = text.replace(/\r\n?/g, "\n").split("\n");
		let r: StaticRange | Range | null = target ?? this.range();
		if (!r) return;
		if (!r.collapsed) this.place(this.ops.deleteRange(r, "end"));
		else this.place([r.startContainer, r.startOffset]);
		lines.forEach((line, i) => {
			if (i > 0) this.splitTracked();
			if (line) this.typeText(line);
		});
	}

	/**
	 * Tracking on: a selection pasted over is marked deleted first; then the paste handlers that
	 * follow (rich paste, images, or the editor's plain paste) insert as usual, and what they
	 * inserted is wrapped as a tracked insertion right after.
	 */
	onPaste(_e: ClipboardEvent): boolean {
		if (!this.on || !this.ed.editing) return false;
		let r = this.range();
		if (!r) return false;
		this.internal = true;
		if (!r.collapsed) {
			this.ed.record("paste", true);
			this.place(this.ops.deleteRange(r, "end"));
			r = this.range();
		}
		const host = r ? hostOf(r.startContainer) : null;
		if (!r || !host) { this.internal = false; return false; }
		// a pending formatting run holds a U+200B that the paste removes: count from its edges,
		// or the first pasted character would be left outside the tracked insertion
		const pend = this.pendingRun();
		const from = pend && hostOf(pend) === host ? offsetOf(this.doc, host, pend, 0) : offsetOf(this.doc, host, r.startContainer, r.startOffset);
		const end = pend && hostOf(pend) === host ? offsetOf(this.doc, host, pend, pend.childNodes.length) : from;
		this.wrapAfter(host, from, totalUnits(this.doc, host) - end, () => { this.internal = false; });
		return false;
	}

	/**
	 * After the current event's handlers ran: wraps what was inserted between `from` (units
	 * before the insertion point) and `after` (units after it) as a tracked insertion.
	 */
	wrapAfter(host: HTMLElement, from: number, after: number, first?: () => void) {
		queueMicrotask(() => {
			first?.();
			if (!host.isConnected || !this.on) return;
			const total = totalUnits(this.doc, host);
			if (total - after <= from) return;
			const caret = this.range();
			const tail = caret && hostOf(caret.startContainer) === host ? total - offsetOf(this.doc, host, caret.startContainer, caret.startOffset) : null;
			this.ops.wrapInserted(host, from, total - after);
			if (tail !== null) this.place(posAt(this.doc, host, totalUnits(this.doc, host) - tail, "before"));
			this.ed.changed();
		});
	}

	onCut(e: ClipboardEvent) {
		if (!this.on || !this.ed.editing) return;
		const r = this.range();
		if (!r || r.collapsed) return;
		e.preventDefault();
		const sel = this.ed.root.ownerDocument.getSelection();
		e.clipboardData?.setData("text/plain", sel ? sel.toString() : r.toString());
		this.internal = true;
		try { this.ed.record("delete", true); } finally { this.internal = false; }
		this.deleteTracked(r, "start");
		this.ed.changed();
	}

	onCompositionStart() {
		if (!this.on || !this.ed.editing) { this.comp = null; return; }
		let r = this.range();
		if (r && !r.collapsed) {
			this.ed.record("type", true);
			this.place(this.ops.deleteRange(r, "end"));
			r = this.range();
		}
		if (!r) return;
		const host = hostOf(r.startContainer);
		if (!host) return;
		const from = offsetOf(this.doc, host, r.startContainer, r.startOffset);
		this.comp = { host, from, after: totalUnits(this.doc, host) - from };
	}

	onCompositionEnd() {
		const c = this.comp;
		this.comp = null;
		if (!c || !this.on || !c.host.isConnected) return;
		const to = totalUnits(this.doc, c.host) - c.after;
		this.ops.wrapInserted(c.host, c.from, to);
		this.place(posAt(this.doc, c.host, to, "before"));
		this.ed.changed();
	}

	// -------------------------------------------------------------- formatting changes

	onRecord(_type: string, force: boolean) {
		if (!force || !this.on || this.internal) { if (!force) this.pending = null; return; }
		const spans = new Map<HTMLElement, Ov>();
		const paras = new Map<HTMLElement, Ov>();
		this.ed.body.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => spans.set(s, runOv(s)));
		this.ed.body.querySelectorAll<HTMLElement>("p").forEach((p) => paras.set(p, paraOv(p)));
		this.pending = { spans, paras, texts: snapAll(this.doc, this.ed.body) };
	}

	onChange() {
		const pend = this.pending;
		this.pending = null;
		if (pend && this.on && !this.internal) {
			for (const [s, old] of pend.spans) {
				if (!s.isConnected) continue;
				const cur = runOv(s);
				if (sameOv(cur, old) || inMineIns(s) || inDel(s)) continue;
				const ex = parseRev(s.dataset[KEY_RCHANGE]);
				if (ex) {
					if (ex.m && ex.o && sameOv(ex.o, cur) && !baseRPrChange(this.doc, s)) { delete s.dataset[KEY_RCHANGE]; s.removeAttribute("title"); }
					continue;
				}
				const info = mine("rPrChange", old);
				s.dataset[KEY_RCHANGE] = revJson(info);
				s.title = tooltip("rPrChange", info.a, info.d);
			}
			for (const [p, old] of pend.paras) {
				if (!p.isConnected) continue;
				const cur = paraOv(p);
				if (sameOv(cur, old)) continue;
				const ex = parseRev(p.dataset[KEY_PCHANGE]);
				if (ex) {
					if (ex.m && ex.o && sameOv(ex.o, cur)) delete p.dataset[KEY_PCHANGE];
					continue;
				}
				const info = mine("pPrChange", old);
				info.i = stashParaChange(this.doc, p.dataset.pid ? this.doc.nodes.get(p.dataset.pid) ?? null : null, old, info.a, info.d);
				p.dataset[KEY_PCHANGE] = revJson(info);
			}
			// text and objects changed by other features' commands (replace, symbols, images...)
			this.internal = true;
			try { trackDiffs(this.ops, pend.texts); } finally { this.internal = false; }
		}
		this.scheduleBadge();
	}

	// -------------------------------------------------------------- review

	/** Changes in the body, then in the headers and footers shown (one page copy per part). */
	changes(): Change[] {
		const out = listChanges(this.doc, this.ed.body);
		for (const c of this.hfApi?.hfRoots(true) ?? []) out.push(...listChanges(this.doc, c));
		return out;
	}

	/** Accepts or rejects the change at the caret, the changes in the selection, or all (headers and footers included). */
	review(accept: boolean, all = false): number {
		if (!this.ed.editing) return 0;
		const r = this.range();
		const root = (r && this.hfCopyOf(r.startContainer)) ?? this.ed.body;
		let list: Change[];
		// every header/footer part, shown or not: its store (the page copies follow it)
		const stores = all ? (this.hfApi?.hfRoots(false) ?? []).map((s) => ({ s, list: listChanges(this.doc, s) })).filter((x) => x.list.length) : [];
		if (all) list = listChanges(this.doc, this.ed.body);
		else if (r && !r.collapsed) list = changesIn(this.doc, root, r);
		else { const c = r ? changeAt(this.doc, root, r) : null; list = c ? [c] : []; }
		if (!list.length && !stores.length) return 0;
		const first = list.length ? list[0].els[0] : null;
		const host = first ? hostOf(first) ?? this.ed.body : null;
		const fr = list.length ? rangeOf(list[0]) : null;
		const at = host && fr ? offsetOf(this.doc, host, fr.startContainer, fr.startOffset) : 0;
		this.internal = true;
		let n = 0;
		try {
			this.ed.record("review", true);
			if (list.length) n = this.rev.apply(list, accept);
			for (const x of stores) { n += this.rev.apply(x.list, accept); this.rev.cleanupMoves(x.s); this.hfApi!.hfChanged(x.s); }
			const copy = host ? this.hfCopyOf(host) : null;
			if (copy) this.hfApi!.hfChanged(copy);
		} finally { this.internal = false; }
		if (host?.isConnected) { (host as HTMLElement).focus({ preventScroll: true }); this.place(posAt(this.doc, host, at, "before")); }
		this.ed.changed();
		return n;
	}

	/** Moves to and selects the next (or previous) change. Returns it, or null when there is none. */
	go(dir: 1 | -1): Change | null {
		const list = this.changes();
		if (!list.length) return null;
		const cur = this.range();
		let target: Change | undefined;
		const ln = this.lastNav;
		const k = ln && cur && ln.range.compareBoundaryPoints(0, cur) === 0 && ln.range.compareBoundaryPoints(2, cur) === 0
			? list.findIndex((c) => c.kind === ln.change.kind && c.els[0] === ln.change.els[0]) : -1;
		if (k >= 0) target = list[(k + dir + list.length) % list.length];
		else if (!cur) target = dir > 0 ? list[0] : list[list.length - 1];
		else if (dir > 0) target = list.find((c) => rangeOf(c).compareBoundaryPoints(0, cur) > 0) ?? list[0];
		else target = [...list].reverse().find((c) => rangeOf(c).compareBoundaryPoints(0, cur) < 0) ?? list[list.length - 1];
		this.show(target);
		return target;
	}

	show(c: Change) {
		const d = this.ed.root.ownerDocument;
		const e = c.els[0];
		const host = hostOf(e);
		host?.focus({ preventScroll: true });
		let r = d.createRange();
		if (c.kind === "mark") {
			const p = e;
			const [n, o] = posAt(this.doc, p, totalUnits(this.doc, p) - 1, "before");
			r.setStart(n, o); r.collapse(true);
		} else if (c.kind === "para") {
			const [n, o] = posAt(this.doc, e, 0, "after");
			r.setStart(n, o); r.collapse(true);
		} else {
			r.setStart(c.els[0], 0);
			const last = c.els[c.els.length - 1];
			r.setEnd(last, last.childNodes.length);
		}
		(e as HTMLElement).scrollIntoView?.({ block: "center" });
		this.ed.select(r);
		if (!this.hfCopyOf(e)) this.ed.lastRange = r.cloneRange();
		this.lastNav = { change: c, range: r.cloneRange() };
		this.ed.updateToolbarState();
	}
	lastNav: { change: Change; range: Range } | null = null;

	// -------------------------------------------------------------- UI

	scheduleBadge() {
		if (this.badgeTimer) window.clearTimeout(this.badgeTimer);
		this.badgeTimer = window.setTimeout(() => {
			this.badgeTimer = null;
			const b = this.ed.btn.review;
			if (!b || !b.isConnected) return;
			const n = this.changes().length;
			if (n) b.dataset.count = n > 99 ? "99+" : String(n); else delete b.dataset.count;
			b.title = n ? `Review changes (${n})` : "Review changes";
			b.setAttribute("aria-label", b.title);
		}, 250);
	}

	openMenu() {
		if (this.menu) { this.closeMenu(); return; }
		const d = this.ed.root.ownerDocument;
		this.ed.captureRange();
		const m = d.createElement("div");
		m.className = "docx-track-menu";
		m.setAttribute("role", "menu");
		const item = (label: string, fn: () => void) => {
			const b = d.createElement("button");
			b.className = "docx-track-item";
			b.textContent = label;
			b.setAttribute("role", "menuitem");
			b.addEventListener("mousedown", (e) => e.preventDefault());
			b.addEventListener("click", (e) => { e.preventDefault(); this.closeMenu(); this.ed.select(this.ed.lastRange); fn(); });
			m.appendChild(b);
		};
		const sep = () => { const s = d.createElement("div"); s.className = "docx-track-sep"; m.appendChild(s); };
		item("Previous change", () => this.go(-1));
		item("Next change", () => this.go(1));
		sep();
		item("Accept change", () => this.review(true));
		item("Reject change", () => this.review(false));
		sep();
		item("Accept all changes", () => this.review(true, true));
		item("Reject all changes", () => this.review(false, true));
		const btn = this.ed.btn.review;
		const rect = btn.getBoundingClientRect();
		m.style.left = Math.round(rect.left) + "px";
		m.style.top = Math.round(rect.bottom + 2) + "px";
		this.ed.root.appendChild(m);
		this.menu = m;
		const off = (e: Event) => { if (!m.contains(e.target as Node) && e.target !== btn && !btn.contains(e.target as Node)) this.closeMenu(); };
		const esc = (e: KeyboardEvent) => { if (e.key === "Escape") this.closeMenu(); };
		d.addEventListener("mousedown", off, true);
		d.addEventListener("keydown", esc, true);
		this.menuCleanup = () => { d.removeEventListener("mousedown", off, true); d.removeEventListener("keydown", esc, true); };
	}
	menuCleanup: (() => void) | null = null;

	closeMenu() {
		this.menu?.remove();
		this.menu = null;
		this.menuCleanup?.();
		this.menuCleanup = null;
	}

	/**
	 * Headers and footers (layout feature page copies, outside the body): typing, deleting,
	 * pasting, cutting and IME input there are tracked like in the body. Capture listeners on
	 * the page run before the copy's own handlers; a handled edit is written into the part's
	 * store and the other copies follow.
	 */
	attachHf() {
		const ed = this.ed;
		const copyOf = (e: Event) => { const t = e.target as Node | null; return t && !ed.body.contains(t) ? this.hfCopyOf(t) : null; };
		const synced = (c: HTMLElement) => { if (c.isConnected) this.hfApi?.hfChanged(c); };
		ed.on(ed.page, "beforeinput", (e) => {
			const c = copyOf(e);
			if (!c || e.defaultPrevented) return;
			const ie = e as InputEvent;
			if (ie.inputType === "historyUndo" || ie.inputType === "historyRedo") return;
			if (this.onBeforeInput(ie)) synced(c);
		}, { capture: true });
		ed.on(ed.page, "paste", (e) => {
			const c = copyOf(e);
			if (!c || !this.on || !ed.editing) return;
			e.preventDefault(); e.stopPropagation();
			const text = (e as ClipboardEvent).clipboardData?.getData("text/plain") ?? "";
			if (!text) return;
			ed.record("paste", true);
			this.internal = true;
			try { this.insertLines(text, null); } finally { this.internal = false; }
			synced(c);
			ed.changed();
		}, { capture: true });
		ed.on(ed.page, "cut", (e) => {
			const c = copyOf(e);
			if (!c || !this.on || !ed.editing) return;
			e.stopPropagation();
			this.onCut(e as ClipboardEvent);
			if (e.defaultPrevented) synced(c);
		}, { capture: true });
		ed.on(ed.page, "compositionstart", (e) => { if (copyOf(e)) this.onCompositionStart(); }, { capture: true });
		ed.on(ed.page, "compositionend", (e) => { const c = copyOf(e); if (c && this.comp) { this.onCompositionEnd(); synced(c); } }, { capture: true });
	}

	attach(): () => void {
		const ed = this.ed;
		const g = ed.group("docx-edit-only docx-track-group", { tab: "review", order: 10 });
		ed.button("track", "file-diff", "Track changes (Mod+Shift+E)", () => this.toggle(), g);
		ed.button("review", "list-checks", "Review changes", () => this.openMenu(), g);
		this.refreshButton();
		ed.keyHandlers.unshift((e) => {
			if (ed.mod(e) && e.shiftKey && !e.altKey && e.key.toLowerCase() === "e") {
				e.preventDefault(); e.stopPropagation();
				if (ed.editing) this.toggle();
				return true;
			}
			return false;
		});
		// a plain Tab nobody else claimed (lists change level first) is typed as a tracked tab
		ed.keyHandlers.push((e) => {
			if (this.on && ed.editing && e.key === "Tab" && !e.metaKey && !e.ctrlKey && !e.altKey && !e.shiftKey && ed.body.contains(e.target as Node)) {
				e.preventDefault(); e.stopPropagation();
				ed.record("type");
				this.typeText("\t");
				ed.changed();
				return true;
			}
			return false;
		});
		ed.beforeInputHandlers.unshift((e) => this.onBeforeInput(e));
		this.attachHf();
		ed.pasteHandlers.unshift((e) => this.onPaste(e));
		ed.recordListeners.push((t, f) => this.onRecord(t, f));
		ed.changeListeners.push(() => this.onChange());
		ed.on(ed.body, "cut", (e) => this.onCut(e as ClipboardEvent));
		ed.on(ed.body, "compositionstart", () => this.onCompositionStart(), { capture: true });
		ed.on(ed.body, "compositionend", () => this.onCompositionEnd());
		this.scheduleBadge();
		return () => { this.closeMenu(); if (this.badgeTimer) window.clearTimeout(this.badgeTimer); trackers.delete(ed); };
	}
}

export const trackers = new WeakMap<DocxEditor, TrackController>();
export function trackerOf(ed: DocxEditor | null | undefined): TrackController | null {
	return ed ? trackers.get(ed) ?? null : null;
}

editorFeatures.push({
	name: "track-changes",
	attach(ed) {
		const c = new TrackController(ed);
		trackers.set(ed, c);
		(ed as unknown as { track: TrackController }).track = c;
		return c.attach();
	},
});
