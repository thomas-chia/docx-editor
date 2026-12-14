/*
 * Editor side of comments: margin panel (list when narrow), highlights through the CSS
 * Custom Highlight API (paragraph HTML is never decorated), add / reply / edit / resolve /
 * delete, and undo through ed.snapshotters.
 */
import { DocxEditor, editorFeatures } from "../../editor";
import { CommentRec, CommentsState, cloneList, getState, newHexId, nowIso, stateKey } from "./model";
import { boundary, commentRange, insertAnchor, newAnchorNodes, q, removeAnchors } from "./anchors";
import { commentConfig } from "./config";

const PANEL_W = 270;
const HL = { open: "docx-comment", resolved: "docx-comment-resolved", active: "docx-comment-active" };

// ---------------------------------------------------------------- highlights (shared registry)

type HlSet = { open: Range[]; resolved: Range[]; active: Range[] };
const registry = new Map<CommentsUI, HlSet>();
function highlightApi(): { reg: Map<string, unknown>; make: (rs: Range[]) => unknown } | null {
	const g = globalThis as unknown as { CSS?: { highlights?: Map<string, unknown> }; Highlight?: new (...r: Range[]) => unknown };
	if (!g.CSS?.highlights || typeof g.Highlight !== "function") return null;
	const H = g.Highlight;
	return { reg: g.CSS.highlights, make: (rs) => new H(...rs) };
}
function publishHighlights() {
	const api = highlightApi();
	if (!api) return;
	const all: HlSet = { open: [], resolved: [], active: [] };
	for (const ui of [...registry.keys()]) if (!ui.ed.root.isConnected) registry.delete(ui); // editor dropped without destroy()
	for (const s of registry.values()) { all.open.push(...s.open); all.resolved.push(...s.resolved); all.active.push(...s.active); }
	for (const k of ["open", "resolved", "active"] as const) {
		if (all[k].length) api.reg.set(HL[k], api.make(all[k])); else api.reg.delete(HL[k]);
	}
}

export function fmtDate(iso: string): string {
	if (!iso) return "";
	const d = new Date(iso);
	if (isNaN(d.getTime())) return iso;
	return d.toLocaleString(undefined, { year: "numeric", month: "short", day: "numeric", hour: "2-digit", minute: "2-digit" });
}

interface Thread { root: CommentRec; replies: CommentRec[]; range: Range | null }
interface Draft { kind: "new" | "edit" | "reply"; id: string; value?: string }

export class CommentsUI {
	panel: HTMLElement;
	visible = true;
	mode: "margin" | "list" = "list";
	active: string | null = null;
	draft: Draft | null = null;
	anchored = new Set<string>();
	threads: Thread[] = [];
	timer: number | null = null;
	ro: ResizeObserver | null = null;
	toggleBtn: HTMLButtonElement | null = null;
	/** anchors next to (not inside) the text being deleted; Chromium drops such hidden spans along with the text */
	pending: HTMLElement[] | null = null;
	renderKey = "";

	constructor(public ed: DocxEditor, public st: CommentsState) {
		const d = ed.root.ownerDocument;
		this.panel = d.createElement("div");
		this.panel.className = "docx-cm-panel";
		ed.scroller.appendChild(this.panel);
		for (const c of st.list) if (q(ed.page, "cmref", c.id)) this.anchored.add(c.id);
	}

	get doc() { return this.ed.doc; }
	get list() { return this.st.list; }
	byId(id: string) { return this.st.list.find((c) => c.id === id); }

	attach(): () => void {
		const ed = this.ed;
		const g = ed.group("docx-cm-group", { tab: "review", order: 20 });
		const add = ed.button("cmadd", "message-square-plus", "Add comment (Mod+Alt+M)", () => this.addFromSelection(), g);
		add.classList.add("docx-edit-only");
		ed.button("cmaddInsert", "message-square-plus", "Comment (Mod+Alt+M)", () => this.addFromSelection(), ed.group("docx-edit-only docx-cm-insert", { tab: "insert", order: 40 }));
		this.toggleBtn = ed.button("cmpanel", "messages-square", "Show or hide comments", () => { this.visible = !this.visible; this.refresh(); }, g);
		ed.keyHandlers.push((e) => {
			// keys typed in the comment box belong to it, not to the document (Mod+S still saves)
			if (this.panel.contains(e.target as Node)) return !(ed.mod(e) && e.key.toLowerCase() === "s");
			if (ed.mod(e) && e.altKey && !e.shiftKey && (e.code === "KeyM" || e.key.toLowerCase() === "m")) {
				e.preventDefault(); e.stopPropagation();
				this.addFromSelection();
				return true;
			}
			return false;
		});
		ed.snapshotters.push({
			take: () => ({ list: cloneList(this.st.list), nextId: this.st.nextId }),
			restore: (s) => { const v = s as { list: CommentRec[] }; this.st.list = cloneList(v.list); this.draft = null; },
		});
		ed.beforeInputHandlers.push((e) => { this.captureAnchors(e); return false; });
		ed.changeListeners.push(() => { this.repairAnchors(); this.dropOrphans(); this.schedule(); });
		ed.on(this.panel, "mousedown", (e) => {
			const t = e.target as HTMLElement;
			if (t.closest("button,textarea")) return;
			const th = t.closest<HTMLElement>(".docx-cm-thread");
			if (th) { e.preventDefault(); this.selectComment(th.dataset.id!); }
		});
		ed.on(ed.root.ownerDocument, "selectionchange", () => this.onSelection());
		if (typeof ResizeObserver !== "undefined") {
			this.ro = new ResizeObserver(() => this.schedule(false));
			this.ro.observe(ed.scroller); this.ro.observe(ed.page);
		}
		this.refresh();
		return () => {
			if (this.timer) window.clearTimeout(this.timer);
			this.ro?.disconnect();
			this.panel.remove();
			registry.delete(this);
			publishHighlights();
			this.ed.fitReserve = 0;
		};
	}

	// ------------------------------------------------------------ model helpers

	computeThreads(): Thread[] {
		const ids = new Set(this.list.map((c) => c.id));
		const rootOf = (c: CommentRec): CommentRec => {
			const seen = new Set<string>();
			let cur = c;
			while (cur.parent && ids.has(cur.parent) && !seen.has(cur.id)) { seen.add(cur.id); cur = this.byId(cur.parent)!; }
			return cur;
		};
		const map = new Map<string, Thread>();
		for (const c of this.list) {
			const r = rootOf(c);
			let t = map.get(r.id);
			if (!t) { t = { root: r, replies: [], range: null }; map.set(r.id, t); }
			if (c !== r) t.replies.push(c);
		}
		const out = [...map.values()];
		for (const t of out) t.range = commentRange(this.ed.page, t.root.id) ?? t.replies.map((r) => commentRange(this.ed.page, r.id)).find(Boolean) ?? null;
		out.sort((a, b) => {
			if (a.range && b.range) return a.range.compareBoundaryPoints(Range.START_TO_START, b.range) || (parseInt(a.root.id, 10) - parseInt(b.root.id, 10));
			return a.range ? -1 : b.range ? 1 : 0;
		});
		return out;
	}

	threadOf(id: string): Thread | undefined {
		return this.threads.find((t) => t.root.id === id || t.replies.some((r) => r.id === id));
	}

	captureAnchors(e: InputEvent) {
		this.pending = null;
		const ed = this.ed;
		if (!ed.editing || ed.composing || !this.list.length) return;
		const sel = ed.root.ownerDocument.getSelection();
		if (!sel || !sel.rangeCount) return;
		const r = sel.getRangeAt(0);
		if ((r.collapsed && !e.inputType.startsWith("delete")) || !ed.body.contains(r.commonAncestorContainer)) return;
		const ar = ed.root.ownerDocument.createRange();
		this.pending = Array.from(ed.body.querySelectorAll<HTMLElement>("[data-cms],[data-cme],[data-cmref]")).filter((a) => {
			if (r.collapsed) return true;
			ar.selectNode(a);
			const inside = r.compareBoundaryPoints(Range.START_TO_START, ar) < 0 && r.compareBoundaryPoints(Range.END_TO_END, ar) > 0;
			return !inside;
		});
	}

	/** Puts back anchors Chromium removed together with neighbouring text (Backspace at the end of a commented word). */
	repairAnchors() {
		const lost = this.pending?.filter((a) => !a.isConnected) ?? [];
		this.pending = null;
		if (!lost.length) return;
		const sel = this.ed.root.ownerDocument.getSelection();
		if (!sel || !sel.rangeCount || !this.ed.body.contains(sel.anchorNode)) return;
		const pt = boundary(sel.anchorNode!, sel.anchorOffset, this.ed.body);
		for (const a of lost) pt.parent.insertBefore(a, pt.before);
		// keep every range start before its end
		for (const a of lost) {
			const id = a.dataset.cms ?? a.dataset.cme;
			if (id === undefined) continue;
			const s = q(this.ed.body, "cms", id), e = q(this.ed.body, "cme", id);
			if (s && e && s.compareDocumentPosition(e) & Node.DOCUMENT_POSITION_PRECEDING) e.before(s);
		}
		const r = this.ed.root.ownerDocument.createRange();
		r.setStartBefore(lost[0]);
		r.collapse(true);
		this.ed.select(r);
	}

	/** A comment whose reference run was deleted along with its text is deleted too, like in Word. */
	dropOrphans() {
		const gone = this.list.filter((c) => this.anchored.has(c.id) && !q(this.ed.page, "cmref", c.id)).map((c) => c.id);
		if (!gone.length) return;
		const all = new Set(gone);
		let grew = true;
		while (grew) { grew = false; for (const c of this.list) if (c.parent && all.has(c.parent) && !all.has(c.id)) { all.add(c.id); grew = true; } }
		this.st.list = this.list.filter((c) => !all.has(c.id));
		if (this.draft && all.has(this.draft.id)) this.draft = null;
	}

	newRec(parent: string | null, text: string): CommentRec {
		const id = String(this.st.nextId++);
		this.st.ever.add(id);
		return {
			id, author: commentConfig.author || "Author", initials: commentConfig.initials || "", date: nowIso(),
			paras: text.split(/\r?\n/), parent, done: false, paraId: newHexId(this.st.usedParaIds), isNew: true,
		};
	}

	// ------------------------------------------------------------ operations (each one undoable)

	/** Adds a comment on the current selection and opens its text box. Returns the new id. */
	addFromSelection(text?: string): string | null {
		const ed = this.ed;
		if (!ed.editing) return null;
		const r = ed.currentRange();
		if (!r || !ed.body.contains(r.commonAncestorContainer)) return null;
		const sc = r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement;
		if (sc?.closest(".docx-header,.docx-footer")) return null;
		ed.record("comment", true);
		const rec = this.newRec(null, text ?? "");
		const spans = newAnchorNodes(this.doc, rec.id, this.st.hasRefStyle);
		insertAnchor(ed.body, r.cloneRange(), spans);
		this.st.pairs.add(rec.id);
		this.anchored.add(rec.id);
		this.st.list.push(rec);
		this.visible = true;
		if (text === undefined) this.draft = { kind: "new", id: rec.id };
		this.active = rec.id;
		ed.changed();
		this.refresh();
		if (text === undefined) this.focusDraft();
		return rec.id;
	}

	reply(parentId: string, text: string): string | null {
		const t = this.threadOf(parentId) ?? this.computeThreads().find((x) => x.root.id === parentId || x.replies.some((r) => r.id === parentId));
		const root = t?.root ?? this.byId(parentId);
		if (!root) return null;
		this.ed.record("comment", true);
		const rec = this.newRec(root.id, text);
		const page = this.ed.page;
		const s = q(this.ed.body, "cms", root.id), e = q(this.ed.body, "cme", root.id), ref = q(this.ed.body, "cmref", root.id);
		if (ref) {
			const spans = newAnchorNodes(this.doc, rec.id, this.st.hasRefStyle);
			if (s && e) { s.after(spans.start); e.after(spans.end); this.st.pairs.add(rec.id); }
			// the reply's reference goes after the last reference of the thread
			let after: HTMLElement = ref;
			for (const r of t?.replies ?? []) { const x = q(page, "cmref", r.id); if (x && after.compareDocumentPosition(x) & Node.DOCUMENT_POSITION_FOLLOWING) after = x; }
			after.after(spans.ref);
			this.anchored.add(rec.id);
		}
		if (root.done) rec.done = true;
		this.st.list.push(rec);
		this.ed.changed();
		this.refresh();
		return rec.id;
	}

	edit(id: string, text: string): void {
		const c = this.byId(id);
		if (!c) return;
		const paras = text.split(/\r?\n/);
		if (paras.join("\n") === c.paras.join("\n")) return;
		this.ed.record("comment", true);
		c.paras = paras;
		this.ed.changed();
		this.refresh();
	}

	resolve(id: string, done = true): void {
		const t = this.threadOf(id) ?? this.computeThreads().find((x) => x.root.id === id);
		const root = t?.root ?? this.byId(id);
		if (!root) return;
		this.ed.record("comment", true);
		for (const c of [root, ...(t?.replies ?? [])]) c.done = done;
		this.ed.changed();
		this.refresh();
	}

	/** Deletes a comment; deleting a thread's first comment deletes its replies too. */
	remove(id: string, record = true): void {
		const c = this.byId(id);
		if (!c) return;
		const all = new Set([id]);
		let grew = true;
		while (grew) { grew = false; for (const x of this.list) if (x.parent && all.has(x.parent) && !all.has(x.id)) { all.add(x.id); grew = true; } }
		if (record) this.ed.record("comment", true);
		removeAnchors(this.ed.body, [...all]);
		this.st.list = this.list.filter((x) => !all.has(x.id));
		if (this.draft && all.has(this.draft.id)) this.draft = null;
		if (this.active && all.has(this.active)) this.active = null;
		this.ed.changed();
		this.refresh();
	}

	selectComment(id: string): void {
		const t = this.threadOf(id);
		const r = t?.range ?? commentRange(this.ed.page, id);
		this.active = t?.root.id ?? id;
		if (r) {
			const el = (r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement)?.closest("p,td") as HTMLElement | null;
			el?.scrollIntoView?.({ block: "nearest" });
			if (this.ed.editing) this.ed.body.focus({ preventScroll: true });
			this.ed.select(r.cloneRange());
			this.ed.lastRange = r.cloneRange();
		}
		this.applyActive();
	}

	// ------------------------------------------------------------ drafts

	commitDraft(value: string): void {
		const d = this.draft;
		if (!d) return;
		this.draft = null;
		const text = value.replace(/\s+$/, "");
		if (d.kind === "new") {
			const c = this.byId(d.id);
			if (!c) return;
			if (!text) { this.remove(d.id, false); return; }
			c.paras = text.split(/\r?\n/);
			this.ed.changed();
			this.refresh();
		} else if (d.kind === "edit") this.edit(d.id, text);
		else if (d.kind === "reply") { if (text) this.reply(d.id, text); else this.refresh(); }
	}

	cancelDraft(): void {
		const d = this.draft;
		this.draft = null;
		if (d?.kind === "new") {
			const c = this.byId(d.id);
			if (c && !c.paras.join("").trim()) { this.remove(d.id, false); return; }
		}
		this.refresh();
	}

	openDraft(kind: Draft["kind"], id: string) {
		this.draft = { kind, id };
		this.refresh();
		this.focusDraft();
	}

	focusDraft() {
		const ta = this.panel.querySelector<HTMLTextAreaElement>("textarea.docx-cm-input");
		if (ta) { ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); }
	}

	// ------------------------------------------------------------ rendering

	schedule(full = true) {
		if (this.timer) window.clearTimeout(this.timer);
		this.timer = window.setTimeout(() => { this.timer = null; if (full) this.refresh(); else this.layout(); }, 60);
	}

	refresh() {
		// keep what is being typed in an open text box
		const ta = this.panel.querySelector<HTMLTextAreaElement>("textarea.docx-cm-input");
		const hadFocus = !!ta && ta.ownerDocument.activeElement === ta;
		if (ta && this.draft) this.draft.value = ta.value;
		this.threads = this.computeThreads();
		const key = stateKey(this.list) + "|" + this.visible + "|" + (this.draft ? this.draft.kind + this.draft.id : "") + "|" + this.threads.map((t) => t.root.id + (t.range ? "" : "?")).join(",");
		if (key !== this.renderKey) {
			this.renderKey = key;
			this.render();
			if (hadFocus) this.focusDraft();
		}
		this.updateHighlights();
		this.layout();
	}

	render() {
		const d = this.ed.root.ownerDocument;
		const panel = this.panel;
		panel.textContent = "";
		const n = this.list.length;
		if (this.toggleBtn) {
			this.toggleBtn.title = n ? `${this.visible ? "Hide" : "Show"} comments (${n})` : "No comments";
			this.toggleBtn.setAttribute("aria-label", this.toggleBtn.title);
			this.toggleBtn.classList.toggle("is-active", this.visible && n > 0);
			this.toggleBtn.dataset.count = String(n);
		}
		const show = this.visible && this.threads.length > 0;
		panel.style.display = show ? "" : "none";
		if (!show) return;
		const head = d.createElement("div");
		head.className = "docx-cm-head";
		head.textContent = `Comments (${n})`;
		panel.appendChild(head);
		for (const t of this.threads) {
			const th = d.createElement("div");
			th.className = "docx-cm-thread";
			th.dataset.id = t.root.id;
			if (t.root.done) th.classList.add("is-resolved");
			if (!t.range) th.classList.add("is-unanchored");
			if (this.active === t.root.id) th.classList.add("is-active");
			th.appendChild(this.item(t.root, true));
			if (t.replies.length) {
				const reps = d.createElement("div");
				reps.className = "docx-cm-replies";
				for (const r of t.replies) reps.appendChild(this.item(r, false));
				th.appendChild(reps);
			}
			if (this.draft?.kind === "reply" && this.draft.id === t.root.id) th.appendChild(this.editorBox("Reply", this.draft.value ?? ""));
			panel.appendChild(th);
		}
	}

	item(c: CommentRec, isRoot: boolean): HTMLElement {
		const d = this.ed.root.ownerDocument;
		const it = d.createElement("div");
		it.className = "docx-cm-item";
		it.dataset.cid = c.id;
		const meta = d.createElement("div");
		meta.className = "docx-cm-meta";
		const au = d.createElement("span"); au.className = "docx-cm-author"; au.textContent = c.author || "Unknown";
		const dt = d.createElement("span"); dt.className = "docx-cm-date"; dt.textContent = fmtDate(c.date);
		meta.append(au, dt);
		if (isRoot && c.done) { const rs = d.createElement("span"); rs.className = "docx-cm-badge"; rs.textContent = "Resolved"; meta.appendChild(rs); }
		it.appendChild(meta);
		if (this.draft && this.draft.id === c.id && (this.draft.kind === "edit" || this.draft.kind === "new")) {
			it.appendChild(this.editorBox(this.draft.kind === "new" ? "Comment" : "Save", this.draft.value ?? c.paras.join("\n")));
			return it;
		}
		const body = d.createElement("div");
		body.className = "docx-cm-text";
		for (const p of c.paras) { const pe = d.createElement("p"); pe.textContent = p; body.appendChild(pe); }
		it.appendChild(body);
		const acts = d.createElement("div");
		acts.className = "docx-cm-actions";
		const act = (key: string, label: string, fn: () => void) => {
			const b = d.createElement("button");
			b.className = "docx-cm-act";
			b.dataset.act = key;
			b.textContent = label;
			b.addEventListener("mousedown", (e) => e.preventDefault());
			b.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); fn(); });
			acts.appendChild(b);
		};
		if (isRoot) act("reply", "Reply", () => this.openDraft("reply", c.id));
		act("edit", "Edit", () => this.openDraft("edit", c.id));
		if (isRoot) act(c.done ? "reopen" : "resolve", c.done ? "Reopen" : "Resolve", () => this.resolve(c.id, !c.done));
		act("delete", "Delete", () => this.remove(c.id));
		it.appendChild(acts);
		return it;
	}

	editorBox(okLabel: string, value: string): HTMLElement {
		const d = this.ed.root.ownerDocument;
		const box = d.createElement("div");
		box.className = "docx-cm-editor";
		const ta = d.createElement("textarea");
		ta.className = "docx-cm-input";
		ta.rows = 3;
		ta.value = value;
		ta.placeholder = okLabel === "Reply" ? "Write a reply" : "Write a comment";
		ta.addEventListener("keydown", (e) => {
			if (e.key === "Enter" && (e.metaKey || e.ctrlKey)) { e.preventDefault(); this.commitDraft(ta.value); }
			else if (e.key === "Escape") { e.preventDefault(); this.cancelDraft(); }
		});
		ta.addEventListener("input", () => this.schedule(false));
		const row = d.createElement("div");
		row.className = "docx-cm-editor-actions";
		const ok = d.createElement("button");
		ok.className = "mod-cta docx-cm-ok"; ok.dataset.act = "ok"; ok.textContent = okLabel === "Save" ? "Save" : okLabel === "Reply" ? "Reply" : "Comment";
		ok.addEventListener("click", (e) => { e.preventDefault(); this.commitDraft(ta.value); });
		const cancel = d.createElement("button");
		cancel.className = "docx-cm-cancel"; cancel.dataset.act = "cancel"; cancel.textContent = "Cancel";
		cancel.addEventListener("click", (e) => { e.preventDefault(); this.cancelDraft(); });
		row.append(ok, cancel);
		box.append(ta, row);
		return box;
	}

	updateHighlights() {
		const set: HlSet = { open: [], resolved: [], active: [] };
		if (this.visible) {
			for (const t of this.threads) {
				if (!t.range || t.range.collapsed) continue;
				(t.root.done ? set.resolved : set.open).push(t.range);
				if (this.active === t.root.id) set.active.push(t.range);
			}
		}
		registry.set(this, set);
		publishHighlights();
	}

	applyActive() {
		this.panel.querySelectorAll<HTMLElement>(".docx-cm-thread").forEach((th) => th.classList.toggle("is-active", th.dataset.id === this.active));
		this.updateHighlights();
		if (this.mode === "margin") this.layout();
	}

	onSelection() {
		const sel = this.ed.root.ownerDocument.getSelection();
		if (!sel || !sel.rangeCount) return;
		const node = sel.anchorNode;
		if (!node || !this.ed.body.contains(node)) return;
		let best: Thread | null = null;
		for (const t of this.threads) {
			const r = t.range;
			if (!r || r.collapsed) continue;
			try { if (r.comparePoint(node, sel.anchorOffset) !== 0) continue; } catch { continue; }
			if (!best || (best.range && best.range.compareBoundaryPoints(Range.START_TO_START, r) <= 0)) best = t;
		}
		const id = best?.root.id ?? null;
		if (id !== this.active) { this.active = id; this.applyActive(); }
	}

	layout() {
		const ed = this.ed;
		const sc = ed.scroller;
		const has = this.visible && this.threads.length > 0;
		const fit = ed.zoom === "fit";
		const pageW = ed.page.getBoundingClientRect().width;
		const wide = has && sc.clientWidth > 0 && (fit ? sc.clientWidth - PANEL_W - 48 >= 560 : sc.clientWidth >= pageW + PANEL_W + 48);
		this.mode = wide ? "margin" : "list";
		const reserve = wide && fit ? PANEL_W + 16 : 0;
		if (ed.fitReserve !== reserve) { ed.fitReserve = reserve; ed.applyZoom(); }
		sc.classList.toggle("docx-cm-margin", wide);
		this.panel.classList.toggle("is-margin", wide);
		this.panel.classList.toggle("is-list", !wide);
		const ths = Array.from(this.panel.querySelectorAll<HTMLElement>(".docx-cm-thread"));
		if (!wide) { ths.forEach((t) => (t.style.top = "")); this.panel.style.minHeight = ""; return; }
		const top0 = this.panel.getBoundingClientRect().top;
		let floor = 0;
		for (const th of ths) {
			const t = this.threads.find((x) => x.root.id === th.dataset.id);
			let want = floor;
			if (t?.range) want = Math.max(0, anchorTop(t.range) - top0);
			const top = Math.max(want, floor);
			th.style.top = top + "px";
			floor = top + th.offsetHeight + 8;
		}
		this.panel.style.minHeight = floor + "px";
	}
}

function anchorTop(r: Range): number {
	const rects = r.getClientRects();
	for (const x of Array.from(rects)) if (x.height > 0) return x.top;
	const n = r.startContainer;
	const el = (n.nodeType === 1 ? (n as Element) : n.parentElement)?.closest("p,td,div") as HTMLElement | null;
	return el ? el.getBoundingClientRect().top : 0;
}

editorFeatures.push({
	name: "comments",
	attach(ed) {
		const st = getState(ed.doc);
		if (!st) return;
		const ui = new CommentsUI(ed, st);
		ed.doc.ext.commentsUi = ui;
		return ui.attach();
	},
});
