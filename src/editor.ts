/*
 * Editing controller: toolbar, selection, keyboard, undo history, zoom.
 * Independent of Obsidian so it can be driven in a plain browser for testing.
 */
import { DocxDocument, isSafeUrl } from "./engine";
import { SelState, restoreSelection, takeSelection } from "./undo-position";
import { GroupPlacement, Ribbon } from "./ribbon";

export interface EditorHostHooks {
	setIcon(el: HTMLElement, icon: string): void;
	onChange(): void; // content changed (schedule autosave)
	requestSave(): void; // explicit save (Mod+S or button)
	openLink(href: string): void;
	openExternal?: () => void;
	onModeChange?(editing: boolean): void;
}

export interface EditorOptions {
	editing: boolean;
	zoom: number | "fit";
}

/** `sel` is the exact selection (see undo-position.ts); `caret` the character offset fallback. */
export interface Snapshot { html: string; caret: number | null; extra?: unknown[]; sel?: SelState | null; scroll?: [number, number] }

/** Characters after which the next word character starts a new undo step (Word groups typing by word). */
const WORD_BREAK = /[\s.,;:!?()[\]{}"'\u2018\u2019\u201c\u201d\u3000-\u303f\uff01-\uff0f\uff1a-\uff1f]/;

/**
 * Editor features attach after a document is loaded. They can add toolbar groups with
 * `ed.group(cls, { tab, order })` / `ed.button()` (see ribbon.ts for the tabs), listen with
 * `ed.on()`, and intercept input through the
 * handler arrays below (return true to mark the event handled). `attach` may return a
 * cleanup function.
 */
export interface EditorFeature {
	name: string;
	attach(ed: DocxEditor): void | (() => void);
}
export const editorFeatures: EditorFeature[] = [];

const isMac = typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);

export class DocxEditor {
	root: HTMLElement;
	toolbar: HTMLElement;
	/** Tab strip and tab rows of the toolbar (ribbon.ts). */
	ribbon: Ribbon;
	scroller: HTMLElement;
	page: HTMLElement;
	body!: HTMLElement;
	doc!: DocxDocument;
	editing: boolean;
	zoom: number | "fit";
	undoStack: Snapshot[] = [];
	redoStack: Snapshot[] = [];
	lastRecord = 0;
	lastType = "";
	/** Text of the last recorded insertion, for word grouping. */
	lastData = "";
	/** Where the last input left the caret; a different caret at the next keystroke starts a new undo step. */
	typedAt: { node: Node; offset: number } | null = null;
	/** Typing pauses longer than this (ms) start a new undo step. */
	undoPause = 1000;
	compositionFresh = false;
	/** The current typing step already holds a word character (a leading space joins the next word). */
	stepHasWord = false;
	suppress = false;
	composing = false;
	lastRange: Range | null = null;
	renumberTimer: number | null = null;
	ro: ResizeObserver | null = null;
	cleanups: (() => void)[] = [];
	btn: Record<string, HTMLButtonElement> = {};
	styleSelect!: HTMLSelectElement;
	zoomLabel!: HTMLElement;
	statusEl!: HTMLElement;
	/** Checked first on keydown inside the editor; return true when handled (call preventDefault yourself). */
	keyHandlers: ((e: KeyboardEvent) => boolean)[] = [];
	/** Checked first on beforeinput in the body; return true when handled. */
	beforeInputHandlers: ((e: InputEvent) => boolean)[] = [];
	/** Checked first on paste in the body; return true when handled. */
	pasteHandlers: ((e: ClipboardEvent) => boolean)[] = [];
	/** Checked first on drop in the body; return true when handled (default: drops are refused). */
	dropHandlers: ((e: DragEvent) => boolean)[] = [];
	/**
	 * State that lives outside the body HTML (e.g. comments.xml content, page setup kept in
	 * doc.ext) must register here so undo and redo restore it together with the HTML.
	 * `take` returns an immutable copy; `restore` puts it back.
	 */
	snapshotters: { take(): unknown; restore(state: unknown): void }[] = [];
	/** Checked first by format() (toolbar, shortcuts, beforeinput); return true when handled, e.g. at a collapsed caret. */
	formatHandlers: ((key: "b" | "i" | "u" | "s", range: Range | null) => boolean)[] = [];
	/** Called after every content change (typing, formatting, undo). */
	changeListeners: (() => void)[] = [];
	/** Called at the start of every record() (undo snapshot), before the change it precedes. */
	recordListeners: ((type: string, force: boolean) => void)[] = [];
	/** Width in px that features keep free beside the page when zoom is "fit" (e.g. a comment margin). */
	fitReserve = 0;

	constructor(container: HTMLElement, public hooks: EditorHostHooks, opts: EditorOptions) {
		this.editing = opts.editing;
		this.zoom = opts.zoom;
		const d = container.ownerDocument;
		this.root = d.createElement("div");
		this.root.className = "docx-editor";
		this.toolbar = d.createElement("div");
		this.toolbar.className = "docx-toolbar";
		this.scroller = d.createElement("div");
		this.scroller.className = "docx-scroller";
		this.page = d.createElement("div");
		this.page.className = "docx-page";
		this.scroller.appendChild(this.page);
		this.root.append(this.toolbar, this.scroller);
		container.appendChild(this.root);
		this.ribbon = new Ribbon(this);
		this.buildToolbar();
	}

	// ------------------------------------------------------------ setup

	load(doc: DocxDocument): void {
		this.doc = doc;
		this.body = doc.render(this.page);
		this.undoStack = []; this.redoStack = [];
		this.fillStyles();
		this.bindBody();
		this.setEditing(this.editing);
		this.applyZoom();
		for (const f of editorFeatures) {
			try {
				const c = f.attach(this);
				if (c) this.cleanups.push(c);
			} catch (e) { console.error(`[docx-editor] feature ${f.name} failed`, e); }
		}
	}

	destroy(): void {
		for (const c of this.cleanups) c();
		this.cleanups = [];
		this.ro?.disconnect();
		this.ribbon.destroy();
		if (this.renumberTimer) window.clearTimeout(this.renumberTimer);
		this.root.remove();
	}

	on<K extends keyof HTMLElementEventMap>(el: HTMLElement | Document, type: K, fn: (e: HTMLElementEventMap[K]) => void, opts?: AddEventListenerOptions) {
		el.addEventListener(type, fn as EventListener, opts);
		this.cleanups.push(() => el.removeEventListener(type, fn as EventListener, opts));
	}

	button(key: string, icon: string, title: string, fn: () => void, group: HTMLElement): HTMLButtonElement {
		const b = this.root.ownerDocument.createElement("button");
		b.className = "docx-btn clickable-icon";
		b.dataset.key = key;
		b.setAttribute("aria-label", title);
		b.title = title;
		this.hooks.setIcon(b, icon);
		b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the text selection
		// a click on a control of a hidden tab (a script or command clicked it) shows that tab first
		b.addEventListener("click", (e) => { e.preventDefault(); if (!b.offsetParent) this.ribbon.reveal(b); fn(); });
		group.appendChild(b);
		this.btn[key] = b;
		return b;
	}

	/** A toolbar group in a ribbon tab, e.g. `ed.group("my-group", { tab: "insert", order: 30 })`. */
	group(cls = "", place?: GroupPlacement): HTMLElement {
		const g = this.root.ownerDocument.createElement("div");
		g.className = "docx-group " + cls;
		g.setAttribute("role", "group");
		this.ribbon.add(g, place);
		return g;
	}

	buildToolbar() {
		const d = this.root.ownerDocument;
		const g1 = this.group("docx-quick-group", { tab: "quick" });
		this.button("mode", "pencil", "Toggle editing", () => this.setEditing(!this.editing), g1);
		this.button("save", "save", "Save (Mod+S)", () => this.hooks.requestSave(), g1);
		this.button("undo", "undo-2", "Undo (Mod+Z)", () => this.undo(), g1);
		this.button("redo", "redo-2", "Redo (Mod+Shift+Z)", () => this.redo(), g1);

		const gs = this.group("docx-edit-only docx-styles-group", { tab: "home", order: 70 });
		this.styleSelect = d.createElement("select");
		this.styleSelect.className = "docx-style-select dropdown";
		this.styleSelect.title = "Paragraph style";
		this.styleSelect.addEventListener("mousedown", () => this.captureRange());
		this.styleSelect.addEventListener("change", () => this.applyStyle(this.styleSelect.value));
		gs.appendChild(this.styleSelect);
		const g2 = this.group("docx-edit-only docx-bius-group", { tab: "home", order: 20 });
		this.button("b", "bold", "Bold (Mod+B)", () => this.format("b"), g2);
		this.button("i", "italic", "Italic (Mod+I)", () => this.format("i"), g2);
		this.button("u", "underline", "Underline (Mod+U)", () => this.format("u"), g2);
		this.button("s", "strikethrough", "Strikethrough", () => this.format("s"), g2);

		const g3 = this.group("docx-edit-only docx-align-group", { tab: "home", order: 55 });
		this.button("left", "align-left", "Align left", () => this.align("left"), g3);
		this.button("center", "align-center", "Center", () => this.align("center"), g3);
		this.button("right", "align-right", "Align right", () => this.align("right"), g3);
		this.button("both", "align-justify", "Justify", () => this.align("both"), g3);

		const g4 = this.group("docx-zoom-group", { tab: "view", order: 20 });
		this.button("zout", "zoom-out", "Zoom out", () => this.stepZoom(-0.1), g4);
		this.zoomLabel = d.createElement("button");
		this.zoomLabel.className = "docx-zoom-label";
		this.zoomLabel.title = "Fit width";
		this.zoomLabel.addEventListener("click", () => { this.zoom = "fit"; this.applyZoom(); });
		g4.appendChild(this.zoomLabel);
		this.button("zin", "zoom-in", "Zoom in", () => this.stepZoom(0.1), g4);
		if (this.hooks.openExternal) this.button("ext", "external-link", "Open in default app", () => this.hooks.openExternal!(), this.group("docx-app-group", { tab: "view", order: 60 }));

		this.statusEl = d.createElement("div");
		this.statusEl.className = "docx-status";
		this.ribbon.status.appendChild(this.statusEl);
	}

	setStatus(text: string, kind: "" | "dirty" | "error" | "ok" = ""): void {
		this.statusEl.textContent = text;
		this.statusEl.dataset.kind = kind;
	}

	fillStyles() {
		const d = this.root.ownerDocument;
		this.styleSelect.innerHTML = "";
		for (const s of this.doc.paragraphStyles()) {
			const o = d.createElement("option");
			o.value = s.id; o.textContent = s.name;
			this.styleSelect.appendChild(o);
		}
	}

	bindBody() {
		const b = this.body;
		this.on(this.root, "keydown", (e) => this.onKey(e));
		this.on(b, "beforeinput", (e) => this.onBeforeInput(e as InputEvent));
		this.on(b, "input", () => { this.noteTyped(); this.changed(); });
		this.on(b, "paste", (e) => this.onPaste(e));
		this.on(b, "drop", (e) => { if (this.editing && this.dropHandlers.some((h) => h(e))) return; e.preventDefault(); });
		this.on(b, "dragstart", (e) => { if ((e.target as HTMLElement)?.tagName === "IMG") e.preventDefault(); });
		this.on(b, "compositionstart", () => { this.composing = true; this.compositionFresh = true; });
		this.on(b, "compositionend", () => { this.composing = false; this.lastData = " "; this.scheduleRenumber(); });
		this.on(b, "click", (e) => {
			const a = (e.target as HTMLElement)?.closest?.("a[href]") as HTMLAnchorElement | null;
			if (!a) return;
			e.preventDefault();
			const href = a.getAttribute("href") ?? "";
			if (href && !href.startsWith("#") && isSafeUrl(href) && (!this.editing || e.metaKey || e.ctrlKey)) this.hooks.openLink(href);
		});
		this.on(this.root.ownerDocument, "selectionchange", () => {
			const sel = this.root.ownerDocument.getSelection();
			if (!sel || !sel.rangeCount) return;
			const r = sel.getRangeAt(0);
			if (!this.body.contains(r.commonAncestorContainer)) return;
			this.lastRange = r.cloneRange();
			this.updateToolbarState();
		});
	}

	// ------------------------------------------------------------ mode

	setEditing(on: boolean): void {
		if (this.doc?.codec?.readOnly) on = false; // legacy sources open read only
		this.editing = on;
		const v = on ? "true" : "false";
		this.body.contentEditable = v;
		this.body.querySelectorAll<HTMLElement>(".docx-cell[data-editable]").forEach((c) => (c.contentEditable = v));
		this.root.classList.toggle("is-editing", on);
		this.hooks.setIcon(this.btn.mode, on ? "book-open" : "pencil");
		this.btn.mode.title = on ? "Switch to reading" : "Edit document";
		this.btn.mode.setAttribute("aria-label", this.btn.mode.title);
		for (const k of ["undo", "redo"]) this.btn[k].disabled = !on;
		this.btn.mode.disabled = !!this.doc?.codec?.readOnly;
		this.hooks.onModeChange?.(on);
	}

	// ------------------------------------------------------------ input

	mod(e: KeyboardEvent): boolean {
		return isMac ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey;
	}

	onKey(e: KeyboardEvent) {
		for (const h of this.keyHandlers) if (h(e)) return;
		const k = e.key.toLowerCase();
		if (this.mod(e) && k === "s") { e.preventDefault(); e.stopPropagation(); this.hooks.requestSave(); return; }
		if (!this.editing) return;
		const inBody = this.body.contains(e.target as Node);
		if (this.mod(e) && !e.altKey) {
			if (k === "z") { e.preventDefault(); e.stopPropagation(); e.shiftKey ? this.redo() : this.undo(); return; }
			if (k === "y" && !isMac) { e.preventDefault(); e.stopPropagation(); this.redo(); return; }
			if (inBody && (k === "b" || k === "i" || k === "u") && !e.shiftKey) { e.preventDefault(); e.stopPropagation(); this.format(k as "b" | "i" | "u"); return; }
			if (inBody && k === "x" && e.shiftKey) { e.preventDefault(); e.stopPropagation(); this.format("s"); return; }
		}
		if (inBody && e.key === "Tab" && !e.metaKey && !e.ctrlKey && !e.altKey) {
			e.preventDefault(); e.stopPropagation();
			// execCommand fires no beforeinput: record the undo step here, like typed text
			this.record("type", false, "\t");
			this.root.ownerDocument.execCommand("insertText", false, "\t");
		}
	}

	onBeforeInput(e: InputEvent) {
		if (!this.editing) { e.preventDefault(); return; }
		for (const h of this.beforeInputHandlers) if (h(e)) return;
		const t = e.inputType;
		if (t === "historyUndo") { e.preventDefault(); this.undo(); return; }
		if (t === "historyRedo") { e.preventDefault(); this.redo(); return; }
		if (t.startsWith("format")) {
			e.preventDefault();
			const map: Record<string, "b" | "i" | "u" | "s"> = { formatBold: "b", formatItalic: "i", formatUnderline: "u", formatStrikeThrough: "s" };
			if (map[t]) this.format(map[t]);
			return;
		}
		if (t === "insertFromDrop") { e.preventDefault(); return; }
		if (!this.suppress) this.record(t.startsWith("delete") ? "delete" : t === "insertParagraph" || t === "insertLineBreak" ? "break" : "type", false, e.data);
	}

	onPaste(e: ClipboardEvent) {
		if (!this.editing) { e.preventDefault(); return; }
		for (const h of this.pasteHandlers) if (h(e)) return;
		e.preventDefault();
		const text = (e.clipboardData?.getData("text/plain") ?? "").replace(/\r\n?/g, "\n");
		if (!text) return;
		this.record("paste", true);
		this.suppress = true;
		const d = this.root.ownerDocument;
		try {
			text.split("\n").forEach((line, i) => {
				if (i > 0) d.execCommand("insertParagraph");
				if (line) d.execCommand("insertText", false, line);
			});
		} finally { this.suppress = false; }
		this.changed();
	}

	changed() {
		// A feature that inserted text itself (no native input event) leaves the caret where
		// the edit ended; remember it so the next keystroke continues the same undo step.
		this.noteTyped();
		this.hooks.onChange();
		for (const l of this.changeListeners) l();
		this.scheduleRenumber();
	}

	scheduleRenumber() {
		if (this.renumberTimer) window.clearTimeout(this.renumberTimer);
		this.renumberTimer = window.setTimeout(() => {
			this.renumberTimer = null;
			if (!this.composing) this.doc.renumber(this.body);
		}, 250);
	}

	// ------------------------------------------------------------ selection helpers

	currentRange(): Range | null {
		const sel = this.root.ownerDocument.getSelection();
		if (sel && sel.rangeCount) {
			const r = sel.getRangeAt(0);
			if (this.body.contains(r.commonAncestorContainer)) return r;
		}
		return this.lastRange;
	}

	captureRange() {
		const r = this.currentRange();
		if (r) this.lastRange = r.cloneRange();
	}

	select(r: Range | null) {
		if (!r) return;
		const sel = this.root.ownerDocument.getSelection();
		sel?.removeAllRanges();
		sel?.addRange(r);
	}

	updateToolbarState() {
		const r = this.lastRange;
		if (!r) return;
		const node = r.startContainer.nodeType === 1 ? (r.startContainer as HTMLElement) : r.startContainer.parentElement;
		const span = node?.closest<HTMLElement>("span[data-rid]");
		for (const k of ["b", "i", "u", "s"]) {
			const on = span ? (span.dataset["f" + k] ?? span.dataset["e" + k]) === "1" : false;
			this.btn[k].classList.toggle("is-active", on);
		}
		const p = node?.closest<HTMLElement>("p") ?? null;
		const st = this.doc.currentStyle(p);
		if (st) {
			if (![...this.styleSelect.options].some((o) => o.value === st)) {
				const o = this.root.ownerDocument.createElement("option");
				o.value = st; o.textContent = this.doc.styles.name(st);
				this.styleSelect.appendChild(o);
			}
			this.styleSelect.value = st;
		}
		const jc = p ? p.style.textAlign || "left" : "left";
		const map: Record<string, string> = { left: "left", center: "center", right: "right", justify: "both", "": "left" };
		for (const k of ["left", "center", "right", "both"]) this.btn[k].classList.toggle("is-active", map[jc] === k);
	}

	// ------------------------------------------------------------ commands

	format(key: "b" | "i" | "u" | "s"): void {
		if (!this.editing) return;
		const r = this.currentRange();
		for (const h of this.formatHandlers) if (h(key, r)) return;
		if (!r || r.collapsed) return;
		this.record("format", true);
		const out = this.doc.toggleFormat(this.body, r, key);
		if (out) { this.select(out); this.lastRange = out.cloneRange(); this.changed(); this.updateToolbarState(); }
	}

	applyStyle(styleId: string): void {
		if (!this.editing) return;
		const paras = this.doc.selectedParagraphs(this.body, this.lastRange);
		if (!paras.length) return;
		this.record("style", true);
		this.doc.setParagraphStyle(paras, styleId);
		this.doc.renumber(this.body);
		this.body.focus();
		this.select(this.lastRange);
		this.changed();
	}

	align(jc: string): void {
		if (!this.editing) return;
		const paras = this.doc.selectedParagraphs(this.body, this.currentRange());
		if (!paras.length) return;
		this.record("align", true);
		this.doc.setAlignment(paras, jc);
		this.changed();
		this.updateToolbarState();
	}

	// ------------------------------------------------------------ undo

	caret(): number | null {
		const sel = this.root.ownerDocument.getSelection();
		if (!sel || !sel.rangeCount) return null;
		const r = sel.getRangeAt(0);
		if (!this.body.contains(r.startContainer)) return null;
		const pre = this.root.ownerDocument.createRange();
		pre.selectNodeContents(this.body);
		pre.setEnd(r.startContainer, r.startOffset);
		return pre.toString().length;
	}

	setCaret(pos: number | null) {
		if (pos === null) return;
		const tw = this.root.ownerDocument.createTreeWalker(this.body, 4);
		let left = pos;
		for (let n = tw.nextNode(); n; n = tw.nextNode()) {
			const len = (n as Text).length;
			if (left <= len) {
				const r = this.root.ownerDocument.createRange();
				r.setStart(n, left); r.collapse(true);
				this.select(r);
				return;
			}
			left -= len;
		}
	}

	snapshot(): Snapshot {
		return {
			html: this.body.innerHTML, caret: this.caret(), extra: this.snapshotters.map((s) => s.take()),
			sel: takeSelection(this.body, this.root.ownerDocument.getSelection()),
			scroll: [this.scroller.scrollTop, this.scroller.scrollLeft],
		};
	}

	noteTyped() {
		const sel = this.root.ownerDocument.getSelection();
		this.typedAt = sel && sel.rangeCount && sel.focusNode ? { node: sel.focusNode, offset: sel.focusOffset } : null;
	}

	/**
	 * Pushes an undo snapshot when a new step begins. Like Word, typing is grouped by word:
	 * a step starts at the first word character after a space or punctuation, after a pause,
	 * when the caret moved since the last keystroke, on Enter, and on every forced record
	 * (paste, formatting, feature commands). An IME composition is one step.
	 */
	record(type: string, force = false, data?: string | null) {
		for (const l of this.recordListeners) l(type, force);
		const now = Date.now();
		let step = force || type !== this.lastType || type === "break" || now - this.lastRecord > this.undoPause;
		if (!step && (type === "type" || type === "delete")) {
			const sel = this.root.ownerDocument.getSelection();
			if (sel && sel.rangeCount && (!sel.isCollapsed || !this.typedAt || sel.focusNode !== this.typedAt.node || sel.focusOffset !== this.typedAt.offset)) step = true;
		}
		const word = type === "type" && !!data && !WORD_BREAK.test(data[0]);
		if (!step && word && this.stepHasWord && WORD_BREAK.test(this.lastData.slice(-1))) step = true;
		if (this.composing && !force && type === "type") { step = this.compositionFresh; this.compositionFresh = false; }
		if (step) {
			this.undoStack.push(this.snapshot());
			if (this.undoStack.length > 150) this.undoStack.shift();
			this.redoStack = [];
			this.stepHasWord = false;
		}
		if (word) this.stepHasWord = true;
		this.lastRecord = now;
		this.lastType = force ? "" : type;
		this.lastData = data ?? "";
	}

	restore(s: Snapshot) {
		this.snapshotters.forEach((sn, i) => { if (s.extra && i < s.extra.length) sn.restore(s.extra[i]); });
		this.body.innerHTML = s.html;
		this.lastType = "";
		this.lastData = "";
		this.typedAt = null;
		this.lastRange = null;
		this.doc.renumber(this.body);
		if (!s.sel || !restoreSelection(this.body, s.sel)) { this.body.focus(); this.setCaret(s.caret); }
		if (s.scroll) { this.scroller.scrollTop = s.scroll[0]; this.scroller.scrollLeft = s.scroll[1]; }
		this.captureRange();
		this.hooks.onChange();
		for (const l of this.changeListeners) l();
	}

	undo(): void {
		const s = this.undoStack.pop();
		if (!s) return;
		this.redoStack.push(this.snapshot());
		this.restore(s);
	}

	redo(): void {
		const s = this.redoStack.pop();
		if (!s) return;
		this.undoStack.push(this.snapshot());
		this.restore(s);
	}

	// ------------------------------------------------------------ zoom

	stepZoom(delta: number) {
		const cur = typeof this.zoom === "number" ? this.zoom : this.currentFit();
		this.zoom = Math.min(3, Math.max(0.3, Math.round((cur + delta) * 10) / 10));
		this.applyZoom();
	}

	currentFit(): number {
		const avail = this.scroller.clientWidth - 32 - this.fitReserve;
		const w = this.page.offsetWidth || 816;
		return avail > 0 ? Math.min(1.25, Math.max(0.3, avail / w)) : 1;
	}

	applyZoom(): void {
		const z = typeof this.zoom === "number" ? this.zoom : this.currentFit();
		(this.page.style as CSSStyleDeclaration & { zoom: string }).zoom = String(z);
		this.zoomLabel.textContent = Math.round(z * 100) + "%";
		if (this.zoom === "fit" && !this.ro && typeof ResizeObserver !== "undefined") {
			this.ro = new ResizeObserver(() => { if (this.zoom === "fit") this.applyZoom(); });
			this.ro.observe(this.scroller);
		}
	}

	getZoom(): number | "fit" { return this.zoom; }

	// ------------------------------------------------------------ io

	async save(): Promise<ArrayBuffer> {
		return this.doc.save(this.body);
	}
}
