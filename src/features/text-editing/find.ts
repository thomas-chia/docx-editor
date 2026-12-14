/*
 * Find and replace bar. Matches are drawn with the CSS Custom Highlight API, so the
 * paragraph HTML is never touched by searching (no paragraph looks edited, a save after
 * a search is byte identical).
 *
 * Text model: every <p> of the body (table cells included) is split into segments of
 * consecutive text nodes. Atomic elements (images, fields, tracked deletions, unknown
 * XML) and line breaks end a segment, invisible markers (bookmarks, comment ranges) do
 * not. A match lives inside one segment, so it may span runs but never paragraphs.
 */
import type { DocxEditor } from "../../editor";
import { isMacPlatform, toolsOf, pruneEmpty, emptyElements, hasContent } from "./common";

export interface Seg { p: HTMLElement; nodes: Text[]; starts: number[]; text: string }
export interface Match { seg: Seg; start: number; end: number; m: RegExpExecArray }
export interface FindOpts { matchCase: boolean; wholeWord: boolean; regex: boolean }

export function segments(body: HTMLElement): Seg[] {
	const out: Seg[] = [];
	body.querySelectorAll<HTMLElement>("p").forEach((p) => {
		if (p.closest("[data-aid],.docx-header,.docx-footer")) return;
		let cur: Seg = { p, nodes: [], starts: [], text: "" };
		const cut = () => { if (cur.text) out.push(cur); cur = { p, nodes: [], starts: [], text: "" }; };
		const walk = (n: Node) => {
			for (let c = n.firstChild; c; c = c.nextSibling) {
				if (c.nodeType === 3) {
					const t = c as Text;
					if (!t.length) continue;
					cur.nodes.push(t); cur.starts.push(cur.text.length); cur.text += t.data;
					continue;
				}
				if (c.nodeType !== 1) continue;
				const e = c as HTMLElement;
				if (e.dataset.mid !== undefined) continue;
				if (e.tagName === "BR" || e.dataset.aid !== undefined || e.getAttribute("contenteditable") === "false") { cut(); continue; }
				walk(e);
			}
		};
		walk(p);
		cut();
	});
	return out;
}

const CJK = /[⺀-鿿가-힯豈-﫿＀-￯　-〿]|[\uD840-\uD87F][\uDC00-\uDFFF]/;
const WORD = /[\p{L}\p{N}_]/u;
/** Letters and digits outside CJK scripts count as word characters for whole word matching. */
function isWordChar(ch: string | undefined): boolean {
	return !!ch && WORD.test(ch) && !CJK.test(ch);
}
function charBefore(s: string, i: number): string | undefined {
	if (i <= 0) return undefined;
	const c = s.charCodeAt(i - 1);
	if (c >= 0xdc00 && c <= 0xdfff && i >= 2) return s.slice(i - 2, i);
	return s[i - 1];
}
function charAt(s: string, i: number): string | undefined {
	if (i >= s.length) return undefined;
	const c = s.charCodeAt(i);
	if (c >= 0xd800 && c <= 0xdbff) return s.slice(i, i + 2);
	return s[i];
}
function lastChar(s: string): string | undefined { return charBefore(s, s.length); }

export function buildRegex(query: string, o: FindOpts): RegExp | string | null {
	if (!query) return null;
	const flags = "g" + (o.matchCase ? "" : "i");
	const src = o.regex ? query : query.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
	try { return new RegExp(src, flags + "u"); } catch { /* fall back to non unicode */ }
	try { return new RegExp(src, flags); } catch (e) { return String((e as Error).message || "Invalid pattern"); }
}

export function findAll(segs: Seg[], re: RegExp, o: FindOpts, limit = 100000): Match[] {
	const out: Match[] = [];
	for (const seg of segs) {
		re.lastIndex = 0;
		let m: RegExpExecArray | null;
		while ((m = re.exec(seg.text))) {
			const s = m.index, e = s + m[0].length;
			if (e === s) { re.lastIndex = s + 1; continue; }
			if (o.wholeWord) {
				const first = charAt(seg.text, s), last = lastChar(m[0]);
				const okStart = !(isWordChar(first) && isWordChar(charBefore(seg.text, s)));
				const okEnd = !(isWordChar(last) && isWordChar(charAt(seg.text, e)));
				if (!okStart || !okEnd) { re.lastIndex = s + 1; continue; }
			}
			out.push({ seg, start: s, end: e, m });
			if (out.length >= limit) return out;
		}
	}
	return out;
}

function locate(seg: Seg, pos: number, isEnd: boolean): [Text, number] {
	// the node holding character pos (start) or character pos-1 (end)
	let i = 0;
	for (let k = 0; k < seg.nodes.length; k++) {
		const a = seg.starts[k], b = a + seg.nodes[k].length;
		if (isEnd ? pos > a && pos <= b : pos >= a && pos < b) { i = k; break; }
		i = k;
	}
	return [seg.nodes[i], pos - seg.starts[i]];
}

export function rangeOf(mt: Match): Range {
	const r = mt.seg.p.ownerDocument.createRange();
	const [sn, so] = locate(mt.seg, mt.start, false);
	const [en, eo] = locate(mt.seg, mt.end, true);
	r.setStart(sn, so); r.setEnd(en, eo);
	return r;
}

/** Expands $1, $<name>, $& and $$ in a regex replacement. */
export function expand(tpl: string, m: RegExpExecArray): string {
	return tpl.replace(/\$(\$|&|\d{1,2}|<([^>]*)>)/g, (all, tok: string, name?: string) => {
		if (tok === "$") return "$";
		if (tok === "&") return m[0];
		if (name !== undefined) return m.groups?.[name] ?? "";
		let n = parseInt(tok, 10);
		if (n < m.length) return m[n] ?? "";
		// "$12" with only one group means $1 followed by "2"
		if (tok.length === 2) { n = parseInt(tok[0], 10); if (n > 0 && n < m.length) return (m[n] ?? "") + tok[1]; }
		return all;
	});
}

/**
 * Replaces one match in the DOM. The replacement goes into the text node (run) holding
 * the first character of the match; the other runs lose their part. Returns a live range
 * collapsed just after the replacement.
 */
export function replaceMatch(mt: Match, text: string): Range {
	const { seg, start, end } = mt;
	let firstDone = false;
	const after = seg.p.ownerDocument.createRange();
	for (let k = 0; k < seg.nodes.length; k++) {
		const t = seg.nodes[k];
		const a = seg.starts[k], b = a + t.length;
		if (b <= start || a >= end) continue;
		const s = Math.max(start, a) - a, e = Math.min(end, b) - a;
		if (!firstDone) {
			t.data = t.data.slice(0, s) + text + t.data.slice(e);
			after.setStart(t, s + text.length);
			firstDone = true;
		} else t.data = t.data.slice(0, s) + t.data.slice(e);
	}
	after.collapse(true);
	return after;
}

/** Tidies paragraphs after replacing: drops emptied text nodes / runs, keeps a caret placeholder. */
export function tidy(ed: DocxEditor, paras: Set<HTMLElement>, keep?: Set<Node>) {
	for (const p of paras) {
		pruneEmpty(p, keep);
		if (!hasContent(p) && !p.querySelector("br")) ed.doc.ensureFiller(p);
	}
}

// ------------------------------------------------------------------ UI

const HL_ALL = "docx-find";
const HL_CUR = "docx-find-current";

type HighlightCtor = new (...r: Range[]) => { priority: number };
interface HlWindow { CSS?: { highlights?: Map<string, unknown> }; Highlight?: HighlightCtor }

/**
 * The highlight registry is per window and shared by every editor in it (split panes),
 * so each window shows the union of the open find bars' matches.
 */
const barsByWin = new WeakMap<object, Set<FindBar>>();
function repaintWindow(win: HlWindow | null) {
	const reg = win?.CSS?.highlights;
	const H = win?.Highlight;
	if (!win || !reg || !H) return;
	const all: Range[] = [], cur: Range[] = [];
	for (const b of barsByWin.get(win) ?? []) {
		if (!b.open) continue;
		all.push(...b.ranges);
		if (b.cur >= 0 && b.ranges[b.cur]) cur.push(b.ranges[b.cur]);
	}
	if (all.length) reg.set(HL_ALL, new H(...all)); else reg.delete(HL_ALL);
	if (cur.length) { const h = new H(...cur); h.priority = 1; reg.set(HL_CUR, h); } else reg.delete(HL_CUR);
}

export class FindBar {
	el: HTMLElement;
	input: HTMLInputElement;
	rinput: HTMLInputElement;
	count: HTMLElement;
	opts: FindOpts = { matchCase: false, wholeWord: false, regex: false };
	matches: Match[] = [];
	ranges: Range[] = [];
	cur = -1;
	open = false;
	replaceMode = false;
	timer: number | null = null;
	error = "";
	optBtn: Record<string, HTMLButtonElement> = {};
	/** Where searching starts when the query changes: the caret when the bar opened, then the last match navigated to. */
	origin: Range | null = null;

	constructor(public ed: DocxEditor) {
		const d = ed.root.ownerDocument;
		const w = d.defaultView as unknown as object | null;
		if (w) { let set = barsByWin.get(w); if (!set) { set = new Set(); barsByWin.set(w, set); } set.add(this); }
		const el = (this.el = d.createElement("div"));
		el.className = "docx-find-bar";
		el.hidden = true;
		const row1 = d.createElement("div"); row1.className = "docx-find-row";
		const row2 = d.createElement("div"); row2.className = "docx-find-row docx-replace-row";
		this.input = d.createElement("input");
		this.input.type = "text"; this.input.placeholder = "Find"; this.input.className = "docx-find-input";
		this.input.setAttribute("aria-label", "Find");
		this.input.spellcheck = false;
		this.count = d.createElement("span"); this.count.className = "docx-find-count";
		const btn = (label: string, title: string, fn: () => void, icon?: string) => {
			const b = d.createElement("button");
			b.className = "docx-find-btn";
			b.title = title; b.setAttribute("aria-label", title);
			if (icon) ed.hooks.setIcon(b, icon); else b.textContent = label;
			b.addEventListener("mousedown", (e) => e.preventDefault());
			b.addEventListener("click", (e) => { e.preventDefault(); fn(); });
			return b;
		};
		const opt = (key: keyof FindOpts, label: string, title: string) => {
			const b = btn(label, title, () => { this.opts[key] = !this.opts[key]; b.classList.toggle("is-active", this.opts[key]); b.setAttribute("aria-pressed", String(this.opts[key])); this.search(true); });
			b.classList.add("docx-find-opt");
			b.setAttribute("aria-pressed", "false");
			this.optBtn[key] = b;
			return b;
		};
		row1.append(this.input, this.count,
			opt("matchCase", "Aa", "Match case"), opt("wholeWord", "ab", "Whole word"), opt("regex", ".*", "Regular expression"),
			btn("", "Previous match (Shift+Enter)", () => this.step(-1), "arrow-up"),
			btn("", "Next match (Enter)", () => this.step(1), "arrow-down"),
			btn("", "Close (Escape)", () => this.close(), "x"));
		this.optBtn.wholeWord.style.textDecoration = "underline";
		this.rinput = d.createElement("input");
		this.rinput.type = "text"; this.rinput.placeholder = "Replace"; this.rinput.className = "docx-find-input";
		this.rinput.setAttribute("aria-label", "Replace");
		this.rinput.spellcheck = false;
		const rOne = btn("Replace", "Replace this match (Enter)", () => this.replaceCurrent());
		const rAll = btn("All", "Replace all matches", () => this.replaceAll());
		rOne.classList.add("docx-find-text"); rAll.classList.add("docx-find-text");
		row2.append(this.rinput, rOne, rAll);
		el.append(row1, row2);
		ed.root.appendChild(el);
		this.input.addEventListener("input", () => this.search(true));
		el.addEventListener("keydown", (e) => this.onKey(e));
	}

	onKey(e: KeyboardEvent) {
		if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); this.close(); return; }
		if (e.key === "Enter") {
			e.preventDefault(); e.stopPropagation();
			if (e.target === this.rinput && !e.shiftKey) { if (e.altKey || this.ed.mod(e)) this.replaceAll(); else this.replaceCurrent(); return; }
			this.step(e.shiftKey ? -1 : 1);
			return;
		}
		if (this.ed.mod(e) && e.altKey) {
			const k = e.key.toLowerCase();
			if (k === "c" || e.code === "KeyC") { e.preventDefault(); this.optBtn.matchCase.click(); }
			else if (k === "w" || e.code === "KeyW") { e.preventDefault(); this.optBtn.wholeWord.click(); }
			else if (k === "r" || e.code === "KeyR") { e.preventDefault(); this.optBtn.regex.click(); }
		}
	}

	show(replace: boolean) {
		const ed = this.ed;
		const wasOpen = this.open;
		this.open = true;
		this.replaceMode = replace && ed.editing;
		this.el.hidden = false;
		this.el.classList.toggle("is-replace", this.replaceMode);
		this.el.style.top = ed.toolbar.offsetHeight + 6 + "px";
		const r = ed.currentRange();
		const sel = r && !r.collapsed ? r.toString() : "";
		if (sel && sel.length < 200 && !/[\n\r]/.test(sel)) {
			this.input.value = this.opts.regex ? sel.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") : sel;
		}
		this.origin = r ? collapsedStart(r) : null;
		const target = this.replaceMode && wasOpen && this.input.value && ed.root.ownerDocument.activeElement === this.input ? this.rinput : this.input;
		target.focus();
		target.select();
		this.search(false, r);
	}

	/** Closes the bar; `select` moves the caret to the current match (closing from the bar). */
	close(select = true) {
		if (!this.open) return;
		this.open = false;
		this.el.hidden = true;
		const cur = this.cur >= 0 ? this.ranges[this.cur] : null;
		this.clearHighlights();
		const ed = this.ed;
		if (!select) return;
		const host = (cur?.startContainer.parentElement?.closest<HTMLElement>("[contenteditable=true]")) ?? ed.body;
		host.focus({ preventScroll: true });
		if (cur && ed.body.contains(cur.startContainer)) { ed.select(cur); ed.lastRange = cur.cloneRange(); }
		else if (ed.lastRange) ed.select(ed.lastRange);
	}

	get win(): HlWindow | null { return (this.ed.root.ownerDocument.defaultView as unknown as HlWindow) ?? null; }

	clearHighlights() {
		repaintWindow(this.win);
	}

	schedule() {
		if (!this.open) return;
		if (this.timer) window.clearTimeout(this.timer);
		this.timer = window.setTimeout(() => { this.timer = null; this.search(false, null, null, true); }, 150);
	}

	/** Re-runs the search. `fromRange` picks the first match at or after that position. */
	search(reset: boolean, fromRange?: Range | null, afterPos?: Range | null, passive = false) {
		const q = this.input.value;
		const prev = this.cur >= 0 ? this.ranges[this.cur] : null;
		const re = buildRegex(q, this.opts);
		this.error = typeof re === "string" ? re : "";
		this.matches = re instanceof RegExp ? findAll(segments(this.ed.body), re, this.opts) : [];
		this.ranges = this.matches.map(rangeOf);
		const n = this.ranges.length;
		const pick = (pos: Range | null | undefined) => {
			if (!pos) return 0;
			for (let i = 0; i < n; i++) if (this.ranges[i].compareBoundaryPoints(Range.START_TO_START, pos) >= 0) return i;
			return 0;
		};
		if (!n) this.cur = -1;
		else if (afterPos) this.cur = pick(afterPos);
		else if (fromRange) this.cur = pick(collapsedStart(fromRange));
		else if (reset) this.cur = pick(this.origin && this.ed.body.contains(this.origin.startContainer) ? this.origin : null);
		else if (prev && prev.startContainer.isConnected && this.ed.body.contains(prev.startContainer)) this.cur = pick(collapsedStart(prev));
		else this.cur = Math.min(Math.max(this.cur, 0), n - 1);
		if (n && this.cur < 0) this.cur = 0;
		this.paint(!passive);
	}

	paint(scroll: boolean) {
		const n = this.ranges.length;
		this.count.textContent = this.error ? "Invalid pattern" : !this.input.value ? "" : n ? `${this.cur + 1} of ${n}` : "No results";
		this.count.classList.toggle("is-empty", !!this.input.value && !n);
		this.count.title = this.error;
		repaintWindow(this.win);
		if (!n) return;
		if (scroll) { this.reveal(this.ranges[this.cur]); this.ed.lastRange = this.ranges[this.cur].cloneRange(); }
	}

	reveal(r: Range) {
		const sc = this.ed.scroller;
		const rect = r.getBoundingClientRect();
		const box = sc.getBoundingClientRect();
		if (!rect.height && !rect.width) return;
		const top = box.top + this.el.offsetHeight + 12;
		if (rect.top < top || rect.bottom > box.bottom - 12) sc.scrollTop += rect.top - (box.top + box.height / 2);
		if (rect.left < box.left || rect.right > box.right) sc.scrollLeft += rect.left - (box.left + box.width / 2);
	}

	step(d: number) {
		if (this.timer) { window.clearTimeout(this.timer); this.timer = null; this.search(false); }
		const n = this.ranges.length;
		if (!n) return;
		this.cur = (this.cur + d + n) % n;
		this.origin = collapsedStart(this.ranges[this.cur]);
		this.paint(true);
	}

	replacement(mt: Match): string {
		return this.opts.regex ? expand(this.rinput.value, mt.m) : this.rinput.value;
	}

	replaceCurrent() {
		const ed = this.ed;
		if (!ed.editing) return;
		if (this.timer) { window.clearTimeout(this.timer); this.timer = null; this.search(false); }
		const mt = this.matches[this.cur];
		if (!mt) return;
		ed.record("replace", true);
		const keep = emptyElements(mt.seg.p);
		const after = replaceMatch(mt, this.replacement(mt));
		tidy(ed, new Set([mt.seg.p]), keep);
		this.selfChange = true;
		try { ed.changed(); } finally { this.selfChange = false; }
		this.search(false, null, after);
	}

	replaceAll(): number {
		const ed = this.ed;
		if (!ed.editing) return 0;
		if (this.timer) { window.clearTimeout(this.timer); this.timer = null; }
		this.search(false);
		const list = this.matches.slice();
		if (!list.length) return 0;
		ed.record("replace", true);
		const touched = new Set<HTMLElement>();
		const keep = new Set<Node>();
		for (const mt of list) if (!touched.has(mt.seg.p)) { touched.add(mt.seg.p); emptyElements(mt.seg.p).forEach((e) => keep.add(e)); }
		for (let i = list.length - 1; i >= 0; i--) { replaceMatch(list[i], this.replacement(list[i])); touched.add(list[i].seg.p); }
		tidy(ed, touched, keep);
		this.selfChange = true;
		try { ed.changed(); } finally { this.selfChange = false; }
		this.search(false);
		this.count.textContent = `Replaced ${list.length}` + (this.ranges.length ? `, ${this.ranges.length} left` : "");
		return list.length;
	}

	selfChange = false;
}

function collapsedStart(r: Range): Range {
	const c = r.cloneRange();
	c.collapse(true);
	return c;
}

export function attachFind(ed: DocxEditor, button: HTMLButtonElement | null): () => void {
	const bar = new FindBar(ed);
	const t = toolsOf(ed);
	t.openFind = (replace: boolean) => bar.show(replace);
	t.closeFind = () => bar.close();
	(t as { findBar?: FindBar }).findBar = bar;
	ed.keyHandlers.push((e) => {
		const k = e.key.toLowerCase();
		const code = e.code;
		const inBar = bar.el.contains(e.target as Node);
		if (ed.mod(e) && !e.shiftKey && (k === "f" || code === "KeyF")) {
			e.preventDefault(); e.stopPropagation();
			bar.show(e.altKey);
			return true;
		}
		if (!isMacPlatform && ed.mod(e) && !e.shiftKey && !e.altKey && (k === "h" || code === "KeyH")) {
			e.preventDefault(); e.stopPropagation();
			bar.show(true);
			return true;
		}
		if (inBar) {
			// keys typed in the bar stay in the bar (except Mod+S, handled by the editor)
			return !(ed.mod(e) && k === "s");
		}
		if (bar.open && e.key === "Escape" && !e.defaultPrevented) { e.preventDefault(); bar.close(false); return true; }
		return false;
	});
	ed.changeListeners.push(() => { if (!bar.selfChange) bar.schedule(); });
	// in reading mode the page is not editable: make it focusable so Mod+F reaches the editor
	if (ed.scroller.tabIndex < 0 && !ed.scroller.hasAttribute("tabindex")) ed.scroller.tabIndex = -1;
	if (button) button.addEventListener("click", () => bar.show(false));
	return () => {
		bar.open = false;
		const w = ed.root.ownerDocument.defaultView as unknown as object | null;
		if (w) barsByWin.get(w)?.delete(bar);
		bar.clearHighlights(); bar.el.remove(); if (bar.timer) window.clearTimeout(bar.timer);
	};
}
