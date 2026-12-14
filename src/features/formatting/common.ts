/*
 * Shared helpers for the formatting feature area: XML attribute merging, selection to
 * run spans, caret tests, effective run properties and a small dropdown menu.
 */
import { DocxDocument, RunProps, W, isEl, wKid, setOrdered, runOverrides } from "../../engine";
import type { DocxEditor } from "../../editor";

export const SECT_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];
export const STYLE_ORDER = ["name", "aliases", "basedOn", "next", "link", "autoRedefine", "hidden", "uiPriority", "semiHidden", "unhideWhenUsed", "qFormat", "locked", "personal", "personalCompose", "personalReply", "rsid", "pPr", "rPr", "tblPr", "trPr", "tcPr", "tblStylePr"];

/** Sets (string) or removes (null) attributes on a child element, creating it in schema order when missing. Other attributes are kept. */
export function mergeAttrs(xml: XMLDocument, parent: Element, name: string, order: string[], set: Record<string, string | null>): Element {
	let el = wKid(parent, name);
	if (!el) {
		setOrdered(xml, parent, name, order, {});
		el = wKid(parent, name)!;
	}
	for (const [k, v] of Object.entries(set)) {
		if (v === null) { el.removeAttributeNS(W, k); el.removeAttribute("w:" + k); }
		else el.setAttributeNS(W, "w:" + k, v);
	}
	return el;
}

/** Returns the child element, creating an empty one in schema order when missing. */
export function ensureKid(xml: XMLDocument, parent: Element, name: string, order: string[]): Element {
	return wKid(parent, name) ?? (setOrdered(xml, parent, name, order, {}), wKid(parent, name)!);
}

export function onOffXml(name: string) {
	return (doc: DocxDocument, rPr: Element, v: string) => setOrdered(doc.xml, rPr, name, ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"], v === "1" ? {} : { val: "0" });
}

// ---------------------------------------------------------------- selection

const SKIP = "[data-aid],[data-mid],.docx-header,.docx-footer";

/**
 * Splits text at the range boundaries and isolates every selected text node into its own
 * run span (same logic as DocxDocument.toggleFormat). Returns the spans and text nodes.
 */
export function runSpansIn(doc: DocxDocument, host: HTMLElement, range: Range): { spans: HTMLElement[]; texts: Text[] } | null {
	if (range.collapsed || !host.contains(range.commonAncestorContainer)) return null;
	const d = host.ownerDocument;
	let sNode: Node = range.startContainer, sOff = range.startOffset;
	let eNode: Node = range.endContainer, eOff = range.endOffset;
	if (eNode.nodeType === 3 && eOff > 0 && eOff < (eNode as Text).length) (eNode as Text).splitText(eOff);
	if (sNode.nodeType === 3 && sOff > 0 && sOff < (sNode as Text).length) {
		const nn = (sNode as Text).splitText(sOff);
		if (eNode === sNode) { eNode = nn; eOff = eOff - sOff; }
		sNode = nn; sOff = 0;
	}
	const r2 = d.createRange();
	if (sNode.nodeType === 3) r2.setStart(sNode, sOff >= (sNode as Text).length ? (sNode as Text).length : 0); else r2.setStart(sNode, sOff);
	if (eNode.nodeType === 3) r2.setEnd(eNode, eOff <= 0 ? 0 : (eNode as Text).length); else r2.setEnd(eNode, eOff);
	const texts: Text[] = [];
	const tw = d.createTreeWalker(host, 4);
	for (let n = tw.nextNode(); n; n = tw.nextNode()) {
		const t = n as Text;
		if (!t.length || !r2.intersectsNode(t)) continue;
		if (t === sNode && r2.startOffset >= t.length && r2.startContainer === t) continue;
		if (t === eNode && r2.endOffset === 0 && r2.endContainer === t) continue;
		const pe = t.parentElement;
		if (!pe || pe.closest(SKIP)) continue;
		if (!pe.closest("p,div.docx-cell,.docx-body")) continue;
		if (!t.nodeValue || !t.nodeValue.replace(/[\n\r]/g, "").length) continue;
		texts.push(t);
	}
	if (!texts.length) return null;
	return { spans: texts.map((t) => doc.isolate(t)), texts };
}

const WORDCH = /[\p{L}\p{N}_'’]/u;
const HAN = /[⺀-鿿豈-﫿＀-￯]/;

/** For a collapsed caret strictly inside a Latin word, the range covering that word (within one text node). */
export function wordRange(range: Range): Range | null {
	if (!range.collapsed || range.startContainer.nodeType !== 3) return null;
	const t = range.startContainer as Text;
	const s = t.nodeValue ?? "";
	const o = range.startOffset;
	const isW = (ch: string | undefined) => !!ch && WORDCH.test(ch) && !HAN.test(ch);
	if (!isW(s[o - 1]) || !isW(s[o])) return null;
	let a = o, b = o;
	while (a > 0 && isW(s[a - 1])) a--;
	while (b < s.length && isW(s[b])) b++;
	const r = t.ownerDocument.createRange();
	r.setStart(t, a); r.setEnd(t, b);
	return r;
}

export function isCjkChar(ch: string | undefined): boolean {
	return !!ch && HAN.test(ch);
}

/** The character just before the caret (or after it at the start of a text node). */
export function charAtCaret(range: Range | null): string | undefined {
	if (!range) return undefined;
	const n = range.startContainer;
	if (n.nodeType === 3) {
		const s = n.nodeValue ?? "";
		return s[range.startOffset - 1] ?? s[range.startOffset];
	}
	return undefined;
}

export function paraOf(node: Node | null): HTMLElement | null {
	const el = !node ? null : node.nodeType === 1 ? (node as Element) : node.parentElement;
	return el?.closest<HTMLElement>("p") ?? null;
}

function hasContent(frag: DocumentFragment): boolean {
	if ((frag.textContent ?? "").replace(/​/g, "").length) return true;
	return !!frag.querySelector("[data-aid]:not(.docx-field), img");
}

/** True when nothing but markers, fields and placeholders lies between the paragraph start and the caret. */
export function atParaStart(p: HTMLElement, range: Range): boolean {
	const r = p.ownerDocument.createRange();
	r.setStart(p, 0);
	r.setEnd(range.startContainer, range.startOffset);
	return !hasContent(r.cloneContents());
}
export function atParaEnd(p: HTMLElement, range: Range): boolean {
	const r = p.ownerDocument.createRange();
	r.setStart(range.endContainer, range.endOffset);
	r.setEnd(p, p.childNodes.length);
	return !hasContent(r.cloneContents());
}
export function isEmptyPara(p: HTMLElement): boolean {
	const r = p.ownerDocument.createRange();
	r.selectNodeContents(p);
	return !hasContent(r.cloneContents());
}

/** Moves an inline element out of enclosing run spans by splitting them around it. */
export function hoist(el: HTMLElement): void {
	let parent = el.parentElement;
	while (parent && parent.tagName === "SPAN" && parent.dataset.rid !== undefined) {
		const after = parent.cloneNode(false) as HTMLElement;
		while (el.nextSibling) after.appendChild(el.nextSibling);
		parent.parentNode!.insertBefore(el, parent.nextSibling);
		if (after.textContent) parent.parentNode!.insertBefore(after, el.nextSibling);
		if (!parent.textContent && !parent.querySelector("[data-aid],[data-mid],br")) parent.remove();
		parent = el.parentElement;
	}
}

/** Splits paragraph p after `node` (or at a collapsed range); returns the new second paragraph. */
export function splitParagraph(doc: DocxDocument, p: HTMLElement, at: Node | Range): HTMLElement {
	const r = p.ownerDocument.createRange();
	if ((at as Range).startContainer !== undefined) {
		const ar = at as Range;
		r.setStart(ar.startContainer, ar.startOffset);
	} else r.setStartAfter(at as Node);
	r.setEnd(p, p.childNodes.length);
	const frag = r.extractContents();
	const np = p.cloneNode(false) as HTMLElement;
	np.appendChild(frag);
	p.parentNode!.insertBefore(np, p.nextSibling);
	for (const q of [p, np]) {
		q.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { if (!s.childNodes.length || (!s.textContent && !s.querySelector("[data-aid],[data-mid],br,img"))) s.remove(); });
		q.querySelectorAll("br[data-filler]").forEach((b) => b.remove());
		doc.ensureFiller(q);
	}
	delete np.dataset.sectbreak;
	return np;
}

export function caretToStart(ed: DocxEditor, p: HTMLElement): void {
	const tw = p.ownerDocument.createTreeWalker(p, 4);
	let first: Text | null = null;
	for (let n = tw.nextNode(); n; n = tw.nextNode()) if ((n as Text).length && !(n.parentElement?.closest("[data-aid],[data-mid]"))) { first = n as Text; break; }
	const r = p.ownerDocument.createRange();
	if (first) r.setStart(first, 0); else r.setStart(p, 0);
	r.collapse(true);
	focusHost(ed, p);
	ed.select(r);
	ed.lastRange = r.cloneRange();
}

export function focusHost(ed: DocxEditor, node: Node): void {
	const el = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement;
	const host = el?.closest<HTMLElement>("[contenteditable=true]") ?? ed.body;
	if (host.ownerDocument.activeElement !== host) host.focus({ preventScroll: true });
}

// ---------------------------------------------------------------- effective formatting

/** Effective run properties of a run span (style chain + original rPr + overrides). */
export function effOfSpan(doc: DocxDocument, span: HTMLElement): RunProps {
	const p = span.closest<HTMLElement>("[data-pid]") ?? span.closest<HTMLElement>("p,div.docx-cell");
	const base = doc.runProps(span.dataset.rid ? doc.nodes.get(span.dataset.rid) ?? null : null, doc.paraCtxOf(p?.matches("[data-pid]") ? p : null));
	const eff: RunProps = { ...base };
	for (const o of runOverrides) { const v = span.dataset[o.key]; if (v !== undefined) o.css(eff, v); }
	return eff;
}

/** Effective run properties at the caret or selection start. */
export function effAt(doc: DocxDocument, range: Range | null): RunProps {
	if (!range) return { ...doc.styles.docRun };
	let n: Node | null = range.startContainer;
	if (n.nodeType === 1 && n.childNodes[range.startOffset]) n = n.childNodes[range.startOffset];
	const el = n?.nodeType === 1 ? (n as HTMLElement) : n?.parentElement ?? null;
	const span = el?.closest<HTMLElement>("span[data-rid]");
	if (span) return effOfSpan(doc, span);
	const p = paraOf(n);
	// caret beside text in a paragraph without a span: use the nearest preceding run
	if (p) {
		let prev: HTMLElement | null = null;
		p.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { if (n && s.compareDocumentPosition(n) & 4) prev = s; });
		if (prev) return effOfSpan(doc, prev);
		const first = p.querySelector<HTMLElement>("span[data-rid]");
		if (first) return effOfSpan(doc, first);
	}
	return doc.paraCtxOf(p);
}

export function isListPara(p: HTMLElement | null): boolean {
	return !!p && p.dataset.numid !== undefined && p.dataset.numid !== "0";
}

export function editableParas(ed: DocxEditor, range: Range | null): HTMLElement[] {
	return ed.doc.selectedParagraphs(ed.body, range).filter((p) => ed.body.contains(p) && !p.closest("[data-aid],.docx-header,.docx-footer"));
}

/** Twips to a short point label. */
export const ptLabel = (tw: number) => String(Math.round((tw / 20) * 10) / 10);

// ---------------------------------------------------------------- menu

export interface MenuItem { label: string; action?: () => void; checked?: boolean; swatch?: string; cls?: string; title?: string; el?: HTMLElement }

let openMenuEl: HTMLElement | null = null;
let closeOpen: (() => void) | null = null;

export function closeMenu(): void {
	closeOpen?.();
}

/** Opens a dropdown below `anchor`. Items keep the editor selection (mousedown is prevented). */
export function openMenu(ed: DocxEditor, anchor: HTMLElement, items: (MenuItem | "sep" | { heading: string } | { grid: MenuItem[]; cols: number })[], cls = ""): HTMLElement {
	closeMenu();
	const d = ed.root.ownerDocument;
	const m = d.createElement("div");
	m.className = "fmt-menu " + cls;
	m.addEventListener("mousedown", (e) => { if (!(e.target as HTMLElement).closest("input,select")) e.preventDefault(); });
	const mk = (it: MenuItem, inGrid: boolean) => {
		const b = d.createElement("button");
		b.className = (inGrid ? "fmt-swatch" : "fmt-item") + (it.checked ? " is-checked" : "") + (it.cls ? " " + it.cls : "");
		b.type = "button";
		b.title = it.title ?? it.label;
		b.dataset.label = it.label;
		if (it.swatch !== undefined) {
			const s = d.createElement("span");
			s.className = "fmt-sw";
			s.style.background = it.swatch;
			b.appendChild(s);
		}
		if (!inGrid) { const t = d.createElement("span"); t.textContent = it.label; b.appendChild(t); }
		b.addEventListener("click", (e) => { e.preventDefault(); closeMenu(); it.action?.(); });
		return b;
	};
	for (const it of items) {
		if (it === "sep") { const s = d.createElement("div"); s.className = "fmt-sep"; m.appendChild(s); continue; }
		if ("heading" in it) { const h = d.createElement("div"); h.className = "fmt-heading"; h.textContent = it.heading; m.appendChild(h); continue; }
		if ("grid" in it) {
			const g = d.createElement("div");
			g.className = "fmt-grid";
			g.style.gridTemplateColumns = `repeat(${it.cols}, 20px)`;
			for (const x of it.grid) g.appendChild(mk(x, true));
			m.appendChild(g);
			continue;
		}
		if (it.el) { m.appendChild(it.el); continue; }
		m.appendChild(mk(it, false));
	}
	ed.root.appendChild(m);
	const ar = anchor.getBoundingClientRect();
	m.style.left = Math.max(4, Math.min(ar.left, (d.defaultView?.innerWidth ?? 1000) - m.offsetWidth - 8)) + "px";
	m.style.top = ar.bottom + 2 + "px";
	const onDown = (e: MouseEvent) => { if (!m.contains(e.target as Node) && !anchor.contains(e.target as Node)) closeMenu(); };
	const onKey = (e: KeyboardEvent) => { if (e.key === "Escape") { e.stopPropagation(); closeMenu(); } };
	d.addEventListener("mousedown", onDown, true);
	d.addEventListener("keydown", onKey, true);
	openMenuEl = m;
	closeOpen = () => {
		d.removeEventListener("mousedown", onDown, true);
		d.removeEventListener("keydown", onKey, true);
		m.remove();
		if (openMenuEl === m) { openMenuEl = null; closeOpen = null; }
	};
	return m;
}

export function isOpen(): boolean { return !!openMenuEl; }

export function elKids(el: Element): Element[] {
	return Array.from(el.childNodes).filter(isEl) as Element[];
}

/** Asks the formatting toolbar (if attached) to reflect the caret again. */
export function refreshUi(ed: DocxEditor): void {
	(ed.doc.ext.fmtRefresh as (() => void) | undefined)?.();
}
