/*
 * Shared helpers for the text editing tools (find and replace, rich paste, pending
 * formatting, clear formatting, format painter, insert symbol).
 */
import type { DocxDocument, RunProps, RunCssCtx } from "../../engine";
import { runOverrides } from "../../engine";
import type { DocxEditor } from "../../editor";

export const ZWSP = "​";

/** Keys of every registered run override (data-<key> on run spans). */
export function overrideKeys(): string[] {
	return runOverrides.map((o) => o.key);
}

/** Removes every run override attribute from a span. */
export function clearOverrides(span: HTMLElement): void {
	for (const k of overrideKeys()) delete span.dataset[k];
}

/** Replaces the displayed base props of a span inside a run override's css(). */
export function resetBase(eff: RunProps, ctx: RunCssCtx | undefined, base: RunProps): void {
	for (const k of Object.keys(eff)) delete (eff as Record<string, unknown>)[k];
	Object.assign(eff, base);
	if (ctx) ctx.doc.setEffective(ctx.span, base);
}

/** The run span whose formatting applies at a collapsed caret (Word uses the character before). */
export function runAtCaret(r: Range | null): HTMLElement | null {
	if (!r) return null;
	const n = r.startContainer;
	const el = n.nodeType === 1 ? (n as HTMLElement) : n.parentElement;
	const own = el?.closest<HTMLElement>("span[data-rid]");
	if (own) return own;
	const p = el?.closest<HTMLElement>("p");
	if (!p) return null;
	let prev: HTMLElement | null = null, next: HTMLElement | null = null;
	const probe = n.ownerDocument!.createRange();
	probe.setStart(r.startContainer, r.startOffset);
	p.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => {
		if (s.closest("[data-aid]")) return;
		// -1: the span starts before the caret, 0 or 1: at or after it
		if (probe.comparePoint(s, 0) < 0) prev = s; else if (!next) next = s;
	});
	return (prev as HTMLElement | null) ?? (next as HTMLElement | null);
}

/**
 * Text nodes covered by a non collapsed range, each isolated into its own run span
 * (the same splitting rules as DocxDocument.toggleFormat). Returns the spans and the
 * range over them.
 */
export function isolateRange(doc: DocxDocument, host: HTMLElement, range: Range): { spans: HTMLElement[]; out: Range } | null {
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
		if (!pe || pe.closest("[data-aid],[data-mid],.docx-header,.docx-footer")) continue;
		if (!pe.closest("p,div.docx-cell,.docx-body")) continue;
		if (!t.nodeValue || !t.nodeValue.replace(/[\n\r]/g, "").length) continue;
		texts.push(t);
	}
	if (!texts.length) return null;
	const spans = texts.map((t) => doc.isolate(t));
	const out = d.createRange();
	out.setStart(texts[0], 0);
	out.setEnd(texts[texts.length - 1], texts[texts.length - 1].length);
	return { spans, out };
}

/** Per editor state shared between the tools (exposed for plugin commands and tests). */
export interface TextTools {
	openFind(replace: boolean): void;
	closeFind(): void;
	clearFormatting(): void;
	startPainter(sticky: boolean): void;
	openSymbols(): void;
	insertSymbol(ch: string): void;
}
export const tools = new WeakMap<DocxEditor, Partial<TextTools>>();
export function toolsOf(ed: DocxEditor): Partial<TextTools> {
	let t = tools.get(ed);
	if (!t) { t = {}; tools.set(ed, t); }
	return t;
}

/** The shared toolbar group for these tools (created once per editor). */
const groups = new WeakMap<DocxEditor, HTMLElement>();
export function toolGroup(ed: DocxEditor): HTMLElement {
	let g = groups.get(ed);
	if (!g || !g.isConnected) { g = ed.group("docx-text-tools", { tab: "home", order: 40 }); groups.set(ed, g); }
	return g;
}

export const isMacPlatform = typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);

/** Empty inline elements already present under root (they are kept by pruneEmpty). */
export function emptyElements(root: Node): Set<Node> {
	const out = new Set<Node>();
	if (root.nodeType !== 1 && root.nodeType !== 11) return out;
	(root as Element).querySelectorAll("*").forEach((e) => { if (!e.firstChild) out.add(e); });
	return out;
}

/**
 * Removes empty text nodes and inline wrappers that became empty (never atomic or marker
 * elements, never elements listed in `keep`, e.g. an empty hyperlink from the file).
 */
export function pruneEmpty(root: Node, keep?: Set<Node>): void {
	const walk = (n: Node) => {
		for (let c = n.firstChild; c; ) {
			const next = c.nextSibling;
			if (c.nodeType === 3) { if (!(c as Text).length) n.removeChild(c); }
			else if (c.nodeType === 1) {
				const e = c as HTMLElement;
				if (e.dataset.aid === undefined && e.dataset.mid === undefined && e.tagName !== "BR" && !keep?.has(e)) {
					walk(e);
					if (!e.firstChild && (e.tagName === "SPAN" || e.tagName === "A")) n.removeChild(e);
				}
			}
			c = next;
		}
	};
	walk(root);
}

/** True when a paragraph has text, a real line break or an atomic element. */
export function hasContent(p: HTMLElement): boolean {
	if ((p.textContent ?? "").length) return true;
	return !!p.querySelector("[data-aid], br:not([data-filler])");
}

/** Removes placeholder brs and adds one back only where the paragraph needs it. */
export function fixFiller(doc: DocxDocument, p: HTMLElement): void {
	p.querySelectorAll("br[data-filler]").forEach((b) => b.remove());
	doc.ensureFiller(p);
}
