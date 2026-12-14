/*
 * Headings of a rendered document and navigation inside a DocxView: heading levels from
 * "Heading N" styles or outline levels, scrolling to a heading subpath, selecting a text match.
 * No Obsidian imports (used by the view, the outline, embeds and search).
 */
import { DocxDocument, wAttr, wKid } from "../engine";
import { fold, headingKey } from "./docx-text";

export interface HeadingInfo { el: HTMLElement; level: number; text: string }

function styleLevel(doc: DocxDocument, styleId: string): number | null {
	const name = doc.styles.name(styleId);
	const hm = /^heading\s*(\d)$/i.exec(name.trim());
	if (hm) return parseInt(hm[1], 10) || null;
	for (const s of doc.styles.chain(styleId).reverse()) {
		const hm2 = /^heading\s*(\d)$/i.exec((wAttr(wKid(s, "name"), "val") ?? "").trim());
		if (hm2) return parseInt(hm2[1], 10) || null;
		const ol = wAttr(wKid(wKid(s, "pPr"), "outlineLvl"), "val");
		if (ol !== null) { const v = parseInt(ol, 10); return v >= 0 && v < 9 ? v + 1 : null; }
	}
	return null;
}

/** Heading level (1 to 9) of a rendered paragraph, or null. Follows style changes made in the editor. */
export function headingLevel(doc: DocxDocument, p: HTMLElement): number | null {
	const node = p.dataset.pid ? doc.nodes.get(p.dataset.pid) : undefined;
	if (!p.dataset.fstyle && node) {
		const ol = wAttr(wKid(wKid(node, "pPr"), "outlineLvl"), "val");
		if (ol !== null) { const v = parseInt(ol, 10); return v >= 0 && v < 9 ? v + 1 : null; }
	}
	const styleId = p.dataset.fstyle || p.dataset.style;
	if (styleId) return styleLevel(doc, styleId);
	return p.dataset.level ? parseInt(p.dataset.level, 10) || null : null;
}

/**
 * Paragraphs of the document body in order (tables included), leaving out areas features
 * render inside the body but outside the main text flow (`[data-outside]`, e.g. the notes area).
 */
export function bodyParagraphs(body: HTMLElement): HTMLElement[] {
	return Array.from(body.querySelectorAll<HTMLElement>("p")).filter((p) => !p.closest("[data-outside]"));
}

/** Headings in document order (paragraphs of the body, including those in tables). */
export function headingsOf(doc: DocxDocument, body: HTMLElement): HeadingInfo[] {
	const out: HeadingInfo[] = [];
	for (const p of bodyParagraphs(body)) {
		const text = (p.textContent ?? "").replace(/\s+/g, " ").trim();
		if (!text) continue;
		const level = headingLevel(doc, p);
		if (level) out.push({ el: p, level, text });
	}
	return out;
}

/** Finds the heading a link subpath ("#Heading" or "#Parent#Child") points at. */
export function findHeading(headings: HeadingInfo[], subpath: string): HeadingInfo | null {
	const parts = subpath.replace(/^#/, "").split("#").map((s) => s.trim()).filter(Boolean);
	if (!parts.length || parts[0].startsWith("^")) return null;
	const want = parts.map(headingKey);
	const key = (h: HeadingInfo) => headingKey(h.text);
	// with parents: walk the outline so "#A#B" means B under A
	let from = 0, parentLevel = 0, hit: HeadingInfo | null = null;
	for (let k = 0; k < want.length; k++) {
		hit = null;
		for (let i = from; i < headings.length; i++) {
			if (k > 0 && headings[i].level <= parentLevel) break;
			if (key(headings[i]) === want[k]) { hit = headings[i]; from = i + 1; parentLevel = headings[i].level; break; }
		}
		if (!hit) break;
	}
	if (hit) return hit;
	const last = want[want.length - 1];
	return headings.find((h) => key(h) === last) ?? headings.find((h) => key(h).startsWith(last)) ?? null;
}

/** Top level body children that belong to the section a heading starts (up to the next heading of the same or a higher level). */
export function sectionBlocks(doc: DocxDocument, body: HTMLElement, heading: HTMLElement): HTMLElement[] {
	let top: HTMLElement = heading;
	while (top.parentElement && top.parentElement !== body) top = top.parentElement;
	const level = headingLevel(doc, heading) ?? 1;
	const out: HTMLElement[] = [top];
	for (let n = top.nextElementSibling as HTMLElement | null; n; n = n.nextElementSibling as HTMLElement | null) {
		if (n.dataset.outside !== undefined) break;
		if (n.tagName === "P") { const l = headingLevel(doc, n); if (l && l <= level && (n.textContent ?? "").trim()) break; }
		out.push(n);
	}
	return out;
}

/** A Range over [start, end) of the text of `root`, counting characters of its text nodes. */
export function rangeForOffsets(root: Node, start: number, end: number): Range | null {
	const d = root.ownerDocument ?? (root as Document);
	const tw = d.createTreeWalker(root, 4);
	const r = d.createRange();
	let pos = 0, started = false;
	for (let n = tw.nextNode() as Text | null; n; n = tw.nextNode() as Text | null) {
		const len = n.length;
		if (!started && start <= pos + len && (start < pos + len || end === start)) { r.setStart(n, start - pos); started = true; }
		if (started && end <= pos + len) { r.setEnd(n, end - pos); return r; }
		pos += len;
	}
	return null;
}

/** Locates `query` (or its first term when the phrase is absent) in a paragraph's text. */
export function findInText(text: string, query: string, occurrence = 0): [number, number] | null {
	const t = fold(text);
	const q = fold(query.trim());
	if (!q) return null;
	let i = -1;
	for (let k = 0, from = 0; k <= occurrence; k++) { i = t.indexOf(q, from); if (i === -1) break; from = i + 1; }
	if (i === -1) i = t.indexOf(q);
	if (i !== -1) return [i, i + q.length];
	for (const term of q.split(/\s+/).filter(Boolean)) { const j = t.indexOf(term); if (j !== -1) return [j, j + term.length]; }
	return null;
}

/** Range of a search match: tries paragraph number `block` first, then the whole body (paragraph numbering may have drifted after edits). */
export function matchRange(body: HTMLElement, block: number, query: string, occurrence = 0): Range | null {
	const ps = bodyParagraphs(body);
	const order = ps[block] ? [ps[block], ...ps.slice(block + 1), ...ps.slice(0, block).reverse()] : ps;
	for (const p of order) {
		const hit = findInText(p.textContent ?? "", query, p === ps[block] ? occurrence : 0);
		if (hit) return rangeForOffsets(p, hit[0], hit[1]);
	}
	return null;
}

/** Flashes a range with the CSS Custom Highlight API (no DOM changes, so nothing looks edited). */
export function flashRange(r: Range, name = "docx-nav-match"): void {
	const css = (globalThis as unknown as { CSS?: { highlights?: Map<string, unknown> } }).CSS;
	const H = (globalThis as unknown as { Highlight?: new (...r: Range[]) => unknown }).Highlight;
	if (!css?.highlights || !H) return;
	css.highlights.set(name, new H(r));
	window.setTimeout(() => { if (css.highlights!.get(name)) css.highlights!.delete(name); }, 4000);
}
