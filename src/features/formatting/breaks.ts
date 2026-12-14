/*
 * Page breaks (a new atomic w:r with w:br type="page") and section breaks (data-fsect on
 * the paragraph that ends the section). A section break copies the properties of the
 * section it splits into the paragraph's pPr; the requested break type (next page /
 * continuous) is written into the following section's w:type at save, as Word does.
 */
import { DocxDocument, W, isW, wKid, wAttr, paraOverrides, extensions, setOrdered, PPR_ORDER } from "../../engine";
import type { DocxEditor } from "../../editor";
import { SECT_ORDER, hoist, paraOf, splitParagraph, caretToStart, refreshUi } from "./common";

interface SectEntry { el: Element; nextType: string | null }
function store(doc: DocxDocument): Map<string, SectEntry> {
	let m = doc.ext.fmtSect as Map<string, SectEntry> | undefined;
	if (!m) { m = new Map(); doc.ext.fmtSect = m; }
	return m;
}
let seq = 0;
function addEntry(doc: DocxDocument, el: Element, nextType: string | null): string {
	const id = "s" + (++seq).toString(36) + Date.now().toString(36).slice(-4);
	store(doc).set(id, { el: el.cloneNode(true) as Element, nextType });
	return id;
}

paraOverrides.push({
	key: "fsect",
	xml: (doc, pPr, v) => {
		const old = wKid(pPr, "sectPr");
		if (v === "none") { if (old) pPr.removeChild(old); return; }
		const e = store(doc).get(v);
		if (!e) return;
		const el = doc.xml.importNode(e.el, true) as Element;
		if (old) { pPr.replaceChild(el, old); return; }
		const idx = PPR_ORDER.indexOf("sectPr");
		let before: Node | null = null;
		for (let c = pPr.firstChild; c; c = c.nextSibling) if (isW(c) && PPR_ORDER.indexOf(c.localName) > idx) { before = c; break; }
		pPr.insertBefore(el, before);
	},
});

/** Section-ending paragraphs of the body, in order, with the sectPr each carries. */
export function sections(doc: DocxDocument, body: HTMLElement): { p: HTMLElement; el: Element; nextType: string | null }[] {
	const out: { p: HTMLElement; el: Element; nextType: string | null }[] = [];
	const seen = new Set<string>();
	const st = store(doc);
	for (const c of Array.from(body.children)) {
		if (c.tagName !== "P") continue;
		const p = c as HTMLElement;
		const pid = p.dataset.pid;
		const first = !!pid && !seen.has(pid);
		if (pid) seen.add(pid);
		const v = p.dataset.fsect;
		if (v !== undefined) {
			if (v === "none") continue;
			const e = st.get(v);
			if (e) out.push({ p, el: e.el, nextType: e.nextType });
			continue;
		}
		if (!first) continue;
		const x = doc.nodes.get(pid!);
		const s = wKid(wKid(x ?? null, "pPr"), "sectPr");
		if (s) out.push({ p, el: s, nextType: null });
	}
	return out;
}

const LABEL: Record<string, string> = { nextPage: "Next page", continuous: "Continuous", evenPage: "Even page", oddPage: "Odd page", nextColumn: "Next column" };

/** Draws section break markers (data-sectbreak on the paragraph, shown by CSS; not part of the content). */
export function markSections(doc: DocxDocument, body: HTMLElement): void {
	const list = sections(doc, body);
	const marked = new Set(list.map((s) => s.p));
	body.querySelectorAll<HTMLElement>(":scope > p[data-sectbreak]").forEach((p) => { if (!marked.has(p)) delete p.dataset.sectbreak; });
	list.forEach((s, i) => {
		const nextEl = list[i + 1]?.el ?? doc.finalSect;
		const t = s.nextType ?? wAttr(wKid(nextEl, "type"), "val") ?? "nextPage";
		const label = LABEL[t] ?? t;
		if (s.p.dataset.sectbreak !== label) s.p.dataset.sectbreak = label;
	});
}

extensions.push({
	name: "formatting-breaks",
	afterRender(doc, _page, body) { markSections(doc, body); },
	afterReconcile(doc, host) {
		// write the requested break type into the section that follows each new break; types
		// written by an earlier save are first put back, so an undone break leaves no trace
		const st = store(doc);
		let orig = doc.ext.fmtSectTypes as Map<Element, string | null> | undefined;
		if (!orig) { orig = new Map(); doc.ext.fmtSectTypes = orig; }
		for (const [el, t] of orig) {
			if (wAttr(wKid(el, "type"), "val") !== t) setOrdered(doc.xml, el, "type", SECT_ORDER, t === null ? null : { val: t });
		}
		host.querySelectorAll<HTMLElement>("p[data-fsect]").forEach((p) => {
			const e = st.get(p.dataset.fsect!);
			if (!e || !e.nextType || !p.dataset.pid) return;
			const x = doc.nodes.get(p.dataset.pid);
			if (!x || x.parentNode !== doc.body) return;
			let target: Element | null = null;
			for (let s = x.nextSibling; s && !target; s = s.nextSibling) {
				if (isW(s, "p")) target = wKid(wKid(s, "pPr"), "sectPr");
				else if (isW(s, "sectPr")) target = s;
			}
			if (!target) return;
			if (!orig!.has(target)) orig!.set(target, wAttr(wKid(target, "type"), "val"));
			if (wAttr(wKid(target, "type"), "val") !== e.nextType) setOrdered(doc.xml, target, "type", SECT_ORDER, { val: e.nextType });
		});
	},
});

function caretPara(ed: DocxEditor): { r: Range; p: HTMLElement } | null {
	const r = ed.currentRange();
	if (!r) return null;
	const p = paraOf(r.startContainer);
	if (!p || !ed.body.contains(p)) return null;
	return { r, p };
}

export function insertPageBreak(ed: DocxEditor): boolean {
	if (!ed.editing) return false;
	const c = caretPara(ed);
	if (!c || c.p.parentElement !== ed.body) return false;
	const doc = ed.doc;
	ed.record("break", true);
	const r = c.r.cloneRange();
	if (!r.collapsed) { r.deleteContents(); }
	r.collapse(true);
	const run = doc.xml.createElementNS(W, "w:r");
	const br = doc.xml.createElementNS(W, "w:br");
	br.setAttributeNS(W, "w:type", "page");
	run.appendChild(br);
	const span = doc.h("span", "docx-atomic docx-pagebreak");
	span.contentEditable = "false";
	span.dataset.aid = doc.reg(run);
	const own = sections(doc, ed.body).find((s) => s.p === c.p);
	r.insertNode(span);
	hoist(span);
	const np = splitParagraph(doc, c.p, span);
	if (own) moveSectionEnd(doc, ed.body, c.p, np, own.el);
	doc.refreshParagraph(np);
	caretToStart(ed, np);
	doc.renumber(ed.body);
	markSections(doc, ed.body);
	ed.changed();
	refreshUi(ed);
	return true;
}

/** After splitting a section-ending paragraph p into p + np, keeps the section end on np. */
function moveSectionEnd(doc: DocxDocument, body: HTMLElement, p: HTMLElement, np: HTMLElement, el: Element): void {
	if (np.dataset.fsect === undefined) np.dataset.fsect = addEntry(doc, el, null);
	delete p.dataset.fsect;
	if (sections(doc, body).some((s) => s.p === p)) p.dataset.fsect = "none";
}

/** The sectPr governing paragraph p (the first section end at or after p, else the final one). */
export function sectionOf(doc: DocxDocument, body: HTMLElement, p: HTMLElement): Element | null {
	const list = sections(doc, body);
	for (const s of list) if (s.p === p || (p.compareDocumentPosition(s.p) & 4)) return s.el;
	return doc.finalSect;
}

export function insertSectionBreak(ed: DocxEditor, type: "nextPage" | "continuous"): boolean {
	if (!ed.editing) return false;
	const c = caretPara(ed);
	if (!c || c.p.parentElement !== ed.body) return false;
	const doc = ed.doc;
	const cur = sectionOf(doc, ed.body, c.p);
	if (!cur) return false;
	ed.record("break", true);
	const own = sections(doc, ed.body).find((s) => s.p === c.p);
	const r = c.r.cloneRange();
	if (!r.collapsed) r.deleteContents();
	r.collapse(true);
	const np = splitParagraph(doc, c.p, r);
	// the original section end (if p had one) moves to the second half
	if (own && np.dataset.fsect === undefined) np.dataset.fsect = addEntry(doc, own.el, null);
	c.p.dataset.fsect = addEntry(doc, cur, type);
	doc.refreshParagraph(c.p);
	doc.refreshParagraph(np);
	caretToStart(ed, np);
	doc.renumber(ed.body);
	markSections(doc, ed.body);
	ed.changed();
	refreshUi(ed);
	return true;
}

export function hasSectionBreak(ed: DocxEditor, p: HTMLElement | null): boolean {
	return !!p && p.dataset.sectbreak !== undefined;
}

export function removeSectionBreak(ed: DocxEditor): boolean {
	if (!ed.editing) return false;
	const c = caretPara(ed);
	if (!c || !hasSectionBreak(ed, c.p)) return false;
	const doc = ed.doc;
	ed.record("break", true);
	const p = c.p;
	delete p.dataset.fsect;
	if (sections(doc, ed.body).some((s) => s.p === p)) p.dataset.fsect = "none";
	markSections(doc, ed.body);
	ed.changed();
	refreshUi(ed);
	return true;
}
