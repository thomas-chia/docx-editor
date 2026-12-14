/*
 * Fields. Complex fields (fldChar begin / instrText / separate / result / end) already show
 * their cached result as normal text and hide the instruction runs. This module adds:
 *  * a visible value for PAGE / NUMPAGES / SECTIONPAGES fields that have no cached result,
 *    and live values in headers and footers (PAGE is 1 in the header and the estimated
 *    page count in the footer, which is shown once at the end of the document; NUMPAGES
 *    is estimated from the rendered height of the body);
 *  * empty w:fldSimple fields rendered as atomic spans so an edited paragraph keeps them;
 *  * "Update table of contents": rebuilds the TOC field result from the headings as a DOM
 *    edit (new paragraphs registered with the engine), so undo and redo work. Levels follow
 *    \o (and \t, \u), entries are hyperlinks to _Toc bookmarks when \h is present, page
 *    numbers are estimated from the on screen layout (plain text, omitted with \n).
 */
import { DocxDocument, PPR_ORDER, Part, W, XML_NS, extensions, isW, num, setOrdered, tw2px, wAttr, wKid } from "../../engine";
import { DocxEditor, editorFeatures } from "../../editor";
import { bookmarkHeading } from "./links";
import { styleIdByName, wantStyle, zoomOf } from "./pkg";

interface Frame { instr: string; sep: boolean; result: boolean }
const PAGE_FIELDS = new Set(["PAGE", "NUMPAGES", "SECTIONPAGES"]);

function fieldType(instr: string): string {
	return (instr.trim().split(/\s+/)[0] ?? "").toUpperCase();
}
function isHeaderFooter(part: Part): "header" | "footer" | null {
	const m = /(header|footer)\d*\.xml$/.exec(part.path);
	return m ? (m[1] as "header" | "footer") : null;
}
function stack(doc: DocxDocument): Frame[] {
	let s = doc.ext.objectsFieldStack as Frame[] | undefined;
	if (!s) { s = []; doc.ext.objectsFieldStack = s; }
	return s;
}

/** Fills a value span: PAGE shows a number, page counts use the live estimate. */
function setValue(span: HTMLElement, type: string, where: "header" | "footer" | null) {
	if (type === "PAGE" && where !== "footer") span.textContent = "1";
	else span.classList.add("docx-fv-numpages");
}

extensions.push({
	name: "objects-fields",
	onLoad(doc) { doc.ext.objectsFieldStack = []; },
	afterRender(doc) { doc.ext.objectsFieldStack = []; },
	renderRun(doc, r, out, pc) {
		const st = stack(doc);
		const where = isHeaderFooter(pc.part);
		let isCode = false;
		let show: string | null = null;
		const top0 = st[st.length - 1];
		const hadResult = !!top0?.result;
		for (let c = r.firstChild; c; c = c.nextSibling) {
			if (!isW(c)) continue;
			if (c.localName === "fldChar") {
				isCode = true;
				const t = wAttr(c, "fldCharType");
				if (t === "begin") st.push({ instr: "", sep: false, result: false });
				else if (t === "separate") { const f = st[st.length - 1]; if (f) f.sep = true; }
				else if (t === "end") {
					const f = st.pop();
					if (f && PAGE_FIELDS.has(fieldType(f.instr)) && !f.result) show = fieldType(f.instr);
				}
			} else if (c.localName === "instrText") {
				isCode = true;
				const f = st[st.length - 1];
				if (f && !f.sep) f.instr += c.textContent ?? "";
			} else if (st.length && st[st.length - 1].sep && (c.localName === "t" || c.localName === "drawing")) st[st.length - 1].result = true;
		}
		if (isCode) {
			if (!show) return false;
			const a = doc.h("span", "docx-atomic docx-field docx-fieldval");
			a.contentEditable = "false";
			a.dataset.aid = doc.reg(r);
			doc.applyRunCss(a, doc.runProps(r, pc.run));
			setValue(a, show, where);
			out.appendChild(a);
			return true;
		}
		// result runs of page fields in headers and footers show live values
		const f = st[st.length - 1];
		if (where && f && f === top0 && f.sep && PAGE_FIELDS.has(fieldType(f.instr)) && wKid(r, "t")) {
			if (hadResult) return true; // only the first result run carries the value
			f.result = true;
			const a = doc.h("span", "docx-fieldval");
			doc.applyRunCss(a, doc.runProps(r, pc.run));
			setValue(a, fieldType(f.instr), where);
			out.appendChild(a);
			return true;
		}
		return false;
	},
	renderInline(doc, el, out, pc) {
		if (!isW(el, "fldSimple")) return false;
		const type = fieldType(wAttr(el, "instr") ?? "");
		const where = isHeaderFooter(pc.part);
		const hasResult = Array.from(el.getElementsByTagNameNS(W, "t")).some((t) => t.textContent);
		if (hasResult && !(where && PAGE_FIELDS.has(type))) return false;
		const a = doc.h("span", "docx-atomic docx-field docx-fieldval");
		a.contentEditable = "false";
		a.dataset.aid = doc.reg(el);
		doc.applyRunCss(a, pc.run);
		if (PAGE_FIELDS.has(type)) setValue(a, type, where);
		else if (hasResult) a.textContent = el.textContent ?? "";
		out.appendChild(a);
		return true;
	},
});

// ---------------------------------------------------------------- page estimate

export function pageContentHeight(doc: DocxDocument): number {
	const s = doc.finalSect;
	const sz = wKid(s, "pgSz"), mg = wKid(s, "pgMar");
	let h = num(wAttr(sz, "h")) ?? 15840;
	if (wAttr(sz, "orient") === "landscape") h = Math.min(h, num(wAttr(sz, "w")) ?? h);
	const top = Math.abs(num(wAttr(mg, "top")) ?? 1440), bottom = Math.abs(num(wAttr(mg, "bottom")) ?? 1440);
	return Math.max(200, tw2px(h - top - bottom));
}

/** Real pagination from page view (layout feature), when it is active. */
interface LayoutApi { pageCount(): number | null; pageOf(el: Element): number | null; refresh(): void }
function layoutApi(doc: DocxDocument): LayoutApi | null {
	return (doc.ext.layout as LayoutApi | undefined) ?? null;
}

function estimatePages(ed: DocxEditor): number {
	const real = layoutApi(ed.doc)?.pageCount();
	if (real) return real;
	const h = ed.body.offsetHeight;
	return Math.max(1, Math.ceil(h / pageContentHeight(ed.doc)));
}

// ---------------------------------------------------------------- table of contents

interface TocSwitches { from: number; to: number; links: boolean; pages: boolean; outline: boolean; styles: Map<string, number> }

export function parseToc(instr: string): TocSwitches {
	const o: TocSwitches = { from: 1, to: 3, links: false, pages: true, outline: false, styles: new Map() };
	const m = /\\o\s+"?(\d)\s*-\s*(\d)"?/i.exec(instr);
	if (m) { o.from = parseInt(m[1], 10); o.to = parseInt(m[2], 10); }
	else if (/\\t/i.test(instr) || /\\u/i.test(instr)) { o.from = 1; o.to = 0; }
	o.links = /\\h/i.test(instr);
	o.pages = !/\\n/i.test(instr);
	o.outline = /\\u/i.test(instr);
	const t = /\\t\s+"([^"]*)"/i.exec(instr);
	if (t) {
		const parts = t[1].split(/[,;]/).map((x) => x.trim());
		for (let i = 0; i + 1 < parts.length; i += 2) { const lv = parseInt(parts[i + 1], 10); if (parts[i] && lv) o.styles.set(parts[i].toLowerCase(), lv); }
	}
	return o;
}

interface FieldRuns { begin: Element; sep: Element | null; end: Element; instr: string; codes: Element[] }

/** Field code runs in order: each item is [run, child] for fldChar / instrText children. */
function findTocInRuns(runs: Element[]): FieldRuns | null {
	let depth = 0;
	let cur: { begin: Element; sep: Element | null; instr: string; codes: Element[] } | null = null;
	for (const r of runs) {
		for (let c = r.firstChild; c; c = c.nextSibling) {
			if (!isW(c)) continue;
			if (c.localName === "fldChar") {
				const t = wAttr(c, "fldCharType");
				if (t === "begin") { depth++; if (depth === 1) cur = { begin: r, sep: null, instr: "", codes: [r] }; }
				else if (t === "separate") { if (depth === 1 && cur) { cur.sep = r; if (!cur.codes.includes(r)) cur.codes.push(r); } }
				else if (t === "end") {
					if (depth === 1 && cur && fieldType(cur.instr) === "TOC") return { ...cur, end: r };
					depth = Math.max(0, depth - 1);
					if (depth === 0) cur = null;
				}
			} else if (c.localName === "instrText" && depth === 1 && cur && !cur.sep) {
				cur.instr += c.textContent ?? "";
				if (!cur.codes.includes(r)) cur.codes.push(r);
			}
		}
	}
	return null;
}

function tocStyle(doc: DocxDocument, level: number): string {
	const found = styleIdByName(doc, "toc " + level, "paragraph");
	if (found) return found;
	const based = doc.styles.defaultPara ? `<w:basedOn w:val="${doc.styles.defaultPara}"/><w:next w:val="${doc.styles.defaultPara}"/>` : "";
	const ind = (level - 1) * 220;
	return wantStyle(doc, `<w:style w:type="paragraph" w:styleId="TOC${level}"><w:name w:val="toc ${level}"/>${based}<w:autoRedefine/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/>${ind ? `<w:ind w:left="${ind}"/>` : ""}</w:pPr></w:style>`);
}

interface Entry { text: string; level: number; anchor: string | null; page: number }

function textWidthTw(doc: DocxDocument): number {
	const s = doc.finalSect;
	const sz = wKid(s, "pgSz"), mg = wKid(s, "pgMar");
	let w = num(wAttr(sz, "w")) ?? 12240;
	if (wAttr(sz, "orient") === "landscape") w = Math.max(w, num(wAttr(sz, "h")) ?? w);
	return Math.max(1440, w - (num(wAttr(mg, "left")) ?? 1440) - (num(wAttr(mg, "right")) ?? 1440));
}

function run(doc: DocxDocument, text: string | null, tab = false): Element {
	const r = doc.xml.createElementNS(W, "w:r");
	const rPr = doc.xml.createElementNS(W, "w:rPr");
	rPr.appendChild(doc.xml.createElementNS(W, "w:noProof"));
	if (tab || /^\d+$/.test(text ?? "")) rPr.appendChild(doc.xml.createElementNS(W, "w:webHidden"));
	r.appendChild(rPr);
	if (tab) r.appendChild(doc.xml.createElementNS(W, "w:tab"));
	if (text) {
		const t = doc.xml.createElementNS(W, "w:t");
		t.setAttributeNS(XML_NS, "xml:space", "preserve");
		t.textContent = text;
		r.appendChild(t);
	}
	return r;
}

function entryParagraph(doc: DocxDocument, e: Entry, sw: TocSwitches): Element {
	const p = doc.xml.createElementNS(W, "w:p");
	const pPr = doc.xml.createElementNS(W, "w:pPr");
	setOrdered(doc.xml, pPr, "pStyle", PPR_ORDER, { val: tocStyle(doc, e.level) });
	if (sw.pages) {
		setOrdered(doc.xml, pPr, "tabs", PPR_ORDER, {});
		const tab = doc.xml.createElementNS(W, "w:tab");
		tab.setAttributeNS(W, "w:val", "right");
		tab.setAttributeNS(W, "w:leader", "dot");
		tab.setAttributeNS(W, "w:pos", String(textWidthTw(doc)));
		wKid(pPr, "tabs")!.appendChild(tab);
	}
	p.appendChild(pPr);
	const kids = [run(doc, e.text)];
	if (sw.pages) { kids.push(run(doc, null, true)); kids.push(run(doc, String(e.page))); }
	if (sw.links && e.anchor) {
		const h = doc.xml.createElementNS(W, "w:hyperlink");
		h.setAttributeNS(W, "w:anchor", e.anchor);
		h.setAttributeNS(W, "w:history", "1");
		for (const k of kids) h.appendChild(k);
		p.appendChild(h);
	} else for (const k of kids) p.appendChild(k);
	return p;
}

function messageParagraph(doc: DocxDocument, text: string): Element {
	const p = doc.xml.createElementNS(W, "w:p");
	const r = doc.xml.createElementNS(W, "w:r");
	const rPr = doc.xml.createElementNS(W, "w:rPr");
	rPr.appendChild(doc.xml.createElementNS(W, "w:b"));
	rPr.appendChild(doc.xml.createElementNS(W, "w:bCs"));
	rPr.appendChild(doc.xml.createElementNS(W, "w:noProof"));
	r.appendChild(rPr);
	const t = doc.xml.createElementNS(W, "w:t"); t.textContent = text; r.appendChild(t);
	p.appendChild(r);
	return p;
}

/** Builds the new TOC paragraphs, carrying clones of the field code runs. */
function buildTocParagraphs(doc: DocxDocument, entries: Entry[], sw: TocSwitches, f: { start: Element[]; end: Element; beginOwn: boolean; endOwn: boolean; beginPPr: Element | null; endPPr: Element | null }): Element[] {
	const list = entries.length ? entries.map((e) => entryParagraph(doc, e, sw)) : [messageParagraph(doc, "No table of contents entries found.")];
	const own = (pPr: Element | null, nodes: Element[]) => {
		const p = doc.xml.createElementNS(W, "w:p");
		if (pPr) { const c = pPr.cloneNode(true) as Element; const sect = wKid(c, "sectPr"); if (sect) c.removeChild(sect); p.appendChild(c); }
		for (const n of nodes) p.appendChild(n.cloneNode(true));
		return p;
	};
	if (f.beginOwn) list.unshift(own(f.beginPPr, f.start));
	else {
		const p0 = list[0];
		const after = wKid(p0, "pPr")?.nextSibling ?? p0.firstChild;
		for (const n of f.start) p0.insertBefore(n.cloneNode(true), after);
	}
	if (f.endOwn) list.push(own(f.endPPr, [f.end]));
	else list[list.length - 1].appendChild(f.end.cloneNode(true));
	return list;
}

function visibleText(p: HTMLElement): string {
	let s = "";
	const tw = p.ownerDocument.createTreeWalker(p, 4);
	for (let n = tw.nextNode(); n; n = tw.nextNode()) {
		const e = n.parentElement;
		if (e?.closest(".docx-del, .docx-field, [data-mid], .docx-noteref, .docx-textbox, .docx-object")) continue;
		s += n.nodeValue ?? "";
	}
	return s.replace(/\s+/g, " ").trim();
}

function collectEntries(ed: DocxEditor, sw: TocSwitches, skip: (p: HTMLElement) => boolean): { p: HTMLElement; text: string; level: number }[] {
	const doc = ed.doc;
	const out: { p: HTMLElement; text: string; level: number }[] = [];
	ed.body.querySelectorAll<HTMLElement>("p").forEach((p) => {
		if (p.closest(".docx-notes, [data-aid], .docx-header, .docx-footer") || skip(p)) return;
		let level = 0;
		const lv = parseInt(p.dataset.level ?? "", 10);
		if (lv && lv >= sw.from && lv <= sw.to) level = lv;
		const styleId = doc.currentStyle(p);
		if (!level && styleId && sw.styles.size) level = sw.styles.get(doc.styles.name(styleId).toLowerCase()) ?? sw.styles.get(styleId.toLowerCase()) ?? 0;
		if (!level && sw.outline) {
			const x = p.dataset.pid ? doc.nodes.get(p.dataset.pid) : undefined;
			let ol = num(wAttr(wKid(wKid(x ?? null, "pPr"), "outlineLvl"), "val"));
			if (ol === undefined && styleId) for (const s of doc.styles.chain(styleId)) { const v = num(wAttr(wKid(wKid(s, "pPr"), "outlineLvl"), "val")); if (v !== undefined) ol = v; }
			if (ol !== undefined && ol < 9 && ol + 1 >= sw.from && (sw.to === 0 || ol + 1 <= sw.to)) level = ol + 1;
		}
		if (!level) return;
		const text = ((p.dataset.num ? p.dataset.num.trim() + " " : "") + visibleText(p)).trim();
		if (text) out.push({ p, text, level: Math.min(9, level) });
	});
	return out;
}

function meaningfulXml(nodes: Node[]): boolean {
	for (const n of nodes) {
		if (n.nodeType !== 1) continue;
		const e = n as Element;
		if (e.namespaceURI === W && ["pPr", "bookmarkStart", "bookmarkEnd", "proofErr"].includes(e.localName)) continue;
		if (Array.from(e.getElementsByTagNameNS(W, "t")).some((t) => t.textContent?.trim())) return true;
		if (e.getElementsByTagNameNS(W, "drawing").length || wKid(e, "drawing")) return true;
	}
	return false;
}

function meaningfulDom(nodes: Node[]): boolean {
	for (const n of nodes) {
		if (n.nodeType === 3) { if (n.nodeValue?.trim()) return true; continue; }
		if (n.nodeType !== 1) continue;
		const e = n as HTMLElement;
		if (e.dataset.filler !== undefined || e.dataset.mid !== undefined || e.classList.contains("docx-field")) continue;
		if (e.tagName === "BR") continue;
		if (e.dataset.aid !== undefined) return true;
		if (e.textContent?.trim() || e.querySelector("[data-aid]:not(.docx-field)")) return true;
	}
	return false;
}

/** Top level (paragraph child) nodes strictly before / after `node` inside paragraph `p`. */
function siblingsAround(p: Node, node: Node, before: boolean): Node[] {
	let top = node;
	while (top.parentNode && top.parentNode !== p) top = top.parentNode;
	const out: Node[] = [];
	for (let c = before ? top.previousSibling : top.nextSibling; c; c = before ? c.previousSibling : c.nextSibling) out.push(c);
	// nodes nested in the same wrapper as `node`
	for (let x: Node | null = node; x && x !== top; x = x.parentNode) for (let c = before ? x.previousSibling : x.nextSibling; c; c = before ? c.previousSibling : c.nextSibling) out.push(c);
	return out;
}

export function updateToc(ed: DocxEditor): boolean {
	const doc = ed.doc;
	const body = ed.body;
	const d = ed.root.ownerDocument;
	// 1. find the field: body level atomic blocks (sdt) first, then field runs in paragraphs
	const spans: HTMLElement[] = [];
	const blocks: HTMLElement[] = [];
	body.querySelectorAll<HTMLElement>("[data-aid]").forEach((e) => {
		if (e.closest(".docx-notes")) return;
		const x = doc.nodes.get(e.dataset.aid!);
		if (!x) return;
		if (e.tagName === "DIV" && x.getElementsByTagNameNS(W, "instrText").length) { if (!blocks.some((b) => b.contains(e))) blocks.push(e); }
		else if (isW(x, "r") && (wKid(x, "fldChar") || wKid(x, "instrText")) && !e.parentElement?.closest("[data-aid]")) spans.push(e);
	});
	const spanRuns = spans.map((s) => doc.nodes.get(s.dataset.aid!)!);
	const inline = findTocInRuns(spanRuns);
	let blockHit: { div: HTMLElement; sdt: Element; f: FieldRuns } | null = null;
	for (const b of blocks) {
		const sdt = doc.nodes.get(b.dataset.aid!)!;
		const f = findTocInRuns(Array.from(sdt.getElementsByTagNameNS(W, "r")));
		if (f) { blockHit = { div: b, sdt, f }; break; }
	}
	// choose whichever comes first in the document
	let useBlock = !!blockHit;
	if (blockHit && inline) {
		const s = spans[spanRuns.indexOf(inline.begin)];
		useBlock = !!(blockHit.div.compareDocumentPosition(s) & 4);
	}
	if (!inline && !blockHit) { ed.setStatus("This document has no table of contents", "error"); return false; }
	const f = useBlock ? blockHit!.f : inline!;
	const sw = parseToc(f.instr);
	layoutApi(doc)?.refresh(); // page numbers from the current pagination
	const contentH = pageContentHeight(doc);
	const z = zoomOf(ed.page);
	const bodyTop = body.getBoundingClientRect().top;
	let firstNew: HTMLElement | null = null;

	if (!useBlock) {
		const spanOf = (r: Element) => spans[spanRuns.indexOf(r)];
		const bSpan = spanOf(f.begin), eSpan = spanOf(f.end), sSpan = f.sep ? spanOf(f.sep) : bSpan;
		const pB = bSpan.closest<HTMLElement>("p"), pE = eSpan.closest<HTMLElement>("p");
		if (!pB || !pE || pB.parentElement !== pE.parentElement) { ed.setStatus("This table of contents cannot be updated here", "error"); return false; }
		const region: HTMLElement[] = [];
		for (let c: Element | null = pB; c; c = c.nextElementSibling) { region.push(c as HTMLElement); if (c === pE) break; }
		const entries0 = collectEntries(ed, sw, (p) => region.includes(p) || region.some((r) => r.contains(p)));
		ed.record("toc", true);
		const entries: Entry[] = entries0.map((e) => ({ text: e.text, level: e.level, anchor: sw.links ? bookmarkHeading(ed, e.p, "_Toc") : null, page: layoutApi(doc)?.pageOf(e.p) ?? Math.floor(Math.max(0, (e.p.getBoundingClientRect().top - bodyTop) / z) / contentH) + 1 }));
		const before = meaningfulDom(siblingsAround(pB, bSpan, true));
		const after = meaningfulDom(siblingsAround(pE, eSpan, false));
		const entryAfterSep = meaningfulDom(siblingsAround(pB, sSpan, false).filter((n) => pB !== pE || !(n === eSpan || (n as Element).contains?.(eSpan) || (eSpan.compareDocumentPosition(n) & 4))));
		const entryBeforeEnd = pE !== pB && meaningfulDom(siblingsAround(pE, eSpan, true));
		const codes = f.codes.map((r) => r);
		const xp = (p: HTMLElement) => (p.dataset.pid ? doc.nodes.get(p.dataset.pid) ?? null : null);
		const paras = buildTocParagraphs(doc, entries, sw, { start: codes, end: f.end, beginOwn: !entryAfterSep, endOwn: pE !== pB ? !entryBeforeEnd : false, beginPPr: wKid(xp(pB), "pPr"), endPPr: wKid(xp(pE), "pPr") });
		const frag = d.createElement("div");
		for (const x of paras) doc.renderParagraph(x, frag, doc.mainPart);
		const nodes: HTMLElement[] = Array.from(frag.children) as HTMLElement[];
		if (before) {
			const keep = pB.cloneNode(true) as HTMLElement;
			// drop the field and everything after it from the copy
			const path: number[] = [];
			for (let x: Node = bSpan; x !== pB; x = x.parentNode!) path.unshift(Array.prototype.indexOf.call(x.parentNode!.childNodes, x));
			let target: Node = keep;
			for (const i of path) target = target.childNodes[i];
			for (let x: Node = target; x !== keep; x = x.parentNode!) { while (x.nextSibling) x.parentNode!.removeChild(x.nextSibling); }
			target.parentNode!.removeChild(target);
			doc.ensureFiller(keep);
			nodes.unshift(keep);
		}
		if (after) {
			const keep = pE.cloneNode(true) as HTMLElement;
			const path: number[] = [];
			for (let x: Node = eSpan; x !== pE; x = x.parentNode!) path.unshift(Array.prototype.indexOf.call(x.parentNode!.childNodes, x));
			let target: Node = keep;
			for (const i of path) target = target.childNodes[i];
			for (let x: Node = target; x !== keep; x = x.parentNode!) { while (x.previousSibling) x.parentNode!.removeChild(x.previousSibling); }
			target.parentNode!.removeChild(target);
			// keeps pE's id: reused as pE when it is a different paragraph, else becomes a new w:p with a copy of its pPr
			nodes.push(keep);
		}
		const parent = pB.parentElement!;
		for (const n of nodes) parent.insertBefore(n, pB);
		firstNew = nodes[0] ?? null;
		for (const r of region) r.remove();
	} else {
		const { div, sdt } = blockHit!;
		const content = wKid(sdt, "sdtContent");
		if (!content) return false;
		const top = (n: Element) => { let x: Node = n; while (x.parentNode && x.parentNode !== content) x = x.parentNode; return x as Element; };
		const pB = top(f.begin), pE = top(f.end);
		if (!isW(pB, "p") || !isW(pE, "p")) { ed.setStatus("This table of contents cannot be updated here", "error"); return false; }
		const kids = Array.from(content.childNodes);
		const iB = kids.indexOf(pB), iE = kids.indexOf(pE);
		const regionXml = new Set(kids.slice(iB, iE + 1));
		const entries0 = collectEntries(ed, sw, (p) => div.contains(p) || (p.dataset.pid ? regionXml.has(doc.nodes.get(p.dataset.pid)!) : false));
		ed.record("toc", true);
		const entries: Entry[] = entries0.map((e) => ({ text: e.text, level: e.level, anchor: sw.links ? bookmarkHeading(ed, e.p, "_Toc") : null, page: layoutApi(doc)?.pageOf(e.p) ?? Math.floor(Math.max(0, (e.p.getBoundingClientRect().top - bodyTop) / z) / contentH) + 1 }));
		const after = (p: Element, n: Element, dir: boolean) => siblingsAround(p, n, dir);
		const sep = f.sep ?? f.begin;
		const entryAfterSep = meaningfulXml(after(pB, sep, false).filter((n) => !(pB === pE && (n === f.end || (n as Element).contains?.(f.end) || (f.end.compareDocumentPosition(n) & 4)))));
		const entryBeforeEnd = pE !== pB && meaningfulXml(after(pE, f.end, true));
		const before = meaningfulXml(after(pB, f.begin, true));
		const afterEnd = meaningfulXml(after(pE, f.end, false));
		const paras = buildTocParagraphs(doc, entries, sw, { start: f.codes, end: f.end, beginOwn: !entryAfterSep, endOwn: pE !== pB ? !entryBeforeEnd : false, beginPPr: wKid(pB, "pPr"), endPPr: wKid(pE, "pPr") });
		const cut = (p: Element, n: Element, keepBefore: boolean) => {
			const c = p.cloneNode(true) as Element;
			const path: number[] = [];
			for (let x: Node = n; x !== p; x = x.parentNode!) path.unshift(Array.prototype.indexOf.call(x.parentNode!.childNodes, x));
			let t: Node = c;
			for (const i of path) t = t.childNodes[i];
			for (let x: Node = t; x !== c; x = x.parentNode!) { if (keepBefore) while (x.nextSibling) x.parentNode!.removeChild(x.nextSibling); else while (x.previousSibling && !isW(x.previousSibling, "pPr")) x.parentNode!.removeChild(x.previousSibling); }
			t.parentNode!.removeChild(t);
			return c;
		};
		const fresh = sdt.cloneNode(true) as Element;
		const fc = wKid(fresh, "sdtContent")!;
		const fk = Array.from(fc.childNodes);
		const repl: Element[] = [...(before ? [cut(pB, f.begin, true)] : []), ...paras, ...(afterEnd ? [cut(pE, f.end, false)] : [])];
		for (const r of repl) fc.insertBefore(r, fk[iB]);
		for (let i = iB; i <= iE; i++) fc.removeChild(fk[i]);
		const nd = doc.h("div", "docx-atomic-block");
		nd.contentEditable = "false";
		nd.dataset.aid = doc.reg(fresh);
		doc.renderBlocks(fc, nd, doc.mainPart, false);
		div.replaceWith(nd);
		// the block is not editable; place the caret just after it
		firstNew = (nd.nextElementSibling as HTMLElement | null) ?? null;
	}
	doc.renumber(body);
	// the caret's paragraph may be gone: put it at the start of the rebuilt contents
	body.focus({ preventScroll: true } as FocusOptions);
	const caret = d.createRange();
	caret.setStart(firstNew ?? body, 0);
	caret.collapse(true);
	ed.select(caret);
	ed.changed();
	ed.setStatus("Table of contents updated", "ok");
	return true;
}

// ---------------------------------------------------------------- editor glue

editorFeatures.push({
	name: "objects-fields",
	attach(ed) {
		let timer: number | null = null;
		const upd = () => {
			timer = null;
			ed.page.style.setProperty("--docx-numpages", `"${estimatePages(ed)}"`);
		};
		const schedule = () => { if (timer === null) timer = window.setTimeout(upd, 400); };
		upd();
		window.requestAnimationFrame(() => upd());
		ed.changeListeners.push(schedule);
		return () => { if (timer !== null) window.clearTimeout(timer); };
	},
});

