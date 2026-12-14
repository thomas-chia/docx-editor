/*
 * Section model: reads every w:sectPr of the document (paragraph level ones end a
 * section, body/sectPr is the last section) and maps top level DOM blocks to sections.
 * Also the schema ordered writer used by page setup and "Add header/footer".
 */
import { DocxDocument, W, R, wKid, wKids, wAttr, num, tw2px, isW, onOff } from "../../engine";

export const SECTPR_ORDER = ["headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];

export type HfKind = "header" | "footer";
export type HfType = "default" | "first" | "even";

export interface Section {
	index: number;
	el: Element | null; // the w:sectPr (null only for a document without any)
	type: string; // how this section starts: nextPage, continuous, evenPage, oddPage, nextColumn
	wTw: number; hTw: number; landscape: boolean;
	w: number; h: number; // px
	mT: number; mR: number; mB: number; mL: number; header: number; footer: number; gutter: number; // px
	cols: { num: number; space: number; equal: boolean; sep: boolean; widths: number[] };
	titlePg: boolean;
	vAlign: string;
	textDirection: string;
	bidi: boolean;
	pgStart: number | null;
	pgFmt: string;
	/** relationship ids, inherited from earlier sections when not given here (Word rule) */
	refs: Record<HfKind, Partial<Record<HfType, string>>>;
	ownRefs: Record<HfKind, Partial<Record<HfType, string>>>;
	/** the paragraph that ends this section in the DOM (DOM based reading only) */
	endP?: HTMLElement | null;
}

const rid = (el: Element) => el.getAttributeNS(R, "id") ?? el.getAttribute("r:id");

export function readSection(el: Element | null, index: number, prev: Section | null): Section {
	const sz = wKid(el, "pgSz"), mg = wKid(el, "pgMar"), cols = wKid(el, "cols");
	let wTw = num(wAttr(sz, "w")) ?? 12240, hTw = num(wAttr(sz, "h")) ?? 15840;
	const landscape = wAttr(sz, "orient") === "landscape";
	const m = (k: string, d: number) => tw2px(Math.abs(num(wAttr(mg, k)) ?? d));
	const ownRefs: Section["ownRefs"] = { header: {}, footer: {} };
	for (const kind of ["header", "footer"] as HfKind[]) {
		for (const r of wKids(el, kind + "Reference")) {
			const t = (wAttr(r, "type") ?? "default") as HfType;
			const id = rid(r);
			if (id) ownRefs[kind][t] = id;
		}
	}
	const refs: Section["refs"] = {
		header: { ...(prev?.refs.header ?? {}), ...ownRefs.header },
		footer: { ...(prev?.refs.footer ?? {}), ...ownRefs.footer },
	};
	const colEls = wKids(cols, "col");
	const pn = wKid(el, "pgNumType");
	const tp = wKid(el, "titlePg");
	const bd = wKid(el, "bidi");
	return {
		index, el,
		type: wAttr(wKid(el, "type"), "val") ?? "nextPage",
		wTw, hTw, landscape,
		w: tw2px(wTw), h: tw2px(hTw),
		mT: m("top", 1440), mR: m("right", 1440), mB: m("bottom", 1440), mL: m("left", 1440),
		header: m("header", 720), footer: m("footer", 720), gutter: m("gutter", 0),
		cols: {
			num: Math.max(1, num(wAttr(cols, "num")) ?? 1),
			space: tw2px(num(wAttr(cols, "space")) ?? 720),
			equal: wAttr(cols, "equalWidth") !== "0" && wAttr(cols, "equalWidth") !== "false",
			sep: wAttr(cols, "sep") === "1" || wAttr(cols, "sep") === "true",
			widths: colEls.map((c) => tw2px(num(wAttr(c, "w")) ?? 0)),
		},
		titlePg: !!tp && onOff(tp),
		vAlign: wAttr(wKid(el, "vAlign"), "val") ?? "top",
		textDirection: wAttr(wKid(el, "textDirection"), "val") ?? "lrTb",
		bidi: !!bd && onOff(bd),
		pgStart: num(wAttr(pn, "start")) ?? null,
		pgFmt: wAttr(pn, "fmt") ?? "decimal",
		refs, ownRefs,
	};
}

/** All sectPr elements in document order (paragraph level ones, then the body one). */
export function sectPrElements(doc: DocxDocument, body?: HTMLElement | null): Element[] {
	if (body) {
		const out = domSectionEnds(doc, body).map((e) => e.el);
		const fin = wKid(doc.body, "sectPr");
		if (fin) out.push(fin);
		// sectPr elements of the XML not currently shown as section ends (removed breaks) stay restorable
		for (const x of sectPrElements(doc)) if (!out.includes(x)) out.push(x);
		return out;
	}
	const out: Element[] = [];
	const xbody = doc.body;
	const walk = (container: Element) => {
		for (let c = container.firstChild; c; c = c.nextSibling) {
			if (!isW(c)) continue;
			if (c.localName === "p") { const s = wKid(wKid(c, "pPr"), "sectPr"); if (s) out.push(s); }
			else if (c.localName === "sdt") { const sc = wKid(c, "sdtContent"); if (sc) walk(sc); }
			else if (c.localName === "customXml") walk(c);
		}
	};
	walk(xbody);
	const fin = wKid(xbody, "sectPr");
	if (fin) out.push(fin);
	return out;
}

interface FmtEntry { el: Element; nextType: string | null }

/**
 * Section ends as the user currently sees them: paragraphs whose loaded XML carries a
 * sectPr (first DOM copy of a split paragraph), and section breaks inserted or removed in
 * this session by the formatting feature (data-fsect, an entry in doc.ext.fmtSect, or
 * "none"). Paragraphs inside column wrappers are included.
 */
export function domSectionEnds(doc: DocxDocument, body: HTMLElement): { p: HTMLElement; el: Element; nextType: string | null }[] {
	const out: { p: HTMLElement; el: Element; nextType: string | null }[] = [];
	const seen = new Set<string>();
	const store = doc.ext.fmtSect as Map<string, FmtEntry> | undefined;
	const visit = (p: HTMLElement) => {
		const pid = p.dataset.pid;
		const first = !!pid && !seen.has(pid);
		if (pid) seen.add(pid);
		const v = p.dataset.fsect;
		if (v !== undefined) {
			if (v === "none") return;
			const e = store?.get(v);
			if (e) out.push({ p, el: e.el, nextType: e.nextType });
			return;
		}
		if (!first) return;
		const s = wKid(wKid(doc.nodes.get(pid!) ?? null, "pPr"), "sectPr");
		if (s) out.push({ p, el: s, nextType: null });
	};
	for (const c of Array.from(body.children) as HTMLElement[]) {
		if (c.tagName === "P") visit(c);
		else if (c.classList.contains("docx-cols")) for (const k of Array.from(c.children) as HTMLElement[]) if (k.tagName === "P") visit(k);
	}
	return out;
}

export function readSections(doc: DocxDocument, body?: HTMLElement | null): Section[] {
	const out: Section[] = [];
	if (!body) {
		const els = sectPrElements(doc);
		if (!els.length || els[els.length - 1] !== wKid(doc.body, "sectPr")) els.push(null as unknown as Element);
		els.forEach((el, i) => out.push(readSection(el, i, out[i - 1] ?? null)));
		return out;
	}
	const ends = domSectionEnds(doc, body);
	const els: (Element | null)[] = [...ends.map((e) => e.el), wKid(doc.body, "sectPr")];
	els.forEach((el, i) => {
		const s = readSection(el, i, out[i - 1] ?? null);
		const t = i > 0 ? ends[i - 1].nextType : null; // a new break's type is written into the following section on save
		if (t) s.type = t;
		s.endP = ends[i]?.p ?? null;
		out.push(s);
	});
	return out;
}

/** Section index of each top level DOM block of the body (blocks in DOM order). */
export function blockSections(doc: DocxDocument, blocks: HTMLElement[], sections: Section[]): number[] {
	if (sections.some((s) => s.endP !== undefined)) {
		const out: number[] = [];
		let cur = 0;
		for (const b of blocks) {
			out.push(Math.min(cur, sections.length - 1));
			while (cur < sections.length - 1 && sections[cur].endP && (sections[cur].endP === b || b.contains(sections[cur].endP!))) cur++;
		}
		return out;
	}
	const ends = new Map<Element, number>();
	sections.forEach((s, i) => { if (s.el && s.el.parentNode && isW(s.el.parentNode, "pPr")) ends.set(s.el.parentNode.parentNode as Element, i); });
	const out: number[] = [];
	let cur = 0;
	const seen = new Set<string>();
	for (const b of blocks) {
		out.push(Math.min(cur, sections.length - 1));
		if (!ends.size) continue;
		const ps: HTMLElement[] = b.dataset.pid !== undefined ? [b] : Array.from(b.querySelectorAll<HTMLElement>("p[data-pid]"));
		for (const p of ps) {
			const pid = p.dataset.pid!;
			if (seen.has(pid)) continue; // a split paragraph: the first DOM copy keeps the sectPr on save
			seen.add(pid);
			const x = doc.nodes.get(pid);
			if (x && ends.has(x)) cur = Math.max(cur, ends.get(x)! + 1);
		}
	}
	return out;
}

/** Writes or replaces a sectPr child in schema order. */
export function setSect(doc: DocxDocument, sect: Element, name: string, attrs: Record<string, string> | null): Element | null {
	const existing = wKid(sect, name);
	if (attrs === null) { if (existing) sect.removeChild(existing); return null; }
	let el = existing;
	if (!el) {
		el = doc.xml.createElementNS(W, "w:" + name);
		const idx = SECTPR_ORDER.indexOf(name);
		let before: Node | null = null;
		for (let c = sect.firstChild; c; c = c.nextSibling) {
			if (c.nodeType !== 1) continue;
			const i = SECTPR_ORDER.indexOf((c as Element).localName);
			if (i > idx || i === -1) { before = c; break; }
		}
		sect.insertBefore(el, before);
	}
	for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W, "w:" + k, v);
	return el;
}

export function ensureFinalSect(doc: DocxDocument): Element {
	let s = wKid(doc.body, "sectPr");
	if (!s) { s = doc.xml.createElementNS(W, "w:sectPr"); doc.body.appendChild(s); }
	return s;
}

// ------------------------------------------------------------ resolved paragraph properties

/** The effective pPr child `name` for a paragraph: direct, numbering level, style chain, docDefaults. */
export function pPrChild(doc: DocxDocument, p: Element | null, name: string, styleId?: string | null): Element | null {
	// display reads the pPr saving rebuilds from (see DocxDocument.displayPPr); sectPr stays current
	const pPr = p ? (name === "sectPr" ? wKid(p, "pPr") : doc.displayPPr(p)) : null;
	const direct = wKid(pPr, name);
	if (direct) return direct;
	const sid = styleId ?? wAttr(wKid(pPr, "pStyle"), "val") ?? doc.styles.defaultPara;
	const chain = doc.styles.chain(sid);
	for (let i = chain.length - 1; i >= 0; i--) {
		const e = wKid(wKid(chain[i], "pPr"), name);
		if (e) return e;
	}
	return wKid((doc.ext.layoutPPrDefault as Element | null | undefined) ?? null, name);
}

export function pPrFlag(doc: DocxDocument, p: Element | null, name: string, styleId?: string | null): boolean | null {
	const e = pPrChild(doc, p, name, styleId);
	return e ? onOff(e) : null;
}
