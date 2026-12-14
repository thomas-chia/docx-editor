/*
 * Page layout, printing and rendering fidelity.
 *
 * Page view (default) paginates the single editable body into sheets with headers,
 * footers and watermarks; Web view is the continuous sheet. See paginate.ts for how
 * pages are made without touching paragraph content, hf.ts for headers and footers,
 * fidelity.ts for tabs, borders, line height, RTL, drop caps and fonts.
 */
import { extensions, DocxDocument, wKid, R } from "../../engine";
import { editorFeatures, DocxEditor } from "../../editor";
import { readSections, sectPrElements, blockSections, Section, ensureFinalSect, HfKind } from "./sections";
import { styleParagraph, styleRun, spacingPass, tabPass, readDefaults } from "./fidelity";
import { paginate, zoomOf, PageBox, GAP } from "./paginate";
import { DecoSheet } from "./deco";
import { HeaderFooters } from "./hf";
import { buildPrintRoot } from "./print";
import { openSetupDialog, writeSetup } from "./setup";

export type ViewMode = "page" | "web";

/** A full re-flow slower than this (ms) is deferred after structural edits instead of run at once. */
export const SLOW_REFLOW_MS = 150;

const VERTICAL = new Set(["tbRl", "tbRlV", "tbLrV", "btLr"]);

export function referencedRids(doc: DocxDocument): Set<string> {
	const out = new Set<string>();
	for (const s of sectPrElements(doc)) for (const c of Array.from(s.childNodes)) {
		if (c.nodeType === 1 && /^(header|footer)Reference$/.test((c as Element).localName)) {
			const id = (c as Element).getAttributeNS(R, "id") ?? (c as Element).getAttribute("r:id");
			if (id) out.add(id);
		}
	}
	return out;
}

export class LayoutController {
	mode: ViewMode = "page";
	sections: Section[] = [];
	pages: PageBox[] = [];
	sheets: HTMLElement;
	hfLayer: HTMLElement;
	sheetEls: HTMLElement[] = [];
	hf: HeaderFooters;
	timer: number | null = null;
	label!: HTMLElement;
	lastMs = 0;
	lastLayouts = 0;
	reflows = 0;
	exportPdf: (() => Promise<void>) | null = null;
	pageStyle: { paddingTop: string; paddingBottom: string };
	menu: HTMLElement | null = null;
	unsupported = "";
	deco: DecoSheet;
	structure = "";

	constructor(public ed: DocxEditor) {
		const d = ed.page.ownerDocument;
		this.sheets = d.createElement("div");
		this.sheets.className = "docx-pg-sheets";
		this.sheets.setAttribute("aria-hidden", "true");
		this.hfLayer = d.createElement("div");
		this.hfLayer.className = "docx-pg-hf";
		this.hf = new HeaderFooters(ed.doc, this.hfLayer);
		this.deco = new DecoSheet(ed.page, ed.body);
		this.pageStyle = { paddingTop: ed.page.style.paddingTop, paddingBottom: ed.page.style.paddingBottom };
		ed.doc.ext.layoutCtrl = this;
		ed.doc.ext.layout = this.api;
		const fin = this.finalSection();
		if (fin && VERTICAL.has(fin.textDirection)) this.unsupported = "Page view is not available for vertical text";
	}

	get doc() { return this.ed.doc; }
	get body() { return this.ed.body; }
	get page() { return this.ed.page; }

	finalSection(): Section | undefined { const s = readSections(this.doc, this.ed.body ?? null); return s[s.length - 1]; }

	// ------------------------------------------------------------ toolbar

	buildUi() {
		const ed = this.ed;
		// ribbon: View [page view] ... [print] [export to PDF]; Layout [page setup menu];
		// Insert [header] [footer]; the page count sits with the save status, outside the tabs
		ed.button("pageview", "file-text", "Page view", () => this.setMode(this.mode === "page" ? "web" : "page"), ed.group("docx-views-group", { tab: "view", order: 10 }));
		const g = ed.group("docx-layout-group", { tab: "layout", order: 10 });
		ed.button("layoutmenu", "file-cog", "Page setup, headers, print and PDF", () => this.toggleMenu(), g);
		const gi = ed.group("docx-edit-only docx-hf-group", { tab: "insert", order: 51 });
		ed.button("layoutHeader", "panel-top", "Header", () => this.editHf("header"), gi);
		ed.button("layoutFooter", "panel-bottom", "Footer", () => this.editHf("footer"), gi);
		const gp = ed.group("docx-print-group", { tab: "view", order: 50 });
		ed.button("layoutPrint", "printer", "Print", () => this.print(), gp);
		ed.button("layoutPdf", "file-down", "Export to PDF", () => void this.exportToPdf(), gp);
		this.label = ed.root.ownerDocument.createElement("span");
		this.label.className = "docx-page-label";
		ed.group("docx-page-group", { tab: "status" }).appendChild(this.label);
		this.syncButtons();
	}

	/** Insert tab Header / Footer: adds one to the caret's section, or puts the caret into the existing one. */
	editHf(kind: HfKind) {
		if (!this.ed.editing) return;
		const s = this.readSections()[this.caretSection()];
		if (!s || !Object.values(s.refs[kind]).some(Boolean)) { this.addHf(kind); return; }
		const pg = Math.max(0, this.caretPage());
		if (this.mode !== "page") this.setMode("page");
		const inst = this.hf.instances.get(`${kind}:${pg}`) ?? [...this.hf.instances].find(([k]) => k.startsWith(kind + ":"))?.[1];
		if (!inst) return;
		inst.scrollIntoView({ block: "nearest" });
		inst.focus();
		const p = inst.querySelector("p");
		if (p) { const r = this.page.ownerDocument.createRange(); r.selectNodeContents(p); r.collapse(false); const sel = this.page.ownerDocument.getSelection(); sel?.removeAllRanges(); sel?.addRange(r); }
	}

	syncButtons() {
		const b = this.ed.btn.pageview;
		if (!b) return;
		b.classList.toggle("is-active", this.mode === "page");
		const t = this.mode === "page" ? "Page view (click for Web view)" : "Web view (click for Page view)";
		b.title = t; b.setAttribute("aria-label", t);
		this.ed.hooks.setIcon(b, this.mode === "page" ? "file-text" : "scroll-text");
	}

	toggleMenu() {
		if (this.menu) { this.closeMenu(); return; }
		const d = this.ed.root.ownerDocument;
		this.ed.captureRange();
		const m = d.createElement("div");
		m.className = "docx-menu";
		const sect = this.caretSection();
		const s = this.readSections()[sect];
		const item = (label: string, fn: () => void, enabled = true) => {
			const it = d.createElement("div");
			it.className = "docx-menu-item" + (enabled ? "" : " is-disabled");
			it.textContent = label;
			it.addEventListener("mousedown", (e) => e.preventDefault());
			it.addEventListener("click", () => { if (!enabled) return; this.closeMenu(); fn(); });
			m.appendChild(it);
		};
		item(this.mode === "page" ? "Switch to Web view" : "Switch to Page view", () => this.setMode(this.mode === "page" ? "web" : "page"));
		item("Page setup…", () => void this.pageSetup(), this.ed.editing);
		const hasH = !!s && !!(s.refs.header.default || s.refs.header.first);
		const hasF = !!s && !!(s.refs.footer.default || s.refs.footer.first);
		item("Add header", () => this.addHf("header"), this.ed.editing && !hasH);
		item("Add footer", () => this.addHf("footer"), this.ed.editing && !hasF);
		item("Print…", () => this.print());
		item("Export to PDF", () => void this.exportToPdf());
		const btn = this.ed.btn.layoutmenu;
		const r = btn.getBoundingClientRect(), rr = this.ed.root.getBoundingClientRect();
		m.style.left = r.left - rr.left + "px";
		m.style.top = r.bottom - rr.top + 2 + "px";
		this.ed.root.appendChild(m);
		this.menu = m;
		const off = (e: MouseEvent) => { if (!m.contains(e.target as Node) && e.target !== btn && !btn.contains(e.target as Node)) this.closeMenu(); };
		d.addEventListener("mousedown", off, true);
		(m as HTMLElement & { _off?: unknown })._off = off;
	}

	closeMenu() {
		if (!this.menu) return;
		const off = (this.menu as HTMLElement & { _off?: (e: MouseEvent) => void })._off;
		if (off) this.ed.root.ownerDocument.removeEventListener("mousedown", off, true);
		this.menu.remove();
		this.menu = null;
	}

	// ------------------------------------------------------------ modes and reflow

	setMode(m: ViewMode) {
		if (m === "page" && this.unsupported) { this.mode = "web"; this.syncButtons(); this.reflow(); return; }
		this.mode = m;
		this.syncButtons();
		this.reflow();
	}

	/** Cheap structural signature: decoration selectors are structural, so a change re-flows at once. */
	structureSig(): string { return this.body.childElementCount + ":" + this.body.getElementsByTagName("p").length + ":" + this.body.getElementsByTagName("tr").length; }

	onChange() {
		if (!this.ed.composing && this.structureSig() !== this.structure) {
			if (this.timer) { window.clearTimeout(this.timer); this.timer = null; }
			// a long document re-flows once after a burst of structural edits (Enter, paste, undo)
			// instead of blocking every one of them: its page decorations, addressed by position,
			// would now style the wrong blocks, so they are dropped until then
			if (this.mode === "page" && this.lastMs > SLOW_REFLOW_MS) { this.deco.clear(); this.structure = this.structureSig(); this.schedule(250); return; }
			this.reflow();
		}
		else this.schedule();
	}

	schedule(delay = 150) {
		if (this.timer) window.clearTimeout(this.timer);
		this.timer = window.setTimeout(() => {
			this.timer = null;
			if (this.ed.composing) { this.schedule(300); return; }
			this.reflow();
		}, delay);
	}

	readSections(): Section[] { return (this.sections = readSections(this.doc, this.body)); }

	reflow() {
		if (!this.body || !this.body.isConnected) return;
		try { this.reflowNow(); } catch (e) { console.error("[docx-editor] layout failed", e); }
	}

	/** The block at the top of the visible area and its offset from the scroller's top. */
	viewAnchor(): { el: HTMLElement; off: number } | null {
		const sc = this.ed.scroller;
		if (!sc || sc.scrollTop <= 0) return null;
		const top = sc.getBoundingClientRect().top;
		const kids = Array.from(this.body.children) as HTMLElement[];
		let lo = 0, hi = kids.length - 1, found: HTMLElement | null = null;
		while (lo <= hi) { // blocks are in vertical order: binary search the first whose bottom is below the top edge
			const mid = (lo + hi) >> 1;
			const r = kids[mid].getBoundingClientRect();
			if (r.bottom > top) { found = kids[mid]; hi = mid - 1; } else lo = mid + 1;
		}
		return found ? { el: found, off: found.getBoundingClientRect().top - top } : null;
	}

	reflowNow() {
		const anchor = this.viewAnchor();
		this.reflowInner();
		// keep what the user was looking at in place (page breaks above it may have moved)
		if (anchor && anchor.el.isConnected) {
			const sc = this.ed.scroller;
			const d = anchor.el.getBoundingClientRect().top - sc.getBoundingClientRect().top - anchor.off;
			if (Math.abs(d) > 0.5) sc.scrollTop += d;
		}
	}

	reflowInner() {
		this.reflows++;
		const t0 = performance.now();
		this.structure = this.structureSig();
		this.deco.attach();
		this.deco.clear();
		spacingPass(this.body, this.deco);
		const z = zoomOf(this.page);
		const colLeft = this.body.getBoundingClientRect().left / z;
		const leaders = tabPass(this.body, z, colLeft, (this.doc.ext.layoutDefaultTab as number | undefined) ?? 48, this.deco);
		if (this.mode === "page") this.paginateNow(); else this.clearPage();
		this.drawLeaders(leaders);
		this.lastMs = performance.now() - t0;
		this.updateStatus();
	}

	paginateNow() {
		const sections = this.readSections();
		const base = sections[sections.length - 1];
		const page = this.page;
		if (!page.contains(this.sheets)) page.appendChild(this.sheets);
		if (!page.contains(this.hfLayer)) page.appendChild(this.hfLayer);
		page.classList.add("docx-paged");
		this.ed.root.classList.add("docx-paged-view");
		const evenOdd = !!this.doc.ext.layoutEvenOdd;
		this.hf.editable = this.ed.editing;
		const res = paginate({
			doc: this.doc, page, body: this.body, deco: this.deco, sections, base,
			hf: (sect, _index, number, firstOfSect) => {
				const s = sections[sect] ?? base;
				const type = this.hf.typeFor(s, { firstOfSect, number } as PageBox, evenOdd);
				const w = s.w - s.mL - s.mR;
				const h = this.hf.partFor(s, "header", type), f = this.hf.partFor(s, "footer", type);
				return { hdr: h ? this.hf.height(h, w) : 0, ftr: f ? this.hf.height(f, w) : 0, type };
			},
		});
		this.pages = res.pages;
		this.lastLayouts = res.layouts;
		this.drawSheets(base);
		this.drawOccluders(res.occluders);
		this.hf.place(this.pages, sections, evenOdd, this.pages.filter((p) => !p.blank).length, base, this.sheetEls);
	}

	drawSheets(base: Section) {
		const d = this.page.ownerDocument;
		while (this.sheetEls.length > this.pages.length) this.sheetEls.pop()!.remove();
		this.pages.forEach((pg, i) => {
			let el = this.sheetEls[i];
			if (!el) { el = d.createElement("div"); el.className = "docx-sheet"; this.sheets.appendChild(el); this.sheetEls.push(el); }
			el.style.left = pg.left + "px";
			el.style.top = pg.top + "px";
			el.style.width = pg.w + "px";
			el.style.height = pg.h + "px";
			el.classList.toggle("is-blank", pg.blank);
			el.querySelector(":scope > .docx-watermark")?.remove();
		});
		void base; void GAP;
	}

	leaderLayer: HTMLElement | null = null;
	/** Tab leaders (dots, hyphens, underscores) drawn over the tab characters' boxes, outside the body. */
	drawLeaders(list: { range: Range; leader: string }[]) {
		const d = this.page.ownerDocument;
		if (!this.leaderLayer) { this.leaderLayer = d.createElement("div"); this.leaderLayer.className = "docx-leaders"; this.leaderLayer.setAttribute("aria-hidden", "true"); }
		const layer = this.leaderLayer;
		if (!list.length) { layer.replaceChildren(); layer.remove(); return; }
		if (layer.parentNode !== this.page) this.page.appendChild(layer);
		const z = zoomOf(this.page);
		const pr = this.page.getBoundingClientRect();
		const els: HTMLElement[] = [];
		for (const l of list) {
			const b = l.range.getClientRects()[0];
			if (!b || b.width < 2) continue;
			const e = d.createElement("div");
			e.className = "docx-leader docx-leader-" + (l.leader === "hyphen" ? "hyphen" : l.leader === "underscore" || l.leader === "heavy" ? "underscore" : "dot");
			e.style.left = (b.left - pr.left) / z + 2 + "px";
			e.style.width = Math.max(0, b.width / z - 4) + "px";
			const base = (b.top - pr.top) / z + (b.height / z) * (l.leader === "underscore" || l.leader === "heavy" ? 0.86 : 0.78);
			e.style.top = base + "px";
			const col = getComputedStyle(l.range.startContainer.parentElement ?? this.body).color;
			e.style.borderColor = col;
			els.push(e);
		}
		layer.replaceChildren(...els);
	}

	occEls: HTMLElement[] = [];
	/** Covers the margins and gap of a page boundary that a table or bordered paragraph crosses. */
	drawOccluders(list: { top: number; bottom: number; left: number; right: number }[]) {
		const d = this.page.ownerDocument;
		while (this.occEls.length > list.length) this.occEls.pop()!.remove();
		list.forEach((o, i) => {
			let el = this.occEls[i];
			if (!el) { el = d.createElement("div"); el.className = "docx-occluder"; this.hfLayer.insertBefore(el, this.hfLayer.firstChild); this.occEls.push(el); }
			const pg = this.pages.find((p) => Math.abs(p.contentTop - o.bottom) < 1);
			const prev = pg ? this.pages[pg.index - 1] : undefined;
			const bm = prev ? prev.top + prev.h - o.top : 0, gap = pg && prev ? pg.top - (prev.top + prev.h) : GAP;
			el.style.top = o.top + "px";
			el.style.height = o.bottom - o.top + "px";
			el.style.left = o.left - 2 + "px";
			el.style.width = o.right - o.left + 4 + "px";
			el.style.setProperty("--occ-a", bm + "px");
			el.style.setProperty("--occ-b", bm + gap + "px");
		});
	}

	clearPage() {
		this.drawOccluders([]);
		const page = this.page;
		page.classList.remove("docx-paged");
		this.ed.root.classList.remove("docx-paged-view");
		page.style.paddingTop = this.pageStyle.paddingTop;
		page.style.paddingBottom = this.pageStyle.paddingBottom;
		page.style.height = ""; page.style.minHeight = "";
		this.sheets.remove(); this.hfLayer.remove();
		this.pages = [];
	}

	// ------------------------------------------------------------ page API for other features

	/**
	 * doc.ext.layout: real page numbers from page view, for fields and tables of contents.
	 * Both return null in Web view (callers then fall back to their own estimate).
	 */
	api = {
		/** number of pages (null in Web view) */
		pageCount: (): number | null => (this.mode === "page" && this.pages.length ? this.pages.filter((p) => !p.blank).length : null),
		/** displayed page number (honouring pgNumType start) of the page where el begins */
		pageOf: (el: Element): number | null => {
			if (this.mode !== "page" || !this.pages.length || !this.page.contains(el)) return null;
			const r = el.getBoundingClientRect();
			const y = (r.top - this.page.getBoundingClientRect().top) / zoomOf(this.page);
			let pg = this.pages[0];
			for (const p of this.pages) if (y >= p.top - GAP / 2) pg = p;
			return pg.number;
		},
		/** physical index (0 based) of the page where el begins */
		pageIndexOf: (el: Element): number | null => {
			if (this.mode !== "page" || !this.pages.length || !this.page.contains(el)) return null;
			const y = (el.getBoundingClientRect().top - this.page.getBoundingClientRect().top) / zoomOf(this.page);
			let i = 0;
			for (const p of this.pages) if (y >= p.top - GAP / 2) i = p.index;
			return i;
		},
		/**
		 * Header and footer content for features that act on it (track changes review): the store
		 * of every part a section references, or (visible) the first page copy of each part shown.
		 */
		hfRoots: (visible: boolean): HTMLElement[] => {
			if (!visible) return this.hf.all(this.readSections()).map((hp) => hp.store);
			const seen = new Set<string>(), out: HTMLElement[] = [];
			const copies = [...this.hf.instances.values()].filter((i) => i.isConnected).sort((a, b) => (+(a.dataset.page ?? 0) - +(b.dataset.page ?? 0)) || (a.classList.contains("docx-hf-header") ? -1 : 1));
			for (const i of copies) if (!seen.has(i.dataset.part ?? "")) { seen.add(i.dataset.part ?? ""); out.push(i); }
			return out;
		},
		/** A feature changed a header/footer store or page copy (not through input events): save it, refresh the other copies. */
		hfChanged: (el: HTMLElement) => {
			const hp = this.hf.partOf(el);
			if (!hp) return;
			this.hf.edited(hp, el);
			this.schedule(0);
		},
		/** The header/footer page copy holding a node, if any. */
		hfCopyOf: (n: Node | null): HTMLElement | null => {
			const e = n ? (n.nodeType === 1 ? n as HTMLElement : n.parentElement) : null;
			const c = e?.closest<HTMLElement>(".docx-hf");
			return c && this.hfLayer.contains(c) ? c : null;
		},
		/** re-paginates now (e.g. before reading page numbers right after an edit) */
		refresh: () => { if (this.mode === "page") this.reflow(); },
	};

	// ------------------------------------------------------------ status

	caretPage(): number {
		if (!this.pages.length) return -1;
		const d = this.page.ownerDocument;
		const sel = d.getSelection();
		if (!sel || !sel.rangeCount) return 0;
		const r = sel.getRangeAt(0);
		const n = r.startContainer.nodeType === 1 ? r.startContainer as Element : r.startContainer.parentElement;
		const inst = n?.closest<HTMLElement>(".docx-hf");
		if (inst) return parseInt(inst.dataset.page ?? "0", 10) || 0;
		if (!this.body.contains(r.startContainer)) return -1;
		let rect: DOMRect | undefined = r.getClientRects()[0];
		if (!rect || (rect.width === 0 && rect.height === 0)) rect = (n as Element | null)?.getBoundingClientRect();
		if (!rect) return 0;
		const z = zoomOf(this.page);
		const y = (rect.top + rect.height / 2 - this.page.getBoundingClientRect().top) / z;
		let idx = 0;
		for (const p of this.pages) if (y >= p.top - GAP / 2) idx = p.index;
		return idx;
	}

	updateStatus() {
		if (!this.label) return;
		if (this.mode !== "page" || !this.pages.length) { this.label.textContent = this.unsupported && this.mode !== "page" ? "" : ""; this.label.style.display = "none"; return; }
		this.label.style.display = "";
		const total = this.pages.length;
		const cur = this.caretPage();
		this.label.textContent = cur >= 0 ? `Page ${cur + 1} of ${total}` : `${total} ${total === 1 ? "page" : "pages"}`;
	}

	// ------------------------------------------------------------ sections at the caret

	caretSection(): number {
		const sections = this.readSections();
		const r = this.ed.currentRange() ?? this.ed.lastRange;
		if (!r) return sections.length - 1;
		let n: Node | null = r.startContainer;
		while (n && n.parentNode !== this.body) n = n.parentNode;
		if (!n) return sections.length - 1;
		const blocks = Array.from(this.body.children) as HTMLElement[];
		const idx = blocks.indexOf(n as HTMLElement);
		if (idx < 0) return sections.length - 1;
		return blockSections(this.doc, blocks, sections)[idx] ?? sections.length - 1;
	}

	sectElement(i: number): Element {
		const s = this.readSections()[i];
		if (s?.el) return s.el;
		return ensureFinalSect(this.doc);
	}

	async pageSetup() {
		if (!this.ed.editing) return;
		const i = this.caretSection();
		const sections = this.readSections();
		const s = sections[i];
		const label = sections.length > 1 ? `Section ${i + 1} of ${sections.length}` : "Whole document";
		const v = await openSetupDialog(this.ed.root, s, label);
		this.ed.body.focus();
		if (this.ed.lastRange) this.ed.select(this.ed.lastRange);
		if (!v) return;
		this.ed.record("pagesetup", true);
		writeSetup(this.doc, this.sectElement(i), v);
		this.afterSectChange();
		this.ed.changed();
	}

	afterSectChange() {
		const fin = this.readSections();
		const base = fin[fin.length - 1];
		// the web view sheet follows the last section, as the engine renders it
		this.page.style.width = base.w - base.mL - base.mR + "px";
		this.page.style.paddingLeft = base.mL + "px";
		this.page.style.paddingRight = base.mR + "px";
		this.pageStyle.paddingTop = base.mT + "px";
		this.pageStyle.paddingBottom = base.mB + "px";
		this.wrapColumns();
		this.ed.applyZoom();
		this.reflow();
	}

	addHf(kind: HfKind) {
		if (!this.ed.editing) return;
		const i = this.caretSection();
		this.ed.record("addhf", true);
		const hp = this.hf.add(kind, this.sectElement(i));
		if (this.mode !== "page") this.setMode("page");
		this.reflow();
		this.ed.changed();
		// put the caret into the new header or footer on the caret's page
		const pg = Math.max(0, this.caretPage());
		const inst = this.hf.instances.get(`${kind}:${pg}`) ?? [...this.hf.instances.values()].find((x) => x.dataset.part === hp.path);
		if (inst) {
			inst.focus();
			const p = inst.querySelector("p");
			if (p) { const r = this.page.ownerDocument.createRange(); r.selectNodeContents(p); r.collapse(true); const sel = this.page.ownerDocument.getSelection(); sel?.removeAllRanges(); sel?.addRange(r); }
		}
	}

	// ------------------------------------------------------------ columns

	/** Wraps the blocks of every multi column section in a column container (transparent on save). */
	wrapColumns() {
		const body = this.body;
		const wrapped = body.querySelector(":scope > div.docx-cols");
		if (!wrapped && !this.readSections().some((s) => s.cols.num > 1)) return; // nothing to do: leave the selection alone
		const caret = this.body.contains(this.page.ownerDocument.activeElement) ? this.ed.caret() : null;
		body.querySelectorAll<HTMLElement>(":scope > div.docx-cols").forEach((w) => w.replaceWith(...Array.from(w.childNodes)));
		const sections = this.readSections();
		if (!sections.some((s) => s.cols.num > 1)) { if (caret !== null) this.ed.setCaret(caret); return; }
		const blocks = Array.from(body.children) as HTMLElement[];
		const idx = blockSections(this.doc, blocks, sections);
		let i = 0;
		while (i < blocks.length) {
			const s = sections[idx[i]];
			let j = i;
			while (j < blocks.length && idx[j] === idx[i]) j++;
			if (s && s.cols.num > 1) {
				const w = this.page.ownerDocument.createElement("div");
				w.className = "docx-cols";
				w.style.columnCount = String(s.cols.num);
				w.style.columnGap = s.cols.space + "px";
				if (s.cols.sep) w.style.columnRule = "1px solid #999";
				blocks[i].before(w);
				for (let k = i; k < j; k++) w.appendChild(blocks[k]);
			}
			i = j;
		}
		if (caret !== null) this.ed.setCaret(caret);
	}

	// ------------------------------------------------------------ print and PDF

	/** Builds the print root for the current pages (switching to page view meanwhile); returns cleanup. */
	preparePrint(): () => void {
		const prev = this.mode;
		if (this.mode !== "page") { this.mode = "page"; this.reflow(); }
		else this.reflow();
		const z = this.page.style.getPropertyValue("zoom");
		const done = buildPrintRoot(this.page, this.pages);
		void z;
		return () => { done(); if (prev !== this.mode) this.setMode(prev); };
	}

	print() {
		const done = this.preparePrint();
		const w = this.page.ownerDocument.defaultView!;
		let cleaned = false;
		const clean = () => { if (cleaned) return; cleaned = true; done(); w.removeEventListener("afterprint", clean); };
		w.addEventListener("afterprint", clean);
		try { w.print(); } finally { window.setTimeout(clean, 1000); }
	}

	async exportToPdf() {
		if (this.exportPdf) { await this.exportPdf(); return; }
		this.print();
	}

	// ------------------------------------------------------------ undo state outside the body

	snapshotter = {
		take: () => ({
			sects: sectPrElements(this.doc, this.body).map((e) => [e, e.cloneNode(true)] as const),
			hf: [...this.hf.parts.values()].map((hp) => ({ path: hp.path, html: hp.store.innerHTML })),
			added: new Map(this.hf.added),
		}),
		restore: (st: unknown) => {
			const s = st as ReturnType<LayoutController["snapshotter"]["take"]>;
			const ser = new XMLSerializer();
			let sectChanged = false;
			for (const [el, clone] of s.sects) {
				if (ser.serializeToString(el) === ser.serializeToString(clone)) continue;
				sectChanged = true;
				while (el.firstChild) el.removeChild(el.firstChild);
				for (const c of Array.from(clone.childNodes)) el.appendChild(c.cloneNode(true));
				for (const a of Array.from(el.attributes)) el.removeAttributeNode(a);
				for (const a of Array.from((clone as Element).attributes)) el.setAttributeNS(a.namespaceURI, a.name, a.value);
			}
			// parts created after the snapshot stay known (so redo works) but are no longer referenced:
			// on save they are left out of the package, with their relationship and content type
			for (const x of s.hf) {
				const hp = this.hf.parts.get(x.path);
				if (!hp) continue;
				if (hp.store.innerHTML !== x.html) { hp.store.innerHTML = x.html; hp.touched = true; this.hf.bump(hp); }
			}
			this.hf.added = new Map(s.added);
			// page geometry changed: re-apply it (after the body HTML and selection are restored)
			if (sectChanged) window.setTimeout(() => this.afterSectChange(), 0);
		},
	};
}

export function layoutOf(ed: DocxEditor | null | undefined): LayoutController | null {
	return ((ed as unknown as { layout?: LayoutController })?.layout) ?? null;
}

extensions.push({
	name: "layout",
	onLoad: (doc) => readDefaults(doc),
	styleParagraph,
	styleRun,
	afterRender: (doc, page, body) => {
		const tab = doc.ext.layoutDefaultTab as number | undefined;
		if (tab) page.style.setProperty("--docx-tab", tab + "px");
		const secs = readSections(doc, body);
		const fin = secs[secs.length - 1];
		if (fin && VERTICAL.has(fin.textDirection)) body.style.writingMode = "vertical-rl";
	},
	afterReconcile: (doc) => { (doc.ext.layoutCtrl as LayoutController | undefined)?.hf.reconcile(); },
	beforeZip: async (doc) => {
		const c = doc.ext.layoutCtrl as LayoutController | undefined;
		if (c) await c.hf.writeParts(referencedRids(doc));
	},
});

editorFeatures.push({
	name: "layout",
	attach(ed) {
		// needs a real layout engine (not jsdom): ranges with client rects and mutation observers
		const w = ed.root.ownerDocument.defaultView as (Window & typeof globalThis) | null;
		if (!w || typeof w.MutationObserver !== "function" || typeof w.Range?.prototype?.getClientRects !== "function" || typeof w.CSSStyleSheet !== "function") return;
		const c = new LayoutController(ed);
		(ed as unknown as { layout: LayoutController }).layout = c;
		c.buildUi();
		c.wrapColumns();
		ed.snapshotters.push(c.snapshotter);
		ed.changeListeners.push(() => c.onChange());
		c.hf.onEdit = () => { ed.hooks.onChange(); for (const l of ed.changeListeners) l(); };
		// typing in headers and footers: undo snapshots, read only mode
		ed.on(c.hfLayer, "beforeinput", (e) => {
			const ie = e as InputEvent;
			if (!ed.editing) { ie.preventDefault(); return; }
			if (ie.defaultPrevented) return; // handled earlier (track changes records its own undo step)
			if (ie.inputType === "historyUndo") { ie.preventDefault(); ed.undo(); return; }
			if (ie.inputType === "historyRedo") { ie.preventDefault(); ed.redo(); return; }
			if (ie.inputType === "insertFromDrop") { ie.preventDefault(); return; }
			ed.record(ie.inputType.startsWith("delete") ? "delete" : ie.inputType === "insertParagraph" ? "break" : "type", false, ie.data);
		});
		// typing in a header or footer groups into undo steps like typing in the body
		ed.on(c.hfLayer, "input", () => { (ed as unknown as { noteTyped?: () => void }).noteTyped?.(); });
		ed.on(ed.root.ownerDocument, "selectionchange", () => c.updateStatus());
		const mo = new MutationObserver(() => {
			const on = ed.root.classList.contains("is-editing");
			if (on !== c.hf.editable) { c.hf.editable = on; c.hf.instances.forEach((i) => (i.contentEditable = on ? "true" : "false")); }
		});
		mo.observe(ed.root, { attributes: true, attributeFilter: ["class"] });
		ed.page.addEventListener("load", () => c.schedule(60), true);
		const fonts = (ed.root.ownerDocument as Document & { fonts?: FontFaceSet }).fonts;
		let alive = true;
		fonts?.ready.then(() => { if (alive) c.schedule(0); });
		c.setMode(c.unsupported ? "web" : "page");
		return () => {
			alive = false;
			mo.disconnect();
			if (c.timer) window.clearTimeout(c.timer);
			c.closeMenu();
			c.leaderLayer?.remove();
			c.deco.destroy();
			delete ed.doc.ext.layoutCtrl;
			delete ed.doc.ext.layout;
		};
	},
});

// keep the doc.parts listing of created parts in sync for other code that reads it
void wKid;
