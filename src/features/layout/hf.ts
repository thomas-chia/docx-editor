/*
 * Headers and footers in page view.
 *
 * Every header/footer part has a detached "store" element holding its rendered content
 * (rendered once by the engine, so its paragraphs have ids and recorded signatures).
 * Each page shows a decorated copy of the store (page numbers, watermark shapes hidden).
 * Typing in a copy makes its undecorated content the new store and refreshes the other
 * copies. On save the store is reconciled into the part's own XML tree with the same
 * paragraph engine as the body (unchanged paragraphs keep their XML), and the part is
 * written only when its XML actually changed, so untouched parts stay byte identical.
 * "Add header/footer" creates a new part, relationship, content type and reference.
 */
import { DocxDocument, Part, W, R, V, A, WP, PKG_REL, XML_DECL, wKid, wKids, wAttr, formatNumber, isW } from "../../engine";
import { Section, HfKind, HfType, setSect } from "./sections";
import type { PageBox } from "./paginate";

const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const REL_TYPE = (k: HfKind) => `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${k}`;
const CT_TYPE = (k: HfKind) => `application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml`;

export interface HfPart {
	path: string; kind: HfKind; xml: XMLDocument; part: Part;
	store: HTMLElement; /** serialization the zip entry currently holds */ initial: string; touched: boolean; created: boolean; rid: string | null;
	heights: Map<number, number>;
	/** serialization at load, and the part's text in the file as loaded (read before the first write) */
	loaded?: string; raw?: string | null;
}

export interface Watermark { text?: string; color?: string; font?: string; rotate: number; img?: string; opacity: number }

const serialize = (x: XMLDocument) => XML_DECL + new XMLSerializer().serializeToString(x).replace(/^\s*<\?xml[^>]*\?>\s*/, "");

export class HeaderFooters {
	parts = new Map<string, HfPart>();
	added = new Map<string, string>(); // rid -> path for parts created in this session
	instances = new Map<string, HTMLElement>(); // `${kind}:${page}` -> element
	editable = false;
	onEdit: (p: HfPart, inst: HTMLElement) => void = () => {};

	constructor(public doc: DocxDocument, public layer: HTMLElement) {}

	pathOf(rid: string | undefined): string | null {
		if (!rid) return null;
		for (const hp of this.parts.values()) if (hp.created && hp.rid === rid) return hp.path;
		const rel = this.doc.mainPart.rels.get(rid);
		if (rel && !rel.external) return rel.target;
		return this.added.get(rid) ?? null;
	}

	get(path: string, kind: HfKind): HfPart | null {
		let hp = this.parts.get(path);
		if (hp) return hp;
		const xml = this.doc.parts.get(path);
		const part = this.doc.partRels.get(path);
		if (!xml || !part) return null;
		const store = this.doc.h("div", "docx-hf-store");
		this.doc.renderBlocks(xml.documentElement, store, part, true);
		if (!store.firstChild) this.doc.appendEmptyParagraph(store);
		hp = { path, kind, xml, part, store, initial: serialize(xml), touched: false, created: false, rid: null, heights: new Map() };
		hp.loaded = hp.initial;
		this.parts.set(path, hp);
		return hp;
	}

	typeFor(s: Section, pg: PageBox, evenOdd: boolean): HfType {
		if (s.titlePg && pg.firstOfSect) return "first";
		if (evenOdd && pg.number % 2 === 0) return "even";
		return "default";
	}

	partFor(s: Section, kind: HfKind, type: HfType): HfPart | null {
		const path = this.pathOf(s.refs[kind][type]);
		return path ? this.get(path, kind) : null;
	}

	/** Height of the part's content at a given width (cached until edited). */
	height(hp: HfPart, width: number): number {
		const key = Math.round(width);
		const c = hp.heights.get(key);
		if (c !== undefined) return c;
		const m = this.doc.h("div", "docx-hf docx-hf-measure");
		m.style.width = width + "px";
		for (const n of Array.from(hp.store.childNodes)) m.appendChild(n.cloneNode(true));
		this.layer.appendChild(m);
		const text = (m.textContent ?? "").trim();
		const h = text || m.querySelector("img") ? m.offsetHeight : 0;
		m.remove();
		hp.heights.set(key, h);
		return h;
	}

	/** Places a decorated copy of the right header and footer on every page. */
	place(pages: PageBox[], sections: Section[], evenOdd: boolean, total: number, base: Section, sheets: HTMLElement[]) {
		const keep = new Set<string>();
		const active = this.layer.ownerDocument.activeElement;
		for (const pg of pages) {
			if (pg.blank) continue;
			const s = sections[pg.sect] ?? base;
			const type = this.typeFor(s, pg, evenOdd);
			for (const kind of ["header", "footer"] as HfKind[]) {
				const hp = this.partFor(s, kind, type);
				const key = `${kind}:${pg.index}`;
				if (!hp) continue;
				keep.add(key);
				let inst = this.instances.get(key);
				const fresh = !inst || inst.dataset.part !== hp.path;
				if (!inst) {
					inst = this.doc.h("div", "docx-hf docx-hf-" + kind);
					this.bind(inst);
					this.layer.appendChild(inst);
					this.instances.set(key, inst);
				}
				inst.dataset.part = hp.path;
				inst.dataset.page = String(pg.index);
				inst.contentEditable = this.editable ? "true" : "false";
				const w = s.w - s.mL - s.mR;
				inst.style.left = base.mL + "px";
				inst.style.width = w + "px";
				// a copy another one's edit made stale is refreshed even while it has the focus
				const focused = !!active && (inst === active || inst.contains(active)) && !this.stale.has(inst);
				this.stale.delete(inst);
				if (!focused && (fresh || inst.dataset.ver !== String(hp.heights.size + ":" + this.version(hp)))) {
					inst.replaceChildren(...Array.from(hp.store.childNodes).map((n) => n.cloneNode(true)));
					inst.dataset.ver = String(hp.heights.size + ":" + this.version(hp));
				}
				this.decorate(inst, pg, s, total, pages);
				if (kind === "header") { inst.style.top = pg.top + s.header + "px"; inst.style.bottom = ""; }
				else { const h = this.height(hp, w); inst.style.top = pg.top + pg.h - s.footer - h + "px"; }
				if (kind === "header") this.watermark(hp, sheets[pg.index]);
			}
		}
		for (const [key, el] of this.instances) if (!keep.has(key)) { el.remove(); this.instances.delete(key); }
	}

	/** Every header/footer part the sections reference (rendered on first use). */
	all(sections: Section[]): HfPart[] {
		const out = new Set<HfPart>();
		for (const s of sections) for (const kind of ["header", "footer"] as HfKind[]) for (const type of ["default", "first", "even"] as HfType[]) {
			const hp = this.partFor(s, kind, type);
			if (hp) out.add(hp);
		}
		return [...out];
	}

	/** The part of a store or of a page copy. */
	partOf(el: HTMLElement): HfPart | null {
		for (const hp of this.parts.values()) if (hp.store === el) return hp;
		return this.parts.get(el.dataset.part ?? "") ?? null;
	}

	/** Copies to refresh at the next placement even if focused. */
	stale = new WeakSet<HTMLElement>();

	/**
	 * A feature changed a part's store, or one of its page copies (that copy then becomes the
	 * store): the part is saved, and every other copy is refreshed at the next placement.
	 */
	edited(hp: HfPart, from: HTMLElement) {
		if (from !== hp.store) {
			const clean = from.cloneNode(true) as HTMLElement;
			sanitize(clean);
			hp.store.replaceChildren(...Array.from(clean.childNodes));
		}
		hp.touched = true;
		this.bump(hp);
		for (const inst of this.instances.values()) if (inst.dataset.part === hp.path && inst !== from) this.stale.add(inst);
		if (from !== hp.store) from.dataset.ver = String(hp.heights.size + ":" + this.version(hp));
	}

	vers = new WeakMap<HfPart, number>();
	version(hp: HfPart) { return this.vers.get(hp) ?? 0; }
	bump(hp: HfPart) { this.vers.set(hp, this.version(hp) + 1); hp.heights.clear(); }

	bind(inst: HTMLElement) {
		inst.addEventListener("input", () => {
			const hp = this.parts.get(inst.dataset.part ?? "");
			if (!hp) return;
			const clean = inst.cloneNode(true) as HTMLElement;
			sanitize(clean);
			hp.store.replaceChildren(...Array.from(clean.childNodes));
			hp.touched = true;
			this.bump(hp);
			inst.dataset.ver = String(hp.heights.size + ":" + this.version(hp));
			this.onEdit(hp, inst);
		});
		inst.addEventListener("paste", (e) => {
			e.preventDefault();
			const text = (e.clipboardData?.getData("text/plain") ?? "").replace(/\r\n?/g, "\n");
			const d = inst.ownerDocument;
			text.split("\n").forEach((line, i) => { if (i > 0) d.execCommand("insertParagraph"); if (line) d.execCommand("insertText", false, line); });
		});
		inst.addEventListener("drop", (e) => e.preventDefault());
	}

	// ------------------------------------------------------------ fields and watermarks

	decorate(inst: HTMLElement, pg: PageBox, s: Section, total: number, pages: PageBox[]) {
		const sectPages = pages.filter((p) => p.sect === pg.sect && !p.blank).length;
		inst.querySelectorAll<HTMLElement>("[data-pgnum]").forEach((e) => e.removeAttribute("data-pgnum"));
		const value = (instr: string): string | null => {
			const m = /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.exec(instr);
			if (!m) return null;
			const k = m[1].toUpperCase();
			if (k === "PAGE") return formatNumber(pg.number, s.pgFmt === "decimal" ? "decimal" : s.pgFmt);
			if (k === "NUMPAGES") return String(total);
			return String(sectPages);
		};
		inst.querySelectorAll<HTMLElement>("p").forEach((p) => {
			const stack: { instr: string; phase: "instr" | "result"; done: boolean }[] = [];
			const mark = (el: HTMLElement, v: string) => {
				const fs = getComputedStyle(el).fontSize;
				p.style.setProperty("--pgfs", fs);
				el.setAttribute("data-pgnum", v);
			};
			const walk = (n: Element) => {
				for (let c = n.firstElementChild as HTMLElement | null; c; c = c.nextElementSibling as HTMLElement | null) {
					const d = c.dataset;
					if (d.cid !== undefined) {
						const x = this.doc.nodes.get(d.cid);
						if (x && x.localName === "fldSimple") {
							const v = value(wAttr(x, "instr") ?? "");
							const res = Array.from(c.querySelectorAll<HTMLElement>("span[data-rid]")).filter((e) => e.textContent);
							if (v !== null && res.length) { mark(res[0], v); res.slice(1).forEach((e) => e.setAttribute("data-pgnum", "")); continue; }
						}
						walk(c); continue;
					}
					if (d.aid !== undefined) {
						const r = this.doc.nodes.get(d.aid);
						if (r) for (const k of Array.from(r.childNodes)) {
							if (!isW(k)) continue;
							if (k.localName === "fldChar") {
								const t = wAttr(k, "fldCharType");
								if (t === "begin") stack.push({ instr: "", phase: "instr", done: false });
								else if (t === "separate" && stack.length) stack[stack.length - 1].phase = "result";
								else if (t === "end" && stack.length) {
									const f = stack.pop()!;
									const v = value(f.instr);
									if (v !== null && !f.done) mark(c, v);
								}
							} else if (k.localName === "instrText" && stack.length) stack[stack.length - 1].instr += k.textContent ?? "";
						}
						continue;
					}
					// result value spans drawn by the objects feature for page fields (no run id)
					const isVal = c.classList.contains("docx-fieldval") && d.rid === undefined;
					if ((d.rid !== undefined || isVal) && stack.length) {
						const f = stack[stack.length - 1];
						if (f.phase === "result" && c.textContent) {
							const v = value(f.instr);
							if (v !== null) { if (!f.done) { mark(c, v); f.done = true; } else c.setAttribute("data-pgnum", ""); }
						}
						continue;
					}
					walk(c);
				}
			};
			walk(p);
		});
		// watermark shapes are drawn behind the page instead
		inst.querySelectorAll<HTMLElement>("[data-aid]").forEach((a) => {
			const r = this.doc.nodes.get(a.dataset.aid!);
			if (r && isWatermark(r)) a.setAttribute("data-wm", "");
		});
	}

	watermarks = new WeakMap<HfPart, Watermark | null>();
	watermark(hp: HfPart, sheet: HTMLElement | undefined) {
		if (!sheet) return;
		let wm = this.watermarks.get(hp);
		if (wm === undefined) { wm = findWatermark(this.doc, hp); this.watermarks.set(hp, wm); }
		let el = sheet.querySelector<HTMLElement>(":scope > .docx-watermark");
		if (!wm) { el?.remove(); return; }
		if (!el) { el = this.doc.h("div", "docx-watermark"); sheet.appendChild(el); }
		el.replaceChildren();
		if (wm.img) { const im = this.doc.h("img"); im.src = wm.img; el.appendChild(im); }
		else {
			const t = this.doc.h("span"); t.textContent = wm.text ?? "";
			t.style.color = wm.color ?? "#c0c0c0";
			if (wm.font) t.style.fontFamily = `"${wm.font}", sans-serif`;
			el.appendChild(t);
		}
		el.style.transform = `translate(-50%, -50%) rotate(${wm.rotate}deg)`;
		el.style.opacity = String(wm.opacity);
	}

	// ------------------------------------------------------------ save

	/** afterReconcile: write edited stores back into their XML trees. */
	reconcile() {
		for (const hp of this.parts.values()) {
			if (!hp.touched) continue;
			this.doc.reconcileBlocks(hp.store, hp.xml.documentElement, "cell");
		}
	}

	/** beforeZip: write changed or created parts (plus relationship and content type). */
	async writeParts(referenced: Set<string>) {
		const zip = this.doc.zip;
		const relsPath = (this.doc.mainPart.dir ? this.doc.mainPart.dir + "/" : "") + "_rels/" + this.doc.mainPart.path.split("/").pop() + ".rels";
		let rels: XMLDocument | null = null, ct: XMLDocument | null = null;
		const loadRels = async () => rels ??= new DOMParser().parseFromString(await zip.file(relsPath)!.async("string"), "application/xml");
		const loadCt = async () => ct ??= new DOMParser().parseFromString(await zip.file("[Content_Types].xml")!.async("string"), "application/xml");
		let relsDirty = false, ctDirty = false;
		for (const hp of this.parts.values()) {
			if (hp.created) {
				const target = hp.path.slice(this.doc.mainPart.dir ? this.doc.mainPart.dir.length + 1 : 0);
				const used = !!hp.rid && referenced.has(hp.rid);
				const rx = await loadRels();
				const existing = Array.from(rx.getElementsByTagNameNS(PKG_REL, "Relationship")).find((r) => r.getAttribute("Id") === hp.rid);
				const cx = await loadCt();
				const ov = Array.from(cx.getElementsByTagNameNS(CT_NS, "Override")).find((o) => o.getAttribute("PartName") === "/" + hp.path);
				if (used) {
					zip.file(hp.path, serialize(hp.xml));
					if (!existing) {
						const r = rx.createElementNS(PKG_REL, "Relationship");
						r.setAttribute("Id", hp.rid!); r.setAttribute("Type", REL_TYPE(hp.kind)); r.setAttribute("Target", target);
						rx.documentElement.appendChild(r); relsDirty = true;
					}
					if (!ov) {
						const o = cx.createElementNS(CT_NS, "Override");
						o.setAttribute("PartName", "/" + hp.path); o.setAttribute("ContentType", CT_TYPE(hp.kind));
						cx.documentElement.appendChild(o); ctDirty = true;
					}
				} else {
					if (zip.file(hp.path)) zip.remove(hp.path);
					if (existing) { existing.parentNode!.removeChild(existing); relsDirty = true; }
					if (ov) { ov.parentNode!.removeChild(ov); ctDirty = true; }
				}
				continue;
			}
			if (!hp.touched) continue;
			const out = serialize(hp.xml);
			// compare with what the zip holds: an undo back to the original after a save must be written too
			// back to the loaded XML (undo, reject all): the file's own bytes, not our serialization of them
			if (out !== hp.initial) {
				if (hp.raw === undefined) hp.raw = (await zip.file(hp.path)?.async("string")) ?? null;
				zip.file(hp.path, out === hp.loaded && hp.raw ? hp.raw : out);
				hp.initial = out;
			}
		}
		const ser = (x: XMLDocument) => XML_DECL + new XMLSerializer().serializeToString(x).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
		if (relsDirty && rels) zip.file(relsPath, ser(rels));
		if (ctDirty && ct) zip.file("[Content_Types].xml", ser(ct));
	}

	// ------------------------------------------------------------ add a header or footer

	/** Creates an empty header/footer part referenced from the given sectPr; returns it. */
	add(kind: HfKind, sect: Element, type: HfType = "default"): HfPart {
		const doc = this.doc;
		const dir = doc.mainPart.dir ? doc.mainPart.dir + "/" : "";
		let n = 1;
		const taken = (p: string) => !!doc.zip.file(p) || this.parts.has(p) || doc.parts.has(p);
		while (taken(`${dir}${kind}${n}.xml`)) n++;
		const path = `${dir}${kind}${n}.xml`;
		const relIds = new Set([...doc.mainPart.rels.keys(), ...this.added.keys(), ...[...this.parts.values()].map((h) => h.rid ?? "")]);
		let k = 1;
		while (relIds.has(`rIdDocxLayout${k}`)) k++;
		const rid = `rIdDocxLayout${k}`;
		const style = kind === "header" ? "Header" : "Footer";
		const pStyle = doc.styles.map.has(style) ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : "";
		const tag = kind === "header" ? "w:hdr" : "w:ftr";
		const xml = new DOMParser().parseFromString(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${tag} xmlns:w="${W}" xmlns:r="${R}"><w:p>${pStyle}</w:p></${tag}>`, "application/xml");
		const part: Part = { path, dir: doc.mainPart.dir, rels: new Map() };
		doc.parts.set(path, xml); doc.partRels.set(path, part);
		this.added.set(rid, path);
		const hp = this.get(path, kind)!;
		hp.created = true; hp.touched = true; hp.rid = rid;
		// reference in the section, in schema order (header references before footer references)
		const ref = doc.xml.createElementNS(W, `w:${kind}Reference`);
		ref.setAttributeNS(W, "w:type", type);
		ref.setAttributeNS(R, "r:id", rid);
		const refs = [...wKids(sect, "headerReference"), ...wKids(sect, "footerReference")];
		let before: Node | null = null;
		if (kind === "header") before = wKid(sect, "footerReference") ?? firstNonRef(sect);
		else before = firstNonRef(sect);
		void refs;
		sect.insertBefore(ref, before);
		if (type === "first") setSect(doc, sect, "titlePg", {});
		return hp;
	}
}

function firstNonRef(sect: Element): Node | null {
	for (let c = sect.firstChild; c; c = c.nextSibling) if (c.nodeType === 1 && !/^(header|footer)Reference$/.test((c as Element).localName)) return c;
	return null;
}

/** Removes the page view decorations from a copy before it becomes the store. */
export function sanitize(el: HTMLElement) {
	el.querySelectorAll("[data-pgnum]").forEach((e) => e.removeAttribute("data-pgnum"));
	el.querySelectorAll("[data-wm]").forEach((e) => e.removeAttribute("data-wm"));
	el.querySelectorAll<HTMLElement>("p").forEach((p) => p.style.removeProperty("--pgfs"));
}

export function isWatermark(r: Element): boolean {
	if (r.getElementsByTagNameNS(V, "textpath").length) return true;
	for (const s of Array.from(r.getElementsByTagNameNS(V, "shape"))) if (/WaterMark/i.test(s.getAttribute("id") ?? "")) return true;
	for (const a of Array.from(r.getElementsByTagNameNS(WP, "anchor"))) {
		if (a.getAttribute("behindDoc") === "1" && a.getElementsByTagNameNS(A, "blip").length) {
			const pos = a.getElementsByTagNameNS(WP, "positionH")[0];
			if (pos?.getAttribute("relativeFrom") === "margin" || pos?.getAttribute("relativeFrom") === "page") return true;
		}
	}
	return false;
}

function colorOf(fill: string): string {
	const f = fill.trim().split(/\s/)[0];
	if (/^#[0-9a-f]{3,6}$/i.test(f)) return f;
	if (/^[0-9a-f]{6}$/i.test(f)) return "#" + f;
	if (/^[a-z]+$/i.test(f)) return f;
	return "#c0c0c0";
}

export function findWatermark(doc: DocxDocument, hp: HfPart): Watermark | null {
	const root = hp.xml.documentElement;
	for (const r of Array.from(root.getElementsByTagNameNS(W, "r"))) {
		if (!isWatermark(r)) continue;
		const tp = Array.from(r.getElementsByTagNameNS(V, "textpath")).find((t) => t.hasAttribute("string"));
		const shape = (tp?.parentNode as Element | null) ?? r.getElementsByTagNameNS(V, "shape")[0];
		const style = shape?.getAttribute("style") ?? "";
		const rot = /rotation:\s*(-?[\d.]+)/.exec(style);
		const rotate = rot ? parseFloat(rot[1]) : 0;
		if (tp) {
			const ts = tp.getAttribute("style") ?? "";
			const font = /font-family:\s*&?quot;?"?([^;"&]+)/.exec(ts)?.[1];
			const fill = shape?.getAttribute("fillcolor") ?? "";
			const op = shape?.getElementsByTagNameNS(V, "fill")[0]?.getAttribute("opacity");
			let opacity = 0.35;
			if (op) { const v = op.endsWith("f") ? parseFloat(op) / 65536 : parseFloat(op); if (!isNaN(v)) opacity = Math.max(0.12, Math.min(0.6, v)); }
			return { text: tp.getAttribute("string") ?? "", color: colorOf(fill), font, rotate: rotate > 180 ? rotate - 360 : rotate, opacity };
		}
		const im = r.getElementsByTagNameNS(V, "imagedata")[0];
		const blip = r.getElementsByTagNameNS(A, "blip")[0];
		const id = im ? im.getAttributeNS(R, "id") ?? im.getAttribute("r:id") : blip ? blip.getAttributeNS(R, "embed") ?? blip.getAttribute("r:embed") : null;
		const rel = id ? hp.part.rels.get(id) : undefined;
		const url = rel && !rel.external ? doc.media.get(rel.target) : undefined;
		if (url) return { img: url, rotate, opacity: 0.3 };
	}
	return null;
}
