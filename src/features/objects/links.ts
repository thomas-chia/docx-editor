/*
 * Hyperlinks: insert (on the selection, or as new text), edit, remove, open, internal
 * links to headings and bookmarks. Everything is a DOM edit: a new link is an <a data-cid>
 * whose template is a freshly registered w:hyperlink element (r:id for external targets,
 * w:anchor for internal ones); editing swaps the template id; removing unwraps the <a>.
 * The link character formatting is the run override data-flnk (Hyperlink style when the
 * document has it, else blue underline).
 */
import { DocxDocument, RPR_ORDER, W, isSafeUrl, runOverrides, setOrdered, wAttr, wKid } from "../../engine";
import { DocxEditor, editorFeatures } from "../../editor";
import { MOD_IS_MAC, RT, addRel, editableAt, newRelId, partOfNode, styleIdByName } from "./pkg";

const LINK_COLOR = "0563C1";

function hyperlinkStyle(doc: DocxDocument): string | null {
	if (doc.styles.map.has("Hyperlink") && wAttr(doc.styles.map.get("Hyperlink")!, "type") === "character") return "Hyperlink";
	return styleIdByName(doc, "hyperlink", "character");
}

runOverrides.push({
	key: "flnk",
	// an explicit underline choice on the run (data-fu) wins over the link look, on screen and in the file
	css: (e, v, ctx) => {
		if (v === "1") {
			e.color = "#" + LINK_COLOR;
			if (ctx?.span.dataset.fu === undefined) e.u = true;
		} else {
			if (ctx?.span.dataset.fu === undefined) e.u = false;
			e.color = undefined;
		}
	},
	xml: (doc, rPr, v, ov) => {
		const st = hyperlinkStyle(doc);
		const cur = wAttr(wKid(rPr, "rStyle"), "val");
		if (v === "1") {
			if (st) setOrdered(doc.xml, rPr, "rStyle", RPR_ORDER, { val: st });
			else { setOrdered(doc.xml, rPr, "color", RPR_ORDER, { val: LINK_COLOR }); if (ov?.fu === undefined) setOrdered(doc.xml, rPr, "u", RPR_ORDER, { val: "single" }); }
		} else {
			if (cur && (cur === st || /hyperlink/i.test(cur))) setOrdered(doc.xml, rPr, "rStyle", RPR_ORDER, null);
			const col = wAttr(wKid(rPr, "color"), "val");
			if (col && (col.toUpperCase() === LINK_COLOR || wAttr(wKid(rPr, "color"), "themeColor") === "hyperlink")) setOrdered(doc.xml, rPr, "color", RPR_ORDER, null);
			const u = wKid(rPr, "u");
			if (u && ov?.fu === undefined) setOrdered(doc.xml, rPr, "u", RPR_ORDER, null);
		}
	},
});

// ---------------------------------------------------------------- targets

export interface LinkTarget { label: string; anchor: string | null; heading?: HTMLElement; level?: number }

function bookmarkStartsIn(doc: DocxDocument, root: HTMLElement): { el: HTMLElement; name: string }[] {
	const out: { el: HTMLElement; name: string }[] = [];
	root.querySelectorAll<HTMLElement>("[data-mid]").forEach((m) => {
		const x = doc.nodes.get(m.dataset.mid!);
		if (x && x.localName === "bookmarkStart" && x.namespaceURI === W) out.push({ el: m, name: wAttr(x, "name") ?? "" });
	});
	return out;
}

/** Headings (with their bookmark if one exists) and named bookmarks of the body. */
export function linkTargets(ed: DocxEditor): LinkTarget[] {
	const doc = ed.doc;
	const out: LinkTarget[] = [];
	const inBody = (e: Element) => !e.closest(".docx-notes, [data-aid], .docx-header, .docx-footer");
	ed.body.querySelectorAll<HTMLElement>("p.docx-heading").forEach((p) => {
		if (!inBody(p) || !p.textContent?.trim()) return;
		const bm = bookmarkStartsIn(doc, p).find((b) => b.name && b.name !== "_GoBack");
		out.push({ label: (p.dataset.num ? p.dataset.num + " " : "") + p.textContent.trim(), anchor: bm?.name ?? null, heading: p, level: parseInt(p.dataset.level ?? "1", 10) });
	});
	const seen = new Set(out.map((t) => t.anchor));
	for (const b of bookmarkStartsIn(doc, ed.body)) {
		if (!b.name || b.name.startsWith("_") || seen.has(b.name) || !inBody(b.el)) continue;
		seen.add(b.name);
		out.push({ label: "Bookmark: " + b.name, anchor: b.name });
	}
	return out;
}

function allBookmarkIds(doc: DocxDocument): number {
	let max = (doc.ext.objectsBmMax as number | undefined) ?? -1;
	const scan = (x: XMLDocument | null) => {
		if (!x) return;
		for (const t of ["bookmarkStart", "bookmarkEnd"]) for (const e of Array.from(x.getElementsByTagNameNS(W, t))) max = Math.max(max, parseInt(wAttr(e, "id") ?? "-1", 10) || 0);
	};
	scan(doc.xml);
	for (const x of doc.parts.values()) scan(x);
	const notes = doc.ext.objectsNotes as Record<string, { xml: XMLDocument | null }> | undefined;
	if (notes) for (const k of Object.keys(notes)) scan(notes[k].xml);
	doc.ext.objectsBmMax = max + 1;
	return max + 1;
}

function bookmarkNameTaken(doc: DocxDocument, ed: DocxEditor, name: string): boolean {
	for (const e of Array.from(doc.xml.getElementsByTagNameNS(W, "bookmarkStart"))) if (wAttr(e, "name") === name) return true;
	return bookmarkStartsIn(doc, ed.body).some((b) => b.name === name);
}

/** Puts a hidden bookmark around a heading paragraph (DOM markers) and returns its name. */
export function bookmarkHeading(ed: DocxEditor, p: HTMLElement, prefix = "_Ref"): string {
	const doc = ed.doc;
	const existing = bookmarkStartsIn(doc, p).find((b) => b.name && b.name !== "_GoBack" && (prefix !== "_Toc" || b.name.startsWith("_Toc")));
	if (existing) return existing.name;
	let name = "";
	do { name = prefix + String(Math.floor(100000000 + Math.random() * 899999999)); } while (bookmarkNameTaken(doc, ed, name));
	const id = String(allBookmarkIds(doc));
	const s = doc.xml.createElementNS(W, "w:bookmarkStart");
	s.setAttributeNS(W, "w:id", id); s.setAttributeNS(W, "w:name", name);
	const e = doc.xml.createElementNS(W, "w:bookmarkEnd");
	e.setAttributeNS(W, "w:id", id);
	const mk = (x: Element) => { const m = doc.h("span", "docx-marker"); m.contentEditable = "false"; m.dataset.mid = doc.reg(x); return m; };
	p.insertBefore(mk(s), p.firstChild);
	const filler = Array.from(p.childNodes).reverse().find((c) => (c as HTMLElement).tagName === "BR" && (c as HTMLElement).dataset.filler !== undefined);
	p.insertBefore(mk(e), filler ?? null);
	return name;
}

export function scrollToAnchor(ed: DocxEditor, name: string): boolean {
	const b = bookmarkStartsIn(ed.doc, ed.body).find((x) => x.name === name);
	const target = b?.el.closest<HTMLElement>("p") ?? b?.el;
	if (!target) return false;
	target.scrollIntoView({ block: "center" });
	target.classList.remove("docx-flash"); void target.offsetWidth; target.classList.add("docx-flash");
	window.setTimeout(() => target.classList.remove("docx-flash"), 1200);
	return true;
}

// ---------------------------------------------------------------- commands

function linkAt(ed: DocxEditor, r: Range | null): HTMLAnchorElement | null {
	if (!r) return null;
	const n = r.startContainer.nodeType === 1 ? (r.startContainer as Element) : r.startContainer.parentElement;
	const a = n?.closest<HTMLAnchorElement>("a[data-cid]");
	if (a && ed.body.contains(a)) return a;
	if (!r.collapsed) {
		const e = r.endContainer.nodeType === 1 ? (r.endContainer as Element) : r.endContainer.parentElement;
		const b = e?.closest<HTMLAnchorElement>("a[data-cid]");
		if (b && b === a) return b;
	}
	return null;
}

function makeTemplate(ed: DocxEditor, partPath: string, url: string | null, anchor: string | null, from?: Element): Element {
	const doc = ed.doc;
	const h = from ? (from.cloneNode(false) as Element) : doc.xml.createElementNS(W, "w:hyperlink");
	for (const a of Array.from(h.attributes)) if (a.localName === "id" || a.localName === "anchor") h.removeAttributeNode(a);
	if (url) {
		const id = newRelId(doc, partPath, "rIdLink");
		addRel(doc, partPath, { id, type: RT + "hyperlink", target: url, external: true });
		h.setAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r:id", id);
	} else if (anchor) h.setAttributeNS(W, "w:anchor", anchor);
	if (!from) h.setAttributeNS(W, "w:history", "1");
	return h;
}

function setLinkRuns(doc: DocxDocument, root: HTMLElement, v: "0" | "1") {
	root.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { s.dataset.flnk = v; doc.restyleSpan(s); });
}

function splitBoundaries(r: Range): Range {
	let sNode = r.startContainer, sOff = r.startOffset, eNode = r.endContainer, eOff = r.endOffset;
	if (eNode.nodeType === 3 && eOff > 0 && eOff < (eNode as Text).length) (eNode as Text).splitText(eOff);
	if (sNode.nodeType === 3 && sOff > 0 && sOff < (sNode as Text).length) {
		const nn = (sNode as Text).splitText(sOff);
		if (eNode === sNode) { eNode = nn; eOff = eOff - sOff; }
		sNode = nn; sOff = 0;
	}
	const out = sNode.ownerDocument!.createRange();
	out.setStart(sNode, sOff); out.setEnd(eNode, eOff);
	return out;
}

/** Normalizes a typed address: bare domains get https://, emails get mailto:. */
export function normalizeUrl(u: string): string {
	const t = u.trim();
	if (!t) return t;
	if (/^[a-z][a-z0-9+.-]*:/i.test(t)) return t;
	if (/^[^\s@/]+@[^\s@/]+\.[^\s@/]+$/.test(t)) return "mailto:" + t;
	if (t.startsWith("//")) return "https:" + t;
	return "https://" + t;
}

export interface LinkSpec { url?: string; anchor?: string; heading?: HTMLElement; text?: string }

/** Creates a link over the selection, or inserts `text` as a new link at the caret. */
export function applyLink(ed: DocxEditor, range: Range, spec: LinkSpec): HTMLAnchorElement | null {
	const doc = ed.doc;
	const existing = linkAt(ed, range);
	ed.record("link", true);
	let anchor = spec.anchor ?? null;
	if (!anchor && spec.heading) anchor = bookmarkHeading(ed, spec.heading);
	const url = spec.url ? normalizeUrl(spec.url) : null;
	if (!url && !anchor) return null;
	const part = partOfNode(doc, range.startContainer);
	const d = ed.root.ownerDocument;
	if (existing) {
		const tpl = doc.nodes.get(existing.dataset.cid!) ?? null;
		const h = makeTemplate(ed, part.path, url, anchor, tpl && tpl.localName === "hyperlink" ? tpl : undefined);
		existing.dataset.cid = doc.reg(h);
		existing.setAttribute("href", url ?? "#" + anchor);
		if (spec.text !== undefined && spec.text !== existing.textContent && spec.text) {
			const first = existing.querySelector<HTMLElement>("span[data-rid]");
			const sp = first ? (first.cloneNode(false) as HTMLElement) : doc.h("span");
			if (!first) sp.dataset.rid = "";
			sp.textContent = spec.text;
			existing.replaceChildren(sp);
		}
		setLinkRuns(doc, existing, "1");
		ed.changed();
		return existing;
	}
	const h = makeTemplate(ed, part.path, url, anchor);
	const a = doc.h("a", "docx-hyperlink");
	a.dataset.cid = doc.reg(h);
	a.setAttribute("href", url ?? "#" + anchor);
	if (range.collapsed || !range.toString().trim()) {
		const txt = spec.text || spec.url || (spec.heading?.textContent?.trim() ?? anchor ?? "");
		const n = range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement;
		const run = n?.closest<HTMLElement>("span[data-rid]");
		const sp = doc.h("span");
		sp.dataset.rid = run?.dataset.rid ?? "";
		if (!run) {
			const p = n?.closest("p");
			let prev: HTMLElement | null = null;
			p?.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { if (s.compareDocumentPosition(range.startContainer) & 4) prev = s; });
			if (prev) sp.dataset.rid = (prev as HTMLElement).dataset.rid!;
		}
		sp.textContent = txt;
		a.appendChild(sp);
		range.collapse(true);
		// insert at the caret, outside any run span
		const tmp = d.createElement("span");
		range.insertNode(tmp);
		let par = tmp.parentElement;
		while (par && par.tagName === "SPAN" && par.dataset.rid !== undefined) {
			const after = par.cloneNode(false) as HTMLElement;
			while (tmp.nextSibling) after.appendChild(tmp.nextSibling);
			par.parentNode!.insertBefore(tmp, par.nextSibling);
			if (after.firstChild) par.parentNode!.insertBefore(after, tmp.nextSibling);
			if (!par.firstChild) par.remove();
			par = tmp.parentElement;
		}
		const host = tmp.parentElement;
		if (host && (host === ed.body || host.classList.contains("docx-cell") || host.classList.contains("docx-note-body"))) {
			const p = d.createElement("p"); host.insertBefore(p, tmp); p.appendChild(tmp);
		}
		tmp.replaceWith(a);
		setLinkRuns(doc, a, "1");
	} else {
		const r = splitBoundaries(range);
		const texts: Text[] = [];
		const tw = d.createTreeWalker(r.commonAncestorContainer.nodeType === 1 ? r.commonAncestorContainer : r.commonAncestorContainer.parentNode!, 4);
		for (let n = tw.nextNode(); n; n = tw.nextNode()) {
			const t = n as Text;
			if (!t.length || !r.intersectsNode(t)) continue;
			if (t === r.startContainer && r.startOffset >= t.length) continue;
			if (t === r.endContainer && r.endOffset === 0) continue;
			if (t.parentElement?.closest("[data-aid],[data-mid]")) continue;
			texts.push(t);
		}
		if (!texts.length) return null;
		const para = texts[0].parentElement!.closest("p");
		const inPara = texts.filter((t) => t.parentElement!.closest("p") === para);
		const spans = inPara.map((t) => doc.isolate(t));
		// unwrap links inside the selection (a link cannot contain a link)
		for (const s of spans) { const inner = s.closest<HTMLElement>("a[data-cid]"); if (inner) { inner.replaceWith(...Array.from(inner.childNodes)); } }
		const first = spans[0], last = spans[spans.length - 1];
		const cr = d.createRange(); cr.setStartBefore(first); cr.setEndAfter(last);
		let common = cr.commonAncestorContainer as HTMLElement;
		if (common.nodeType !== 1) common = common.parentElement!;
		const top = (n: Node) => { let x = n; while (x.parentNode && x.parentNode !== common) x = x.parentNode; return x; };
		const f = top(first), l = top(last);
		common.insertBefore(a, f);
		let cur: Node | null = f;
		while (cur) { const next: Node | null = cur === l ? null : cur.nextSibling; a.appendChild(cur); cur = next; }
		setLinkRuns(doc, a, "1");
	}
	const after = d.createRange(); after.setStartAfter(a); after.collapse(true);
	ed.select(after);
	ed.changed();
	return a;
}

export function removeLink(ed: DocxEditor, a: HTMLAnchorElement) {
	ed.record("unlink", true);
	setLinkRuns(ed.doc, a, "0");
	const kids = Array.from(a.childNodes);
	a.replaceWith(...kids);
	if (kids.length) {
		const r = ed.root.ownerDocument.createRange();
		r.setStartBefore(kids[0]); r.setEndAfter(kids[kids.length - 1]);
		ed.select(r);
	}
	ed.changed();
}

export function openLink(ed: DocxEditor, a: HTMLAnchorElement) {
	const href = a.getAttribute("href") ?? "";
	if (href.startsWith("#")) scrollToAnchor(ed, decodeURIComponent(href.slice(1)));
	else if (href && isSafeUrl(href)) ed.hooks.openLink(href);
}

// ---------------------------------------------------------------- dialog

export function openLinkDialog(ed: DocxEditor) {
	if (!ed.editing) return;
	const d = ed.root.ownerDocument;
	ed.captureRange();
	const range = ed.currentRange()?.cloneRange();
	if (!range) { ed.setStatus("Place the cursor in the text first", "error"); return; }
	if (!editableAt(ed.body, range.startContainer)) { ed.setStatus("Links cannot be added here", "error"); return; }
	ed.root.querySelector(".docx-link-dialog")?.remove();
	const existing = linkAt(ed, range);
	const box = d.createElement("div");
	box.className = "docx-link-dialog";
	const row = (label: string, input: HTMLElement) => { const l = d.createElement("label"); l.className = "docx-link-row"; const s = d.createElement("span"); s.textContent = label; l.append(s, input); box.appendChild(l); };
	const text = d.createElement("input"); text.type = "text"; text.className = "docx-link-text";
	const url = d.createElement("input"); url.type = "text"; url.className = "docx-link-url"; url.placeholder = "https://example.com";
	const sel = d.createElement("select"); sel.className = "docx-link-target dropdown";
	const none = d.createElement("option"); none.value = ""; none.textContent = "Web address"; sel.appendChild(none);
	const targets = linkTargets(ed);
	targets.forEach((t, i) => { const o = d.createElement("option"); o.value = String(i); o.textContent = (t.level && t.level > 1 ? "  ".repeat(t.level - 1) : "") + t.label.slice(0, 80); sel.appendChild(o); });
	const href = existing?.getAttribute("href") ?? "";
	if (existing) {
		text.value = existing.textContent ?? "";
		if (href.startsWith("#")) { const i = targets.findIndex((t) => t.anchor === href.slice(1)); if (i >= 0) sel.value = String(i); }
		else url.value = href;
	} else text.value = range.toString();
	const needText = !existing && (range.collapsed || !range.toString().trim());
	row("Text", text);
	if (!needText && !existing) (text.parentElement as HTMLElement).style.display = "none";
	row("Link to", sel);
	row("Address", url);
	const syncKind = () => { (url.parentElement as HTMLElement).style.display = sel.value ? "none" : ""; };
	sel.addEventListener("change", syncKind);
	syncKind();
	const btns = d.createElement("div"); btns.className = "docx-link-buttons";
	const mk = (label: string, cls: string, fn: () => void) => { const b = d.createElement("button"); b.textContent = label; b.className = cls; b.addEventListener("mousedown", (e) => e.preventDefault()); b.addEventListener("click", (e) => { e.preventDefault(); fn(); }); btns.appendChild(b); return b; };
	const close = () => { box.remove(); ed.body.focus({ preventScroll: true } as FocusOptions); };
	const apply = () => {
		const t = sel.value ? targets[parseInt(sel.value, 10)] : null;
		if (!t && !url.value.trim()) { url.focus(); return; }
		ed.body.focus({ preventScroll: true } as FocusOptions);
		ed.select(range);
		applyLink(ed, range, t ? { anchor: t.anchor ?? undefined, heading: t.anchor ? undefined : t.heading, text: needText || existing ? text.value : undefined } : { url: url.value, text: needText || existing ? text.value : undefined });
		box.remove();
	};
	mk(existing ? "Update" : "Insert link", "mod-cta docx-link-apply", apply);
	if (existing) {
		mk("Remove link", "docx-link-remove", () => { box.remove(); removeLink(ed, existing); });
		mk("Open", "docx-link-open", () => { box.remove(); openLink(ed, existing); });
	}
	mk("Cancel", "docx-link-cancel", close);
	box.appendChild(btns);
	box.addEventListener("keydown", (e) => {
		if (e.key === "Enter") { e.preventDefault(); e.stopPropagation(); apply(); }
		else if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); close(); }
		e.stopPropagation();
	});
	ed.root.appendChild(box);
	// a click anywhere else dismisses it (a forgotten dialog would later link whatever its old range then held)
	const outside = (e: MouseEvent) => {
		if (box.isConnected && box.contains(e.target as Node)) return;
		d.removeEventListener("mousedown", outside, true);
		box.remove();
	};
	d.addEventListener("mousedown", outside, true);
	// place under the selection
	const rr = range.getBoundingClientRect();
	const root = ed.root.getBoundingClientRect();
	box.style.left = Math.max(8, Math.min(rr.left - root.left, root.width - 340)) + "px";
	box.style.top = Math.max(40, rr.bottom - root.top + 6) + "px";
	(needText ? text : sel.value ? sel : url).focus();
}

// ---------------------------------------------------------------- editor glue

editorFeatures.push({
	name: "objects-links",
	attach(ed) {
		const d = ed.root.ownerDocument;
		ed.keyHandlers.push((e) => {
			const mod = MOD_IS_MAC ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey;
			if (mod && !e.shiftKey && !e.altKey && e.key.toLowerCase() === "k" && ed.editing && ed.body.contains(e.target as Node)) {
				e.preventDefault(); e.stopPropagation();
				openLinkDialog(ed);
				return true;
			}
			return false;
		});
		// internal links: follow in reading mode, or with Mod+click while editing
		ed.on(ed.body, "click", (e) => {
			const a = (e.target as HTMLElement)?.closest?.<HTMLAnchorElement>("a[href^='#']");
			if (!a) return;
			if (!ed.editing || e.metaKey || e.ctrlKey) { e.preventDefault(); openLink(ed, a); }
		});
		// hover shows the address
		const tip = d.createElement("div");
		tip.className = "docx-link-tip";
		tip.style.display = "none";
		ed.root.appendChild(tip);
		ed.on(ed.body, "mouseover", (e) => {
			const a = (e.target as HTMLElement)?.closest?.<HTMLAnchorElement>("a[href]");
			if (!a || !ed.body.contains(a)) { tip.style.display = "none"; return; }
			const href = a.getAttribute("href") ?? "";
			if (!href) { tip.style.display = "none"; return; }
			let label = href;
			if (href.startsWith("#")) {
				const name = decodeURIComponent(href.slice(1));
				const b = bookmarkStartsIn(ed.doc, ed.body).find((x) => x.name === name);
				label = "Go to: " + ((b?.el.closest("p")?.textContent ?? "").trim().slice(0, 60) || name);
			}
			tip.textContent = label + (ed.editing ? (MOD_IS_MAC ? "  (Cmd+click to open)" : "  (Ctrl+click to open)") : "");
			const r = a.getBoundingClientRect(), root = ed.root.getBoundingClientRect();
			tip.style.display = "";
			tip.style.left = Math.max(4, r.left - root.left) + "px";
			tip.style.top = r.bottom - root.top + 4 + "px";
		});
		ed.on(ed.body, "mouseout", (e) => { if (!(e.relatedTarget as HTMLElement)?.closest?.("a[href]")) tip.style.display = "none"; });
		ed.on(ed.scroller, "scroll", () => { tip.style.display = "none"; }, { passive: true });
		return () => { tip.remove(); ed.root.querySelector(".docx-link-dialog")?.remove(); };
	},
});
