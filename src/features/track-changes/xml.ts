/*
 * Tracked changes, engine side: rendering of existing revisions, the override keys that
 * write w:rPrChange / w:pPrChange / paragraph mark revisions, post reconcile fixes
 * (w:delText, unique ids, no op changes) and w:trackRevisions in settings.xml.
 */
import {
	DocxDocument, W, XML_DECL, PKG_REL, PPR_ORDER, extensions, runOverrides, paraOverrides,
	isEl, isW, wKid, wKids, wAttr, onOff, setOrdered, SIMPLE_RUN_KIDS, normPath, readPPr,
} from "../../engine";
import { KEY_MARK, KEY_PCHANGE, KEY_RCHANGE, REV_NAMES, WRAP_KINDS, nextId, parseRev, revJson, tooltip, trackState } from "./config";

const MARK_KINDS = new Set(WRAP_KINDS);
const REV_SET = new Set(REV_NAMES);

function wEl(doc: DocxDocument, name: string): Element {
	return doc.xml.createElementNS(W, "w:" + name);
}

/** Id for a revision generated from an override value: stable across saves for the same value. */
function idFor(doc: DocxDocument, key: string): string {
	const s = trackState(doc);
	let id = s.idCache.get(key);
	if (!id) { id = nextId(doc); s.idCache.set(key, id); }
	return id;
}

function stamp(doc: DocxDocument, el: Element, author: string, date: string, key: string) {
	el.setAttributeNS(W, "w:id", idFor(doc, key));
	el.setAttributeNS(W, "w:author", author);
	el.setAttributeNS(W, "w:date", date);
}

/** The paragraph mark revision element (w:pPr/w:rPr/w:ins|del|moveFrom|moveTo) of an XML paragraph. */
export function xmlMark(p: Element | null | undefined): Element | null {
	const rPr = wKid(wKid(p ?? null, "pPr"), "rPr");
	return wKids(rPr).find((k) => MARK_KINDS.has(k.localName)) ?? null;
}

/**
 * Records a paragraph property change made now: the old properties are the paragraph's XML
 * pPr as it stands (plus the overrides it carried before), kept in the stash under a new id.
 */
export function stashParaChange(doc: DocxDocument, xmlP: Element | null, before: Record<string, string>, author: string, date: string): string {
	const old = wEl(doc, "pPr");
	// the paragraph's properties as loaded (the engine reapplies overrides to these on every rebuild)
	const base = xmlP && doc.pristinePPr.has(xmlP) ? doc.pristinePPr.get(xmlP)! : wKid(xmlP, "pPr");
	for (const k of wKids(base)) if (!["rPr", "sectPr", "pPrChange"].includes(k.localName)) old.appendChild(k.cloneNode(true));
	for (const [key, val] of Object.entries(before)) paraOverrides.find((o) => o.key === key && o.key !== KEY_PCHANGE && o.key !== KEY_MARK)?.xml(doc, old, val, xmlP ?? old);
	const id = nextId(doc);
	const ch = wEl(doc, "pPrChange");
	ch.setAttributeNS(W, "w:id", id);
	ch.setAttributeNS(W, "w:author", author);
	ch.setAttributeNS(W, "w:date", date);
	ch.appendChild(old);
	trackState(doc).pStash.set(id, { change: ch, current: null, state: "new" });
	return id;
}

/** w:rPrChange of the run an element's data-rid points at. */
export function baseRPrChange(doc: DocxDocument, span: HTMLElement): Element | null {
	const r = span.dataset.rid ? doc.nodes.get(span.dataset.rid) : undefined;
	return wKid(wKid(r ?? null, "rPr"), "rPrChange");
}

// ------------------------------------------------------------------ overrides

/** w:rPrChange. Registered first so it sees the run's rPr before other overrides change it. */
runOverrides.unshift({
	key: KEY_RCHANGE,
	css: () => { /* shown through CSS on the attribute */ },
	xml: (doc, rPr, v) => {
		const cur = wKid(rPr, "rPrChange");
		if (v === "") { if (cur) rPr.removeChild(cur); return; }
		const info = parseRev(v);
		if (!info || cur) return; // an older baseline from the file wins
		const old = rPr.cloneNode(true) as Element;
		for (const k of wKids(old)) if (k.localName === "rPrChange" || MARK_KINDS.has(k.localName)) old.removeChild(k);
		for (const [key, val] of Object.entries(info.o ?? {})) runOverrides.find((o) => o.key === key && o.key !== KEY_RCHANGE)?.xml(doc, old, val);
		const ch = wEl(doc, "rPrChange");
		stamp(doc, ch, info.a, info.d, "r" + v);
		ch.appendChild(old);
		rPr.appendChild(ch);
	},
});

/**
 * w:pPrChange. Also first, so the old properties are taken before style or alignment overrides apply.
 * Values: session json (new change), file json with "i" (keep the file's change), "" (none),
 * "accept|<id>", and "reject|<jc>|<id>" (restore the old properties; <jc> is shown until then).
 */
paraOverrides.unshift({
	key: KEY_PCHANGE,
	props: (para, _run, v) => { if (v.startsWith("reject|")) para.jc = v.split("|")[1] || undefined; },
	// a rejected change shows the old direct properties (numbering, indents...) until the save
	// writes them: after an autosave the paragraph's XML already holds the new ones
	direct: (direct, v, doc, p) => {
		if (!v.startsWith("reject|")) return;
		const change = trackState(doc).pStash.get(v.split("|")[2] ?? "")?.change ?? wKid(wKid(p ?? null, "pPr"), "pPrChange");
		if (!change) return;
		for (const k of Object.keys(direct)) delete (direct as Record<string, unknown>)[k];
		Object.assign(direct, readPPr(wKid(change, "pPr")));
	},
	xml: (doc, pPr, v, p) => {
		const cur = wKid(pPr, "pPrChange");
		const stash = trackState(doc).pStash;
		const props = () => wKids(pPr).filter((k) => !["rPr", "sectPr", "pPrChange"].includes(k.localName));
		const snapshot = () => { const e = wEl(doc, "pPr"); for (const k of props()) e.appendChild(k.cloneNode(true)); return e; };
		const setProps = (src: Element | null) => {
			for (const k of props()) pPr.removeChild(k);
			const before = wKid(pPr, "rPr") ?? wKid(pPr, "sectPr") ?? wKid(pPr, "pPrChange");
			for (const k of wKids(src)) pPr.insertBefore(k.cloneNode(true), before);
		};
		if (v === "") { if (cur) pPr.removeChild(cur); return; }
		if (v.startsWith("accept|")) {
			const st = stash.get(v.slice(7));
			if (st && st.state === "old" && st.current) { setProps(st.current); st.state = "new"; }
			if (cur) pPr.removeChild(cur);
			return;
		}
		if (v.startsWith("reject|")) {
			const st = stash.get(v.split("|")[2] ?? "");
			const change = cur ?? st?.change ?? null;
			if (!change) return;
			if (st) { if (st.state === "new") st.current = snapshot(); st.state = "old"; }
			setProps(wKid(change, "pPr"));
			if (cur) pPr.removeChild(cur);
			return;
		}
		const info = parseRev(v);
		if (!info) return;
		if (info.i) {
			const st = stash.get(info.i);
			if (!st) return;
			if (st.state === "old" && st.current) { setProps(st.current); st.state = "new"; }
			if (!cur) pPr.appendChild(st.change.cloneNode(true));
			return;
		}
		if (cur) return;
		const old = wEl(doc, "pPr");
		for (const k of props()) old.appendChild(k.cloneNode(true));
		for (const [key, val] of Object.entries(info.o ?? {})) paraOverrides.find((o) => o.key === key && o.key !== KEY_PCHANGE && o.key !== KEY_MARK)?.xml(doc, old, val, p);
		const ch = wEl(doc, "pPrChange");
		stamp(doc, ch, info.a, info.d, "p" + v);
		ch.appendChild(old);
		pPr.appendChild(ch);
	},
});

/** Paragraph mark revision. */
paraOverrides.push({
	key: KEY_MARK,
	xml: (doc, pPr, v) => {
		let rPr = wKid(pPr, "rPr");
		const existing = wKids(rPr).filter((k) => MARK_KINDS.has(k.localName));
		const info = parseRev(v);
		if (info && existing.length === 1 && existing[0].localName === info.k && wAttr(existing[0], "author") === info.a && wAttr(existing[0], "date") === info.d) return;
		for (const k of existing) rPr!.removeChild(k);
		if (!info) {
			if (rPr && existing.length && !rPr.firstChild) pPr.removeChild(rPr);
			return;
		}
		if (!rPr) {
			setOrdered(doc.xml, pPr, "rPr", PPR_ORDER, {});
			rPr = wKid(pPr, "rPr")!;
		}
		const m = wEl(doc, info.k);
		stamp(doc, m, info.a, info.d, "m" + v);
		if (info.i) m.setAttributeNS(W, "w:id", info.i);
		rPr.insertBefore(m, rPr.firstChild);
	},
});

// ------------------------------------------------------------------ render

function isDelRunKid(c: Element): boolean {
	if (c.namespaceURI !== W) return false;
	if (c.localName === "delText") return true;
	if (c.localName === "br") { const t = wAttr(c, "type"); return !t || t === "textWrapping"; }
	return SIMPLE_RUN_KIDS.has(c.localName);
}

function renderDeletedRun(doc: DocxDocument, r: Element, out: HTMLElement, run: Parameters<DocxDocument["runProps"]>[1]): boolean {
	const kids = wKids(r);
	if (!kids.some((k) => k.localName === "delText") || !kids.every(isDelRunKid)) return false;
	for (let c = r.firstChild; c; c = c.nextSibling) if (isEl(c) && c.namespaceURI !== W) return false;
	const props = doc.runProps(r, run);
	const span = doc.h("span");
	span.dataset.rid = doc.reg(r);
	doc.setEffective(span, props);
	doc.applyRunCss(span, props);
	let buf = "";
	const flush = () => { if (buf) { span.appendChild(doc.hdoc.createTextNode(buf)); buf = ""; } };
	for (const c of kids) {
		switch (c.localName) {
			case "t": case "delText": buf += c.textContent ?? ""; break;
			case "tab": buf += "\t"; break;
			case "noBreakHyphen": buf += "‑"; break;
			case "softHyphen": buf += "­"; break;
			case "br": case "cr": flush(); span.appendChild(doc.h("br")); break;
		}
	}
	flush();
	if (span.firstChild) out.appendChild(span);
	return true;
}

export function wrapperTitle(kind: string, author: string | null, date: string | null) {
	return tooltip(kind, author, date);
}

extensions.push({
	name: "track-changes",
	async onLoad(doc) {
		const s = trackState(doc);
		const dir = doc.mainPart.dir;
		let path: string | null = null;
		for (const rel of doc.mainPart.rels.values()) if (!rel.external && /(^|\/)settings\.xml$/.test(rel.target)) path = rel.target;
		if (!path && doc.zip.file((dir ? dir + "/" : "") + "settings.xml")) path = (dir ? dir + "/" : "") + "settings.xml";
		s.settingsPath = path;
		if (path) {
			try {
				const sx = await doc.parseXml(path);
				const tr = sx ? wKid(sx.documentElement, "trackRevisions") : null;
				s.fileOn = s.on = !!tr && onOff(tr);
			} catch { /* unreadable settings: leave tracking off */ }
		}
		// id space: every w:id in the main part and in the parts that share it
		const scan = (x: Document | XMLDocument | null, into: Set<string> | null) => {
			if (!x) return;
			const all = x.getElementsByTagName("*");
			for (let i = 0; i < all.length; i++) {
				const e = all[i];
				const v = e.namespaceURI === W ? wAttr(e, "id") : null;
				if (v === null) continue;
				const n = parseInt(v, 10);
				if (!isNaN(n) && n > s.maxId) s.maxId = n;
				into?.add(v);
			}
		};
		scan(doc.xml, null);
		for (const px of doc.parts.values()) scan(px, s.foreignIds);
		for (const rel of doc.mainPart.rels.values()) {
			if (rel.external || !/(comments|footnotes|endnotes)[^/]*\.xml$/.test(rel.target)) continue;
			try { scan(await doc.parseXml(rel.target), s.foreignIds); } catch { /* ignore */ }
		}
		for (const name of REV_NAMES) {
			const list = doc.xml.getElementsByTagNameNS(W, name);
			for (let i = 0; i < list.length; i++) s.originals.add(list[i]);
		}
	},
	renderInline(doc, el, out, pc) {
		if (!isW(el) || !MARK_KINDS.has(el.localName)) return false;
		const span = doc.h("span", "docx-tc docx-tc-" + el.localName);
		span.dataset.cid = doc.reg(el);
		span.dataset.tc = el.localName;
		span.title = tooltip(el.localName, wAttr(el, "author"), wAttr(el, "date"));
		doc.renderInline(el, span, pc);
		out.appendChild(span);
		return true;
	},
	renderRun(doc, r, out, pc) {
		return renderDeletedRun(doc, r, out, pc.run);
	},
	afterRender(doc, _page, body) {
		const touched = new Set<HTMLElement>();
		body.querySelectorAll<HTMLElement>("p[data-pid]").forEach((p) => {
			if (p.closest("[data-aid]")) return;
			const x = doc.nodes.get(p.dataset.pid!);
			const m = xmlMark(x);
			if (m) { p.dataset[KEY_MARK] = revJson({ k: m.localName, a: wAttr(m, "author") ?? "", d: wAttr(m, "date") ?? "", i: wAttr(m, "id") ?? undefined }); touched.add(p); }
			const pc = wKid(wKid(x ?? null, "pPr"), "pPrChange");
			if (pc) {
				const st = trackState(doc);
				let id = wAttr(pc, "id") ?? "";
				if (!id || st.pStash.has(id)) id = id || nextId(doc);
				if (!st.pStash.has(id)) st.pStash.set(id, { change: pc.cloneNode(true) as Element, current: null, state: "new" });
				p.dataset[KEY_PCHANGE] = revJson({ k: "pPrChange", a: wAttr(pc, "author") ?? "", d: wAttr(pc, "date") ?? "", i: id });
				touched.add(p);
			}
		});
		body.querySelectorAll<HTMLElement>("span[data-rid]").forEach((sp) => {
			if (sp.closest("[data-aid]")) return;
			const ch = baseRPrChange(doc, sp);
			if (!ch) return;
			sp.dataset[KEY_RCHANGE] = revJson({ k: "rPrChange", a: wAttr(ch, "author") ?? "", d: wAttr(ch, "date") ?? "" });
			sp.title = tooltip("rPrChange", wAttr(ch, "author"), wAttr(ch, "date"));
			const p = sp.closest<HTMLElement>("p[data-pid]");
			if (p) touched.add(p);
		});
		for (const p of touched) doc.sigs.set(p.dataset.pid!, doc.sig(p));
	},
	afterReconcile(doc) {
		// only rebuilt paragraphs: an untouched one (e.g. a file's w:moveFrom holding w:t) stays byte identical
		fixDeletedText(doc, doc.body, true);
		dropNoopChanges(doc);
		assignIds(doc);
		fixNoteParts(doc);
	},
	async beforeZip(doc) {
		fixHeaderFooterParts(doc);
		await writeSettings(doc);
	},
});

// ------------------------------------------------------------------ save fixes

function inDeletion(el: Element): boolean {
	for (let a = el.parentNode; a && isEl(a); a = a.parentNode) {
		if (isW(a as Element, "del") || isW(a as Element, "moveFrom")) {
			const pn = (a as Element).parentNode as Element | null;
			if (pn && (isW(pn, "rPr") || isW(pn, "trPr"))) continue;
			return true;
		}
		if (isW(a as Element, "p")) return false;
	}
	return false;
}

function rename(doc: DocxDocument, el: Element, name: string) {
	const n = wEl(doc, name);
	for (const a of Array.from(el.attributes)) n.setAttributeNS(a.namespaceURI, a.name, a.value);
	while (el.firstChild) n.appendChild(el.firstChild);
	el.parentNode!.replaceChild(n, el);
}

/** The w:p holding an element was rebuilt by this save (true outside any paragraph). */
function rebuiltPara(doc: DocxDocument, el: Element): boolean {
	for (let a = el.parentNode; a && isEl(a); a = a.parentNode) if (isW(a as Element, "p")) return doc.rebuilt.has(a as Element);
	return true;
}

/**
 * Text inside w:del / w:moveFrom must be w:delText (and w:delInstrText); outside, w:t.
 * `onlyRebuilt`: only in paragraphs this save rebuilt (other parts' untouched XML stays as is).
 */
function fixDeletedText(doc: DocxDocument, root: Element = doc.body, onlyRebuilt = false) {
	const ok = (e: Element) => !onlyRebuilt || rebuiltPara(doc, e);
	for (const name of ["del", "moveFrom"]) {
		for (const d of Array.from(root.getElementsByTagNameNS(W, name))) {
			const pn = d.parentNode as Element | null;
			if (!pn || isW(pn, "rPr") || isW(pn, "trPr") || !ok(d)) continue;
			for (const t of Array.from(d.getElementsByTagNameNS(W, "t"))) rename(doc, t, "delText");
			for (const t of Array.from(d.getElementsByTagNameNS(W, "instrText"))) rename(doc, t, "delInstrText");
		}
	}
	for (const t of Array.from(root.getElementsByTagNameNS(W, "delText"))) if (!inDeletion(t) && ok(t)) rename(doc, t, "t");
	for (const t of Array.from(root.getElementsByTagNameNS(W, "delInstrText"))) if (!inDeletion(t) && ok(t)) rename(doc, t, "instrText");
}

/**
 * Headers and footers (reconciled by the layout feature after our afterReconcile): deleted
 * text as w:delText, and a revision id used twice (a revision split across runs) made unique.
 * Only paragraphs this save rebuilt are touched.
 */
function fixHeaderFooterParts(doc: DocxDocument) {
	fixPartRoots(doc, Array.from(doc.parts.values()).map((x) => x.documentElement).filter((r) => !!r && (isW(r, "hdr") || isW(r, "ftr"))));
}

/** Footnotes and endnotes (objects feature): reconciled before our afterReconcile, written before our beforeZip. */
function fixNoteParts(doc: DocxDocument) {
	const notes = Object.values((doc.ext.objectsNotes ?? {}) as Record<string, { xml?: XMLDocument | null }>);
	fixPartRoots(doc, notes.map((s) => s?.xml?.documentElement ?? null).filter((r) => !!r) as Element[]);
}

function fixPartRoots(doc: DocxDocument, roots: Element[]) {
	const taken = new Set<string>();
	const all = doc.xml.getElementsByTagName("*");
	for (let i = 0; i < all.length; i++) { const v = all[i].namespaceURI === W ? wAttr(all[i], "id") : null; if (v !== null) taken.add(v); }
	for (const root of roots) {
		fixDeletedText(doc, root, true);
		const els = root.getElementsByTagName("*");
		for (let i = 0; i < els.length; i++) {
			const e = els[i];
			const v = e.namespaceURI === W ? wAttr(e, "id") : null;
			if (v === null) continue;
			if (taken.has(v) && REV_SET.has(e.localName) && rebuiltPara(doc, e)) {
				let id: string;
				do { id = nextId(doc); } while (taken.has(id));
				e.setAttributeNS(W, "w:id", id);
				taken.add(id);
			} else taken.add(v);
		}
	}
}

const ser = () => new XMLSerializer();

/** A property change whose old properties equal the current ones is no change at all. */
function dropNoopChanges(doc: DocxDocument) {
	const s = trackState(doc);
	const x = ser();
	const kidsKey = (el: Element | null, skip: string[]) => wKids(el).filter((k) => !skip.includes(k.localName)).map((k) => x.serializeToString(k)).join("");
	for (const ch of Array.from(doc.body.getElementsByTagNameNS(W, "rPrChange"))) {
		if (s.originals.has(ch)) continue;
		const rPr = ch.parentNode as Element;
		if (kidsKey(wKid(ch, "rPr"), []) === kidsKey(rPr, ["rPrChange", ...WRAP_KINDS])) rPr.removeChild(ch);
	}
	for (const ch of Array.from(doc.body.getElementsByTagNameNS(W, "pPrChange"))) {
		if (s.originals.has(ch)) continue;
		const pPr = ch.parentNode as Element;
		if (kidsKey(wKid(ch, "pPr"), []) === kidsKey(pPr, ["rPr", "sectPr", "pPrChange"])) pPr.removeChild(ch);
	}
}

/** Every revision gets a w:id unique across revision and annotation ids. File ids are kept. */
function assignIds(doc: DocxDocument) {
	const s = trackState(doc);
	const taken = new Set<string>(s.foreignIds);
	const pending: Element[] = [];
	const all = doc.xml.getElementsByTagName("*");
	for (let i = 0; i < all.length; i++) {
		const e = all[i];
		if (e.namespaceURI !== W) continue;
		const v = wAttr(e, "id");
		if (REV_SET.has(e.localName) && !s.originals.has(e)) { pending.push(e); continue; }
		if (v === null) continue;
		taken.add(v);
		const n = parseInt(v, 10);
		if (!isNaN(n) && n > s.maxId) s.maxId = n;
	}
	for (const e of pending) {
		const v = wAttr(e, "id");
		if (v !== null && /^\d+$/.test(v) && !taken.has(v)) { taken.add(v); continue; }
		let id: string;
		do { id = nextId(doc); } while (taken.has(id));
		e.setAttributeNS(W, "w:id", id);
		taken.add(id);
	}
}

// ------------------------------------------------------------------ settings.xml

/** CT_Settings children that come before w:trackRevisions. */
const SETTINGS_BEFORE = new Set(["writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime", "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText", "printFractionalCharacterWidth", "printFormsData", "embedTrueTypeFonts", "embedSystemFonts", "saveSubsetFonts", "saveFormsData", "mirrorMargins", "alignBordersAndEdges", "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter", "gutterAtTop", "hideSpellingErrors", "hideGrammaticalErrors", "activeWritingStyle", "proofState", "formsDesign", "attachedTemplate", "linkStyles", "stylePaneFormatFilter", "stylePaneSortMethod", "documentType", "mailMerge", "revisionView"]);

export function setTrackRevisions(sx: XMLDocument, on: boolean) {
	const root = sx.documentElement;
	const cur = wKid(root, "trackRevisions");
	if (cur) root.removeChild(cur);
	if (!on) return;
	const el = sx.createElementNS(W, "w:trackRevisions");
	let before: Node | null = null;
	for (let c = root.firstChild; c; c = c.nextSibling) {
		if (!isEl(c)) continue;
		if (c.namespaceURI === W && SETTINGS_BEFORE.has(c.localName)) continue;
		before = c; break;
	}
	root.insertBefore(el, before);
}

const SETTINGS_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const SETTINGS_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

function serializeXml(x: XMLDocument): string {
	return XML_DECL + new XMLSerializer().serializeToString(x).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
}

async function writeSettings(doc: DocxDocument) {
	const s = trackState(doc);
	if (s.on === s.fileOn) return;
	if (s.settingsPath) {
		const sx = await doc.parseXml(s.settingsPath);
		if (!sx) return;
		setTrackRevisions(sx, s.on);
		doc.zip.file(s.settingsPath, serializeXml(sx));
		s.fileOn = s.on;
		return;
	}
	if (!s.on) { s.fileOn = false; return; }
	// no settings part yet: create one with its relationship and content type
	const dir = doc.mainPart.dir;
	const path = (dir ? dir + "/" : "") + "settings.xml";
	doc.zip.file(path, `${XML_DECL}<w:settings xmlns:w="${W}"><w:trackRevisions/></w:settings>`);
	const name = doc.mainPart.path.slice(doc.mainPart.path.lastIndexOf("/") + 1);
	const relsPath = (dir ? dir + "/" : "") + "_rels/" + name + ".rels";
	let rx = await doc.parseXml(relsPath);
	if (!rx) rx = new DOMParser().parseFromString(`<Relationships xmlns="${PKG_REL}"/>`, "application/xml");
	const rels = Array.from(rx.getElementsByTagNameNS(PKG_REL, "Relationship"));
	const hasRel = rels.some((r) => (r.getAttribute("Type") ?? "") === SETTINGS_TYPE || normPath(dir, r.getAttribute("Target") ?? "") === path);
	if (!hasRel) {
		const ids = new Set(rels.map((r) => r.getAttribute("Id")));
		let n = rels.length + 1;
		while (ids.has("rId" + n)) n++;
		const rel = rx.createElementNS(PKG_REL, "Relationship");
		rel.setAttribute("Id", "rId" + n);
		rel.setAttribute("Type", SETTINGS_TYPE);
		rel.setAttribute("Target", "settings.xml");
		rx.documentElement.appendChild(rel);
		doc.zip.file(relsPath, serializeXml(rx));
	}
	const ct = await doc.parseXml("[Content_Types].xml");
	if (ct) {
		const has = Array.from(ct.getElementsByTagNameNS(CT_NS, "Override")).some((o) => (o.getAttribute("PartName") ?? "") === "/" + path);
		if (!has) {
			const o = ct.createElementNS(CT_NS, "Override");
			o.setAttribute("PartName", "/" + path);
			o.setAttribute("ContentType", SETTINGS_CT);
			ct.documentElement.appendChild(o);
			doc.zip.file("[Content_Types].xml", serializeXml(ct));
		}
	}
	s.settingsPath = path;
	s.fileOn = true;
}
