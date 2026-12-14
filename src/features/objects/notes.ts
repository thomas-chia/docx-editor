/*
 * Footnotes and endnotes.
 *
 * References render as atomic superscript spans numbered with CSS counters (so the number
 * is never part of a paragraph's innerHTML and unchanged paragraphs stay byte identical).
 * The notes themselves render in a notes area appended to the body, marked data-outside so
 * the core block reconcile skips it; each note body is its own editing host made of normal
 * paragraphs, so typing, formatting, undo and redo work like anywhere else. On save each
 * note body is reconciled into its w:footnote / w:endnote element with the same paragraph
 * engine, notes whose reference was deleted are detached, and the part is written back
 * only when its XML actually changed.
 */
import { DocxDocument, PKG_REL, Part, R, RunProps, W, extensions, num, wAttr, wKid, wKids, PPR_ORDER, setOrdered } from "../../engine";
import { DocxEditor, editorFeatures } from "../../editor";
import { RT, addRel, editableAt, insertInline, newRelId, parseXmlString, registerPart, ser, styleIdByName, wantOverride, wantSettings, wantStyle } from "./pkg";

export type Kind = "f" | "e";
interface KindInfo { name: "footnote" | "endnote"; label: string; refTag: string; markTag: string; relType: string; ct: string; file: string; defFmt: string; refStyle: string; textStyle: string }
export const KINDS: Record<Kind, KindInfo> = {
	f: { name: "footnote", label: "Footnotes", refTag: "footnoteReference", markTag: "footnoteRef", relType: RT + "footnotes", ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml", file: "footnotes.xml", defFmt: "decimal", refStyle: "footnote reference", textStyle: "footnote text" },
	e: { name: "endnote", label: "Endnotes", refTag: "endnoteReference", markTag: "endnoteRef", relType: RT + "endnotes", ct: "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml", file: "endnotes.xml", defFmt: "lowerRoman", refStyle: "endnote reference", textStyle: "endnote text" },
};

interface NotesState {
	kind: Kind;
	path: string;
	xml: XMLDocument | null;
	part: Part;
	orig: string | null; // serialization at load (null: part created by us)
	zipText?: string; // serialization last written into the zip (undo after a save must write the part again)
	els: Map<string, Element>; // regular notes by id
	order: Element[];
	managed: Set<Element>;
	fmt: string;
}

export function notesState(doc: DocxDocument, k: Kind): NotesState {
	return (doc.ext.objectsNotes as Record<Kind, NotesState>)[k];
}

const CSS_FMT: Record<string, string> = {
	decimal: "decimal", lowerRoman: "lower-roman", upperRoman: "upper-roman", lowerLetter: "lower-alpha", upperLetter: "upper-alpha",
	chicago: "docx-chicago", decimalEnclosedCircle: "docx-circled", decimalEnclosedCircleChinese: "docx-circled", chineseCounting: "cjk-decimal",
	chineseCountingThousand: "cjk-decimal", ideographTraditional: "cjk-heavenly-stem", decimalFullWidth: "docx-fullwidth",
};

const isRegular = (n: Element) => !wAttr(n, "type") || wAttr(n, "type") === "normal";
const noteId = (n: Element) => wAttr(n, "id") ?? "";

async function loadKind(doc: DocxDocument, k: Kind, mainRels: XMLDocument | null): Promise<NotesState> {
	const info = KINDS[k];
	let path = (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + info.file;
	let xml: XMLDocument | null = null;
	if (mainRels) for (const r of Array.from(mainRels.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
		if (r.getAttribute("Type") === info.relType && r.getAttribute("TargetMode") !== "External") {
			const t = r.getAttribute("Target") ?? "";
			path = t.startsWith("/") ? t.slice(1) : (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + t;
			xml = await doc.parseXml(path);
		}
	}
	const part = xml ? await doc.loadRels(path) : { path, dir: path.slice(0, path.lastIndexOf("/")), rels: new Map() };
	const s: NotesState = { kind: k, path, xml, part, orig: xml ? ser(xml) : null, els: new Map(), order: [], managed: new Set(), fmt: info.defFmt };
	if (xml) {
		for (const n of wKids(xml.documentElement, info.name)) {
			if (!isRegular(n)) continue;
			s.els.set(noteId(n), n);
			s.order.push(n);
		}
		const refd = new Set(Array.from(doc.xml.getElementsByTagNameNS(W, info.refTag)).map((r) => wAttr(r, "id")));
		for (const n of s.order) if (refd.has(noteId(n))) s.managed.add(n);
	}
	// number format: section, then settings
	const fromPr = (pr: Element | null) => wAttr(wKid(pr, "numFmt"), "val");
	let fmt = fromPr(wKid(doc.finalSect, info.name + "Pr"));
	if (!fmt) {
		const settings = await doc.parseXml((doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + "settings.xml");
		fmt = fromPr(settings ? wKid(settings.documentElement, info.name + "Pr") : null);
	}
	if (fmt) s.fmt = fmt;
	registerPart(doc, part, () => s.xml);
	return s;
}

function ensureXml(doc: DocxDocument, s: NotesState): XMLDocument {
	if (s.xml) return s.xml;
	const info = KINDS[s.kind];
	const sep = (type: string, id: string, child: string) => `<w:${info.name} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${child}/></w:r></w:p></w:${info.name}>`;
	s.xml = parseXmlString(`<w:${info.name}s xmlns:w="${W}" xmlns:r="${R}">${sep("separator", "-1", "separator")}${sep("continuationSeparator", "0", "continuationSeparator")}</w:${info.name}s>`);
	const relPath = s.path.slice(doc.mainPart.dir ? doc.mainPart.dir.length + 1 : 0);
	const s2 = s;
	addRel(doc, doc.mainPart.path, { id: newRelId(doc, doc.mainPart.path, "rIdNotes"), type: info.relType, target: relPath, always: () => anyAttached(s2) });
	wantOverride(doc, "/" + s.path, info.ct);
	let addedPr = false;
	wantSettings(doc, (st) => {
		const root = st.documentElement;
		if (!anyAttached(s2)) {
			// the notes went away again (undo after a save): the footnotePr we added goes too
			const pr = addedPr ? wKid(root, info.name + "Pr") : null;
			if (pr) { root.removeChild(pr); addedPr = false; return true; }
			return false;
		}
		if (wKid(root, info.name + "Pr")) return false;
		addedPr = true;
		const pr = st.createElementNS(W, "w:" + info.name + "Pr");
		for (const id of ["-1", "0"]) { const e = st.createElementNS(W, "w:" + info.name); e.setAttributeNS(W, "w:id", id); pr.appendChild(e); }
		// CT_Settings order: footnotePr, endnotePr, compat, docVars, rsids, mathPr, ...
		const after = new Set(["endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator"]);
		if (info.name === "endnote") after.delete("endnotePr");
		let before: Element | null = null;
		for (let c = root.firstElementChild; c; c = c.nextElementSibling) {
			if (c.namespaceURI !== W || after.has(c.localName)) { before = c; break; }
		}
		root.insertBefore(pr, before);
		return true;
	});
	return s.xml;
}

function anyAttached(s: NotesState): boolean {
	return !!s.xml && s.order.some((n) => n.parentNode === s.xml!.documentElement);
}

// ---------------------------------------------------------------- render

function refKind(r: Element): { k: Kind; ref: Element } | null {
	for (const k of ["f", "e"] as Kind[]) { const ref = wKid(r, KINDS[k].refTag); if (ref) return { k, ref }; }
	return null;
}

function renderRef(doc: DocxDocument, r: Element, out: HTMLElement, run: RunProps): boolean {
	const rk = refKind(r);
	if (!rk) return false;
	const a = doc.h("span", "docx-atomic docx-noteref docx-" + rk.k + "nref");
	a.contentEditable = "false";
	a.dataset.aid = doc.reg(r);
	a.dataset.note = rk.k + (wAttr(rk.ref, "id") ?? "");
	const props = doc.runProps(r, run);
	if (!props.vert) props.vert = "super";
	doc.applyRunCss(a, props);
	const custom = wAttr(rk.ref, "customMarkFollows");
	if (custom === "1" || custom === "true") a.classList.add("docx-custom-mark");
	out.appendChild(a);
	return true;
}

function renderMark(doc: DocxDocument, r: Element, out: HTMLElement, run: RunProps): boolean {
	const k: Kind | null = wKid(r, "footnoteRef") ? "f" : wKid(r, "endnoteRef") ? "e" : null;
	if (!k) return false;
	const a = doc.h("span", "docx-atomic docx-notemark");
	a.contentEditable = "false";
	a.dataset.aid = doc.reg(r);
	const props = doc.runProps(r, run);
	if (!props.vert) props.vert = "super";
	doc.applyRunCss(a, props);
	out.appendChild(a);
	return true;
}

export function notesArea(body: HTMLElement): HTMLElement | null {
	return body.querySelector<HTMLElement>(":scope > .docx-notes");
}

function ensureArea(doc: DocxDocument, body: HTMLElement): HTMLElement {
	let area = notesArea(body);
	if (area) return area;
	area = doc.h("div", "docx-notes");
	area.contentEditable = "false";
	area.dataset.outside = "";
	body.appendChild(area);
	return area;
}

function ensureSection(doc: DocxDocument, area: HTMLElement, k: Kind): HTMLElement {
	let sec = area.querySelector<HTMLElement>(`:scope > .docx-notes-section[data-kind="${k}"]`);
	if (sec) return sec;
	sec = doc.h("div", "docx-notes-section");
	sec.dataset.kind = k;
	sec.dataset.part = notesState(doc, k).path;
	const t = doc.h("div", "docx-notes-title");
	t.textContent = KINDS[k].label;
	sec.appendChild(t);
	if (k === "f") area.insertBefore(sec, area.firstChild); else area.appendChild(sec);
	return sec;
}

function renderNote(doc: DocxDocument, s: NotesState, n: Element, editing: boolean): HTMLElement {
	const nd = doc.h("div", "docx-note");
	nd.dataset.kind = s.kind;
	nd.dataset.noteId = noteId(n);
	const nb = doc.h("div", "docx-note-body");
	nb.contentEditable = editing ? "true" : "false";
	nb.dataset.editable = "";
	doc.renderBlocks(n, nb, s.part, true);
	if (!nb.firstChild) doc.appendEmptyParagraph(nb);
	nd.appendChild(nb);
	return nd;
}

/** Orders note entries like their references and hides notes whose reference is gone. */
export function syncNotes(_doc: DocxDocument, body: HTMLElement) {
	const area = notesArea(body);
	if (!area) return;
	const refs = Array.from(body.querySelectorAll<HTMLElement>(".docx-noteref[data-note]")).filter((r) => !area.contains(r));
	for (const k of ["f", "e"] as Kind[]) {
		const sec = area.querySelector<HTMLElement>(`:scope > .docx-notes-section[data-kind="${k}"]`);
		if (!sec) continue;
		const notes = Array.from(sec.querySelectorAll<HTMLElement>(":scope > .docx-note"));
		const byId = new Map(notes.map((n) => [n.dataset.noteId!, n]));
		const wanted: HTMLElement[] = [];
		for (const r of refs) {
			if (r.dataset.note![0] !== k) continue;
			const n = byId.get(r.dataset.note!.slice(1));
			if (n && !wanted.includes(n)) wanted.push(n);
		}
		const rest = notes.filter((n) => !wanted.includes(n));
		for (const n of notes) n.classList.toggle("docx-note-hidden", !wanted.includes(n));
		const desired = [...wanted, ...rest];
		if (desired.some((n, i) => notes[i] !== n)) for (const n of desired) sec.appendChild(n);
		sec.classList.toggle("docx-note-hidden", !wanted.length);
	}
}

extensions.push({
	name: "objects-notes",
	async onLoad(doc) {
		const mainRels = await doc.parseXml(((doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + "_rels/" + doc.mainPart.path.slice(doc.mainPart.path.lastIndexOf("/") + 1) + ".rels"));
		doc.ext.objectsNotes = { f: await loadKind(doc, "f", mainRels), e: await loadKind(doc, "e", mainRels) };
	},
	renderRun(doc, r, out, pc) {
		if (!doc.ext.objectsNotes) return false;
		return renderRef(doc, r, out, pc.run) || renderMark(doc, r, out, pc.run);
	},
	afterRender(doc, page, body) {
		const all = doc.ext.objectsNotes as Record<Kind, NotesState> | undefined;
		if (!all) return;
		const fmtCss = (k: Kind) => CSS_FMT[all[k].fmt] ?? "decimal";
		page.style.setProperty("--docx-fn-fmt", fmtCss("f"));
		page.style.setProperty("--docx-en-fmt", fmtCss("e"));
		const editing = body.isContentEditable || body.contentEditable === "true";
		for (const k of ["f", "e"] as Kind[]) {
			const s = all[k];
			if (!s.managed.size) continue;
			const sec = ensureSection(doc, ensureArea(doc, body), k);
			for (const n of s.order) if (s.managed.has(n)) sec.appendChild(renderNote(doc, s, n, editing));
		}
		syncNotes(doc, body);
		// render() numbered lists before the notes area existed: number list items inside notes too
		if (body.querySelector(".docx-notes [data-numid]")) doc.renumber(page);
	},
	afterReconcile(doc, host) {
		const all = doc.ext.objectsNotes as Record<Kind, NotesState> | undefined;
		if (!all) return;
		for (const k of ["f", "e"] as Kind[]) {
			const s = all[k];
			if (!s.xml) continue;
			host.querySelectorAll<HTMLElement>(`.docx-notes .docx-note[data-kind="${k}"]`).forEach((nd) => {
				const el = s.els.get(nd.dataset.noteId!);
				const nb = nd.querySelector<HTMLElement>(":scope > .docx-note-body");
				if (el && nb) doc.reconcileBlocks(nb, el, "cell");
			});
			const refd = new Set(Array.from(doc.xml.getElementsByTagNameNS(W, KINDS[k].refTag)).map((r) => wAttr(r, "id")));
			const root = s.xml.documentElement;
			const desired = s.order.filter((n) => !s.managed.has(n) || refd.has(noteId(n)));
			const current = Array.from(root.childNodes).filter((n) => s.order.includes(n as Element));
			if (desired.length !== current.length || desired.some((n, i) => current[i] !== n)) {
				for (const n of current) root.removeChild(n);
				for (const n of desired) root.appendChild(n);
			}
		}
	},
	beforeZip(doc) {
		const all = doc.ext.objectsNotes as Record<Kind, NotesState> | undefined;
		if (!all) return;
		for (const k of ["f", "e"] as Kind[]) {
			const s = all[k];
			if (!s.xml) continue;
			if (s.orig === null && !anyAttached(s)) {
				// a part we created that nothing refers to any more (undo after a save) leaves the package
				if (doc.zip.file(s.path)) doc.zip.remove(s.path);
				s.zipText = undefined;
				continue;
			}
			const now = ser(s.xml);
			if (now !== (s.zipText ?? s.orig)) { doc.zip.file(s.path, now, { createFolders: false }); s.zipText = now; }
		}
	},
});

// ---------------------------------------------------------------- insert

function refStyleId(doc: DocxDocument, k: Kind): string {
	const info = KINDS[k];
	const found = styleIdByName(doc, info.refStyle, "character");
	if (found) return found;
	const id = k === "f" ? "FootnoteReference" : "EndnoteReference";
	const based = doc.styles.map.has("DefaultParagraphFont") ? '<w:basedOn w:val="DefaultParagraphFont"/>' : "";
	return wantStyle(doc, `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${info.refStyle}"/>${based}<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>`);
}
function textStyleId(doc: DocxDocument, k: Kind): string {
	const info = KINDS[k];
	const found = styleIdByName(doc, info.textStyle, "paragraph");
	if (found) return found;
	const id = k === "f" ? "FootnoteText" : "EndnoteText";
	const based = doc.styles.defaultPara ? `<w:basedOn w:val="${doc.styles.defaultPara}"/>` : "";
	return wantStyle(doc, `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${info.textStyle}"/>${based}<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>`);
}

export function insertNote(ed: DocxEditor, k: Kind): HTMLElement | null {
	const doc = ed.doc;
	const all = doc.ext.objectsNotes as Record<Kind, NotesState> | undefined;
	if (!all || !ed.editing) return null;
	const range = ed.currentRange()?.cloneRange();
	if (!range) { ed.setStatus("Place the cursor where the note should go", "error"); return null; }
	const startEl = range.startContainer.nodeType === 1 ? (range.startContainer as HTMLElement) : range.startContainer.parentElement;
	if (startEl?.closest(".docx-notes")) { ed.setStatus("A note cannot contain another note", "error"); return null; }
	if (!editableAt(ed.body, range.startContainer)) { ed.setStatus("Notes cannot be added here", "error"); return null; }
	const s = all[k];
	const info = KINDS[k];
	const xml = ensureXml(doc, s);
	let max = 0;
	for (const n of wKids(xml.documentElement, info.name)) max = Math.max(max, num(wAttr(n, "id")) ?? 0);
	for (const n of s.order) max = Math.max(max, num(wAttr(n, "id")) ?? 0);
	const id = String(max + 1);
	const rs = refStyleId(doc, k), ts = textStyleId(doc, k);
	ed.record("note", true);
	// the note
	const note = xml.createElementNS(W, "w:" + info.name);
	note.setAttributeNS(W, "w:id", id);
	const p = xml.createElementNS(W, "w:p");
	const pPr = xml.createElementNS(W, "w:pPr");
	setOrdered(xml, pPr, "pStyle", PPR_ORDER, { val: ts });
	p.appendChild(pPr);
	const mark = xml.createElementNS(W, "w:r");
	const mrPr = xml.createElementNS(W, "w:rPr");
	const mst = xml.createElementNS(W, "w:rStyle"); mst.setAttributeNS(W, "w:val", rs); mrPr.appendChild(mst);
	mark.appendChild(mrPr);
	mark.appendChild(xml.createElementNS(W, "w:" + info.markTag));
	p.appendChild(mark);
	const sp = xml.createElementNS(W, "w:r");
	const t = xml.createElementNS(W, "w:t"); t.setAttribute("xml:space", "preserve"); t.textContent = " ";
	sp.appendChild(t);
	p.appendChild(sp);
	note.appendChild(p);
	xml.documentElement.appendChild(note);
	s.els.set(id, note); s.order.push(note); s.managed.add(note);
	// the reference
	const ref = doc.xml.createElementNS(W, "w:r");
	const rPr = doc.xml.createElementNS(W, "w:rPr");
	const rst = doc.xml.createElementNS(W, "w:rStyle"); rst.setAttributeNS(W, "w:val", rs); rPr.appendChild(rst);
	ref.appendChild(rPr);
	const fr = doc.xml.createElementNS(W, "w:" + info.refTag); fr.setAttributeNS(W, "w:id", id);
	ref.appendChild(fr);
	const tmp = doc.h("span");
	const para = startEl?.closest<HTMLElement>("p") ?? null;
	renderRef(doc, ref, tmp, doc.paraCtxOf(para));
	const span = tmp.firstChild as HTMLElement;
	range.collapse(false);
	insertInline(ed, range, span);
	// the note entry
	const sec = ensureSection(doc, ensureArea(doc, ed.body), k);
	const nd = renderNote(doc, s, note, true);
	sec.appendChild(nd);
	syncNotes(doc, ed.body);
	const nb = nd.querySelector<HTMLElement>(".docx-note-body")!;
	nb.focus();
	const last = nb.querySelector("p span[data-rid]")?.firstChild ?? null;
	const r = ed.root.ownerDocument.createRange();
	if (last) r.setStart(last, (last as Text).length); else r.selectNodeContents(nb.querySelector("p")!);
	r.collapse(false);
	ed.select(r);
	nd.scrollIntoView({ block: "nearest" });
	ed.changed();
	return span;
}

// ---------------------------------------------------------------- editor glue

function flash(el: HTMLElement) {
	el.classList.remove("docx-flash");
	void el.offsetWidth;
	el.classList.add("docx-flash");
	window.setTimeout(() => el.classList.remove("docx-flash"), 1200);
}

editorFeatures.push({
	name: "objects-notes",
	attach(ed) {
		if (!ed.doc.ext.objectsNotes) return;
		// note bodies follow the editing mode like table cells do
		const sync = () => {
			const on = ed.editing ? "true" : "false";
			ed.body.querySelectorAll<HTMLElement>(".docx-note-body").forEach((n) => { if (n.contentEditable !== on) n.contentEditable = on; });
		};
		const mo = new MutationObserver(sync);
		mo.observe(ed.body, { attributes: true, attributeFilter: ["contenteditable"] });
		sync();
		let lastArea = notesArea(ed.body);
		ed.changeListeners.push(() => {
			const area = notesArea(ed.body);
			if (area) lastArea = area;
			else if (lastArea && ed.body.querySelector(".docx-noteref")) ed.body.appendChild(lastArea);
			syncNotes(ed.doc, ed.body);
			sync();
		});
		ed.on(ed.body, "click", (e) => {
			const t = e.target as HTMLElement;
			const ref = t?.closest?.<HTMLElement>(".docx-noteref[data-note]");
			const area = notesArea(ed.body);
			if (ref && area && !area.contains(ref)) {
				const k = ref.dataset.note![0], id = ref.dataset.note!.slice(1);
				const nd = area.querySelector<HTMLElement>(`.docx-note[data-kind="${k}"][data-note-id="${CSS.escape(id)}"]`);
				if (nd) { e.preventDefault(); nd.scrollIntoView({ block: "center" }); flash(nd); }
				return;
			}
			const mark = t?.closest?.<HTMLElement>(".docx-notemark");
			const nd = mark?.closest<HTMLElement>(".docx-note");
			if (mark && nd) {
				const back = Array.from(ed.body.querySelectorAll<HTMLElement>(`.docx-noteref[data-note="${nd.dataset.kind}${CSS.escape(nd.dataset.noteId!)}"]`)).find((r) => !r.closest(".docx-notes"));
				if (back) { e.preventDefault(); back.scrollIntoView({ block: "center" }); flash(back); }
			}
		});
		return () => mo.disconnect();
	},
});
