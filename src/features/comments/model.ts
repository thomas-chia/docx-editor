/*
 * Comments model: reads word/comments.xml (+ commentsExtended / commentsIds /
 * commentsExtensible) into plain records, and writes them back.
 *
 * The records are the edit state (they live in doc.ext.comments and are snapshotted for
 * undo). Writing always starts again from the original part text, so a comment nobody
 * touched keeps its original XML element exactly, and saving twice gives the same result.
 */
import { DocxDocument, W, XML_DECL, isW, wAttr, wKid, wKids, normPath, PKG_REL } from "../../engine";

export const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
export const W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
export const W16CID = "http://schemas.microsoft.com/office/word/2016/wordml/cid";
export const W16CEX = "http://schemas.microsoft.com/office/word/2018/wordml/cex";
export const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const XMLNS = "http://www.w3.org/2000/xmlns/";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

export const REL_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
export const REL_EXT = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
export const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
export const CT_EXT = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml";

export interface CommentRec {
	id: string;
	author: string;
	initials: string;
	date: string;
	paras: string[];
	parent: string | null;
	done: boolean;
	/** w14:paraId of the comment's last paragraph (the key used by commentsExtended). */
	paraId: string | null;
	/** True for comments created in this session. */
	isNew: boolean;
}

export interface OrigComment { paraId: string | null; text: string; done: boolean; parentParaId: string | null; hasEx: boolean }

export interface CommentsState {
	paths: { comments: string; ext: string; ids: string | null; cex: string | null };
	exists: { comments: boolean; ext: boolean };
	orig: { comments: string | null; ext: string | null; ids: string | null; cex: string | null };
	origById: Map<string, OrigComment>;
	list: CommentRec[];
	initialKey: string;
	/** every comment id seen at load or created since, so deleted ones can be cleaned from document.xml */
	ever: Set<string>;
	/** comment ids whose range start and end both existed (at load or creation) */
	pairs: Set<string>;
	nextId: number;
	written: boolean;
	usedParaIds: Set<string>;
	/** paraIds given to the non-last paragraphs of rewritten comments, so saving twice is stable */
	paraIdCache: Map<string, string>;
	hasRefStyle: boolean;
	hasTextStyle: boolean;
}

export const cloneList = (l: CommentRec[]): CommentRec[] => l.map((c) => ({ ...c, paras: [...c.paras] }));
export const stateKey = (l: CommentRec[]) => JSON.stringify(l.map((c) => [c.id, c.author, c.initials, c.date, c.paras, c.parent, c.done, c.paraId]));
export const isDirty = (s: CommentsState) => stateKey(s.list) !== s.initialKey;
export const getState = (doc: DocxDocument) => doc.ext.comments as CommentsState | undefined;

export function paraText(p: Element): string {
	let s = "";
	const walk = (n: Element) => {
		for (let c = n.firstChild; c; c = c.nextSibling) {
			if (!isW(c)) continue;
			const ln = c.localName;
			if (ln === "t") s += c.textContent ?? "";
			else if (ln === "tab") s += "\t";
			else if (ln === "br" || ln === "cr") s += "\n";
			else if (ln === "noBreakHyphen") s += "‑";
			else if (ln === "r" || ln === "hyperlink" || ln === "ins" || ln === "smartTag" || ln === "sdtContent" || ln === "sdt" || ln === "fldSimple" || ln === "customXml") walk(c);
		}
	};
	walk(p);
	return s;
}

export function commentParas(c: Element): Element[] {
	return Array.from(c.getElementsByTagNameNS(W, "p"));
}

export function parseXmlText(text: string): XMLDocument {
	const d = new DOMParser().parseFromString(text, "application/xml");
	if (d.getElementsByTagName("parsererror").length) throw new Error("Malformed comments XML");
	return d;
}

export function serializeXml(d: XMLDocument): string {
	return XML_DECL + new XMLSerializer().serializeToString(d).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
}

const relsPathOf = (partPath: string) => {
	const i = partPath.lastIndexOf("/");
	return (i >= 0 ? partPath.slice(0, i + 1) : "") + "_rels/" + partPath.slice(i + 1) + ".rels";
};

async function readText(doc: DocxDocument, path: string | null): Promise<string | null> {
	if (!path) return null;
	const f = doc.zip.file(path);
	return f ? f.async("string") : null;
}

/** Loads comment parts into doc.ext.comments. */
export async function loadComments(doc: DocxDocument): Promise<void> {
	const main = doc.mainPart.path;
	const dir = doc.mainPart.dir;
	const relsText = await readText(doc, relsPathOf(main));
	const paths: CommentsState["paths"] = { comments: normPath(dir, "comments.xml"), ext: normPath(dir, "commentsExtended.xml"), ids: null, cex: null };
	const exists = { comments: false, ext: false };
	if (relsText) {
		const rx = parseXmlText(relsText);
		for (const r of Array.from(rx.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
			if (r.getAttribute("TargetMode") === "External") continue;
			const type = r.getAttribute("Type") ?? "";
			const target = normPath(dir, r.getAttribute("Target") ?? "");
			if (type === REL_COMMENTS) { paths.comments = target; exists.comments = true; }
			else if (type.endsWith("/commentsExtended")) { paths.ext = target; exists.ext = true; }
			else if (type.endsWith("/commentsIds")) paths.ids = target;
			else if (type.endsWith("/commentsExtensible")) paths.cex = target;
		}
	}
	const orig = {
		comments: exists.comments ? await readText(doc, paths.comments) : null,
		ext: exists.ext ? await readText(doc, paths.ext) : null,
		ids: await readText(doc, paths.ids),
		cex: await readText(doc, paths.cex),
	};
	if (exists.comments && orig.comments === null) exists.comments = false;
	if (exists.ext && orig.ext === null) exists.ext = false;
	const usedParaIds = new Set<string>();
	const collectParaIds = (x: Document | null) => {
		if (!x) return;
		for (const p of Array.from(x.getElementsByTagNameNS(W, "p"))) { const v = p.getAttributeNS(W14, "paraId"); if (v) usedParaIds.add(v.toUpperCase()); }
	};
	collectParaIds(doc.xml);
	for (const px of doc.parts.values()) collectParaIds(px);

	// commentsExtended: paraId -> done / parent
	const exMap = new Map<string, { done: boolean; parent: string | null }>();
	if (orig.ext) {
		try {
			const ex = parseXmlText(orig.ext);
			for (const e of Array.from(ex.getElementsByTagNameNS(W15, "commentEx"))) {
				const pid = e.getAttributeNS(W15, "paraId");
				if (!pid) continue;
				const d = e.getAttributeNS(W15, "done");
				exMap.set(pid.toUpperCase(), { done: d === "1" || d === "true", parent: e.getAttributeNS(W15, "paraIdParent")?.toUpperCase() || null });
			}
		} catch { /* unreadable extension part: leave it untouched */ }
	}

	const list: CommentRec[] = [];
	const origById = new Map<string, OrigComment>();
	let maxId = -1;
	if (orig.comments) {
		const cx = parseXmlText(orig.comments);
		collectParaIds(cx);
		const byPara = new Map<string, string>();
		const recs: { rec: CommentRec; parentPara: string | null }[] = [];
		for (const c of wKids(cx.documentElement, "comment")) {
			const id = wAttr(c, "id");
			if (id === null || origById.has(id)) continue;
			const ps = commentParas(c);
			const last = ps[ps.length - 1];
			const paraId = last?.getAttributeNS(W14, "paraId")?.toUpperCase() || null;
			const paras = ps.map(paraText);
			const ex = paraId ? exMap.get(paraId) : undefined;
			const rec: CommentRec = {
				id, author: wAttr(c, "author") ?? "", initials: wAttr(c, "initials") ?? "", date: wAttr(c, "date") ?? "",
				paras: paras.length ? paras : [""], parent: null, done: !!ex?.done, paraId, isNew: false,
			};
			if (paraId) byPara.set(paraId, id);
			recs.push({ rec, parentPara: ex?.parent ?? null });
			origById.set(id, { paraId, text: rec.paras.join("\n"), done: rec.done, parentParaId: ex?.parent ?? null, hasEx: !!ex });
			const n = parseInt(id, 10); if (!isNaN(n)) maxId = Math.max(maxId, n);
		}
		for (const { rec, parentPara } of recs) {
			const pid = parentPara ? byPara.get(parentPara) : undefined;
			if (pid && pid !== rec.id) rec.parent = pid;
			list.push(rec);
		}
	}
	// ids used by markers in the document (possibly dangling) also count when picking new ids
	const ever = new Set<string>(list.map((c) => c.id));
	const starts = new Set<string>(), ends = new Set<string>();
	for (const tag of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
		for (const e of Array.from(doc.xml.getElementsByTagNameNS(W, tag))) {
			const id = wAttr(e, "id"); if (id === null) continue;
			const n = parseInt(id, 10); if (!isNaN(n)) maxId = Math.max(maxId, n);
			if (tag === "commentRangeStart") starts.add(id); else if (tag === "commentRangeEnd") ends.add(id);
		}
	}
	const pairs = new Set<string>([...starts].filter((id) => ends.has(id) && ever.has(id)));
	const has = (id: string) => doc.styles.map.has(id);
	const st: CommentsState = {
		paths, exists, orig, origById, list, initialKey: stateKey(list), ever, pairs, nextId: maxId + 1, written: false,
		usedParaIds, paraIdCache: new Map(), hasRefStyle: has("CommentReference"), hasTextStyle: has("CommentText"),
	};
	doc.ext.comments = st;
}

// ---------------------------------------------------------------- ids

export function newHexId(used: Set<string>): string {
	for (;;) {
		const v = (1 + Math.floor(Math.random() * 0x7ffffffe)).toString(16).toUpperCase().padStart(8, "0");
		if (!used.has(v)) { used.add(v); return v; }
	}
}

export function nowIso(): string {
	return new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
}

// ---------------------------------------------------------------- writing

function ensureNs(root: Element, prefix: string, uri: string) {
	if (root.lookupNamespaceURI(prefix) !== uri) root.setAttributeNS(XMLNS, "xmlns:" + prefix, uri);
}

function el(d: XMLDocument, name: string, attrs: Record<string, string> = {}): Element {
	const e = d.createElementNS(W, "w:" + name);
	for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, "w:" + k, v);
	return e;
}

/** Builds the w:p children of a comment from plain text paragraphs. */
function buildParas(st: CommentsState, d: XMLDocument, rec: CommentRec, tplPPr: Element | null, tplRef: Element | null, wantIds: boolean): Element[] {
	const out: Element[] = [];
	rec.paras.forEach((text, i) => {
		const p = el(d, "p");
		if (wantIds) {
			const last = i === rec.paras.length - 1;
			let pid = last ? rec.paraId : null;
			if (!pid) {
				const key = rec.id + ":" + i;
				pid = st.paraIdCache.get(key) ?? newHexId(st.usedParaIds);
				st.paraIdCache.set(key, pid);
			}
			p.setAttributeNS(W14, "w14:paraId", pid);
			p.setAttributeNS(W14, "w14:textId", "77777777");
		}
		if (tplPPr) p.appendChild(tplPPr.cloneNode(true));
		else if (st.hasTextStyle) { const pPr = el(d, "pPr"); pPr.appendChild(el(d, "pStyle", { val: "CommentText" })); p.appendChild(pPr); }
		if (i === 0) {
			if (tplRef) p.appendChild(tplRef.cloneNode(true));
			else {
				const r = el(d, "r");
				if (st.hasRefStyle) { const rPr = el(d, "rPr"); rPr.appendChild(el(d, "rStyle", { val: "CommentReference" })); r.appendChild(rPr); }
				r.appendChild(el(d, "annotationRef"));
				p.appendChild(r);
			}
		}
		const pieces = text.split(/(\t)/);
		const r = el(d, "r");
		for (const piece of pieces) {
			if (!piece) continue;
			if (piece === "\t") { r.appendChild(el(d, "tab")); continue; }
			const t = el(d, "t");
			t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
			t.textContent = piece;
			r.appendChild(t);
		}
		if (r.firstChild) p.appendChild(r);
		out.push(p);
	});
	return out;
}

function newCommentsDoc(): XMLDocument {
	return parseXmlText(`<w:comments xmlns:mc="${MC}" xmlns:w="${W}" xmlns:w14="${W14}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" mc:Ignorable="w14"/>`);
}

export function buildCommentsXml(st: CommentsState): string {
	const d = st.orig.comments ? parseXmlText(st.orig.comments) : newCommentsDoc();
	const root = d.documentElement;
	const byId = new Map(st.list.map((c) => [c.id, c]));
	const seen = new Set<string>();
	let needW14 = false;
	for (const c of wKids(root, "comment")) {
		const id = wAttr(c, "id");
		const rec = id !== null ? byId.get(id) : undefined;
		if (!rec || seen.has(rec.id)) { root.removeChild(c); continue; }
		seen.add(rec.id);
		const o = st.origById.get(rec.id);
		const ps = commentParas(c);
		const changedText = !o || rec.paras.join("\n") !== o.text;
		if (changedText) {
			const first = ps[0] ?? null;
			const tplPPr = first ? wKid(first, "pPr") : null;
			const tplRef = first ? (Array.from(first.getElementsByTagNameNS(W, "annotationRef"))[0]?.parentNode as Element | undefined) ?? null : null;
			const wantIds = !!rec.paraId || ps.some((p) => p.hasAttributeNS(W14, "paraId"));
			if (wantIds && !rec.paraId) rec.paraId = newHexId(st.usedParaIds);
			const fresh = buildParas(st, d, rec, tplPPr, tplRef && isW(tplRef, "r") ? tplRef : null, wantIds);
			for (const k of Array.from(c.childNodes)) c.removeChild(k);
			for (const p of fresh) c.appendChild(p);
			needW14 = needW14 || wantIds;
		} else if (rec.paraId && (o?.paraId ?? null) !== rec.paraId && ps.length) {
			ps[ps.length - 1].setAttributeNS(W14, "w14:paraId", rec.paraId);
			needW14 = true;
		}
	}
	for (const rec of st.list) {
		if (seen.has(rec.id)) continue;
		const c = el(d, "comment", { id: rec.id, author: rec.author, date: rec.date || nowIso() });
		if (rec.initials) c.setAttributeNS(W, "w:initials", rec.initials);
		if (!rec.paraId) rec.paraId = newHexId(st.usedParaIds);
		for (const p of buildParas(st, d, rec, null, null, true)) c.appendChild(p);
		root.appendChild(c);
		needW14 = true;
	}
	if (needW14) ensureNs(root, "w14", W14);
	return serializeXml(d);
}

/** Assigns paraIds where commentsExtended needs them. Returns true when commentsExtended must be written. */
export function prepareExtended(st: CommentsState): boolean {
	const byId = new Map(st.list.map((c) => [c.id, c]));
	const need = st.exists.ext || st.list.some((c) => c.done || (c.parent && byId.has(c.parent)));
	if (!need) return false;
	for (const c of st.list) {
		const parent = c.parent ? byId.get(c.parent) : undefined;
		if (!c.paraId && (c.isNew || c.done || parent)) c.paraId = newHexId(st.usedParaIds);
		if (parent && !parent.paraId) parent.paraId = newHexId(st.usedParaIds);
	}
	return true;
}

export function buildExtendedXml(st: CommentsState): string {
	const d = st.orig.ext ? parseXmlText(st.orig.ext) : parseXmlText(`<w15:commentsEx xmlns:mc="${MC}" xmlns:w15="${W15}" mc:Ignorable="w15"/>`);
	const root = d.documentElement;
	const byId = new Map(st.list.map((c) => [c.id, c]));
	const entries = new Map<string, Element>();
	for (const e of Array.from(root.getElementsByTagNameNS(W15, "commentEx"))) {
		const pid = e.getAttributeNS(W15, "paraId")?.toUpperCase();
		if (pid) entries.set(pid, e);
	}
	// entries of deleted comments go away
	const livePara = new Set(st.list.map((c) => c.paraId).filter(Boolean) as string[]);
	for (const [id, o] of st.origById) {
		if (byId.has(id) || !o.paraId || livePara.has(o.paraId)) continue;
		const e = entries.get(o.paraId);
		if (e) { e.parentNode?.removeChild(e); entries.delete(o.paraId); }
	}
	for (const c of st.list) {
		if (!c.paraId) continue;
		const o = st.origById.get(c.id);
		const parent = c.parent ? byId.get(c.parent) : undefined;
		const parentPara = parent?.paraId ?? null;
		let e = entries.get(c.paraId);
		if (!e) {
			if (!(c.isNew || c.done || parentPara || (o && (o.done || o.parentParaId)))) continue;
			e = d.createElementNS(W15, "w15:commentEx");
			e.setAttributeNS(W15, "w15:paraId", c.paraId);
			if (parentPara) e.setAttributeNS(W15, "w15:paraIdParent", parentPara);
			e.setAttributeNS(W15, "w15:done", c.done ? "1" : "0");
			root.appendChild(e);
			entries.set(c.paraId, e);
			continue;
		}
		const curDone = e.getAttributeNS(W15, "done");
		if ((curDone === "1" || curDone === "true") !== c.done) e.setAttributeNS(W15, "w15:done", c.done ? "1" : "0");
		const curParent = e.getAttributeNS(W15, "paraIdParent")?.toUpperCase() || null;
		if (curParent !== parentPara) {
			if (parentPara) e.setAttributeNS(W15, "w15:paraIdParent", parentPara);
			else e.removeAttributeNS(W15, "paraIdParent");
		}
	}
	return serializeXml(d);
}

/** Updates commentsIds.xml / commentsExtensible.xml when they exist (never creates them). */
export function buildIdsXml(st: CommentsState): { ids: string | null; cex: string | null } {
	if (!st.orig.ids) return { ids: null, cex: null };
	const d = parseXmlText(st.orig.ids);
	const root = d.documentElement;
	const byPara = new Map<string, Element>();
	const durables = new Set<string>();
	for (const e of Array.from(root.getElementsByTagNameNS(W16CID, "commentId"))) {
		const pid = e.getAttributeNS(W16CID, "paraId")?.toUpperCase();
		const du = e.getAttributeNS(W16CID, "durableId")?.toUpperCase();
		if (pid) byPara.set(pid, e);
		if (du) durables.add(du);
	}
	const live = new Set(st.list.map((c) => c.paraId).filter(Boolean) as string[]);
	const removedDurables = new Set<string>();
	for (const [pid, e] of byPara) {
		const owned = [...st.origById.values()].some((o) => o.paraId === pid);
		if (owned && !live.has(pid)) { removedDurables.add((e.getAttributeNS(W16CID, "durableId") ?? "").toUpperCase()); e.parentNode?.removeChild(e); byPara.delete(pid); }
	}
	const added: { durable: string; date: string }[] = [];
	for (const c of st.list) {
		if (!c.paraId || byPara.has(c.paraId)) continue;
		const du = newHexId(durables);
		const e = d.createElementNS(W16CID, "w16cid:commentId");
		e.setAttributeNS(W16CID, "w16cid:paraId", c.paraId);
		e.setAttributeNS(W16CID, "w16cid:durableId", du);
		root.appendChild(e);
		byPara.set(c.paraId, e);
		added.push({ durable: du, date: c.date });
	}
	let cex: string | null = null;
	if (st.orig.cex && (added.length || removedDurables.size)) {
		const x = parseXmlText(st.orig.cex);
		const xr = x.documentElement;
		for (const e of Array.from(xr.getElementsByTagNameNS(W16CEX, "commentExtensible"))) {
			if (removedDurables.has((e.getAttributeNS(W16CEX, "durableId") ?? "").toUpperCase())) e.parentNode?.removeChild(e);
		}
		for (const a of added) {
			const e = x.createElementNS(W16CEX, "w16cex:commentExtensible");
			e.setAttributeNS(W16CEX, "w16cex:durableId", a.durable);
			if (a.date) e.setAttributeNS(W16CEX, "w16cex:dateUtc", a.date.endsWith("Z") ? a.date : new Date(a.date).toISOString().replace(/\.\d{3}Z$/, "Z"));
			xr.appendChild(e);
		}
		cex = serializeXml(x);
	}
	return { ids: serializeXml(d), cex };
}

/** Adds a relationship and content type override for a part when missing. Reads the current zip state. */
export async function ensurePartRegistered(doc: DocxDocument, partPath: string, relType: string, contentType: string): Promise<void> {
	const relsPath = relsPathOf(doc.mainPart.path);
	const relsText = await readText(doc, relsPath);
	const rx = relsText ? parseXmlText(relsText) : parseXmlText(`<Relationships xmlns="${PKG_REL}"/>`);
	const rels = Array.from(rx.getElementsByTagNameNS(PKG_REL, "Relationship"));
	if (!rels.some((r) => r.getAttribute("Type") === relType && normPath(doc.mainPart.dir, r.getAttribute("Target") ?? "") === partPath)) {
		const ids = new Set(rels.map((r) => r.getAttribute("Id")));
		let n = rels.length + 1;
		while (ids.has("rId" + n)) n++;
		const r = rx.createElementNS(PKG_REL, "Relationship");
		r.setAttribute("Id", "rId" + n);
		r.setAttribute("Type", relType);
		const dir = doc.mainPart.dir;
		r.setAttribute("Target", dir && partPath.startsWith(dir + "/") ? partPath.slice(dir.length + 1) : "/" + partPath);
		rx.documentElement.appendChild(r);
		doc.zip.file(relsPath, serializeXml(rx));
		doc.mainPart.rels.set("rId" + n, { target: partPath, external: false });
	}
	const ctText = await readText(doc, "[Content_Types].xml");
	if (ctText) {
		const cx = parseXmlText(ctText);
		const ovs = Array.from(cx.getElementsByTagNameNS(CT_NS, "Override"));
		if (!ovs.some((o) => (o.getAttribute("PartName") ?? "").replace(/^\//, "") === partPath)) {
			const o = cx.createElementNS(CT_NS, "Override");
			o.setAttribute("PartName", "/" + partPath);
			o.setAttribute("ContentType", contentType);
			cx.documentElement.appendChild(o);
			doc.zip.file("[Content_Types].xml", serializeXml(cx));
		}
	}
}

/** Writes every comment part. Called from beforeZip when comments changed. */
export async function writeComments(doc: DocxDocument, st: CommentsState): Promise<void> {
	const writeExt = prepareExtended(st);
	doc.zip.file(st.paths.comments, buildCommentsXml(st));
	if (!st.exists.comments) await ensurePartRegistered(doc, st.paths.comments, REL_COMMENTS, CT_COMMENTS);
	if (writeExt) {
		doc.zip.file(st.paths.ext, buildExtendedXml(st));
		if (!st.exists.ext) await ensurePartRegistered(doc, st.paths.ext, REL_EXT, CT_EXT);
	}
	const extra = buildIdsXml(st);
	if (extra.ids && st.paths.ids) doc.zip.file(st.paths.ids, extra.ids);
	if (extra.cex && st.paths.cex) doc.zip.file(st.paths.cex, extra.cex);
	st.written = true;
}

/** Removes leftover markers of deleted comments and lone range markers from document.xml. */
export function cleanupDocumentXml(doc: DocxDocument, st: CommentsState): void {
	const live = new Set(st.list.map((c) => c.id));
	const gone = [...st.ever].filter((id) => !live.has(id));
	const body = doc.body;
	const collect = (tag: string) => Array.from(body.getElementsByTagNameNS(W, tag));
	if (gone.length) {
		const g = new Set(gone);
		for (const tag of ["commentRangeStart", "commentRangeEnd"]) for (const e of collect(tag)) if (g.has(wAttr(e, "id") ?? "")) e.parentNode?.removeChild(e);
		for (const e of collect("commentReference")) {
			if (!g.has(wAttr(e, "id") ?? "")) continue;
			const r = e.parentNode as Element | null;
			if (r && isW(r, "r") && wKids(r).every((k) => k === e || k.localName === "rPr")) r.parentNode?.removeChild(r);
			else e.parentNode?.removeChild(e);
		}
	}
	// a range whose start or end was deleted together with text becomes a point comment
	const starts = collect("commentRangeStart"), ends = collect("commentRangeEnd");
	const sIds = new Set(starts.map((e) => wAttr(e, "id"))), eIds = new Set(ends.map((e) => wAttr(e, "id")));
	for (const e of starts) { const id = wAttr(e, "id") ?? ""; if (st.pairs.has(id) && live.has(id) && !eIds.has(id)) e.parentNode?.removeChild(e); }
	for (const e of ends) { const id = wAttr(e, "id") ?? ""; if (st.pairs.has(id) && live.has(id) && !sIds.has(id)) e.parentNode?.removeChild(e); }
}
