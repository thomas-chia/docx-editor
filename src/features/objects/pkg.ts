/*
 * Package plumbing shared by the objects features: relationships, media, content types,
 * styles and settings that must be written into the zip at save time.
 *
 * Relationship ids are chosen when an object is inserted (the XML node needs its r:id
 * before document.xml is serialized) using feature specific prefixes (rIdImg, rIdLink,
 * rIdNotes) so they never collide with the rId<n> numbering other features use.
 * Pending relationships (and their media) are only written when the final XML actually
 * references them, so inserting and then undoing leaves no trace in the package. A
 * relationship written by an earlier save that is no longer referenced is removed again,
 * together with its media file. Relationships of the original document are never touched.
 */
import { DocxDocument, Part, PKG_REL, R, W, XML_DECL, isEl, wAttr } from "../../engine";

export const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
export const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
export const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";
export const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
export const C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
export const MATHML = "http://www.w3.org/1998/Math/MathML";
export const RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";

export interface PendingRel {
	id: string;
	type: string; // full relationship type URI
	target: string; // relative to the part's folder (internal) or an absolute URL (external)
	external?: boolean;
	media?: { path: string; bytes: Uint8Array };
	/** Write even when no r:id attribute references it (part relationships such as footnotes). */
	always?: boolean | (() => boolean);
}

interface PkgState {
	pending: Map<string, Map<string, PendingRel>>; // part path -> id -> rel
	written: Map<string, Set<string>>; // part path -> ids this feature wrote earlier
	trees: Map<string, () => XMLDocument | null>; // part path -> XML used to find references
	overrides: Map<string, string>; // "/word/footnotes.xml" -> content type
	styles: Map<string, Element>; // styleId -> definition we may need to add
	settings: ((s: XMLDocument) => boolean)[];
	mediaNames: Set<string>;
	/** content type overrides this feature wrote (removed again when their part leaves the package) */
	writtenOverrides?: Set<string>;
}

export function pkg(doc: DocxDocument): PkgState {
	let s = doc.ext.objectsPkg as PkgState | undefined;
	if (!s) {
		s = { pending: new Map(), written: new Map(), trees: new Map(), overrides: new Map(), styles: new Map(), settings: [], mediaNames: new Set() };
		s.trees.set(doc.mainPart.path, () => doc.xml);
		doc.ext.objectsPkg = s;
	}
	return s;
}

export function ser(x: XMLDocument): string {
	return XML_DECL + new XMLSerializer().serializeToString(x).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
}

export function parseXmlString(s: string): XMLDocument {
	return new DOMParser().parseFromString(s, "application/xml");
}

export function relsPathOf(part: string): string {
	const i = part.lastIndexOf("/");
	return (i >= 0 ? part.slice(0, i + 1) : "") + "_rels/" + part.slice(i + 1) + ".rels";
}

/** All Part objects the document knows (main, headers, footers, plus parts features registered). */
export function partByPath(doc: DocxDocument, path: string): Part | undefined {
	if (path === doc.mainPart.path) return doc.mainPart;
	return doc.partRels.get(path) ?? (doc.ext.objectsParts as Map<string, Part> | undefined)?.get(path);
}
export function registerPart(doc: DocxDocument, part: Part, tree: () => XMLDocument | null) {
	let m = doc.ext.objectsParts as Map<string, Part> | undefined;
	if (!m) { m = new Map(); doc.ext.objectsParts = m; }
	m.set(part.path, part);
	pkg(doc).trees.set(part.path, tree);
}

/** Which part a DOM node belongs to (notes areas carry data-part). */
export function partOfNode(doc: DocxDocument, n: Node | null): Part {
	const el = n ? (n.nodeType === 1 ? (n as Element) : n.parentElement) : null;
	const host = el?.closest<HTMLElement>("[data-part]");
	return (host && partByPath(doc, host.dataset.part!)) || doc.mainPart;
}

export function newRelId(doc: DocxDocument, partPath: string, prefix: string): string {
	const taken = new Set<string>(partByPath(doc, partPath)?.rels.keys() ?? []);
	for (const id of pkg(doc).pending.get(partPath)?.keys() ?? []) taken.add(id);
	let n = 1;
	while (taken.has(prefix + n)) n++;
	return prefix + n;
}

export function addRel(doc: DocxDocument, partPath: string, rel: PendingRel) {
	const s = pkg(doc);
	let m = s.pending.get(partPath);
	if (!m) { m = new Map(); s.pending.set(partPath, m); }
	m.set(rel.id, rel);
	const part = partByPath(doc, partPath);
	const dir = part?.dir ?? "";
	part?.rels.set(rel.id, { target: rel.external ? rel.target : (dir ? dir + "/" : "") + rel.target, external: !!rel.external });
}

/** A unique word/media/<base>N.<ext> path. */
export function newMediaPath(doc: DocxDocument, base: string, ext: string): string {
	const s = pkg(doc);
	const dir = (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + "media/";
	let n = 1;
	const names = Object.keys(doc.zip.files).map((k) => k.toLowerCase());
	const taken = (p: string) => s.mediaNames.has(p) || names.includes(p.toLowerCase());
	while (taken(dir + base + n + "." + ext)) n++;
	const p = dir + base + n + "." + ext;
	s.mediaNames.add(p);
	return p;
}

export function wantOverride(doc: DocxDocument, partName: string, contentType: string) {
	pkg(doc).overrides.set(partName.startsWith("/") ? partName : "/" + partName, contentType);
}

/** Registers a style definition that is added to styles.xml on save if it is used and missing. */
export function wantStyle(doc: DocxDocument, xml: string): string {
	const el = parseXmlString(`<w:styles xmlns:w="${W}">${xml}</w:styles>`).documentElement.firstElementChild as Element;
	const id = wAttr(el, "styleId")!;
	if (!doc.styles.map.has(id)) doc.styles.map.set(id, el);
	pkg(doc).styles.set(id, el);
	return id;
}

/** Finds a style id by its (case insensitive) name, e.g. "footnote text". */
export function styleIdByName(doc: DocxDocument, name: string, type?: string): string | null {
	const lc = name.toLowerCase();
	for (const [id, el] of doc.styles.map) {
		if (type && wAttr(el, "type") !== type) continue;
		const n = el.getElementsByTagNameNS(W, "name")[0];
		if (n && (wAttr(n, "val") ?? "").toLowerCase() === lc) return id;
	}
	return null;
}

export function wantSettings(doc: DocxDocument, fn: (s: XMLDocument) => boolean) {
	pkg(doc).settings.push(fn);
}

function referencedIds(x: XMLDocument | null): Set<string> {
	const out = new Set<string>();
	if (!x) return out;
	const walk = (e: Element) => {
		for (const a of Array.from(e.attributes)) if (a.namespaceURI === R) out.add(a.value);
		for (let c = e.firstElementChild; c; c = c.nextElementSibling) walk(c);
	};
	walk(x.documentElement);
	return out;
}

async function readXml(doc: DocxDocument, path: string): Promise<XMLDocument | null> {
	const f = doc.zip.file(path);
	if (!f) return null;
	const x = parseXmlString(await f.async("string"));
	return x.getElementsByTagName("parsererror").length ? null : x;
}

const MIME: Record<string, string> = { png: "image/png", jpeg: "image/jpeg", jpg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", tif: "image/tiff", tiff: "image/tiff", svg: "image/svg+xml", webp: "image/webp", emf: "image/x-emf", wmf: "image/x-wmf" };

/** Writes everything pending into doc.zip. Called from the objects beforeZip hook. */
export async function flushPackage(doc: DocxDocument): Promise<void> {
	const s = pkg(doc);
	const mediaExts = new Set<string>();
	const parts = new Set<string>([...s.pending.keys(), ...s.written.keys()]);
	for (const partPath of parts) {
		const refs = referencedIds(s.trees.get(partPath)?.() ?? null);
		const pending = s.pending.get(partPath) ?? new Map<string, PendingRel>();
		let written = s.written.get(partPath);
		if (!written) { written = new Set(); s.written.set(partPath, written); }
		const relsPath = relsPathOf(partPath);
		let rels = await readXml(doc, relsPath);
		let dirty = false;
		const byId = new Map<string, Element>();
		if (rels) for (const r of Array.from(rels.getElementsByTagNameNS(PKG_REL, "Relationship"))) byId.set(r.getAttribute("Id") ?? "", r);
		for (const rel of pending.values()) {
			const want = (typeof rel.always === "function" ? rel.always() : !!rel.always) || refs.has(rel.id);
			const have = byId.get(rel.id);
			if (want && !have) {
				if (!rels) rels = parseXmlString(`<Relationships xmlns="${PKG_REL}"/>`);
				const e = rels.createElementNS(PKG_REL, "Relationship");
				e.setAttribute("Id", rel.id);
				e.setAttribute("Type", rel.type);
				e.setAttribute("Target", rel.target);
				if (rel.external) e.setAttribute("TargetMode", "External");
				rels.documentElement.appendChild(e);
				byId.set(rel.id, e);
				dirty = true;
				written.add(rel.id);
				if (rel.media) doc.zip.file(rel.media.path, rel.media.bytes, { createFolders: false });
			} else if (!want && have && written.has(rel.id)) {
				have.parentNode?.removeChild(have);
				byId.delete(rel.id);
				written.delete(rel.id);
				dirty = true;
				if (rel.media) doc.zip.remove(rel.media.path);
			}
			if (want && rel.media) mediaExts.add(rel.media.path.split(".").pop()!.toLowerCase());
		}
		if (dirty && rels) doc.zip.file(relsPath, ser(rels), { createFolders: false });
	}
	// content types
	if (mediaExts.size || s.overrides.size) {
		const ct = await readXml(doc, "[Content_Types].xml");
		if (ct) {
			let dirty = false;
			const root = ct.documentElement;
			const defaults = new Set(Array.from(root.getElementsByTagNameNS(CT_NS, "Default")).map((e) => (e.getAttribute("Extension") ?? "").toLowerCase()));
			const overrides = new Set(Array.from(root.getElementsByTagNameNS(CT_NS, "Override")).map((e) => e.getAttribute("PartName") ?? ""));
			for (const ext of mediaExts) {
				if (defaults.has(ext)) continue;
				const e = ct.createElementNS(CT_NS, "Default");
				e.setAttribute("Extension", ext);
				e.setAttribute("ContentType", MIME[ext] ?? "application/octet-stream");
				// Defaults conventionally precede Overrides
				const firstOverride = root.getElementsByTagNameNS(CT_NS, "Override")[0] ?? null;
				root.insertBefore(e, firstOverride);
				dirty = true;
			}
			const mine = (s.writtenOverrides ??= new Set());
			for (const [name, type] of s.overrides) {
				if (!doc.zip.file(name.slice(1))) {
					// a part we added that left the package again (undo after a save)
					if (overrides.has(name) && mine.has(name)) {
						for (const o of Array.from(root.getElementsByTagNameNS(CT_NS, "Override"))) if (o.getAttribute("PartName") === name) root.removeChild(o);
						mine.delete(name);
						dirty = true;
					}
					continue;
				}
				if (overrides.has(name)) continue;
				const e = ct.createElementNS(CT_NS, "Override");
				e.setAttribute("PartName", name);
				e.setAttribute("ContentType", type);
				root.appendChild(e);
				mine.add(name);
				dirty = true;
			}
			if (dirty) doc.zip.file("[Content_Types].xml", ser(ct), { createFolders: false });
		}
	}
	// styles that our content references but styles.xml lacks
	if (s.styles.size) {
		const used = new Set<string>();
		for (const t of s.trees.values()) {
			const x = t();
			if (!x) continue;
			for (const tag of ["pStyle", "rStyle"]) for (const e of Array.from(x.getElementsByTagNameNS(W, tag))) { const v = wAttr(e, "val"); if (v) used.add(v); }
		}
		const need = [...s.styles.keys()].filter((id) => used.has(id));
		if (need.length) {
			const path = (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + "styles.xml";
			const st = await readXml(doc, path);
			if (st) {
				const have = new Set(Array.from(st.documentElement.childNodes).filter(isEl).map((e) => wAttr(e, "styleId")));
				let dirty = false;
				for (const id of need) {
					if (have.has(id)) continue;
					st.documentElement.appendChild(st.importNode(s.styles.get(id)!, true));
					dirty = true;
				}
				if (dirty) doc.zip.file(path, ser(st), { createFolders: false });
			}
		}
	}
	if (s.settings.length) {
		const path = (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + "settings.xml";
		const st = await readXml(doc, path);
		if (st) {
			let dirty = false;
			for (const fn of s.settings) if (fn(st)) dirty = true;
			if (dirty) doc.zip.file(path, ser(st), { createFolders: false });
		}
	}
}

// ---------------------------------------------------------------- small DOM helpers

export const MOD_IS_MAC = typeof navigator !== "undefined" && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);

/** Moves an inserted inline element out of the run span it landed in, splitting the span. */
export function liftOutOfRun(el: HTMLElement) {
	let sp = el.parentElement;
	while (sp && sp.tagName === "SPAN" && sp.dataset.rid !== undefined) {
		const after = sp.cloneNode(false) as HTMLElement;
		while (el.nextSibling) after.appendChild(el.nextSibling);
		sp.parentNode!.insertBefore(el, sp.nextSibling);
		if (after.firstChild) sp.parentNode!.insertBefore(after, el.nextSibling);
		if (!sp.firstChild || !sp.textContent) { if (!sp.querySelector("*")) sp.remove(); }
		sp = el.parentElement;
	}
}

/** Inserts an inline node at the range (replacing selected content) and puts the caret after it. */
export function insertInline(ed: { select(r: Range): void; body: HTMLElement }, range: Range, node: HTMLElement): Range {
	const d = node.ownerDocument;
	if (!range.collapsed) range.deleteContents();
	// never insert directly into the body or a cell container: find or make a paragraph
	let c: Node | null = range.startContainer;
	const elc = c.nodeType === 1 ? (c as HTMLElement) : c.parentElement;
	if (elc && (elc === ed.body || elc.classList.contains("docx-cell") || elc.classList.contains("docx-note-body"))) {
		const kids = elc.childNodes;
		const at = kids[range.startOffset] as HTMLElement | undefined;
		if (at && at.tagName === "P") { range.setStart(at, 0); range.collapse(true); }
		else if (range.startOffset > 0 && (kids[range.startOffset - 1] as HTMLElement)?.tagName === "P") { const p = kids[range.startOffset - 1]; range.setStart(p, p.childNodes.length); range.collapse(true); }
		else { const p = d.createElement("p"); elc.insertBefore(p, at ?? null); range.setStart(p, 0); range.collapse(true); }
	}
	// a filler br stays last
	c = range.startContainer;
	if (c.nodeType === 1) {
		const at = c.childNodes[range.startOffset] as HTMLElement | undefined;
		if (at && at.tagName === "BR" && at.dataset.filler !== undefined) { c.insertBefore(node, at); }
		else range.insertNode(node);
	} else range.insertNode(node);
	liftOutOfRun(node);
	const r = d.createRange();
	r.setStartAfter(node);
	r.collapse(true);
	ed.select(r);
	return r;
}

/** True when the node sits in an editable part of the body (paragraphs, cells, note bodies). */
export function editableAt(body: HTMLElement, n: Node | null): boolean {
	const el = n ? (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement) : null;
	if (!el || !body.contains(el)) return false;
	if (el.closest("[data-aid], [data-mid], .docx-header, .docx-footer, .docx-notes-title")) return false;
	const host = el.closest("[contenteditable]");
	return !!host && host.getAttribute("contenteditable") === "true";
}

/** Zoom factor of the page (CSS zoom): rendered px per layout px. */
export function zoomOf(page: HTMLElement): number {
	const w = page.offsetWidth;
	const rw = page.getBoundingClientRect().width;
	return w && rw ? rw / w : 1;
}
