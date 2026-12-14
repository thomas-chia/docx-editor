/*
 * Images: insert from a file picker, paste, drag and drop; select, resize with handles,
 * delete. Each image is a new inline w:drawing run registered with doc.reg and shown as
 * an atomic span, so undo and redo are plain DOM snapshots. The media bytes and the image
 * relationship are pending until save and only written when the run is still referenced.
 * A resize is stored on the span as data-cx / data-cy (EMU) and written into wp:extent
 * and a:xfrm/a:ext when the document is serialized.
 */
import { A, DocxDocument, R, W, WP, extensions, isEl } from "../../engine";
import { DocxEditor, editorFeatures } from "../../editor";
import { PIC_NS, RT, addRel, editableAt, insertInline, newMediaPath, newRelId, partOfNode, pkg, zoomOf } from "./pkg";

const EMU = 9525; // per CSS px

interface ImgState { loadDocPr: WeakSet<Element>; maxDocPr: number; orig: Map<Element, string[]> }
function st(doc: DocxDocument): ImgState {
	let s = doc.ext.objectsImages as ImgState | undefined;
	if (!s) {
		s = { loadDocPr: new WeakSet(), maxDocPr: 0, orig: new Map() };
		doc.ext.objectsImages = s;
	}
	return s;
}

function docPrs(x: XMLDocument | null): Element[] {
	return x ? Array.from(x.getElementsByTagNameNS(WP, "docPr")) : [];
}

function nextDocPrId(doc: DocxDocument): number {
	const s = st(doc);
	let max = s.maxDocPr;
	for (const e of docPrs(doc.xml)) max = Math.max(max, parseInt(e.getAttribute("id") ?? "0", 10) || 0);
	for (const x of doc.parts.values()) for (const e of docPrs(x)) max = Math.max(max, parseInt(e.getAttribute("id") ?? "0", 10) || 0);
	s.maxDocPr = max + 1;
	return s.maxDocPr;
}

/** The extent-bearing elements of an image run: wp:extent and the picture's a:xfrm/a:ext. */
function extentEls(run: Element): Element[] {
	const out: Element[] = [];
	const ext = run.getElementsByTagNameNS(WP, "extent")[0];
	if (ext) out.push(ext);
	const spPr = run.getElementsByTagNameNS(PIC_NS, "spPr")[0];
	const xfrm = spPr ? Array.from(spPr.childNodes).find((c) => isEl(c) && (c as Element).localName === "xfrm") as Element | undefined : undefined;
	const aext = xfrm ? Array.from(xfrm.childNodes).find((c) => isEl(c) && (c as Element).localName === "ext") as Element | undefined : undefined;
	if (aext) out.push(aext);
	return out;
}

/** True when the atomic run is a DrawingML picture we can resize. */
export function isResizableImage(doc: DocxDocument, span: HTMLElement): boolean {
	const node = span.dataset.aid ? doc.nodes.get(span.dataset.aid) : undefined;
	if (!node || !span.querySelector(":scope > img")) return false;
	if (node.getElementsByTagNameNS(W, "txbxContent").length) return false;
	return !!node.getElementsByTagNameNS(WP, "extent")[0] && !!node.getElementsByTagNameNS(A, "blip")[0];
}

function el(doc: DocxDocument, ns: string, qn: string, attrs: Record<string, string> = {}, kids: Element[] = []): Element {
	const e = doc.xml.createElementNS(ns, qn);
	for (const [k, v] of Object.entries(attrs)) {
		if (k.startsWith("r:")) e.setAttributeNS(R, k, v);
		else e.setAttribute(k, v);
	}
	for (const k of kids) e.appendChild(k);
	return e;
}

export function buildDrawingRun(doc: DocxDocument, relId: string, cx: number, cy: number, name: string): Element {
	const id = String(nextDocPrId(doc));
	const run = doc.xml.createElementNS(W, "w:r");
	const rPr = doc.xml.createElementNS(W, "w:rPr");
	rPr.appendChild(doc.xml.createElementNS(W, "w:noProof"));
	run.appendChild(rPr);
	const pic = el(doc, PIC_NS, "pic:pic", {}, [
		el(doc, PIC_NS, "pic:nvPicPr", {}, [el(doc, PIC_NS, "pic:cNvPr", { id, name }), el(doc, PIC_NS, "pic:cNvPicPr")]),
		el(doc, PIC_NS, "pic:blipFill", {}, [el(doc, A, "a:blip", { "r:embed": relId }), el(doc, A, "a:stretch", {}, [el(doc, A, "a:fillRect")])]),
		el(doc, PIC_NS, "pic:spPr", {}, [
			el(doc, A, "a:xfrm", {}, [el(doc, A, "a:off", { x: "0", y: "0" }), el(doc, A, "a:ext", { cx: String(cx), cy: String(cy) })]),
			el(doc, A, "a:prstGeom", { prst: "rect" }, [el(doc, A, "a:avLst")]),
		]),
	]);
	const inline = el(doc, WP, "wp:inline", { distT: "0", distB: "0", distL: "0", distR: "0" }, [
		el(doc, WP, "wp:extent", { cx: String(cx), cy: String(cy) }),
		el(doc, WP, "wp:effectExtent", { l: "0", t: "0", r: "0", b: "0" }),
		el(doc, WP, "wp:docPr", { id, name: "Picture " + id }),
		el(doc, WP, "wp:cNvGraphicFramePr", {}, [el(doc, A, "a:graphicFrameLocks", { noChangeAspect: "1" })]),
		el(doc, A, "a:graphic", {}, [el(doc, A, "a:graphicData", { uri: "http://schemas.openxmlformats.org/drawingml/2006/picture" }, [pic])]),
	]);
	const drawing = doc.xml.createElementNS(W, "w:drawing");
	drawing.appendChild(inline);
	run.appendChild(drawing);
	return run;
}

// ---------------------------------------------------------------- reading files

const NATIVE = new Set(["png", "jpeg", "gif", "bmp"]);

function sniff(b: Uint8Array): string | null {
	if (b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return "png";
	if (b[0] === 0xff && b[1] === 0xd8) return "jpeg";
	if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return "gif";
	if (b[0] === 0x42 && b[1] === 0x4d) return "bmp";
	return null;
}

async function blobToBytes(b: Blob): Promise<Uint8Array> {
	return new Uint8Array(await b.arrayBuffer());
}

async function loadImage(url: string): Promise<HTMLImageElement> {
	const img = new Image();
	img.src = url;
	await new Promise<void>((res, rej) => { img.onload = () => res(); img.onerror = () => rej(new Error("This image could not be read")); });
	return img;
}

export interface Prepared { bytes: Uint8Array; ext: string; url: string; w: number; h: number; name: string }

/** Reads an image file; formats Word may not show (webp, svg, avif…) are converted to PNG. */
export async function prepareImage(file: Blob, name = "image"): Promise<Prepared> {
	let bytes = await blobToBytes(file);
	let ext = sniff(bytes);
	let url = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: ext ? "image/" + ext : file.type || "image/png" }));
	const img = await loadImage(url);
	const w = img.naturalWidth || 300, h = img.naturalHeight || 200;
	if (!ext || !NATIVE.has(ext)) {
		const c = document.createElement("canvas");
		c.width = w; c.height = h;
		c.getContext("2d")!.drawImage(img, 0, 0);
		const png: Blob = await new Promise((res, rej) => c.toBlob((b) => (b ? res(b) : rej(new Error("Image conversion failed"))), "image/png"));
		URL.revokeObjectURL(url);
		bytes = await blobToBytes(png);
		ext = "png";
		url = URL.createObjectURL(png);
	}
	return { bytes, ext: ext === "jpeg" ? "jpeg" : ext, url, w, h, name };
}

/** Width available for an image at this point (text width, or the table cell). */
function availWidth(ed: DocxEditor, at: Node): number {
	const g = ed.doc.geometry();
	let w = g.width - g.marginLeft - g.marginRight;
	const e = at.nodeType === 1 ? (at as HTMLElement) : at.parentElement;
	const cell = e?.closest<HTMLElement>(".docx-cell, .docx-note-body");
	if (cell && cell.clientWidth) w = Math.min(w, cell.clientWidth - 2);
	return Math.max(24, Math.floor(w));
}

export async function insertImages(ed: DocxEditor, files: Blob[], range: Range): Promise<HTMLElement[]> {
	const doc = ed.doc;
	const prepared: Prepared[] = [];
	for (const f of files) prepared.push(await prepareImage(f, (f as File).name || "image"));
	if (!prepared.length) return [];
	ed.record("image", true);
	const out: HTMLElement[] = [];
	let r = range;
	for (const p of prepared) {
		const part = partOfNode(doc, r.startContainer);
		const max = availWidth(ed, r.startContainer);
		let w = p.w, h = p.h;
		if (w > max) { h = Math.round((h * max) / w); w = max; }
		const media = newMediaPath(doc, "image", p.ext === "jpeg" ? "jpeg" : p.ext);
		const relId = newRelId(doc, part.path, "rIdImg");
		const rel = media.slice((part.dir ? part.dir + "/" : "").length);
		addRel(doc, part.path, { id: relId, type: RT + "image", target: rel, media: { path: media, bytes: p.bytes } });
		doc.media.set(media, p.url);
		doc.urls.push(p.url);
		const run = buildDrawingRun(doc, relId, Math.round(w * EMU), Math.round(h * EMU), media.split("/").pop()!);
		const span = doc.h("span", "docx-atomic");
		span.contentEditable = "false";
		span.dataset.aid = doc.reg(run);
		const img = doc.h("img");
		img.src = p.url;
		img.draggable = false;
		img.width = Math.round(w);
		img.height = Math.round(h);
		span.appendChild(img);
		r = insertInline(ed, r, span);
		out.push(span);
	}
	ed.changed();
	return out;
}

// ---------------------------------------------------------------- save: sizes and ids

function applySizes(doc: DocxDocument, host: HTMLElement) {
	const s = st(doc);
	host.querySelectorAll<HTMLElement>("span[data-aid]").forEach((span) => {
		const node = doc.nodes.get(span.dataset.aid!);
		if (!node) return;
		const els = span.dataset.cx || s.orig.has(node) ? extentEls(node) : [];
		if (!els.length) return;
		if (span.dataset.cx && span.dataset.cy) {
			if (!s.orig.has(node)) s.orig.set(node, els.map((e) => (e.getAttribute("cx") ?? "") + "," + (e.getAttribute("cy") ?? "")));
			for (const e of els) { e.setAttribute("cx", span.dataset.cx); e.setAttribute("cy", span.dataset.cy); }
		} else {
			const o = s.orig.get(node)!;
			els.forEach((e, i) => { const [cx, cy] = (o[i] ?? "").split(","); if (cx) { e.setAttribute("cx", cx); e.setAttribute("cy", cy); } });
			s.orig.delete(node);
		}
	});
	// copies of a drawing (an atomic node used twice) need their own docPr id
	const seen = new Map<string, Element>();
	const all = docPrs(doc.xml);
	for (const e of all) if (s.loadDocPr.has(e)) seen.set(e.getAttribute("id") ?? "", e);
	for (const e of all) {
		if (s.loadDocPr.has(e)) continue;
		const id = e.getAttribute("id") ?? "";
		if (seen.has(id) && seen.get(id) !== e) {
			const n = String(nextDocPrId(doc));
			e.setAttribute("id", n);
			seen.set(n, e);
		} else seen.set(id, e);
	}
}

extensions.push({
	name: "objects-images",
	onLoad(doc) {
		const s = st(doc);
		for (const e of docPrs(doc.xml)) s.loadDocPr.add(e);
		pkg(doc);
	},
	afterReconcile(doc, host) { applySizes(doc, host); },
});

// ---------------------------------------------------------------- editor: insert, paste, drop, resize

export function imageFiles(dt: DataTransfer | null): File[] {
	if (!dt) return [];
	const out: File[] = [];
	for (const f of Array.from(dt.files ?? [])) if (/^image\//.test(f.type)) out.push(f);
	if (!out.length && dt.items) for (const it of Array.from(dt.items)) if (it.kind === "file" && /^image\//.test(it.type)) { const f = it.getAsFile(); if (f) out.push(f); }
	return out;
}

export function pickImage(ed: DocxEditor) {
	const input = (ed as unknown as { objImageInput?: HTMLInputElement }).objImageInput;
	if (!input) return;
	ed.captureRange();
	const range = ed.currentRange()?.cloneRange() ?? null;
	(input as HTMLInputElement & { objRange?: Range | null }).objRange = range;
	input.value = "";
	input.click();
}

function caretFromPoint(d: Document, x: number, y: number): Range | null {
	const dd = d as Document & { caretRangeFromPoint?(x: number, y: number): Range | null; caretPositionFromPoint?(x: number, y: number): { offsetNode: Node; offset: number } | null };
	if (dd.caretRangeFromPoint) return dd.caretRangeFromPoint(x, y);
	const p = dd.caretPositionFromPoint?.(x, y);
	if (!p) return null;
	const r = d.createRange(); r.setStart(p.offsetNode, p.offset); r.collapse(true);
	return r;
}

function fallbackRange(ed: DocxEditor): Range {
	const r = ed.root.ownerDocument.createRange();
	const ps = ed.body.querySelectorAll(":scope > p");
	const last = ps[ps.length - 1];
	if (last) { r.selectNodeContents(last); r.collapse(false); } else { r.selectNodeContents(ed.body); r.collapse(false); }
	return r;
}

editorFeatures.push({
	name: "objects-images",
	attach(ed) {
		const d = ed.root.ownerDocument;
		const input = d.createElement("input");
		input.type = "file";
		input.accept = "image/png,image/jpeg,image/gif,image/bmp,image/webp,image/svg+xml,image/*";
		input.multiple = true;
		input.className = "docx-obj-file";
		input.style.display = "none";
		ed.root.appendChild(input);
		(ed as unknown as { objImageInput?: HTMLInputElement }).objImageInput = input;
		input.addEventListener("change", () => {
			const files = Array.from(input.files ?? []).filter((f) => /^image\//.test(f.type) || /\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(f.name));
			const saved = (input as HTMLInputElement & { objRange?: Range | null }).objRange;
			const range = saved && editableAt(ed.body, saved.startContainer) ? saved : fallbackRange(ed);
			if (files.length) void insertImages(ed, files, range).catch((e) => ed.setStatus(String(e?.message ?? e), "error"));
		});

		ed.pasteHandlers.push((e) => {
			const dt = e.clipboardData;
			if (!dt || dt.getData("text/html")) return false;
			const files = imageFiles(dt);
			if (!files.length) return false;
			e.preventDefault();
			let r = ed.currentRange()?.cloneRange() ?? null;
			if (!r || !editableAt(ed.body, r.startContainer)) r = fallbackRange(ed);
			void insertImages(ed, files, r).catch((err) => ed.setStatus(String(err?.message ?? err), "error"));
			return true;
		});
		ed.dropHandlers.push((e) => {
			const files = imageFiles(e.dataTransfer);
			if (!files.length) return false;
			e.preventDefault();
			let r = caretFromPoint(d, e.clientX, e.clientY);
			if (!r || !editableAt(ed.body, r.startContainer)) r = ed.currentRange()?.cloneRange() ?? null;
			if (!r || !editableAt(ed.body, r.startContainer)) r = fallbackRange(ed);
			void insertImages(ed, files, r).catch((err) => ed.setStatus(String(err?.message ?? err), "error"));
			return true;
		});
		ed.on(ed.body, "dragover", (e) => { if (ed.editing && Array.from(e.dataTransfer?.types ?? []).includes("Files")) e.preventDefault(); });

		// ---- selection and resize
		const overlay = d.createElement("div");
		overlay.className = "docx-img-overlay";
		overlay.style.display = "none";
		for (const h of ["nw", "ne", "sw", "se"]) {
			const k = d.createElement("div");
			k.className = "docx-img-handle";
			k.dataset.h = h;
			overlay.appendChild(k);
		}
		const sizeTip = d.createElement("div");
		sizeTip.className = "docx-img-size";
		overlay.appendChild(sizeTip);
		ed.page.appendChild(overlay);
		let sel: HTMLElement | null = null;
		const imgOf = (s: HTMLElement) => s.querySelector<HTMLImageElement>(":scope > img");
		const place = () => {
			if (!sel || !ed.body.contains(sel) || !ed.editing) { overlay.style.display = "none"; sel = null; return; }
			const img = imgOf(sel);
			if (!img) { overlay.style.display = "none"; return; }
			const z = zoomOf(ed.page);
			const pr = ed.page.getBoundingClientRect(), ir = img.getBoundingClientRect();
			overlay.style.display = "";
			overlay.style.left = (ir.left - pr.left) / z + "px";
			overlay.style.top = (ir.top - pr.top) / z + "px";
			overlay.style.width = ir.width / z + "px";
			overlay.style.height = ir.height / z + "px";
		};
		const selectImage = (span: HTMLElement | null) => {
			sel = span;
			if (span) {
				const r = d.createRange();
				r.selectNode(span);
				ed.select(r);
			}
			place();
		};
		(ed as unknown as { objSelectImage?: (s: HTMLElement | null) => void }).objSelectImage = selectImage;
		ed.on(ed.body, "mousedown", (e) => {
			const img = (e.target as HTMLElement)?.closest?.("img");
			const span = img?.parentElement;
			if (ed.editing && img && span && span.dataset.aid !== undefined && isResizableImage(ed.doc, span) && !span.closest(".docx-header,.docx-footer,.docx-textbox")) {
				e.preventDefault();
				ed.body.focus({ preventScroll: true } as FocusOptions);
				selectImage(span);
			} else if (sel) selectImage(null);
		});
		ed.on(ed.scroller, "scroll", () => place(), { passive: true });
		const mo = new MutationObserver(() => { if (!ed.editing && sel) selectImage(null); });
		mo.observe(ed.body, { attributes: true, attributeFilter: ["contenteditable"] });
		ed.changeListeners.push(() => { if (sel) place(); });
		ed.keyHandlers.push((e) => {
			if (!sel || !ed.editing) return false;
			if (!ed.body.contains(sel)) { selectImage(null); return false; }
			if (e.key === "Backspace" || e.key === "Delete") {
				e.preventDefault(); e.stopPropagation();
				ed.record("delete", true);
				const r = d.createRange();
				r.setStartBefore(sel); r.collapse(true);
				const p = sel.closest("p");
				sel.remove();
				if (p && !p.textContent && !p.querySelector("[data-aid],br")) { const br = d.createElement("br"); br.dataset.filler = ""; p.appendChild(br); }
				selectImage(null);
				ed.select(r);
				ed.changed();
				return true;
			}
			if (e.key === "Escape") { selectImage(null); return true; }
			if (!e.ctrlKey && !e.metaKey && e.key.length === 1) selectImage(null);
			else if (e.key.startsWith("Arrow")) selectImage(null);
			return false;
		});
		ed.on(d, "selectionchange", () => {
			if (!sel) return;
			const s = d.getSelection();
			if (!s || !s.rangeCount) return;
			const r = s.getRangeAt(0);
			if (!(r.startContainer === sel.parentNode && r.endContainer === sel.parentNode && r.endOffset - r.startOffset === 1 && sel.parentNode!.childNodes[r.startOffset] === sel)) {
				if (!sel.contains(r.startContainer)) selectImage(null);
			}
		});
		overlay.addEventListener("pointerdown", (e) => {
			const h = (e.target as HTMLElement).dataset?.h;
			if (!h || !sel) return;
			e.preventDefault(); e.stopPropagation();
			const span = sel, img = imgOf(span)!;
			const z = zoomOf(ed.page);
			const ir = img.getBoundingClientRect();
			const w0 = ir.width / z, h0 = ir.height / z;
			const before = { style: img.getAttribute("style"), w: img.getAttribute("width"), hh: img.getAttribute("height") };
			const x0 = e.clientX, y0 = e.clientY;
			let w = w0, hh = h0;
			(e.target as HTMLElement).setPointerCapture?.(e.pointerId);
			const move = (ev: PointerEvent) => {
				const dx = (ev.clientX - x0) / z * (h.includes("w") ? -1 : 1);
				const dy = (ev.clientY - y0) / z * (h.includes("n") ? -1 : 1);
				w = Math.max(16, w0 + dx);
				hh = ev.shiftKey ? Math.max(16, h0 + dy) : Math.max(16, (w * h0) / w0);
				img.style.width = Math.round(w) + "px";
				img.style.height = Math.round(hh) + "px";
				sizeTip.textContent = Math.round(w) + " × " + Math.round(hh);
				place();
			};
			const up = () => {
				d.removeEventListener("pointermove", move);
				d.removeEventListener("pointerup", up);
				sizeTip.textContent = "";
				if (Math.round(w) === Math.round(w0) && Math.round(hh) === Math.round(h0)) return;
				// restore, snapshot for undo, then apply the final size
				if (before.style === null) img.removeAttribute("style"); else img.setAttribute("style", before.style);
				ed.record("resize", true);
				setImageSize(span, Math.round(w), Math.round(hh));
				ed.changed();
				place();
			};
			d.addEventListener("pointermove", move);
			d.addEventListener("pointerup", up);
		});
		return () => { mo.disconnect(); overlay.remove(); input.remove(); };
	},
});

/** Sets the displayed and saved size of an image span (CSS px). */
export function setImageSize(span: HTMLElement, w: number, h: number) {
	const img = span.querySelector<HTMLImageElement>(":scope > img");
	if (img) {
		img.width = w; img.height = h;
		img.style.width = w + "px"; img.style.height = h + "px";
	}
	span.dataset.cx = String(Math.round(w * EMU));
	span.dataset.cy = String(Math.round(h * EMU));
}

