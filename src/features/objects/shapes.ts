/*
 * Shapes, text boxes, charts, SmartArt and embedded objects (read only, kept verbatim).
 *
 * Text boxes (wps:txbx and v:textbox) render their w:txbxContent paragraphs with full
 * paragraph and run formatting inside a box sized from the drawing extent. Only phrasing
 * elements (spans styled as blocks) are used, because the box sits inside a <p> and undo
 * snapshots are re-parsed as HTML. Charts, SmartArt and OLE objects show their fallback
 * image when the package has one, else a labelled placeholder with the chart title.
 */
import { A, DocxDocument, ParaCtx, Part, R, V, W, WP, emu2px, extensions, isEl, isW, num, wKids } from "../../engine";
import { C_NS, DGM_NS, MC_NS } from "./pkg";

const CHARTEX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
const O_NS = "urn:schemas-microsoft-com:office:office";

interface ObjInfo { title: string; kind: string }

function rid(e: Element, name = "id"): string | null {
	return e.getAttributeNS(R, name) ?? e.getAttribute("r:" + name);
}

function texts(root: Element | null): string {
	if (!root) return "";
	return Array.from(root.getElementsByTagNameNS(A, "t")).map((t) => t.textContent ?? "").join("").trim();
}

async function chartInfo(doc: DocxDocument, path: string): Promise<ObjInfo> {
	const x = await doc.parseXml(path).catch(() => null);
	if (!x) return { title: "", kind: "Chart" };
	const root = x.documentElement;
	const ns = root.namespaceURI === CHARTEX ? CHARTEX : C_NS;
	const title = root.getElementsByTagNameNS(ns, "title")[0] ?? null;
	let t = texts(title);
	if (!t && title) t = Array.from(title.getElementsByTagNameNS(ns, "v")).map((v) => v.textContent).join(" ").trim();
	let kind = "Chart";
	const plot = root.getElementsByTagNameNS(ns, "plotArea")[0];
	if (plot) for (let c = plot.firstElementChild; c; c = c.nextElementSibling) {
		const m = /^(.*)Chart$/.exec(c.localName);
		if (m) {
			const names: Record<string, string> = { bar: "Bar chart", bar3D: "Bar chart", line: "Line chart", line3D: "Line chart", pie: "Pie chart", pie3D: "Pie chart", doughnut: "Doughnut chart", area: "Area chart", area3D: "Area chart", scatter: "Scatter chart", radar: "Radar chart", bubble: "Bubble chart", stock: "Stock chart", surface: "Surface chart", ofPie: "Pie chart" };
			kind = names[m[1]] ?? "Chart";
			break;
		}
	}
	if (!t) {
		// a single series chart without a title shows the series name in Word
		const ser = root.getElementsByTagNameNS(ns, "ser");
		const deleted = root.getElementsByTagNameNS(ns, "autoTitleDeleted")[0];
		const del = deleted && (deleted.getAttribute("val") === "1" || deleted.getAttribute("val") === "true");
		if (ser.length === 1 && !del) {
			const tx = ser[0].getElementsByTagNameNS(ns, "tx")[0];
			if (tx) t = Array.from(tx.getElementsByTagNameNS(ns, "v")).map((v) => v.textContent).join(" ").trim();
		}
	}
	return { title: t, kind };
}

async function smartArtInfo(doc: DocxDocument, path: string): Promise<ObjInfo> {
	const x = await doc.parseXml(path).catch(() => null);
	if (!x) return { title: "", kind: "SmartArt" };
	const out: string[] = [];
	for (const pt of Array.from(x.getElementsByTagNameNS(DGM_NS, "pt"))) {
		const type = pt.getAttribute("type");
		if (type && type !== "node") continue;
		const t = texts(pt.getElementsByTagNameNS(DGM_NS, "t")[0] ?? null);
		if (t) out.push(t);
	}
	return { title: out.slice(0, 6).join(", ") + (out.length > 6 ? ", …" : ""), kind: "SmartArt" };
}

function infos(doc: DocxDocument): Map<string, ObjInfo> {
	let m = doc.ext.objectsCharts as Map<string, ObjInfo> | undefined;
	if (!m) { m = new Map(); doc.ext.objectsCharts = m; }
	return m;
}

async function preload(doc: DocxDocument, x: XMLDocument, part: Part) {
	const m = infos(doc);
	for (const gd of Array.from(x.getElementsByTagNameNS(A, "graphicData"))) {
		const uri = gd.getAttribute("uri") ?? "";
		for (let c = gd.firstElementChild; c; c = c.nextElementSibling) {
			if (/chart/i.test(uri) && c.localName === "chart") {
				const id = rid(c);
				const rel = id ? part.rels.get(id) : undefined;
				if (rel && !rel.external && !m.has(rel.target)) m.set(rel.target, await chartInfo(doc, rel.target));
			} else if (/diagram/i.test(uri) && c.localName === "relIds") {
				const id = rid(c, "dm");
				const rel = id ? part.rels.get(id) : undefined;
				if (rel && !rel.external && !m.has(rel.target)) m.set(rel.target, await smartArtInfo(doc, rel.target));
			}
		}
	}
}

// ---------------------------------------------------------------- classification

type ObjKind = "chart" | "smartart" | "ole" | "shape" | null;

function graphicKind(r: Element): { kind: ObjKind; info?: ObjInfo; name?: string } {
	const gd = r.getElementsByTagNameNS(A, "graphicData")[0];
	const uri = gd?.getAttribute("uri") ?? "";
	if (/chart/i.test(uri)) return { kind: "chart" };
	if (/diagram/i.test(uri)) return { kind: "smartart" };
	if (r.getElementsByTagNameNS(W, "object").length || /ole/i.test(uri)) {
		const ole = r.getElementsByTagNameNS(O_NS, "OLEObject")[0];
		return { kind: "ole", name: ole?.getAttribute("ProgID") ?? "" };
	}
	return { kind: null };
}

function objectInfo(doc: DocxDocument, r: Element, part: Part, kind: ObjKind): ObjInfo {
	const gd = r.getElementsByTagNameNS(A, "graphicData")[0];
	for (let c = gd?.firstElementChild ?? null; c; c = c.nextElementSibling) {
		const id = kind === "chart" && c.localName === "chart" ? rid(c) : kind === "smartart" && c.localName === "relIds" ? rid(c, "dm") : null;
		const rel = id ? part.rels.get(id) : undefined;
		const info = rel ? infos(doc).get(rel.target) : undefined;
		if (info) return info;
	}
	return { title: "", kind: kind === "smartart" ? "SmartArt" : kind === "chart" ? "Chart" : "Object" };
}

/** Media URLs of every picture in the run, including mc:Fallback and VML copies. */
function imagesIn(doc: DocxDocument, r: Element, part: Part): string[] {
	const ids: string[] = [];
	for (const b of Array.from(r.getElementsByTagNameNS(A, "blip"))) { const id = rid(b, "embed"); if (id) ids.push(id); }
	for (const im of Array.from(r.getElementsByTagNameNS(V, "imagedata"))) { const id = rid(im); if (id) ids.push(id); }
	const out: string[] = [];
	for (const id of ids) {
		const rel = part.rels.get(id);
		const url = rel && !rel.external ? doc.media.get(rel.target) : undefined;
		if (url) out.push(url);
	}
	return out;
}

/** What the core renderer would show for this run (first picture of the primary drawing). */
function engineShowsImage(doc: DocxDocument, r: Element, part: Part): boolean {
	const drawing = r.getElementsByTagNameNS(W, "drawing")[0] ?? r.getElementsByTagNameNS(W, "pict")[0] ?? r.getElementsByTagNameNS(W, "object")[0];
	if (!drawing) return false;
	const embeds = Array.from(drawing.getElementsByTagNameNS(A, "blip")).map((b) => rid(b, "embed")).filter(Boolean) as string[];
	if (!embeds.length) for (const im of Array.from(drawing.getElementsByTagNameNS(V, "imagedata"))) { const id = rid(im); if (id) embeds.push(id); }
	const rel = embeds.length ? part.rels.get(embeds[0]) : undefined;
	return !!(rel && !rel.external && doc.media.get(rel.target));
}

/** Size in CSS px from wp:extent or a VML style. */
function sizeOf(r: Element): { w: number; h: number } {
	const ext = r.getElementsByTagNameNS(WP, "extent")[0];
	if (ext) return { w: emu2px(num(ext.getAttribute("cx")) ?? 0), h: emu2px(num(ext.getAttribute("cy")) ?? 0) };
	for (const tag of ["shape", "rect", "roundrect", "oval"]) {
		const sh = r.getElementsByTagNameNS(V, tag)[0];
		const style = sh?.getAttribute("style") ?? "";
		if (!style) continue;
		const px = (k: string) => {
			const m = new RegExp("(?:^|;)\\s*" + k + "\\s*:\\s*([\\d.]+)(pt|in|cm|mm|px)?", "i").exec(style);
			if (!m) return 0;
			const v = parseFloat(m[1]);
			return m[2] === "in" ? v * 96 : m[2] === "cm" ? (v * 96) / 2.54 : m[2] === "mm" ? (v * 96) / 25.4 : m[2] === "px" ? v : (v * 4) / 3;
		};
		return { w: px("width"), h: px("height") };
	}
	return { w: 0, h: 0 };
}

// ---------------------------------------------------------------- text boxes

function renderBoxBlocks(doc: DocxDocument, container: Element, out: HTMLElement, pc: ParaCtx) {
	for (let c = container.firstChild; c; c = c.nextSibling) {
		if (!isEl(c)) continue;
		if (isW(c, "p")) {
			const sp = doc.h("span", "docx-tb-p");
			const ctx = doc.styleParagraph(sp, c, pc.part);
			// paragraph bookkeeping that would leak into the outer paragraph's HTML
			sp.classList.remove("docx-heading");
			for (const k of ["numid", "ilvl", "num", "level", "style"]) delete sp.dataset[k];
			sp.style.removeProperty("--docx-num-w");
			sp.style.removeProperty("--docx-num-font");
			doc.renderInline(c, sp, ctx);
			out.appendChild(sp);
		} else if (isW(c, "tbl")) {
			for (const tr of wKids(c, "tr")) {
				const row = doc.h("span", "docx-tb-row");
				for (const tc of wKids(tr, "tc")) {
					const cell = doc.h("span", "docx-tb-cell");
					renderBoxBlocks(doc, tc, cell, pc);
					row.appendChild(cell);
				}
				out.appendChild(row);
			}
		} else if (isW(c, "sdt")) {
			const content = wKids(c, "sdtContent")[0];
			if (content) renderBoxBlocks(doc, content, out, pc);
		} else if (isW(c, "customXml")) renderBoxBlocks(doc, c, out, pc);
	}
}

function renderTextBox(doc: DocxDocument, r: Element, txbx: Element, out: HTMLElement, pc: ParaCtx) {
	const a = doc.h("span", "docx-atomic docx-textbox");
	a.contentEditable = "false";
	a.dataset.aid = doc.reg(r);
	const { w, h } = sizeOf(r);
	if (w > 4) a.style.width = Math.round(w) + "px";
	if (h > 4) a.style.minHeight = Math.round(Math.min(h, 1200)) + "px";
	if (r.getElementsByTagNameNS(WP, "anchor").length) a.classList.add("docx-floating");
	renderBoxBlocks(doc, txbx, a, pc);
	out.appendChild(a);
}

// ---------------------------------------------------------------- charts and objects

function renderObject(doc: DocxDocument, r: Element, out: HTMLElement, pc: ParaCtx, kind: ObjKind, oleName?: string) {
	const a = doc.h("span", "docx-atomic docx-object");
	a.contentEditable = "false";
	a.dataset.aid = doc.reg(r);
	const { w, h } = sizeOf(r);
	const info = kind === "ole" ? { title: oleName ?? "", kind: "Embedded object" } : objectInfo(doc, r, pc.part, kind);
	const label = info.kind + (info.title ? ": " + info.title : "");
	const imgs = imagesIn(doc, r, pc.part);
	if (imgs.length) {
		const img = doc.h("img");
		img.src = imgs[0];
		img.draggable = false;
		img.alt = label;
		img.title = label;
		if (w > 4) { img.width = Math.round(w); img.height = Math.round(h); }
		a.appendChild(img);
	} else {
		a.classList.add("docx-object-placeholder");
		a.dataset.kind = kind ?? "shape";
		if (w > 4) a.style.width = Math.round(w) + "px";
		if (h > 4) a.style.height = Math.round(Math.min(h, 600)) + "px";
		const t = doc.h("span", "docx-object-label");
		t.textContent = label;
		a.appendChild(t);
	}
	out.appendChild(a);
}

function renderFallbackImage(doc: DocxDocument, r: Element, out: HTMLElement, url: string) {
	const a = doc.h("span", "docx-atomic");
	a.contentEditable = "false";
	a.dataset.aid = doc.reg(r);
	const { w, h } = sizeOf(r);
	const img = doc.h("img");
	img.src = url;
	img.draggable = false;
	if (w > 4) { img.width = Math.round(w); img.height = Math.round(h); }
	a.appendChild(img);
	out.appendChild(a);
}

extensions.push({
	name: "objects-shapes",
	async onLoad(doc) {
		await preload(doc, doc.xml, doc.mainPart);
		for (const [path, x] of doc.parts) { const part = doc.partRels.get(path); if (part) await preload(doc, x, part); }
	},
	renderRun(doc, r, out, pc) {
		let has = false;
		for (let c = r.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if ((c.namespaceURI === W && (c.localName === "drawing" || c.localName === "pict" || c.localName === "object")) || (c.namespaceURI === MC_NS && c.localName === "AlternateContent")) { has = true; break; }
		}
		if (!has) return false;
		const txbx = r.getElementsByTagNameNS(W, "txbxContent")[0];
		if (txbx) { renderTextBox(doc, r, txbx, out, pc); return true; }
		const g = graphicKind(r);
		if (g.kind === "chart" || g.kind === "smartart") { renderObject(doc, r, out, pc, g.kind); return true; }
		if (engineShowsImage(doc, r, pc.part)) return false;
		if (g.kind === "ole") { renderObject(doc, r, out, pc, "ole", g.name); return true; }
		const imgs = imagesIn(doc, r, pc.part);
		if (imgs.length) { renderFallbackImage(doc, r, out, imgs[0]); return true; }
		return false;
	},
});
