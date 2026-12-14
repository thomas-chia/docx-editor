/*
 * Paragraph style definitions: modify a style (font, size, bold, italic, color, alignment,
 * spacing, line spacing) and create a style from the selection. styles.xml is edited out
 * of band: an undo snapshotter keeps clones of every touched w:style, and the part is
 * written in beforeZip once any style was touched.
 */
import { DocxDocument, ParaProps, RunProps, W, XML_DECL, RPR_ORDER, PPR_ORDER, readPPr, readRPr, setOrdered, extensions, wKid, wKids, wAttr } from "../../engine";
import type { DocxEditor } from "../../editor";
import { STYLE_ORDER, mergeAttrs, ensureKid, editableParas, refreshUi } from "./common";
import { isCjkFont } from "./runs";
import { partPath } from "./lists";

interface StyleState { xml: XMLDocument | null; path: string; originals: Map<string, Element | null> }

export function styleState(doc: DocxDocument): StyleState {
	return doc.ext.fmtStyles as StyleState;
}

extensions.push({
	name: "formatting-styles",
	async onLoad(doc) {
		const path = partPath(doc, "styles.xml");
		const first = doc.styles.map.values().next().value as Element | undefined;
		let xml: XMLDocument | null = first ? first.ownerDocument : null;
		if (!xml && doc.zip.file(path)) xml = await doc.parseXml(path);
		doc.ext.fmtStyles = { xml, path, originals: new Map() } as StyleState;
	},
	async beforeZip(doc) {
		const st = styleState(doc);
		if (!st?.xml || !st.originals.size) return;
		// another feature may have added definitions to the part (objects: footnote and link styles,
		// earlier in this save or in an earlier one): keep them rather than overwrite the part
		let out: XMLDocument = st.xml;
		const cur = doc.zip.file(st.path) ? await doc.parseXml(st.path) : null;
		if (cur) {
			const have = new Set(wKids(st.xml.documentElement, "style").map((e) => wAttr(e, "styleId")));
			const extra = wKids(cur.documentElement, "style").filter((e) => { const id = wAttr(e, "styleId"); return !!id && !have.has(id) && !st.originals.has(id); });
			if (extra.length) {
				out = st.xml.cloneNode(true) as XMLDocument;
				for (const e of extra) out.documentElement.appendChild(out.importNode(e, true));
			}
		}
		const text = new XMLSerializer().serializeToString(out).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
		doc.zip.file(st.path, XML_DECL + text, { createFolders: false });
	},
});

/** Undo support: clones of every touched style (null = absent). */
export function styleSnapshotter(ed: DocxEditor) {
	return {
		take(): unknown {
			const st = styleState(ed.doc);
			const m = new Map<string, Element | null>();
			for (const id of st.originals.keys()) { const el = ed.doc.styles.map.get(id); m.set(id, el ? (el.cloneNode(true) as Element) : null); }
			return m;
		},
		restore(state: unknown): void {
			const st = styleState(ed.doc);
			const m = state as Map<string, Element | null>;
			let changed = false;
			for (const [id, orig] of st.originals) {
				const want = m.has(id) ? m.get(id)! : orig;
				putStyle(ed.doc, id, want);
				changed = true;
			}
			if (changed) { ed.fillStyles(); ed.doc.ext.fmtFonts = undefined; }
		},
	};
}

function putStyle(doc: DocxDocument, id: string, el: Element | null): void {
	const st = styleState(doc);
	const cur = doc.styles.map.get(id);
	if (!el) {
		if (cur) { cur.parentNode?.removeChild(cur); doc.styles.map.delete(id); }
		return;
	}
	const fresh = el.cloneNode(true) as Element;
	if (cur) cur.parentNode!.replaceChild(fresh, cur);
	else st.xml!.documentElement.appendChild(fresh);
	doc.styles.map.set(id, fresh);
}

function touch(doc: DocxDocument, id: string): void {
	const st = styleState(doc);
	if (st.originals.has(id)) return;
	const el = doc.styles.map.get(id);
	st.originals.set(id, el ? (el.cloneNode(true) as Element) : null);
}

/** Style ids whose basedOn chain includes id (id included). */
export function dependents(doc: DocxDocument, id: string): Set<string> {
	const out = new Set<string>();
	for (const sid of doc.styles.map.keys()) if (doc.styles.chain(sid).some((s) => wAttr(s, "styleId") === id)) out.add(sid);
	out.add(id);
	return out;
}

/** Re-renders every paragraph whose style is in `ids`; paragraphs that were unedited stay unedited. */
export function rerenderStyles(ed: DocxEditor, ids: Set<string>, all = false): void {
	const doc = ed.doc;
	ed.body.querySelectorAll<HTMLElement>("p").forEach((p) => {
		if (p.closest("[data-aid]")) return;
		const s = doc.currentStyle(p);
		if (!all && !(s && ids.has(s))) return;
		const pid = p.dataset.pid;
		const clean = !!pid && doc.sigs.get(pid) === doc.sig(p);
		doc.refreshParagraph(p);
		if (clean) doc.sigs.set(pid!, doc.sig(p));
	});
	doc.renumber(ed.body);
}

export interface StyleProps {
	font?: string; eaFont?: string; sz?: number; b?: boolean; i?: boolean; color?: string; // color "auto" or RRGGBB
	jc?: string; before?: number; after?: number; line?: string; // line "auto:276" / "exact:240"
}

/** Resolved properties of a paragraph style (docDefaults + basedOn chain). */
export function styleProps(doc: DocxDocument, id: string): { run: RunProps; para: ParaProps } {
	const run: RunProps = { ...doc.styles.docRun };
	const para: ParaProps = { ...doc.styles.docPara };
	for (const s of doc.styles.chain(id)) {
		Object.assign(para, readPPr(wKid(s, "pPr")));
		Object.assign(run, readRPr(wKid(s, "rPr"), doc.styles.theme));
	}
	return { run, para };
}

function writeProps(doc: DocxDocument, el: Element, c: StyleProps): void {
	const x = el.ownerDocument;
	const rk = (n: string) => ensureKid(x, el, n, STYLE_ORDER);
	if (c.font !== undefined) mergeAttrs(x, rk("rPr"), "rFonts", RPR_ORDER, { ascii: c.font, hAnsi: c.font, cs: c.font, asciiTheme: null, hAnsiTheme: null, cstheme: null });
	if (c.eaFont !== undefined) mergeAttrs(x, rk("rPr"), "rFonts", RPR_ORDER, { eastAsia: c.eaFont, eastAsiaTheme: null });
	if (c.sz !== undefined) {
		const hp = String(Math.max(2, Math.round(c.sz * 2)));
		setOrdered(x, rk("rPr"), "sz", RPR_ORDER, { val: hp });
		setOrdered(x, rk("rPr"), "szCs", RPR_ORDER, { val: hp });
	}
	for (const [k, ks] of [["b", "bCs"], ["i", "iCs"]] as const) {
		const v = c[k];
		if (v === undefined) continue;
		setOrdered(x, rk("rPr"), k, RPR_ORDER, v ? {} : { val: "0" });
		setOrdered(x, rk("rPr"), ks, RPR_ORDER, v ? {} : { val: "0" });
	}
	if (c.color !== undefined) setOrdered(x, rk("rPr"), "color", RPR_ORDER, { val: c.color });
	if (c.jc !== undefined) setOrdered(x, rk("pPr"), "jc", PPR_ORDER, { val: c.jc });
	if (c.before !== undefined) mergeAttrs(x, rk("pPr"), "spacing", PPR_ORDER, { before: String(Math.round(c.before)), beforeLines: null, beforeAutospacing: null });
	if (c.after !== undefined) mergeAttrs(x, rk("pPr"), "spacing", PPR_ORDER, { after: String(Math.round(c.after)), afterLines: null, afterAutospacing: null });
	if (c.line !== undefined) { const [rule, n] = c.line.split(":"); mergeAttrs(x, rk("pPr"), "spacing", PPR_ORDER, { line: n, lineRule: rule }); }
}

/** Applies changes to style `id` and re-renders every paragraph that uses it or a style based on it. */
export function modifyStyle(ed: DocxEditor, id: string, changes: StyleProps): boolean {
	const doc = ed.doc;
	const st = styleState(doc);
	const el = doc.styles.map.get(id);
	if (!st?.xml || !el || !Object.keys(changes).length) return false;
	ed.record("style", true);
	touch(doc, id);
	writeProps(doc, el, changes);
	doc.ext.fmtFonts = undefined;
	const deps = dependents(doc, id);
	rerenderStyles(ed, deps, id === doc.styles.defaultPara);
	ed.changed();
	refreshUi(ed);
	return true;
}

export function uniqueStyleId(doc: DocxDocument, name: string): string {
	const base = name.replace(/[^A-Za-z0-9]/g, "") || "Style";
	let id = base, k = 1;
	while (doc.styles.map.has(id)) id = base + ++k;
	return id;
}

/** Creates a paragraph style from the caret's formatting and applies it to the selected paragraphs. */
export function newStyleFromSelection(ed: DocxEditor, name: string, props: StyleProps): string | null {
	const doc = ed.doc;
	const st = styleState(doc);
	name = name.trim();
	if (!st?.xml || !name) return null;
	if ([...doc.styles.map.values()].some((s) => wAttr(wKid(s, "name"), "val")?.toLowerCase() === name.toLowerCase())) return null;
	const paras = editableParas(ed, ed.currentRange());
	const base = paras[0] ? doc.currentStyle(paras[0]) : doc.styles.defaultPara;
	const id = uniqueStyleId(doc, name);
	ed.record("style", true);
	touch(doc, id); // records "absent" for undo
	const x = st.xml;
	const mk = (n: string, val?: string) => { const e = x.createElementNS(W, "w:" + n); if (val !== undefined) e.setAttributeNS(W, "w:val", val); return e; };
	const el = x.createElementNS(W, "w:style");
	el.setAttributeNS(W, "w:type", "paragraph");
	el.setAttributeNS(W, "w:customStyle", "1");
	el.setAttributeNS(W, "w:styleId", id);
	el.appendChild(mk("name", name));
	if (base) el.appendChild(mk("basedOn", base));
	el.appendChild(mk("next", id));
	el.appendChild(mk("qFormat"));
	// only what differs from the base style
	const b = styleProps(doc, base ?? "");
	const diff: StyleProps = {};
	if (props.font && props.font !== b.run.font) diff.font = props.font;
	if (props.eaFont && props.eaFont !== b.run.eaFont) diff.eaFont = props.eaFont;
	if (props.sz && props.sz !== b.run.sz) diff.sz = props.sz;
	if (props.b !== undefined && props.b !== !!b.run.b) diff.b = props.b;
	if (props.i !== undefined && props.i !== !!b.run.i) diff.i = props.i;
	if (props.color && ("#" + props.color).toLowerCase() !== (b.run.color ?? "").toLowerCase() && props.color !== "auto") diff.color = props.color;
	if (props.jc && props.jc !== (b.para.jc ?? "left")) diff.jc = props.jc;
	if (props.before !== undefined && props.before !== (b.para.before ?? 0)) diff.before = props.before;
	if (props.after !== undefined && props.after !== (b.para.after ?? 0)) diff.after = props.after;
	if (props.line && props.line !== `${b.para.lineRule ?? "auto"}:${b.para.line ?? 240}`) diff.line = props.line;
	writeProps(doc, el, diff);
	const last = wKids(x.documentElement, "style").pop();
	x.documentElement.insertBefore(el, last ? last.nextSibling : null);
	doc.styles.map.set(id, el);
	for (const p of paras) { p.dataset.fstyle = id; doc.refreshParagraph(p); }
	ed.fillStyles();
	doc.renumber(ed.body);
	ed.changed();
	ed.updateToolbarState();
	refreshUi(ed);
	return id;
}

export { isCjkFont };
