/*
 * Two run overrides used by clear formatting and the format painter. Both rewrite the
 * cloned rPr wholesale, so they are placed FIRST in runOverrides: the ordinary overrides
 * (bold, italic, ...) then apply on top of the rewritten properties.
 *
 *  data-fpaint="<rid>"  the run takes the rPr of run <rid> (format painter template).
 *                       "" means an empty rPr. The target keeps its own rPrChange.
 *  data-fclr="1"        direct formatting is removed (clear formatting). Kept: rStyle when
 *                       it is a semantic character style (hyperlink, footnote / endnote /
 *                       comment reference, page or line number, placeholder text), the
 *                       rFonts hint, lang, noProof, rtl, cs, oMath, specVanish and
 *                       rPrChange. Pure formatting styles (Strong, Emphasis, "... Char")
 *                       are removed, so the text falls back to the paragraph style.
 *
 * Values are absolute (a run id or "1"), so saving twice gives the same XML.
 */
import { DocxDocument, RunProps, RunCssCtx, runOverrides, wKid, wKids, wAttr, W, isW } from "../../engine";
import { resetBase } from "./common";

const KEEP = new Set(["lang", "noProof", "rtl", "cs", "oMath", "specVanish", "rPrChange", "webHidden"]);
const SEMANTIC_STYLE = /hyperlink|footnote|endnote|comment|annotation|page ?number|line ?number|placeholder|reference/i;

export function isSemanticCharStyle(doc: DocxDocument, styleId: string | null): boolean {
	if (!styleId) return false;
	const s = doc.styles.map.get(styleId);
	const name = wAttr(wKid(s ?? null, "name"), "val") ?? styleId;
	return SEMANTIC_STYLE.test(name) || SEMANTIC_STYLE.test(styleId);
}

/** The run node whose rPr is the starting point for a span (painter template or its own run). */
function templateRun(doc: DocxDocument, span: HTMLElement): Element | null {
	const id = span.dataset.fpaint !== undefined ? span.dataset.fpaint : span.dataset.rid;
	const n = id ? doc.nodes.get(id) : undefined;
	return n && isW(n, "r") ? n : null;
}

export function stripDirect(doc: DocxDocument, rPr: Element): void {
	for (const c of wKids(rPr)) {
		const ln = c.localName;
		if (KEEP.has(ln)) continue;
		if (ln === "rStyle" && isSemanticCharStyle(doc, wAttr(c, "val"))) continue;
		if (ln === "rFonts") {
			const hint = wAttr(c, "hint");
			if (hint) {
				for (const a of Array.from(c.attributes)) if (a.localName !== "hint") c.removeAttributeNode(a);
				continue;
			}
		}
		rPr.removeChild(c);
	}
}

export const clearOverride = {
	key: "fclr",
	css(eff: RunProps, _v: string, ctx?: RunCssCtx) {
		if (!ctx) return;
		const r = templateRun(ctx.doc, ctx.span);
		const rs = wAttr(wKid(r ? wKid(r, "rPr") : null, "rStyle"), "val");
		const base: RunProps = { ...ctx.para };
		if (rs && isSemanticCharStyle(ctx.doc, rs)) Object.assign(base, ctx.doc.styles.runPropsOfStyle(rs));
		resetBase(eff, ctx, base);
	},
	xml(doc: DocxDocument, rPr: Element) { stripDirect(doc, rPr); },
};

export const paintOverride = {
	key: "fpaint",
	css(eff: RunProps, v: string, ctx?: RunCssCtx) {
		if (!ctx) return;
		const n = v ? ctx.doc.nodes.get(v) ?? null : null;
		resetBase(eff, ctx, ctx.doc.runProps(n && isW(n, "r") ? n : null, ctx.para));
	},
	xml(doc: DocxDocument, rPr: Element, v: string) {
		const n = v ? doc.nodes.get(v) : undefined;
		const tpl = n && isW(n, "r") ? wKid(n, "rPr") : null;
		const change = wKid(rPr, "rPrChange");
		while (rPr.firstChild) rPr.removeChild(rPr.firstChild);
		if (tpl) for (const c of wKids(tpl)) if (c.localName !== "rPrChange") rPr.appendChild(c.cloneNode(true));
		if (change) rPr.appendChild(change);
	},
};

if (!runOverrides.some((o) => o.key === "fpaint")) runOverrides.unshift(paintOverride, clearOverride);

export { W };
