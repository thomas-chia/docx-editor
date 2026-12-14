/*
 * Rendering fidelity: line height against font metrics, paragraph borders and shading,
 * right to left paragraphs and runs, drop caps, vertical text in cells, font fallback
 * stacks, Word paragraph spacing (space after + space before, contextual spacing) and
 * custom tab stops with leaders.
 *
 * Everything here styles elements from the outside: the paragraph element's own style
 * and data attributes (not part of its innerHTML, so sig() is unchanged), run spans only
 * during render through the styleRun hook (before the signature is recorded, and
 * deterministically, so restyling a span gives the same result), and tab leaders as overlay
 * elements outside the body. Nothing is inserted into paragraph content.
 */
import { DocxDocument, RunProps, ParaProps, W, wKid, wKids, wAttr, num, tw2px, onOff } from "../../engine";
import { fontStack, lineFactor, CJK_RE } from "./fonts";
import { pPrChild } from "./sections";
import type { DecoSheet } from "./deco";

const BORDER_STYLE: Record<string, string> = {
	single: "solid", thick: "solid", double: "double", dotted: "dotted", dashed: "dashed", dashSmallGap: "dashed",
	dotDash: "dashed", dotDotDash: "dotted", triple: "double", thinThickSmallGap: "double", thickThinSmallGap: "double",
	thinThickMediumGap: "double", thickThinMediumGap: "double", thinThickLargeGap: "double", thickThinLargeGap: "double",
	wave: "solid", doubleWave: "double", outset: "outset", inset: "inset", threeDEmboss: "ridge", threeDEngrave: "groove",
};

interface Side { css: string; width: number; space: number }

export function borderSide(el: Element | null): Side | null {
	if (!el) return null;
	const v = wAttr(el, "val");
	if (!v || v === "none" || v === "nil") return null;
	const sz = (num(wAttr(el, "sz")) ?? 4) / 8; // eighths of a point
	let width = Math.max(0.5, sz) * 96 / 72;
	const style = BORDER_STYLE[v] ?? "solid";
	if (style === "double") width = Math.max(width, 3);
	const c = wAttr(el, "color");
	const color = c && c !== "auto" ? "#" + c : "#000";
	return { css: `${Math.round(width * 100) / 100}px ${style} ${color}`, width, space: (num(wAttr(el, "space")) ?? 0) * 96 / 72 };
}

export function shadingColor(shd: Element | null): string {
	if (!shd) return "";
	const fill = wAttr(shd, "fill");
	const val = wAttr(shd, "val");
	if (val && /^pct(\d+)$/.test(val)) {
		const pct = parseInt(val.slice(3), 10) / 100;
		const c = wAttr(shd, "color");
		const fg = c && c !== "auto" ? c : "000000";
		const bg = fill && fill !== "auto" ? fill : "FFFFFF";
		const mix = (i: number) => Math.round(parseInt(fg.substr(i, 2), 16) * pct + parseInt(bg.substr(i, 2), 16) * (1 - pct));
		return `rgb(${mix(0)}, ${mix(2)}, ${mix(4)})`;
	}
	if (val === "solid") { const c = wAttr(shd, "color"); return c && c !== "auto" ? "#" + c : "#000"; }
	return fill && fill !== "auto" ? "#" + fill : "";
}

export interface TabStop { pos: number; val: string; leader: string }

/** Effective custom tab stops (px from the text column start): style chain then direct, with clears. */
export function tabStops(doc: DocxDocument, p: Element | null, styleId: string | null): TabStop[] {
	const lists: Element[] = [];
	const dd = doc.ext.layoutPPrDefault as Element | null | undefined;
	const t0 = wKid(dd ?? null, "tabs"); if (t0) lists.push(t0);
	for (const s of doc.styles.chain(styleId)) { const t = wKid(wKid(s, "pPr"), "tabs"); if (t) lists.push(t); }
	const pPr = doc.displayPPr(p);
	const numId = wAttr(wKid(wKid(pPr, "numPr"), "numId"), "val");
	if (numId) { /* numbering level tabs are rare; ignored */ }
	const d = wKid(pPr, "tabs"); if (d) lists.push(d);
	const map = new Map<number, TabStop>();
	for (const l of lists) for (const t of wKids(l, "tab")) {
		const pos = num(wAttr(t, "pos")); if (pos === undefined) continue;
		const val = wAttr(t, "val") ?? "left";
		if (val === "clear") { map.delete(pos); continue; }
		map.set(pos, { pos: tw2px(pos), val: val === "start" ? "left" : val === "end" ? "right" : val, leader: wAttr(t, "leader") ?? "none" });
	}
	return [...map.values()].filter((t) => t.val !== "bar" && t.val !== "num").sort((a, b) => a.pos - b.pos);
}

const set = (s: CSSStyleDeclaration, k: string, v: string) => { if (v) s.setProperty(k, v); else s.removeProperty(k); };

export function styleParagraph(doc: DocxDocument, el: HTMLElement, p: Element | null, r: ReturnType<DocxDocument["resolvePara"]>) {
	const s = el.style;
	const ds = el.dataset;
	const styleId = r.styleId;
	const pa: ParaProps = r.para; // table style layers are already in (tables feature, paraLayer)
	// ---- line height against the paragraph font's metrics
	const text = p ? p.textContent ?? "" : el.textContent ?? "";
	let factor = lineFactor(r.run.font);
	if (r.run.eaFont && CJK_RE.test(text)) factor = Math.max(factor, lineFactor(r.run.eaFont));
	if (!pa.lineRule || pa.lineRule === "auto") {
		const mult = (pa.line ?? 240) / 240;
		s.lineHeight = String(Math.round(mult * factor * 1000) / 1000);
	} else if (pa.lineRule === "atLeast" && pa.line) {
		s.lineHeight = `max(${pa.line / 20}pt, ${Math.round(factor * 1000) / 1000}em)`;
	} // exact: the engine's absolute value is right
	if (pa.lineRule === "exact" && pa.line) ds.fxExact = "1"; else delete ds.fxExact;
	// ---- spacing data for the Word spacing pass (space after + space before, contextual spacing)
	ds.fxB = String(tw2px(pa.before ?? 0));
	ds.fxA = String(tw2px(pa.after ?? 0));
	const ctx = pPrChild(doc, p, "contextualSpacing", styleId);
	if (ctx && onOff(ctx)) ds.fxCtx = "1"; else delete ds.fxCtx;
	// ---- borders and shading
	const bdr = pPrChild(doc, p, "pBdr", styleId);
	const shd = shadingColor(pPrChild(doc, p, "shd", styleId));
	const sides = { top: borderSide(wKid(bdr, "top")), bottom: borderSide(wKid(bdr, "bottom")), left: borderSide(wKid(bdr, "left")), right: borderSide(wKid(bdr, "right")), between: borderSide(wKid(bdr, "between")) };
	const any = sides.top || sides.bottom || sides.left || sides.right || sides.between;
	if (any || shd) {
		ds.fxBdr = any ? [sides.top, sides.bottom, sides.left, sides.right, sides.between].map((x) => x?.css ?? "").join("|") : "shd";
		set(s, "--fx-bt", sides.top?.css ?? "");
		set(s, "--fx-bb", sides.bottom?.css ?? "");
		set(s, "--fx-bw", sides.between?.css ?? "");
		s.borderLeft = sides.left?.css ?? "";
		s.borderRight = sides.right?.css ?? "";
		const left = tw2px(pa.left ?? 0), right = tw2px(pa.right ?? 0);
		const sl = sides.left ? sides.left.space : 0, sr = sides.right ? sides.right.space : 0;
		s.marginLeft = left - sl - (sides.left?.width ?? 0) + "px";
		s.paddingLeft = sl + "px";
		s.marginRight = right - sr - (sides.right?.width ?? 0) + "px";
		s.paddingRight = sr + "px";
		set(s, "--fx-pt", sides.top ? sides.top.space + "px" : "");
		set(s, "--fx-pb", sides.bottom ? sides.bottom.space + "px" : "");
		s.backgroundColor = shd;
	} else if (ds.fxBdr !== undefined) {
		delete ds.fxBdr; delete ds.fxGt; delete ds.fxGb;
		for (const k of ["--fx-bt", "--fx-bb", "--fx-bw", "--fx-pt", "--fx-pb"]) s.removeProperty(k);
		s.borderLeft = ""; s.borderRight = ""; s.marginLeft = ""; s.marginRight = ""; s.backgroundColor = "";
	}
	// ---- right to left paragraphs
	const bidi = pPrChild(doc, p, "bidi", styleId);
	if (bidi && onOff(bidi)) {
		s.direction = "rtl";
		if (s.textAlign === "right") s.textAlign = "left"; // jc is logical in a bidi paragraph: right = end
		if (!any && !shd) { const pl = s.paddingLeft; s.paddingLeft = s.paddingRight; s.paddingRight = pl; }
	} else s.direction = "";
	// ---- drop caps (w:framePr w:dropCap)
	const fp = p ? wKid(doc.displayPPr(p), "framePr") : null;
	const dc = wAttr(fp, "dropCap");
	if (fp && (dc === "drop" || dc === "margin")) {
		ds.fxDropcap = dc;
		s.cssFloat = "left";
		s.lineHeight = "0.9";
		s.marginTop = "0px"; s.marginBottom = "0px";
		s.marginRight = tw2px(num(wAttr(fp, "hSpace")) ?? 0) + 2 + "px";
		s.paddingLeft = "0px";
	} else if (ds.fxDropcap) { delete ds.fxDropcap; s.cssFloat = ""; }
	// ---- custom tab stops
	const tabs = tabStops(doc, p, styleId);
	if (tabs.length) ds.fxTabs = tabs.map((t) => `${Math.round(t.pos * 100) / 100}:${t.val}:${t.leader}`).join(";");
	else delete ds.fxTabs;
}

export function styleRun(doc: DocxDocument, el: HTMLElement, props: RunProps) {
	if (props.font || props.eaFont) el.style.fontFamily = fontStack(props.font, props.eaFont);
	if (el.tagName === "SPAN") {
		if (props.rtl) { el.style.direction = "rtl"; el.style.unicodeBidi = "embed"; }
		else if (el.style.direction) { el.style.direction = ""; el.style.unicodeBidi = ""; }
	}
}

/** Vertical text and other cell level styling (td and the cell container are not paragraph content). */
// ------------------------------------------------------------ passes over the body (no innerHTML changes)

const pxv = (v: string | undefined) => (v ? parseFloat(v) || 0 : 0);

/**
 * Paragraph spacing: contextual spacing drops space before and after between paragraphs of
 * the same style (adjacent space after and before otherwise collapse to the larger value,
 * as in CSS), and borders group consecutive paragraphs with the same border settings.
 */
export function spacingPass(body: HTMLElement, deco: DecoSheet) {
	spacingIn(body, deco);
	body.querySelectorAll<HTMLElement>(".docx-cell").forEach((c) => spacingIn(c, deco));
	body.querySelectorAll<HTMLElement>(":scope > .docx-cols").forEach((c) => spacingIn(c, deco));
}

function spacingIn(container: HTMLElement, deco: DecoSheet) {
	let prev: HTMLElement | null = null;
	for (const el of Array.from(container.children) as HTMLElement[]) {
		if (el.tagName !== "P" || el.dataset.fxB === undefined) {
			if (el.tagName === "TABLE" || el.getClientRects().length) prev = null;
			continue;
		}
		const ds = el.dataset;
		if (ds.fxDropcap) { prev = null; continue; }
		if (prev) {
			const pd = prev.dataset;
			if (pd.style === ds.style) {
				if (ds.fxCtx) deco.set(el, { "margin-top": "0px !important" }, "", "ctx");
				if (pd.fxCtx) deco.set(prev, { "margin-bottom": "0px !important" }, "", "ctx");
			}
			// paragraphs with identical borders form one box: the spacing between them goes inside it
			if (ds.fxBdr && ds.fxBdr !== "shd" && pd.fxBdr === ds.fxBdr) {
				const after = pd.fxCtx && pd.style === ds.style ? 0 : pxv(pd.fxA);
				deco.set(prev, { "border-bottom": "none", "padding-bottom": after + "px", "margin-bottom": "0px !important" }, "", "bdrgroup");
				deco.set(el, { "border-top": el.style.getPropertyValue("--fx-bw") || "none", "padding-top": "0px", "margin-top": "0px !important" }, "", "bdrgroup");
			}
		}
		prev = el;
	}
}

// ------------------------------------------------------------ tab stops

function parseTabs(v: string | undefined): TabStop[] {
	if (!v) return [];
	return v.split(";").map((x) => { const [pos, val, leader] = x.split(":"); return { pos: parseFloat(pos), val, leader }; });
}

interface TabChar { node: Text; off: number }

/** Tab characters of the first line (up to the first line break) and the text segments between them. */
function tabLayout(p: HTMLElement): { tabs: TabChar[]; segs: Range[] } | null {
	const d = p.ownerDocument;
	const tw = d.createTreeWalker(p, 1 | 4);
	const tabs: TabChar[] = [];
	const segs: Range[] = [];
	let seg = d.createRange(); seg.setStart(p, 0);
	for (let n = tw.nextNode(); n; n = tw.nextNode()) {
		if (n.nodeType === 1) {
			const e = n as HTMLElement;
			if (e.tagName === "BR" && e.dataset.filler === undefined) break;
			continue;
		}
		const t = n as Text;
		if (t.parentElement?.closest("[data-aid],[data-mid]")) continue;
		for (let i = t.data.indexOf("\t"); i >= 0; i = t.data.indexOf("\t", i + 1)) {
			seg.setEnd(t, i); segs.push(seg);
			tabs.push({ node: t, off: i });
			seg = d.createRange(); seg.setStart(t, i + 1);
		}
	}
	if (!tabs.length) return null;
	seg.setEnd(p, p.childNodes.length);
	segs.push(seg);
	return { tabs, segs };
}

const width = (r: Range, z: number) => { let w = 0; for (const b of Array.from(r.getClientRects())) w += b.width; return w / z; };

/**
 * Word tab stops on top of CSS tab-size. CSS has one tab size per paragraph (stops at
 * multiples of it from the start of the line); Word has custom stops (left, right, center,
 * decimal) and default stops every defaultTabStop from the text column. For each paragraph
 * with tabs the pass simulates where Word puts every tab of the first line, then picks
 * the tab size whose CSS grid lands those tabs best, sets it on the paragraph element (not
 * its content), corrects once against the measured position, and returns leader ranges.
 */
export function tabPass(body: HTMLElement, z: number, columnLeft: number, defaultTab: number, deco: DecoSheet): { range: Range; leader: string }[] {
	const leaders: { range: Range; leader: string }[] = [];
	type Work = { p: HTMLElement; tabs: TabChar[]; segW: number[]; decW: number[]; stops: TabStop[]; ls: number; lineW: number; T: number; ends: number[]; chosen: (TabStop | null)[] };
	const work: Work[] = [];
	const ps = Array.from(body.querySelectorAll<HTMLElement>("p")).filter((p) => (p.textContent ?? "").includes("\t") && !p.closest(".docx-hf"));

	// read pass
	for (const p of ps) {
		const tl = tabLayout(p);
		if (!tl) continue;
		const cs = getComputedStyle(p);
		const pr = p.getBoundingClientRect();
		const contentLeft = pr.left / z + (parseFloat(cs.borderLeftWidth) || 0) + (parseFloat(cs.paddingLeft) || 0);
		const lineW = pr.width / z - (parseFloat(cs.borderLeftWidth) || 0) - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.borderRightWidth) || 0) - (parseFloat(cs.paddingRight) || 0);
		const indent = parseFloat(cs.textIndent) || 0;
		const segW = tl.segs.map((r) => width(r, z));
		const decW = tl.segs.map((r) => { const t = r.toString(); const k = t.search(/[.,]/); if (k < 0) return width(r, z); const r2 = r.cloneRange(); try { r2.setEnd(r.startContainer, r.startOffset); const tw = p.ownerDocument.createTreeWalker(r.commonAncestorContainer, 4); void tw; } catch { /* ignore */ } return width(r, z) * (k / Math.max(1, t.length)); });
		const ls = contentLeft - columnLeft + indent; // line start, in column coordinates
		const numW = p.dataset.num ? 0 : 0;
		work.push({ p, tabs: tl.tabs, segW: segW.map((w, i) => (i === 0 ? w + numW : w)), decW, stops: parseTabs(p.dataset.fxTabs), ls, lineW: lineW + Math.max(0, -indent), T: 0, ends: [], chosen: [] });
	}
	const wordEnds = (w: Work): { ends: number[]; chosen: (TabStop | null)[] } => {
		let x = w.ls + w.segW[0];
		const ends: number[] = [], chosen: (TabStop | null)[] = [];
		for (let k = 0; k < w.tabs.length; k++) {
			const stop = w.stops.find((s) => s.pos > x + 0.5) ?? null;
			const next = w.segW[k + 1] ?? 0;
			let end: number;
			if (stop) {
				end = stop.val === "right" ? stop.pos - next : stop.val === "center" ? stop.pos - next / 2 : stop.val === "decimal" ? stop.pos - (w.decW[k + 1] ?? next) : stop.pos;
				if (end < x) end = x;
			} else end = (Math.floor(x / defaultTab + 1e-6) + 1) * defaultTab;
			ends.push(end); chosen.push(stop);
			x = end + next;
		}
		return { ends, chosen };
	};
	const cssEnds = (w: Work, T: number, ls: number) => {
		let x = ls + w.segW[0];
		const out: number[] = [];
		for (let k = 0; k < w.tabs.length; k++) { const end = ls + (Math.floor((x - ls) / T + 1e-6) + 1) * T; out.push(end); x = end + (w.segW[k + 1] ?? 0); }
		return out;
	};
	const choose = (w: Work, ls: number) => {
		const { ends, chosen } = wordEnds(w);
		w.ends = ends; w.chosen = chosen;
		const cands = new Set<number>([defaultTab]);
		for (const e of ends) for (let n = 1; n <= 8; n++) { const T = (e - ls) / n; if (T > 2) cands.add(T); }
		let best = defaultTab, bestErr = Infinity;
		for (const T of cands) {
			const ce = cssEnds(w, T, ls);
			let err = 0;
			ce.forEach((e, k) => { err += Math.abs(e - ends[k]); });
			const limit = Math.max(w.ls + w.lineW, ...w.stops.map((x) => x.pos));
			const over = ce.length ? ce[ce.length - 1] + (w.segW[w.segW.length - 1] ?? 0) - limit : 0;
			if (over > 0.5) err += 1000 + over;
			if (err < bestErr - 0.01) { bestErr = err; best = T; }
		}
		return Math.max(1, best - 0.01);
	};
	for (const w of work) {
		w.T = choose(w, w.ls);
		deco.set(w.p, { "tab-size": Math.round(w.T * 1000) / 1000 + "px" }, "", "tabs");
		// a stop beyond the right margin: Word lets the text run into the margin, so widen the box
		const far = Math.max(0, ...w.stops.map((x) => x.pos)) - (w.ls + w.lineW);
		if (far > 0.5 && w.ends.length) deco.set(w.p, { "margin-right": `${(parseFloat(getComputedStyle(w.p).marginRight) || 0) - Math.ceil(far) - 1}px !important` });
	}
	// correction: measure where the first tab really ends and refit with the true line start
	const fixes: Work[] = [];
	for (const w of work) {
		const t = w.tabs[0];
		const r = w.p.ownerDocument.createRange(); r.setStart(t.node, t.off); r.setEnd(t.node, t.off + 1);
		const b = r.getClientRects()[0]; if (!b) continue;
		const actual = b.right / z - columnLeft;
		const predicted = cssEnds(w, w.T, w.ls)[0];
		const d = actual - predicted;
		if (Math.abs(d) > 0.75 && Math.abs(d) < 200) {
			const T2 = choose(w, w.ls + d);
			if (Math.abs(T2 - w.T) > 0.01) { w.T = T2; fixes.push(w); }
		}
	}
	for (const w of fixes) deco.set(w.p, { "tab-size": Math.round(w.T * 1000) / 1000 + "px" });
	for (const w of work) {
		w.tabs.forEach((t, k) => {
			const stop = w.chosen[k];
			if (!stop || !stop.leader || stop.leader === "none") return;
			const r = w.p.ownerDocument.createRange(); r.setStart(t.node, t.off); r.setEnd(t.node, t.off + 1);
			leaders.push({ range: r, leader: stop.leader });
		});
	}
	return leaders;
}

export function readDefaults(doc: DocxDocument) {
	return (async () => {
		const st = await doc.parseXml(doc.mainPart.dir + "/styles.xml");
		doc.ext.layoutPPrDefault = wKid(wKid(wKid(st?.documentElement ?? null, "docDefaults"), "pPrDefault"), "pPr");
		const settings = await doc.parseXml(doc.mainPart.dir + "/settings.xml");
		const root = settings?.documentElement ?? null;
		doc.ext.layoutDefaultTab = tw2px(num(wAttr(wKid(root, "defaultTabStop"), "val")) ?? 720);
		const eo = wKid(root, "evenAndOddHeaders");
		doc.ext.layoutEvenOdd = !!eo && onOff(eo);
	})();
}

export { W };
