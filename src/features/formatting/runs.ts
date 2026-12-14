/*
 * Character formatting as run overrides: font (Latin / East Asian), size, color,
 * highlight, superscript / subscript, small caps, all caps. Selection based like
 * toggleFormat; a collapsed caret inside a word formats the word, elsewhere the
 * formatting is held as "pending" and applied to the next typed text.
 */
import { DocxDocument, RunProps, HIGHLIGHT, RPR_ORDER, setOrdered, runOverrides, wKid, wAttr, W } from "../../engine";
import type { DocxEditor } from "../../editor";
import { mergeAttrs, onOffXml, runSpansIn, wordRange, effOfSpan, effAt, focusHost, hoist, paraOf, refreshUi } from "./common";

/** Puts the w: children of a run's rPr in schema order (some generators write them out of order). */
function fixOrder(rPr: Element): void {
	const kids = Array.from(rPr.childNodes).filter((c) => c.nodeType === 1) as Element[];
	const rank = (c: Element) => { const i = c.namespaceURI === W ? RPR_ORDER.indexOf(c.localName) : -1; return i < 0 ? 1000 : i; };
	const ranks = kids.map(rank);
	if (ranks.every((r, i) => i === 0 || r >= ranks[i - 1])) return;
	const sorted = kids.map((c, i) => [c, ranks[i], i] as const).sort((x, y) => x[1] - y[1] || x[2] - y[2]);
	for (const [c] of sorted) rPr.appendChild(c);
}

runOverrides.push(
	{
		key: "ffont",
		css: (e, v) => { e.font = v; },
		xml: (doc, rPr, v) => { mergeAttrs(doc.xml, rPr, "rFonts", RPR_ORDER, { ascii: v, hAnsi: v, cs: v, asciiTheme: null, hAnsiTheme: null, cstheme: null }); },
	},
	{
		key: "ffontea",
		css: (e, v) => { e.eaFont = v; },
		xml: (doc, rPr, v) => { mergeAttrs(doc.xml, rPr, "rFonts", RPR_ORDER, { eastAsia: v, eastAsiaTheme: null }); },
	},
	{
		key: "fsz",
		css: (e, v) => { const n = parseFloat(v); if (n > 0) e.sz = n; },
		xml: (doc, rPr, v) => {
			const hp = String(Math.max(2, Math.round(parseFloat(v) * 2)));
			setOrdered(doc.xml, rPr, "sz", RPR_ORDER, { val: hp });
			setOrdered(doc.xml, rPr, "szCs", RPR_ORDER, { val: hp });
		},
	},
	{
		key: "fcolor",
		css: (e, v) => { e.color = v === "auto" ? "#000000" : "#" + v; },
		xml: (doc, rPr, v) => setOrdered(doc.xml, rPr, "color", RPR_ORDER, { val: v }),
	},
	{
		key: "fhl",
		css: (e, v) => { e.highlight = v === "none" ? "" : HIGHLIGHT[v] ?? ""; },
		xml: (doc, rPr, v) => setOrdered(doc.xml, rPr, "highlight", RPR_ORDER, { val: v }),
	},
	{
		key: "fva",
		css: (e, v) => { e.vert = v === "superscript" ? "super" : v === "subscript" ? "sub" : undefined; },
		xml: (doc, rPr, v) => setOrdered(doc.xml, rPr, "vertAlign", RPR_ORDER, { val: v }),
	},
	{ key: "fsc", css: (e, v) => { e.smallCaps = v === "1"; }, xml: onOffXml("smallCaps") },
	{ key: "fcaps", css: (e, v) => { e.caps = v === "1"; }, xml: onOffXml("caps") },
);
for (const o of runOverrides) {
	if (!["ffont", "ffontea", "fsz", "fcolor", "fhl", "fva", "fsc", "fcaps"].includes(o.key)) continue;
	const x = o.xml;
	o.xml = (doc, rPr, v) => { x(doc, rPr, v); fixOrder(rPr); };
}

// ---------------------------------------------------------------- fonts

export const COMMON_FONTS: [string, string][] = [
	["Calibri", "Calibri"], ["Aptos", "Aptos"], ["Arial", "Arial"], ["Helvetica", "Helvetica"], ["Times New Roman", "Times New Roman"],
	["Cambria", "Cambria"], ["Georgia", "Georgia"], ["PingFang SC", "PingFang SC"], ["SimSun", "SimSun 宋体"],
	["Microsoft YaHei", "Microsoft YaHei 微软雅黑"], ["SimHei", "SimHei 黑体"], ["KaiTi", "KaiTi 楷体"], ["FangSong", "FangSong 仿宋"], ["DengXian", "DengXian 等线"],
];
const CJK_RE = /(pingfang|simsun|nsimsun|yahei|simhei|kaiti|fangsong|dengxian|hiragino|heiti|songti|kaiti|stsong|stheiti|stkaiti|stfangsong|stxihei|lisu|youyuan|mingliu|pmingliu|jhenghei|noto (sans|serif) cjk|source han|ms ?gothic|ms ?mincho|yu ?gothic|yu ?mincho|meiryo|malgun|batang|gulim|dotum|\bsc$|\btc$)/i;

export function isCjkFont(doc: DocxDocument, name: string): boolean {
	if (/[^\x00-\x7f]/.test(name)) return true;
	if (CJK_RE.test(name)) return true;
	const t = doc.styles.theme;
	if (name === t.majorEa || name === t.minorEa) return true;
	const f = fontInfo(doc);
	return f.eaOnly.has(name);
}

interface FontInfo { used: string[]; theme: string[]; eaOnly: Set<string> }
export function fontInfo(doc: DocxDocument): FontInfo {
	const cached = doc.ext.fmtFonts as FontInfo | undefined;
	if (cached) return cached;
	const latin = new Set<string>(), ea = new Set<string>();
	const scan = (els: Iterable<Element>) => {
		for (const f of els) {
			for (const a of ["ascii", "hAnsi"]) { const v = wAttr(f, a); if (v) latin.add(v); }
			const e = wAttr(f, "eastAsia"); if (e) ea.add(e);
		}
	};
	scan(Array.from(doc.xml.getElementsByTagNameNS(W, "rFonts")));
	for (const s of doc.styles.map.values()) scan(Array.from(s.getElementsByTagNameNS(W, "rFonts")));
	const first = doc.styles.map.values().next().value as Element | undefined;
	const dd = first ? wKid(first.ownerDocument.documentElement, "docDefaults") : null;
	if (dd) scan(Array.from(dd.getElementsByTagNameNS(W, "rFonts")));
	const t = doc.styles.theme;
	const theme = [t.minorLatin, t.majorLatin, t.minorEa, t.majorEa].filter((x): x is string => !!x);
	const info: FontInfo = {
		used: [...new Set([...latin, ...ea])].sort((a, b) => a.localeCompare(b)),
		theme: [...new Set(theme)],
		eaOnly: new Set([...ea].filter((x) => !latin.has(x))),
	};
	doc.ext.fmtFonts = info;
	return info;
}

// ---------------------------------------------------------------- sizes

export const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
export function growSize(sz: number, dir: 1 | -1): number {
	if (dir > 0) { const n = SIZES.find((s) => s > sz + 0.01); return n ?? Math.min(1638, Math.ceil((sz + 10) / 10) * 10); }
	const prev = [...SIZES].reverse().find((s) => s < sz - 0.01);
	if (sz > 72) return Math.max(72, Math.floor((sz - 10) / 10) * 10);
	return prev ?? Math.max(1, sz - 1);
}

// ---------------------------------------------------------------- applying

type Decide = (effs: RunProps[]) => (eff: RunProps) => Record<string, string>;

interface Pending { node: Node; offset: number; ov: Record<string, string> }
export function getPending(ed: DocxEditor): Pending | null {
	const p = ed.doc.ext.fmtPending as Pending | null | undefined;
	if (!p) return null;
	const r = ed.currentRange();
	if (!r || !r.collapsed || r.startContainer !== p.node || r.startOffset !== p.offset) { ed.doc.ext.fmtPending = null; return null; }
	return p;
}

/** Effective run props at the caret, including pending formatting. */
export function caretProps(ed: DocxEditor): RunProps {
	const r = ed.currentRange();
	const eff = effAt(ed.doc, r);
	const p = getPending(ed);
	if (p) for (const o of runOverrides) { const v = p.ov[o.key]; if (v !== undefined) o.css(eff, v); }
	return eff;
}

/**
 * Applies run overrides to the selection. `decide` sees every selected span's effective
 * properties and returns a function giving the overrides for each span.
 */
export function applyRun(ed: DocxEditor, decide: Decide): boolean {
	if (!ed.editing) return false;
	const doc = ed.doc;
	const range = ed.currentRange();
	if (!range || !ed.body.contains(range.commonAncestorContainer)) return false;
	let target = range;
	let caretOffset = -1;
	if (range.collapsed) {
		const wr = wordRange(range);
		if (!wr) {
			// nothing selected and not inside a word: hold the formatting for the next typed text
			const eff = caretProps(ed);
			const ov = decide([eff])(eff);
			const prev = getPending(ed);
			doc.ext.fmtPending = { node: range.startContainer, offset: range.startOffset, ov: { ...(prev?.ov ?? {}), ...ov } } as Pending;
			refreshUi(ed);
			return true;
		}
		caretOffset = range.startOffset - wr.startOffset;
		target = wr;
	}
	ed.record("format", true);
	const res = runSpansIn(doc, ed.body, target);
	if (!res) return false;
	const effs = res.spans.map((s) => effOfSpan(doc, s));
	const fn = decide(effs);
	res.spans.forEach((s, i) => {
		const ov = fn(effs[i]);
		for (const [k, v] of Object.entries(ov)) s.dataset[k] = v;
		doc.restyleSpan(s);
	});
	const out = doc.hdoc.createRange();
	if (caretOffset >= 0) { out.setStart(res.texts[0], Math.min(caretOffset, res.texts[0].length)); out.collapse(true); }
	else { out.setStart(res.texts[0], 0); out.setEnd(res.texts[res.texts.length - 1], res.texts[res.texts.length - 1].length); }
	focusHost(ed, out.startContainer);
	ed.select(out);
	ed.lastRange = out.cloneRange();
	ed.changed();
	ed.updateToolbarState();
	refreshUi(ed);
	return true;
}

/** Sets one override to the same value everywhere. */
export const setRun = (ed: DocxEditor, key: string, value: string) => applyRun(ed, () => () => ({ [key]: value }));

export function setFont(ed: DocxEditor, name: string): boolean {
	return setRun(ed, isCjkFont(ed.doc, name) ? "ffontea" : "ffont", name);
}

export function setSize(ed: DocxEditor, pt: number): boolean {
	if (!(pt > 0) || pt > 1638) return false;
	return setRun(ed, "fsz", String(Math.round(pt * 2) / 2));
}

export function stepSize(ed: DocxEditor, dir: 1 | -1): boolean {
	return applyRun(ed, () => (eff) => ({ fsz: String(growSize(eff.sz ?? 10, dir)) }));
}

export function toggleVert(ed: DocxEditor, which: "super" | "sub"): boolean {
	return applyRun(ed, (effs) => {
		const allOn = effs.every((e) => e.vert === which);
		return () => ({ fva: allOn ? "baseline" : which === "super" ? "superscript" : "subscript" });
	});
}

export function toggleFlag(ed: DocxEditor, key: "fsc" | "fcaps"): boolean {
	const prop = key === "fsc" ? "smallCaps" : "caps";
	return applyRun(ed, (effs) => {
		const allOn = effs.every((e) => !!e[prop]);
		return () => ({ [key]: allOn ? "0" : "1" });
	});
}

/** beforeinput handler: typed text at a pending caret goes into a new run with the pending overrides. */
export function pendingInput(ed: DocxEditor, e: InputEvent): boolean {
	if (e.inputType !== "insertText" || !e.data) return false;
	const pend = getPending(ed);
	if (!pend) return false;
	const doc = ed.doc;
	const r = ed.currentRange()!;
	e.preventDefault();
	ed.record("type");
	const node = r.startContainer;
	const el = node.nodeType === 1 ? (node as HTMLElement) : node.parentElement;
	const anchor = el?.closest<HTMLElement>("span[data-rid]") ?? null;
	let span: HTMLElement;
	if (anchor) {
		span = anchor.cloneNode(false) as HTMLElement;
		span.removeAttribute("style");
	} else {
		span = doc.hdoc.createElement("span");
		const p = paraOf(node);
		let prev: HTMLElement | null = null;
		const probe = node.nodeType === 1 ? (node as Element).childNodes[r.startOffset] ?? node : node;
		p?.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { if (s.compareDocumentPosition(probe) & 4) prev = s; });
		const src = prev as HTMLElement | null;
		span.dataset.rid = src?.dataset.rid ?? "";
		if (src) for (const k of Object.keys(src.dataset)) if (/^f[a-z]/.test(k)) span.dataset[k] = src.dataset[k];
	}
	for (const [k, v] of Object.entries(pend.ov)) span.dataset[k] = v;
	const t = doc.hdoc.createTextNode(e.data);
	span.appendChild(t);
	const ins = r.cloneRange();
	ins.insertNode(span);
	hoist(span);
	// drop empty text left by the split and the filler of an empty paragraph
	const p = paraOf(span);
	p?.querySelectorAll("br[data-filler]").forEach((b) => b.remove());
	if (p) {
		const tw = doc.hdoc.createTreeWalker(p, 4);
		const empty: Text[] = [];
		for (let n = tw.nextNode(); n; n = tw.nextNode()) if (!(n as Text).length) empty.push(n as Text);
		empty.forEach((n) => n.remove());
		p.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { if (s !== span && !s.childNodes.length) s.remove(); });
	}
	doc.restyleSpan(span);
	const out = doc.hdoc.createRange();
	out.setStart(t, t.length); out.collapse(true);
	ed.select(out);
	ed.lastRange = out.cloneRange();
	doc.ext.fmtPending = null;
	ed.changed();
	return true;
}

