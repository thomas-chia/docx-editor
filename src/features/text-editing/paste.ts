/*
 * Rich paste. Clipboard HTML (Word, Google Docs, web pages, this editor) is parsed in an
 * inert DOMParser document and rebuilt from scratch as run spans and paragraphs, so no
 * script, style, class, image or foreign attribute ever reaches the editor DOM.
 *
 * Formatting is tri state: bold / italic / underline / strike / vertical align are set
 * only where the source says so (tag or inline style); anything unspecified inherits the
 * run at the caret, like Word's "merge formatting".
 *
 * Paragraphs: the first pasted block joins the paragraph at the caret, the last one joins
 * the text after the caret (that continuation keeps the paragraph's own properties), and
 * blocks in between become new paragraphs. Headings map to the document's "heading N"
 * styles, list items to "List Bullet" / "List Number" (or "List Paragraph" plus a "• " /
 * "1. " prefix, or just the prefix), Word "Mso..." classes to styles of the same name.
 * New paragraphs get their own registered w:p node, so reconcile turns them into valid
 * w:p. Content copied from this editor keeps its exact run and paragraph properties when
 * the ids in the copied HTML still match this document.
 *
 * Plain text (and Mod+Shift+V) uses the same insertion with unformatted blocks; the
 * editor's built in plain text paste remains the fallback when the caret is not in a
 * paragraph.
 */
import { deleteAcrossStyles } from "./merge";
import type { DocxEditor } from "../../editor";
import { DocxDocument, RunProps, runOverrides, paraOverrides, W, isW, wKid } from "../../engine";
import { runAtCaret, pruneEmpty, emptyElements, hasContent, fixFiller, overrideKeys } from "./common";
import { dropPending } from "./pending";

export interface Fmt { b?: boolean; i?: boolean; u?: boolean; s?: boolean; vert?: "super" | "sub" | "none" }
export interface InRun { text: string; fmt: Fmt; br?: boolean; rid?: string; attrs?: Record<string, string>; pre?: boolean }
export interface Block {
	runs: InRun[];
	styleId?: string | null; // paragraph style to apply (null = keep / default)
	label?: string; // list prefix when no list style exists
	pid?: string; // verified internal paragraph id (its pPr is cloned)
	pattrs?: Record<string, string>; // paragraph overrides copied with it
	explicit?: boolean; // an explicit empty <p> is kept as an empty paragraph
	heading?: boolean; // bold comes from the heading style, not from inline styles
}

const SKIP = new Set(["SCRIPT", "STYLE", "TEMPLATE", "NOSCRIPT", "IFRAME", "OBJECT", "EMBED", "SVG", "MATH", "IMG", "PICTURE", "VIDEO", "AUDIO", "CANVAS", "INPUT", "BUTTON", "SELECT", "TEXTAREA", "META", "LINK", "TITLE", "HEAD", "XML", "HEADER-NAV", "MAP", "AREA", "SOURCE", "TRACK", "COLGROUP", "COL"]);
const BLOCK = new Set(["P", "DIV", "H1", "H2", "H3", "H4", "H5", "H6", "LI", "UL", "OL", "DL", "DT", "DD", "BLOCKQUOTE", "PRE", "TABLE", "TBODY", "THEAD", "TFOOT", "TR", "SECTION", "ARTICLE", "ASIDE", "HEADER", "FOOTER", "NAV", "MAIN", "FIGURE", "FIGCAPTION", "ADDRESS", "HR", "CENTER", "FORM", "FIELDSET", "LEGEND", "DETAILS", "SUMMARY", "CAPTION"]);

// ------------------------------------------------------------------ style lookup

function styleByName(doc: DocxDocument, names: string[]): string | null {
	const want = names.map((n) => n.toLowerCase().replace(/\s+/g, ""));
	for (const [id, el] of doc.styles.map) {
		if (el.getAttributeNS(W, "type") !== "paragraph" && el.getAttribute("w:type") !== "paragraph") continue;
		const nm = (wKid(el, "name")?.getAttributeNS(W, "val") ?? wKid(el, "name")?.getAttribute("w:val") ?? id).toLowerCase().replace(/\s+/g, "");
		if (want.includes(nm) || want.includes(id.toLowerCase())) return id;
	}
	return null;
}

// ------------------------------------------------------------------ vertical align support

interface VertKey { key: string; sup: string; sub: string; none: string | null }
let vertCache: VertKey | null | undefined;
/** Finds a run override (from another feature) that sets superscript / subscript. */
export function vertOverride(): VertKey | null {
	if (vertCache !== undefined) return vertCache;
	vertCache = null;
	for (const o of runOverrides) {
		try {
			const find = (vals: string[], want: string | undefined, start: RunProps) => vals.find((v) => { const e: RunProps = { ...start }; o.css(e, v); return e.vert === want; });
			const sup = find(["super", "superscript", "sup", "1"], "super", {});
			const sub = find(["sub", "subscript"], "sub", {});
			if (sup && sub) {
				const none = find(["baseline", "none", "0", ""], undefined, { vert: "super" }) ?? null;
				vertCache = { key: o.key, sup, sub, none };
				break;
			}
		} catch { /* not this one */ }
	}
	return vertCache;
}

// ------------------------------------------------------------------ HTML -> blocks

function wsNorm(s: string): string { return s.replace(/\s+/g, ""); }
function xmlText(n: Element): string {
	let s = "";
	const walk = (e: Element) => { for (let c = e.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) { const k = c as Element; if (isW(k, "t")) s += k.textContent ?? ""; else if (isW(k, "tab")) s += "\t"; else if (!isW(k, "del") && !isW(k, "delText")) walk(k); } };
	walk(n);
	return s;
}

export function parseHtml(html: string, doc: DocxDocument, live: HTMLElement | null): Block[] {
	const dom = new DOMParser().parseFromString(html, "text/html");
	const root = dom.body;
	if (!root) return [];
	const blocks: Block[] = [];
	let cur: Block | null = null;
	const lists: { type: "ul" | "ol"; n: number; style: string }[] = [];
	const internal = trustInternal(root, doc, live);

	interface BP { styleId?: string | null; label?: string; labelUsed?: boolean; labelFrom?: BP; heading?: boolean; pid?: string; pattrs?: Record<string, string>; inCell?: boolean; pre?: boolean }
	const newBlock = (bp: BP): Block => {
		const b: Block = { runs: [], styleId: bp.styleId, pid: bp.pid, pattrs: bp.pattrs, heading: bp.heading };
		const src = bp.label ? bp : bp.labelFrom;
		if (src?.label && !src.labelUsed) { b.label = src.label; src.labelUsed = true; }
		return b;
	};
	const end = (explicit = false) => {
		if (cur) { if (explicit) cur.explicit = true; blocks.push(cur); }
		cur = null;
	};
	const text = (t: string, fmt: Fmt, bp: BP, extra?: Partial<InRun>) => {
		if (!cur) cur = newBlock(bp);
		cur.runs.push({ text: t, fmt, pre: bp.pre, ...extra });
	};

	const fmtFor = (el: HTMLElement, f: Fmt): Fmt | null => {
		const o: Fmt = { ...f };
		switch (el.tagName.toUpperCase()) {
			case "B": case "STRONG": o.b = true; break;
			case "I": case "EM": case "CITE": case "DFN": case "VAR": o.i = true; break;
			case "U": case "INS": o.u = true; break;
			case "S": case "STRIKE": case "DEL": o.s = true; break;
			case "SUP": o.vert = "super"; break;
			case "SUB": o.vert = "sub"; break;
			case "TH": o.b = o.b ?? true; break;
		}
		const raw = el.getAttribute("style") ?? "";
		if (raw) {
			if (/mso-list\s*:\s*ignore/i.test(raw) || /mso-hide\s*:\s*all/i.test(raw)) return null;
			const st = el.style;
			if (st.display === "none" || st.visibility === "hidden") return null;
			const fw = st.fontWeight;
			if (fw) { const n = parseInt(fw, 10); if (fw === "bold" || fw === "bolder" || n >= 600) o.b = true; else if (fw === "normal" || fw === "lighter" || (n > 0 && n < 600)) o.b = false; }
			const fs = st.fontStyle;
			if (fs === "italic" || fs === "oblique") o.i = true; else if (fs === "normal") o.i = false;
			const td = st.textDecorationLine || st.textDecoration || "";
			if (td) {
				if (/underline/.test(td)) o.u = true;
				if (/line-through/.test(td)) o.s = true;
				if (/^none/.test(td)) { o.u = false; o.s = false; }
			}
			const va = st.verticalAlign;
			if (va === "super") o.vert = "super"; else if (va === "sub") o.vert = "sub"; else if (va === "baseline") o.vert = "none";
		}
		return o;
	};

	const msoStyle = (el: HTMLElement): string | null | undefined => {
		const cls = (el.getAttribute("class") ?? "").split(/\s+/).find((c) => /^Mso/i.test(c));
		if (!cls) return undefined;
		const name = cls.replace(/^Mso/i, "").replace(/Cx(Sp)?(First|Middle|Last)$/i, "");
		if (/^normal$/i.test(name)) return null;
		const spaced = name.replace(/([a-z])([A-Z0-9])/g, "$1 $2");
		return styleByName(doc, [name, spaced]);
	};

	const blockProps = (el: HTMLElement, parent: BP): BP => {
		const bp: BP = { inCell: parent.inCell, pre: parent.pre };
		const tag = el.tagName;
		const ws = el.style?.whiteSpace ?? "";
		if (tag === "PRE" || /^pre/.test(ws)) bp.pre = true; else if (ws === "normal" || ws === "nowrap") bp.pre = false;
		const h = /^H([1-6])$/.exec(tag);
		if (h) { bp.styleId = styleByName(doc, ["heading " + h[1]]); bp.heading = true; }
		if (tag === "BLOCKQUOTE") bp.styleId = styleByName(doc, ["Quote"]) ?? parent.styleId;
		if (tag === "LI") {
			const l = lists[lists.length - 1] ?? { type: "ul", n: 0, style: "" };
			const v = parseInt(el.getAttribute("value") ?? "", 10);
			if (!isNaN(v)) l.n = v - 1;
			l.n++;
			const level = Math.max(1, lists.length);
			const bullet = l.type === "ul";
			const sfx = level > 1 ? " " + level : "";
			const listStyle = bullet ? styleByName(doc, ["List Bullet" + sfx]) ?? (level > 1 ? styleByName(doc, ["List Bullet"]) : null) : styleByName(doc, ["List Number" + sfx]) ?? (level > 1 ? styleByName(doc, ["List Number"]) : null);
			if (listStyle) bp.styleId = listStyle;
			else {
				bp.styleId = styleByName(doc, ["List Paragraph"]);
				bp.label = bullet ? "• " : listLabel(l.n, l.style) + " ";
			}
		}
		if (tag === "P" || tag === "DIV" || h) {
			const m = msoStyle(el);
			if (m !== undefined) bp.styleId = m ?? bp.styleId ?? null;
			if (m && /^(title|subtitle|heading)/i.test(doc.styles.name(m))) bp.heading = true;
			const raw = el.getAttribute("style") ?? "";
			const ml = /mso-list\s*:\s*(?!ignore)[^;]*level(\d)/i.exec(raw);
			if (ml) {
				const ign = Array.from(el.querySelectorAll<HTMLElement>("[style]")).find((s) => /mso-list\s*:\s*ignore/i.test(s.getAttribute("style") ?? ""));
				const lab = (ign?.textContent ?? "").replace(/[ \s]+/g, " ").trim();
				const bullet = !lab || /^[·•§oØü▪■□◦\-–v]$/.test(lab) || /symbol|wingdings/i.test(ign?.innerHTML ?? "");
				const lvl = parseInt(ml[1], 10);
				const sfx = lvl > 1 ? " " + lvl : "";
				const listStyle = bullet ? styleByName(doc, ["List Bullet" + sfx]) : styleByName(doc, ["List Number" + sfx]);
				if (listStyle) bp.styleId = listStyle;
				else { bp.styleId = styleByName(doc, ["List Paragraph"]) ?? bp.styleId ?? null; bp.label = bullet ? "• " : lab + " "; }
			}
			// copied from this editor
			if (internal) {
				const pid = el.getAttribute("data-pid");
				const node = pid ? doc.nodes.get(pid) : undefined;
				const txt = wsNorm(el.textContent ?? "");
				const liveP = pid ? live?.querySelector<HTMLElement>(`p[data-pid="${CSS.escape(pid)}"]`) : null;
				if (pid && node && isW(node, "p") && txt && (wsNorm(xmlText(node)).includes(txt) || wsNorm(liveP?.textContent ?? "").includes(txt))) {
					bp.pid = pid;
					bp.pattrs = {};
					for (const o of paraOverrides) { const v = el.getAttribute("data-" + o.key); if (v !== null) bp.pattrs[o.key] = v; }
					bp.label = undefined;
				}
				const ds = el.getAttribute("data-style");
				if (ds && doc.styles.map.has(ds)) bp.styleId = el.getAttribute("data-fstyle") ?? ds;
			}
		}
		// a block nested in a list item, quote or heading keeps that paragraph kind
		if (bp.styleId === undefined && !bp.pid && (tag === "P" || tag === "DIV")) {
			bp.styleId = parent.styleId; bp.heading = parent.heading;
			if (!bp.label) bp.labelFrom = parent.label ? parent : parent.labelFrom;
		}
		return bp;
	};

	const walk = (node: Node, fmt: Fmt, bp: BP) => {
		for (let c = node.firstChild; c; c = c.nextSibling) {
			if (c.nodeType === 3) { const v = (c as Text).data; if (v) text(v, fmt, bp); continue; }
			if (c.nodeType !== 1) continue;
			const el = c as HTMLElement;
			const tag = el.tagName.toUpperCase();
			if (SKIP.has(tag) || el.namespaceURI !== "http://www.w3.org/1999/xhtml") continue;
			if (tag === "BR") {
				if (bp.inCell) { text(" ", fmt, bp); continue; }
				if (!cur || !cur.runs.some((r) => r.br || r.text.trim())) { if (!cur) cur = newBlock(bp); end(true); }
				else text("", fmt, bp, { br: true });
				continue;
			}
			const f = fmtFor(el, fmt);
			if (!f) continue;
			if (tag === "TD" || tag === "TH") {
				if (cur && cur.runs.length) text("\t", {}, bp, { pre: true });
				walk(el, f, { ...bp, inCell: true });
				continue;
			}
			if (tag === "UL" || tag === "OL") {
				const start = parseInt(el.getAttribute("start") ?? "1", 10);
				lists.push({ type: tag === "UL" ? "ul" : "ol", n: (isNaN(start) ? 1 : start) - 1, style: el.getAttribute("type") ?? "" });
				if (!bp.inCell) end();
				walk(el, f, bp);
				if (!bp.inCell) end();
				lists.pop();
				continue;
			}
			if (BLOCK.has(tag)) {
				if (bp.inCell) { if (cur && cur.runs.length) text(" ", fmt, bp); walk(el, f, bp); continue; }
				end();
				const nbp = blockProps(el, bp);
				if (tag === "TR") nbp.inCell = false;
				const before = blocks.length;
				walk(el, f, nbp);
				const explicit = (tag === "P" || (tag === "DIV" && !!el.querySelector("br"))) && blocks.length === before && (!cur || !(cur as Block).runs.some((r) => r.text.trim() || r.br));
				if (explicit && !cur) cur = newBlock(nbp);
				end(explicit);
				continue;
			}
			// internal run span
			if (internal && tag === "SPAN" && el.hasAttribute("data-rid")) {
				const rid = el.getAttribute("data-rid") ?? "";
				const attrs: Record<string, string> = {};
				for (const k of overrideKeys()) { const v = el.getAttribute("data-" + k); if (v !== null) attrs[k] = v; }
				if (attrs.fpaint && !isW(doc.nodes.get(attrs.fpaint) ?? null, "r")) delete attrs.fpaint;
				const own = (n: Node) => {
					for (let k = n.firstChild; k; k = k.nextSibling) {
						if (k.nodeType === 3) { if ((k as Text).data) text((k as Text).data, f, bp, { rid, attrs, pre: true }); }
						else if (k.nodeType === 1 && (k as Element).tagName === "BR") text("", f, bp, { br: true });
						else if (k.nodeType === 1 && !SKIP.has((k as Element).tagName)) own(k);
					}
				};
				own(el);
				continue;
			}
			const ws = el.style?.whiteSpace ?? "";
			walk(el, f, /^pre/.test(ws) && !bp.pre ? { ...bp, pre: true, labelFrom: bp.label ? bp : bp.labelFrom, label: undefined } : bp);
		}
	};
	walk(root, {}, { styleId: undefined });
	end();
	return finishBlocks(blocks);
}

function listLabel(n: number, type: string): string {
	if (type === "a" || type === "A") { const s = String.fromCharCode(96 + (((n - 1) % 26) + 1)); return (type === "A" ? s.toUpperCase() : s) + "."; }
	if (type === "i" || type === "I") {
		const R: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
		let v = n, s = ""; for (const [k, r] of R) while (v >= k) { s += r; v -= k; }
		return (type === "I" ? s.toUpperCase() : s) + ".";
	}
	return n + ".";
}

/** Whitespace collapsing (CSS normal rules unless pre), labels, and trimming. */
function finishBlocks(blocks: Block[]): Block[] {
	const out: Block[] = [];
	for (const b of blocks) {
		const runs: InRun[] = [];
		let lastSpace = true; // at block start leading spaces are dropped
		for (const r of b.runs) {
			if (r.br) { runs.push(r); lastSpace = true; continue; }
			let t = r.text;
			if (!r.pre) {
				t = t.replace(/[ \t\n\r\f]+/g, " ");
				if (lastSpace && t.startsWith(" ")) t = t.slice(1);
			}
			t = t.replace(/ /g, " ").replace(/\r\n?/g, "\n");
			if (!t) continue;
			lastSpace = t.endsWith(" ");
			runs.push({ ...r, text: t });
		}
		// trim trailing spaces and line breaks
		while (runs.length) {
			const l = runs[runs.length - 1];
			if (l.br) { runs.pop(); continue; }
			if (!l.pre) { const t = l.text.replace(/ +$/, ""); if (!t) { runs.pop(); continue; } l.text = t; }
			break;
		}
		if (b.heading) for (const r of runs) if (r.rid === undefined && r.fmt.b !== undefined) { r.fmt = { ...r.fmt }; delete r.fmt.b; }
		if (b.label && runs.length) runs.unshift({ text: b.label, fmt: {} });
		const has = runs.some((r) => r.br || r.text.length);
		if (!has && !b.explicit) continue;
		out.push({ ...b, runs });
	}
	while (out.length && !out[0].runs.length) out.shift();
	while (out.length && !out[out.length - 1].runs.length) out.pop();
	return out;
}

/** Copied from this editor: every run span id must still exist here and hold the copied text. */
function trustInternal(root: HTMLElement, doc: DocxDocument, live: HTMLElement | null): boolean {
	const spans = Array.from(root.querySelectorAll<HTMLElement>("span[data-rid]"));
	if (!spans.length) return false;
	let total = 0;
	for (const s of spans) {
		const t = s.textContent ?? "";
		if (!t.trim()) continue;
		const rid = s.getAttribute("data-rid") ?? "";
		if (!rid) continue;
		const n = doc.nodes.get(rid);
		if (!n || !isW(n, "r")) return false;
		const liveSpans = live ? Array.from(live.querySelectorAll<HTMLElement>(`span[data-rid="${CSS.escape(rid)}"]`)) : [];
		if (!xmlText(n).includes(t) && !liveSpans.some((l) => (l.textContent ?? "").includes(t))) return false;
		total += t.trim().length;
	}
	return total >= 3;
}

export function plainBlocks(text: string): Block[] {
	return text.replace(/\r\n?/g, "\n").split("\n").map((line) => ({ runs: line ? [{ text: line, fmt: {}, pre: true }] : [], explicit: true }));
}

// ------------------------------------------------------------------ blocks -> DOM

const FMT: [keyof Fmt, string][] = [["b", "b"], ["i", "i"], ["u", "u"], ["s", "s"]];

function makeSpan(doc: DocxDocument, r: InRun, ctx: HTMLElement | null, paraRun: RunProps): HTMLElement {
	const d = doc.hdoc;
	let span: HTMLElement;
	if (r.rid !== undefined) {
		span = d.createElement("span");
		span.dataset.rid = r.rid;
		for (const [k, v] of Object.entries(r.attrs ?? {})) span.dataset[k] = v;
	} else {
		if (ctx) {
			span = ctx.cloneNode(false) as HTMLElement;
			span.removeAttribute("style");
			delete span.dataset.pendfmt;
		} else { span = d.createElement("span"); span.dataset.rid = ""; }
		for (const [k, key] of FMT) {
			const want = r.fmt[k] as boolean | undefined;
			if (want === undefined) continue;
			const base = ctx ? ctx.dataset["e" + key] === "1" : !!(paraRun as Record<string, unknown>)[k === "s" ? "strike" : k];
			if (want === base) delete span.dataset["f" + key]; else span.dataset["f" + key] = want ? "1" : "0";
		}
		const v = r.fmt.vert;
		const vk = v ? vertOverride() : null;
		if (v && vk) {
			if (v === "super") span.dataset[vk.key] = vk.sup;
			else if (v === "sub") span.dataset[vk.key] = vk.sub;
			else if (vk.none !== null) { if (span.dataset[vk.key] !== undefined) span.dataset[vk.key] = vk.none; }
		}
	}
	span.textContent = r.text;
	return span;
}

function sameFmt(a: InRun, b: InRun): boolean {
	if (a.br || b.br) return false;
	if (a.rid !== b.rid) return false;
	if (JSON.stringify(a.attrs ?? null) !== JSON.stringify(b.attrs ?? null)) return false;
	return a.fmt.b === b.fmt.b && a.fmt.i === b.fmt.i && a.fmt.u === b.fmt.u && a.fmt.s === b.fmt.s && a.fmt.vert === b.fmt.vert;
}

/** Appends a block's runs to a paragraph; returns the last node added. */
function appendRuns(doc: DocxDocument, p: HTMLElement, b: Block, ctx: HTMLElement | null, made: HTMLElement[]): Node | null {
	let last: Node | null = null;
	const paraRun = doc.paraCtxOf(p);
	const runs: InRun[] = [];
	for (const r of b.runs) {
		const prev = runs[runs.length - 1];
		if (prev && sameFmt(prev, r)) prev.text += r.text; else runs.push({ ...r });
	}
	for (const r of runs) {
		if (r.br) { last = p.appendChild(doc.hdoc.createElement("br")); continue; }
		if (!r.text) continue;
		const lines = r.text.split("\n");
		lines.forEach((ln, i) => {
			if (i > 0) last = p.appendChild(doc.hdoc.createElement("br"));
			if (!ln) return;
			const s = makeSpan(doc, { ...r, text: ln }, ctx, paraRun);
			p.appendChild(s);
			made.push(s);
			last = s;
		});
	}
	return last;
}

function headingLike(doc: DocxDocument, p: HTMLElement): boolean {
	const st = doc.currentStyle(p);
	return !!p.dataset.level || (!!st && /^(title|subtitle|heading)/i.test(doc.styles.name(st)));
}

function freshPara(doc: DocxDocument, b: Block): HTMLElement {
	const x = doc.xml.createElementNS(W, "w:p");
	const src = b.pid ? doc.nodes.get(b.pid) : undefined;
	const pPr = src ? wKid(src, "pPr") : null;
	if (pPr) {
		const cl = pPr.cloneNode(true) as Element;
		for (const k of ["sectPr", "pPrChange"]) { const e = wKid(cl, k); if (e) cl.removeChild(e); }
		const rpr = wKid(cl, "rPr"); const ch = rpr ? wKid(rpr, "rPrChange") : null; if (ch) rpr!.removeChild(ch);
		x.appendChild(cl);
	}
	const p = doc.hdoc.createElement("p");
	p.dataset.pid = doc.reg(x);
	if (b.pid) for (const [k, v] of Object.entries(b.pattrs ?? {})) p.dataset[k] = v;
	else if (b.styleId && b.styleId !== doc.styles.defaultPara) p.dataset.fstyle = b.styleId;
	return p;
}

/** Inserts parsed blocks at the caret (replacing the selection). Returns false when it cannot. */
export function insertBlocks(ed: DocxEditor, blocks: Block[]): boolean {
	if (!ed.editing || !blocks.length) return false;
	const doc = ed.doc;
	const body = ed.body;
	const d = body.ownerDocument;
	let r = ed.currentRange();
	const paraOf = (rg: Range | null) => {
		if (!rg) return null;
		const el = rg.startContainer.nodeType === 1 ? (rg.startContainer as HTMLElement) : rg.startContainer.parentElement;
		if (!el || el.closest("[data-aid],[data-mid]")) return null;
		const p = el.closest<HTMLElement>("p");
		return p && body.contains(p) && !p.closest("[data-aid]") ? p : null;
	};
	if (!paraOf(r)) return false;
	dropPending(body);
	r = ed.currentRange();
	ed.record("paste", true);
	if (r && !r.collapsed && !deleteAcrossStyles(ed, r)) {
		ed.select(r);
		ed.suppress = true;
		try { d.execCommand("delete"); } finally { ed.suppress = false; }
	}
	if (r) r = ed.currentRange();
	const P = paraOf(r);
	if (!r || !P) return false; // the snapshot above still lets undo bring back a deleted selection
	const ctx = runAtCaret(r);
	const keep = emptyElements(P);
	const tailR = d.createRange();
	tailR.setStart(r.startContainer, r.startOffset);
	tailR.setEnd(P, P.childNodes.length);
	const tail = tailR.extractContents();
	tail.querySelectorAll("br[data-filler]").forEach((b) => b.remove());
	// a trailing <br> is the browser's placeholder of an empty line, not content
	const brs = tail.querySelectorAll("br");
	const lastBr = brs.length ? brs[brs.length - 1] : null;
	if (lastBr) {
		const after = d.createRange();
		after.setStartAfter(lastBr); after.setEnd(tail, tail.childNodes.length);
		const rest = after.cloneContents();
		if (!(rest.textContent ?? "").length && !rest.querySelector("[data-aid], br")) lastBr.remove();
	}
	P.querySelectorAll("br[data-filler]").forEach((b) => b.remove());
	pruneEmpty(P, keep); pruneEmpty(tail, keep);
	const headEmpty = !hasContent(P);
	const tailEmpty = !((tail.textContent ?? "").length || tail.querySelector("[data-aid], br"));
	const made: HTMLElement[] = [];
	const n = blocks.length;
	const b0 = blocks[0];
	if (headEmpty && b0.styleId && b0.styleId !== doc.currentStyle(P) && (n > 1 || tailEmpty)) {
		P.dataset.fstyle = b0.styleId;
		doc.refreshParagraph(P);
	}
	const sameCtx = (p: HTMLElement) => (p.dataset.pid === P.dataset.pid ? ctx : null);
	let lastNode = appendRuns(doc, P, b0, ctx, made);
	let last = P;
	const paras = [P];
	for (let i = 1; i < n; i++) {
		const b = blocks[i];
		let np: HTMLElement;
		if (i === n - 1 && !tailEmpty) np = P.cloneNode(false) as HTMLElement;
		else if (b.pid || b.styleId) np = freshPara(doc, b);
		else if (headingLike(doc, P)) np = freshPara(doc, b);
		else np = P.cloneNode(false) as HTMLElement;
		last.after(np);
		if (np.dataset.pid !== P.dataset.pid) doc.styleParagraph(np, doc.nodes.get(np.dataset.pid!) ?? null, doc.mainPart);
		last = np;
		paras.push(np);
		lastNode = appendRuns(doc, np, b, sameCtx(np), made) ?? null;
	}
	const caretParent = last;
	const caretIndex = caretParent.childNodes.length;
	last.appendChild(tail);
	for (const p of paras) fixFiller(doc, p);
	for (const s of made) doc.restyleSpan(s);
	// caret after the pasted content
	const cr = d.createRange();
	const ln = lastNode as Node | null;
	if (ln && ln.isConnected && ln.nodeType === 1 && (ln as Element).tagName === "SPAN" && ln.lastChild?.nodeType === 3) cr.setStart(ln.lastChild, (ln.lastChild as Text).length);
	else if (ln && ln.isConnected) cr.setStartAfter(ln);
	else cr.setStart(caretParent, Math.min(caretIndex, caretParent.childNodes.length));
	cr.collapse(true);
	ed.select(cr);
	ed.lastRange = cr.cloneRange();
	(last as HTMLElement).scrollIntoView?.({ block: "nearest" });
	ed.changed();
	return true;
}

// ------------------------------------------------------------------ handler

export function attachPaste(ed: DocxEditor): () => void {
	let plainUntil = 0;
	let fallback: number | null = null;
	ed.keyHandlers.push((e) => {
		if (ed.editing && ed.mod(e) && e.shiftKey && !e.altKey && (e.key.toLowerCase() === "v" || e.code === "KeyV") && ed.body.contains(e.target as Node)) {
			plainUntil = Date.now() + 1000;
			// Chromium turns this key into "paste and match style" (a paste event with plain text).
			// Where the platform does not (macOS menus), read the clipboard text ourselves.
			if (fallback) window.clearTimeout(fallback);
			fallback = window.setTimeout(() => {
				fallback = null;
				if (!plainUntil || Date.now() > plainUntil) return;
				plainUntil = 0;
				const nav = ed.root.ownerDocument.defaultView?.navigator;
				nav?.clipboard?.readText?.().then((t) => { if (t) insertBlocks(ed, plainBlocks(t)); }).catch(() => { /* no clipboard access */ });
			}, 200);
		}
		return false;
	});
	const onAnyPaste = () => { if (fallback) { window.clearTimeout(fallback); fallback = null; } };
	ed.body.addEventListener("paste", onAnyPaste, true);
	const handler = (e: ClipboardEvent): boolean => {
		const dt = e.clipboardData;
		if (!dt || !ed.editing) return false;
		const html = dt.getData("text/html");
		const text = dt.getData("text/plain");
		const files = Array.from(dt.files ?? []);
		const plain = Date.now() < plainUntil;
		plainUntil = 0;
		let blocks: Block[] = [];
		if (html && !plain) {
			try { blocks = parseHtml(html, ed.doc, ed.body); } catch (err) { console.error("[docx-editor] paste", err); blocks = []; }
		}
		if (!blocks.some((b) => b.runs.some((r) => r.text.trim()))) {
			if (files.length && files.every((f) => f.type.startsWith("image/")) && !text.trim()) return false;
			blocks = text ? plainBlocks(text) : [];
		}
		if (!blocks.length) return false;
		if (!insertBlocks(ed, blocks)) return false;
		e.preventDefault();
		return true;
	};
	ed.pasteHandlers.push(handler);
	return () => {
		const i = ed.pasteHandlers.indexOf(handler); if (i >= 0) ed.pasteHandlers.splice(i, 1);
		ed.body.removeEventListener("paste", onAnyPaste, true);
		if (fallback) window.clearTimeout(fallback);
	};
}
