/*
 * Tracked changes review: list, accept, reject and navigate revisions. All DOM only.
 */
import { DocxDocument, W, paraOverrides, runOverrides, wAttr, wKid, wKids } from "../../engine";
import { DEL_KINDS, INS_KINDS, KEY_MARK, KEY_PCHANGE, KEY_RCHANGE, parseRev, RevInfo, trackState } from "./config";
import { TrackOps, markOf, elOf } from "./dom";
import { baseRPrChange } from "./xml";

export type ChangeKind = "ins" | "del" | "moveFrom" | "moveTo" | "mark" | "fmt" | "para";
export interface Change { kind: ChangeKind; els: HTMLElement[]; info: RevInfo | null; author: string }

const ownOverride = (k: string) => k === KEY_MARK || k === KEY_PCHANGE || k === KEY_RCHANGE;

function excluded(e: HTMLElement): boolean {
	return !!e.closest("[data-aid], .docx-header, .docx-footer");
}

/** Every change in the body, in document order. */
export function listChanges(doc: DocxDocument, body: HTMLElement): Change[] {
	const out: Change[] = [];
	const marks: Change[] = [];
	let lastFmt: Change | null = null;
	body.querySelectorAll<HTMLElement>("span[data-tc], span[data-tfc], p[data-tpm], p[data-tpc]").forEach((e) => {
		if (excluded(e)) return;
		if (e.tagName === "P") {
			const pc = parseRev(e.dataset[KEY_PCHANGE]);
			if (pc) out.push({ kind: "para", els: [e], info: pc, author: pc.a });
			const m = parseRev(e.dataset[KEY_MARK]);
			if (m) marks.push({ kind: "mark", els: [e], info: m, author: m.a });
			return;
		}
		if (e.dataset.tc) {
			if (!e.firstChild) return;
			const x = e.dataset.cid ? doc.nodes.get(e.dataset.cid) : undefined;
			const author = wAttr(x ?? null, "author") ?? "";
			out.push({ kind: e.dataset.tc as ChangeKind, els: [e], info: null, author });
			lastFmt = null;
			return;
		}
		const f = parseRev(e.dataset[KEY_RCHANGE]);
		if (!f) return;
		if (lastFmt && lastFmt.els[0].parentNode === e.parentNode && e.dataset[KEY_RCHANGE] === lastFmt.els[0].dataset[KEY_RCHANGE]) {
			let prev = e.previousSibling;
			while (prev && prev.nodeType === 3 && !(prev as Text).length) prev = prev.previousSibling;
			if (prev === lastFmt.els[lastFmt.els.length - 1]) { lastFmt.els.push(e); return; }
		}
		lastFmt = { kind: "fmt", els: [e], info: f, author: f.a };
		out.push(lastFmt);
	});
	if (!marks.length) return out;
	const all = out.concat(marks);
	all.sort((a, b) => cmp(startOf(a), startOf(b)));
	return all;
}

function cmp(a: Range, b: Range): number {
	return a.compareBoundaryPoints(0 /* START_TO_START */, b);
}

/** The range a change covers (a paragraph mark: the end of its paragraph). */
export function rangeOf(c: Change): Range {
	const d = c.els[0].ownerDocument;
	const r = d.createRange();
	if (c.kind === "mark") { const p = c.els[0]; r.setStart(p, p.childNodes.length); r.collapse(true); return r; }
	if (c.kind === "para") { r.setStart(c.els[0], 0); r.collapse(true); return r; }
	r.setStartBefore(c.els[0]);
	r.setEndAfter(c.els[c.els.length - 1]);
	return r;
}
const startOf = (c: Change) => rangeOf(c);

/** The caret's paragraph has no visible text after the caret. */
function atParaEnd(doc: DocxDocument, p: HTMLElement, node: Node, off: number): boolean {
	const r = p.ownerDocument.createRange();
	r.setStart(node, off);
	r.setEnd(p, p.childNodes.length);
	return !r.toString().length;
}

export function changeAt(doc: DocxDocument, body: HTMLElement, range: Range): Change | null {
	const changes = listChanges(doc, body);
	const node = range.startContainer, off = range.startOffset;
	let best: Change | null = null, depth = -1;
	const depthOf = (e: Node) => { let k = 0; for (let n: Node | null = e; n; n = n.parentNode) k++; return k; };
	const p = elOf(node)?.closest<HTMLElement>("p") ?? null;
	for (const c of changes) {
		if (c.kind === "mark" || c.kind === "para") continue;
		const r = rangeOf(c);
		if (r.comparePoint(node, off) !== 0) continue;
		const d = depthOf(c.els[0]);
		if (d > depth) { best = c; depth = d; }
	}
	if (best) return best;
	if (!p) return null;
	const mark = changes.find((c) => c.kind === "mark" && c.els[0] === p);
	const para = changes.find((c) => c.kind === "para" && c.els[0] === p);
	if (mark && atParaEnd(doc, p, node, off)) return mark;
	return para ?? mark ?? null;
}

export function changesIn(doc: DocxDocument, body: HTMLElement, range: Range): Change[] {
	return listChanges(doc, body).filter((c) => {
		if (c.kind === "mark") {
			const p = c.els[0];
			if (p.contains(range.endContainer) || range.endContainer === p) return false;
			return range.comparePoint(p, p.childNodes.length) === 0;
		}
		if (c.kind === "para") return range.intersectsNode(c.els[0]);
		return c.els.some((e) => range.intersectsNode(e));
	});
}

// ------------------------------------------------------------------ accept / reject

function unwrap(e: HTMLElement) {
	while (e.firstChild) e.parentNode!.insertBefore(e.firstChild, e);
	e.remove();
}

/** Removes an element but keeps the markers inside (bookmarks, comment ranges). */
function removeKeepMarkers(e: HTMLElement) {
	e.querySelectorAll<HTMLElement>("[data-mid]").forEach((m) => e.parentNode!.insertBefore(m, e));
	e.remove();
}

function dropTitle(e: HTMLElement) { e.removeAttribute("title"); }

export class Reviewer {
	ops: TrackOps;
	constructor(public doc: DocxDocument) { this.ops = new TrackOps(doc); }

	apply(changes: Change[], accept: boolean): number {
		const doc = this.doc;
		const body = changes.map((c) => c.els[0].closest<HTMLElement>(".docx-body")).find((b) => !!b) ?? null;
		const paras = new Set<HTMLElement>();
		// later changes first, so joining paragraphs never disturbs a change not yet handled
		const list = changes.slice().reverse();
		// a change is skipped once an earlier one removed it; changes may sit in a detached root
		// (a header/footer store), so "still there" is measured against the change's own root
		const top = (n: Node) => { let t = n; while (t.parentNode) t = t.parentNode; return t; };
		const root = changes.length ? top(changes[0].els[0]) : null;
		const there = (e: Node) => !!root && root.contains(e);
		let n = 0;
		for (const c of list) {
			const e = c.els[0];
			if (!there(e)) continue;
			const p = e.closest<HTMLElement>("p");
			if (p) paras.add(p);
			n++;
			switch (c.kind) {
				case "ins": case "moveTo":
					if (accept) unwrap(e); else removeKeepMarkers(e);
					break;
				case "del": case "moveFrom":
					if (accept) removeKeepMarkers(e); else unwrap(e);
					break;
				case "mark": {
					const k = c.info?.k ?? "ins";
					const join = (INS_KINDS.has(k) && !accept) || (DEL_KINDS.has(k) && accept);
					if (join) this.ops.mergeWithNext(e); else this.ops.setMark(e, null);
					break;
				}
				case "fmt":
					for (const s of c.els) if (accept) this.acceptFormat(s); else this.rejectFormat(s);
					break;
				case "para":
					if (accept) this.acceptPara(e); else this.rejectPara(e);
					break;
			}
		}
		for (const p of paras) if (there(p)) doc.ensureFiller(p);
		this.cleanupMoves(body);
		return n;
	}

	acceptFormat(s: HTMLElement) {
		if (baseRPrChange(this.doc, s)) s.dataset[KEY_RCHANGE] = ""; else delete s.dataset[KEY_RCHANGE];
		dropTitle(s);
	}

	rejectFormat(s: HTMLElement) {
		const doc = this.doc;
		const info = parseRev(s.dataset[KEY_RCHANGE]);
		const ch = baseRPrChange(doc, s);
		for (const o of runOverrides) if (!ownOverride(o.key)) delete s.dataset[o.key];
		if (ch) {
			// the file's own old formatting: a new run template carrying it
			const r = doc.nodes.get(s.dataset.rid!)!;
			const tpl = r.cloneNode(true) as Element;
			const rPr = wKid(tpl, "rPr")!;
			while (rPr.firstChild) rPr.removeChild(rPr.firstChild);
			const old = wKid(ch, "rPr");
			for (const k of wKids(old)) rPr.appendChild(k.cloneNode(true));
			s.dataset.rid = doc.reg(tpl);
		} else if (info?.o) {
			for (const [k, v] of Object.entries(info.o)) s.dataset[k] = v;
		}
		delete s.dataset[KEY_RCHANGE];
		dropTitle(s);
		doc.restyleSpan(s);
	}

	xmlPPrChange(p: HTMLElement): Element | null {
		const x = p.dataset.pid ? this.doc.nodes.get(p.dataset.pid) : undefined;
		return wKid(wKid(x ?? null, "pPr"), "pPrChange");
	}

	acceptPara(p: HTMLElement) {
		const info = parseRev(p.dataset[KEY_PCHANGE]);
		if (info?.i) p.dataset[KEY_PCHANGE] = "accept|" + info.i;
		else if (this.xmlPPrChange(p)) p.dataset[KEY_PCHANGE] = "";
		else delete p.dataset[KEY_PCHANGE];
	}

	rejectPara(p: HTMLElement) {
		const doc = this.doc;
		const info = parseRev(p.dataset[KEY_PCHANGE]);
		const st = info?.i ? trackState(doc).pStash.get(info.i) : undefined;
		const ch = st?.change ?? this.xmlPPrChange(p);
		for (const o of paraOverrides) if (!ownOverride(o.key)) delete p.dataset[o.key];
		if (ch) {
			const old = wKid(ch, "pPr");
			if (info?.m && info.o) for (const [k, v] of Object.entries(info.o)) p.dataset[k] = v;
			const style = p.dataset.fstyle ?? wAttr(wKid(old, "pStyle"), "val") ?? doc.styles.defaultPara ?? "";
			if (style) p.dataset.fstyle = style;
			const jc = wAttr(wKid(old, "jc"), "val") ?? doc.resolvePara(null, style ? ({ fstyle: style } as unknown as DOMStringMap) : undefined).para.jc ?? "";
			p.dataset[KEY_PCHANGE] = `reject|${jc}|${info?.i ?? ""}`;
		} else {
			if (info?.o) for (const [k, v] of Object.entries(info.o)) p.dataset[k] = v;
			delete p.dataset[KEY_PCHANGE];
		}
		doc.refreshParagraph(p);
	}

	/** Move range markers go once no part of any move is left. */
	cleanupMoves(body: HTMLElement | null) {
		if (!body || body.querySelector('span[data-tc="moveFrom"], span[data-tc="moveTo"], p[data-tpm^=\'{"k":"move\']')) return;
		body.querySelectorAll<HTMLElement>("[data-mid]").forEach((m) => {
			const x = this.doc.nodes.get(m.dataset.mid!);
			if (x && x.namespaceURI === W && /^move(From|To)Range(Start|End)$/.test(x.localName)) m.remove();
		});
	}
}
