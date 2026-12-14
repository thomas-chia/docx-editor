/*
 * Clear formatting (toolbar + Mod+\) and format painter (toolbar, double click keeps it on).
 * Both work through run overrides (see overrides.ts), so undo and saving come for free.
 */
import type { DocxEditor } from "../../editor";
import { readPPr, wKid } from "../../engine";
import { isolateRange, clearOverrides, overrideKeys, runAtCaret, toolsOf } from "./common";
import { pendingClear, pendingOf, dropPending } from "./pending";

/** Paragraphs entirely inside the range (only these get their alignment reset). */
function fullyCovered(ed: DocxEditor, r: Range): HTMLElement[] {
	return ed.doc.selectedParagraphs(ed.body, r).filter((p) => {
		const inner = ed.root.ownerDocument.createRange();
		inner.selectNodeContents(p);
		const text = (p.textContent ?? "").trim();
		if (!text) return false;
		return r.compareBoundaryPoints(Range.START_TO_START, inner) <= 0 && r.compareBoundaryPoints(Range.END_TO_END, inner) >= 0
			|| r.toString().includes(text);
	});
}

export function clearFormatting(ed: DocxEditor): void {
	if (!ed.editing) return;
	const r = ed.currentRange();
	if (!r) return;
	if (r.collapsed) { pendingClear(ed); return; }
	dropPending(ed.body);
	const full = fullyCovered(ed, r);
	ed.record("format", true);
	const res = isolateRange(ed.doc, ed.body, r);
	if (res) for (const s of res.spans) { clearOverrides(s); s.dataset.fclr = "1"; ed.doc.restyleSpan(s); }
	// paragraph level: reset alignment that differs from the paragraph style (data-fjc)
	for (const p of full) {
		const x = p.dataset.pid ? ed.doc.nodes.get(p.dataset.pid) ?? null : null;
		const direct = p.dataset.fjc ?? readPPr(ed.doc.displayPPr(x)).jc;
		if (direct === undefined) continue;
		const styleJc = ed.doc.resolvePara(null, { fstyle: ed.doc.currentStyle(p) ?? "" } as DOMStringMap).para.jc ?? "left";
		if (direct !== styleJc) { p.dataset.fjc = styleJc; ed.doc.refreshParagraph(p); }
	}
	if (res) { ed.select(res.out); ed.lastRange = res.out.cloneRange(); }
	ed.changed();
	ed.updateToolbarState();
}

// ------------------------------------------------------------------ format painter

interface Paint { template: string; attrs: Record<string, string> }

/**
 * Format painter. toggle() arms it with the formatting at the selection start (or the
 * caret); the next non empty selection made with the mouse or Shift+arrows receives it.
 * A double click on the button keeps it armed until Escape or another click.
 */
export class Painter {
	paint: Paint | null = null;
	sticky = false;
	btn: HTMLButtonElement | null = null;
	constructor(public ed: DocxEditor) {}

	get active() { return !!this.paint; }

	stop() {
		this.paint = null; this.sticky = false;
		this.btn?.classList.remove("is-active");
		this.ed.root.classList.remove("docx-painting");
	}

	start(keep: boolean): boolean {
		const r = this.ed.currentRange();
		const src = r ? (r.collapsed ? runAtCaret(r) : this.runAtStart(r)) : null;
		if (!src) { this.stop(); return false; }
		const attrs: Record<string, string> = {};
		for (const k of overrideKeys()) { const v = src.dataset[k]; if (v !== undefined && k !== "fpaint") attrs[k] = v; }
		this.paint = { template: src.dataset.fpaint !== undefined ? src.dataset.fpaint : src.dataset.rid ?? "", attrs };
		this.sticky = keep;
		this.btn?.classList.add("is-active");
		this.ed.root.classList.add("docx-painting");
		return true;
	}

	toggle() { if (this.paint) this.stop(); else this.start(false); }

	apply(): boolean {
		const ed = this.ed;
		if (!this.paint || !ed.editing) return false;
		const r = ed.currentRange();
		if (!r || r.collapsed) return false;
		ed.record("format", true);
		const res = isolateRange(ed.doc, ed.body, r);
		if (res) {
			for (const s of res.spans) {
				clearOverrides(s);
				s.dataset.fpaint = this.paint.template;
				for (const [k, v] of Object.entries(this.paint.attrs)) s.dataset[k] = v;
				ed.doc.restyleSpan(s);
			}
			ed.select(res.out); ed.lastRange = res.out.cloneRange();
			ed.changed();
			ed.updateToolbarState();
		}
		if (!this.sticky) this.stop();
		return !!res;
	}

	bind(btn: HTMLButtonElement): () => void {
		const ed = this.ed;
		this.btn = btn;
		btn.addEventListener("dblclick", (e) => { e.preventDefault(); this.start(true); });
		const onUp = () => { if (this.paint) window.setTimeout(() => this.apply(), 0); };
		// keyboard: extend the selection with Shift+arrows, the release of Shift applies
		const onKeyUp = (e: KeyboardEvent) => { if (this.paint && e.key === "Shift") this.apply(); };
		ed.body.addEventListener("mouseup", onUp);
		ed.body.addEventListener("keyup", onKeyUp);
		ed.keyHandlers.push((e) => {
			if (this.paint && e.key === "Escape") { e.preventDefault(); this.stop(); return true; }
			return false;
		});
		toolsOf(ed).startPainter = (keep: boolean) => { this.start(keep); };
		return () => {
			ed.body.removeEventListener("mouseup", onUp);
			ed.body.removeEventListener("keyup", onKeyUp);
			this.stop();
		};
	}

	runAtStart(r: Range): HTMLElement | null {
		let n: Node | null = r.startContainer;
		if (n.nodeType === 1 && r.startOffset < n.childNodes.length) n = n.childNodes[r.startOffset];
		if (n && n.nodeType === 3 && r.startContainer === n && r.startOffset >= (n as Text).length) {
			const tw = this.ed.root.ownerDocument.createTreeWalker(this.ed.body, 4);
			tw.currentNode = n;
			const nx = tw.nextNode();
			if (nx) n = nx;
		}
		const el = n ? (n.nodeType === 1 ? (n as HTMLElement) : n.parentElement) : null;
		const own = el?.closest<HTMLElement>("span[data-rid]") ?? (el?.querySelector?.("span[data-rid]") as HTMLElement | null);
		return own ?? runAtCaret(r);
	}
}

export { pendingOf };
