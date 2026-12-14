/*
 * Page setup dialog for the section at the caret: paper size, orientation, margins and
 * text columns. Values are written into that section's w:sectPr in schema order.
 */
import { DocxDocument, wKid, wKids, wAttr, num } from "../../engine";
import { Section, setSect } from "./sections";

export const PAPERS: { name: string; w: number; h: number }[] = [
	{ name: "Letter", w: 12240, h: 15840 },
	{ name: "A4", w: 11906, h: 16838 },
	{ name: "Legal", w: 12240, h: 20160 },
	{ name: "A5", w: 8391, h: 11906 },
];

export interface SetupValues {
	w: number; h: number; landscape: boolean; // twips, w/h as portrait (w <= h)
	top: number; right: number; bottom: number; left: number; // twips
	cols: number; space: number; // twips
}

export function valuesOf(s: Section): SetupValues {
	const el = s.el;
	const mg = wKid(el, "pgMar");
	const cols = wKid(el, "cols");
	const pw = Math.min(s.wTw, s.hTw), ph = Math.max(s.wTw, s.hTw);
	return {
		w: pw, h: ph, landscape: s.landscape || s.wTw > s.hTw,
		top: num(wAttr(mg, "top")) ?? 1440, right: num(wAttr(mg, "right")) ?? 1440,
		bottom: num(wAttr(mg, "bottom")) ?? 1440, left: num(wAttr(mg, "left")) ?? 1440,
		cols: num(wAttr(cols, "num")) ?? 1, space: num(wAttr(cols, "space")) ?? 720,
	};
}

/** Writes the values into the sectPr (pgSz, pgMar, cols), keeping everything else. */
export function writeSetup(doc: DocxDocument, sect: Element, v: SetupValues) {
	const W_ = v.landscape ? Math.max(v.w, v.h) : Math.min(v.w, v.h);
	const H_ = v.landscape ? Math.min(v.w, v.h) : Math.max(v.w, v.h);
	const sz = setSect(doc, sect, "pgSz", { w: String(Math.round(W_)), h: String(Math.round(H_)) })!;
	if (v.landscape) sz.setAttributeNS(sz.namespaceURI, "w:orient", "landscape");
	else { sz.removeAttribute("w:orient"); sz.removeAttributeNS(sz.namespaceURI, "orient"); }
	const mg = wKid(sect, "pgMar");
	const keep = (k: string, d: string) => wAttr(mg, k) ?? d;
	setSect(doc, sect, "pgMar", {
		top: String(Math.round(v.top)), right: String(Math.round(v.right)), bottom: String(Math.round(v.bottom)), left: String(Math.round(v.left)),
		header: keep("header", "720"), footer: keep("footer", "720"), gutter: keep("gutter", "0"),
	});
	const cols = setSect(doc, sect, "cols", { space: String(Math.round(v.space)) })!;
	for (const c of wKids(cols, "col")) cols.removeChild(c);
	cols.removeAttribute("w:equalWidth"); cols.removeAttributeNS(cols.namespaceURI, "equalWidth");
	if (v.cols > 1) cols.setAttributeNS(cols.namespaceURI, "w:num", String(Math.round(v.cols)));
	else { cols.removeAttribute("w:num"); cols.removeAttributeNS(cols.namespaceURI, "num"); }
}

const IN = 1440;
const fmt = (tw: number) => String(Math.round((tw / IN) * 100) / 100);

/** Opens the dialog; resolves with new values, or null when cancelled. */
export function openSetupDialog(host: HTMLElement, s: Section, sectionLabel: string): Promise<SetupValues | null> {
	const d = host.ownerDocument;
	const v = valuesOf(s);
	return new Promise((resolve) => {
		const back = d.createElement("div");
		back.className = "docx-dialog-backdrop";
		const box = d.createElement("div");
		box.className = "docx-dialog docx-setup";
		box.setAttribute("role", "dialog");
		box.setAttribute("aria-label", "Page setup");
		const paperOpts = PAPERS.map((p) => `<option value="${p.name}">${p.name}</option>`).join("") + `<option value="custom">Custom</option>`;
		box.innerHTML = `
			<div class="docx-dialog-title">Page setup</div>
			<div class="docx-dialog-sub"></div>
			<label>Paper <select data-k="paper" class="dropdown">${paperOpts}</select></label>
			<div class="docx-dialog-row"><label>Width (in) <input data-k="w" type="number" step="0.01" min="1"></label><label>Height (in) <input data-k="h" type="number" step="0.01" min="1"></label></div>
			<div class="docx-dialog-row"><label><input data-k="portrait" type="radio" name="docx-orient"> Portrait</label><label><input data-k="landscape" type="radio" name="docx-orient"> Landscape</label></div>
			<div class="docx-dialog-head">Margins (in)</div>
			<div class="docx-dialog-row"><label>Top <input data-k="top" type="number" step="0.01" min="0"></label><label>Bottom <input data-k="bottom" type="number" step="0.01" min="0"></label></div>
			<div class="docx-dialog-row"><label>Left <input data-k="left" type="number" step="0.01" min="0"></label><label>Right <input data-k="right" type="number" step="0.01" min="0"></label></div>
			<div class="docx-dialog-head">Columns</div>
			<div class="docx-dialog-row"><label>Number <input data-k="cols" type="number" step="1" min="1" max="6"></label><label>Spacing (in) <input data-k="space" type="number" step="0.01" min="0"></label></div>
			<div class="docx-dialog-buttons"><button data-k="cancel">Cancel</button><button data-k="ok" class="mod-cta">Apply</button></div>`;
		(box.querySelector(".docx-dialog-sub") as HTMLElement).textContent = sectionLabel;
		const q = <T extends HTMLElement>(k: string) => box.querySelector(`[data-k="${k}"]`) as T;
		const paper = q<HTMLSelectElement>("paper");
		const match = PAPERS.find((p) => Math.abs(p.w - v.w) < 20 && Math.abs(p.h - v.h) < 20);
		paper.value = match ? match.name : "custom";
		// inputs remember the exact twips they were filled from, so 8.27 in stays 11906 twips
		const put = (k: string, tw: number) => { const i = q<HTMLInputElement>(k); i.value = fmt(tw); i.dataset.tw = String(tw); };
		put("w", v.w); put("h", v.h);
		q<HTMLInputElement>(v.landscape ? "landscape" : "portrait").checked = true;
		for (const k of ["top", "bottom", "left", "right"] as const) put(k, v[k]);
		q<HTMLInputElement>("cols").value = String(v.cols); put("space", v.space);
		paper.addEventListener("change", () => {
			const p = PAPERS.find((x) => x.name === paper.value);
			if (p) { put("w", p.w); put("h", p.h); }
		});
		for (const k of ["w", "h"]) q<HTMLInputElement>(k).addEventListener("input", () => { paper.value = "custom"; });
		const close = (val: SetupValues | null) => { back.remove(); resolve(val); };
		const read = (k: string, dflt: number) => {
			const i = q<HTMLInputElement>(k);
			if (i.dataset.tw && i.value === fmt(parseFloat(i.dataset.tw))) return parseFloat(i.dataset.tw);
			const n = parseFloat(i.value); return isNaN(n) ? dflt : n * IN;
		};
		q("cancel").addEventListener("click", () => close(null));
		back.addEventListener("mousedown", (e) => { if (e.target === back) close(null); });
		box.addEventListener("keydown", (e) => { if (e.key === "Escape") { e.stopPropagation(); close(null); } if (e.key === "Enter") { e.preventDefault(); q("ok").click(); } });
		q("ok").addEventListener("click", () => {
			const out: SetupValues = {
				w: Math.max(1440, read("w", v.w)), h: Math.max(1440, read("h", v.h)), landscape: q<HTMLInputElement>("landscape").checked,
				top: read("top", v.top), bottom: read("bottom", v.bottom), left: read("left", v.left), right: read("right", v.right),
				cols: Math.max(1, Math.min(6, Math.round(parseFloat(q<HTMLInputElement>("cols").value) || 1))), space: read("space", v.space),
			};
			const pw = Math.min(out.w, out.h), ph = Math.max(out.w, out.h);
			out.w = pw; out.h = ph;
			close(out);
		});
		back.appendChild(box);
		host.appendChild(back);
		paper.focus();
	});
}
