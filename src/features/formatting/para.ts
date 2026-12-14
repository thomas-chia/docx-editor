/*
 * Paragraph formatting as paragraph overrides: left indent, line spacing, spacing
 * before / after. Each merges its attributes into the existing w:ind / w:spacing.
 * Also: Enter at the end of a paragraph whose style has w:next starts the next style.
 */
import { PPR_ORDER, paraOverrides, wKid, wAttr } from "../../engine";
import type { DocxEditor } from "../../editor";
import { mergeAttrs, editableParas, isListPara, atParaEnd, paraOf, caretToStart, refreshUi } from "./common";
import { changeLevel } from "./lists";

paraOverrides.push(
	{
		key: "find",
		props: (para, _run, v) => { para.left = parseInt(v, 10) || 0; },
		xml: (doc, pPr, v) => {
			const ind = wKid(pPr, "ind");
			const useStart = !!ind && wAttr(ind, "start") !== null && wAttr(ind, "left") === null;
			mergeAttrs(doc.xml, pPr, "ind", PPR_ORDER, useStart ? { start: v } : { left: v });
		},
	},
	{
		key: "fline",
		props: (para, _run, v) => { const [rule, n] = v.split(":"); para.line = parseInt(n, 10); para.lineRule = rule; },
		xml: (doc, pPr, v) => { const [rule, n] = v.split(":"); mergeAttrs(doc.xml, pPr, "spacing", PPR_ORDER, { line: n, lineRule: rule }); },
	},
	{
		key: "fbefore",
		props: (para, _run, v) => { para.before = parseInt(v, 10) || 0; },
		xml: (doc, pPr, v) => { mergeAttrs(doc.xml, pPr, "spacing", PPR_ORDER, { before: v, beforeLines: null, beforeAutospacing: null }); },
	},
	{
		key: "fafter",
		props: (para, _run, v) => { para.after = parseInt(v, 10) || 0; },
		xml: (doc, pPr, v) => { mergeAttrs(doc.xml, pPr, "spacing", PPR_ORDER, { after: v, afterLines: null, afterAutospacing: null }); },
	},
);

function resolved(ed: DocxEditor, p: HTMLElement) {
	const x = p.dataset.pid ? ed.doc.nodes.get(p.dataset.pid) ?? null : null;
	return ed.doc.resolvePara(x, p.dataset).para;
}

/** Sets a paragraph override on the selected paragraphs. `value` may depend on the paragraph. */
export function setPara(ed: DocxEditor, key: string, value: string | ((p: HTMLElement) => string | null)): boolean {
	if (!ed.editing) return false;
	const paras = editableParas(ed, ed.currentRange());
	if (!paras.length) return false;
	ed.record("para", true);
	for (const p of paras) {
		const v = typeof value === "function" ? value(p) : value;
		if (v === null) continue;
		p.dataset[key] = v;
		ed.doc.refreshParagraph(p);
	}
	ed.changed();
	refreshUi(ed);
	return true;
}

export function indent(ed: DocxEditor, dir: 1 | -1): boolean {
	if (!ed.editing) return false;
	const paras = editableParas(ed, ed.currentRange());
	if (!paras.length) return false;
	const lists = paras.filter(isListPara);
	if (lists.length === paras.length) return changeLevel(ed, dir, lists);
	return setPara(ed, "find", (p) => {
		if (isListPara(p)) return null;
		const cur = resolved(ed, p).left ?? 0;
		const step = 720;
		const nv = dir > 0 ? (Math.floor(cur / step) + 1) * step : Math.max(0, Math.ceil(cur / step) - 1) * step;
		return String(nv);
	});
}

export const LINE_OPTIONS: [string, string][] = [["1.0", "auto:240"], ["1.15", "auto:276"], ["1.5", "auto:360"], ["2.0", "auto:480"]];

export function lineOf(ed: DocxEditor, p: HTMLElement | null): string | null {
	if (!p) return null;
	const pa = resolved(ed, p);
	return pa.line ? `${pa.lineRule ?? "auto"}:${pa.line}` : "auto:240";
}

export function paraProps(ed: DocxEditor, p: HTMLElement) {
	return resolved(ed, p);
}

/** Enter at the very end of a paragraph whose style names a different w:next style. */
export function nextStyleEnter(ed: DocxEditor, e: KeyboardEvent): boolean {
	if (e.key !== "Enter" || e.shiftKey || e.altKey || e.ctrlKey || e.metaKey || ed.composing || e.isComposing) return false;
	const r = ed.currentRange();
	if (!r || !r.collapsed) return false;
	const p = paraOf(r.startContainer);
	if (!p || !ed.body.contains(p) || isListPara(p)) return false;
	const doc = ed.doc;
	const style = doc.currentStyle(p);
	const el = style ? doc.styles.map.get(style) : undefined;
	const next = wAttr(wKid(el ?? null, "next"), "val");
	if (!next || next === style || !doc.styles.map.has(next)) return false;
	if (!atParaEnd(p, r)) return false;
	e.preventDefault(); e.stopPropagation();
	ed.record("break", true);
	const np = doc.h("p");
	np.dataset.fstyle = next;
	const br = doc.h("br"); br.dataset.filler = "";
	np.appendChild(br);
	p.parentNode!.insertBefore(np, p.nextSibling);
	doc.refreshParagraph(np);
	caretToStart(ed, np);
	doc.renumber(ed.body);
	ed.changed();
	ed.updateToolbarState();
	refreshUi(ed);
	return true;
}
