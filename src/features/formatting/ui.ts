/*
 * Toolbar groups, menus, dialogs and keyboard shortcuts for the formatting area.
 *   Home tab: font, size (typed or picked), grow / shrink; superscript and subscript beside
 *   bold..strike; text color, highlight, more (small caps, all caps...); bullets, numbering,
 *   outdent, indent, spacing menu; a styles menu beside the style box.
 *   Insert tab: page break. Layout tab: breaks and styles menu.
 */
import { HIGHLIGHT } from "../../engine";
import { editorFeatures, DocxEditor } from "../../editor";
import { openMenu, closeMenu, MenuItem, charAtCaret, isCjkChar, paraOf, isListPara, isEmptyPara, atParaStart, editableParas, focusHost, ptLabel } from "./common";
import { COMMON_FONTS, fontInfo, isCjkFont, caretProps, setFont, setSize, stepSize, setRun, toggleVert, toggleFlag, pendingInput } from "./runs";
import { toggleList, changeLevel, endList, kindOf } from "./lists";
import { indent, setPara, LINE_OPTIONS, lineOf, paraProps, nextStyleEnter } from "./para";
import { insertPageBreak, insertSectionBreak, removeSectionBreak, hasSectionBreak, markSections } from "./breaks";
import { styleSnapshotter, modifyStyle, newStyleFromSelection, styleProps, styleState, StyleProps } from "./styledefs";

const COLORS = [
	"000000", "262626", "404040", "595959", "7F7F7F", "A6A6A6", "BFBFBF", "D9D9D9", "F2F2F2", "FFFFFF",
	"C00000", "FF0000", "FFC000", "FFFF00", "92D050", "00B050", "00B0F0", "0070C0", "002060", "7030A0",
	"1F3864", "2E74B5", "843C0C", "C55A11", "BF8F00", "538135", "385723", "1F4E79", "7B2C83", "833C0B",
];
const HL_NAMES = ["yellow", "green", "cyan", "magenta", "blue", "red", "darkBlue", "darkCyan", "darkGreen", "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray", "black", "white"];
const HL_LABEL: Record<string, string> = { yellow: "Yellow", green: "Bright green", cyan: "Turquoise", magenta: "Pink", blue: "Blue", red: "Red", darkBlue: "Dark blue", darkCyan: "Teal", darkGreen: "Green", darkMagenta: "Violet", darkRed: "Dark red", darkYellow: "Dark yellow", darkGray: "Gray 50%", lightGray: "Gray 25%", black: "Black", white: "White" };
const SIZE_VALUES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

function fontLabel(name: string): string {
	return COMMON_FONTS.find(([v]) => v === name)?.[1] ?? name;
}

editorFeatures.push({
	name: "formatting",
	attach(ed: DocxEditor) {
		const d = ed.root.ownerDocument;
		const doc = ed.doc;
		const keep = (r: Range | null) => (r ? r.cloneRange() : null);
		/** Restores the editor selection (after a toolbar control took focus). */
		const back = (r: Range | null) => {
			if (!r) return;
			focusHost(ed, r.startContainer);
			ed.select(r);
			ed.lastRange = r.cloneRange();
		};

		// ------------------------------------------------ character group
		const g1 = ed.group("docx-edit-only fmt-char", { tab: "home", order: 10 });
		const fontSel = d.createElement("select");
		fontSel.className = "fmt-font dropdown";
		fontSel.title = "Font";
		const fillFonts = () => {
			fontSel.innerHTML = "";
			const info = fontInfo(doc);
			const seen = new Set<string>();
			const add = (label: string, names: string[]) => {
				const og = d.createElement("optgroup");
				og.label = label;
				for (const n of names) {
					if (seen.has(n)) continue;
					seen.add(n);
					const o = d.createElement("option");
					o.value = n; o.textContent = fontLabel(n);
					o.style.fontFamily = `"${n}"`;
					og.appendChild(o);
				}
				if (og.children.length) fontSel.appendChild(og);
			};
			add("Theme", info.theme);
			add("This document", info.used);
			add("Common", COMMON_FONTS.map(([v]) => v));
		};
		fillFonts();
		let fontRange: Range | null = null;
		fontSel.addEventListener("mousedown", () => { fillFonts(); refresh(); fontRange = keep(ed.currentRange()); });
		fontSel.addEventListener("focus", () => { fontRange = fontRange ?? keep(ed.currentRange()); });
		fontSel.addEventListener("change", () => {
			back(fontRange ?? ed.lastRange);
			setFont(ed, fontSel.value);
			fontRange = null;
		});
		g1.appendChild(fontSel);

		const sizeIn = d.createElement("input");
		sizeIn.type = "text";
		sizeIn.className = "fmt-size";
		sizeIn.title = "Font size (Mod+Shift+. larger, Mod+Shift+, smaller)";
		sizeIn.inputMode = "decimal";
		let sizeRange: Range | null = null;
		sizeIn.addEventListener("focus", () => { sizeRange = keep(ed.lastRange); sizeIn.select(); });
		const applySize = () => {
			const v = parseFloat(sizeIn.value);
			const r = sizeRange ?? ed.lastRange;
			sizeRange = null;
			back(r);
			if (v > 0) setSize(ed, v); else refresh();
		};
		sizeIn.addEventListener("keydown", (e) => {
			if (e.key === "Enter") { e.preventDefault(); e.stopPropagation(); applySize(); }
			else if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); const r = sizeRange; sizeRange = null; back(r); refresh(); }
		});
		sizeIn.addEventListener("change", () => { if (sizeRange) applySize(); });
		g1.appendChild(sizeIn);
		const sizeBtn = ed.button("fmt-size-menu", "chevron-down", "Font sizes", () => {
			const cur = caretProps(ed).sz;
			openMenu(ed, sizeBtn, SIZE_VALUES.map((s) => ({ label: String(s), checked: cur === s, action: () => setSize(ed, s) })), "fmt-size-menu");
		}, g1);
		sizeBtn.classList.add("fmt-narrow");
		ed.button("fmt-grow", "docx-grow-font", "Grow font (Mod+Shift+.)", () => stepSize(ed, 1), g1);
		ed.button("fmt-shrink", "docx-shrink-font", "Shrink font (Mod+Shift+,)", () => stepSize(ed, -1), g1);
		// superscript and subscript sit with bold, italic, underline and strikethrough
		const gBius = ed.btn.s?.parentElement ?? g1;
		ed.button("fmt-super", "superscript", "Superscript (Mod+Shift+=)", () => toggleVert(ed, "super"), gBius);
		ed.button("fmt-sub", "subscript", "Subscript (Mod+=)", () => toggleVert(ed, "sub"), gBius);
		const g1b = ed.group("docx-edit-only fmt-char fmt-color-group", { tab: "home", order: 30 });

		const colorBtn = ed.button("fmt-color", "baseline", "Text color", () => {
			const cur = caretProps(ed).color?.replace("#", "").toUpperCase();
			const pick = d.createElement("label");
			pick.className = "fmt-item fmt-more-color";
			const inp = d.createElement("input");
			inp.type = "color";
			inp.value = "#" + (cur && /^[0-9A-F]{6}$/.test(cur) ? cur : "000000");
			const r0 = keep(ed.lastRange);
			inp.addEventListener("change", () => { closeMenu(); back(r0); setRun(ed, "fcolor", inp.value.slice(1).toUpperCase()); });
			pick.append(inp, d.createTextNode(" More colors"));
			openMenu(ed, colorBtn, [
				{ label: "Automatic", swatch: "#000000", action: () => setRun(ed, "fcolor", "auto") },
				{ grid: COLORS.map((c) => ({ label: "#" + c, swatch: "#" + c, checked: cur === c, action: () => setRun(ed, "fcolor", c) })), cols: 10 },
				{ label: "", el: pick },
			], "fmt-color-menu");
		}, g1b);
		const colorBar = d.createElement("span");
		colorBar.className = "fmt-bar";
		colorBtn.appendChild(colorBar);

		const hlBtn = ed.button("fmt-highlight", "highlighter", "Highlight", () => {
			openMenu(ed, hlBtn, [
				{ grid: HL_NAMES.map((n) => ({ label: HL_LABEL[n], swatch: HIGHLIGHT[n], action: () => setRun(ed, "fhl", n), cls: "fmt-hl-" + n })), cols: 8 },
				{ label: "No highlight", action: () => setRun(ed, "fhl", "none") },
			], "fmt-hl-menu");
		}, g1b);
		const hlBar = d.createElement("span");
		hlBar.className = "fmt-bar";
		hlBtn.appendChild(hlBar);

		const moreBtn = ed.button("fmt-more", "case-sensitive", "More text formatting", () => {
			const e = caretProps(ed);
			openMenu(ed, moreBtn, [
				{ label: "Superscript  (Mod+Shift+=)", checked: e.vert === "super", action: () => toggleVert(ed, "super") },
				{ label: "Subscript  (Mod+=)", checked: e.vert === "sub", action: () => toggleVert(ed, "sub") },
				{ label: "Small caps", checked: !!e.smallCaps, action: () => toggleFlag(ed, "fsc") },
				{ label: "All caps", checked: !!e.caps, action: () => toggleFlag(ed, "fcaps") },
				"sep",
				{ label: "Grow font  (Mod+Shift+.)", action: () => stepSize(ed, 1) },
				{ label: "Shrink font  (Mod+Shift+,)", action: () => stepSize(ed, -1) },
			], "fmt-more-menu");
		}, g1b);

		// ------------------------------------------------ paragraph group
		const g2 = ed.group("docx-edit-only fmt-para", { tab: "home", order: 50 });
		ed.button("fmt-bullets", "list", "Bullets", () => toggleList(ed, "bullet"), g2);
		ed.button("fmt-numbering", "list-ordered", "Numbering", () => toggleList(ed, "decimal"), g2);
		ed.button("fmt-outdent", "docx-outdent", "Decrease indent (Shift+Tab in lists)", () => indent(ed, -1), g2);
		ed.button("fmt-indent", "docx-indent", "Increase indent (Tab in lists)", () => indent(ed, 1), g2);
		const spBtn = ed.button("fmt-spacing", "arrow-up-down", "Line and paragraph spacing", () => {
			const r = ed.currentRange();
			const p = r ? paraOf(r.startContainer) : null;
			const cur = lineOf(ed, p);
			const pa = p ? paraProps(ed, p) : null;
			const exact = d.createElement("div");
			exact.className = "fmt-item fmt-exact";
			const ex = d.createElement("input");
			ex.type = "text"; ex.className = "fmt-exact-in"; ex.size = 4;
			ex.value = cur?.startsWith("exact:") ? ptLabel(parseInt(cur.slice(6), 10)) : "12";
			const r0 = keep(r);
			const applyExact = () => { const v = parseFloat(ex.value); closeMenu(); back(r0); if (v > 0) setPara(ed, "fline", "exact:" + Math.round(v * 20)); };
			ex.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Enter") { e.preventDefault(); applyExact(); } });
			const ok = d.createElement("button");
			ok.type = "button"; ok.textContent = "Set"; ok.className = "fmt-exact-ok";
			ok.addEventListener("click", (e) => { e.preventDefault(); applyExact(); });
			exact.append(d.createTextNode("Exactly "), ex, d.createTextNode(" pt "), ok);
			const pts = [0, 6, 12, 18];
			openMenu(ed, spBtn, [
				{ heading: "Line spacing" },
				...LINE_OPTIONS.map(([label, v]) => ({ label, checked: cur === v, action: () => setPara(ed, "fline", v) })),
				{ label: "", el: exact },
				"sep",
				{ heading: "Space before" },
				...pts.map((n) => ({ label: `Before: ${n} pt`, checked: pa ? (pa.before ?? 0) === n * 20 : false, action: () => setPara(ed, "fbefore", String(n * 20)) })),
				{ heading: "Space after" },
				...pts.map((n) => ({ label: `After: ${n} pt`, checked: pa ? (pa.after ?? 0) === n * 20 : false, action: () => setPara(ed, "fafter", String(n * 20)) })),
				"sep",
				{ label: "Remove space after paragraph", action: () => setPara(ed, "fafter", "0") },
			], "fmt-spacing-menu");
		}, g2);
		const gBreaks = ed.group("docx-edit-only fmt-breaks-group", { tab: "layout", order: 20 });
		const brBtn = ed.button("fmt-breaks", "separator-horizontal", "Breaks and styles", () => {
			const r = ed.currentRange();
			const p = r ? paraOf(r.startContainer) : null;
			const items: (MenuItem | "sep")[] = [
				{ label: "Page break  (Mod+Enter)", action: () => insertPageBreak(ed) },
				{ label: "Section break: next page", action: () => insertSectionBreak(ed, "nextPage") },
				{ label: "Section break: continuous", action: () => insertSectionBreak(ed, "continuous") },
			];
			if (hasSectionBreak(ed, p)) items.push({ label: "Remove section break", action: () => removeSectionBreak(ed) });
			items.push("sep", { label: "Modify style…", action: () => styleDialog(ed, "modify") });
			items.push({ label: "New style from selection…", action: () => styleDialog(ed, "new") });
			openMenu(ed, brBtn, items, "fmt-breaks-menu");
		}, gBreaks);
		ed.button("fmt-pagebreak", "docx-page-break", "Page break (Mod+Enter)", () => insertPageBreak(ed),
			ed.group("docx-edit-only fmt-pages-group", { tab: "insert", order: 50 }));
		// styles menu beside the style box
		const stBtn = ed.button("fmt-styles", "pilcrow", "Modify or create styles", () => {
			openMenu(ed, stBtn, [
				{ label: "Modify style…", action: () => styleDialog(ed, "modify") },
				{ label: "New style from selection…", action: () => styleDialog(ed, "new") },
			], "fmt-styles-menu");
		}, ed.styleSelect?.parentElement ?? g2);

		// ------------------------------------------------ reflect the caret
		const refresh = () => {
			const r = ed.currentRange();
			if (!r || !ed.body.contains(r.startContainer)) return;
			const eff = caretProps(ed);
			const cjk = isCjkChar(charAtCaret(r));
			const f = cjk ? eff.eaFont ?? eff.font : eff.font ?? eff.eaFont;
			if (f) {
				if (![...fontSel.options].some((o) => o.value === f)) {
					const o = d.createElement("option");
					o.value = f; o.textContent = fontLabel(f);
					fontSel.insertBefore(o, fontSel.firstChild);
				}
				if (d.activeElement !== fontSel) fontSel.value = f;
			}
			fontSel.title = "Font" + (eff.font ? "\nLatin: " + eff.font : "") + (eff.eaFont ? "\nEast Asian: " + eff.eaFont : "");
			if (d.activeElement !== sizeIn) sizeIn.value = eff.sz ? String(eff.sz) : "";
			colorBar.style.background = eff.color || "#000000";
			hlBar.style.background = eff.highlight || "transparent";
			const p = paraOf(r.startContainer);
			const k = p ? kindOf(doc, p) : null;
			ed.btn["fmt-bullets"].classList.toggle("is-active", k === "bullet");
			ed.btn["fmt-numbering"].classList.toggle("is-active", k === "decimal");
			ed.btn["fmt-super"].classList.toggle("is-active", eff.vert === "super");
			ed.btn["fmt-sub"].classList.toggle("is-active", eff.vert === "sub");
		};
		doc.ext.fmtRefresh = refresh;
		ed.on(d, "selectionchange", () => refresh());
		ed.changeListeners.push(() => { markSections(doc, ed.body); refresh(); });
		ed.snapshotters.push(styleSnapshotter(ed));
		ed.beforeInputHandlers.push((e) => pendingInput(ed, e));
		// list numbers follow paragraph splits and joins at once
		ed.on(ed.body, "input", (e) => {
			const t = (e as InputEvent).inputType ?? "";
			if (t === "insertParagraph" || t.startsWith("delete") || t.startsWith("insertFrom")) doc.renumber(ed.body);
		});

		// ------------------------------------------------ keyboard
		ed.keyHandlers.push((e) => {
			if (!ed.editing || !ed.body.contains(e.target as Node) || e.isComposing || ed.composing) return false;
			const mod = ed.mod(e);
			const stop = () => { e.preventDefault(); e.stopPropagation(); return true; };
			if (mod && !e.altKey) {
				const c = e.code, k = e.key;
				if (e.shiftKey && (c === "Period" || k === ">")) { stepSize(ed, 1); return stop(); }
				if (e.shiftKey && (c === "Comma" || k === "<")) { stepSize(ed, -1); return stop(); }
				if (e.shiftKey && (c === "Equal" || k === "+")) { toggleVert(ed, "super"); return stop(); }
				if (!e.shiftKey && (c === "Equal" || k === "=")) { toggleVert(ed, "sub"); return stop(); }
				if (!e.shiftKey && k === "Enter") { insertPageBreak(ed); return stop(); }
				return false;
			}
			if (e.ctrlKey || e.metaKey || e.altKey) return false;
			const r = ed.currentRange();
			if (!r) return false;
			const p = paraOf(r.startContainer);
			if (e.key === "Tab") {
				const paras = editableParas(ed, r);
				if (paras.some(isListPara)) { changeLevel(ed, e.shiftKey ? -1 : 1, paras); return stop(); }
				return false;
			}
			if (e.key === "Enter" && !e.shiftKey) {
				if (r.collapsed && p && isListPara(p) && isEmptyPara(p)) { endList(ed, p); return stop(); }
				return nextStyleEnter(ed, e);
			}
			if (e.key === "Backspace" && !e.shiftKey) {
				if (r.collapsed && p && isListPara(p) && atParaStart(p, r)) { endList(ed, p); return stop(); }
			}
			return false;
		});
		refresh();
		return () => { closeMenu(); d.querySelectorAll(".fmt-modal").forEach((m) => m.remove()); doc.ext.fmtRefresh = undefined; };
	},
});

// ---------------------------------------------------------------- style dialog

function styleDialog(ed: DocxEditor, mode: "modify" | "new"): void {
	const doc = ed.doc;
	const d = ed.root.ownerDocument;
	if (!styleState(doc)?.xml) return;
	const range = ed.currentRange()?.cloneRange() ?? null;
	const p = range ? paraOf(range.startContainer) : null;
	const curStyle = doc.currentStyle(p) ?? doc.styles.defaultPara ?? "";
	const bg = d.createElement("div");
	bg.className = "fmt-modal";
	const box = d.createElement("div");
	box.className = "fmt-dialog";
	bg.appendChild(box);
	const title = d.createElement("div");
	title.className = "fmt-dialog-title";
	title.textContent = mode === "modify" ? "Modify style" : "New style from selection";
	box.appendChild(title);
	const form = d.createElement("div");
	form.className = "fmt-form";
	box.appendChild(form);
	const row = (label: string, ...els: HTMLElement[]) => {
		const l = d.createElement("label");
		l.className = "fmt-row";
		const s = d.createElement("span");
		s.textContent = label;
		l.append(s, ...els);
		form.appendChild(l);
	};
	const input = (field: string, type = "text") => { const i = d.createElement("input"); i.type = type; i.dataset.field = field; return i; };
	const select = (field: string, opts: [string, string][]) => {
		const s = d.createElement("select");
		s.dataset.field = field;
		s.className = "dropdown";
		for (const [v, l] of opts) { const o = d.createElement("option"); o.value = v; o.textContent = l; s.appendChild(o); }
		return s;
	};
	const info = fontInfo(doc);
	const allFonts = [...new Set([...info.theme, ...info.used, ...COMMON_FONTS.map(([v]) => v)])];
	const latinFonts = allFonts.filter((f) => !isCjkFont(doc, f));
	const eaFonts = allFonts.filter((f) => isCjkFont(doc, f));

	let styleSel: HTMLSelectElement | null = null;
	let nameIn: HTMLInputElement | null = null;
	if (mode === "modify") {
		const ids = doc.paragraphStyles().map((s) => [s.id, s.name] as [string, string]);
		if (curStyle && !ids.some(([i]) => i === curStyle)) ids.unshift([curStyle, doc.styles.name(curStyle)]);
		styleSel = select("style", ids);
		styleSel.value = curStyle;
		row("Style", styleSel);
	} else {
		nameIn = input("name");
		nameIn.placeholder = "Style name";
		row("Name", nameIn);
	}
	const font = select("font", [["", "(not set)"], ...latinFonts.map((f) => [f, fontLabel(f)] as [string, string])]);
	const ea = select("eaFont", [["", "(not set)"], ...eaFonts.map((f) => [f, fontLabel(f)] as [string, string])]);
	const size = input("size"); size.size = 5;
	const bold = input("bold", "checkbox");
	const ital = input("italic", "checkbox");
	const color = input("color", "color");
	const auto = input("auto", "checkbox");
	const jc = select("jc", [["left", "Left"], ["center", "Center"], ["right", "Right"], ["both", "Justify"]]);
	const before = input("before"); before.size = 5;
	const after = input("after"); after.size = 5;
	const line = select("line", [...LINE_OPTIONS.map(([l, v]) => [v, l] as [string, string]), ["exact", "Exactly"]]);
	const exact = input("exact"); exact.size = 5;
	row("Latin font", font);
	row("East Asian font", ea);
	row("Size (pt)", size);
	const bi = d.createElement("span");
	bi.className = "fmt-inline";
	const lab = (el: HTMLElement, t: string) => { const l = d.createElement("label"); l.append(el, d.createTextNode(" " + t)); return l; };
	bi.append(lab(bold, "Bold"), lab(ital, "Italic"));
	row("Font style", bi);
	const cc = d.createElement("span");
	cc.className = "fmt-inline";
	cc.append(color, lab(auto, "Automatic"));
	row("Color", cc);
	row("Alignment", jc);
	row("Space before (pt)", before);
	row("Space after (pt)", after);
	const ls = d.createElement("span");
	ls.className = "fmt-inline";
	ls.append(line, exact, d.createTextNode(" pt"));
	row("Line spacing", ls);

	let initial: Record<string, string | boolean> = {};
	const read = (): Record<string, string | boolean> => ({
		font: font.value, eaFont: ea.value, size: size.value.trim(), bold: bold.checked, italic: ital.checked,
		color: auto.checked ? "auto" : color.value.slice(1).toUpperCase(), jc: jc.value, before: before.value.trim(), after: after.value.trim(),
		line: line.value === "exact" ? "exact:" + Math.round((parseFloat(exact.value) || 12) * 20) : line.value,
	});
	const load = (id: string) => {
		const { run, para } = styleProps(doc, id);
		const setSel = (s: HTMLSelectElement, v: string | undefined) => {
			if (v && ![...s.options].some((o) => o.value === v)) { const o = d.createElement("option"); o.value = v; o.textContent = fontLabel(v); s.appendChild(o); }
			s.value = v ?? "";
		};
		setSel(font, run.font);
		setSel(ea, run.eaFont);
		size.value = run.sz ? String(run.sz) : "";
		bold.checked = !!run.b; ital.checked = !!run.i;
		auto.checked = !run.color;
		color.value = run.color && /^#[0-9a-fA-F]{6}$/.test(run.color) ? run.color.toLowerCase() : "#000000";
		jc.value = para.jc === "center" || para.jc === "right" || para.jc === "both" ? para.jc : "left";
		before.value = ptLabel(para.before ?? 0);
		after.value = ptLabel(para.after ?? 0);
		const lv = `${para.lineRule ?? "auto"}:${para.line ?? 240}`;
		if (LINE_OPTIONS.some(([, v]) => v === lv)) { line.value = lv; exact.value = ""; }
		else if (para.lineRule === "exact" || para.lineRule === "atLeast") { line.value = "exact"; exact.value = ptLabel(para.line ?? 240); }
		else line.value = "auto:240";
		initial = read();
	};
	const loadFromSelection = () => {
		load(curStyle);
		// a new style starts from what the caret shows
		const eff = caretProps(ed);
		if (eff.font) { if (![...font.options].some((o) => o.value === eff.font)) font.appendChild(new Option(eff.font, eff.font)); font.value = eff.font; }
		if (eff.eaFont) { if (![...ea.options].some((o) => o.value === eff.eaFont)) ea.appendChild(new Option(eff.eaFont, eff.eaFont)); ea.value = eff.eaFont; }
		if (eff.sz) size.value = String(eff.sz);
		bold.checked = !!eff.b; ital.checked = !!eff.i;
		if (eff.color && /^#[0-9a-fA-F]{6}$/.test(eff.color)) { color.value = eff.color.toLowerCase(); auto.checked = false; }
		if (p) {
			const pa = paraProps(ed, p);
			if (pa.jc) jc.value = ["center", "right", "both"].includes(pa.jc) ? pa.jc : "left";
			before.value = ptLabel(pa.before ?? 0);
			after.value = ptLabel(pa.after ?? 0);
			const lv = `${pa.lineRule ?? "auto"}:${pa.line ?? 240}`;
			if (LINE_OPTIONS.some(([, v]) => v === lv)) line.value = lv;
			else if (pa.lineRule === "exact" || pa.lineRule === "atLeast") { line.value = "exact"; exact.value = ptLabel(pa.line ?? 240); }
		}
	};
	if (mode === "modify") load(curStyle); else loadFromSelection();
	styleSel?.addEventListener("change", () => load(styleSel!.value));
	color.addEventListener("input", () => { auto.checked = false; });

	const btns = d.createElement("div");
	btns.className = "fmt-dialog-buttons";
	const cancel = d.createElement("button");
	cancel.type = "button"; cancel.textContent = "Cancel"; cancel.dataset.field = "cancel";
	const ok = d.createElement("button");
	ok.type = "button"; ok.textContent = mode === "modify" ? "Apply" : "Create"; ok.className = "mod-cta"; ok.dataset.field = "ok";
	const msg = d.createElement("div");
	msg.className = "fmt-dialog-msg";
	btns.append(msg, cancel, ok);
	box.appendChild(btns);
	const close = () => {
		bg.remove();
		if (range) { focusHost(ed, range.startContainer); ed.select(range); ed.lastRange = range.cloneRange(); }
	};
	const submit = () => {
		const now = read();
		const changes: StyleProps = {};
		const diff = (k: string) => mode === "new" || now[k] !== initial[k];
		if (diff("font") && now.font) changes.font = now.font as string;
		if (diff("eaFont") && now.eaFont) changes.eaFont = now.eaFont as string;
		if (diff("size")) { const v = parseFloat(now.size as string); if (v > 0) changes.sz = v; }
		if (diff("bold")) changes.b = now.bold as boolean;
		if (diff("italic")) changes.i = now.italic as boolean;
		if (diff("color")) changes.color = now.color as string;
		if (diff("jc")) changes.jc = now.jc as string;
		if (diff("before")) { const v = parseFloat(now.before as string); if (v >= 0) changes.before = v * 20; }
		if (diff("after")) { const v = parseFloat(now.after as string); if (v >= 0) changes.after = v * 20; }
		if (diff("line")) changes.line = now.line as string;
		if (mode === "modify") {
			close();
			modifyStyle(ed, styleSel!.value, changes);
		} else {
			const name = nameIn!.value.trim();
			if (!name) { msg.textContent = "Enter a name."; return; }
			close();
			if (!newStyleFromSelection(ed, name, changes)) { ed.setStatus("A style with that name exists", "error"); }
		}
	};
	cancel.addEventListener("click", close);
	ok.addEventListener("click", submit);
	bg.addEventListener("mousedown", (e) => { if (e.target === bg) close(); });
	box.addEventListener("keydown", (e) => {
		e.stopPropagation();
		if (e.key === "Escape") { e.preventDefault(); close(); }
		else if (e.key === "Enter" && (e.target as HTMLElement).tagName !== "SELECT") { e.preventDefault(); submit(); }
	});
	ed.root.appendChild(bg);
	(nameIn ?? styleSel)?.focus();
}
