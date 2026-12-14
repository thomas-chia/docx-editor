/*
 * Insert symbol popover: a searchable grid of common symbols with a recently used row.
 * Inserting goes through insertText at the saved caret, as one undo step.
 */
import type { DocxEditor } from "../../editor";
import { toolsOf } from "./common";

type Sym = [string, string]; // [char, name]
export const SYMBOLS: { group: string; items: Sym[] }[] = [
	{ group: "Legal and marks", items: [["©", "copyright"], ["®", "registered"], ["™", "trademark"], ["℠", "service mark"], ["§", "section"], ["¶", "paragraph pilcrow"], ["†", "dagger"], ["‡", "double dagger"], ["※", "reference mark"], ["№", "numero number"], ["℗", "sound recording copyright"], ["‰", "per mille"]] },
	{ group: "Punctuation", items: [["–", "en dash"], ["—", "em dash"], ["…", "ellipsis"], ["‘", "left single quote"], ["’", "right single quote apostrophe"], ["“", "left double quote"], ["”", "right double quote"], ["«", "left guillemet"], ["»", "right guillemet"], ["‹", "left single guillemet"], ["›", "right single guillemet"], ["¡", "inverted exclamation"], ["¿", "inverted question"], ["·", "middle dot"], [" ", "non breaking space nbsp"], ["‑", "non breaking hyphen"]] },
	{ group: "Math", items: [["±", "plus minus"], ["×", "multiply times"], ["÷", "divide"], ["≤", "less or equal"], ["≥", "greater or equal"], ["≠", "not equal"], ["≈", "approximately equal"], ["≡", "identical"], ["∞", "infinity"], ["°", "degree"], ["µ", "micro"], ["√", "square root"], ["∑", "sum sigma"], ["∏", "product"], ["∫", "integral"], ["∂", "partial"], ["∆", "increment delta"], ["∈", "element of"], ["∩", "intersection"], ["∪", "union"], ["⊂", "subset"], ["∀", "for all"], ["∃", "exists"], ["¬", "not"], ["′", "prime minute"], ["″", "double prime second"], ["½", "one half"], ["⅓", "one third"], ["¼", "one quarter"], ["¾", "three quarters"], ["²", "superscript two squared"], ["³", "superscript three cubed"], ["¹", "superscript one"], ["‰", "per mille"]] },
	{ group: "Currency", items: [["€", "euro"], ["£", "pound sterling"], ["¥", "yen yuan renminbi"], ["¢", "cent"], ["₹", "rupee"], ["₩", "won"], ["₽", "ruble"], ["₺", "lira"], ["₫", "dong"], ["₦", "naira"], ["₱", "peso"], ["฿", "baht"], ["₿", "bitcoin"], ["¤", "currency sign"], ["元", "yuan character"]] },
	{ group: "Arrows", items: [["←", "left arrow"], ["→", "right arrow"], ["↑", "up arrow"], ["↓", "down arrow"], ["↔", "left right arrow"], ["↕", "up down arrow"], ["⇐", "double left arrow"], ["⇒", "double right arrow implies"], ["⇔", "double left right arrow iff"], ["↵", "return arrow"], ["➔", "heavy right arrow"], ["▶", "right triangle"], ["◀", "left triangle"], ["▲", "up triangle"], ["▼", "down triangle"]] },
	{ group: "Greek", items: [["α", "alpha"], ["β", "beta"], ["γ", "gamma"], ["δ", "delta"], ["ε", "epsilon"], ["ζ", "zeta"], ["η", "eta"], ["θ", "theta"], ["λ", "lambda"], ["μ", "mu"], ["π", "pi"], ["ρ", "rho"], ["σ", "sigma"], ["τ", "tau"], ["φ", "phi"], ["χ", "chi"], ["ψ", "psi"], ["ω", "omega"], ["Γ", "capital gamma"], ["Δ", "capital delta"], ["Θ", "capital theta"], ["Λ", "capital lambda"], ["Π", "capital pi"], ["Σ", "capital sigma"], ["Φ", "capital phi"], ["Ψ", "capital psi"], ["Ω", "capital omega ohm"]] },
	{ group: "Checks and bullets", items: [["✓", "check mark tick"], ["✔", "heavy check mark"], ["✗", "ballot x cross"], ["✘", "heavy ballot x"], ["☐", "ballot box empty checkbox"], ["☑", "ballot box with check"], ["☒", "ballot box with x"], ["•", "bullet"], ["◦", "white bullet"], ["▪", "small square bullet"], ["■", "black square"], ["□", "white square"], ["●", "black circle"], ["○", "white circle"], ["◆", "black diamond"], ["◇", "white diamond"], ["★", "black star"], ["☆", "white star"], ["❖", "diamond minus x"], ["➢", "arrowhead bullet"]] },
	{ group: "CJK punctuation", items: [["「", "left corner bracket"], ["」", "right corner bracket"], ["『", "left white corner bracket"], ["』", "right white corner bracket"], ["《", "left double angle bracket book title"], ["》", "right double angle bracket book title"], ["〈", "left angle bracket"], ["〉", "right angle bracket"], ["【", "left black lenticular bracket"], ["】", "right black lenticular bracket"], ["〔", "left tortoise shell bracket"], ["〕", "right tortoise shell bracket"], ["、", "ideographic comma enumeration"], ["。", "ideographic full stop period"], ["・", "katakana middle dot"], ["〃", "ditto mark"], ["々", "iteration mark"], ["〇", "ideographic zero"], ["〜", "wave dash"], ["　", "ideographic space full width space"]] },
	{ group: "Full width forms", items: [["，", "full width comma"], ["．", "full width full stop"], ["：", "full width colon"], ["；", "full width semicolon"], ["！", "full width exclamation"], ["？", "full width question"], ["（", "full width left parenthesis"], ["）", "full width right parenthesis"], ["［", "full width left bracket"], ["］", "full width right bracket"], ["｛", "full width left brace"], ["｝", "full width right brace"], ["＂", "full width quotation"], ["＇", "full width apostrophe"], ["／", "full width slash"], ["＼", "full width backslash"], ["％", "full width percent"], ["＆", "full width ampersand"], ["＠", "full width at"], ["＃", "full width number sign"], ["＊", "full width asterisk"], ["＋", "full width plus"], ["－", "full width hyphen minus"], ["＝", "full width equals"], ["～", "full width tilde"], ["￥", "full width yen"]] },
];

const RECENT_KEY = "docx-editor-recent-symbols";
function loadRecent(): string[] {
	try { const v = JSON.parse(window.localStorage.getItem(RECENT_KEY) ?? "[]"); return Array.isArray(v) ? v.filter((x) => typeof x === "string").slice(0, 16) : []; } catch { return []; }
}
function saveRecent(list: string[]) {
	try { window.localStorage.setItem(RECENT_KEY, JSON.stringify(list.slice(0, 16))); } catch { /* storage unavailable */ }
}
function nameOf(ch: string): string {
	for (const g of SYMBOLS) for (const [c, n] of g.items) if (c === ch) return n;
	return "U+" + (ch.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0");
}
function shown(ch: string): string {
	return ch === "\u00A0" ? "\u237D" : ch === "\u3000" ? "\u5168" : ch;
}

export class SymbolPicker {
	el: HTMLElement;
	search: HTMLInputElement;
	list: HTMLElement;
	saved: Range | null = null;
	open = false;
	constructor(public ed: DocxEditor) {
		const d = ed.root.ownerDocument;
		this.el = d.createElement("div");
		this.el.className = "docx-symbols";
		this.el.hidden = true;
		this.el.setAttribute("role", "dialog");
		this.el.setAttribute("aria-label", "Insert symbol");
		const head = d.createElement("div"); head.className = "docx-symbols-head";
		this.search = d.createElement("input");
		this.search.type = "text"; this.search.placeholder = "Search symbols"; this.search.className = "docx-symbols-search";
		this.search.setAttribute("aria-label", "Search symbols");
		const close = d.createElement("button"); close.className = "docx-find-btn"; close.title = "Close"; ed.hooks.setIcon(close, "x");
		close.addEventListener("click", () => this.hide(true));
		head.append(this.search, close);
		this.list = d.createElement("div"); this.list.className = "docx-symbols-list";
		this.el.append(head, this.list);
		ed.root.appendChild(this.el);
		this.search.addEventListener("input", () => this.renderList());
		this.el.addEventListener("keydown", (e) => {
			if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); this.hide(true); }
			else if (e.key === "Enter" && e.target === this.search) {
				e.preventDefault(); e.stopPropagation();
				const first = this.list.querySelector<HTMLButtonElement>("button.docx-sym");
				if (first) this.insert(first.dataset.ch!);
			}
		});
	}

	show(anchor: HTMLElement | null) {
		const ed = this.ed;
		if (!ed.editing) return;
		const r = ed.currentRange();
		this.saved = r ? r.cloneRange() : null;
		this.open = true;
		this.el.hidden = false;
		this.el.style.top = ed.toolbar.offsetHeight + 6 + "px";
		if (anchor) {
			const rootBox = ed.root.getBoundingClientRect();
			const left = Math.max(8, Math.min(anchor.getBoundingClientRect().left - rootBox.left, rootBox.width - 360));
			this.el.style.left = left + "px";
		}
		this.search.value = "";
		this.renderList();
		this.search.focus();
	}

	hide(refocus: boolean) {
		if (!this.open) return;
		this.open = false;
		this.el.hidden = true;
		if (refocus && this.saved) {
			const host = this.saved.startContainer.parentElement?.closest<HTMLElement>("[contenteditable=true]") ?? this.ed.body;
			host.focus({ preventScroll: true });
			this.ed.select(this.saved);
		}
	}

	renderList() {
		const d = this.ed.root.ownerDocument;
		const q = this.search.value.trim().toLowerCase();
		this.list.innerHTML = "";
		const section = (title: string, items: Sym[]) => {
			if (!items.length) return;
			const h = d.createElement("div"); h.className = "docx-symbols-title"; h.textContent = title;
			const grid = d.createElement("div"); grid.className = "docx-symbols-grid";
			for (const [ch, name] of items) {
				const b = d.createElement("button");
				b.className = "docx-sym";
				b.dataset.ch = ch;
				b.textContent = shown(ch);
				b.title = name + "  U+" + (ch.codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0");
				b.setAttribute("aria-label", name);
				b.addEventListener("mousedown", (e) => e.preventDefault());
				b.addEventListener("click", (e) => { e.preventDefault(); this.insert(ch); });
				grid.appendChild(b);
			}
			this.list.append(h, grid);
		};
		if (!q) {
			const rec = loadRecent();
			if (rec.length) section("Recently used", rec.map((c) => [c, nameOf(c)] as Sym));
			for (const g of SYMBOLS) section(g.group, g.items);
		} else {
			const seen = new Set<string>();
			const hits: Sym[] = [];
			for (const g of SYMBOLS) for (const it of g.items) {
				if (seen.has(it[0])) continue;
				if (it[1].includes(q) || it[0] === q || g.group.toLowerCase().includes(q)) { hits.push(it); seen.add(it[0]); }
			}
			if (hits.length) section("Results", hits);
			else { const e = d.createElement("div"); e.className = "docx-symbols-empty"; e.textContent = "No symbols match"; this.list.appendChild(e); }
		}
	}

	insert(ch: string) {
		const ed = this.ed;
		if (!ed.editing) return;
		const r = this.saved;
		this.hide(false);
		if (!r || !ed.body.contains(r.startContainer)) return;
		const host = r.startContainer.parentElement?.closest<HTMLElement>("[contenteditable=true]") ?? ed.body;
		host.focus({ preventScroll: true });
		ed.select(r);
		insertText(ed, ch);
		const rec = loadRecent().filter((c) => c !== ch);
		rec.unshift(ch);
		saveRecent(rec);
	}
}

/** Inserts text at the current selection as one undo step. */
export function insertText(ed: DocxEditor, text: string) {
	ed.record("symbol", true);
	ed.suppress = true;
	try { ed.root.ownerDocument.execCommand("insertText", false, text); } finally { ed.suppress = false; }
	ed.lastType = "";
	ed.changed();
}

export function attachSymbols(ed: DocxEditor, btn: HTMLButtonElement | null): () => void {
	const pick = new SymbolPicker(ed);
	const t = toolsOf(ed);
	t.openSymbols = () => pick.show(btn);
	t.insertSymbol = (ch: string) => { const r = ed.currentRange(); if (r) { ed.select(r); insertText(ed, ch); } };
	const onDown = (e: MouseEvent) => { if (pick.open && !pick.el.contains(e.target as Node) && !(btn && btn.contains(e.target as Node))) pick.hide(false); };
	ed.root.ownerDocument.addEventListener("mousedown", onDown, true);
	return () => { ed.root.ownerDocument.removeEventListener("mousedown", onDown, true); pick.el.remove(); };
}
