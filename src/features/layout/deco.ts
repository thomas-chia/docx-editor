/*
 * Layout decorations that change with layout (page pushes, split floats, padded rows,
 * tab sizes, contextual spacing, border groups) are kept out of the body DOM entirely:
 * they are rules in a stylesheet owned by the editor, outside the body, addressed by a
 * structural selector (the element's :nth-child path from the body). So the body's HTML,
 * undo snapshots and saved signatures never see them, and a re-flow simply clears the
 * sheet and writes it again. Rules are edited through the CSSOM (cheap per write, which
 * matters because pagination writes and measures in turn).
 */
let seq = 0;

export class DecoSheet {
	id: string;
	style: HTMLStyleElement;
	rules = new Map<string, CSSStyleRule>();
	marks = new Map<HTMLElement, Set<string>>(); // element -> kinds of decoration (for tests and lookups)

	constructor(public page: HTMLElement, public body: HTMLElement) {
		this.id = "L" + (++seq).toString(36);
		page.setAttribute("data-layout-id", this.id);
		this.style = page.ownerDocument.createElement("style");
		this.style.className = "docx-layout-sheet";
		page.appendChild(this.style);
	}

	get sheet(): CSSStyleSheet | null { return this.style.sheet; }

	attach() { if (this.style.parentNode !== this.page) this.page.appendChild(this.style); }

	/** Structural selector of an element inside the body. */
	path(el: Element): string | null {
		const steps: string[] = [];
		let n: Element | null = el;
		while (n && n !== this.body) {
			const parent: Element | null = n.parentElement;
			if (!parent) return null;
			let i = 1;
			for (let s = n.previousElementSibling; s; s = s.previousElementSibling) i++;
			steps.unshift(`:nth-child(${i})`);
			n = parent;
		}
		if (n !== this.body) return null;
		return `[data-layout-id="${this.id}"] > .docx-body > ` + steps.join(" > ");
	}

	/** The rule for an element (or one of its pseudo elements); created on first use. */
	rule(el: Element, pseudo = "", kind = ""): CSSStyleRule | null {
		const sheet = this.sheet;
		const p = this.path(el);
		if (!sheet || !p) return null;
		const sel = p + pseudo;
		let r = this.rules.get(sel);
		if (!r) {
			const idx = sheet.insertRule(`${sel} {}`, sheet.cssRules.length);
			r = sheet.cssRules[idx] as CSSStyleRule;
			this.rules.set(sel, r);
		}
		if (kind) { let m = this.marks.get(el as HTMLElement); if (!m) { m = new Set(); this.marks.set(el as HTMLElement, m); } m.add(kind); }
		return r;
	}

	set(el: Element, props: Record<string, string>, pseudo = "", kind = "") {
		const r = this.rule(el, pseudo, kind);
		if (!r) return;
		for (const [k, v] of Object.entries(props)) {
			const imp = v.endsWith(" !important");
			r.style.setProperty(k, imp ? v.slice(0, -11) : v, imp ? "important" : "");
		}
	}

	get(el: Element, prop: string, pseudo = ""): string {
		const p = this.path(el);
		const r = p ? this.rules.get(p + pseudo) : undefined;
		return r ? r.style.getPropertyValue(prop) : "";
	}

	has(el: Element, kind: string): boolean { return !!this.marks.get(el as HTMLElement)?.has(kind); }

	elements(kind: string): HTMLElement[] { return [...this.marks].filter(([, k]) => k.has(kind)).map(([e]) => e); }

	clear() {
		const sheet = this.sheet;
		if (sheet) while (sheet.cssRules.length) sheet.deleteRule(sheet.cssRules.length - 1);
		this.rules.clear();
		this.marks.clear();
	}

	destroy() { this.clear(); this.style.remove(); this.page.removeAttribute("data-layout-id"); }
}
