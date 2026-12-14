/*
 * Equations: m:oMath / m:oMathPara render read only as MathML (MathML Core in Chromium).
 * The XML is kept verbatim as an atomic node. Supported: runs, fractions, scripts,
 * radicals, n-ary operators, delimiters, matrices, equation arrays, accents, bars,
 * functions, limits, group characters, boxes, phantoms. Anything else falls back to text.
 */
import { DocxDocument, W, extensions, isEl } from "../../engine";
import { MATHML, M_NS } from "./pkg";

type Mk = (tag: string, kids?: (Element | null)[], attrs?: Record<string, string>) => Element;

const isM = (n: Node | null, name?: string): n is Element => isEl(n) && n.namespaceURI === M_NS && (!name || n.localName === name);
const mKid = (e: Element | null, name: string): Element | null => {
	if (!e) return null;
	for (let c = e.firstChild; c; c = c.nextSibling) if (isM(c, name)) return c;
	return null;
};
const mVal = (e: Element | null): string | null => (e ? e.getAttributeNS(M_NS, "val") ?? e.getAttribute("m:val") : null);
const prop = (e: Element, pr: string, name: string): string | null => mVal(mKid(mKid(e, pr), name));
const onv = (v: string | null) => v !== null && v !== "0" && v !== "off" && v !== "false";

// combining accents have spacing forms that render better as MathML accents
const ACCENT: Record<string, string> = { "̀": "`", "́": "´", "̂": "^", "̃": "~", "̄": "¯", "̅": "‾", "̆": "˘", "̇": "˙", "̈": "¨", "̌": "ˇ", "⃗": "→", "⃖": "←", "⃡": "↔", "̲": "_" };
const OPS = new Set([..."+-−=<>≤≥≠±∓×÷·∙∘*/\\|()[]{}⟨⟩,;:!≈≡∼≅∝∞∂∇∈∉⊂⊃⊆⊇∪∩∧∨¬→←↔⇒⇐⇔∀∃∑∏∫∬∭∮…⋯′″%&^_~'"]);

export function ommlToMathml(doc: Document, el: Element, display: boolean): Element {
	const mk: Mk = (tag, kids = [], attrs = {}) => {
		const e = doc.createElementNS(MATHML, tag);
		for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
		for (const k of kids) if (k) e.appendChild(k);
		return e;
	};
	const row = (kids: (Element | null)[]) => {
		const k = kids.filter(Boolean) as Element[];
		return k.length === 1 ? k[0] : mk("mrow", k);
	};
	const op = (ch: string, attrs: Record<string, string> = {}) => { const o = mk("mo", [], attrs); o.textContent = ch; return o; };

	const text = (s: string, style: string | null, plain: boolean): Element[] => {
		if (plain) { const t = mk("mtext"); t.textContent = s; return [t]; }
		const out: Element[] = [];
		const re = /(\d+(?:[.,]\d+)*)|([A-Za-zÀ-ɏͰ-ϿЀ-ӿ]+)|(\s+)|(.)/gsu;
		let m: RegExpExecArray | null;
		while ((m = re.exec(s))) {
			if (m[1]) { const n = mk("mn"); n.textContent = m[1]; out.push(n); }
			else if (m[2]) {
				// upright words (sty p) stay one identifier; others are italic letter by letter
				const word = m[2];
				if (style === "p") { const i = mk("mi", [], { mathvariant: "normal" }); i.textContent = word; out.push(i); }
				else for (const ch of word) {
					const i = mk("mi"); i.textContent = ch;
					if (style === "b") i.setAttribute("mathvariant", "bold");
					else if (style === "bi") i.setAttribute("mathvariant", "bold-italic");
					out.push(i);
				}
			} else if (m[3]) { const sp = mk("mspace", [], { width: "0.25em" }); out.push(sp); }
			else if (m[4]) {
				const ch = m[4];
				if (OPS.has(ch)) out.push(op(ch));
				else { const i = mk("mi"); i.textContent = ch; out.push(i); }
			}
		}
		return out;
	};

	const conv = (e: Element): Element | null => {
		if (e.namespaceURI === W) {
			// ordinary text runs inside a math zone
			const t = Array.from(e.getElementsByTagNameNS(W, "t")).map((x) => x.textContent).join("");
			if (!t) return null;
			const x = mk("mtext"); x.textContent = t; return x;
		}
		if (!isM(e)) return null;
		switch (e.localName) {
			case "oMath": return row(kids(e));
			case "r": {
				const rPr = mKid(e, "rPr");
				const plain = onv(mVal(mKid(rPr, "nor"))) || (!!mKid(rPr, "nor") && mVal(mKid(rPr, "nor")) === null);
				const sty = mVal(mKid(rPr, "sty"));
				const s = Array.from(e.childNodes).filter((c) => isM(c, "t")).map((c) => c.textContent ?? "").join("");
				const parts = text(s, sty, plain);
				return parts.length === 1 ? parts[0] : mk("mrow", parts);
			}
			case "e": case "num": case "den": case "sub": case "sup": case "deg": case "lim": case "fName":
				return row(kids(e));
			case "f": {
				const type = prop(e, "fPr", "type");
				const n = row(kids(mKid(e, "num"))) ?? mk("mrow"), dn = row(kids(mKid(e, "den"))) ?? mk("mrow");
				if (type === "lin") return mk("mrow", [n, op("/"), dn]);
				if (type === "skw") return mk("mrow", [n, op("⁄"), dn]);
				return mk("mfrac", [n, dn], type === "noBar" ? { linethickness: "0" } : {});
			}
			case "sSup": return mk("msup", [base(e), part(e, "sup")]);
			case "sSub": return mk("msub", [base(e), part(e, "sub")]);
			case "sSubSup": return mk("msubsup", [base(e), part(e, "sub"), part(e, "sup")]);
			case "sPre": return mk("mmultiscripts", [base(e), mk("mprescripts"), part(e, "sub"), part(e, "sup")]);
			case "rad": {
				const hide = onv(prop(e, "radPr", "degHide"));
				const deg = mKid(e, "deg");
				if (hide || !deg || !deg.textContent) return mk("msqrt", [base(e)]);
				return mk("mroot", [base(e), part(e, "deg")]);
			}
			case "nary": {
				const chr = prop(e, "naryPr", "chr") ?? "∫";
				const loc = prop(e, "naryPr", "limLoc") ?? (chr === "∫" || chr === "∬" || chr === "∭" || chr === "∮" ? "subSup" : "undOvr");
				const subHide = onv(prop(e, "naryPr", "subHide")), supHide = onv(prop(e, "naryPr", "supHide"));
				const o = op(chr, { largeop: "true", movablelimits: "false" });
				const sub = subHide ? null : part(e, "sub"), sup = supHide ? null : part(e, "sup");
				let head: Element = o;
				if (loc === "undOvr") head = sub && sup ? mk("munderover", [o, sub, sup]) : sub ? mk("munder", [o, sub]) : sup ? mk("mover", [o, sup]) : o;
				else head = sub && sup ? mk("msubsup", [o, sub, sup]) : sub ? mk("msub", [o, sub]) : sup ? mk("msup", [o, sup]) : o;
				return mk("mrow", [head, base(e)]);
			}
			case "d": {
				const dPr = mKid(e, "dPr");
				const beg = mKid(dPr, "begChr") ? mVal(mKid(dPr, "begChr")) ?? "" : "(";
				const end = mKid(dPr, "endChr") ? mVal(mKid(dPr, "endChr")) ?? "" : ")";
				const sep = mKid(dPr, "sepChr") ? mVal(mKid(dPr, "sepChr")) ?? "" : "|";
				const items: Element[] = [];
				if (beg) items.push(op(beg, { fence: "true", stretchy: "true" }));
				Array.from(e.childNodes).filter((c) => isM(c, "e")).forEach((c, i) => {
					if (i > 0 && sep) items.push(op(sep, { separator: "true" }));
					items.push(row(kids(c as Element)) ?? mk("mrow"));
				});
				if (end) items.push(op(end, { fence: "true", stretchy: "true" }));
				return mk("mrow", items);
			}
			case "m": {
				const rows = Array.from(e.childNodes).filter((c) => isM(c, "mr")).map((r) => mk("mtr", Array.from(r.childNodes).filter((c) => isM(c, "e")).map((c) => mk("mtd", [row(kids(c as Element))]))));
				return mk("mtable", rows);
			}
			case "eqArr": {
				const rows = Array.from(e.childNodes).filter((c) => isM(c, "e")).map((c) => mk("mtr", [mk("mtd", [row(kids(c as Element))], { style: "text-align:left" })]));
				return mk("mtable", rows, { columnalign: "left" });
			}
			case "acc": {
				let chr = prop(e, "accPr", "chr") ?? "̂";
				chr = ACCENT[chr] ?? chr;
				return mk("mover", [base(e), op(chr, { stretchy: "true" })], { accent: "true" });
			}
			case "bar": {
				const pos = prop(e, "barPr", "pos") ?? "bot";
				return pos === "top" ? mk("mover", [base(e), op("‾", { stretchy: "true" })], { accent: "true" }) : mk("munder", [base(e), op("_", { stretchy: "true" })], { accentunder: "true" });
			}
			case "groupChr": {
				const chr = prop(e, "groupChrPr", "chr") ?? "⏟";
				const pos = prop(e, "groupChrPr", "pos") ?? "bot";
				return pos === "top" ? mk("mover", [base(e), op(chr, { stretchy: "true" })]) : mk("munder", [base(e), op(chr, { stretchy: "true" })]);
			}
			case "func": {
				const nameEl = mKid(e, "fName");
				const nm = row(kids(nameEl));
				// function names are upright
				if (nm) for (const i of nm.localName === "mi" ? [nm] : Array.from(nm.getElementsByTagNameNS(MATHML, "mi"))) i.setAttribute("mathvariant", "normal");
				return mk("mrow", [nm, op("⁡"), base(e)]);
			}
			case "limLow": return mk("munder", [base(e), part(e, "lim")]);
			case "limUpp": return mk("mover", [base(e), part(e, "lim")]);
			case "box": return base(e);
			case "borderBox": return mk("mrow", [base(e)], { style: "border:1px solid currentColor;padding:1px 2px" });
			case "phant": {
				const show = prop(e, "phantPr", "show");
				return show !== null && !onv(show) ? mk("mphantom", [base(e)]) : base(e);
			}
			case "sGroup": case "argPr": case "ctrlPr": return null;
		}
		// unknown: show its text
		const t = mk("mtext");
		t.textContent = e.textContent ?? "";
		return t.textContent ? t : null;
	};
	const kids = (e: Element | null): Element[] => {
		const out: Element[] = [];
		if (!e) return out;
		for (let c = e.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if (isM(c) && /Pr$/.test(c.localName)) continue;
			const x = conv(c);
			if (x) out.push(x);
		}
		return out;
	};
	const base = (e: Element) => row(kids(mKid(e, "e"))) ?? mk("mrow");
	const part = (e: Element, name: string) => row(kids(mKid(e, name))) ?? mk("mrow");

	const math = mk("math", [], display ? { display: "block" } : {});
	math.appendChild(row(kids(el)) ?? mk("mrow"));
	return math;
}

extensions.push({
	name: "objects-math",
	renderInline(doc: DocxDocument, el, out) {
		if (!isM(el) || (el.localName !== "oMath" && el.localName !== "oMathPara")) return false;
		const span = doc.h("span", "docx-atomic docx-math" + (el.localName === "oMathPara" ? " docx-math-para" : ""));
		span.contentEditable = "false";
		span.dataset.aid = doc.reg(el);
		try {
			if (el.localName === "oMathPara") {
				const maths = Array.from(el.childNodes).filter((c) => isM(c, "oMath")) as Element[];
				const jc = mVal(mKid(mKid(el, "oMathParaPr"), "jc"));
				if (jc === "left") span.style.textAlign = "left"; else if (jc === "right") span.style.textAlign = "right";
				for (const m of maths) span.appendChild(ommlToMathml(doc.hdoc, m, true));
			} else span.appendChild(ommlToMathml(doc.hdoc, el, false));
		} catch {
			span.textContent = el.textContent ?? "";
		}
		out.appendChild(span);
		return true;
	},
});
