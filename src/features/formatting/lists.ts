/*
 * Bullets and numbering. The paragraph side is a paragraph override (data-fnumpr =
 * "<numId>:<ilvl>" or "none") so undo, redo and saving come for free. Definitions are
 * added to numbering.xml out of band; they are never removed from the live tree (so a
 * redo always finds them), and definitions this editor created that no paragraph uses
 * are pruned from the written copy at save.
 */
import { DocxDocument, Numbering, PPR_ORDER, W, XML_DECL, setOrdered, paraOverrides, extensions, wKid, wKids, wAttr, num } from "../../engine";
import type { DocxEditor } from "../../editor";
import { editableParas, isListPara, refreshUi } from "./common";

export type ListKind = "bullet" | "decimal";
const NUMBERING_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
const NUMBERING_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

interface NumState {
	xml: XMLDocument; path: string; existed: boolean; written: boolean;
	createdNums: Set<string>; createdAbs: Set<string>; bulletNumId: string | null;
}

export function partPath(doc: DocxDocument, name: string): string {
	return (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + name;
}

function state(doc: DocxDocument): NumState {
	return doc.ext.fmtNum as NumState;
}

extensions.push({
	name: "formatting-numbering",
	async onLoad(doc) {
		const path = partPath(doc, "numbering.xml");
		const existed = !!doc.zip.file(path);
		const first = doc.numbering.abs.values().next().value as Element | undefined;
		let xml: XMLDocument | null = first ? first.ownerDocument : null;
		if (!xml && existed) xml = await doc.parseXml(path);
		if (!xml) xml = new DOMParser().parseFromString(`<w:numbering xmlns:w="${W}"/>`, "application/xml");
		doc.ext.fmtNum = { xml, path, existed, written: false, createdNums: new Set(), createdAbs: new Set(), bulletNumId: null } as NumState;
	},
	async beforeZip(doc) {
		const st = state(doc);
		if (!st || !st.createdNums.size) return;
		const used = new Set<string>();
		// lists can also be used in footnotes / endnotes (reconciled into their own parts before zip) and headers
		const notes = Object.values((doc.ext.objectsNotes ?? {}) as Record<string, { xml?: XMLDocument | null }>).map((s) => s?.xml);
		for (const x of [doc.xml, ...doc.parts.values(), ...notes]) {
			if (!x) continue;
			for (const n of Array.from(x.getElementsByTagNameNS(W, "numId"))) {
				const v = wAttr(n, "val");
				if (v) used.add(v);
			}
		}
		const clone = st.xml.cloneNode(true) as XMLDocument;
		const root = clone.documentElement;
		let anyUsed = false;
		for (const n of wKids(root, "num")) {
			const id = wAttr(n, "numId")!;
			if (!st.createdNums.has(id)) continue;
			if (used.has(id)) anyUsed = true; else root.removeChild(n);
		}
		const absUsed = new Set(wKids(root, "num").map((n) => wAttr(wKid(n, "abstractNumId"), "val")));
		for (const a of wKids(root, "abstractNum")) {
			const id = wAttr(a, "abstractNumId")!;
			if (st.createdAbs.has(id) && !absUsed.has(id)) root.removeChild(a);
		}
		if (!anyUsed && !st.written) return;
		const text = new XMLSerializer().serializeToString(clone).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
		doc.zip.file(st.path, XML_DECL + text, { createFolders: false });
		st.written = true;
		await ensurePartRegistered(doc, st.path, NUMBERING_REL, NUMBERING_CT);
	},
});

/** Adds a relationship from the main part and a content type override for a part, when missing. */
export async function ensurePartRegistered(doc: DocxDocument, path: string, relType: string, contentType: string): Promise<void> {
	const main = doc.mainPart.path;
	const name = main.slice(main.lastIndexOf("/") + 1);
	const relsPath = (doc.mainPart.dir ? doc.mainPart.dir + "/" : "") + "_rels/" + name + ".rels";
	const ser = new XMLSerializer();
	const strip = (s: string) => s.replace(/^\s*<\?xml[^>]*\?>\s*/, "");
	let rels = await doc.parseXml(relsPath);
	if (!rels) rels = new DOMParser().parseFromString(`<Relationships xmlns="${PKG_REL}"/>`, "application/xml");
	const all = Array.from(rels.getElementsByTagNameNS(PKG_REL, "Relationship"));
	if (!all.some((r) => r.getAttribute("Type") === relType)) {
		const ids = new Set(all.map((r) => r.getAttribute("Id")));
		let k = all.length + 1;
		while (ids.has("rId" + k)) k++;
		const rel = rels.createElementNS(PKG_REL, "Relationship");
		rel.setAttribute("Id", "rId" + k);
		rel.setAttribute("Type", relType);
		const dir = doc.mainPart.dir;
		rel.setAttribute("Target", dir && path.startsWith(dir + "/") ? path.slice(dir.length + 1) : "/" + path);
		rels.documentElement.appendChild(rel);
		doc.zip.file(relsPath, XML_DECL + strip(ser.serializeToString(rels)), { createFolders: false });
	}
	const ct = await doc.parseXml("[Content_Types].xml");
	if (ct && !Array.from(ct.getElementsByTagNameNS(CT_NS, "Override")).some((o) => o.getAttribute("PartName") === "/" + path)) {
		const o = ct.createElementNS(CT_NS, "Override");
		o.setAttribute("PartName", "/" + path);
		o.setAttribute("ContentType", contentType);
		ct.documentElement.appendChild(o);
		doc.zip.file("[Content_Types].xml", XML_DECL + strip(ser.serializeToString(ct)), { createFolders: false });
	}
}

// ---------------------------------------------------------------- definitions

const DECIMAL_FMTS = ["decimal", "lowerLetter", "lowerRoman"];
const BULLET_CHARS: [string, string][] = [["", "Symbol"], ["o", "Courier New"], ["", "Wingdings"]];

function hex8(): string {
	let s = "";
	for (let i = 0; i < 8; i++) s += "0123456789ABCDEF"[Math.floor(Math.random() * 16)];
	return s;
}

/** Creates an abstractNum (9 levels) and a num pointing at it; returns the new numId. */
export function createList(doc: DocxDocument, kind: ListKind): string {
	const st = state(doc);
	if (kind === "bullet" && st.bulletNumId && doc.numbering.nums.has(st.bulletNumId)) return st.bulletNumId;
	const x = st.xml;
	const root = x.documentElement;
	const el = (name: string, attrs: Record<string, string> = {}, kids: Element[] = []) => {
		const e = x.createElementNS(W, "w:" + name);
		for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, "w:" + k, v);
		for (const k of kids) e.appendChild(k);
		return e;
	};
	const absIds = wKids(root, "abstractNum").map((a) => num(wAttr(a, "abstractNumId")) ?? -1);
	const numIds = wKids(root, "num").map((n) => num(wAttr(n, "numId")) ?? 0);
	const absId = String(Math.max(-1, ...absIds) + 1);
	const numId = String(Math.max(0, ...numIds) + 1);
	const levels: Element[] = [];
	for (let i = 0; i < 9; i++) {
		const ind = el("ind", { left: String(720 * (i + 1)), hanging: "360" });
		const kids: Element[] = [el("start", { val: "1" })];
		if (kind === "bullet") {
			const [ch, font] = BULLET_CHARS[i % 3];
			kids.push(el("numFmt", { val: "bullet" }), el("lvlText", { val: ch }), el("lvlJc", { val: "left" }), el("pPr", {}, [ind]),
				el("rPr", {}, [el("rFonts", { ascii: font, hAnsi: font, hint: "default" })]));
		} else {
			kids.push(el("numFmt", { val: DECIMAL_FMTS[i % 3] }), el("lvlText", { val: `%${i + 1}.` }), el("lvlJc", { val: "left" }), el("pPr", {}, [ind]));
		}
		levels.push(el("lvl", { ilvl: String(i) }, kids));
	}
	const abs = el("abstractNum", { abstractNumId: absId }, [el("nsid", { val: hex8() }), el("multiLevelType", { val: "hybridMultilevel" }), el("tmpl", { val: hex8() }), ...levels]);
	const n = el("num", { numId }, [el("abstractNumId", { val: absId })]);
	// schema order: numPicBullet*, abstractNum*, num*, numIdMacAtCleanup?
	const firstNum = wKid(root, "num") ?? wKid(root, "numIdMacAtCleanup");
	root.insertBefore(abs, firstNum);
	root.insertBefore(n, wKid(root, "numIdMacAtCleanup"));
	st.createdAbs.add(absId);
	st.createdNums.add(numId);
	if (kind === "bullet") st.bulletNumId = numId;
	doc.numbering = new Numbering(x, doc.numbering.theme);
	return numId;
}

// ---------------------------------------------------------------- paragraph override

function styleHasNumbering(doc: DocxDocument, styleId: string | null): boolean {
	return doc.styles.chain(styleId).some((s) => !!wKid(wKid(s, "pPr"), "numPr"));
}

paraOverrides.push({
	key: "fnumpr",
	direct: (d, v) => {
		if (v === "none") { d.numId = "0"; delete d.ilvl; return; }
		const [id, lv] = v.split(":");
		d.numId = id;
		d.ilvl = parseInt(lv, 10) || 0;
	},
	xml: (doc, pPr, v) => {
		if (v === "none") {
			const styleId = wAttr(wKid(pPr, "pStyle"), "val") || doc.styles.defaultPara;
			if (!styleHasNumbering(doc, styleId)) { setOrdered(doc.xml, pPr, "numPr", PPR_ORDER, null); return; }
			setOrdered(doc.xml, pPr, "numPr", PPR_ORDER, {});
			const np = wKid(pPr, "numPr")!;
			const id = doc.xml.createElementNS(W, "w:numId"); id.setAttributeNS(W, "w:val", "0");
			np.appendChild(id);
			return;
		}
		const [id, lv] = v.split(":");
		setOrdered(doc.xml, pPr, "numPr", PPR_ORDER, {});
		const np = wKid(pPr, "numPr")!;
		const il = doc.xml.createElementNS(W, "w:ilvl"); il.setAttributeNS(W, "w:val", String(parseInt(lv, 10) || 0));
		const ni = doc.xml.createElementNS(W, "w:numId"); ni.setAttributeNS(W, "w:val", id);
		np.append(il, ni);
	},
});

// ---------------------------------------------------------------- commands

export function kindOf(doc: DocxDocument, p: HTMLElement): ListKind | null {
	if (!isListPara(p)) return null;
	const lvl = doc.numbering.level(p.dataset.numid!, parseInt(p.dataset.ilvl ?? "0", 10) || 0);
	if (!lvl) return null;
	return lvl.fmt === "bullet" ? "bullet" : "decimal";
}

/**
 * Sets the numbering override. "none" is always written explicitly: a paragraph split by
 * Enter shares its XML node with the first half, whose pPr (numPr included) it clones at save.
 */
export function setNumbering(doc: DocxDocument, p: HTMLElement, v: string): void {
	p.dataset.fnumpr = v;
	doc.refreshParagraph(p);
}

function siblingPara(p: HTMLElement, dir: -1 | 1): HTMLElement | null {
	let s = dir < 0 ? p.previousElementSibling : p.nextElementSibling;
	while (s && (s as HTMLElement).dataset.mid !== undefined) s = dir < 0 ? s.previousElementSibling : s.nextElementSibling;
	return s && s.tagName === "P" ? (s as HTMLElement) : null;
}

export function toggleList(ed: DocxEditor, kind: ListKind): boolean {
	if (!ed.editing) return false;
	const doc = ed.doc;
	const paras = editableParas(ed, ed.currentRange());
	if (!paras.length) return false;
	ed.record("list", true);
	if (paras.every((p) => kindOf(doc, p) === kind)) {
		for (const p of paras) setNumbering(doc, p, "none");
	} else {
		let target: { numId: string; ilvl: number } | null = null;
		const cands = [...paras, siblingPara(paras[0], -1), siblingPara(paras[paras.length - 1], 1)];
		for (const q of cands) if (q && kindOf(doc, q) === kind) { target = { numId: q.dataset.numid!, ilvl: parseInt(q.dataset.ilvl ?? "0", 10) || 0 }; break; }
		if (!target) target = { numId: createList(doc, kind), ilvl: 0 };
		for (const p of paras) {
			const ilvl = isListPara(p) ? parseInt(p.dataset.ilvl ?? "0", 10) || 0 : target.ilvl;
			const lv = doc.numbering.level(target.numId, ilvl) ? ilvl : target.ilvl;
			setNumbering(doc, p, `${target.numId}:${lv}`);
		}
	}
	doc.renumber(ed.body);
	ed.changed();
	refreshUi(ed);
	return true;
}

/** Changes the list level of the selected list paragraphs. Returns false when none is a list paragraph. */
export function changeLevel(ed: DocxEditor, delta: 1 | -1, paras?: HTMLElement[]): boolean {
	const doc = ed.doc;
	const ps = (paras ?? editableParas(ed, ed.currentRange())).filter(isListPara);
	if (!ps.length) return false;
	ed.record("list", true);
	for (const p of ps) {
		const cur = parseInt(p.dataset.ilvl ?? "0", 10) || 0;
		const nl = Math.max(0, Math.min(8, cur + delta));
		if (nl === cur || !doc.numbering.level(p.dataset.numid!, nl)) continue;
		setNumbering(doc, p, `${p.dataset.numid}:${nl}`);
	}
	doc.renumber(ed.body);
	ed.changed();
	refreshUi(ed);
	return true;
}

export function endList(ed: DocxEditor, p: HTMLElement): void {
	ed.record("list", true);
	setNumbering(ed.doc, p, "none");
	ed.doc.renumber(ed.body);
	ed.changed();
	refreshUi(ed);
}
