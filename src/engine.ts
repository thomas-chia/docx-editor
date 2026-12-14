/*
 * DOCX engine: renders WordprocessingML into editable HTML and writes edits back.
 *
 * Design rule: the original XML tree is the source of truth. Every rendered
 * element carries an id pointing at the XML node it came from. On save, a
 * paragraph whose HTML is unchanged keeps its original XML node untouched, so
 * bookmarks, revision ids, fields, comments and anything this editor does not
 * understand survive. Only paragraphs the user actually changed are rebuilt,
 * and even then every run keeps its original run properties as a template.
 */
import JSZip from "jszip";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
export const V = "urn:schemas-microsoft-com:vml";
export const XML_NS = "http://www.w3.org/XML/1998/namespace";
export const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

// ---------------------------------------------------------------- helpers

export type Fmt = "b" | "i" | "u" | "s";

export function isEl(n: Node | null): n is Element {
	return !!n && n.nodeType === 1;
}
export function isW(n: Node | null, name?: string): n is Element {
	return isEl(n) && n.namespaceURI === W && (!name || n.localName === name);
}
export function wKids(el: Element | null, name?: string): Element[] {
	const out: Element[] = [];
	if (!el) return out;
	for (let c = el.firstChild; c; c = c.nextSibling) if (isW(c, name)) out.push(c);
	return out;
}
export function wKid(el: Element | null, name: string): Element | null {
	if (!el) return null;
	for (let c = el.firstChild; c; c = c.nextSibling) if (isW(c, name)) return c;
	return null;
}
export function wAttr(el: Element | null, name: string): string | null {
	if (!el) return null;
	if (el.hasAttributeNS(W, name)) return el.getAttributeNS(W, name);
	return el.getAttribute("w:" + name);
}
export function num(v: string | null): number | undefined {
	if (v === null || v === "") return undefined;
	const n = parseFloat(v);
	return isNaN(n) ? undefined : n;
}
export function onOff(el: Element): boolean {
	const v = wAttr(el, "val");
	return !(v === "0" || v === "false" || v === "off" || v === "none");
}
export const tw2px = (tw: number) => tw / 15; // 1440 twips per inch, 96 px per inch
export const emu2px = (emu: number) => emu / 9525;

/**
 * True for link targets that may be followed: web, mail and phone links. Document controlled
 * javascript:, file:, data: or app URLs (and relative paths) are never rendered as a live href
 * or opened, because a document from someone else must not run code or start programs.
 */
export function isSafeUrl(u: string | null | undefined): boolean {
	const t = (u ?? "").replace(/[\u0000-\u0020\u007f-\u009f]/g, "");
	return /^(https?|mailto|tel|ftp):/i.test(t);
}

export function normPath(base: string, target: string): string {
	if (target.startsWith("/")) return target.slice(1);
	const parts = (base ? base + "/" + target : target).split("/");
	const out: string[] = [];
	for (const p of parts) {
		if (p === "..") out.pop();
		else if (p !== "." && p !== "") out.push(p);
	}
	return out.join("/");
}

// Schema order of children, needed when inserting properties (Word rejects out of order XML).
export const PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"];
export const RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"];

export function setOrdered(doc: XMLDocument, parent: Element, name: string, order: string[], attrs: Record<string, string> | null): void {
	const existing = wKid(parent, name);
	if (existing) parent.removeChild(existing);
	if (attrs === null) return;
	const el = doc.createElementNS(W, "w:" + name);
	for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W, "w:" + k, v);
	const idx = order.indexOf(name);
	let before: Node | null = null;
	for (let c = parent.firstChild; c; c = c.nextSibling) {
		if (isEl(c)) {
			const i = order.indexOf(c.localName);
			if (i > idx || i === -1) { before = c; break; }
		}
	}
	parent.insertBefore(el, before);
}

// ---------------------------------------------------------------- properties

export interface RunProps {
	b?: boolean; i?: boolean; u?: boolean; strike?: boolean;
	sz?: number; color?: string; font?: string; eaFont?: string;
	highlight?: string; shd?: string; vert?: "super" | "sub";
	caps?: boolean; smallCaps?: boolean;
	rtl?: boolean;
}
export interface ParaProps {
	jc?: string; left?: number; right?: number; firstLine?: number; hanging?: number;
	before?: number; after?: number; line?: number; lineRule?: string;
	numId?: string; ilvl?: number;
}

export const HIGHLIGHT: Record<string, string> = {
	yellow: "#ffff00", green: "#00ff00", cyan: "#00ffff", magenta: "#ff00ff", blue: "#0000ff", red: "#ff0000",
	darkBlue: "#000080", darkCyan: "#008080", darkGreen: "#008000", darkMagenta: "#800080", darkRed: "#800000",
	darkYellow: "#808000", darkGray: "#808080", lightGray: "#c0c0c0", black: "#000000", white: "#ffffff",
};

export interface ThemeFonts { majorLatin?: string; minorLatin?: string; majorEa?: string; minorEa?: string }

export function themeFont(theme: ThemeFonts, key: string | null): string | undefined {
	if (!key) return undefined;
	if (key.startsWith("major")) return key.endsWith("EastAsia") ? theme.majorEa : theme.majorLatin;
	if (key.startsWith("minor")) return key.endsWith("EastAsia") ? theme.minorEa : theme.minorLatin;
	return undefined;
}

export function readRPr(rPr: Element | null, theme: ThemeFonts): RunProps {
	const o: RunProps = {};
	for (const c of wKids(rPr)) {
		switch (c.localName) {
			case "b": o.b = onOff(c); break;
			case "i": o.i = onOff(c); break;
			case "u": o.u = onOff(c); break;
			case "strike": case "dstrike": o.strike = onOff(c); break;
			case "caps": o.caps = onOff(c); break;
			case "smallCaps": o.smallCaps = onOff(c); break;
			case "rtl": o.rtl = onOff(c); break;
			case "sz": { const v = num(wAttr(c, "val")); if (v !== undefined) o.sz = v / 2; break; }
			case "color": { const v = wAttr(c, "val"); if (v && v !== "auto") o.color = "#" + v; break; }
			case "rFonts": {
				const f = wAttr(c, "ascii") || wAttr(c, "hAnsi") || themeFont(theme, wAttr(c, "asciiTheme") || wAttr(c, "hAnsiTheme"));
				if (f) o.font = f;
				const ea = wAttr(c, "eastAsia") || themeFont(theme, wAttr(c, "eastAsiaTheme"));
				if (ea) o.eaFont = ea;
				break;
			}
			case "highlight": { const v = wAttr(c, "val"); if (v) o.highlight = v === "none" ? "" : HIGHLIGHT[v] ?? ""; break; }
			case "shd": { const v = wAttr(c, "fill"); if (v) o.shd = v === "auto" ? "" : "#" + v; break; }
			case "vertAlign": { const v = wAttr(c, "val"); if (v === "superscript") o.vert = "super"; else if (v === "subscript") o.vert = "sub"; break; }
		}
	}
	return o;
}

export function readPPr(pPr: Element | null): ParaProps {
	const o: ParaProps = {};
	for (const c of wKids(pPr)) {
		switch (c.localName) {
			case "jc": { const v = wAttr(c, "val"); if (v) o.jc = v; break; }
			case "ind": {
				const l = num(wAttr(c, "left") ?? wAttr(c, "start")); if (l !== undefined) o.left = l;
				const r = num(wAttr(c, "right") ?? wAttr(c, "end")); if (r !== undefined) o.right = r;
				const h = num(wAttr(c, "hanging")); const f = num(wAttr(c, "firstLine"));
				if (h !== undefined) { o.hanging = h; o.firstLine = 0; } else if (f !== undefined) { o.firstLine = f; o.hanging = 0; }
				break;
			}
			case "spacing": {
				const b = num(wAttr(c, "before")); if (b !== undefined) o.before = b;
				const a = num(wAttr(c, "after")); if (a !== undefined) o.after = a;
				const l = num(wAttr(c, "line")); if (l !== undefined) { o.line = l; o.lineRule = wAttr(c, "lineRule") ?? "auto"; }
				break;
			}
			case "numPr": {
				const id = wAttr(wKid(c, "numId"), "val"); if (id !== null) o.numId = id;
				const lv = num(wAttr(wKid(c, "ilvl"), "val")); if (lv !== undefined) o.ilvl = lv;
				break;
			}
		}
	}
	return o;
}

// ---------------------------------------------------------------- styles

export interface StyleInfo { id: string; name: string }

export class Styles {
	map = new Map<string, Element>();
	docRun: RunProps = {};
	docPara: ParaProps = {};
	defaultPara: string | null = null;
	constructor(xml: XMLDocument | null, public theme: ThemeFonts) {
		if (!xml) return;
		const root = xml.documentElement;
		const dd = wKid(root, "docDefaults");
		this.docRun = readRPr(wKid(wKid(dd, "rPrDefault"), "rPr"), theme);
		this.docPara = readPPr(wKid(wKid(dd, "pPrDefault"), "pPr"));
		for (const s of wKids(root, "style")) {
			const id = wAttr(s, "styleId");
			if (!id) continue;
			this.map.set(id, s);
			const d = wAttr(s, "default");
			if (wAttr(s, "type") === "paragraph" && (d === "1" || d === "true" || d === "on")) this.defaultPara = id;
		}
	}
	chain(id: string | null): Element[] {
		const out: Element[] = [];
		const seen = new Set<string>();
		let cur = id;
		while (cur && !seen.has(cur)) {
			seen.add(cur);
			const s = this.map.get(cur);
			if (!s) break;
			out.unshift(s);
			cur = wAttr(wKid(s, "basedOn"), "val");
		}
		return out;
	}
	name(id: string): string {
		const s = this.map.get(id);
		const n = wAttr(wKid(s ?? null, "name"), "val") ?? id;
		return n.charAt(0).toUpperCase() + n.slice(1);
	}
	quickParagraphStyles(): StyleInfo[] {
		const out: StyleInfo[] = [];
		for (const [id, s] of this.map) {
			if (wAttr(s, "type") !== "paragraph") continue;
			if (!wKid(s, "qFormat") && id !== this.defaultPara) continue;
			if (wKid(s, "semiHidden") && !wKid(s, "unhideWhenUsed") && id !== this.defaultPara) continue;
			out.push({ id, name: this.name(id) });
		}
		const prio = (s: StyleInfo) => (s.id === this.defaultPara ? 0 : /^title$/i.test(s.name) ? 1 : /^subtitle$/i.test(s.name) ? 2 : /^heading/i.test(s.name) ? 3 : 4);
		out.sort((a, b) => prio(a) - prio(b) || a.name.localeCompare(b.name, undefined, { numeric: true }));
		return out;
	}
	runPropsOfStyle(id: string | null): RunProps {
		const o: RunProps = {};
		for (const s of this.chain(id)) Object.assign(o, readRPr(wKid(s, "rPr"), this.theme));
		return o;
	}
}

// ---------------------------------------------------------------- numbering

export interface Level { fmt: string; text: string; start: number; ppr: ParaProps; font?: string; suff: string }

export class Numbering {
	abs = new Map<string, Element>();
	nums = new Map<string, { absId: string; over: Map<number, { start?: number; lvl?: Element }> }>();
	cache = new Map<string, Level | null>();
	constructor(xml: XMLDocument | null, public theme: ThemeFonts) {
		if (!xml) return;
		const root = xml.documentElement;
		for (const a of wKids(root, "abstractNum")) { const id = wAttr(a, "abstractNumId"); if (id !== null) this.abs.set(id, a); }
		for (const n of wKids(root, "num")) {
			const id = wAttr(n, "numId");
			const absId = wAttr(wKid(n, "abstractNumId"), "val");
			if (id === null || absId === null) continue;
			const over = new Map<number, { start?: number; lvl?: Element }>();
			for (const o of wKids(n, "lvlOverride")) {
				const il = num(wAttr(o, "ilvl")) ?? 0;
				over.set(il, { start: num(wAttr(wKid(o, "startOverride"), "val")), lvl: wKid(o, "lvl") ?? undefined });
			}
			this.nums.set(id, { absId, over });
		}
	}
	level(numId: string, ilvl: number): Level | null {
		const key = numId + ":" + ilvl;
		if (this.cache.has(key)) return this.cache.get(key)!;
		let res: Level | null = null;
		const n = this.nums.get(numId);
		if (n) {
			const o = n.over.get(ilvl);
			let lvl = o?.lvl ?? null;
			if (!lvl) lvl = wKids(this.abs.get(n.absId) ?? null, "lvl").find((l) => num(wAttr(l, "ilvl")) === ilvl) ?? null;
			if (lvl) {
				res = {
					fmt: wAttr(wKid(lvl, "numFmt"), "val") ?? "decimal",
					text: wAttr(wKid(lvl, "lvlText"), "val") ?? "",
					start: o?.start ?? num(wAttr(wKid(lvl, "start"), "val")) ?? 0,
					ppr: readPPr(wKid(lvl, "pPr")),
					font: readRPr(wKid(lvl, "rPr"), this.theme).font,
					suff: wAttr(wKid(lvl, "suff"), "val") ?? "tab",
				};
				delete res.ppr.numId; delete res.ppr.ilvl;
			}
		}
		this.cache.set(key, res);
		return res;
	}
}

const ROMAN: [number, string][] = [[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]];
const CN = "零一二三四五六七八九";
export function chineseNum(n: number): string {
	if (n < 10) return CN[n];
	if (n < 20) return "十" + (n % 10 ? CN[n % 10] : "");
	if (n < 100) return CN[Math.floor(n / 10)] + "十" + (n % 10 ? CN[n % 10] : "");
	return String(n);
}
export function formatNumber(n: number, fmt: string): string {
	switch (fmt) {
		case "none": return "";
		case "decimalZero": return n < 10 ? "0" + n : String(n);
		case "lowerLetter": case "upperLetter": {
			const ch = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
			return fmt === "upperLetter" ? ch.toUpperCase() : ch;
		}
		case "lowerRoman": case "upperRoman": {
			let s = ""; let v = n;
			for (const [k, r] of ROMAN) while (v >= k) { s += r; v -= k; }
			return fmt === "upperRoman" ? s.toUpperCase() : s;
		}
		case "chineseCounting": case "chineseCountingThousand": case "ideographTraditional": case "japaneseCounting": case "taiwaneseCounting":
			return chineseNum(n);
		case "decimalEnclosedCircle": case "decimalEnclosedCircleChinese":
			return n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n);
		default: return String(n);
	}
}
export const BULLETS: Record<string, string> = { "": "•", "": "▪", "": "➢", "": "✓", "": "❖", "": "■", "": "□", "": "➔", "": "❑" };

// ---------------------------------------------------------------- engine

export interface Part { path: string; dir: string; rels: Map<string, { target: string; external: boolean }> }
export interface ParaCtx { run: RunProps; part: Part }
export interface BuildFmt { base: Element | null; ov: Record<string, string>; stray: boolean }

// ---------------------------------------------------------------- extension points
//
// Run overrides: a span[data-rid] may carry data-<key>="<value>" attributes that change
// the run relative to its original rPr. `css` adjusts the displayed properties; `xml`
// writes the change into a cloned rPr on save. Values must be absolute (idempotent).
export interface RunOverride {
	key: string; // dataset key, e.g. "fb" for data-fb
	/** `ctx` (optional) gives the span being styled and the paragraph level run props it sits on. */
	css(eff: RunProps, value: string, ctx?: RunCssCtx): void;
	/** `ov` (optional) holds every override value of the run being written. */
	xml(doc: DocxDocument, rPr: Element, value: string, ov?: Record<string, string>): void;
}
export interface RunCssCtx { doc: DocxDocument; span: HTMLElement; para: RunProps }
// Paragraph overrides: data-<key> on a <p>. `props` adjusts resolved paragraph props for
// display; `xml` writes into the paragraph's pPr on save.
export interface ParaOverride {
	key: string;
	props?(para: ParaProps, run: RunProps, value: string, doc: DocxDocument): void;
	/** Adjusts the paragraph's direct properties before numbering is resolved (e.g. numId / ilvl). */
	direct?(direct: ParaProps, value: string, doc: DocxDocument, p?: Element | null): void;
	xml(doc: DocxDocument, pPr: Element, value: string, p: Element): void;
}
// Engine extensions may claim XML elements during render and hook into load and save.
// Each render hook returns true when it handled the element (and appended output).
export interface EngineExtension {
	name: string;
	onLoad?(doc: DocxDocument): Promise<void> | void;
	renderBlock?(doc: DocxDocument, el: Element, out: HTMLElement, part: Part, editable: boolean): boolean;
	renderInline?(doc: DocxDocument, el: Element, out: HTMLElement, pc: ParaCtx): boolean;
	renderRun?(doc: DocxDocument, r: Element, out: HTMLElement, pc: ParaCtx): boolean;
	afterRender?(doc: DocxDocument, page: HTMLElement, body: HTMLElement): void;
	/** Called at the end of styleParagraph (render and refresh): adjust the paragraph element's own style/attributes (never its children). */
	styleParagraph?(doc: DocxDocument, el: HTMLElement, p: Element | null, resolved: ReturnType<DocxDocument["resolvePara"]>): void;
	/** Called at the end of applyRunCss for pages, paragraphs and run spans; must be deterministic for the same props. */
	styleRun?(doc: DocxDocument, el: HTMLElement, props: RunProps): void;
	beforeSerialize?(doc: DocxDocument, host: HTMLElement): void;
	afterReconcile?(doc: DocxDocument, host: HTMLElement): void;
	beforeZip?(doc: DocxDocument): Promise<void> | void;
	/**
	 * Adds a layer of paragraph / run properties while a paragraph is resolved. Called at
	 * stage "base" (after document defaults, before the paragraph style chain) and at stage
	 * "style" (after the style chain, before numbering and direct formatting). `el` is the
	 * rendered paragraph when known (detached while it is first rendered).
	 */
	paraLayer?(doc: DocxDocument, ctx: { p: Element | null; el: HTMLElement | null; styleId: string | null; stage: "base" | "style"; para: ParaProps; run: RunProps }): void;
	/** Claims a block level DOM element on save; return the XML blocks it becomes (may be empty), or null. */
	serializeBlock?(doc: DocxDocument, el: HTMLElement): Element[] | null;
}

const onOffXml = (name: string) => (doc: DocxDocument, rPr: Element, v: string) =>
	setOrdered(doc.xml, rPr, name, RPR_ORDER, v === "1" ? {} : { val: "0" });

export const runOverrides: RunOverride[] = [
	{ key: "fb", css: (e, v) => { e.b = v === "1"; }, xml: onOffXml("b") },
	{ key: "fi", css: (e, v) => { e.i = v === "1"; }, xml: onOffXml("i") },
	{
		key: "fu", css: (e, v) => { e.u = v === "1"; },
		xml: (doc, rPr, v) => {
			const cur = wAttr(wKid(rPr, "u"), "val");
			setOrdered(doc.xml, rPr, "u", RPR_ORDER, { val: v === "1" ? (cur && cur !== "none" ? cur : "single") : "none" });
		},
	},
	{ key: "fs", css: (e, v) => { e.strike = v === "1"; }, xml: onOffXml("strike") },
];

export const paraOverrides: ParaOverride[] = [
	{
		key: "fstyle",
		xml: (doc, pPr, v) => setOrdered(doc.xml, pPr, "pStyle", PPR_ORDER, v === doc.styles.defaultPara ? null : { val: v }),
	},
	{ key: "fjc", props: (para, _run, v) => { para.jc = v; }, xml: (doc, pPr, v) => setOrdered(doc.xml, pPr, "jc", PPR_ORDER, { val: v }) },
];

export const extensions: EngineExtension[] = [];

/**
 * Package codecs turn raw file bytes into the OOXML zip before loading (decryption, legacy
 * .doc conversion) and the saved zip back into file bytes (re-encryption). The first codec
 * whose `decode` returns a result wins; plain .docx bytes pass through untouched.
 */
export interface CodecContext {
	fileName?: string;
	/** Asks the user for a password; resolves null when they cancel. `error` explains a retry. */
	askPassword?(q: { attempt: number; error?: string; fileName?: string }): Promise<string | null>;
	[key: string]: unknown;
}
export interface CodecResult {
	pkg: Uint8Array;
	/** Applied to the zip on every save (e.g. encryption). Never write `pkg` bytes yourself. */
	encode?(pkg: Uint8Array): Promise<Uint8Array> | Uint8Array;
	/** When set, the document opens read only and save() throws this message. */
	readOnly?: string;
	info?: Record<string, unknown>;
}
export interface PackageCodec {
	name: string;
	decode(data: Uint8Array, ctx: CodecContext): Promise<CodecResult | null>;
}
export const packageCodecs: PackageCodec[] = [];

export const SIMPLE_RUN_KIDS = new Set(["rPr", "t", "tab", "cr", "noBreakHyphen", "softHyphen", "lastRenderedPageBreak"]);
export const MARKERS = new Set(["bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd"]);
export const WRAPPERS = new Set(["hyperlink", "ins", "moveTo", "smartTag", "customXml", "fldSimple", "dir", "bdo", "sdt"]);
export const BLOCK_TAGS = new Set(["P", "DIV", "H1", "H2", "H3", "H4", "H5", "H6", "LI", "UL", "OL", "BLOCKQUOTE", "PRE"]);

export interface PageGeometry { width: number; marginTop: number; marginRight: number; marginBottom: number; marginLeft: number }

export class DocxDocument {
	zip: JSZip;
	xml: XMLDocument;
	styles: Styles;
	numbering: Numbering;
	mainPart: Part;
	parts = new Map<string, XMLDocument>();
	partRels = new Map<string, Part>();
	media = new Map<string, string>();
	nodes = new Map<string, Element>();
	sigs = new Map<string, string>();
	used = new Set<string>();
	/** w:p elements rebuilt from the DOM by the current save (unchanged paragraphs keep their XML and are not in it). */
	rebuilt = new Set<Element>();
	created = new Set<Element>();
	/** Each rebuilt paragraph's pPr as first loaded (overrides are reapplied to a copy of it). */
	pristinePPr = new Map<Element, Element | null>();
	seq = 0;
	hdoc!: Document;
	urls: string[] = [];
	/** Loads the relationships of any package part. Set during load. */
	loadRels!: (partPath: string) => Promise<Part>;
	/** Parses an XML part from the zip (null when absent). Set during load. */
	parseXml!: (path: string) => Promise<XMLDocument | null>;
	/** Free-form storage for extensions. */
	ext: Record<string, unknown> = {};
	/** Set when a package codec decoded the file (encrypted or legacy source). */
	codec: CodecResult | null = null;
	/** Serialization matching the main part currently in the zip (its original bytes until the first changed save). */
	zipXmlText: string | null = null;

	constructor(zip: JSZip, xml: XMLDocument, styles: Styles, numbering: Numbering, mainPart: Part) {
		this.zip = zip; this.xml = xml; this.styles = styles; this.numbering = numbering; this.mainPart = mainPart;
	}

	static async load(data: ArrayBuffer | Uint8Array, ctx: CodecContext = {}): Promise<DocxDocument> {
		let codec: CodecResult | null = null;
		for (const c of packageCodecs) {
			codec = await c.decode(data instanceof Uint8Array ? data : new Uint8Array(data), ctx);
			if (codec) { data = codec.pkg; break; }
		}
		const zip = await JSZip.loadAsync(data);
		const parse = async (path: string): Promise<XMLDocument | null> => {
			const f = zip.file(path);
			if (!f) return null;
			const doc = new DOMParser().parseFromString(await f.async("string"), "application/xml");
			if (doc.getElementsByTagName("parsererror").length) throw new Error("Malformed XML in " + path);
			return doc;
		};
		// locate the main document part through the package relationships
		let mainPath = "word/document.xml";
		const rootRels = await parse("_rels/.rels");
		if (rootRels) {
			for (const r of Array.from(rootRels.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
				if ((r.getAttribute("Type") ?? "").endsWith("/officeDocument")) mainPath = normPath("", r.getAttribute("Target") ?? mainPath);
			}
		}
		const xml = await parse(mainPath);
		if (!xml) throw new Error("This file has no word/document.xml; it is not a Word document.");
		const dir = mainPath.includes("/") ? mainPath.slice(0, mainPath.lastIndexOf("/")) : "";
		const loadRels = async (partPath: string) => {
			const pdir = partPath.includes("/") ? partPath.slice(0, partPath.lastIndexOf("/")) : "";
			const name = partPath.slice(partPath.lastIndexOf("/") + 1);
			const rels = new Map<string, { target: string; external: boolean }>();
			const rx = await parse((pdir ? pdir + "/" : "") + "_rels/" + name + ".rels");
			if (rx) for (const r of Array.from(rx.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
				const external = r.getAttribute("TargetMode") === "External";
				const t = r.getAttribute("Target") ?? "";
				rels.set(r.getAttribute("Id") ?? "", { target: external ? t : normPath(pdir, t), external });
			}
			return { path: partPath, dir: pdir, rels } as Part;
		};
		const main = await loadRels(mainPath);
		// theme fonts
		const theme: ThemeFonts = {};
		const themeXml = await parse(dir + "/theme/theme1.xml");
		if (themeXml) {
			const pick = (tag: string) => {
				const f = themeXml.getElementsByTagNameNS(A, tag)[0];
				if (!f) return [undefined, undefined] as const;
				const latin = f.getElementsByTagNameNS(A, "latin")[0]?.getAttribute("typeface") || undefined;
				let ea = f.getElementsByTagNameNS(A, "ea")[0]?.getAttribute("typeface") || undefined;
				if (!ea) for (const s of Array.from(f.getElementsByTagNameNS(A, "font"))) {
					if (["Hans", "Hant", "Jpan"].includes(s.getAttribute("script") ?? "")) { ea = s.getAttribute("typeface") || undefined; break; }
				}
				return [latin, ea] as const;
			};
			[theme.majorLatin, theme.majorEa] = pick("majorFont");
			[theme.minorLatin, theme.minorEa] = pick("minorFont");
		}
		const styles = new Styles(await parse(dir + "/styles.xml"), theme);
		const numbering = new Numbering(await parse(dir + "/numbering.xml"), theme);
		const doc = new DocxDocument(zip, xml, styles, numbering, main);
		// header and footer parts referenced by the final section
		for (const rel of main.rels.values()) {
			if (!rel.external && /\/(header|footer)\d*\.xml$/.test(rel.target)) {
				const px = await parse(rel.target);
				if (px) doc.parts.set(rel.target, px);
			}
		}
		// images
		for (const name of Object.keys(zip.files)) {
			if (!/\.(png|jpe?g|gif|bmp|svg|webp|tiff?)$/i.test(name) || zip.files[name].dir) continue;
			const bytes = await zip.files[name].async("uint8array");
			const ext = name.split(".").pop()!.toLowerCase();
			const mime = ext === "svg" ? "image/svg+xml" : ext === "jpg" ? "image/jpeg" : "image/" + ext;
			let url: string;
			if (typeof URL !== "undefined" && typeof URL.createObjectURL === "function" && typeof Blob !== "undefined") {
				url = URL.createObjectURL(new Blob([bytes as Uint8Array<ArrayBuffer>], { type: mime }));
				doc.urls.push(url);
			} else {
				let bin = "";
				for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
				url = `data:${mime};base64,${btoa(bin)}`;
			}
			doc.media.set(name, url);
		}
		for (const path of doc.parts.keys()) doc.partRels.set(path, await loadRels(path));
		doc.loadRels = loadRels;
		doc.parseXml = parse;
		doc.codec = codec;
		for (const x of extensions) await x.onLoad?.(doc);
		doc.zipXmlText = XML_DECL + new XMLSerializer().serializeToString(xml).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
		return doc;
	}

	destroy(): void {
		for (const u of this.urls) try { URL.revokeObjectURL(u); } catch { /* ignore */ }
		this.urls = [];
		this.nodes.clear();
		this.sigs.clear();
	}

	reg(n: Element): string {
		const id = "n" + (this.seq++).toString(36);
		this.nodes.set(id, n);
		return id;
	}
	h<K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string): HTMLElementTagNameMap[K] {
		const e = this.hdoc.createElement(tag);
		if (cls) e.className = cls;
		return e;
	}
	sig(p: HTMLElement): string {
		let s = "";
		for (const o of paraOverrides) s += (p.dataset[o.key] ?? "") + "|";
		return s + p.innerHTML;
	}

	// ------------------------------------------------------------ geometry

	get body(): Element {
		const b = wKid(this.xml.documentElement, "body");
		if (!b) throw new Error("document.xml has no w:body");
		return b;
	}
	get finalSect(): Element | null {
		return wKid(this.body, "sectPr");
	}
	geometry(): PageGeometry {
		const s = this.finalSect;
		const sz = wKid(s, "pgSz"); const mg = wKid(s, "pgMar");
		let w = num(wAttr(sz, "w")) ?? 12240;
		if (wAttr(sz, "orient") === "landscape") w = Math.max(w, num(wAttr(sz, "h")) ?? w);
		return {
			width: tw2px(w),
			marginTop: tw2px(num(wAttr(mg, "top")) ?? 1440),
			marginRight: tw2px(num(wAttr(mg, "right")) ?? 1440),
			marginBottom: tw2px(num(wAttr(mg, "bottom")) ?? 1440),
			marginLeft: tw2px(num(wAttr(mg, "left")) ?? 1440),
		};
	}
	paragraphStyles(): StyleInfo[] {
		return this.styles.quickParagraphStyles();
	}

	// ------------------------------------------------------------ render

	/** Renders into `page` and returns the editable body element. */
	render(page: HTMLElement): HTMLElement {
		this.hdoc = page.ownerDocument;
		this.nodes.clear(); this.sigs.clear();
		while (page.firstChild) page.removeChild(page.firstChild);
		const g = this.geometry();
		page.style.width = g.width - g.marginLeft - g.marginRight + "px";
		page.style.padding = `${g.marginTop}px ${g.marginRight}px ${g.marginBottom}px ${g.marginLeft}px`;
		const base = this.styles.runPropsOfStyle(this.styles.defaultPara);
		this.applyRunCss(page, { ...this.styles.docRun, ...base });

		const hf = (type: "header" | "footer") => {
			const ref = wKids(this.finalSect, type + "Reference").find((r) => wAttr(r, "type") === "default");
			const rid = ref?.getAttributeNS(R, "id") ?? ref?.getAttribute("r:id");
			const rel = rid ? this.mainPart.rels.get(rid) : undefined;
			const px = rel ? this.parts.get(rel.target) : undefined;
			if (!px || !rel) return null;
			const part = this.partRels.get(rel.target)!;
			const div = this.h("div", "docx-" + type);
			div.contentEditable = "false";
			this.renderBlocks(px.documentElement, div, part, false);
			return div.textContent?.trim() || div.querySelector("img") ? div : null;
		};
		const header = hf("header");
		if (header) page.appendChild(header);
		const body = this.h("div", "docx-body");
		page.appendChild(body);
		this.renderBlocks(this.body, body, this.mainPart, true);
		if (!body.firstChild) this.appendEmptyParagraph(body);
		const footer = hf("footer");
		if (footer) page.appendChild(footer);
		this.renumber(page);
		for (const x of extensions) x.afterRender?.(this, page, body);
		return body;
	}

	appendEmptyParagraph(out: HTMLElement) {
		const p = this.h("p");
		const br = this.h("br"); br.dataset.filler = "";
		p.appendChild(br);
		out.appendChild(p);
	}

	renderBlocks(container: Element, out: HTMLElement, part: Part, editable: boolean) {
		for (let c = container.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if (extensions.some((x) => x.renderBlock?.(this, c as Element, out, part, editable))) continue;
			if (c.namespaceURI === W) {
				switch (c.localName) {
					case "p": this.renderParagraph(c, out, part); continue;
					case "tbl": this.renderTable(c, out, part, editable); continue;
					case "sectPr": case "tcPr": case "tblPr": case "trPr": continue;
					case "sdt": case "customXml": {
						const div = this.h("div", "docx-atomic-block");
						div.contentEditable = "false";
						div.dataset.aid = this.reg(c);
						const content = c.localName === "sdt" ? wKid(c, "sdtContent") : c;
						if (content) this.renderBlocks(content, div, part, false);
						out.appendChild(div);
						continue;
					}
				}
				if (MARKERS.has(c.localName)) {
					const d = this.h("div", "docx-marker");
					d.contentEditable = "false";
					d.dataset.mid = this.reg(c);
					out.appendChild(d);
					continue;
				}
			}
			const div = this.h("div", "docx-atomic-block docx-unknown");
			div.contentEditable = "false";
			div.dataset.aid = this.reg(c);
			div.textContent = c.textContent ?? "";
			out.appendChild(div);
		}
	}

	/**
	 * The paragraph properties to DISPLAY a paragraph with: the pPr as loaded when a save has
	 * already rebuilt (and overwritten) the node, else its current pPr. Saving rebuilds from the
	 * same pristine copy plus the DOM overrides, so screen and file agree, e.g. after an undo
	 * that follows a save. Section properties (sectPr) are edited in place and stay current.
	 */
	displayPPr(p: Element | null): Element | null {
		if (!p) return null;
		return this.pristinePPr.has(p) ? this.pristinePPr.get(p) ?? null : wKid(p, "pPr");
	}

	resolvePara(p: Element | null, ds?: DOMStringMap, el?: HTMLElement | null) {
		const styleOverride = ds?.fstyle;
		const pPr = this.displayPPr(p);
		const styleId = styleOverride || wAttr(wKid(pPr, "pStyle"), "val") || this.styles.defaultPara;
		const para: ParaProps = { ...this.styles.docPara };
		const run: RunProps = { ...this.styles.docRun };
		const layer = (stage: "base" | "style") => { for (const x of extensions) x.paraLayer?.(this, { p, el: el ?? null, styleId, stage, para, run }); };
		layer("base");
		for (const s of this.styles.chain(styleId)) {
			Object.assign(para, readPPr(wKid(s, "pPr")));
			Object.assign(run, readRPr(wKid(s, "rPr"), this.styles.theme));
		}
		layer("style");
		const direct = readPPr(pPr);
		if (ds) for (const o of paraOverrides) { const v = ds[o.key]; if (v !== undefined && o.direct) o.direct(direct, v, this, p); }
		const numId = direct.numId ?? para.numId;
		const ilvl = direct.ilvl ?? para.ilvl ?? 0;
		const lvl = numId && numId !== "0" ? this.numbering.level(numId, ilvl) : null;
		if (lvl) Object.assign(para, lvl.ppr);
		Object.assign(para, direct);
		if (ds) for (const o of paraOverrides) { const v = ds[o.key]; if (v !== undefined && o.props) o.props(para, run, v, this); }
		return { styleId, para, run, numId: lvl ? numId! : null, ilvl, lvl };
	}

	styleParagraph(el: HTMLElement, p: Element | null, part: Part): ParaCtx {
		const r = this.resolvePara(p, el.dataset, el);
		const s = el.style;
		const pa = r.para;
		s.marginTop = tw2px(pa.before ?? 0) + "px";
		s.marginBottom = tw2px(pa.after ?? 0) + "px";
		s.paddingLeft = Math.max(0, tw2px(pa.left ?? 0)) + "px";
		s.paddingRight = Math.max(0, tw2px(pa.right ?? 0)) + "px";
		s.textIndent = pa.hanging ? -tw2px(pa.hanging) + "px" : pa.firstLine ? tw2px(pa.firstLine) + "px" : "";
		const jc = pa.jc;
		s.textAlign = jc === "center" ? "center" : jc === "right" || jc === "end" ? "right" : jc === "both" || jc === "distribute" ? "justify" : "";
		if (pa.line && pa.lineRule === "auto") s.lineHeight = String(Math.round((pa.line / 240) * 1.15 * 100) / 100);
		else if (pa.line) s.lineHeight = pa.line / 20 + "pt";
		else s.lineHeight = "";
		this.applyRunCss(el, r.run);
		el.dataset.style = r.styleId ?? "";
		const name = r.styleId ? this.styles.name(r.styleId) : "";
		const hm = /^heading\s*(\d)/i.exec(name);
		el.classList.toggle("docx-heading", !!hm);
		if (hm) el.dataset.level = hm[1]; else delete el.dataset.level;
		if (r.lvl && r.numId) {
			el.dataset.numid = r.numId;
			el.dataset.ilvl = String(r.ilvl);
			const hang = pa.hanging ? tw2px(pa.hanging) : 0;
			s.setProperty("--docx-num-w", hang ? hang + "px" : "auto");
			if (r.lvl.font) s.setProperty("--docx-num-font", `"${r.lvl.font}"`); else s.removeProperty("--docx-num-font");
		} else {
			delete el.dataset.numid; delete el.dataset.ilvl; delete el.dataset.num;
			s.removeProperty("--docx-num-w");
		}
		for (const x of extensions) x.styleParagraph?.(this, el, p, r);
		return { run: r.run, part };
	}

	applyRunCss(el: HTMLElement, p: RunProps) {
		const s = el.style;
		s.fontWeight = p.b ? "700" : "400";
		s.fontStyle = p.i ? "italic" : "normal";
		const deco = [p.u ? "underline" : "", p.strike ? "line-through" : ""].filter(Boolean).join(" ");
		s.textDecoration = deco || "none";
		let size = p.sz ?? 10;
		if (p.vert) { s.verticalAlign = p.vert; size = size * 0.65; } else s.verticalAlign = "";
		s.fontSize = size + "pt";
		s.color = p.color ?? "";
		const fams = [p.font, p.eaFont].filter((f): f is string => !!f).map((f) => `"${f}"`);
		s.fontFamily = fams.length ? fams.join(", ") + ", var(--docx-fallback-font)" : "";
		s.backgroundColor = p.highlight || p.shd || "";
		s.textTransform = p.caps ? "uppercase" : "";
		s.fontVariant = p.smallCaps ? "small-caps" : "";
		for (const x of extensions) x.styleRun?.(this, el, p);
	}

	renderParagraph(p: Element, out: HTMLElement, part: Part) {
		const el = this.h("p");
		el.dataset.pid = this.reg(p);
		const pc = this.styleParagraph(el, p, part);
		this.renderInline(p, el, pc);
		this.ensureFiller(el);
		out.appendChild(el);
		this.sigs.set(el.dataset.pid, this.sig(el));
	}

	ensureFiller(el: HTMLElement) {
		let last: Node | null = null;
		let hasContent = false;
		let endsWithFiller = false; // the last leaf is already a filler placeholder
		const walk = (n: Node) => {
			for (let c = n.firstChild; c; c = c.nextSibling) {
				if (c.nodeType === 3) { if (c.nodeValue) { hasContent = true; last = c; endsWithFiller = false; } }
				else if (isEl(c)) {
					const e = c as HTMLElement;
					if (e.dataset.mid !== undefined || e.classList.contains("docx-field")) continue;
					if (e.tagName === "BR" && e.dataset.filler !== undefined) { endsWithFiller = true; continue; }
					if (e.tagName === "BR" || e.dataset.aid !== undefined) { hasContent = true; last = e; endsWithFiller = false; continue; }
					walk(e);
				}
			}
		};
		walk(el);
		if (endsWithFiller) return;
		if (!hasContent || (last && (last as Element).tagName === "BR")) {
			const br = this.h("br"); br.dataset.filler = "";
			el.appendChild(br);
		}
	}

	renderInline(node: Element, out: HTMLElement, pc: ParaCtx) {
		for (let c = node.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if (!isW(c, "pPr") && extensions.some((x) => x.renderInline?.(this, c as Element, out, pc))) continue;
			if (c.namespaceURI === W) {
				const ln = c.localName;
				if (ln === "pPr" || ln === "proofErr") continue;
				if (ln === "r") { this.renderRun(c, out, pc); continue; }
				if (WRAPPERS.has(ln)) {
					const tag = ln === "hyperlink" ? "a" : "span";
					const w = this.h(tag as "span", "docx-" + ln);
					w.dataset.cid = this.reg(c);
					if (ln === "hyperlink") {
						const rid = c.getAttributeNS(R, "id") ?? c.getAttribute("r:id");
						const rel = rid ? pc.part.rels.get(rid) : undefined;
						const anchor = wAttr(c, "anchor");
						(w as unknown as HTMLAnchorElement).href = rel?.external ? (isSafeUrl(rel.target) ? rel.target : "#") : anchor ? "#" + anchor : "";
					}
					this.renderInline(ln === "sdt" ? wKid(c, "sdtContent") ?? c : c, w, pc);
					out.appendChild(w);
					continue;
				}
				if (MARKERS.has(ln)) {
					const m = this.h("span", "docx-marker");
					m.contentEditable = "false";
					m.dataset.mid = this.reg(c);
					out.appendChild(m);
					continue;
				}
				if (ln === "del" || ln === "moveFrom") {
					const d = this.h("span", "docx-atomic docx-del");
					d.contentEditable = "false";
					d.dataset.aid = this.reg(c);
					d.textContent = Array.from(c.getElementsByTagNameNS(W, "delText")).map((t) => t.textContent).join("") || c.textContent || "";
					out.appendChild(d);
					continue;
				}
			}
			const a = this.h("span", "docx-atomic docx-unknown");
			a.contentEditable = "false";
			a.dataset.aid = this.reg(c);
			a.textContent = c.textContent ?? "";
			out.appendChild(a);
		}
	}

	isSimpleRun(r: Element): boolean {
		for (let c = r.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if (c.namespaceURI !== W) return false;
			if (c.localName === "br") { const t = wAttr(c, "type"); if (t && t !== "textWrapping") return false; continue; }
			if (!SIMPLE_RUN_KIDS.has(c.localName)) return false;
		}
		return true;
	}

	runProps(r: Element | null, paraRun: RunProps): RunProps {
		const rPr = r ? wKid(r, "rPr") : null;
		const out: RunProps = { ...paraRun };
		const rs = wAttr(wKid(rPr, "rStyle"), "val");
		if (rs) Object.assign(out, this.styles.runPropsOfStyle(rs));
		Object.assign(out, readRPr(rPr, this.styles.theme));
		return out;
	}

	renderRun(r: Element, out: HTMLElement, pc: ParaCtx) {
		if (extensions.some((x) => x.renderRun?.(this, r, out, pc))) return;
		const props = this.runProps(r, pc.run);
		if (this.isSimpleRun(r)) {
			const span = this.h("span");
			span.dataset.rid = this.reg(r);
			this.setEffective(span, props);
			this.applyRunCss(span, props);
			let buf = "";
			const flush = () => { if (buf) { span.appendChild(this.hdoc.createTextNode(buf)); buf = ""; } };
			for (let c = r.firstChild; c; c = c.nextSibling) {
				if (!isW(c)) continue;
				switch (c.localName) {
					case "t": buf += c.textContent ?? ""; break;
					case "tab": buf += "\t"; break;
					case "noBreakHyphen": buf += "‑"; break;
					case "softHyphen": buf += "­"; break;
					case "br": case "cr": flush(); span.appendChild(this.h("br")); break;
				}
			}
			flush();
			if (span.firstChild) out.appendChild(span);
			return;
		}
		// atomic run: images, page breaks, fields, symbols, objects
		const a = this.h("span", "docx-atomic");
		a.contentEditable = "false";
		a.dataset.aid = this.reg(r);
		this.applyRunCss(a, props);
		const brPage = wKids(r, "br").find((b) => wAttr(b, "type") === "page" || wAttr(b, "type") === "column");
		const drawing = r.getElementsByTagNameNS(W, "drawing")[0] ?? r.getElementsByTagNameNS(W, "pict")[0] ?? r.getElementsByTagNameNS(W, "object")[0];
		if (drawing) {
			const blips = Array.from(drawing.getElementsByTagNameNS(A, "blip"));
			const embeds = blips.map((b) => b.getAttributeNS(R, "embed") ?? b.getAttribute("r:embed")).filter(Boolean) as string[];
			if (!embeds.length) for (const im of Array.from(drawing.getElementsByTagNameNS(V, "imagedata"))) {
				const id = im.getAttributeNS(R, "id") ?? im.getAttribute("r:id"); if (id) embeds.push(id);
			}
			const ext = drawing.getElementsByTagNameNS(WP, "extent")[0];
			const wpx = ext ? emu2px(num(ext.getAttribute("cx")) ?? 0) : 0;
			const hpx = ext ? emu2px(num(ext.getAttribute("cy")) ?? 0) : 0;
			let shown = false;
			for (const id of embeds.slice(0, 1)) {
				const rel = pc.part.rels.get(id);
				const url = rel && !rel.external ? this.media.get(rel.target) : undefined;
				if (url) {
					const img = this.h("img");
					img.src = url;
					img.draggable = false;
					if (wpx) { img.width = Math.round(wpx); img.height = Math.round(hpx); }
					a.appendChild(img);
					shown = true;
				}
			}
			if (!shown) {
				const txt = Array.from(drawing.getElementsByTagNameNS(W, "t")).map((t) => t.textContent).join("");
				a.classList.add("docx-shape");
				a.textContent = txt || (embeds.length ? "[image]" : "[shape]");
				if (wpx && !txt) { a.style.width = wpx + "px"; a.style.height = Math.min(hpx, 400) + "px"; }
			}
		} else if (brPage) {
			a.classList.add("docx-pagebreak");
		} else if (wKid(r, "fldChar") || wKid(r, "instrText")) {
			a.classList.add("docx-field");
		} else if (wKid(r, "sym")) {
			a.textContent = "□";
		} else {
			a.textContent = Array.from(r.getElementsByTagNameNS(W, "t")).map((t) => t.textContent).join("");
		}
		out.appendChild(a);
	}

	setEffective(span: HTMLElement, p: RunProps) {
		span.dataset.eb = p.b ? "1" : "0";
		span.dataset.ei = p.i ? "1" : "0";
		span.dataset.eu = p.u ? "1" : "0";
		span.dataset.es = p.strike ? "1" : "0";
	}

	tableHasBorders(tbl: Element): boolean {
		const tblPr = wKid(tbl, "tblPr");
		const check = (b: Element | null) => !!b && wKids(b).some((e) => { const v = wAttr(e, "val"); return !!v && v !== "none" && v !== "nil"; });
		const direct = wKid(tblPr, "tblBorders");
		if (direct) return check(direct);
		const st = wAttr(wKid(tblPr, "tblStyle"), "val");
		for (const s of this.styles.chain(st).reverse()) {
			const b = wKid(wKid(s, "tblPr"), "tblBorders");
			if (b) return check(b);
		}
		return false;
	}

	renderTable(tbl: Element, out: HTMLElement, part: Part, editable: boolean) {
		const table = this.h("table", "docx-table");
		table.contentEditable = "false";
		table.dataset.tid = this.reg(tbl);
		if (this.tableHasBorders(tbl)) table.classList.add("docx-bordered");
		const jc = wAttr(wKid(wKid(tbl, "tblPr"), "jc"), "val");
		if (jc === "center") { table.style.marginLeft = "auto"; table.style.marginRight = "auto"; }
		const ind = num(wAttr(wKid(wKid(tbl, "tblPr"), "tblInd"), "w"));
		if (ind && !jc) table.style.marginLeft = tw2px(ind) + "px";
		const grid = wKids(wKid(tbl, "tblGrid"), "gridCol").map((g) => num(wAttr(g, "w")) ?? 0);
		if (grid.length) {
			const cg = this.h("colgroup");
			for (const g of grid) { const col = this.h("col"); if (g) col.style.width = tw2px(g) + "px"; cg.appendChild(col); }
			table.appendChild(cg);
			table.style.tableLayout = "fixed";
			table.style.width = tw2px(grid.reduce((a, b) => a + b, 0)) + "px";
		}
		// build the grid so vertical merges can become rowspans
		type Cell = { tc: Element; col: number; span: number; vm: "restart" | "continue" | null; rowspan: number };
		const rows: { tr: Element; cells: Cell[] }[] = [];
		for (const tr of wKids(tbl, "tr")) {
			let col = num(wAttr(wKid(wKid(tr, "trPr"), "gridBefore"), "val")) ?? 0;
			const cells: Cell[] = [];
			for (const tc of wKids(tr, "tc")) {
				const tcPr = wKid(tc, "tcPr");
				const span = num(wAttr(wKid(tcPr, "gridSpan"), "val")) ?? 1;
				const vmEl = wKid(tcPr, "vMerge");
				const vm = vmEl ? (wAttr(vmEl, "val") === "restart" ? "restart" : "continue") : null;
				cells.push({ tc, col, span, vm, rowspan: 1 });
				col += span;
			}
			rows.push({ tr, cells });
		}
		rows.forEach((row, ri) => {
			for (const c of row.cells) {
				if (c.vm !== "restart") continue;
				for (let k = ri + 1; k < rows.length; k++) {
					const below = rows[k].cells.find((x) => x.col === c.col);
					if (below && below.vm === "continue") c.rowspan++; else break;
				}
			}
		});
		const tbody = this.h("tbody");
		for (const row of rows) {
			const tr = this.h("tr");
			const h = num(wAttr(wKid(wKid(row.tr, "trPr"), "trHeight"), "val"));
			if (h) tr.style.height = tw2px(h) + "px";
			for (const c of row.cells) {
				if (c.vm === "continue") continue;
				const td = this.h("td");
				td.dataset.cellid = this.reg(c.tc);
				if (c.span > 1) td.colSpan = c.span;
				if (c.rowspan > 1) td.rowSpan = c.rowspan;
				const tcPr = wKid(c.tc, "tcPr");
				const fill = wAttr(wKid(tcPr, "shd"), "fill");
				if (fill && fill !== "auto") td.style.backgroundColor = "#" + fill;
				const va = wAttr(wKid(tcPr, "vAlign"), "val");
				if (va === "center") td.style.verticalAlign = "middle"; else if (va === "bottom") td.style.verticalAlign = "bottom";
				const div = this.h("div", "docx-cell");
				if (editable) { div.dataset.editable = ""; div.contentEditable = "true"; } else div.contentEditable = "false";
				this.renderBlocks(c.tc, div, part, editable);
				if (!div.firstChild) this.appendEmptyParagraph(div);
				td.appendChild(div);
				tr.appendChild(td);
			}
			tbody.appendChild(tr);
		}
		table.appendChild(tbody);
		out.appendChild(table);
	}

	/** Recomputes list numbers shown before numbered paragraphs. */
	renumber(root: HTMLElement): void {
		const counters = new Map<string, number[]>();
		root.querySelectorAll<HTMLElement>("[data-numid]").forEach((p) => {
			const numId = p.dataset.numid!;
			const ilvl = parseInt(p.dataset.ilvl ?? "0", 10) || 0;
			const lvl = this.numbering.level(numId, ilvl);
			if (!lvl) return;
			let c = counters.get(numId);
			if (!c) { c = []; counters.set(numId, c); }
			for (let k = 0; k < ilvl; k++) if (c[k] === undefined) c[k] = this.numbering.level(numId, k)?.start ?? 1;
			c[ilvl] = c[ilvl] === undefined ? lvl.start : c[ilvl] + 1;
			c.length = ilvl + 1;
			let text: string;
			if (lvl.fmt === "bullet") text = [...lvl.text].map((ch) => BULLETS[ch] ?? (ch === "o" && /courier/i.test(lvl.font ?? "") ? "◦" : ch)).join("") || "•";
			else text = lvl.text.replace(/%(\d)/g, (_, d) => {
				const k = parseInt(d, 10) - 1;
				const l = this.numbering.level(numId, k);
				return formatNumber(c![k] ?? l?.start ?? 1, l?.fmt ?? "decimal");
			});
			if (lvl.suff === "space") text += " ";
			p.dataset.num = text;
		});
	}

	// ------------------------------------------------------------ editing helpers

	paraCtxOf(p: HTMLElement | null): RunProps {
		if (!p) return { ...this.styles.docRun };
		const x = p.dataset.pid ? this.nodes.get(p.dataset.pid) ?? null : null;
		return this.resolvePara(x, p.dataset, p).run;
	}

	restyleSpan(span: HTMLElement) {
		const p = span.closest<HTMLElement>("[data-pid]") ?? span.closest<HTMLElement>("p,div.docx-cell");
		const para = this.paraCtxOf(p?.matches("[data-pid]") ? p : null);
		const base = this.runProps(span.dataset.rid ? this.nodes.get(span.dataset.rid) ?? null : null, para);
		const eff: RunProps = { ...base };
		this.setEffective(span, base);
		const d = span.dataset;
		for (const o of runOverrides) { const v = d[o.key]; if (v !== undefined) o.css(eff, v, { doc: this, span, para }); }
		this.applyRunCss(span, eff);
	}

	/** Re-applies paragraph and run CSS after a paragraph style or alignment override. */
	refreshParagraph(p: HTMLElement): void {
		const x = p.dataset.pid ? this.nodes.get(p.dataset.pid) ?? null : null;
		this.styleParagraph(p, x, this.mainPart);
		p.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => this.restyleSpan(s));
	}

	/** Paragraphs touched by the current selection (or containing the caret). */
	selectedParagraphs(host: HTMLElement, range: Range | null): HTMLElement[] {
		if (!range || !host.contains(range.commonAncestorContainer)) return [];
		const out: HTMLElement[] = [];
		const startP = (range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement)?.closest<HTMLElement>("p");
		if (range.collapsed) return startP && host.contains(startP) ? [startP] : [];
		host.querySelectorAll<HTMLElement>("p").forEach((p) => {
			if (p.closest("[data-aid]") || p.closest(".docx-header,.docx-footer")) return;
			if (range.intersectsNode(p)) out.push(p);
		});
		if (!out.length && startP) out.push(startP);
		return out;
	}

	currentStyle(p: HTMLElement | null): string | null {
		if (!p) return null;
		if (p.dataset.fstyle) return p.dataset.fstyle;
		return p.dataset.style || this.styles.defaultPara;
	}

	setParagraphStyle(paras: HTMLElement[], styleId: string): void {
		for (const p of paras) { p.dataset.fstyle = styleId; this.refreshParagraph(p); }
	}

	setAlignment(paras: HTMLElement[], jc: string): void {
		for (const p of paras) { p.dataset.fjc = jc; this.refreshParagraph(p); }
	}

	/** Toggles bold, italic, underline or strikethrough over the selection. */
	toggleFormat(host: HTMLElement, range: Range, key: Fmt): Range | null {
		if (range.collapsed || !host.contains(range.commonAncestorContainer)) return null;
		const doc = host.ownerDocument;
		let sNode: Node = range.startContainer, sOff = range.startOffset;
		let eNode: Node = range.endContainer, eOff = range.endOffset;
		if (eNode.nodeType === 3 && eOff > 0 && eOff < (eNode as Text).length) (eNode as Text).splitText(eOff);
		if (sNode.nodeType === 3 && sOff > 0 && sOff < (sNode as Text).length) {
			const nn = (sNode as Text).splitText(sOff);
			if (eNode === sNode) { eNode = nn; eOff = eOff - sOff; }
			sNode = nn; sOff = 0;
		}
		const r2 = doc.createRange();
		if (sNode.nodeType === 3) r2.setStart(sNode, sOff >= (sNode as Text).length ? (sNode as Text).length : 0); else r2.setStart(sNode, sOff);
		if (eNode.nodeType === 3) r2.setEnd(eNode, eOff <= 0 ? 0 : (eNode as Text).length); else r2.setEnd(eNode, eOff);
		const texts: Text[] = [];
		const tw = doc.createTreeWalker(host, 4);
		for (let n = tw.nextNode(); n; n = tw.nextNode()) {
			const t = n as Text;
			if (!t.length || !r2.intersectsNode(t)) continue;
			if (t === sNode && r2.startOffset >= t.length && r2.startContainer === t) continue;
			if (t === eNode && r2.endOffset === 0 && r2.endContainer === t) continue;
			const pe = t.parentElement;
			if (!pe || pe.closest("[data-aid],[data-mid],.docx-header,.docx-footer")) continue;
			if (!pe.closest("p,div.docx-cell,.docx-body")) continue;
			if (!t.nodeValue || !t.nodeValue.replace(/[\n\r]/g, "").length) continue;
			texts.push(t);
		}
		if (!texts.length) return null;
		const spans = texts.map((t) => this.isolate(t));
		const attr = "f" + key, eattr = "e" + key;
		const allOn = spans.every((s) => (s.dataset[attr] ?? s.dataset[eattr]) === "1");
		for (const s of spans) { s.dataset[attr] = allOn ? "0" : "1"; this.restyleSpan(s); }
		const out = doc.createRange();
		out.setStart(texts[0], 0);
		out.setEnd(texts[texts.length - 1], texts[texts.length - 1].length);
		return out;
	}

	isolate(t: Text): HTMLElement {
		const parent = t.parentElement!;
		if (parent.tagName === "SPAN" && parent.dataset.rid !== undefined) {
			if (parent.childNodes.length === 1) return parent;
			const before: Node[] = []; const after: Node[] = [];
			let seen = false;
			parent.childNodes.forEach((c) => { if (c === t) seen = true; else (seen ? after : before).push(c); });
			if (before.length) { const b = parent.cloneNode(false) as HTMLElement; before.forEach((n) => b.appendChild(n)); parent.parentNode!.insertBefore(b, parent); }
			if (after.length) { const a = parent.cloneNode(false) as HTMLElement; after.forEach((n) => a.appendChild(n)); parent.parentNode!.insertBefore(a, parent.nextSibling); }
			return parent;
		}
		const span = this.hdoc.createElement("span");
		const anc = parent.closest<HTMLElement>("span[data-rid]");
		if (anc) {
			// the run's id, effective props and every run override (tracked formatting markers included)
			for (const k of Object.keys(anc.dataset)) if (k === "rid" || /^[fe][a-z]/.test(k) || runOverrides.some((o) => o.key === k)) span.dataset[k] = anc.dataset[k];
		} else {
			// stray text: inherit the nearest preceding run in the paragraph
			const p = t.parentElement?.closest("p");
			let prev: HTMLElement | null = null;
			p?.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => { if (s.compareDocumentPosition(t) & 4) prev = s; });
			span.dataset.rid = (prev as HTMLElement | null)?.dataset.rid ?? "";
		}
		parent.insertBefore(span, t);
		span.appendChild(t);
		this.restyleSpan(span);
		return span;
	}

	// ------------------------------------------------------------ save

	/** Writes the edited body back into document.xml and returns the new .docx bytes. */
	async save(host: HTMLElement): Promise<ArrayBuffer> {
		if (this.codec?.readOnly) throw new Error(this.codec.readOnly);
		const xmlText = this.serialize(host);
		for (const x of extensions) await x.beforeZip?.(this);
		// unchanged XML keeps the part's original bytes (other generators quote or order declarations differently)
		if (xmlText !== this.zipXmlText) { this.zip.file(this.mainPart.path, xmlText, { createFolders: false }); this.zipXmlText = xmlText; }
		const out = await this.zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE", compressionOptions: { level: 6 } });
		if (!this.codec?.encode) return out;
		const enc = await this.codec.encode(new Uint8Array(out));
		return enc.buffer.slice(enc.byteOffset, enc.byteOffset + enc.byteLength) as ArrayBuffer;
	}

	serialize(host: HTMLElement): string {
		for (const x of extensions) x.beforeSerialize?.(this, host);
		this.used.clear();
		this.created.clear();
		this.rebuilt.clear();
		this.reconcileBlocks(host, this.body, "body");
		this.cleanupBookmarks();
		for (const x of extensions) x.afterReconcile?.(this, host);
		// Chromium emits the original declaration itself; jsdom does not. Normalize to exactly one.
		const out = new XMLSerializer().serializeToString(this.xml).replace(/^\s*<\?xml[^>]*\?>\s*/, "");
		return XML_DECL + out;
	}

	reconcileBlocks(container: HTMLElement, xmlParent: Element, kind: "body" | "cell") {
		const blocks = this.collectBlocks(container);
		let keepFirst: Element | null = null, keepLast: Element | null = null;
		if (kind === "body") keepLast = wKid(xmlParent, "sectPr");
		if (kind === "cell") keepFirst = wKid(xmlParent, "tcPr");
		if (kind === "cell" && (!blocks.length || !isW(blocks[blocks.length - 1], "p"))) blocks.push(this.xml.createElementNS(W, "w:p"));
		const current = Array.from(xmlParent.childNodes).filter((n) => n !== keepFirst && n !== keepLast);
		if (current.length === blocks.length && current.every((n, i) => n === blocks[i])) return;
		for (const n of current) xmlParent.removeChild(n);
		for (const b of blocks) xmlParent.insertBefore(b, keepLast);
	}

	collectBlocks(container: HTMLElement): Element[] {
		const blocks: Element[] = [];
		let pending: Node[] = [];
		const flush = () => {
			const meaningful = pending.some((n) => (n.nodeType === 3 ? !!n.nodeValue?.trim() : isEl(n) && (n as Element).tagName !== "BR"));
			if (meaningful) {
				const p = this.xml.createElementNS(W, "w:p");
				const state = { last: null as Element | null };
				for (const n of pending) this.buildNode(n, p, { base: null, ov: {}, stray: true }, null, state);
				this.mergeRuns(p);
				blocks.push(p);
			}
			pending = [];
		};
		for (let n = container.firstChild; n; n = n.nextSibling) {
			if (n.nodeType === 3) { pending.push(n); continue; }
			if (!isEl(n)) continue;
			const e = n as HTMLElement;
			const d = e.dataset;
			// feature UI living inside the body (e.g. the notes area) that is not body content;
			// the owning feature reconciles it itself
			if (d.outside !== undefined) { flush(); continue; }
			const claimed = this.claimBlock(e);
			if (claimed) { flush(); blocks.push(...claimed); continue; }
			if (e.tagName === "TABLE") {
				flush();
				const tbl = d.tid ? this.nodes.get(d.tid) : undefined;
				if (tbl && !this.used.has(d.tid!)) {
					this.used.add(d.tid!);
					e.querySelectorAll<HTMLElement>("td[data-cellid]").forEach((td) => {
						if (td.closest("table") !== e) return;
						const tc = this.nodes.get(td.dataset.cellid!);
						const cell = Array.from(td.children).find((c) => c.classList.contains("docx-cell")) as HTMLElement | undefined;
						if (tc && cell) this.reconcileBlocks(cell, tc, "cell");
					});
					blocks.push(tbl);
				}
				continue;
			}
			if (d.aid !== undefined) {
				flush();
				const x = this.nodes.get(d.aid);
				if (x) { if (!this.used.has(d.aid)) { this.used.add(d.aid); blocks.push(x); } else blocks.push(x.cloneNode(true) as Element); }
				continue;
			}
			if (d.mid !== undefined) {
				flush();
				const x = this.nodes.get(d.mid);
				if (x && !this.used.has(d.mid)) { this.used.add(d.mid); blocks.push(x); }
				continue;
			}
			if (d.pid !== undefined || BLOCK_TAGS.has(e.tagName)) {
				flush();
				const hasBlockKids = d.pid === undefined && Array.from(e.children).some((c) => BLOCK_TAGS.has(c.tagName) || c.tagName === "TABLE" || (c as HTMLElement).dataset.pid !== undefined);
				if (hasBlockKids) blocks.push(...this.collectBlocks(e));
				else blocks.push(this.reconcilePara(e));
				continue;
			}
			pending.push(e);
		}
		flush();
		return blocks;
	}

	claimBlock(e: HTMLElement): Element[] | null {
		for (const x of extensions) { const r = x.serializeBlock?.(this, e); if (r) return r; }
		return null;
	}

	reconcilePara(domP: HTMLElement): Element {
		const pid = domP.dataset.pid;
		const orig = pid ? this.nodes.get(pid) : undefined;
		const first = !!orig && !this.used.has(pid!);
		if (pid) this.used.add(pid);
		if (first && this.sigs.get(pid!) === this.sig(domP) && this.holdsItsNodes(domP, orig!)) return orig!;
		// paragraph overrides are applied to the pPr as loaded, so an override removed later
		// (e.g. by undo after a save) does not linger in the rebuilt paragraph
		if (orig && !this.pristinePPr.has(orig)) { const pp = wKid(orig, "pPr"); this.pristinePPr.set(orig, pp ? (pp.cloneNode(true) as Element) : null); }
		let p: Element;
		if (first) {
			p = orig!;
			for (const c of Array.from(p.childNodes)) if (!isW(c, "pPr")) p.removeChild(c);
			const cur = wKid(p, "pPr"), pristine = this.pristinePPr.get(p);
			if (cur) p.removeChild(cur);
			if (pristine) {
				const fresh = pristine.cloneNode(true) as Element;
				// a section the paragraph always ended keeps its current (possibly edited) sectPr
				const was = wKid(fresh, "sectPr"), now = wKid(cur, "sectPr");
				if (was && now) fresh.replaceChild(now, was);
				p.insertBefore(fresh, p.firstChild);
			}
		} else {
			p = this.xml.createElementNS(W, "w:p");
			const pPr = orig ? (this.pristinePPr.get(orig) ?? null) : null;
			if (pPr) {
				const cl = pPr.cloneNode(true) as Element;
				const sect = wKid(cl, "sectPr"); if (sect) cl.removeChild(sect);
				p.appendChild(cl);
			}
			domP.dataset.pid = this.reg(p);
			this.used.add(domP.dataset.pid);
			const np = wKid(p, "pPr"); this.pristinePPr.set(p, np ? (np.cloneNode(true) as Element) : null);
		}
		this.rebuilt.add(p);
		this.applyParaOverrides(p, domP);
		const state = { last: null as Element | null };
		for (let c = domP.firstChild; c; c = c.nextSibling) this.buildNode(c, p, { base: null, ov: {}, stray: true }, domP, state);
		this.mergeRuns(p);
		this.sigs.set(domP.dataset.pid!, this.sig(domP));
		return p;
	}

	/**
	 * An unchanged paragraph may keep its XML only while that XML still holds every atomic element
	 * and marker the paragraph shows: an earlier save can have moved them into another paragraph
	 * (Backspace joined the two, autosave, then undo). Marks them used so a copy elsewhere clones.
	 */
	holdsItsNodes(domP: HTMLElement, orig: Element): boolean {
		const ids: string[] = [];
		for (const e of Array.from(domP.querySelectorAll<HTMLElement>("[data-aid],[data-mid]"))) {
			if (e.parentElement?.closest("[data-aid]") && domP.contains(e.parentElement.closest("[data-aid]"))) continue;
			const id = e.dataset.aid ?? e.dataset.mid!;
			const x = this.nodes.get(id);
			if (!x || this.used.has(id)) continue;
			if (x !== orig && !orig.contains(x)) return false;
			ids.push(id);
		}
		for (const id of ids) this.used.add(id);
		return true;
	}

	ensurePPr(p: Element): Element {
		let pPr = wKid(p, "pPr");
		if (!pPr) { pPr = this.xml.createElementNS(W, "w:pPr"); p.insertBefore(pPr, p.firstChild); }
		return pPr;
	}

	applyParaOverrides(p: Element, domP: HTMLElement) {
		for (const o of paraOverrides) {
			const v = domP.dataset[o.key];
			if (v !== undefined) o.xml(this, this.ensurePPr(p), v, p);
		}
	}

	isPlaceholderBr(br: HTMLElement, domP: HTMLElement | null): boolean {
		if (br.dataset.filler !== undefined) return true;
		if (!domP) return false;
		const doc = domP.ownerDocument;
		const tw = doc.createTreeWalker(domP, 1 | 4);
		tw.currentNode = br;
		for (let n = tw.nextNode(); n; n = tw.nextNode()) {
			if (n.nodeType === 3) { if (n.nodeValue) return false; continue; }
			const e = n as HTMLElement;
			// any later <br> (including the filler render adds after a real trailing break) means
			// this one is a real line break, not Chromium's end-of-block placeholder
			if (e.tagName === "BR") return false;
			if (e.dataset.aid !== undefined && !e.classList.contains("docx-field")) return false;
		}
		return true;
	}

	makeRPr(fmt: BuildFmt, state: { last: Element | null }): Element | null {
		const base = fmt.base ?? (fmt.stray ? state.last : null);
		const rPr = base ? (base.cloneNode(true) as Element) : null;
		const ov = fmt.ov;
		if (!Object.keys(ov).length) return rPr;
		const out = rPr ?? this.xml.createElementNS(W, "w:rPr");
		for (const o of runOverrides) { const v = ov[o.key]; if (v !== undefined) o.xml(this, out, v, ov); }
		return out.firstChild ? out : null;
	}

	newRun(fmt: BuildFmt, state: { last: Element | null }): Element {
		const r = this.xml.createElementNS(W, "w:r");
		const rPr = this.makeRPr(fmt, state);
		if (rPr) r.appendChild(rPr);
		this.created.add(r);
		return r;
	}

	emitText(text: string, parent: Element, fmt: BuildFmt, state: { last: Element | null }) {
		const r = this.newRun(fmt, state);
		for (const piece of text.split(/(\t|\n)/)) {
			if (!piece) continue;
			if (piece === "\t") r.appendChild(this.xml.createElementNS(W, "w:tab"));
			else if (piece === "\n") r.appendChild(this.xml.createElementNS(W, "w:br"));
			else {
				const t = this.xml.createElementNS(W, "w:t");
				t.setAttributeNS(XML_NS, "xml:space", "preserve");
				t.textContent = piece;
				r.appendChild(t);
			}
		}
		if (r.lastChild && !isW(r.lastChild, "rPr")) parent.appendChild(r);
	}

	/**
	 * Stray text (outside any run span) takes the nearest preceding run's properties, but its bold
	 * and italic follow what the screen shows: Chromium's merges leave such text beside a bold run,
	 * drawn plain, and it must not be saved bold.
	 */
	strayLook(el: Element | null, fmt: BuildFmt, state: { last: Element | null }): BuildFmt {
		if (!fmt.stray || fmt.base || !el || !state.last) return fmt;
		const win = el.ownerDocument.defaultView;
		if (!win || typeof win.getComputedStyle !== "function") return fmt;
		const cs = win.getComputedStyle(el);
		const on = (name: string) => { const x = wKid(state.last!, name); const v = x?.getAttributeNS(W, "val") ?? x?.getAttribute("w:val"); return !!x && v !== "0" && v !== "false" && v !== "off"; };
		const ov = { ...fmt.ov };
		const w = parseInt(cs.fontWeight, 10);
		if (!("fb" in ov) && !isNaN(w) && w < 600 && on("b")) ov.fb = "0";
		if (!("fi" in ov) && cs.fontStyle === "normal" && on("i")) ov.fi = "0";
		return Object.keys(ov).length === Object.keys(fmt.ov).length ? fmt : { ...fmt, ov };
	}

	buildNode(c: Node, parent: Element, fmt: BuildFmt, domP: HTMLElement | null, state: { last: Element | null }) {
		if (c.nodeType === 3) { if (c.nodeValue) this.emitText(c.nodeValue.replace(/\r/g, ""), parent, this.strayLook(c.parentElement, fmt, state), state); return; }
		if (!isEl(c)) return;
		const e = c as HTMLElement;
		const d = e.dataset;
		if (d.filler !== undefined) return;
		if (d.aid !== undefined) {
			const x = this.nodes.get(d.aid);
			if (!x) return;
			if (!this.used.has(d.aid)) { this.used.add(d.aid); parent.appendChild(x); }
			else { const cl = x.cloneNode(true) as Element; parent.appendChild(cl); d.aid = this.reg(cl); this.used.add(d.aid); }
			return;
		}
		if (d.mid !== undefined) {
			const x = this.nodes.get(d.mid);
			if (x && !this.used.has(d.mid)) { this.used.add(d.mid); parent.appendChild(x); }
			return;
		}
		if (d.cid !== undefined) {
			const tpl = this.nodes.get(d.cid);
			if (!tpl) { for (let k = e.firstChild; k; k = k.nextSibling) this.buildNode(k, parent, fmt, domP, state); return; }
			const cl = tpl.cloneNode(false) as Element;
			let target = cl;
			if (tpl.localName === "sdt") {
				for (const k of wKids(tpl)) if (k.localName !== "sdtContent") cl.appendChild(k.cloneNode(true));
				target = this.xml.createElementNS(W, "w:sdtContent");
				cl.appendChild(target);
			}
			for (let k = e.firstChild; k; k = k.nextSibling) this.buildNode(k, target, fmt, domP, state);
			this.mergeRuns(target);
			if (target.firstChild) parent.appendChild(cl);
			return;
		}
		if (d.rid !== undefined) {
			const r = d.rid ? this.nodes.get(d.rid) : undefined;
			const base = r ? wKid(r, "rPr") : null;
			// a run without properties is plain: text after it must not inherit an earlier run's look
			if (r) state.last = base;
			const ov: BuildFmt["ov"] = {};
			for (const o of runOverrides) { const v = d[o.key]; if (v !== undefined) ov[o.key] = v; }
			const f: BuildFmt = { base, ov, stray: !r };
			for (let k = e.firstChild; k; k = k.nextSibling) this.buildNode(k, parent, f, domP, state);
			return;
		}
		const tag = e.tagName;
		if (tag === "BR") {
			if (this.isPlaceholderBr(e, domP)) return;
			const r = this.newRun(fmt, state);
			r.appendChild(this.xml.createElementNS(W, "w:br"));
			parent.appendChild(r);
			return;
		}
		if (tag === "IMG" || tag === "STYLE" || tag === "SCRIPT") return;
		const ov = { ...fmt.ov };
		if (tag === "B" || tag === "STRONG") ov.fb = "1";
		if (tag === "I" || tag === "EM") ov.fi = "1";
		if (tag === "U" || tag === "INS") ov.fu = "1";
		if (tag === "S" || tag === "STRIKE" || tag === "DEL") ov.fs = "1";
		const st = e.style;
		if (st) {
			if (st.fontWeight === "bold" || parseInt(st.fontWeight, 10) >= 600) ov.fb = "1";
			if (st.fontStyle === "italic") ov.fi = "1";
		}
		const f: BuildFmt = { base: fmt.base, ov, stray: fmt.stray };
		for (let k = e.firstChild; k; k = k.nextSibling) this.buildNode(k, parent, f, domP, state);
	}

	/** Merges adjacent runs this editor created when their properties match. */
	mergeRuns(parent: Element) {
		const ser = new XMLSerializer();
		let prev: Element | null = null;
		let prevKey = "";
		for (let c = parent.firstChild; c; ) {
			const next = c.nextSibling;
			if (isW(c, "r") && this.created.has(c)) {
				const rPr = wKid(c, "rPr");
				const key = rPr ? ser.serializeToString(rPr) : "";
				if (prev && key === prevKey) {
					for (const k of Array.from(c.childNodes)) if (!isW(k, "rPr")) prev.appendChild(k);
					parent.removeChild(c);
				} else { prev = c; prevKey = key; }
			} else { prev = null; prevKey = ""; }
			c = next;
		}
	}

	cleanupBookmarks() {
		const starts = Array.from(this.body.getElementsByTagNameNS(W, "bookmarkStart"));
		const ends = Array.from(this.body.getElementsByTagNameNS(W, "bookmarkEnd"));
		const sIds = new Set(starts.map((s) => wAttr(s, "id")));
		const eIds = new Set(ends.map((s) => wAttr(s, "id")));
		for (const s of starts) if (!eIds.has(wAttr(s, "id"))) s.parentNode?.removeChild(s);
		for (const e of ends) if (!sIds.has(wAttr(e, "id"))) e.parentNode?.removeChild(e);
	}

	// ------------------------------------------------------------ text export

	plainText(host: HTMLElement): string {
		const lines: string[] = [];
		host.querySelectorAll<HTMLElement>("p").forEach((p) => lines.push((p.dataset.num ? p.dataset.num + " " : "") + (p.textContent ?? "")));
		return lines.join("\n");
	}
}

// ---------------------------------------------------------------- blank document

export async function blankDocx(): Promise<ArrayBuffer> {
	const zip = new JSZip();
	zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
	zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
	zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
	const heading = (n: number, sz: number) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="${n === 1 ? 360 : 240}" w:after="80"/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${sz}"/></w:rPr></w:style>`;
	zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="PingFang SC" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="120"/></w:pPr><w:rPr><w:sz w:val="56"/></w:rPr></w:style>${heading(1, 32)}${heading(2, 28)}${heading(3, 24)}<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style></w:styles>`);
	zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p/><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`);
	return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}
