/*
 * Word to Markdown conversion from the parsed package (DocxDocument), not from the rendered
 * page: headings, paragraphs, bold / italic / strike, links, bulleted and numbered lists with
 * nesting, GFM tables, images (handed to a callback that stores them), footnotes as [^n].
 * No Obsidian imports, so node tests can run it.
 */
import { BULLETS, DocxDocument, Part, R, RunProps, W, A, V, formatNumber, isEl, isSafeUrl, wAttr, wKid, wKids } from "../engine";

export interface MarkdownOptions {
	/** base name for extracted images ("<base> image 1.png") */
	baseName: string;
	/** stores an extracted image and returns the Markdown that embeds it */
	saveImage(bytes: Uint8Array, name: string, zipPath: string): Promise<string>;
}

interface Seg { text: string; b: boolean; i: boolean; s: boolean; href: string | null; raw?: boolean }
interface Out { kind: "heading" | "para" | "list" | "table" | "empty"; md: string; level?: number }

const MIME_EXT: Record<string, string> = { jpeg: "jpg" };

export function escapeMd(s: string, inTable = false): string {
	let out = s.replace(/[\\`*_[\]$]/g, "\\$&").replace(/~~/g, "\\~\\~").replace(/==/g, "\\=\\=").replace(/%%/g, "\\%\\%")
		.replace(/<(?=[A-Za-z/!?])/g, "\\<").replace(/#(?=[^\s#])/g, "\\#");
	if (inTable) out = out.replace(/\|/g, "\\|");
	return out;
}
/** Escapes what would turn the start of a line into a block marker. */
function escapeLineStart(s: string): string {
	return s.replace(/^(\s*)([-+>]|#+|\d+[.)])(?=\s|$)/, (_m, sp, mk) => sp + (/^\d/.test(mk) ? mk.replace(/([.)])$/, "\\$1") : "\\" + mk));
}

export class MarkdownConverter {
	counters = new Map<string, number[]>();
	footnoteIds = new Map<string, number>();
	footnoteDefs: string[] = [];
	images = new Map<string, string>();
	imageCount = 0;
	lastListLevel = -1;
	inTable = 0;
	constructor(public doc: DocxDocument, public opts: MarkdownOptions) {}

	async convert(): Promise<string> {
		const blocks = await this.blocks(this.doc.body, this.doc.mainPart);
		let md = "";
		let prev: Out | null = null;
		for (const b of blocks) {
			if (b.kind === "empty") { prev = b; continue; }
			if (md) md += prev && prev.kind === "list" && b.kind === "list" ? "\n" : "\n\n";
			md += b.md;
			prev = b;
		}
		if (this.footnoteDefs.length) md += "\n\n" + this.footnoteDefs.join("\n");
		return md.replace(/\n{3,}/g, "\n\n").trim() + "\n";
	}

	async blocks(container: Element, part: Part): Promise<Out[]> {
		const out: Out[] = [];
		for (let c = container.firstChild; c; c = c.nextSibling) {
			if (!isEl(c) || c.namespaceURI !== W) continue;
			switch (c.localName) {
				case "p": out.push(await this.para(c, part)); break;
				case "tbl": this.lastListLevel = -1; out.push({ kind: "table", md: await this.table(c, part) }); break;
				case "sdt": { const content = wKid(c, "sdtContent"); if (content) out.push(...(await this.blocks(content, part))); break; }
				case "customXml": out.push(...(await this.blocks(c, part))); break;
			}
		}
		return out;
	}

	headingLevel(p: Element, styleId: string | null): number | null {
		const ol = wAttr(wKid(wKid(p, "pPr"), "outlineLvl"), "val");
		if (ol !== null) { const v = parseInt(ol, 10); return v >= 0 && v < 9 ? v + 1 : null; }
		if (!styleId) return null;
		const name = this.doc.styles.name(styleId).trim();
		if (/^title$/i.test(name)) return 1;
		const hm = /^heading\s*(\d)$/i.exec(name);
		if (hm) return parseInt(hm[1], 10) || null;
		for (const s of this.doc.styles.chain(styleId).reverse()) {
			const o = wAttr(wKid(wKid(s, "pPr"), "outlineLvl"), "val");
			if (o !== null) { const v = parseInt(o, 10); return v >= 0 && v < 9 ? v + 1 : null; }
		}
		return null;
	}

	/** The list label Word shows (same counting as the engine's renumber). */
	listLabel(numId: string, ilvl: number): { ordered: boolean; label: string } {
		const lvl = this.doc.numbering.level(numId, ilvl)!;
		let c = this.counters.get(numId);
		if (!c) { c = []; this.counters.set(numId, c); }
		for (let k = 0; k < ilvl; k++) if (c[k] === undefined) c[k] = this.doc.numbering.level(numId, k)?.start ?? 1;
		c[ilvl] = c[ilvl] === undefined ? lvl.start : c[ilvl] + 1;
		c.length = ilvl + 1;
		if (lvl.fmt === "bullet" || lvl.fmt === "none") return { ordered: false, label: lvl.fmt === "none" ? "" : [...lvl.text].map((ch) => BULLETS[ch] ?? ch).join("") };
		const label = lvl.text.replace(/%(\d)/g, (_m, d) => { const k = parseInt(d, 10) - 1; const l = this.doc.numbering.level(numId, k); return formatNumber(c![k] ?? l?.start ?? 1, l?.fmt ?? "decimal"); });
		const simple = (lvl.fmt === "decimal" || lvl.fmt === "decimalZero") && new RegExp(`^%${ilvl + 1}[.)]$`).test(lvl.text);
		return { ordered: simple, label: simple ? String(c[ilvl]) + (lvl.text.endsWith(")") ? ")" : ".") : label };
	}

	async para(p: Element, part: Part): Promise<Out> {
		const r = this.doc.resolvePara(p);
		const level = this.headingLevel(p, r.styleId);
		const ctx = level ? "heading" : r.lvl && r.numId ? "list" : "para";
		let text = await this.inline(p, r.run, part, ctx !== "para" || this.inTable > 0, !!level);
		text = text.replace(/^\s+/, "").replace(/\s+$/, "");
		if (level && !this.inTable) {
			this.lastListLevel = -1;
			if (!text) return { kind: "empty", md: "" };
			let prefix = "";
			if (r.lvl && r.numId) { const l = this.listLabel(r.numId, r.ilvl); prefix = l.label ? l.label + " " : ""; }
			return { kind: "heading", level, md: "#".repeat(Math.min(6, level)) + " " + escapeMdText(prefix) + text };
		}
		if (r.lvl && r.numId) {
			const { ordered, label } = this.listLabel(r.numId, r.ilvl);
			if (this.inTable) return { kind: "para", md: (label ? escapeMdText(label) + " " : "") + text };
			if (!text) { return { kind: "empty", md: "" }; }
			const depth = Math.max(0, Math.min(r.ilvl, this.lastListLevel + 1));
			this.lastListLevel = depth;
			const marker = ordered ? label : "-";
			const extra = !ordered && label && !/^[•▪◦■□➢✓❖➔❑·o\-*]$/.test(label) ? escapeMdText(label) + " " : "";
			return { kind: "list", md: "    ".repeat(depth) + marker + " " + extra + text };
		}
		this.lastListLevel = -1;
		if (!text) return { kind: "empty", md: "" };
		return { kind: "para", md: this.inTable ? text : escapeLineStart(text) };
	}

	/** Inline Markdown of a paragraph. `oneLine` turns breaks into <br>. */
	async inline(p: Element, paraRun: RunProps, part: Part, oneLine: boolean, isHeading: boolean): Promise<string> {
		const segs: Seg[] = [];
		await this.collect(p, paraRun, part, null, segs, isHeading);
		return renderSegs(segs, this.inTable > 0).replace(/\u0000BR\u0000/g, oneLine ? "<br>" : "  \n");
	}

	async collect(node: Element, paraRun: RunProps, part: Part, href: string | null, segs: Seg[], isHeading: boolean): Promise<void> {
		for (let c = node.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if (c.namespaceURI !== W) {
				if (c.localName === "AlternateContent") { const ch = Array.from(c.children).find((x) => x.localName === "Choice"); if (ch) await this.collect(ch, paraRun, part, href, segs, isHeading); }
				continue;
			}
			switch (c.localName) {
				case "r": await this.run(c, paraRun, part, href, segs, isHeading); break;
				case "hyperlink": {
					const rid = c.getAttributeNS(R, "id") ?? c.getAttribute("r:id");
					const rel = rid ? part.rels.get(rid) : undefined;
					await this.collect(c, paraRun, part, rel?.external && isSafeUrl(rel.target) ? rel.target : href, segs, isHeading);
					break;
				}
				case "ins": case "smartTag": case "customXml": case "fldSimple": case "dir": case "bdo": case "moveTo":
					await this.collect(c, paraRun, part, href, segs, isHeading); break;
				case "sdt": { const content = wKid(c, "sdtContent"); if (content) await this.collect(content, paraRun, part, href, segs, isHeading); break; }
			}
		}
	}

	async run(r: Element, paraRun: RunProps, part: Part, href: string | null, segs: Seg[], isHeading: boolean): Promise<void> {
		const p = this.doc.runProps(r, paraRun);
		const fmt = { b: !isHeading && !!p.b && !paraRun.b, i: !isHeading && !!p.i && !paraRun.i, s: !!p.strike, href };
		const push = (text: string, raw = false) => {
			const last = segs[segs.length - 1];
			if (!raw && last && !last.raw && last.b === fmt.b && last.i === fmt.i && last.s === fmt.s && last.href === fmt.href) last.text += text;
			else segs.push({ text, ...fmt, raw });
		};
		for (let c = r.firstChild; c; c = c.nextSibling) {
			if (!isEl(c)) continue;
			if (c.namespaceURI !== W) { if (c.localName === "AlternateContent") { const ch = Array.from(c.children).find((x) => x.localName === "Choice"); const d = ch ? Array.from(ch.getElementsByTagNameNS(W, "drawing"))[0] : null; if (d) push(await this.image(d, part), true); } continue; }
			switch (c.localName) {
				case "t": push(c.textContent ?? ""); break;
				case "tab": push(" "); break;
				case "br": { const t = wAttr(c, "type"); if (!t || t === "textWrapping") segs.push({ text: "\u0000BR\u0000", ...fmt, raw: true }); break; }
				case "cr": segs.push({ text: "\u0000BR\u0000", ...fmt, raw: true }); break;
				case "noBreakHyphen": push("\u2011"); break;
				case "drawing": case "pict": case "object": { const img = await this.image(c, part); if (img) push(img, true); break; }
				case "footnoteReference": case "endnoteReference": {
					const n = await this.footnote(c.localName === "footnoteReference" ? "footnotes" : "endnotes", wAttr(c, "id") ?? "");
					if (n) push(`[^${n}]`, true);
					break;
				}
			}
		}
	}

	async image(drawing: Element, part: Part): Promise<string> {
		const ids = Array.from(drawing.getElementsByTagNameNS(A, "blip")).map((b) => b.getAttributeNS(R, "embed") ?? b.getAttribute("r:embed")).filter(Boolean) as string[];
		if (!ids.length) for (const im of Array.from(drawing.getElementsByTagNameNS(V, "imagedata"))) { const id = im.getAttributeNS(R, "id") ?? im.getAttribute("r:id"); if (id) ids.push(id); }
		const rel = ids.length ? part.rels.get(ids[0]) : undefined;
		if (!rel || rel.external) return "";
		if (this.images.has(rel.target)) return this.images.get(rel.target)!;
		const f = this.doc.zip.file(rel.target);
		if (!f) return "";
		const bytes = await f.async("uint8array");
		let ext = (rel.target.split(".").pop() ?? "png").toLowerCase();
		ext = MIME_EXT[ext] ?? ext;
		const name = `${this.opts.baseName} image ${++this.imageCount}.${ext}`;
		const link = await this.opts.saveImage(bytes, name, rel.target);
		this.images.set(rel.target, link);
		return link;
	}

	async footnote(kind: "footnotes" | "endnotes", id: string): Promise<number | null> {
		const key = kind + ":" + id;
		if (this.footnoteIds.has(key)) return this.footnoteIds.get(key)!;
		const dir = this.doc.mainPart.dir;
		const path = (dir ? dir + "/" : "") + kind + ".xml";
		const xml = await this.doc.parseXml(path);
		if (!xml) return null;
		const tag = kind === "footnotes" ? "footnote" : "endnote";
		const el = wKids(xml.documentElement, tag).find((f) => wAttr(f, "id") === id);
		if (!el) return null;
		const n = this.footnoteIds.size + 1;
		this.footnoteIds.set(key, n);
		const part = await this.doc.loadRels(path);
		const texts: string[] = [];
		for (const p of wKids(el, "p")) {
			const r = this.doc.resolvePara(p);
			const t = (await this.inline(p, r.run, part, true, false)).trim();
			if (t) texts.push(t);
		}
		this.footnoteDefs[n - 1] = `[^${n}]: ${texts.join(" ") || " "}`;
		return n;
	}

	async table(tbl: Element, part: Part): Promise<string> {
		this.inTable++;
		try {
			const rows: string[][] = [];
			for (const tr of wKids(tbl, "tr")) {
				const row: string[] = [];
				const before = parseInt(wAttr(wKid(wKid(tr, "trPr"), "gridBefore"), "val") ?? "0", 10) || 0;
				for (let k = 0; k < before; k++) row.push("");
				for (const tc of wKids(tr, "tc")) {
					const tcPr = wKid(tc, "tcPr");
					const span = parseInt(wAttr(wKid(tcPr, "gridSpan"), "val") ?? "1", 10) || 1;
					const vm = wKid(tcPr, "vMerge");
					const cont = vm && wAttr(vm, "val") !== "restart";
					let text = "";
					if (!cont) {
						const parts: string[] = [];
						for (let c = tc.firstChild; c; c = c.nextSibling) {
							if (!isEl(c) || c.namespaceURI !== W) continue;
							if (c.localName === "p") { const o = await this.para(c, part); if (o.md) parts.push(o.md); }
							else if (c.localName === "tbl") parts.push(await this.flatTable(c, part));
							else if (c.localName === "sdt") { const content = wKid(c, "sdtContent"); if (content) for (const o of await this.blocks(content, part)) if (o.md) parts.push(o.md); }
						}
						text = parts.join("<br>").replace(/\n/g, "<br>");
					}
					row.push(text);
					for (let k = 1; k < span; k++) row.push("");
				}
				rows.push(row);
			}
			if (!rows.length) return "";
			const cols = Math.max(...rows.map((r) => r.length));
			const line = (r: string[]) => "| " + Array.from({ length: cols }, (_, k) => r[k] || " ").join(" | ") + " |";
			return [line(rows[0]), "| " + Array(cols).fill("---").join(" | ") + " |", ...rows.slice(1).map(line)].join("\n");
		} finally { this.inTable--; }
	}

	async flatTable(tbl: Element, part: Part): Promise<string> {
		const cells: string[] = [];
		for (const tc of Array.from(tbl.getElementsByTagNameNS(W, "tc"))) {
			const t: string[] = [];
			for (const p of wKids(tc, "p")) { const o = await this.para(p, part); if (o.md) t.push(o.md); }
			if (t.length) cells.push(t.join(" "));
		}
		return cells.join(" / ");
	}
}

function escapeMdText(s: string): string { return escapeMd(s); }

/** Turns formatted segments into Markdown, opening and closing markers minimally and keeping spaces outside them. */
export function renderSegs(segs: Seg[], inTable: boolean): string {
	let out = "";
	let link: string | null = null;
	let open: ("~~" | "**" | "*")[] = [];
	const closeAll = (keep: Set<string>) => {
		const trail = /\s*$/.exec(out)![0];
		out = out.slice(0, out.length - trail.length);
		while (open.length && !open.every((m) => keep.has(m))) out += open.pop();
		out += trail;
	};
	const closeLink = () => { if (link === null) return; closeAll(new Set()); const trail = /\s*$/.exec(out)![0]; out = out.slice(0, out.length - trail.length) + `](${link.replace(/ /g, "%20").replace(/\)/g, "%29")})` + trail; link = null; };
	for (const s of segs) {
		const visible = s.raw || s.text.trim().length > 0;
		if (!visible) { out += escapeMd(s.text, inTable); continue; }
		if (s.href !== link) { closeLink(); }
		const want: ("~~" | "**" | "*")[] = [];
		if (s.s) want.push("~~"); if (s.b) want.push("**"); if (s.i) want.push("*");
		closeAll(new Set(want));
		const lead = s.raw ? "" : /^\s*/.exec(s.text)![0];
		out += lead;
		if (s.href !== null && link === null) { out += "["; link = s.href; }
		for (const m of want) if (!open.includes(m)) { out += m; open.push(m); }
		out += s.raw ? s.text : escapeMd(s.text.slice(lead.length), inTable);
	}
	closeAll(new Set());
	closeLink();
	return out;
}

export async function docxToMarkdown(doc: DocxDocument, opts: MarkdownOptions): Promise<string> {
	return new MarkdownConverter(doc, opts).convert();
}
