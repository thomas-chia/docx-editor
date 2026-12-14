/*
 * Fast text extraction for search: reads word/document.xml (and styles.xml for heading
 * levels) straight from the zip with a tokenizer, without DOM parsing or rendering.
 * No Obsidian imports, so node tests can use it.
 *
 * One block per paragraph that the renderer shows as a <p> inside .docx-body, in the same
 * order: body paragraphs, table cell paragraphs (row by row), content control paragraphs.
 * Text box paragraphs belong to the paragraph that anchors them (the renderer shows them
 * inside that paragraph); mc:Fallback copies, deleted text and field codes are skipped.
 */
import JSZip from "jszip";
import { packageCodecs } from "../engine";

export interface TextBlock {
	/** paragraph text */
	t: string;
	/** heading level 1 to 9 when the paragraph is a heading (style "heading N" or an outline level) */
	h?: number;
}

const W_NS = ["http://schemas.openxmlformats.org/wordprocessingml/2006/main", "http://purl.oclc.org/ooxml/wordprocessingml/main"];
const ENT: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };
export function decodeXml(s: string): string {
	if (s.indexOf("&") === -1) return s;
	return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, e: string) =>
		e[0] === "#" ? String.fromCodePoint(e[1] === "x" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ENT[e]);
}

function wPrefix(xml: string): string {
	const head = xml.slice(0, 4000);
	for (const ns of W_NS) {
		const m = new RegExp(`xmlns(?::([\\w.-]+))?="${ns.replace(/[.]/g, "\\.")}"`).exec(head);
		if (m) return m[1] ? m[1] + ":" : "";
	}
	return "w:";
}
const attr = (attrs: string, name: string): string | null => {
	const m = new RegExp(`(?:^|\\s)(?:[\\w.-]+:)?${name}\\s*=\\s*("([^"]*)"|'([^']*)')`).exec(attrs);
	return m ? decodeXml(m[2] ?? m[3] ?? "") : null;
};

interface StyleDef { name: string; basedOn: string | null; outline: number | null }
/** Heading level per paragraph style id, from styles.xml: "heading N" names or outline levels through basedOn. */
export function headingStyles(stylesXml: string | null): Map<string, number> {
	const out = new Map<string, number>();
	if (!stylesXml) return out;
	const w = wPrefix(stylesXml);
	const defs = new Map<string, StyleDef>();
	const re = new RegExp(`<${w}style\\b([^>]*)>([\\s\\S]*?)</${w}style>`, "g");
	for (let m = re.exec(stylesXml); m; m = re.exec(stylesXml)) {
		if (attr(m[1], "type") !== "paragraph") continue;
		const id = attr(m[1], "styleId");
		if (!id) continue;
		const body = m[2];
		const name = (/<[\w.-]*:?name\b([^>]*)\/?>/.exec(body) && attr(/<[\w.-]*:?name\b([^>]*)\/?>/.exec(body)![1], "val")) || id;
		const based = /<[\w.-]*:?basedOn\b([^>]*)\/?>/.exec(body);
		const ol = /<[\w.-]*:?outlineLvl\b([^>]*)\/?>/.exec(body);
		defs.set(id, { name, basedOn: based ? attr(based[1], "val") : null, outline: ol ? parseInt(attr(ol[1], "val") ?? "9", 10) : null });
	}
	for (const [id] of defs) {
		const lvl = styleHeadingLevel(defs, id);
		if (lvl) out.set(id, lvl);
	}
	return out;
}
function styleHeadingLevel(defs: Map<string, StyleDef>, id: string): number | null {
	const seen = new Set<string>();
	for (let cur: string | null = id; cur && !seen.has(cur); ) {
		seen.add(cur);
		const d = defs.get(cur);
		if (!d) break;
		const hm = /^heading\s*(\d)$/i.exec(d.name.trim());
		if (hm) return parseInt(hm[1], 10) || null;
		if (d.outline !== null && !isNaN(d.outline)) return d.outline >= 0 && d.outline < 9 ? d.outline + 1 : null;
		cur = d.basedOn;
	}
	return null;
}

/** Extracts paragraph blocks from document.xml text. */
export function extractBlocks(documentXml: string, headings: Map<string, number>): TextBlock[] {
	const w = wPrefix(documentXml);
	const blocks: TextBlock[] = [];
	const re = /<(\/?)([\w.-]+:)?([\w.-]+)([^>]*?)(\/?)>|([^<]+)/g;
	let inBody = false, pDepth = 0, inT = false, skip = 0, pprChange = 0, ppr = 0;
	// table cells: a vertically merged continuation cell is not rendered, so its paragraphs are not blocks
	const cells: boolean[] = [];
	let tcPr = 0;
	let cur: { t: string; style: string | null; ol: number | null } | null = null;
	for (let m = re.exec(documentXml); m; m = re.exec(documentXml)) {
		if (m[6] !== undefined) { if (inT && !skip && cur) cur.t += decodeXml(m[6]); continue; }
		const close = m[1] === "/", self = m[5] === "/", prefix = m[2] ?? "", local = m[3], attrs = m[4];
		if (local === "Fallback") { if (!self) skip += close ? -1 : 1; continue; }
		if (prefix !== w) continue;
		if (local === "body") { inBody = !close; continue; }
		if (!inBody) continue;
		switch (local) {
			case "tc": if (!self) { if (close) cells.pop(); else cells.push(false); } break;
			case "tcPr": if (!self) tcPr += close ? -1 : 1; break;
			case "vMerge": if (tcPr && cells.length && !close && pDepth === 0) cells[cells.length - 1] = attr(attrs, "val") !== "restart"; break;
			case "p":
				if (cells.length && cells[cells.length - 1]) { if (!self) pDepth += close ? -1 : 1; if (!close && !self && pDepth === 1) cur = null; break; }
				if (self) { if (pDepth === 0) blocks.push({ t: "" }); break; }
				if (!close) { pDepth++; if (pDepth === 1) cur = { t: "", style: null, ol: null }; }
				else if (--pDepth === 0 && cur) {
					const b: TextBlock = { t: cur.t };
					const lvl = cur.ol !== null ? (cur.ol < 9 ? cur.ol + 1 : null) : cur.style ? headings.get(cur.style) ?? null : null;
					if (lvl) b.h = lvl;
					blocks.push(b);
					cur = null;
				}
				break;
			case "pPr": if (!self) ppr = Math.max(0, ppr + (close ? -1 : 1)); break;
			case "pPrChange": if (!self) pprChange += close ? -1 : 1; break;
			case "pStyle": if (pDepth === 1 && ppr === 1 && !pprChange && cur && !close) cur.style = attr(attrs, "val"); break;
			case "outlineLvl": if (pDepth === 1 && ppr === 1 && !pprChange && cur && !close) { const v = parseInt(attr(attrs, "val") ?? "", 10); if (!isNaN(v)) cur.ol = v; } break;
			case "t": inT = !close && !self; break;
			case "tab": if (!close && cur && !skip && !ppr) cur.t += "\t"; break;
			case "br": case "cr": if (!close && cur && !skip) cur.t += " "; break;
			case "noBreakHyphen": if (!close && cur && !skip) cur.t += "‑"; break;
		}
	}
	return blocks;
}

/** Main document part path from _rels/.rels (usually word/document.xml). */
async function mainPartPath(zip: JSZip): Promise<string> {
	const rels = await zip.file("_rels/.rels")?.async("string");
	if (rels) {
		const re = /<Relationship\b([^>]*)\/?>/g;
		for (let m = re.exec(rels); m; m = re.exec(rels)) {
			if ((attr(m[1], "Type") ?? "").endsWith("/officeDocument")) return (attr(m[1], "Target") ?? "word/document.xml").replace(/^\//, "");
		}
	}
	return "word/document.xml";
}

/**
 * Blocks of a Word file. Package codecs registered with the engine run first (legacy .doc
 * becomes the same package the view renders); a password protected file throws, since search
 * never prompts.
 */
export async function extractDocxText(data: ArrayBuffer | Uint8Array): Promise<TextBlock[]> {
	let u = data instanceof Uint8Array ? data : new Uint8Array(data);
	for (const c of packageCodecs) { const r = await c.decode(u, {}); if (r) { u = r.pkg; break; } }
	const zip = await JSZip.loadAsync(u);
	const main = await mainPartPath(zip);
	const xml = await zip.file(main)?.async("string");
	if (!xml) throw new Error("no " + main);
	const dir = main.includes("/") ? main.slice(0, main.lastIndexOf("/") + 1) : "";
	const styles = (await zip.file(dir + "styles.xml")?.async("string")) ?? null;
	return extractBlocks(xml, headingStyles(styles));
}

/** Case folding that keeps string length (so offsets in the folded text are offsets in the original). */
export function fold(s: string): string {
	let out = "";
	for (const ch of s) { const l = ch.toLowerCase(); out += l.length === ch.length ? l : ch; }
	return out;
}

/** Normalizes a heading for comparing a link subpath with a document heading, like Obsidian's heading links. */
export function headingKey(s: string): string {
	return fold(s.replace(/[#|^\\%[\]:]/g, " ").replace(/\s+/g, " ").trim());
}
