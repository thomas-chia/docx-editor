/*
 * Paragraph text of a .docx in document order (body paragraphs, table cells, content
 * controls, text boxes), used by the compare view. Tracked deletions are left out, tracked
 * insertions are included, so the text is what the document reads like now.
 */
import JSZip from "jszip";
import { PKG_REL, W, normPath } from "../engine";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const RECURSE = new Set(["hyperlink", "ins", "moveTo", "smartTag", "customXml", "fldSimple", "sdt", "sdtContent", "dir", "bdo", "r", "drawing", "pict", "object", "txbxContent"]);

export function normalizeText(s: string): string {
	return s.replace(/[\s ]+/g, " ").trim();
}

/** Text of one w:p; paragraphs nested in text boxes are pushed to `nested` instead. */
function paraText(p: Element, nested: Element[]): string {
	let s = "";
	const walk = (n: Element) => {
		for (let c = n.firstChild; c; c = c.nextSibling) {
			if (c.nodeType !== 1) continue;
			const e = c as Element;
			if (e.namespaceURI === MC) {
				if (e.localName === "AlternateContent") { const choice = Array.from(e.children).find((k) => k.localName === "Choice"); if (choice) walk(choice); }
				continue;
			}
			if (e.namespaceURI !== W) { walk(e); continue; }
			const ln = e.localName;
			if (ln === "t") s += e.textContent ?? "";
			else if (ln === "tab" || ln === "ptab") s += "\t";
			else if (ln === "br" || ln === "cr") s += " ";
			else if (ln === "noBreakHyphen") s += "-";
			else if (ln === "p") nested.push(e);
			else if (ln === "tbl") nested.push(e);
			else if (RECURSE.has(ln)) walk(e);
		}
	};
	walk(p);
	return s;
}

export function blockParagraphs(container: Element, out: string[]): void {
	for (let c = container.firstChild; c; c = c.nextSibling) if (c.nodeType === 1) block(c as Element, out);
}

function block(e: Element, out: string[]): void {
	if (e.namespaceURI !== W) return;
	switch (e.localName) {
		case "p": {
			const nested: Element[] = [];
			out.push(paraText(e, nested));
			for (const n of nested) block(n, out);
			break;
		}
		case "tbl":
			for (const tr of Array.from(e.children)) {
				if (tr.localName !== "tr") continue;
				for (const tc of Array.from(tr.children)) if (tc.localName === "tc") blockParagraphs(tc, out);
			}
			break;
		case "sdt": { const sc = Array.from(e.children).find((k) => k.localName === "sdtContent"); if (sc) blockParagraphs(sc, out); break; }
		case "customXml": case "txbxContent": blockParagraphs(e, out); break;
	}
}

/** Paragraph texts of a main document XML (empty paragraphs dropped, whitespace normalized). */
export function paragraphsOfXml(xml: Document): string[] {
	const body = Array.from(xml.documentElement.children).find((k) => k.localName === "body");
	if (!body) return [];
	const out: string[] = [];
	blockParagraphs(body, out);
	return out.map(normalizeText).filter((s) => s.length > 0);
}

/** Loads a .docx and returns its paragraph texts in document order. */
export async function docxParagraphs(data: ArrayBuffer | Uint8Array): Promise<string[]> {
	const zip = await JSZip.loadAsync(data);
	let main = "word/document.xml";
	const rels = zip.file("_rels/.rels");
	if (rels) {
		const rx = new DOMParser().parseFromString(await rels.async("string"), "application/xml");
		for (const r of Array.from(rx.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
			if ((r.getAttribute("Type") ?? "").endsWith("/officeDocument")) main = normPath("", r.getAttribute("Target") ?? main);
		}
	}
	const f = zip.file(main);
	if (!f) throw new Error("Not a Word document (no word/document.xml)");
	const xml = new DOMParser().parseFromString(await f.async("string"), "application/xml");
	if (xml.getElementsByTagName("parsererror").length) throw new Error("Malformed document.xml");
	return paragraphsOfXml(xml);
}
