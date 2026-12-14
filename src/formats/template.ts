/* Main part content types of the Word package flavours, and template → document conversion. */
import JSZip from "jszip";
import { PKG_REL, normPath } from "../engine";

export const MAIN_CT = {
	docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
	dotx: "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
	docm: "application/vnd.ms-word.document.macroEnabled.main+xml",
	dotm: "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
};
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const REL_VBA = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
const REL_KEYMAP = "http://schemas.microsoft.com/office/2006/relationships/keyMapCustomizations";
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

async function mainPartPath(zip: JSZip): Promise<string> {
	const rels = await zip.file("_rels/.rels")?.async("string");
	if (rels) {
		const x = new DOMParser().parseFromString(rels, "application/xml");
		for (const r of Array.from(x.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
			if ((r.getAttribute("Type") ?? "").endsWith("/officeDocument")) return normPath("", r.getAttribute("Target") ?? "");
		}
	}
	return "word/document.xml";
}

const ser = (d: XMLDocument) => XML_DECL + new XMLSerializer().serializeToString(d).replace(/^\s*<\?xml[^>]*\?>\s*/, "");

/** Content type of the main document part ("" when not declared). */
export async function mainContentType(data: Uint8Array | ArrayBuffer): Promise<string> {
	const zip = await JSZip.loadAsync(data);
	const main = "/" + (await mainPartPath(zip));
	const ct = await zip.file("[Content_Types].xml")?.async("string");
	if (!ct) return "";
	const x = new DOMParser().parseFromString(ct, "application/xml");
	const o = Array.from(x.getElementsByTagNameNS(CT_NS, "Override")).find((e) => (e.getAttribute("PartName") ?? "").toLowerCase() === main.toLowerCase());
	return o?.getAttribute("ContentType") ?? "";
}

/**
 * Turns a .dotx / .dotm package into a .docx package: the main part content type becomes
 * the document type. A .docx cannot carry macros, so a .dotm's VBA project (vbaProject.bin,
 * its relationships, vbaData.xml) and macro key bindings are left out; every other part is
 * copied unchanged.
 */
export async function templateToDocument(data: Uint8Array | ArrayBuffer): Promise<{ bytes: Uint8Array; removedMacros: boolean }> {
	const zip = await JSZip.loadAsync(data);
	const main = await mainPartPath(zip);
	const ctText = await zip.file("[Content_Types].xml")?.async("string");
	if (!ctText) throw new Error("This package has no [Content_Types].xml.");
	const ct = new DOMParser().parseFromString(ctText, "application/xml");
	const overrides = Array.from(ct.getElementsByTagNameNS(CT_NS, "Override"));
	const mainOv = overrides.find((e) => (e.getAttribute("PartName") ?? "").toLowerCase() === "/" + main.toLowerCase());
	if (mainOv) mainOv.setAttribute("ContentType", MAIN_CT.docx);
	else {
		const o = ct.createElementNS(CT_NS, "Override");
		o.setAttribute("PartName", "/" + main);
		o.setAttribute("ContentType", MAIN_CT.docx);
		ct.documentElement.appendChild(o);
	}
	// strip the VBA project and what depends on it
	const dir = main.includes("/") ? main.slice(0, main.lastIndexOf("/")) : "";
	const relsPath = (dir ? dir + "/" : "") + "_rels/" + main.slice(main.lastIndexOf("/") + 1) + ".rels";
	const relsText = await zip.file(relsPath)?.async("string");
	let removedMacros = false;
	if (relsText) {
		const rels = new DOMParser().parseFromString(relsText, "application/xml");
		const removeParts: string[] = [];
		for (const r of Array.from(rels.getElementsByTagNameNS(PKG_REL, "Relationship"))) {
			const type = r.getAttribute("Type") ?? "";
			if (type !== REL_VBA && type !== REL_KEYMAP) continue;
			if (r.getAttribute("TargetMode") !== "External") removeParts.push(normPath(dir, r.getAttribute("Target") ?? ""));
			r.parentNode?.removeChild(r);
			removedMacros = true;
		}
		for (const part of [...removeParts]) {
			// parts the removed part points to (vbaProject.bin → vbaData.xml)
			const pd = part.includes("/") ? part.slice(0, part.lastIndexOf("/")) : "";
			const sub = (pd ? pd + "/" : "") + "_rels/" + part.slice(part.lastIndexOf("/") + 1) + ".rels";
			const st = await zip.file(sub)?.async("string");
			if (st) {
				const sx = new DOMParser().parseFromString(st, "application/xml");
				for (const r of Array.from(sx.getElementsByTagNameNS(PKG_REL, "Relationship"))) if (r.getAttribute("TargetMode") !== "External") removeParts.push(normPath(pd, r.getAttribute("Target") ?? ""));
				zip.remove(sub);
			}
		}
		if (removedMacros) {
			zip.file(relsPath, ser(rels));
			for (const part of removeParts) {
				zip.remove(part);
				for (const o of overrides) if ((o.getAttribute("PartName") ?? "").toLowerCase() === "/" + part.toLowerCase()) o.parentNode?.removeChild(o);
			}
			// a Default for .bin that only served the VBA project goes too
			const binLeft = Object.keys(zip.files).some((n) => /\.bin$/i.test(n) && !zip.files[n].dir);
			for (const d of Array.from(ct.getElementsByTagNameNS(CT_NS, "Default"))) {
				if ((d.getAttribute("Extension") ?? "").toLowerCase() === "bin" && /vbaProject/i.test(d.getAttribute("ContentType") ?? "") && !binLeft) d.parentNode?.removeChild(d);
			}
		}
	}
	zip.file("[Content_Types].xml", ser(ct));
	return { bytes: await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }), removedMacros };
}
