/*
 * More file types: password protected OOXML (decrypt on open, re-encrypt on save) and
 * legacy .doc (read only, convertible). Registers package codecs with the engine and a
 * small editor feature that shows the read only banner.
 */
import { CodecContext, CodecResult, packageCodecs } from "../engine";
import { editorFeatures } from "../editor";
import { isCfb } from "./cfb";
import { decryptOoxml, encryptOoxml, isEncryptedOoxml, WrongPasswordError } from "./crypto";
import { isLegacyDoc, parseLegacyDoc } from "./legacy-doc";
import { legacyBlocksToDocx } from "./legacy-docx";

export const LEGACY_READ_ONLY = "Legacy .doc files open read only. Use Convert to .docx to edit a copy.";
export const PASSWORD_REQUIRED = "This document is password protected. Open it again and enter the password to view it.";
/** Event dispatched (bubbling) on the editor root when the user asks to convert a legacy .doc. */
export const CONVERT_EVENT = "docx-convert-legacy";

packageCodecs.push({
	name: "encrypted-ooxml",
	async decode(data: Uint8Array, ctx: CodecContext): Promise<CodecResult | null> {
		if (!isCfb(data) || !isEncryptedOoxml(data)) return null;
		let error: string | undefined;
		for (let attempt = 1; ; attempt++) {
			const pw = ctx.askPassword ? await ctx.askPassword({ attempt, error, fileName: ctx.fileName }) : null;
			if (pw === null || pw === undefined) throw new Error(PASSWORD_REQUIRED);
			try {
				const { pkg, session, integrityOk } = decryptOoxml(data, pw);
				if (integrityOk === false) console.warn("[docx-editor] encrypted package integrity check failed; opening anyway");
				return { pkg, encode: (zip) => encryptOoxml(zip, session), info: { encrypted: session.sourceKind } };
			} catch (e) {
				if (e instanceof WrongPasswordError) { error = "Wrong password. Try again."; continue; }
				throw e;
			}
		}
	},
});

packageCodecs.push({
	name: "legacy-doc",
	async decode(data: Uint8Array): Promise<CodecResult | null> {
		if (!isCfb(data) || !isLegacyDoc(data)) return null;
		const blocks = parseLegacyDoc(data);
		const pkg = await legacyBlocksToDocx(blocks);
		return { pkg, readOnly: LEGACY_READ_ONLY, info: { legacyDoc: true, docx: pkg } };
	},
});

editorFeatures.push({
	name: "formats",
	attach(ed) {
		const info = ed.doc.codec?.info;
		if (!info?.legacyDoc) return;
		const d = ed.root.ownerDocument;
		const bar = d.createElement("div");
		bar.className = "docx-legacy-banner";
		const msg = d.createElement("span");
		msg.textContent = "Legacy .doc opened read only";
		const btn = d.createElement("button");
		btn.className = "mod-cta docx-legacy-convert";
		btn.textContent = "Convert to .docx";
		const CE = (d.defaultView as (Window & typeof globalThis) | null)?.CustomEvent ?? CustomEvent;
		btn.addEventListener("click", () => ed.root.dispatchEvent(new CE(CONVERT_EVENT, { bubbles: true, detail: { docx: info.docx } })));
		bar.append(msg, btn);
		ed.root.insertBefore(bar, ed.scroller);
		return () => bar.remove();
	},
});
