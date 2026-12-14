/*
 * Printing: builds a print-only root next to the app with one clipped box per page, each
 * holding a copy of the paginated page container shifted so that exactly that page shows.
 * @page rules give every printed page the document's paper size with no margins, and
 * print CSS hides everything else (toolbar, the app around the editor).
 */
import type { PageBox } from "./paginate";

export function buildPrintRoot(page: HTMLElement, pages: PageBox[]): () => void {
	const d = page.ownerDocument;
	// a print started while an earlier one was still being cleaned up replaces it
	d.querySelectorAll(".docx-print-root, style.docx-print-style").forEach((e) => e.remove());
	const root = d.createElement("div");
	root.className = "docx-print-root";
	const style = d.createElement("style");
	style.className = "docx-print-style";
	const sizes = new Map<string, string>();
	for (const pg of pages) {
		const key = `${Math.round(pg.w * 100) / 100}x${Math.round(pg.h * 100) / 100}`;
		if (!sizes.has(key)) sizes.set(key, "docx-size-" + sizes.size);
	}
	const rules: string[] = [];
	if (sizes.size === 1) {
		const [k] = [...sizes.keys()];
		const [w, h] = k.split("x");
		rules.push(`@page { size: ${w}px ${h}px; margin: 0; }`);
	} else {
		for (const [k, name] of sizes) { const [w, h] = k.split("x"); rules.push(`@page ${name} { size: ${w}px ${h}px; margin: 0; }`); }
		const [k0] = [...sizes.keys()]; const [w0, h0] = k0.split("x");
		rules.push(`@page { size: ${w0}px ${h0}px; margin: 0; }`);
	}
	style.textContent = rules.join("\n");
	const src = page.cloneNode(true) as HTMLElement;
	src.querySelectorAll("[contenteditable]").forEach((e) => e.removeAttribute("contenteditable"));
	src.removeAttribute("contenteditable");
	src.querySelectorAll(".docx-pg-probe").forEach((e) => e.remove());
	src.style.setProperty("zoom", "1");
	for (const pg of pages) {
		const box = d.createElement("div");
		box.className = "docx-print-page";
		box.style.width = Math.floor(pg.w) - 1 + "px";
		box.style.height = Math.floor(pg.h) - 1 + "px"; // never taller than the paper (Chrome rounds page boxes down)
		if (sizes.size > 1) box.style.setProperty("page", sizes.get(`${Math.round(pg.w * 100) / 100}x${Math.round(pg.h * 100) / 100}`)!);
		const c = src.cloneNode(true) as HTMLElement;
		c.style.position = "absolute";
		c.style.margin = "0";
		c.style.top = -pg.top + "px";
		c.style.left = -pg.left + "px";
		box.appendChild(c);
		root.appendChild(box);
	}
	d.head.appendChild(style);
	d.body.appendChild(root);
	d.body.classList.add("docx-printing");
	d.documentElement.classList.add("docx-printing-html");
	return () => {
		if (!root.isConnected) return; // already replaced by a newer print
		root.remove(); style.remove();
		d.body.classList.remove("docx-printing");
		d.documentElement.classList.remove("docx-printing-html");
	};
}
