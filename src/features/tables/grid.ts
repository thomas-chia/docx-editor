/*
 * Grid model of a rendered table (HTML rowSpan / colSpan resolved into slots) and helpers
 * to walk table rows and cells in the XML, including rows and cells wrapped in content
 * controls (w:sdt) or custom XML.
 */
import { W, isW, wKids } from "../../engine";

export interface GCell { td: HTMLTableCellElement; r0: number; c0: number; rs: number; cs: number; pad: boolean }
export interface Grid {
	table: HTMLTableElement;
	rows: HTMLTableRowElement[];
	m: (GCell | null)[][];
	cells: GCell[]; // anchors in reading order (row major)
	byTd: Map<HTMLTableCellElement, GCell>;
	nCols: number;
	hdr: number; // leading header rows (data-hdr="1")
}

export function ownRows(table: HTMLTableElement): HTMLTableRowElement[] {
	const out: HTMLTableRowElement[] = [];
	for (const sec of Array.from(table.children)) {
		if (sec.tagName === "TR") out.push(sec as HTMLTableRowElement);
		else if (sec.tagName === "TBODY" || sec.tagName === "THEAD" || sec.tagName === "TFOOT") {
			for (const tr of Array.from(sec.children)) if (tr.tagName === "TR") out.push(tr as HTMLTableRowElement);
		}
	}
	return out;
}

export function ownCells(tr: HTMLTableRowElement): HTMLTableCellElement[] {
	return Array.from(tr.children).filter((c) => c.tagName === "TD" || c.tagName === "TH") as HTMLTableCellElement[];
}

export function buildGrid(table: HTMLTableElement): Grid {
	const rows = ownRows(table);
	const m: (GCell | null)[][] = rows.map(() => []);
	const cells: GCell[] = [];
	const byTd = new Map<HTMLTableCellElement, GCell>();
	let nCols = 0;
	rows.forEach((tr, r) => {
		let c = 0;
		for (const td of ownCells(tr)) {
			while (m[r][c]) c++;
			const cs = Math.max(1, td.colSpan || 1);
			const rs = Math.max(1, Math.min(td.rowSpan || 1, rows.length - r));
			const g: GCell = { td, r0: r, c0: c, rs, cs, pad: td.dataset.pad !== undefined };
			for (let dr = 0; dr < rs; dr++) for (let dc = 0; dc < cs; dc++) m[r + dr][c + dc] = g;
			cells.push(g);
			byTd.set(td, g);
			c += cs;
			nCols = Math.max(nCols, c);
		}
	});
	for (const row of m) for (let c = 0; c < nCols; c++) if (row[c] === undefined) row[c] = null;
	let hdr = 0;
	while (hdr < rows.length && rows[hdr].dataset.hdr === "1") hdr++;
	return { table, rows, m, cells, byTd, nCols, hdr };
}

export function colWidths(table: HTMLTableElement): number[] {
	const cg = Array.from(table.children).find((c) => c.tagName === "COLGROUP");
	if (!cg) return [];
	return Array.from(cg.children).map((c) => {
		const el = c as HTMLElement;
		const w = parseInt(el.dataset.w ?? "", 10);
		if (!isNaN(w)) return w;
		const px = parseFloat(el.style.width);
		return isNaN(px) ? 0 : Math.round(px * 15);
	});
}

export function colgroup(table: HTMLTableElement): HTMLElement | null {
	return (Array.from(table.children).find((c) => c.tagName === "COLGROUP") as HTMLElement) ?? null;
}

/** Writes column widths (twips) into the colgroup and the table width. */
export function setColWidths(table: HTMLTableElement, widths: number[]) {
	let cg = colgroup(table);
	const d = table.ownerDocument;
	if (!cg) { cg = d.createElement("colgroup"); table.insertBefore(cg, table.firstChild); }
	while (cg.children.length > widths.length) cg.lastElementChild!.remove();
	while (cg.children.length < widths.length) cg.appendChild(d.createElement("col"));
	widths.forEach((w, i) => {
		const col = cg!.children[i] as HTMLElement;
		col.dataset.w = String(Math.round(w));
		col.style.width = Math.round(w) / 15 + "px";
	});
	table.style.tableLayout = "fixed";
	table.style.width = widths.reduce((a, b) => a + b, 0) / 15 + "px";
}

export function cellDiv(td: HTMLElement): HTMLElement | null {
	for (const c of Array.from(td.children)) if (c.classList.contains("docx-cell")) return c as HTMLElement;
	return null;
}

// ---------------------------------------------------------------- XML

const WRAP = new Set(["sdt", "customXml"]);

function collect(parent: Element, name: string, out: Element[]) {
	for (const c of wKids(parent)) {
		if (c.localName === name) out.push(c);
		else if (WRAP.has(c.localName)) {
			const content = c.localName === "sdt" ? wKids(c, "sdtContent")[0] : c;
			if (content) collect(content, name, out);
		}
	}
}

/** w:tr elements of a table in document order (including rows inside sdt / customXml). */
export function xmlRows(tbl: Element): Element[] {
	const out: Element[] = [];
	collect(tbl, "tr", out);
	return out;
}

/** w:tc elements of a row in document order (including cells inside sdt / customXml). */
export function xmlCells(tr: Element): Element[] {
	const out: Element[] = [];
	collect(tr, "tc", out);
	return out;
}

export function xmlTableOf(el: Element | null): Element | null {
	let n: Node | null = el;
	while (n) { if (isW(n, "tbl")) return n; n = n.parentNode; }
	return null;
}

export { W };
