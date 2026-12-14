/*
 * Structural table edits, expressed purely in the DOM (rows, cells, spans, column widths,
 * header flags). Saving turns them into XML (reconcile.ts); undo snapshots of the body
 * HTML cover them for free. Every function returns false when it did nothing.
 */
import { DocxDocument, W, wKid } from "../../engine";
import { buildGrid, cellDiv, colWidths, GCell, Grid, ownCells, setColWidths } from "./grid";
import { refreshTable } from "./render";
import { newTableXml, textWidthTwips } from "./reconcile";

export interface Rect { r0: number; c0: number; r1: number; c1: number } // inclusive grid rectangle

const MIN_COL = 288; // twips (0.2 inch)

// ---------------------------------------------------------------- helpers

function isEditable(td: HTMLElement | null): boolean {
	const div = td ? cellDiv(td) : null;
	return !div || div.contentEditable === "true";
}

/** Empty paragraph shaped like the first paragraph of a template cell (keeps its pPr and run format). */
export function shellParagraph(doc: DocxDocument, tplTd: HTMLElement | null): HTMLElement {
	const p = doc.h("p");
	const tplP = tplTd ? cellDiv(tplTd)?.querySelector<HTMLElement>("p") ?? null : null;
	const xp = tplP?.dataset.pid ? doc.nodes.get(tplP.dataset.pid) : undefined;
	if (xp) {
		const np = doc.xml.createElementNS(W, "w:p");
		const pPr = wKid(xp, "pPr");
		if (pPr) {
			const cl = pPr.cloneNode(true) as Element;
			const sect = wKid(cl, "sectPr"); if (sect) cl.removeChild(sect);
			np.appendChild(cl);
		}
		p.dataset.pid = doc.reg(np);
		for (const k of Object.keys(tplP!.dataset)) if (/^f[a-z]/.test(k)) p.dataset[k] = tplP!.dataset[k];
	}
	const br = doc.h("br"); br.dataset.filler = "";
	const run = tplP?.querySelector<HTMLElement>("span[data-rid]");
	if (run && run.dataset.rid) {
		const span = doc.h("span");
		for (const k of Object.keys(run.dataset)) if (k === "rid" || /^[fe][a-z]/.test(k)) span.dataset[k] = run.dataset[k];
		span.appendChild(br);
		p.appendChild(span);
	} else p.appendChild(br);
	return p;
}

/** Styles shell paragraphs once they are attached (table style layers depend on position). */
function styleShells(doc: DocxDocument, td: HTMLElement) {
	cellDiv(td)?.querySelectorAll<HTMLElement>("p").forEach((p) => {
		doc.styleParagraph(p, p.dataset.pid ? doc.nodes.get(p.dataset.pid) ?? null : null, doc.mainPart);
		p.querySelectorAll<HTMLElement>("span[data-rid]").forEach((s) => doc.restyleSpan(s));
	});
}

export function newCell(doc: DocxDocument, tpl: HTMLTableCellElement | null, editable: boolean): HTMLTableCellElement {
	const td = doc.h("td");
	if (tpl?.dataset.pad !== undefined) { td.dataset.pad = tpl.dataset.pad; td.className = tpl.className; return td; }
	const tid = tpl ? tpl.dataset.cellid ?? tpl.dataset.celltpl : undefined;
	if (tid) td.dataset.celltpl = tid;
	const div = doc.h("div", "docx-cell");
	if (editable) { div.dataset.editable = ""; div.contentEditable = "true"; } else div.contentEditable = "false";
	div.appendChild(shellParagraph(doc, tpl));
	td.appendChild(div);
	return td;
}

function newRowEl(doc: DocxDocument, tplTr: HTMLTableRowElement | null): HTMLTableRowElement {
	const tr = doc.h("tr");
	if (tplTr) {
		const id = tplTr.dataset.rowid ?? tplTr.dataset.rowtpl;
		if (id) tr.dataset.rowtpl = id;
		if (tplTr.dataset.h) { tr.dataset.h = tplTr.dataset.h; tr.dataset.hrule = tplTr.dataset.hrule ?? "atLeast"; }
	}
	return tr;
}

/** Inserts td into row r at grid column c (before the first cell anchored in r at or after c). */
function insertCellAt(g: Grid, r: number, c: number, td: HTMLTableCellElement) {
	const tr = g.rows[r];
	const ref = ownCells(tr).find((x) => { const gc = g.byTd.get(x as HTMLTableCellElement); return !!gc && gc.c0 >= c; }) ?? null;
	tr.insertBefore(td, ref);
}

function cellEmpty(td: HTMLElement): boolean {
	const div = cellDiv(td);
	if (!div) return true;
	return !(div.textContent ?? "").trim() && !div.querySelector("[data-aid],img,table");
}

/** Expands a rectangle until no merged cell crosses its edge. */
export function normRect(g: Grid, rect: Rect): Rect {
	let { r0, c0, r1, c1 } = rect;
	if (r0 > r1) [r0, r1] = [r1, r0];
	if (c0 > c1) [c0, c1] = [c1, c0];
	for (let changed = true; changed; ) {
		changed = false;
		for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) {
			const gc = g.m[r]?.[c];
			if (!gc) continue;
			if (gc.r0 < r0) { r0 = gc.r0; changed = true; }
			if (gc.c0 < c0) { c0 = gc.c0; changed = true; }
			if (gc.r0 + gc.rs - 1 > r1) { r1 = gc.r0 + gc.rs - 1; changed = true; }
			if (gc.c0 + gc.cs - 1 > c1) { c1 = gc.c0 + gc.cs - 1; changed = true; }
		}
	}
	return { r0, c0, r1, c1 };
}

export function rectOfCell(gc: GCell): Rect {
	return { r0: gc.r0, c0: gc.c0, r1: gc.r0 + gc.rs - 1, c1: gc.c0 + gc.cs - 1 };
}

export function cellsIn(g: Grid, rect: Rect): GCell[] {
	const out = new Set<GCell>();
	for (let r = rect.r0; r <= rect.r1; r++) for (let c = rect.c0; c <= rect.c1; c++) { const gc = g.m[r]?.[c]; if (gc) out.add(gc); }
	return g.cells.filter((c) => out.has(c));
}

function finish(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement) {
	const g = buildGrid(table);
	for (const gc of g.cells) if (gc.td.dataset.celltpl !== undefined || cellDiv(gc.td)?.querySelector("p:not([style])")) styleShells(doc, gc.td);
	refreshTable(doc, table, body);
}

// ---------------------------------------------------------------- rows

export function insertRow(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, rect: Rect, below: boolean): HTMLTableRowElement | null {
	const g = buildGrid(table);
	if (!g.rows.length) return null;
	const ref = below ? rect.r1 : rect.r0; // template row
	const at = below ? ref + 1 : ref; // new row index
	const tplTr = g.rows[ref];
	const tr = newRowEl(doc, tplTr);
	const editable = isEditable(g.cells[0]?.td ?? null);
	const grown = new Set<GCell>();
	for (let c = 0; c < g.nCols; ) {
		const gc = g.m[ref][c];
		if (!gc) { c++; continue; }
		// a cell merged across the insertion boundary just gets taller
		const crosses = below ? gc.r0 + gc.rs - 1 > ref : gc.r0 < ref;
		if (crosses) {
			if (!grown.has(gc)) { gc.td.rowSpan = gc.rs + 1; grown.add(gc); }
		} else {
			const td = newCell(doc, gc.td, editable);
			if (gc.cs > 1) td.colSpan = gc.cs;
			tr.appendChild(td);
		}
		c += gc.cs;
	}
	if (at < g.rows.length) g.rows[at].parentNode!.insertBefore(tr, g.rows[at]);
	else tplTr.parentNode!.appendChild(tr);
	// header rows stay a block at the top
	if (tplTr.dataset.hdr === "1" && (!below || g.rows[at]?.dataset.hdr === "1")) tr.dataset.hdr = "1";
	finish(doc, table, body);
	return tr;
}

export function deleteRows(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, r0: number, r1: number): boolean {
	const g = buildGrid(table);
	if (r0 === 0 && r1 >= g.rows.length - 1) return deleteTable(doc, table, body);
	const moved = new Set<GCell>();
	for (const gc of g.cells) {
		const e = gc.r0 + gc.rs - 1;
		if (e < r0 || gc.r0 > r1) continue;
		const overlap = Math.min(e, r1) - Math.max(gc.r0, r0) + 1;
		if (gc.r0 < r0) gc.td.rowSpan = gc.rs - overlap; // anchored above: shrink
		else if (e > r1) {
			// anchored in a deleted row but reaching below: move down to the first surviving row
			const newRs = gc.rs - overlap;
			gc.td.rowSpan = newRs;
			moved.add(gc);
		}
	}
	// move cells after computing all spans (uses the old grid for positions)
	for (const gc of moved) insertCellAt(g, r1 + 1, gc.c0, gc.td);
	for (let r = r0; r <= r1; r++) g.rows[r].remove();
	finish(doc, table, body);
	return true;
}

// ---------------------------------------------------------------- columns

function fitWidths(widths: number[], total: number): number[] {
	const sum = widths.reduce((a, b) => a + b, 0);
	if (!sum) return widths;
	const out = widths.map((w) => Math.max(MIN_COL, Math.round((w * total) / sum)));
	out[out.length - 1] += total - out.reduce((a, b) => a + b, 0);
	return out;
}

export function insertColumn(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, rect: Rect, right: boolean): boolean {
	const g = buildGrid(table);
	const ref = right ? rect.c1 : rect.c0;
	const at = right ? ref + 1 : ref; // grid index of the new column
	const editable = isEditable(g.cells[0]?.td ?? null);
	const grown = new Set<GCell>();
	const adds: { r: number; td: HTMLTableCellElement }[] = [];
	for (let r = 0; r < g.rows.length; r++) {
		const gc = g.m[r][ref];
		if (!gc) continue;
		const crosses = right ? gc.c0 + gc.cs - 1 > ref : gc.c0 < ref;
		if (crosses) { if (!grown.has(gc)) { gc.td.colSpan = gc.cs + 1; grown.add(gc); } continue; }
		if (gc.r0 !== r) {
			// this row is covered by a cell merged from above: the new cell merges the same way
			continue;
		}
		const td = newCell(doc, gc.td, editable);
		if (gc.rs > 1) td.rowSpan = gc.rs;
		adds.push({ r, td });
	}
	for (const { r, td } of adds) insertCellAt(g, r, right ? at : ref, td);
	const widths = colWidths(table);
	const total = widths.reduce((a, b) => a + b, 0);
	const w = widths[ref] ?? (total ? total / Math.max(1, widths.length) : 1440);
	const nw = widths.slice();
	nw.splice(at, 0, w);
	setColWidths(table, total ? fitWidths(nw, total) : nw);
	finish(doc, table, body);
	return true;
}

export function deleteColumns(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, c0: number, c1: number): boolean {
	const g = buildGrid(table);
	if (c0 === 0 && c1 >= g.nCols - 1) return deleteTable(doc, table, body);
	for (const gc of g.cells) {
		const e = gc.c0 + gc.cs - 1;
		if (e < c0 || gc.c0 > c1) continue;
		const overlap = Math.min(e, c1) - Math.max(gc.c0, c0) + 1;
		if (overlap >= gc.cs) gc.td.remove();
		else gc.td.colSpan = gc.cs - overlap;
	}
	const widths = colWidths(table);
	if (widths.length) { widths.splice(c0, c1 - c0 + 1); setColWidths(table, widths); }
	// a row with no cell left at all is dropped (only possible with ragged rows)
	const g2 = buildGrid(table);
	g2.rows.forEach((tr, r) => { if (!g2.m[r].some(Boolean)) tr.remove(); });
	if (!buildGrid(table).cells.some((c) => !c.pad)) return deleteTable(doc, table, body);
	finish(doc, table, body);
	return true;
}

export function distributeColumns(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement): boolean {
	const widths = colWidths(table);
	if (widths.length < 2) return false;
	const total = widths.reduce((a, b) => a + b, 0);
	const each = Math.floor(total / widths.length);
	const out = widths.map(() => each);
	out[out.length - 1] += total - each * widths.length;
	if (out.every((w, i) => w === widths[i])) return false;
	setColWidths(table, out);
	finish(doc, table, body);
	return true;
}

/** Moves the boundary after grid column `col` by `delta` twips. */
export function resizeColumn(table: HTMLTableElement, start: number[], col: number, delta: number): number[] {
	const w = start.slice();
	if (col < w.length - 1) {
		const d = Math.max(MIN_COL - w[col], Math.min(w[col + 1] - MIN_COL, delta));
		w[col] += d; w[col + 1] -= d;
	} else w[col] = Math.max(MIN_COL, w[col] + delta);
	setColWidths(table, w.map((x) => Math.round(x)));
	return w;
}

// ---------------------------------------------------------------- table

export function deleteTable(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement): boolean {
	const parent = table.parentElement!;
	const next = table.nextElementSibling as HTMLElement | null;
	const prev = table.previousElementSibling as HTMLElement | null;
	table.remove();
	// a cell or the body must keep a paragraph to type in
	if (!parent.querySelector(":scope > p") && !next && !prev) doc.appendEmptyParagraph(parent);
	void body;
	return true;
}

// ---------------------------------------------------------------- merge / split

export function mergeCells(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, rect: Rect): boolean {
	const g = buildGrid(table);
	const R = normRect(g, rect);
	const cells = cellsIn(g, R);
	if (cells.length < 2 || cells.some((c) => c.pad)) return false;
	const anchor = g.m[R.r0][R.c0]!;
	const adiv = cellDiv(anchor.td)!;
	let anchorEmpty = cellEmpty(anchor.td);
	// bookmarks and comment anchors in cells without text are kept (a link or cross reference may target them)
	const markers = (div: HTMLElement | null) => (div ? Array.from(div.querySelectorAll<HTMLElement>("[data-mid]")) : []);
	const atStart: HTMLElement[] = [], atEnd: HTMLElement[] = [];
	for (const gc of cells) {
		if (gc === anchor) continue;
		if (!cellEmpty(gc.td)) {
			const div = cellDiv(gc.td)!;
			if (anchorEmpty) { atStart.push(...markers(adiv)); adiv.innerHTML = ""; anchorEmpty = false; }
			while (div.firstChild) adiv.appendChild(div.firstChild);
		} else atEnd.push(...markers(cellDiv(gc.td)));
		// continuation cells of the merged-away cell are no longer needed
		gc.td.remove();
	}
	const paras = adiv.querySelectorAll<HTMLElement>(":scope > p");
	const put = (m: HTMLElement, p: HTMLElement | undefined, start: boolean) => {
		const host = m.tagName === "DIV" || !p ? adiv : p;
		host.insertBefore(m, start ? host.firstChild : null);
	};
	for (const m of atStart.reverse()) put(m, paras[0], true);
	for (const m of atEnd) put(m, paras[paras.length - 1], false);
	anchor.td.colSpan = R.c1 - R.c0 + 1;
	anchor.td.rowSpan = R.r1 - R.r0 + 1;
	finish(doc, table, body);
	return true;
}

export function splitCell(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, td: HTMLTableCellElement): boolean {
	const g = buildGrid(table);
	const gc = g.byTd.get(td);
	if (!gc || (gc.rs === 1 && gc.cs === 1)) return false;
	const editable = isEditable(td);
	td.colSpan = 1; td.rowSpan = 1;
	delete td.dataset.vm;
	for (let r = gc.r0; r < gc.r0 + gc.rs; r++) {
		const tds: HTMLTableCellElement[] = [];
		for (let c = gc.c0; c < gc.c0 + gc.cs; c++) if (r !== gc.r0 || c !== gc.c0) tds.push(newCell(doc, td, editable));
		if (r === gc.r0) { let ref: Node = td; for (const x of tds) { ref.parentNode!.insertBefore(x, ref.nextSibling); ref = x; } }
		else for (const x of tds) insertCellAt(g, r, gc.c0, x);
	}
	finish(doc, table, body);
	return true;
}

// ---------------------------------------------------------------- header rows

export function setHeader(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement, row: number, on: boolean): boolean {
	const g = buildGrid(table);
	if (on) for (let r = 0; r <= row; r++) g.rows[r].dataset.hdr = "1";
	else for (let r = row; r < g.rows.length; r++) delete g.rows[r].dataset.hdr;
	finish(doc, table, body);
	return true;
}

// ---------------------------------------------------------------- insert

/** Builds a new table element (with its XML shell) of rows x cols for a container of the given width. */
export function buildTable(doc: DocxDocument, rows: number, cols: number, width: number, editable: boolean): HTMLTableElement {
	const each = Math.floor(width / cols);
	const widths = new Array(cols).fill(each);
	widths[cols - 1] += width - each * cols;
	const tbl = newTableXml(doc, widths);
	const table = doc.h("table", "docx-table docx-tstyled");
	table.contentEditable = "false";
	table.dataset.tid = doc.reg(tbl);
	setColWidths(table, widths);
	const tbody = doc.h("tbody");
	table.appendChild(tbody);
	for (let r = 0; r < rows; r++) {
		const tr = doc.h("tr");
		for (let c = 0; c < cols; c++) tr.appendChild(newCell(doc, null, editable));
		tbody.appendChild(tr);
	}
	return table;
}

/** Width available at a position: the page text width, or the inner width of the enclosing cell. */
export function availableWidth(doc: DocxDocument, container: HTMLElement): number {
	const td = container.closest<HTMLTableCellElement>("td");
	const table = td?.closest<HTMLTableElement>("table.docx-table");
	if (td && table) {
		const g = buildGrid(table);
		const gc = g.byTd.get(td);
		const w = colWidths(table);
		if (gc && w.length) {
			let s = 0; for (let c = gc.c0; c < gc.c0 + gc.cs; c++) s += w[c] ?? 0;
			return Math.max(MIN_COL * 2, s - 216);
		}
	}
	return textWidthTwips(doc);
}

/**
 * Inserts a table at a collapsed caret. In the middle of a paragraph the paragraph is split;
 * at its start (or in an empty paragraph) the table goes before it; at its end, after it.
 * A paragraph always follows the table so the caret can leave it.
 */
export function insertTableAt(doc: DocxDocument, body: HTMLElement, range: Range, rows: number, cols: number): HTMLTableElement | null {
	const start = range.startContainer.nodeType === 1 ? (range.startContainer as HTMLElement) : range.startContainer.parentElement;
	let p = start?.closest<HTMLElement>("p");
	const host = start?.closest<HTMLElement>(".docx-cell, .docx-body");
	if (!host || !body.contains(host)) return null;
	if (p && (!host.contains(p) || p.closest("[data-aid]"))) p = null;
	const editable = true;
	const table = buildTable(doc, rows, cols, availableWidth(doc, host), editable);
	const d = body.ownerDocument;
	if (!p) {
		host.appendChild(table);
	} else {
		const before = d.createRange(); before.selectNodeContents(p); before.setEnd(range.startContainer, range.startOffset);
		const after = d.createRange(); after.selectNodeContents(p); after.setStart(range.startContainer, range.startOffset);
		const hasText = (r: Range) => !!r.toString().length || !!r.cloneContents().querySelector?.("[data-aid],img");
		const b = hasText(before), a = hasText(after);
		if (!b) p.parentNode!.insertBefore(table, p);
		else if (!a) p.parentNode!.insertBefore(table, p.nextSibling);
		else {
			const frag = after.extractContents();
			const p2 = p.cloneNode(false) as HTMLElement;
			p2.appendChild(frag);
			doc.ensureFiller(p2);
			// drop empty run wrappers left at the end of the first half
			doc.ensureFiller(p);
			p.parentNode!.insertBefore(p2, p.nextSibling);
			p.parentNode!.insertBefore(table, p2);
		}
	}
	if (!table.nextElementSibling || table.nextElementSibling.tagName !== "P") {
		const np = doc.h("p");
		const br = doc.h("br"); br.dataset.filler = "";
		np.appendChild(br);
		table.parentNode!.insertBefore(np, table.nextSibling);
		doc.styleParagraph(np, null, doc.mainPart);
	}
	finish(doc, table, body);
	return table;
}
