/*
 * Save path for tables: reconciles table STRUCTURE from the DOM.
 *
 * Rules
 *  - A table whose structure signature (rows, cells, spans, header flags, column widths)
 *    still equals the one recorded at render, and whose XML was never restructured, keeps
 *    its w:tbl untouched; only cell contents are reconciled (byte identical when unedited).
 *  - Otherwise the structure is rebuilt as a pure function of (original XML, DOM):
 *      * rows / cells that still exist keep their original w:tr / w:tc nodes, including
 *        trPr / tcPr and any wrapping w:sdt; properties touched by an earlier save are
 *        first restored from a snapshot, so undo brings back the original XML exactly;
 *      * new rows / cells clone the properties of the neighbour they were made from
 *        (data-rowtpl / data-celltpl) with fresh content;
 *      * removed rows / cells are dropped;
 *      * gridSpan, vMerge (restart / continue), gridBefore / gridAfter, tblHeader,
 *        tblGrid / gridCol and tcW are recomputed from the DOM grid, and only written
 *        where they differ from the original.
 */
import { DocxDocument, W, isW, wKid, wKids, wAttr, num, setOrdered, onOff } from "../../engine";
import { buildGrid, cellDiv, colWidths, GCell, xmlCells, xmlRows } from "./grid";
import { TableState, structSig, tableStates } from "./render";
import { isTableStyle } from "./style";

export const TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"];
export const TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"];

const el = (doc: DocxDocument, name: string, attrs: Record<string, string> = {}) => {
	const e = doc.xml.createElementNS(W, "w:" + name);
	for (const [k, v] of Object.entries(attrs)) e.setAttributeNS(W, "w:" + k, v);
	return e;
};

// ---------------------------------------------------------------- property snapshots

/** owner element -> property child name -> original copy (null: it did not exist). */
function origStore(doc: DocxDocument): WeakMap<Element, Map<string, Element | null>> {
	let m = doc.ext.tableOrigProps as WeakMap<Element, Map<string, Element | null>> | undefined;
	if (!m) { m = new WeakMap(); doc.ext.tableOrigProps = m; }
	return m;
}

/** Records the original state of owner's <name> child before the first change to it. */
function snap(doc: DocxDocument, owner: Element, name: string) {
	const st = origStore(doc);
	let m = st.get(owner);
	if (!m) { m = new Map(); st.set(owner, m); }
	if (!m.has(name)) { const c = wKid(owner, name); m.set(name, c ? (c.cloneNode(true) as Element) : null); }
}

/** The original (pre-edit) <name> child of owner, without changing anything. */
function original(doc: DocxDocument, owner: Element, name: string): Element | null {
	const m = origStore(doc).get(owner);
	if (m && m.has(name)) return m.get(name)!;
	return wKid(owner, name);
}

function putProps(owner: Element, name: string, node: Element | null) {
	const cur = wKid(owner, name);
	if (cur) owner.removeChild(cur);
	if (!node) return;
	// property elements come first: tblPr, tblGrid in tbl; tblPrEx, trPr in tr; tcPr in tc
	const lead = name === "tblGrid" ? ["tblPr"] : name === "trPr" ? ["tblPrEx"] : [];
	let ref: Node | null = owner.firstChild;
	while (ref && (!(ref.nodeType === 1) || lead.includes((ref as Element).localName))) ref = ref.nextSibling;
	owner.insertBefore(node, ref);
}

/** Restores every property child of owner changed by an earlier save. */
function restore(doc: DocxDocument, owner: Element) {
	const m = origStore(doc).get(owner);
	if (!m) return;
	for (const [name, orig] of m) putProps(owner, name, orig ? (orig.cloneNode(true) as Element) : null);
}

function ensureProps(doc: DocxDocument, owner: Element, name: string): Element {
	let p = wKid(owner, name);
	if (!p) { p = el(doc, name); putProps(owner, name, p); }
	return p;
}

function setTrProp(doc: DocxDocument, trPr: Element, name: string, attrs: Record<string, string> | null) {
	const cur = wKid(trPr, name);
	if (cur) trPr.removeChild(cur);
	if (!attrs) return;
	const ref = Array.from(trPr.childNodes).find((c) => isW(c, "ins") || isW(c, "del") || isW(c, "trPrChange")) ?? null;
	trPr.insertBefore(el(doc, name, attrs), ref);
}

// ---------------------------------------------------------------- new XML

export function textWidthTwips(doc: DocxDocument): number {
	const s = doc.finalSect;
	const sz = wKid(s, "pgSz"); const mg = wKid(s, "pgMar");
	let w = num(wAttr(sz, "w")) ?? 12240;
	if (wAttr(sz, "orient") === "landscape") w = Math.max(w, num(wAttr(sz, "h")) ?? w);
	return Math.max(1440, w - (num(wAttr(mg, "left")) ?? 1440) - (num(wAttr(mg, "right")) ?? 1440));
}

/** A new w:tbl with tblPr and tblGrid; rows are created from the DOM on save. */
export function newTableXml(doc: DocxDocument, widths: number[]): Element {
	const tbl = el(doc, "tbl");
	const tblPr = el(doc, "tblPr");
	const grid = isTableStyle(doc, "TableGrid");
	if (grid) tblPr.appendChild(el(doc, "tblStyle", { val: "TableGrid" }));
	tblPr.appendChild(el(doc, "tblW", { w: String(widths.reduce((a, b) => a + b, 0)), type: "dxa" }));
	if (!grid) {
		const b = el(doc, "tblBorders");
		for (const s of ["top", "left", "bottom", "right", "insideH", "insideV"]) b.appendChild(el(doc, s, { val: "single", sz: "4", space: "0", color: "auto" }));
		tblPr.appendChild(b);
	}
	tblPr.appendChild(el(doc, "tblLook", { val: "04A0", firstRow: "1", lastRow: "0", firstColumn: "1", lastColumn: "0", noHBand: "0", noVBand: "1" }));
	tbl.appendChild(tblPr);
	const tg = el(doc, "tblGrid");
	for (const w of widths) tg.appendChild(el(doc, "gridCol", { w: String(w) }));
	tbl.appendChild(tg);
	return tbl;
}

function newRow(doc: DocxDocument, tpl: Element | undefined): Element {
	const tr = el(doc, "tr");
	if (!tpl) return tr;
	const ex = wKid(tpl, "tblPrEx");
	if (ex) tr.appendChild(ex.cloneNode(true));
	const trPr = original(doc, tpl, "trPr");
	if (trPr) {
		const c = trPr.cloneNode(true) as Element;
		for (const k of wKids(c)) if (["tblHeader", "cnfStyle", "ins", "del", "trPrChange", "gridBefore", "gridAfter", "wBefore", "wAfter"].includes(k.localName)) c.removeChild(k);
		if (c.firstChild) tr.appendChild(c);
	}
	return tr;
}

function newCell(doc: DocxDocument, tpl: Element | undefined): Element {
	const tc = el(doc, "tc");
	const src = tpl ? original(doc, tpl, "tcPr") : null;
	const tcPr = src ? (src.cloneNode(true) as Element) : el(doc, "tcPr");
	for (const k of wKids(tcPr)) if (["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "cellIns", "cellDel", "cellMerge", "tcPrChange"].includes(k.localName)) tcPr.removeChild(k);
	tc.appendChild(tcPr);
	return tc;
}

// ---------------------------------------------------------------- placement

/** Puts `want` (in order) under parent, removing `existing` nodes that are not wanted. */
function place(parent: Element, want: Element[], existing: Element[], firstRef: () => Node | null) {
	const ws = new Set(want);
	for (const e of existing) if (!ws.has(e)) e.parentNode?.removeChild(e);
	let prev: Element | null = null;
	for (const x of want) {
		const inside = !!x.parentNode && parent.contains(x);
		const ordered = !prev || !!(prev.compareDocumentPosition(x) & 4);
		if (!inside || !ordered) {
			if (prev) prev.parentNode!.insertBefore(x, prev.nextSibling);
			else parent.insertBefore(x, firstRef());
		}
		prev = x;
	}
}

const sum = (a: number[], from: number, n: number) => { let s = 0; for (let i = from; i < from + n; i++) s += a[i] ?? 0; return s; };

// ---------------------------------------------------------------- entry point

/** Returns the XML blocks for a rendered table element (empty when the table was emptied). */
export function serializeTable(doc: DocxDocument, table: HTMLTableElement): Element[] {
	const tid = table.dataset.tid;
	let tbl = tid ? doc.nodes.get(tid) : undefined;
	if (tbl && doc.used.has(tid!)) tbl = undefined; // a second DOM copy of the same table
	if (!tbl) {
		const g0 = buildGrid(table);
		let w = colWidths(table);
		if (w.length < g0.nCols) w = new Array(g0.nCols).fill(Math.round(textWidthTwips(doc) / Math.max(1, g0.nCols)));
		tbl = newTableXml(doc, w);
		table.dataset.tid = doc.reg(tbl);
		for (const tr of g0.rows) delete tr.dataset.rowid;
		for (const c of g0.cells) { if (c.td.dataset.cellid) { c.td.dataset.celltpl = c.td.dataset.cellid; delete c.td.dataset.cellid; } }
	}
	doc.used.add(table.dataset.tid!);
	const states = tableStates(doc);
	let st = states.get(tbl);
	const g = buildGrid(table);
	if (st && !st.dirty && structSig(table) === st.renderSig) {
		for (const c of g.cells) {
			if (c.pad) continue;
			const tc = c.td.dataset.cellid ? doc.nodes.get(c.td.dataset.cellid) : undefined;
			const div = cellDiv(c.td);
			if (tc && div) doc.reconcileBlocks(div, tc, "cell");
		}
		return [tbl];
	}
	if (!st) {
		st = { renderSig: "", dirty: true, origGrid: wKids(wKid(tbl, "tblGrid"), "gridCol").map((x) => num(wAttr(x, "w")) ?? 0), origCell: new Map() };
		states.set(tbl, st);
	}
	st.dirty = true;
	return rebuild(doc, table, tbl, st, g.rows.length ? g : buildGrid(table));
}

function rebuild(doc: DocxDocument, table: HTMLTableElement, tbl: Element, st: TableState, g: ReturnType<typeof buildGrid>): Element[] {
	if (!g.rows.length || !g.nCols || g.cells.every((c) => c.pad)) return [];
	// ---- grid
	const nGrid = Math.max(g.nCols, colWidths(table).length);
	const widths = colWidths(table).slice(0, nGrid);
	if (widths.length < nGrid) {
		const known = widths.filter((x) => x > 0);
		const avg = known.length ? Math.round(known.reduce((a, b) => a + b, 0) / known.length) : 1440;
		while (widths.length < nGrid) widths.push(avg);
	}
	restore(doc, tbl);
	ensureProps(doc, tbl, "tblPr");
	const curGrid = wKids(wKid(tbl, "tblGrid"), "gridCol").map((x) => num(wAttr(x, "w")) ?? 0);
	if (!wKid(tbl, "tblGrid") || curGrid.length !== widths.length || curGrid.some((w, i) => w !== widths[i])) {
		snap(doc, tbl, "tblGrid");
		const tg = ensureProps(doc, tbl, "tblGrid");
		for (const k of wKids(tg, "gridCol")) tg.removeChild(k);
		const ref = tg.firstChild; // keep tblGridChange last
		for (const w of widths) tg.insertBefore(el(doc, "gridCol", { w: String(w) }), ref && isW(ref, "tblGridChange") ? ref : null);
	}
	const total = widths.reduce((a, b) => a + b, 0);
	const tblPr = wKid(tbl, "tblPr")!;
	const tblW = wKid(tblPr, "tblW");
	if (tblW && wAttr(tblW, "type") === "dxa" && total !== st.origGrid.reduce((a, b) => a + b, 0) && num(wAttr(tblW, "w")) !== total) {
		snap(doc, tbl, "tblPr");
		setOrdered(doc.xml, wKid(tbl, "tblPr")!, "tblW", TBLPR_ORDER, { w: String(total), type: "dxa" });
	}

	const usedX = new Set<Element>();
	const take = (id: string | undefined): Element | undefined => {
		const x = id ? doc.nodes.get(id) : undefined;
		if (!x || usedX.has(x)) return undefined;
		usedX.add(x);
		restore(doc, x);
		return x;
	};

	// ---- rows
	const xrows: Element[] = g.rows.map((tr) => {
		let x = take(tr.dataset.rowid);
		if (x && !isW(x, "tr")) x = undefined;
		if (!x) {
			x = newRow(doc, tr.dataset.rowtpl ? doc.nodes.get(tr.dataset.rowtpl) : undefined);
			usedX.add(x);
			tr.dataset.rowid = doc.reg(x);
			delete tr.dataset.rowtpl;
		}
		return x;
	});

	const applySpan = (tc: Element, c0: number, cs: number, vm: "restart" | "continue" | null) => {
		const o = st.origCell.get(tc);
		const cur = wKid(tc, "tcPr");
		const curSpan = num(wAttr(wKid(cur, "gridSpan"), "val")) ?? 1;
		const vmEl = wKid(cur, "vMerge");
		const curVm = vmEl ? (wAttr(vmEl, "val") === "restart" ? "restart" : "continue") : null;
		const newW = sum(widths, c0, cs);
		const wChanged = !o || newW !== sum(st.origGrid, o.c0, o.span);
		const curW = wKid(cur, "tcW");
		const wNeeded = wChanged && !(curW && wAttr(curW, "type") === "dxa" && num(wAttr(curW, "w")) === newW);
		if (curSpan === cs && curVm === vm && !wNeeded) return;
		snap(doc, tc, "tcPr");
		const tcPr = ensureProps(doc, tc, "tcPr");
		if (curSpan !== cs) setOrdered(doc.xml, tcPr, "gridSpan", TCPR_ORDER, cs > 1 ? { val: String(cs) } : null);
		if (curVm !== vm) setOrdered(doc.xml, tcPr, "vMerge", TCPR_ORDER, vm === "restart" ? { val: "restart" } : vm === "continue" ? {} : null);
		if (wNeeded) setOrdered(doc.xml, tcPr, "tcW", TCPR_ORDER, { w: String(newW), type: "dxa" });
	};

	const anchorTc = new Map<GCell, Element>();
	const cellXml = (gc: GCell): Element => {
		let tc = take(gc.td.dataset.cellid);
		if (tc && !isW(tc, "tc")) tc = undefined;
		if (!tc) {
			tc = newCell(doc, gc.td.dataset.celltpl ? doc.nodes.get(gc.td.dataset.celltpl) : undefined);
			usedX.add(tc);
			gc.td.dataset.cellid = doc.reg(tc);
			delete gc.td.dataset.celltpl;
		}
		applySpan(tc, gc.c0, gc.cs, gc.rs > 1 ? "restart" : null);
		const div = cellDiv(gc.td);
		if (div) doc.reconcileBlocks(div, tc, "cell");
		else if (!wKids(tc, "p").length) tc.appendChild(el(doc, "p"));
		anchorTc.set(gc, tc);
		return tc;
	};
	const contXml = (gc: GCell, r: number): Element => {
		const xr = xrows[r];
		let tc: Element | undefined;
		for (const id of (gc.td.dataset.vm ?? "").split(" ").filter(Boolean)) {
			const x = doc.nodes.get(id);
			if (x && !usedX.has(x) && st.origCell.get(x)?.tr === xr) { tc = take(id); break; }
		}
		if (!tc) {
			const anchor = anchorTc.get(gc);
			tc = el(doc, "tc");
			const src = anchor ? wKid(anchor, "tcPr") : null;
			tc.appendChild(src ? (src.cloneNode(true) as Element) : el(doc, "tcPr"));
			const tcPr = wKid(tc, "tcPr")!;
			for (const k of wKids(tcPr)) if (["cnfStyle", "cellIns", "cellDel", "cellMerge", "tcPrChange"].includes(k.localName)) tcPr.removeChild(k);
			tc.appendChild(el(doc, "p"));
			usedX.add(tc);
		}
		applySpan(tc, gc.c0, gc.cs, "continue");
		return tc;
	};

	// ---- cells, row by row
	const keptRows: Element[] = [];
	g.rows.forEach((tr, r) => {
		const xr = xrows[r];
		const want: Element[] = [];
		let before = 0, after = 0, seenCell = false;
		for (let c = 0; c < g.nCols; c++) {
			const gc = g.m[r][c];
			if (!gc) continue;
			if (gc.pad) { if (gc.c0 === c && gc.r0 === r) { if (seenCell) after += gc.cs; else before += gc.cs; } continue; }
			seenCell = true;
			if (gc.c0 !== c) continue;
			if (gc.r0 === r) want.push(cellXml(gc));
			else want.push(contXml(gc, r));
		}
		// gridBefore / gridAfter follow the padding cells
		const trPrNow = wKid(xr, "trPr");
		const curB = num(wAttr(wKid(trPrNow, "gridBefore"), "val")) ?? 0;
		const curA = num(wAttr(wKid(trPrNow, "gridAfter"), "val")) ?? 0;
		const hdrNow = !!wKid(trPrNow, "tblHeader") && onOff(wKid(trPrNow, "tblHeader")!);
		const hdrWant = tr.dataset.hdr === "1";
		if (curB !== before || curA !== after || hdrNow !== hdrWant) {
			snap(doc, xr, "trPr");
			const trPr = ensureProps(doc, xr, "trPr");
			if (curB !== before) setTrProp(doc, trPr, "gridBefore", before ? { val: String(before) } : null);
			if (curA !== after) setTrProp(doc, trPr, "gridAfter", after ? { val: String(after) } : null);
			if (hdrNow !== hdrWant) setTrProp(doc, trPr, "tblHeader", hdrWant ? {} : null);
			if (!trPr.firstChild) xr.removeChild(trPr);
		}
		place(xr, want, xmlCells(xr), () => {
			let ref = xr.firstChild;
			while (ref && (ref.nodeType !== 1 || isW(ref, "tblPrEx") || isW(ref, "trPr"))) ref = ref.nextSibling;
			return ref;
		});
		if (want.length) keptRows.push(xr);
	});
	if (!keptRows.length) return [];
	place(tbl, keptRows, xmlRows(tbl), () => {
		let ref = tbl.firstChild;
		while (ref && (ref.nodeType !== 1 || isW(ref, "tblPr") || isW(ref, "tblGrid"))) ref = ref.nextSibling;
		return ref;
	});
	return [tbl];
}
