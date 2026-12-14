/*
 * Table rendering. Claims w:tbl through the engine's renderBlock hook and produces:
 *
 *   <table class="docx-table docx-tstyled" data-tid contenteditable=false>
 *     <colgroup><col data-w="twips">…</colgroup>
 *     <tbody><tr data-rowid [data-hdr="1"] [data-h data-hrule]>
 *       <td data-cellid [data-vm="ids of vMerge continuation cells"] colspan rowspan>
 *         <div class="docx-cell" contenteditable=true>…paragraphs…</div>
 *       </td>
 *       <td data-pad="b|a"> for w:gridBefore / w:gridAfter
 *
 * decorateTable() draws borders, shading, cell margins, row heights, vertical alignment
 * and text direction from the XML and the table style. It only reads the DOM grid, so it
 * is rerun after every structural edit.
 */
import { DocxDocument, Part, ParaProps, RunProps, wKid, wKids, wAttr, num, onOff, tw2px } from "../../engine";
import { buildGrid, cellDiv, colWidths, Grid, GCell, setColWidths, xmlCells, xmlRows } from "./grid";
import { Border, CellFormat, CellPos, applyTextLayers, cellFormat, isDark, tableInfo } from "./style";

export interface TableState {
	renderSig: string; // structure signature at render
	dirty: boolean; // XML structure was rewritten by a save
	origGrid: number[];
	origCell: Map<Element, { c0: number; span: number; vm: "restart" | "continue" | null; tr: Element }>;
}

export function tableStates(doc: DocxDocument): WeakMap<Element, TableState> {
	let m = doc.ext.tableStates as WeakMap<Element, TableState> | undefined;
	if (!m) { m = new WeakMap(); doc.ext.tableStates = m; }
	return m;
}

/** Structure signature of a rendered table: rows, cells, spans, header flags, column widths. */
export function structSig(table: HTMLTableElement): string {
	const g = buildGrid(table);
	let s = colWidths(table).join(",") + "|";
	for (const tr of g.rows) {
		s += "R" + (tr.dataset.rowid ?? "") + (tr.dataset.hdr === "1" ? "h" : "") + ":";
		for (const td of Array.from(tr.children) as HTMLTableCellElement[]) {
			if (td.tagName !== "TD") continue;
			s += (td.dataset.pad !== undefined ? "P" + td.dataset.pad : td.dataset.cellid ?? "?") + "." + td.colSpan + "." + td.rowSpan + ";";
		}
	}
	return s;
}

// ---------------------------------------------------------------- cell context for paragraph props

const ctxStack = (doc: DocxDocument): CellFormat[] => {
	let s = doc.ext.tableCtx as CellFormat[] | undefined;
	if (!s) { s = []; doc.ext.tableCtx = s; }
	return s;
};

let batchGrids: Map<HTMLTableElement, Grid> | null = null;
/** Runs fn with grids cached per table (for restyling many paragraphs at once). */
export function withGridCache<T>(fn: () => T): T {
	const prev = batchGrids;
	batchGrids = new Map();
	try { return fn(); } finally { batchGrids = prev; }
}
function gridOf(table: HTMLTableElement): Grid {
	if (batchGrids) {
		let g = batchGrids.get(table);
		if (!g) { g = buildGrid(table); batchGrids.set(table, g); }
		return g;
	}
	return buildGrid(table);
}

export function tcPrOf(doc: DocxDocument, td: HTMLElement): Element | null {
	const id = td.dataset.cellid ?? td.dataset.celltpl;
	const tc = id ? doc.nodes.get(id) : undefined;
	return tc ? wKid(tc, "tcPr") : null;
}

export function posOf(g: Grid, gc: GCell): CellPos {
	return { r0: gc.r0, c0: gc.c0, rs: gc.rs, cs: gc.cs, nRows: g.rows.length, nCols: g.nCols, hdr: g.hdr };
}

/** The format of the cell holding a paragraph element, from the DOM when attached, else the render context. */
export function cellFormatFor(doc: DocxDocument, el: HTMLElement | null): CellFormat | null {
	const td = el?.parentElement?.closest<HTMLTableCellElement>("td");
	if (td) {
		const table = td.closest<HTMLTableElement>("table.docx-table");
		const tbl = table?.dataset.tid ? doc.nodes.get(table.dataset.tid) : undefined;
		if (!table || !tbl) return null;
		const g = gridOf(table);
		const gc = g.byTd.get(td);
		if (!gc) return null;
		return cellFormat(tableInfo(doc, tbl), posOf(g, gc), tcPrOf(doc, td));
	}
	if (el && el.parentElement) return null; // attached outside any table
	const s = ctxStack(doc);
	return s.length ? s[s.length - 1] : null;
}

export function paraLayer(doc: DocxDocument, ctx: { el: HTMLElement | null; styleId: string | null; stage: "base" | "style"; para: ParaProps; run: RunProps }) {
	const fmt = cellFormatFor(doc, ctx.el);
	if (!fmt) return;
	// Word: table style text properties sit below paragraph styles, except that they win
	// over the default paragraph style (Normal).
	const normal = !ctx.styleId || ctx.styleId === doc.styles.defaultPara;
	if (ctx.stage === "base" && !normal) applyTextLayers(doc, fmt, ctx.para, ctx.run);
	if (ctx.stage === "style") {
		if (normal) applyTextLayers(doc, fmt, ctx.para, ctx.run);
		if (ctx.run.color === undefined && isDark(fmt.shd)) ctx.run.color = "#ffffff"; // automatic color on dark shading
	}
}

// ---------------------------------------------------------------- render

export function renderTable(doc: DocxDocument, tbl: Element, out: HTMLElement, part: Part, editable: boolean) {
	const table = doc.h("table", "docx-table docx-tstyled");
	table.contentEditable = "false";
	table.dataset.tid = doc.reg(tbl);
	const gridW = wKids(wKid(tbl, "tblGrid"), "gridCol").map((g) => num(wAttr(g, "w")) ?? 0);
	if (gridW.length) setColWidths(table, gridW);
	const state: TableState = { renderSig: "", dirty: false, origGrid: gridW, origCell: new Map() };
	type C = { tc: Element; col: number; span: number; vm: "restart" | "continue" | null; rowspan: number; conts: Element[] };
	const rows: { tr: Element; cells: C[]; before: number; after: number }[] = [];
	for (const tr of xmlRows(tbl)) {
		const trPr = wKid(tr, "trPr");
		const before = num(wAttr(wKid(trPr, "gridBefore"), "val")) ?? 0;
		const after = num(wAttr(wKid(trPr, "gridAfter"), "val")) ?? 0;
		let col = before;
		const cells: C[] = [];
		for (const tc of xmlCells(tr)) {
			const tcPr = wKid(tc, "tcPr");
			const span = Math.max(1, num(wAttr(wKid(tcPr, "gridSpan"), "val")) ?? 1);
			const vmEl = wKid(tcPr, "vMerge");
			const vm = vmEl ? (wAttr(vmEl, "val") === "restart" ? "restart" : "continue") : null;
			cells.push({ tc, col, span, vm, rowspan: 1, conts: [] });
			state.origCell.set(tc, { c0: col, span, vm, tr });
			col += span;
		}
		rows.push({ tr, cells, before, after });
	}
	// vertical merges: a continue cell joins the cell above it in the same column
	const hidden = new Set<C>();
	const anchorOf = new Map<C, C>();
	rows.forEach((row, ri) => {
		if (ri === 0) return;
		for (const c of row.cells) {
			if (c.vm !== "continue") continue;
			const above = rows[ri - 1].cells.find((x) => x.col === c.col);
			if (!above || above.vm === null) continue;
			const anchor = anchorOf.get(above) ?? above;
			anchor.rowspan++;
			anchor.conts.push(c.tc);
			hidden.add(c);
			anchorOf.set(c, anchor);
		}
	});
	const tbody = doc.h("tbody");
	table.appendChild(tbody);
	const toRender: { td: HTMLTableCellElement; div: HTMLElement; tc: Element }[] = [];
	for (const row of rows) {
		const tr = doc.h("tr");
		tr.dataset.rowid = doc.reg(row.tr);
		const trPr = wKid(row.tr, "trPr");
		const hdr = wKid(trPr, "tblHeader");
		if (hdr && onOff(hdr)) tr.dataset.hdr = "1";
		const th = wKid(trPr, "trHeight");
		const hv = num(wAttr(th, "val"));
		if (th && hv) { tr.dataset.h = String(hv); tr.dataset.hrule = wAttr(th, "hRule") ?? "atLeast"; }
		const pad = (n: number, kind: string) => {
			if (!n) return;
			const td = doc.h("td", "docx-gridpad");
			td.dataset.pad = kind;
			if (n > 1) td.colSpan = n;
			tr.appendChild(td);
		};
		pad(row.before, "b");
		for (const c of row.cells) {
			if (hidden.has(c)) continue;
			const td = doc.h("td");
			td.dataset.cellid = doc.reg(c.tc);
			if (c.span > 1) td.colSpan = c.span;
			if (c.rowspan > 1) td.rowSpan = c.rowspan;
			if (c.conts.length) td.dataset.vm = c.conts.map((x) => doc.reg(x)).join(" ");
			const div = doc.h("div", "docx-cell");
			if (editable) { div.dataset.editable = ""; div.contentEditable = "true"; } else div.contentEditable = "false";
			td.appendChild(div);
			tr.appendChild(td);
			toRender.push({ td, div, tc: c.tc });
		}
		pad(row.after, "a");
		tbody.appendChild(tr);
	}
	// cell contents, with the cell's table style layers available to paragraph resolution
	const g = buildGrid(table);
	const info = tableInfo(doc, tbl);
	const stack = ctxStack(doc);
	for (const { td, div, tc } of toRender) {
		const gc = g.byTd.get(td)!;
		stack.push(cellFormat(info, posOf(g, gc), wKid(tc, "tcPr")));
		try { doc.renderBlocks(tc, div, part, editable); } finally { stack.pop(); }
		if (!div.firstChild) doc.appendEmptyParagraph(div);
	}
	decorateTable(doc, table, g);
	state.renderSig = structSig(table);
	tableStates(doc).set(tbl, state);
	out.appendChild(table);
}

// ---------------------------------------------------------------- decoration

const GRIDLINE = "1px dashed var(--docx-gridline, transparent)";
const css = (b: Border | null) => (b ? `${b.width}px ${b.style} ${b.color}` : GRIDLINE);
const weight = (b: Border | null) => (b ? b.width * 10 + b.rank : -1);

export function decorateTable(doc: DocxDocument, table: HTMLTableElement, grid?: Grid) {
	const tbl = table.dataset.tid ? doc.nodes.get(table.dataset.tid) : undefined;
	if (!tbl) return;
	const info = tableInfo(doc, tbl);
	const g = grid ?? buildGrid(table);
	table.classList.add("docx-tstyled");
	const s = table.style;
	s.marginLeft = ""; s.marginRight = "";
	if (info.jc === "center") { s.marginLeft = "auto"; s.marginRight = "auto"; }
	else if (info.jc === "right" || info.jc === "end") { s.marginLeft = "auto"; s.marginRight = "0px"; }
	else if (info.ind) s.marginLeft = tw2px(info.ind) + "px";
	const widths = colWidths(table);
	if (widths.length) s.width = widths.reduce((a, b) => a + b, 0) / 15 + "px";
	for (const tr of g.rows) {
		const h = parseInt(tr.dataset.h ?? "", 10);
		const rule = tr.dataset.hrule;
		tr.style.height = h && rule !== "auto" ? tw2px(h) + "px" : "";
	}
	const fmts = new Map<GCell, CellFormat>();
	for (const gc of g.cells) {
		if (gc.pad) continue;
		fmts.set(gc, cellFormat(info, posOf(g, gc), tcPrOf(doc, gc.td)));
	}
	// resolve shared edges once per neighbouring pair of cells
	type SideName = "top" | "left" | "bottom" | "right";
	const final = new Map<GCell, Record<SideName, (Border | null)[]>>();
	const rec = (gc: GCell) => {
		let r = final.get(gc);
		if (!r) { r = { top: [], left: [], bottom: [], right: [] }; final.set(gc, r); }
		return r;
	};
	const winner = (a: CellFormat, as: SideName, b: CellFormat, bs: SideName): Border | null => {
		const x = a.sides[as], y = b.sides[bs];
		if (x.level !== y.level) return x.level > y.level ? x.b : y.b;
		return weight(y.b) > weight(x.b) ? y.b : x.b;
	};
	const valid = (gc: GCell | null | undefined): gc is GCell => !!gc && fmts.has(gc);
	for (const [gc, f] of fmts) {
		const re = gc.r0 + gc.rs, ce = gc.c0 + gc.cs;
		for (let r = gc.r0; r < re; r++) {
			const nb = g.m[r][ce];
			if (valid(nb)) { const w = winner(f, "right", fmts.get(nb)!, "left"); rec(gc).right.push(w); rec(nb).left.push(w); }
			else rec(gc).right.push(f.sides.right.b);
			if (!valid(gc.c0 > 0 ? g.m[r][gc.c0 - 1] : null)) rec(gc).left.push(f.sides.left.b);
		}
		for (let c = gc.c0; c < ce; c++) {
			const nb = g.m[re]?.[c];
			if (valid(nb)) { const w = winner(f, "bottom", fmts.get(nb)!, "top"); rec(gc).bottom.push(w); rec(nb).top.push(w); }
			else rec(gc).bottom.push(f.sides.bottom.b);
			if (!valid(gc.r0 > 0 ? g.m[gc.r0 - 1][c] : null)) rec(gc).top.push(f.sides.top.b);
		}
	}
	const pick = (list: (Border | null)[]): Border | null => {
		if (!list.length) return null;
		const k = (b: Border | null) => (b ? `${b.width}|${b.style}|${b.color}` : "");
		return list.every((b) => k(b) === k(list[0])) ? list[0] : null;
	};
	for (const gc of g.cells) {
		const td = gc.td;
		const ts = td.style;
		if (gc.pad) {
			ts.border = "none"; ts.padding = "0px"; ts.backgroundColor = "";
			continue;
		}
		const f = fmts.get(gc)!;
		const fr = rec(gc);
		ts.borderTop = css(pick(fr.top)); ts.borderBottom = css(pick(fr.bottom));
		ts.borderLeft = css(pick(fr.left)); ts.borderRight = css(pick(fr.right));
		ts.backgroundColor = f.shd ?? "";
		ts.padding = `${tw2px(f.mar.top)}px ${tw2px(f.mar.right)}px ${tw2px(f.mar.bottom)}px ${tw2px(f.mar.left)}px`;
		ts.verticalAlign = f.vAlign === "center" ? "middle" : f.vAlign === "bottom" ? "bottom" : "top";
		const div = cellDiv(td);
		if (!div) continue;
		const ds = div.style;
		const tdir = f.textDir;
		ds.writingMode = tdir === "btLr" || tdir === "tbRl" || tdir === "tbRlV" ? "vertical-rl" : tdir === "tbLrV" ? "vertical-lr" : "";
		ds.transform = tdir === "btLr" ? "rotate(180deg)" : "";
		const tr = g.rows[gc.r0];
		const h = parseInt(tr.dataset.h ?? "", 10);
		if (tr.dataset.hrule === "exact" && h && gc.rs === 1) {
			ds.maxHeight = Math.max(0, tw2px(h - f.mar.top - f.mar.bottom)) + "px";
			ds.overflow = "hidden";
		} else { ds.maxHeight = ""; ds.overflow = ""; }
	}
}

/** Re-applies decoration and paragraph styling after a structural change. */
export function refreshTable(doc: DocxDocument, table: HTMLTableElement, body: HTMLElement) {
	withGridCache(() => {
		decorateTable(doc, table);
		for (const td of buildGrid(table).cells.map((c) => c.td)) {
			const div = cellDiv(td);
			if (!div) continue;
			div.querySelectorAll<HTMLElement>("p").forEach((p) => {
				if (p.closest("td") !== td) return; // nested tables restyle themselves
				const pid = p.dataset.pid;
				const first = pid ? body.querySelector(`[data-pid="${pid}"]`) === p : false;
				const clean = !!pid && first && doc.sigs.get(pid) === doc.sig(p);
				doc.refreshParagraph(p);
				// only display CSS changed: keep an untouched paragraph untouched on save
				if (clean) doc.sigs.set(pid!, doc.sig(p));
			});
		}
	});
}
