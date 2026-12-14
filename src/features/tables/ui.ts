/*
 * Table editing UI: toolbar (insert grid picker + table menu), right click menu, cell range
 * selection, column resizing by dragging borders, and keyboard navigation between cells.
 */
import type { DocxEditor } from "../../editor";
import { buildGrid, cellDiv, colWidths, GCell, Grid } from "./grid";
import * as ops from "./ops";
import { Rect } from "./ops";

export type TableCmd = "rowAbove" | "rowBelow" | "colLeft" | "colRight" | "delRow" | "delCol" | "delTable" | "merge" | "split" | "selRow" | "selCol" | "selTable" | "header" | "distribute";

export const COMMANDS: { cmd: TableCmd; label: string; sep?: boolean }[] = [
	{ cmd: "rowAbove", label: "Insert row above" },
	{ cmd: "rowBelow", label: "Insert row below" },
	{ cmd: "colLeft", label: "Insert column left" },
	{ cmd: "colRight", label: "Insert column right" },
	{ cmd: "delRow", label: "Delete row", sep: true },
	{ cmd: "delCol", label: "Delete column" },
	{ cmd: "delTable", label: "Delete table" },
	{ cmd: "merge", label: "Merge cells", sep: true },
	{ cmd: "split", label: "Split cell" },
	{ cmd: "selRow", label: "Select row", sep: true },
	{ cmd: "selCol", label: "Select column" },
	{ cmd: "selTable", label: "Select table" },
	{ cmd: "header", label: "Repeat as header row", sep: true },
	{ cmd: "distribute", label: "Distribute columns evenly" },
];

export interface TableApi {
	insertTable(rows: number, cols: number): boolean;
	run(cmd: TableCmd): boolean;
	enabled(cmd: TableCmd): boolean;
	openPicker(): void;
	inTable(): boolean;
}
export const tableApis = new WeakMap<DocxEditor, TableApi>();

interface Ctx { table: HTMLTableElement; g: Grid; gc: GCell; rect: Rect; multi: boolean }

export class TableUI implements TableApi {
	sel: { table: HTMLTableElement; rect: Rect } | null = null;
	drag: { table: HTMLTableElement; start: HTMLTableCellElement } | null = null;
	resize: { table: HTMLTableElement; col: number; x: number; widths: number[]; scale: number; moved: boolean } | null = null;
	menu: HTMLElement | null = null;
	picker: HTMLElement | null = null;
	menuBtn!: HTMLButtonElement;

	constructor(public ed: DocxEditor) {
		const g = ed.group("docx-edit-only docx-table-group", { tab: "insert", order: 10 });
		ed.button("tblInsert", "table", "Insert table", () => this.togglePicker(), g);
		this.menuBtn = ed.button("tblMenu", "table-properties", "Table", () => this.toggleMenuAtButton(), g);
		this.menuBtn.disabled = true;
		const d = ed.root.ownerDocument;
		ed.keyHandlers.push((e) => this.onKey(e));
		ed.beforeInputHandlers.push(() => { this.clearSel(); return false; });
		ed.changeListeners.push(() => { if (this.sel && !this.sel.table.isConnected) this.sel = null; this.updateButton(); });
		ed.on(ed.body, "mousedown", (e) => this.onMouseDown(e));
		ed.on(ed.body, "mousemove", (e) => this.onHover(e));
		ed.on(d, "mousemove", (e) => this.onDrag(e));
		ed.on(d, "mouseup", () => this.onUp());
		ed.on(ed.body, "contextmenu", (e) => this.onContextMenu(e));
		ed.on(d, "mousedown", (e) => {
			const t = e.target as Node;
			if (this.menu && !this.menu.contains(t) && !this.menuBtn.contains(t)) this.closeMenu();
			if (this.picker && !this.picker.contains(t) && !ed.btn.tblInsert.contains(t)) this.closePicker();
		});
		ed.on(d, "selectionchange", () => this.updateButton());
		ed.on(ed.scroller, "scroll", () => { this.closeMenu(); });
		tableApis.set(ed, this);
	}

	destroy() { this.closeMenu(); this.closePicker(); }

	// ------------------------------------------------------------ context

	get body() { return this.ed.body; }
	get doc() { return this.ed.doc; }

	/** The innermost table cell (of an editable body table) containing a node. */
	cellOf(n: Node | null): HTMLTableCellElement | null {
		const e = n ? (n.nodeType === 1 ? (n as Element) : n.parentElement) : null;
		const td = e?.closest<HTMLTableCellElement>("td");
		if (!td || td.dataset.pad !== undefined) return null;
		const table = td.closest<HTMLTableElement>("table.docx-table");
		if (!table || !this.body.contains(table)) return null;
		return td;
	}

	caretCell(): HTMLTableCellElement | null {
		const r = this.ed.currentRange();
		return r ? this.cellOf(r.startContainer) : null;
	}

	ctx(): Ctx | null {
		if (this.sel && this.sel.table.isConnected) {
			const g = buildGrid(this.sel.table);
			const rect = ops.normRect(g, this.sel.rect);
			const gc = g.m[rect.r0]?.[rect.c0];
			if (gc) return { table: this.sel.table, g, gc, rect, multi: ops.cellsIn(g, rect).length > 1 };
		}
		const td = this.caretCell();
		if (!td) return null;
		const table = td.closest<HTMLTableElement>("table.docx-table")!;
		const g = buildGrid(table);
		const gc = g.byTd.get(td);
		if (!gc) return null;
		return { table, g, gc, rect: ops.rectOfCell(gc), multi: false };
	}

	inTable(): boolean { return !!this.ctx(); }

	updateButton() {
		if (this.menuBtn) this.menuBtn.disabled = !this.ed.editing || !this.ctx();
	}

	// ------------------------------------------------------------ cell selection

	setSel(table: HTMLTableElement, rect: Rect) {
		const g = buildGrid(table);
		const R = ops.normRect(g, rect);
		this.clearSelVisual();
		this.sel = { table, rect: R };
		for (const gc of ops.cellsIn(g, R)) gc.td.classList.add("docx-tsel");
	}
	clearSelVisual() {
		this.body.querySelectorAll(".docx-tsel").forEach((x) => { x.classList.remove("docx-tsel"); if (!x.getAttribute("class")) x.removeAttribute("class"); });
	}
	clearSel() { if (this.sel) { this.sel = null; this.clearSelVisual(); } }

	// ------------------------------------------------------------ caret helpers

	caretTarget(div: HTMLElement, atEnd: boolean): [Node, number] {
		const tw = div.ownerDocument.createTreeWalker(div, 4);
		let first: Text | null = null, last: Text | null = null;
		for (let n = tw.nextNode(); n; n = tw.nextNode()) {
			const t = n as Text;
			if (!t.length || t.parentElement?.closest("[data-aid],[data-mid]")) continue;
			if (t.parentElement?.closest("td") !== div.closest("td")) continue;
			first = first ?? t; last = t;
		}
		if (atEnd && last) return [last, last.length];
		if (!atEnd && first) return [first, 0];
		const ps = Array.from(div.querySelectorAll<HTMLElement>("p")).filter((p) => p.closest("td") === div.closest("td"));
		const p = (atEnd ? ps[ps.length - 1] : ps[0]) ?? div;
		const span = p.querySelector<HTMLElement>(":scope > span[data-rid]");
		if (span && !span.textContent) return [span, 0];
		return [p, 0];
	}

	focusCell(td: HTMLTableCellElement, mode: "start" | "end" | "all") {
		const div = cellDiv(td);
		if (!div) return;
		div.focus({ preventScroll: true });
		const d = div.ownerDocument;
		const r = d.createRange();
		const [sn, so] = this.caretTarget(div, mode === "end");
		r.setStart(sn, so);
		if (mode === "all") {
			const [en, eo] = this.caretTarget(div, true);
			r.setEnd(en, eo);
		} else r.collapse(true);
		this.ed.select(r);
		this.ed.lastRange = r.cloneRange();
		td.scrollIntoView?.({ block: "nearest" });
	}

	focusPara(p: HTMLElement, atEnd: boolean) {
		const host = p.closest<HTMLElement>("[contenteditable=true]");
		host?.focus({ preventScroll: true });
		const d = p.ownerDocument;
		const tw = d.createTreeWalker(p, 4);
		let first: Text | null = null, last: Text | null = null;
		for (let n = tw.nextNode(); n; n = tw.nextNode()) if ((n as Text).length) { first = first ?? (n as Text); last = n as Text; }
		const r = d.createRange();
		if (atEnd && last) r.setStart(last, last.length);
		else if (!atEnd && first) r.setStart(first, 0);
		else r.setStart(p, 0);
		r.collapse(true);
		this.ed.select(r);
		this.ed.lastRange = r.cloneRange();
	}

	order(g: Grid): GCell[] { return g.cells.filter((c) => !c.pad); }

	// ------------------------------------------------------------ commands

	enabled(cmd: TableCmd): boolean {
		if (!this.ed.editing) return false;
		const c = this.ctx();
		if (!c) return false;
		if (cmd === "merge") return c.multi && !ops.cellsIn(c.g, c.rect).some((x) => x.pad);
		if (cmd === "split") return !c.multi && (c.gc.rs > 1 || c.gc.cs > 1);
		if (cmd === "distribute") { const w = colWidths(c.table); return w.length > 1 && w.some((x) => x !== w[0]); }
		return true;
	}

	isHeader(): boolean {
		const c = this.ctx();
		return !!c && c.g.rows[c.gc.r0]?.dataset.hdr === "1";
	}

	run(cmd: TableCmd): boolean {
		if (!this.enabled(cmd)) return false;
		const c = this.ctx()!;
		const { table, g, gc, rect } = c;
		const doc = this.doc, body = this.body;
		// selection only commands
		if (cmd === "selRow") { this.setSel(table, { r0: rect.r0, c0: 0, r1: rect.r1, c1: g.nCols - 1 }); return true; }
		if (cmd === "selCol") { this.setSel(table, { r0: 0, c0: rect.c0, r1: g.rows.length - 1, c1: rect.c1 }); return true; }
		if (cmd === "selTable") { this.setSel(table, { r0: 0, c0: 0, r1: g.rows.length - 1, c1: g.nCols - 1 }); return true; }
		this.clearSel();
		const redo = this.ed.redoStack.slice();
		this.ed.record("table", true);
		let ok = false;
		let focus: (() => void) | null = null;
		const keepCaret = () => { const r = this.ed.lastRange; if (r && body.contains(r.startContainer)) { cellDiv(gc.td)?.focus({ preventScroll: true }); this.ed.select(r); } };
		const cellAt = (r: number, col: number) => {
			const g2 = buildGrid(table);
			const rr = Math.max(0, Math.min(r, g2.rows.length - 1));
			const row = g2.m[rr] ?? [];
			return (row[Math.min(col, row.length - 1)] ?? this.order(g2)[0])?.td ?? null;
		};
		switch (cmd) {
			case "rowAbove": case "rowBelow":
				ok = !!ops.insertRow(doc, table, body, rect, cmd === "rowBelow"); focus = keepCaret; break;
			case "colLeft": case "colRight":
				ok = ops.insertColumn(doc, table, body, rect, cmd === "colRight"); focus = keepCaret; break;
			case "delRow": {
				const next = table.nextElementSibling as HTMLElement | null;
				ok = ops.deleteRows(doc, table, body, rect.r0, rect.r1);
				focus = () => {
					if (table.isConnected) { const td = cellAt(rect.r0, rect.c0); if (td) this.focusCell(td, "start"); }
					else if (next?.tagName === "P") this.focusPara(next, false);
				};
				break;
			}
			case "delCol": {
				const next = table.nextElementSibling as HTMLElement | null;
				ok = ops.deleteColumns(doc, table, body, rect.c0, rect.c1);
				focus = () => {
					if (table.isConnected) { const td = cellAt(rect.r0, Math.max(0, rect.c0 - (rect.c0 >= buildGrid(table).nCols ? 1 : 0))); if (td) this.focusCell(td, "start"); }
					else if (next?.tagName === "P") this.focusPara(next, false);
				};
				break;
			}
			case "delTable": {
				const next = table.nextElementSibling as HTMLElement | null;
				const prev = table.previousElementSibling as HTMLElement | null;
				const parent = table.parentElement!;
				ok = ops.deleteTable(doc, table, body);
				focus = () => {
					if (next?.tagName === "P" && next.isConnected) this.focusPara(next, false);
					else if (prev?.tagName === "P" && prev.isConnected) this.focusPara(prev, true);
					else { const p = parent.querySelector<HTMLElement>(":scope > p"); if (p) this.focusPara(p, false); }
				};
				break;
			}
			case "merge":
				ok = ops.mergeCells(doc, table, body, rect);
				focus = () => { const td = cellAt(rect.r0, rect.c0); if (td) this.focusCell(td, "end"); };
				break;
			case "split":
				ok = ops.splitCell(doc, table, body, gc.td);
				focus = () => this.focusCell(gc.td, "end");
				break;
			case "header":
				ok = ops.setHeader(doc, table, body, rect.r0, g.rows[rect.r0].dataset.hdr !== "1"); focus = keepCaret; break;
			case "distribute":
				ok = ops.distributeColumns(doc, table, body); focus = keepCaret; break;
		}
		if (!ok) { this.ed.undoStack.pop(); this.ed.redoStack = redo; return false; }
		focus?.();
		this.ed.changed();
		this.updateButton();
		return true;
	}

	insertTable(rows: number, cols: number): boolean {
		if (!this.ed.editing) return false;
		const r0 = this.ed.currentRange();
		if (!r0 || !this.body.contains(r0.startContainer)) return false;
		const r = r0.cloneRange();
		r.collapse(true);
		this.clearSel();
		const redo = this.ed.redoStack.slice();
		this.ed.record("table", true);
		const table = ops.insertTableAt(this.doc, this.body, r, Math.max(1, Math.min(rows, 63)), Math.max(1, Math.min(cols, 63)));
		if (!table) { this.ed.undoStack.pop(); this.ed.redoStack = redo; return false; }
		const first = this.order(buildGrid(table))[0];
		if (first) this.focusCell(first.td, "start");
		this.ed.changed();
		this.updateButton();
		return true;
	}

	// ------------------------------------------------------------ keyboard

	atEdge(div: HTMLElement, range: Range, end: boolean): boolean {
		const d = div.ownerDocument;
		const r = d.createRange();
		r.selectNodeContents(div);
		if (end) r.setStart(range.endContainer, range.endOffset); else r.setEnd(range.startContainer, range.startOffset);
		if (r.toString().replace(/​/g, "").length) return false;
		const frag = r.cloneContents();
		return !frag.querySelector("[data-aid],img,table");
	}

	caretRect(range: Range): DOMRect | null {
		const rects = range.getClientRects();
		if (rects.length) return rects[0];
		const n = range.startContainer;
		const e = n.nodeType === 1 ? ((n as Element).childNodes[range.startOffset] as Element | undefined) ?? (n as Element) : n.parentElement;
		return e && (e as Element).getBoundingClientRect ? (e as Element).getBoundingClientRect() : null;
	}

	/** Rect of the character at (or just before) the caret: tells which line a caret at a wrap point is on. */
	lineRect(range: Range): DOMRect | null {
		const n = range.startContainer, o = range.startOffset;
		if (n.nodeType === 3) {
			const t = n as Text;
			const r = t.ownerDocument.createRange();
			if (o < t.length) { r.setStart(t, o); r.setEnd(t, o + 1); } else if (o > 0) { r.setStart(t, o - 1); r.setEnd(t, o); } else return this.caretRect(range);
			const b = r.getBoundingClientRect();
			if (b.height) return b;
		}
		return this.caretRect(range);
	}

	/**
	 * Moves the caret one line up or down inside `host` with the browser's own line logic.
	 * Returns false (caret restored) when there is no further line in that direction.
	 */
	lineMove(host: HTMLElement, range: Range, up: boolean): boolean {
		const sel = this.ed.root.ownerDocument.getSelection() as Selection & { modify?(a: string, d: string, g: string): void };
		if (!sel?.modify) return false;
		const before = range.cloneRange();
		sel.modify("move", up ? "backward" : "forward", "line");
		const a = sel.rangeCount ? sel.getRangeAt(0) : null;
		const restore = () => { sel.removeAllRanges(); sel.addRange(before); };
		if (!a || !host.contains(a.startContainer)) { restore(); return false; }
		if (a.startContainer === before.startContainer && a.startOffset === before.startOffset) { restore(); return false; }
		// on the last (first) line some engines move to the end (start) of that line instead
		if (this.atEdge(host, a, !up)) {
			const r1 = this.lineRect(before), r2 = this.lineRect(a);
			if (r1 && r2 && Math.abs(r1.top - r2.top) < 2) { restore(); return false; }
		}
		this.ed.lastRange = a.cloneRange();
		return true;
	}

	prevBlock(el: HTMLElement): HTMLElement | null {
		let e = el.previousElementSibling as HTMLElement | null;
		while (e && e.classList.contains("docx-marker")) e = e.previousElementSibling as HTMLElement | null;
		return e;
	}
	nextBlock(el: HTMLElement): HTMLElement | null {
		let e = el.nextElementSibling as HTMLElement | null;
		while (e && e.classList.contains("docx-marker")) e = e.nextElementSibling as HTMLElement | null;
		return e;
	}

	onKey(e: KeyboardEvent): boolean {
		if (!this.ed.editing || e.isComposing) return false;
		const k = e.key;
		if (k === "Escape") { if (this.menu || this.picker) { this.closeMenu(); this.closePicker(); e.preventDefault(); return true; } if (this.sel) { this.clearSel(); return true; } return false; }
		if (this.sel && (k === "Backspace" || k === "Delete")) { e.preventDefault(); this.clearCells(k === "Backspace"); return true; }
		if (this.sel && !["Shift", "Control", "Alt", "Meta"].includes(k)) this.clearSel();
		const range = this.ed.currentRange();
		if (!range || !this.body.contains(range.startContainer)) return false;
		const mods = e.ctrlKey || e.metaKey || e.altKey;
		const td = this.cellOf(range.startContainer);
		if (k === "Tab" && !mods && td) { e.preventDefault(); e.stopPropagation(); this.tab(td, e.shiftKey); return true; }
		// keep Backspace / Delete next to a table from deleting the whole table
		if ((k === "Backspace" || k === "Delete") && range.collapsed && !mods) {
			const p = (range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement)?.closest<HTMLElement>("p");
			if (p && this.body.contains(p)) {
				const nb = k === "Backspace" ? this.prevBlock(p) : this.nextBlock(p);
				if (nb?.matches("table.docx-table") && this.atEdge(p, range, k === "Delete")) {
					e.preventDefault();
					const cells = this.order(buildGrid(nb as HTMLTableElement));
					const target = k === "Backspace" ? cells[cells.length - 1] : cells[0];
					if (target) this.focusCell(target.td, k === "Backspace" ? "end" : "start");
					return true;
				}
			}
		}
		if (!range.collapsed || mods || e.shiftKey) return false;
		if (k !== "ArrowLeft" && k !== "ArrowRight" && k !== "ArrowUp" && k !== "ArrowDown") return false;
		if (!td) return this.arrowIntoTable(e, range);
		const div = cellDiv(td);
		if (!div) return false;
		const table = td.closest<HTMLTableElement>("table.docx-table")!;
		const g = buildGrid(table);
		const gc = g.byTd.get(td)!;
		const order = this.order(g);
		const i = order.indexOf(gc);
		let target: GCell | null | undefined = null;
		let mode: "start" | "end" = "start";
		if (k === "ArrowLeft" && this.atEdge(div, range, false)) { target = order[i - 1]; mode = "end"; if (!target) return this.leave(table, true, e); }
		else if (k === "ArrowRight" && this.atEdge(div, range, true)) { target = order[i + 1]; if (!target) return this.leave(table, false, e); }
		else if (k === "ArrowUp" || k === "ArrowDown") {
			e.preventDefault();
			if (this.lineMove(div, range, k === "ArrowUp")) return true;
			if (k === "ArrowUp") {
				if (gc.r0 === 0) { this.leave(table, true, e); return true; }
				target = g.m[gc.r0 - 1][gc.c0]; mode = "end";
			} else {
				if (gc.r0 + gc.rs >= g.rows.length) { this.leave(table, false, e); return true; }
				target = g.m[gc.r0 + gc.rs][gc.c0];
			}
		} else return false;
		if (!target || target.pad) return false;
		e.preventDefault();
		this.focusCell(target.td, mode);
		return true;
	}

	/** Arrow out of a table into the paragraph before or after it. */
	leave(table: HTMLTableElement, up: boolean, e: KeyboardEvent): boolean {
		const nb = up ? this.prevBlock(table) : this.nextBlock(table);
		if (!nb || nb.tagName !== "P") return false;
		e.preventDefault();
		this.focusPara(nb, up);
		return true;
	}

	/** Arrow from a paragraph next to a table into the table. */
	arrowIntoTable(e: KeyboardEvent, range: Range): boolean {
		const k = e.key;
		const p = (range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement)?.closest<HTMLElement>("p");
		if (!p) return false;
		const up = k === "ArrowUp" || k === "ArrowLeft";
		const nb = up ? this.prevBlock(p) : this.nextBlock(p);
		if (!nb?.matches("table.docx-table")) return false;
		if (k === "ArrowLeft" || k === "ArrowRight") { if (!this.atEdge(p, range, !up)) return false; }
		else {
			e.preventDefault();
			if (this.lineMove(p, range, up)) return true;
		}
		const g = buildGrid(nb as HTMLTableElement);
		const order = this.order(g);
		const target = up ? (k === "ArrowUp" ? g.m[g.rows.length - 1]?.find((x) => x && !x.pad) ?? order[order.length - 1] : order[order.length - 1]) : order[0];
		if (!target) return false;
		e.preventDefault();
		this.focusCell(target.td, up ? "end" : "start");
		return true;
	}

	tab(td: HTMLTableCellElement, back: boolean) {
		const table = td.closest<HTMLTableElement>("table.docx-table")!;
		const g = buildGrid(table);
		const order = this.order(g);
		const i = order.findIndex((c) => c.td === td);
		if (back) { if (i > 0) this.focusCell(order[i - 1].td, "all"); return; }
		if (i < order.length - 1) { this.focusCell(order[i + 1].td, "all"); return; }
		// Tab in the last cell adds a row, like Word
		const gc = order[i];
		this.clearSel();
		const redo = this.ed.redoStack.slice();
		this.ed.record("table", true);
		const tr = ops.insertRow(this.doc, table, this.body, ops.rectOfCell(gc), true);
		if (!tr) { this.ed.undoStack.pop(); this.ed.redoStack = redo; return; }
		const first = this.order(buildGrid(table)).find((c) => c.td.parentElement === tr);
		if (first) this.focusCell(first.td, "start");
		this.ed.changed();
	}

	/** Backspace / Delete over selected cells: clears their text; Backspace on a whole selected table deletes it. */
	clearCells(backspace: boolean) {
		const s = this.sel!;
		const g = buildGrid(s.table);
		const R = ops.normRect(g, s.rect);
		const whole = R.r0 === 0 && R.c0 === 0 && R.r1 === g.rows.length - 1 && R.c1 === g.nCols - 1;
		this.clearSelVisual();
		this.sel = null;
		this.ed.record("table", true);
		if (whole && backspace) {
			const next = s.table.nextElementSibling as HTMLElement | null;
			ops.deleteTable(this.doc, s.table, this.body);
			if (next?.tagName === "P") this.focusPara(next, false);
		} else {
			for (const gc of ops.cellsIn(g, R)) {
				const div = cellDiv(gc.td);
				if (!div) continue;
				const ps = Array.from(div.children) as HTMLElement[];
				const keep = ps.find((p) => p.tagName === "P");
				for (const c of ps) if (c !== keep) c.remove();
				if (keep) {
					const run = keep.querySelector<HTMLElement>("span[data-rid]");
					keep.innerHTML = "";
					const br = this.doc.h("br"); br.dataset.filler = "";
					if (run) { const sp = this.doc.h("span"); for (const k of Object.keys(run.dataset)) if (k === "rid" || /^[fe][a-z]/.test(k)) sp.dataset[k] = run.dataset[k]; sp.setAttribute("style", run.getAttribute("style") ?? ""); sp.appendChild(br); keep.appendChild(sp); }
					else keep.appendChild(br);
				} else div.appendChild(ops.shellParagraph(this.doc, null));
			}
			const first = g.m[R.r0][R.c0];
			if (first) this.focusCell(first.td, "start");
		}
		this.ed.changed();
	}

	// ------------------------------------------------------------ mouse

	edgeAt(td: HTMLTableCellElement, x: number): number | null {
		const table = td.closest<HTMLTableElement>("table.docx-table");
		if (!table) return null;
		const g = buildGrid(table);
		const gc = g.byTd.get(td);
		if (!gc || gc.pad) return null;
		const r = td.getBoundingClientRect();
		if (x >= r.right - 4 && x <= r.right + 3) return gc.c0 + gc.cs - 1;
		if (x <= r.left + 3 && x >= r.left - 3 && gc.c0 > 0) return gc.c0 - 1;
		return null;
	}

	onHover(e: MouseEvent) {
		if (!this.ed.editing || this.resize || e.buttons) return;
		const td = this.cellOf(e.target as Node);
		this.body.querySelectorAll("table.docx-col-resize").forEach((t) => t !== td?.closest("table") && t.classList.remove("docx-col-resize"));
		if (!td) return;
		const table = td.closest<HTMLTableElement>("table.docx-table")!;
		table.classList.toggle("docx-col-resize", this.edgeAt(td, e.clientX) !== null);
		if (!table.getAttribute("class")) table.removeAttribute("class");
	}

	onMouseDown(e: MouseEvent) {
		if (!this.ed.editing || e.button !== 0) return;
		const td = this.cellOf(e.target as Node);
		if (!td) { this.clearSel(); return; }
		const table = td.closest<HTMLTableElement>("table.docx-table")!;
		const col = this.edgeAt(td, e.clientX);
		if (col !== null) {
			e.preventDefault();
			const rect = table.getBoundingClientRect();
			const scale = table.offsetWidth ? rect.width / table.offsetWidth : 1;
			this.resize = { table, col, x: e.clientX, widths: colWidths(table), scale: scale || 1, moved: false };
			// keyboard shortcuts (undo) must reach the editor after a drag
			if (!this.ed.root.contains(this.ed.root.ownerDocument.activeElement)) cellDiv(td)?.focus({ preventScroll: true });
			this.clearSel();
			return;
		}
		if (e.shiftKey) {
			const cur = this.caretCell();
			if (cur && cur !== td && cur.closest("table") === table) {
				e.preventDefault();
				const g = buildGrid(table);
				const a = g.byTd.get(cur)!, b = g.byTd.get(td)!;
				this.setSel(table, { r0: a.r0, c0: a.c0, r1: b.r0 + b.rs - 1, c1: b.c0 + b.cs - 1 });
				return;
			}
		}
		this.clearSel();
		this.drag = { table, start: td };
	}

	onDrag(e: MouseEvent) {
		if (this.resize) {
			const rz = this.resize;
			if (!(e.buttons & 1)) { this.onUp(); return; }
			const dx = (e.clientX - rz.x) / rz.scale;
			if (!rz.moved && Math.abs(dx) < 2) return;
			if (!rz.moved) { this.ed.record("table", true); rz.moved = true; }
			ops.resizeColumn(rz.table, rz.widths, rz.col, dx * 15);
			e.preventDefault();
			return;
		}
		if (!this.drag || !(e.buttons & 1)) return;
		const t = e.target as Node;
		let td = this.cellOf(t);
		while (td && td.closest("table") !== this.drag.table) td = td.parentElement ? this.cellOf(td.parentElement.closest("table")?.parentElement ?? null) : null;
		if (!td) return;
		if (td === this.drag.start && !this.sel) return;
		const g = buildGrid(this.drag.table);
		const a = g.byTd.get(this.drag.start), b = g.byTd.get(td);
		if (!a || !b) return;
		this.setSel(this.drag.table, { r0: Math.min(a.r0, b.r0), c0: Math.min(a.c0, b.c0), r1: Math.max(a.r0 + a.rs, b.r0 + b.rs) - 1, c1: Math.max(a.c0 + a.cs, b.c0 + b.cs) - 1 });
		// keep the caret in the start cell instead of a native text selection
		const s = this.ed.root.ownerDocument.getSelection();
		if (s && s.rangeCount && !s.getRangeAt(0).collapsed) s.collapseToStart();
	}

	onUp() {
		if (this.resize) {
			const moved = this.resize.moved;
			this.resize = null;
			if (moved) this.ed.changed();
		}
		this.drag = null;
	}

	onContextMenu(e: MouseEvent) {
		if (!this.ed.editing) return;
		const td = this.cellOf(e.target as Node);
		if (!td) return;
		e.preventDefault();
		const inSel = this.sel && td.classList.contains("docx-tsel");
		if (!inSel) {
			this.clearSel();
			if (this.caretCell() !== td) {
				const d = this.ed.root.ownerDocument as Document & { caretRangeFromPoint?(x: number, y: number): Range | null };
				const r = d.caretRangeFromPoint?.(e.clientX, e.clientY);
				if (r && this.cellOf(r.startContainer) === td) { cellDiv(td)?.focus({ preventScroll: true }); this.ed.select(r); this.ed.lastRange = r.cloneRange(); }
				else this.focusCell(td, "end");
			}
		}
		this.openMenu(e.clientX, e.clientY);
	}

	// ------------------------------------------------------------ menu

	openMenu(x: number, y: number) {
		this.closeMenu();
		this.closePicker();
		const d = this.ed.root.ownerDocument;
		const m = d.createElement("div");
		m.className = "docx-table-menu menu";
		m.addEventListener("mousedown", (ev) => ev.preventDefault());
		for (const it of COMMANDS) {
			if (it.sep) { const s = d.createElement("div"); s.className = "docx-table-menu-sep"; m.appendChild(s); }
			const b = d.createElement("div");
			b.className = "docx-table-menu-item";
			b.dataset.cmd = it.cmd;
			b.textContent = it.label;
			if (it.cmd === "header" && this.isHeader()) b.classList.add("is-checked");
			if (!this.enabled(it.cmd)) b.classList.add("is-disabled");
			b.addEventListener("click", (ev) => {
				ev.preventDefault();
				if (b.classList.contains("is-disabled")) return;
				this.closeMenu();
				this.run(it.cmd);
			});
			m.appendChild(b);
		}
		this.ed.root.appendChild(m);
		const vw = d.defaultView?.innerWidth ?? 1000, vh = d.defaultView?.innerHeight ?? 800;
		const r = m.getBoundingClientRect();
		m.style.left = Math.max(4, Math.min(x, vw - r.width - 4)) + "px";
		m.style.top = Math.max(4, Math.min(y, vh - r.height - 4)) + "px";
		this.menu = m;
	}
	closeMenu() { this.menu?.remove(); this.menu = null; }

	toggleMenuAtButton() {
		if (this.menu) { this.closeMenu(); return; }
		const r = this.menuBtn.getBoundingClientRect();
		this.openMenu(r.left, r.bottom + 2);
	}

	// ------------------------------------------------------------ insert picker

	togglePicker() { if (this.picker) this.closePicker(); else this.openPicker(); }

	openPicker() {
		this.closeMenu();
		this.closePicker();
		if (!this.ed.editing) return;
		const d = this.ed.root.ownerDocument;
		const ROWS = 8, COLS = 10;
		const p = d.createElement("div");
		p.className = "docx-table-picker";
		p.tabIndex = -1;
		const label = d.createElement("div");
		label.className = "docx-table-picker-label";
		const grid = d.createElement("div");
		grid.className = "docx-table-picker-grid";
		let cur = { r: 1, c: 1 };
		const paint = () => {
			grid.querySelectorAll<HTMLElement>(".docx-table-picker-cell").forEach((c) => {
				const on = +c.dataset.r! <= cur.r && +c.dataset.c! <= cur.c;
				c.classList.toggle("is-on", on);
			});
			label.textContent = `${cur.r} x ${cur.c} table`;
		};
		for (let r = 1; r <= ROWS; r++) for (let c = 1; c <= COLS; c++) {
			const cell = d.createElement("div");
			cell.className = "docx-table-picker-cell";
			cell.dataset.r = String(r); cell.dataset.c = String(c);
			cell.addEventListener("mouseenter", () => { cur = { r, c }; paint(); });
			cell.addEventListener("click", (ev) => { ev.preventDefault(); this.closePicker(); this.insertTable(r, c); });
			grid.appendChild(cell);
		}
		p.addEventListener("mousedown", (ev) => ev.preventDefault());
		p.addEventListener("keydown", (ev) => {
			const k = ev.key;
			if (k === "ArrowRight") cur.c = Math.min(COLS, cur.c + 1);
			else if (k === "ArrowLeft") cur.c = Math.max(1, cur.c - 1);
			else if (k === "ArrowDown") cur.r = Math.min(ROWS, cur.r + 1);
			else if (k === "ArrowUp") cur.r = Math.max(1, cur.r - 1);
			else if (k === "Enter") { ev.preventDefault(); ev.stopPropagation(); const { r, c } = cur; this.closePicker(); this.insertTable(r, c); return; }
			else if (k === "Escape") { ev.preventDefault(); ev.stopPropagation(); this.closePicker(); return; }
			else return;
			ev.preventDefault(); ev.stopPropagation();
			paint();
		});
		p.append(grid, label);
		this.ed.root.appendChild(p);
		const b = this.ed.btn.tblInsert.getBoundingClientRect();
		p.style.left = b.left + "px";
		p.style.top = b.bottom + 2 + "px";
		paint();
		this.picker = p;
		// keep the caret where the table goes; the picker takes keys while open
		this.ed.captureRange();
		p.focus({ preventScroll: true });
	}
	closePicker() {
		if (!this.picker) return;
		this.picker.remove();
		this.picker = null;
		const r = this.ed.lastRange;
		if (r && this.body.contains(r.startContainer)) {
			const host = (r.startContainer.nodeType === 1 ? (r.startContainer as HTMLElement) : r.startContainer.parentElement)?.closest<HTMLElement>("[contenteditable=true]");
			host?.focus({ preventScroll: true });
			this.ed.select(r);
		}
	}
}
