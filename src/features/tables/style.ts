/*
 * Table style resolution: table borders, cell borders, shading, cell margins, table style
 * conditional formatting (w:tblStylePr) and the paragraph / run properties a table style
 * contributes to the text inside its cells.
 *
 * Everything here is read only on the XML. Results are plain objects used by the renderer
 * (CSS on td / tr / table) and by the paragraph layer hook (text props).
 */
import { DocxDocument, W, wKid, wKids, wAttr, num, isW, readPPr, readRPr, ParaProps, RunProps } from "../../engine";

export const COND_ORDER = ["wholeTable", "band1Vert", "band2Vert", "band1Horz", "band2Horz", "firstCol", "lastCol", "firstRow", "lastRow", "neCell", "nwCell", "seCell", "swCell"] as const;
export type CondType = (typeof COND_ORDER)[number];

export interface Look { firstRow: boolean; lastRow: boolean; firstCol: boolean; lastCol: boolean; noHBand: boolean; noVBand: boolean }

/** One border side. `none` means explicitly no border. */
export interface Border { none: boolean; style: string; width: number; color: string; rank: number }
export type Side = "top" | "left" | "bottom" | "right" | "insideH" | "insideV";
export type Borders = Partial<Record<Side, Border>>;

export interface CondLayer {
	type: CondType;
	pPr: Element[]; rPr: Element[]; tcPr: Element[]; tblPr: Element[];
}

export interface TableInfo {
	tbl: Element;
	look: Look;
	rowBand: number; colBand: number;
	borders: Borders; // table level (style chain then direct)
	cellMar: Margins; // default cell margins in twips
	shd: string | null; // table background
	jc: string | null; ind: number | null;
	layers: Map<CondType, CondLayer>; // style layers ("wholeTable" holds the style's own pPr/rPr/tcPr)
	styleId: string | null;
}

export interface Margins { top: number; left: number; bottom: number; right: number }

export interface CellPos { r0: number; c0: number; rs: number; cs: number; nRows: number; nCols: number; hdr: number }

export interface CellFormat {
	shd: string | null;
	vAlign: string | null;
	mar: Margins;
	textDir: string | null;
	sides: Record<"top" | "left" | "bottom" | "right", { b: Border | null; level: number }>;
	pPr: Element[]; rPr: Element[];
	noWrap: boolean;
}

// ---------------------------------------------------------------- primitive readers

const BORDER_RANK: Record<string, number> = { double: 8, triple: 8, thickThinSmallGap: 8, thinThickSmallGap: 8, thinThickThinSmallGap: 8, thickThinMediumGap: 8, thinThickMediumGap: 8, thinThickThinMediumGap: 8, thickThinLargeGap: 8, thinThickLargeGap: 8, thinThickThinLargeGap: 8, single: 7, thick: 7, threeDEmboss: 6, threeDEngrave: 6, outset: 6, inset: 6, wave: 5, doubleWave: 5, dashDotStroked: 4, dashed: 4, dashSmallGap: 4, dotDash: 3, dotDotDash: 3, dotted: 2 };

export function cssBorderStyle(val: string): string {
	if (/^(double|triple)$|Gap$/.test(val)) return "double";
	if (/^dash|^dotDash|^dotDotDash/.test(val)) return "dashed";
	if (val === "dotted") return "dotted";
	if (val === "inset") return "inset";
	if (val === "outset") return "outset";
	if (val === "threeDEmboss") return "ridge";
	if (val === "threeDEngrave") return "groove";
	return "solid";
}

export function readBorder(el: Element | null): Border | undefined {
	if (!el) return undefined;
	const val = wAttr(el, "val") ?? "single";
	if (val === "nil" || val === "none") return { none: true, style: "none", width: 0, color: "", rank: 0 };
	const sz = num(wAttr(el, "sz")) ?? 4; // eighths of a point
	const style = cssBorderStyle(val);
	let width = (sz / 8) * (96 / 72);
	if (val === "thick") width = Math.max(width, 2);
	if (style === "double") width = Math.max(3, width * 3);
	width = Math.max(1, Math.round(width * 100) / 100);
	const c = wAttr(el, "color");
	const color = !c || c === "auto" ? "#000000" : "#" + c;
	return { none: false, style, width, color, rank: BORDER_RANK[val] ?? 1 };
}

/** Reads tblBorders / tcBorders into sides; start/end map to left/right. */
export function readBorders(el: Element | null): Borders {
	const o: Borders = {};
	if (!el) return o;
	for (const c of wKids(el)) {
		const n = c.localName === "start" ? "left" : c.localName === "end" ? "right" : c.localName;
		if (n === "top" || n === "left" || n === "bottom" || n === "right" || n === "insideH" || n === "insideV") o[n] = readBorder(c);
	}
	return o;
}

export function readMargins(el: Element | null, into: Margins): Margins {
	if (!el) return into;
	for (const c of wKids(el)) {
		const n = c.localName === "start" ? "left" : c.localName === "end" ? "right" : c.localName;
		if (n !== "top" && n !== "left" && n !== "bottom" && n !== "right") continue;
		const t = wAttr(c, "type");
		const v = num(wAttr(c, "w"));
		if (v === undefined) continue;
		if (t === "nil") into[n] = 0;
		else if (!t || t === "dxa") into[n] = v;
	}
	return into;
}

function hex(c: string): [number, number, number] | null {
	const m = /^#?([0-9a-f]{6})$/i.exec(c);
	if (!m) return null;
	const v = parseInt(m[1], 16);
	return [(v >> 16) & 255, (v >> 8) & 255, v & 255];
}
function toHex(rgb: number[]): string {
	return "#" + rgb.map((x) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, "0")).join("");
}

/** Resolves w:shd to a CSS color, or null when it shows no fill. */
export function readShd(el: Element | null): string | null | undefined {
	if (!el) return undefined;
	const val = wAttr(el, "val") ?? "clear";
	const fill = wAttr(el, "fill");
	const color = wAttr(el, "color");
	const fillRgb = fill && fill !== "auto" ? hex(fill) : null;
	const colRgb = color && color !== "auto" ? hex(color) : [0, 0, 0];
	if (val === "nil") return null;
	if (val === "solid") return toHex(colRgb ?? [0, 0, 0]);
	const pm = /^pct(\d+)$/.exec(val);
	if (pm && colRgb) {
		const f = parseInt(pm[1], 10) / 100;
		const base = fillRgb ?? [255, 255, 255];
		return toHex(base.map((b, i) => b * (1 - f) + colRgb[i] * f));
	}
	return fillRgb ? toHex(fillRgb) : null;
}

export function isDark(color: string | null): boolean {
	const rgb = color ? hex(color) : null;
	if (!rgb) return false;
	return 0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2] < 110;
}

export function readLook(el: Element | null): Look {
	const look: Look = { firstRow: false, lastRow: false, firstCol: false, lastCol: false, noHBand: false, noVBand: false };
	if (!el) return look;
	const v = parseInt(wAttr(el, "val") ?? "0", 16) || 0;
	look.firstRow = !!(v & 0x20); look.lastRow = !!(v & 0x40); look.firstCol = !!(v & 0x80); look.lastCol = !!(v & 0x100);
	look.noHBand = !!(v & 0x200); look.noVBand = !!(v & 0x400);
	const flag = (n: string, k: keyof Look) => { const a = wAttr(el, n); if (a !== null) look[k] = a === "1" || a === "true" || a === "on"; };
	flag("firstRow", "firstRow"); flag("lastRow", "lastRow"); flag("firstColumn", "firstCol"); flag("lastColumn", "lastCol");
	flag("noHBand", "noHBand"); flag("noVBand", "noVBand");
	return look;
}

// ---------------------------------------------------------------- table info

function defaultTableStyle(doc: DocxDocument): string | null {
	for (const [id, s] of doc.styles.map) {
		const d = wAttr(s, "default");
		if (wAttr(s, "type") === "table" && (d === "1" || d === "true" || d === "on")) return id;
	}
	return null;
}

function infoCache(doc: DocxDocument): WeakMap<Element, TableInfo> {
	let c = doc.ext.tableInfo as WeakMap<Element, TableInfo> | undefined;
	if (!c) { c = new WeakMap(); doc.ext.tableInfo = c; }
	return c;
}

export function invalidateInfo(doc: DocxDocument, tbl: Element) {
	infoCache(doc).delete(tbl);
}

export function tableInfo(doc: DocxDocument, tbl: Element): TableInfo {
	const cache = infoCache(doc);
	const hit = cache.get(tbl);
	if (hit) return hit;
	const tblPr = wKid(tbl, "tblPr");
	const styleId = wAttr(wKid(tblPr, "tblStyle"), "val") ?? defaultTableStyle(doc);
	const chain = doc.styles.chain(styleId).filter((s) => wAttr(s, "type") === "table" || !wAttr(s, "type"));
	const info: TableInfo = {
		tbl, look: readLook(wKid(tblPr, "tblLook")), rowBand: 1, colBand: 1, borders: {},
		cellMar: { top: 0, left: 108, bottom: 0, right: 108 }, shd: null, jc: null, ind: null,
		layers: new Map(), styleId,
	};
	const layer = (t: CondType) => {
		let l = info.layers.get(t);
		if (!l) { l = { type: t, pPr: [], rPr: [], tcPr: [], tblPr: [] }; info.layers.set(t, l); }
		return l;
	};
	const applyTblPr = (p: Element | null) => {
		if (!p) return;
		Object.assign(info.borders, readBorders(wKid(p, "tblBorders")));
		readMargins(wKid(p, "tblCellMar"), info.cellMar);
		const s = readShd(wKid(p, "shd")); if (s !== undefined) info.shd = s;
		const rb = num(wAttr(wKid(p, "tblStyleRowBandSize"), "val")); if (rb) info.rowBand = rb;
		const cb = num(wAttr(wKid(p, "tblStyleColBandSize"), "val")); if (cb) info.colBand = cb;
		const jc = wAttr(wKid(p, "jc"), "val"); if (jc) info.jc = jc;
		const ind = wKid(p, "tblInd"); if (ind && (wAttr(ind, "type") ?? "dxa") === "dxa") info.ind = num(wAttr(ind, "w")) ?? null;
	};
	for (const s of chain) {
		applyTblPr(wKid(s, "tblPr"));
		const whole = layer("wholeTable");
		const pp = wKid(s, "pPr"); if (pp) whole.pPr.push(pp);
		const rp = wKid(s, "rPr"); if (rp) whole.rPr.push(rp);
		const tp = wKid(s, "tcPr"); if (tp) whole.tcPr.push(tp);
		for (const c of wKids(s, "tblStylePr")) {
			const t = wAttr(c, "type") as CondType | null;
			if (!t || !COND_ORDER.includes(t)) continue;
			const l = layer(t);
			const a = wKid(c, "pPr"); if (a) l.pPr.push(a);
			const b = wKid(c, "rPr"); if (b) l.rPr.push(b);
			const d = wKid(c, "tcPr"); if (d) l.tcPr.push(d);
			const e = wKid(c, "tblPr"); if (e) l.tblPr.push(e);
		}
	}
	applyTblPr(tblPr);
	cache.set(tbl, info);
	return info;
}

// ---------------------------------------------------------------- conditional regions

interface Rect { r0: number; c0: number; r1: number; c1: number } // inclusive

/** Conditional types that apply to a cell, in increasing priority, with the region each covers. */
export function condRegions(info: TableInfo, pos: CellPos): { type: CondType; rect: Rect }[] {
	const out: { type: CondType; rect: Rect }[] = [];
	const { nRows, nCols } = pos;
	const lastR = nRows - 1, lastC = nCols - 1;
	const r = pos.r0, c = pos.c0;
	const re = pos.r0 + pos.rs - 1, ce = pos.c0 + pos.cs - 1;
	const look = info.look;
	const hdr = look.firstRow ? Math.max(1, pos.hdr) : 0;
	const isFirstRow = look.firstRow && r < hdr;
	const isLastRow = look.lastRow && re === lastR && nRows > hdr;
	const isFirstCol = look.firstCol && c === 0;
	const isLastCol = look.lastCol && ce === lastC && nCols > 1;
	out.push({ type: "wholeTable", rect: { r0: 0, c0: 0, r1: lastR, c1: lastC } });
	if (!look.noVBand && !isFirstCol && !isLastCol) {
		const start = look.firstCol ? 1 : 0;
		const k = Math.floor((c - start) / info.colBand);
		const b0 = start + k * info.colBand;
		out.push({ type: k % 2 === 0 ? "band1Vert" : "band2Vert", rect: { r0: 0, c0: b0, r1: lastR, c1: Math.min(lastC, b0 + info.colBand - 1) } });
	}
	if (!look.noHBand && !isFirstRow && !isLastRow) {
		const start = hdr;
		const k = Math.floor((r - start) / info.rowBand);
		const b0 = start + k * info.rowBand;
		out.push({ type: k % 2 === 0 ? "band1Horz" : "band2Horz", rect: { r0: b0, c0: 0, r1: Math.min(lastR, b0 + info.rowBand - 1), c1: lastC } });
	}
	if (isFirstCol) out.push({ type: "firstCol", rect: { r0: 0, c0: 0, r1: lastR, c1: 0 } });
	if (isLastCol) out.push({ type: "lastCol", rect: { r0: 0, c0: lastC, r1: lastR, c1: lastC } });
	if (isFirstRow) out.push({ type: "firstRow", rect: { r0: 0, c0: 0, r1: hdr - 1, c1: lastC } });
	if (isLastRow) out.push({ type: "lastRow", rect: { r0: lastR, c0: 0, r1: lastR, c1: lastC } });
	if (isFirstRow && isLastCol) out.push({ type: "neCell", rect: { r0: r, c0: c, r1: re, c1: ce } });
	if (isFirstRow && isFirstCol) out.push({ type: "nwCell", rect: { r0: r, c0: c, r1: re, c1: ce } });
	if (isLastRow && isLastCol) out.push({ type: "seCell", rect: { r0: r, c0: c, r1: re, c1: ce } });
	if (isLastRow && isFirstCol) out.push({ type: "swCell", rect: { r0: r, c0: c, r1: re, c1: ce } });
	return out.filter((x) => info.layers.has(x.type));
}

/** Computes everything about how one cell looks. `tcPr` is the cell's own properties. */
export function cellFormat(info: TableInfo, pos: CellPos, tcPr: Element | null): CellFormat {
	const fmt: CellFormat = {
		shd: info.shd, vAlign: null, mar: { ...info.cellMar }, textDir: null, pPr: [], rPr: [], noWrap: false,
		sides: { top: { b: null, level: 0 }, left: { b: null, level: 0 }, bottom: { b: null, level: 0 }, right: { b: null, level: 0 } },
	};
	const lastR = pos.nRows - 1, lastC = pos.nCols - 1;
	const re = pos.r0 + pos.rs - 1, ce = pos.c0 + pos.cs - 1;
	// table level borders: outer edges or inside lines
	const tb = info.borders;
	const setSide = (side: "top" | "left" | "bottom" | "right", b: Border | undefined, level: number) => {
		if (b === undefined) return;
		fmt.sides[side] = { b: b.none ? null : b, level };
	};
	setSide("top", pos.r0 === 0 ? tb.top : tb.insideH, 0);
	setSide("bottom", re >= lastR ? tb.bottom : tb.insideH, 0);
	setSide("left", pos.c0 === 0 ? tb.left : tb.insideV, 0);
	setSide("right", ce >= lastC ? tb.right : tb.insideV, 0);
	const applyTcPr = (p: Element, level: number, rect: Rect | null) => {
		const s = readShd(wKid(p, "shd")); if (s !== undefined) fmt.shd = s;
		const va = wAttr(wKid(p, "vAlign"), "val"); if (va) fmt.vAlign = va;
		readMargins(wKid(p, "tcMar"), fmt.mar);
		const td = wAttr(wKid(p, "textDirection"), "val"); if (td) fmt.textDir = td;
		if (wKid(p, "noWrap")) fmt.noWrap = true;
		const bs = readBorders(wKid(p, "tcBorders"));
		if (!rect) { // the cell's own borders
			setSide("top", bs.top, level); setSide("bottom", bs.bottom, level);
			setSide("left", bs.left, level); setSide("right", bs.right, level);
			return;
		}
		setSide("top", pos.r0 === rect.r0 ? bs.top : bs.insideH, level);
		setSide("bottom", re >= rect.r1 ? bs.bottom : bs.insideH, level);
		setSide("left", pos.c0 === rect.c0 ? bs.left : bs.insideV, level);
		setSide("right", ce >= rect.c1 ? bs.right : bs.insideV, level);
	};
	for (const { type, rect } of condRegions(info, pos)) {
		const l = info.layers.get(type)!;
		for (const tp of l.tblPr) {
			// conditional table properties: borders of the region and cell margins
			const bs = readBorders(wKid(tp, "tblBorders"));
			if (Object.keys(bs).length) {
				setSide("top", pos.r0 === rect.r0 ? bs.top : bs.insideH, 1);
				setSide("bottom", re >= rect.r1 ? bs.bottom : bs.insideH, 1);
				setSide("left", pos.c0 === rect.c0 ? bs.left : bs.insideV, 1);
				setSide("right", ce >= rect.c1 ? bs.right : bs.insideV, 1);
			}
			readMargins(wKid(tp, "tblCellMar"), fmt.mar);
			const s = readShd(wKid(tp, "shd")); if (s !== undefined) fmt.shd = s;
		}
		for (const tp of l.tcPr) applyTcPr(tp, 1, rect);
		fmt.pPr.push(...l.pPr);
		fmt.rPr.push(...l.rPr);
	}
	if (tcPr) applyTcPr(tcPr, 2, null);
	return fmt;
}

/** Applies a cell's table style text layers onto resolved paragraph and run properties. */
export function applyTextLayers(doc: DocxDocument, fmt: CellFormat, para: ParaProps, run: RunProps) {
	for (const p of fmt.pPr) {
		const pp = readPPr(p);
		delete pp.numId; delete pp.ilvl;
		Object.assign(para, pp);
	}
	for (const r of fmt.rPr) Object.assign(run, readRPr(r, doc.styles.theme));
}

export function isTableStyle(doc: DocxDocument, id: string): boolean {
	const s = doc.styles.map.get(id);
	return !!s && wAttr(s, "type") === "table";
}

export { W, isW };
