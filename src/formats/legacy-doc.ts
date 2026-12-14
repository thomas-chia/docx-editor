/*
 * Word 97 to 2003 binary (.doc) reader ([MS-DOC]), enough for a read only view: the main
 * document text with paragraphs, tables (cells and rows), headings (built in Heading 1 to 9
 * slots), and bold / italic / underline / strike from the character property FKPs.
 * Pure TypeScript on Uint8Array, no Node APIs.
 *
 * Text lives in the WordDocument stream at file offsets given by the piece table (Clx in
 * the 0Table or 1Table stream). Character and paragraph properties are found in FKP pages
 * of the WordDocument stream, indexed by file offset through PlcBteChpx / PlcBtePapx.
 */
import { cfbStream, isCfb, readCfb } from "./cfb";

export interface LegacyRun { text: string; b?: boolean; i?: boolean; u?: boolean; s?: boolean; br?: "line" | "page"; tab?: boolean }
export interface LegacyPara { type: "p"; runs: LegacyRun[]; heading?: number }
export interface LegacyTable { type: "table"; rows: LegacyPara[][][] } // rows → cells → paragraphs
export type LegacyBlock = LegacyPara | LegacyTable;

export function isLegacyDoc(data: Uint8Array): boolean {
	if (!isCfb(data)) return false;
	try { return !!cfbStream(readCfb(data), "WordDocument"); } catch { return false; }
}

interface CharProps { b?: boolean; i?: boolean; u?: boolean; s?: boolean; hidden?: boolean; deleted?: boolean }
interface ParaProps { istd: number; inTable: boolean; ttp: boolean; itap: number }
interface Run<T> { start: number; end: number; props: T } // byte offsets in WordDocument

/** Operand size of a sprm ([MS-DOC] 2.2.5.1), given the bytes after the 2 byte opcode. */
function sprmSize(sprm: number, buf: Uint8Array, at: number): number {
	const spra = sprm >> 13;
	switch (spra) {
		case 0: case 1: return 1;
		case 2: case 4: case 5: return 2;
		case 3: return 4;
		case 7: return 3;
		default: {
			if (sprm === 0xd608 || sprm === 0xd606) { // sprmTDefTable, sprmTDefTable10: 2 byte size
				return at + 1 < buf.length ? (buf[at] | (buf[at + 1] << 8)) + 1 : 1;
			}
			if (sprm === 0xc615) { // sprmPChgTabs
				const n = buf[at];
				return n === 255 ? 1 + buf[at + 1] * 4 + 1 + buf[at + 2 + buf[at + 1] * 4] * 3 + 1 : n + 1;
			}
			return (buf[at] ?? 0) + 1;
		}
	}
}

function eachSprm(buf: Uint8Array, start: number, end: number, fn: (sprm: number, at: number, size: number) => void) {
	let o = start;
	while (o + 2 <= end) {
		const sprm = buf[o] | (buf[o + 1] << 8);
		const size = sprmSize(sprm, buf, o + 2);
		fn(sprm, o + 2, size);
		o += 2 + size;
	}
}

const toggle = (v: number) => v === 1 || v === 0x81;

export function parseLegacyDoc(data: Uint8Array): LegacyBlock[] {
	const entries = readCfb(data);
	const wd = cfbStream(entries, "WordDocument");
	if (!wd) throw new Error("Not a Word document (no WordDocument stream).");
	const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
	if (dv.getUint16(0, true) !== 0xa5ec) throw new Error("Not a Word 97 to 2003 document.");
	const flags = dv.getUint16(0x0a, true);
	if (flags & 0x0100) throw new Error("This .doc is password protected. Open it in Word and save it as .docx.");
	const table = cfbStream(entries, flags & 0x0200 ? "1Table" : "0Table");
	if (!table) throw new Error("This .doc has no table stream.");
	const tdv = new DataView(table.buffer, table.byteOffset, table.byteLength);
	const ccpText = dv.getUint32(0x4c, true);
	const fcLcb = (i: number) => ({ fc: dv.getUint32(0x9a + i * 8, true), lcb: dv.getUint32(0x9a + i * 8 + 4, true) });

	// ---- piece table
	const clx = fcLcb(33);
	let o = clx.fc;
	const clxEnd = clx.fc + clx.lcb;
	while (o < clxEnd && table[o] === 0x01) o += 3 + tdv.getUint16(o + 1, true); // skip Prc
	if (table[o] !== 0x02) throw new Error("This .doc has no piece table.");
	const lcb = tdv.getUint32(o + 1, true);
	const plc = o + 5;
	const n = (lcb - 4) / 12;
	interface Piece { cp: number; cpEnd: number; fc: number; compressed: boolean }
	const pieces: Piece[] = [];
	for (let i = 0; i < n; i++) {
		const cp = tdv.getUint32(plc + i * 4, true), cpEnd = tdv.getUint32(plc + (i + 1) * 4, true);
		const raw = tdv.getUint32(plc + (n + 1) * 4 + i * 8 + 2, true);
		const compressed = (raw & 0x40000000) !== 0;
		pieces.push({ cp, cpEnd, fc: compressed ? (raw & 0x3fffffff) / 2 : raw & 0x3fffffff, compressed });
	}
	// ---- characters of the main document with their byte offsets
	const cp1252 = new TextDecoder("windows-1252");
	const chars: string[] = [];
	const fcs: number[] = [];
	for (const p of pieces) {
		if (p.cp >= ccpText) break;
		const end = Math.min(p.cpEnd, ccpText);
		for (let cp = p.cp; cp < end; cp++) {
			const k = cp - p.cp;
			if (p.compressed) {
				const at = p.fc + k;
				chars.push(cp1252.decode(wd.subarray(at, at + 1)));
				fcs.push(at);
			} else {
				const at = p.fc + k * 2;
				chars.push(String.fromCharCode(wd[at] | (wd[at + 1] << 8)));
				fcs.push(at);
			}
		}
	}
	// ---- FKP based properties (best effort: a parsing problem just drops formatting)
	const fkpRuns = <T>(index: number, papx: boolean, read: (page: number, off: number) => T): Run<T>[] => {
		const out: Run<T>[] = [];
		try {
			const { fc, lcb } = fcLcb(index);
			if (!lcb) return out;
			const m = (lcb - 4) / 8;
			for (let i = 0; i < m; i++) {
				const pn = tdv.getUint32(fc + (m + 1) * 4 + i * 4, true) & 0x3fffff;
				const page = pn * 512;
				if (page + 512 > wd.length) continue;
				const crun = wd[page + 511];
				for (let k = 0; k < crun; k++) {
					const start = dv.getUint32(page + k * 4, true), end = dv.getUint32(page + (k + 1) * 4, true);
					const bo = papx ? wd[page + (crun + 1) * 4 + k * 13] : wd[page + (crun + 1) * 4 + k];
					out.push({ start, end, props: read(page, bo * 2) });
				}
			}
		} catch (e) { console.warn("[docx-editor] .doc properties skipped", e); }
		return out.sort((a, b) => a.start - b.start);
	};
	const chpx = fkpRuns<CharProps>(12, false, (page, off) => {
		const pr: CharProps = {};
		if (!off) return pr;
		const cb = wd[page + off];
		eachSprm(wd, page + off + 1, page + off + 1 + cb, (sprm, at) => {
			const v = wd[at];
			if (sprm === 0x0835) pr.b = toggle(v);
			else if (sprm === 0x0836) pr.i = toggle(v);
			else if (sprm === 0x0837) pr.s = toggle(v);
			else if (sprm === 0x2a3e) pr.u = v !== 0;
			else if (sprm === 0x083c) pr.hidden = toggle(v);
			else if (sprm === 0x0800) pr.deleted = toggle(v);
		});
		return pr;
	});
	const papx = fkpRuns<ParaProps>(13, true, (page, off) => {
		const pr: ParaProps = { istd: 0, inTable: false, ttp: false, itap: 0 };
		if (!off) return pr;
		let cb = wd[page + off];
		let start = page + off + 1;
		let size: number;
		if (cb === 0) { cb = wd[start]; start++; size = cb * 2; } else size = cb * 2 - 1;
		pr.istd = wd[start] | (wd[start + 1] << 8);
		eachSprm(wd, start + 2, start + size, (sprm, at) => {
			if (sprm === 0x2416) pr.inTable = wd[at] !== 0;
			else if (sprm === 0x2417) pr.ttp = wd[at] !== 0;
			else if (sprm === 0x6649) pr.itap = dv.getUint32(at, true);
			else if (sprm === 0x244b) pr.inTable = pr.inTable || wd[at] !== 0; // sprmPFInnerTableCell
			else if (sprm === 0x244c) pr.ttp = pr.ttp || wd[at] !== 0; // sprmPFInnerTtp
		});
		if (pr.itap > 0) pr.inTable = true;
		if (pr.itap > 1) pr.ttp = false; // nested table rows are flattened into the outer cell
		return pr;
	});
	const find = <T>(runs: Run<T>[], fc: number): T | null => {
		let lo = 0, hi = runs.length - 1;
		while (lo <= hi) {
			const mid = (lo + hi) >> 1;
			const r = runs[mid];
			if (fc < r.start) hi = mid - 1;
			else if (fc >= r.end) lo = mid + 1;
			else return r.props;
		}
		return null;
	};

	// ---- walk the text: fields, special characters, paragraphs, cells
	const blocks: LegacyBlock[] = [];
	let runs: LegacyRun[] = [];
	let rowCells: LegacyPara[][] = [];
	let cellParas: LegacyPara[] = [];
	let tbl: LegacyTable | null = null;
	const fieldStack: { showing: boolean }[] = [];
	const visible = () => fieldStack.every((f) => f.showing);
	const push = (text: string, props: CharProps | null, extra?: Partial<LegacyRun>) => {
		const r: LegacyRun = { text, ...extra };
		if (props?.b) r.b = true;
		if (props?.i) r.i = true;
		if (props?.u) r.u = true;
		if (props?.s) r.s = true;
		const last = runs[runs.length - 1];
		if (last && !extra && !last.br && !last.tab && !!last.b === !!r.b && !!last.i === !!r.i && !!last.u === !!r.u && !!last.s === !!r.s) last.text += text;
		else runs.push(r);
	};
	const endPara = (pp: ParaProps | null, cellEnd: boolean) => {
		const para: LegacyPara = { type: "p", runs };
		runs = [];
		if (pp && pp.istd >= 1 && pp.istd <= 9) para.heading = pp.istd;
		const inTable = !!pp?.inTable || cellEnd;
		if (!inTable) {
			if (tbl) { flushRow(); blocks.push(tbl); tbl = null; }
			blocks.push(para);
			return;
		}
		if (!tbl) tbl = { type: "table", rows: [] };
		if (pp?.ttp) { flushRow(); return; } // row end mark carries no text
		cellParas.push(para);
		if (cellEnd) { rowCells.push(cellParas); cellParas = []; }
	};
	const flushRow = () => {
		if (cellParas.length) { rowCells.push(cellParas); cellParas = []; }
		if (rowCells.length && tbl) tbl.rows.push(rowCells);
		rowCells = [];
	};
	for (let k = 0; k < chars.length; k++) {
		const ch = chars[k];
		const c = ch.charCodeAt(0);
		const fc = fcs[k];
		if (c === 0x13) { fieldStack.push({ showing: false }); continue; }
		if (c === 0x14) { if (fieldStack.length) fieldStack[fieldStack.length - 1].showing = true; continue; }
		if (c === 0x15) { fieldStack.pop(); continue; }
		if (c === 0x0d || c === 0x07) {
			const pp = find(papx, fc);
			endPara(pp, c === 0x07 && !pp?.ttp);
			continue;
		}
		if (!visible()) continue;
		const cp = find(chpx, fc);
		if (cp?.hidden || cp?.deleted) continue;
		if (c === 0x0b) { push("", cp, { br: "line" }); continue; }
		if (c === 0x0c) { push("", cp, { br: "page" }); continue; }
		if (c === 0x09) { push("", cp, { tab: true }); continue; }
		if (c === 0x1e) { push("‑", cp); continue; }
		if (c < 0x20) continue; // pictures, footnote and annotation references, optional hyphens
		push(ch, cp);
	}
	if (runs.length) endPara(null, false);
	if (tbl) { flushRow(); blocks.push(tbl); }
	return blocks;
}

/** Plain text of the blocks, one line per paragraph (cells in reading order). */
export function legacyText(blocks: LegacyBlock[]): string[] {
	const out: string[] = [];
	const para = (p: LegacyPara) => out.push(p.runs.map((r) => (r.tab ? "\t" : r.br ? "\n" : r.text)).join(""));
	for (const b of blocks) {
		if (b.type === "p") para(b);
		else for (const row of b.rows) for (const cell of row) for (const p of cell) para(p);
	}
	return out;
}
