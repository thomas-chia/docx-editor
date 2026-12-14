/*
 * Tracked changes for programmatic edits (replace, replace all, insert symbol, insert image,
 * breaks...): other features change the DOM directly after `ed.record(type, true)`. While
 * tracking is on we take a text snapshot of every paragraph at that record, and at the next
 * `changed()` diff each paragraph that is still in the document: new content is wrapped as an
 * insertion, removed content is put back as a deletion.
 */
import type { DocxDocument } from "../../engine";
import { TrackOps, leaves, inDel, inMineIns, runOf } from "./dom";

export interface ParaSnap { text: string; mask: string; tpl: (HTMLElement | null)[]; atoms: Map<number, HTMLElement> }

const OBJ = "￼";

export function snapPara(doc: DocxDocument, p: HTMLElement): ParaSnap {
	let text = "", mask = "";
	const tpl: (HTMLElement | null)[] = [];
	const atoms = new Map<number, HTMLElement>();
	for (const l of leaves(doc, p)) {
		if (l.kind === "pend") continue;
		const m = inMineIns(l.n) ? "m" : inDel(l.n) ? "d" : ".";
		const s = l.kind === "text" ? (l.n as Text).data : (l.n as HTMLElement).tagName === "BR" ? "\n" : OBJ;
		const run = runOf(l.kind === "text" ? l.n.parentNode : l.n);
		if (s === OBJ) atoms.set(text.length, l.n as HTMLElement);
		text += s; mask += m.repeat(s.length);
		for (let i = 0; i < s.length; i++) tpl.push(run);
	}
	return { text, mask, tpl, atoms };
}

export function snapAll(doc: DocxDocument, body: HTMLElement): Map<HTMLElement, ParaSnap> {
	const out = new Map<HTMLElement, ParaSnap>();
	body.querySelectorAll<HTMLElement>("p").forEach((p) => {
		if (p.closest("[data-aid], .docx-header, .docx-footer")) return;
		out.set(p, snapPara(doc, p));
	});
	return out;
}

/** Words, runs of spaces, and single other characters (each CJK character on its own). */
function cjkSafeTokens(s: string): string[] {
	return s.match(/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]|[\p{Script=Latin}\p{Script=Cyrillic}\p{Script=Greek}\p{N}_]+|\s+|[\s\S]/gu) ?? [];
}

export interface Hunk { oldAt: number; oldLen: number; newAt: number; newLen: number }

/** Token level diff of two strings, as hunks in character offsets. */
export function diffText(a: string, b: string): Hunk[] {
	if (a === b) return [];
	const A = cjkSafeTokens(a), B = cjkSafeTokens(b);
	let pre = 0;
	while (pre < A.length && pre < B.length && A[pre] === B[pre]) pre++;
	let suf = 0;
	while (suf < A.length - pre && suf < B.length - pre && A[A.length - 1 - suf] === B[B.length - 1 - suf]) suf++;
	const a0 = A.slice(0, pre).join("").length, b0 = B.slice(0, pre).join("").length;
	const am = A.slice(pre, A.length - suf), bm = B.slice(pre, B.length - suf);
	const len = (t: string[]) => t.reduce((n, x) => n + x.length, 0);
	if (!am.length || !bm.length || am.length * bm.length > 2_000_000) return [{ oldAt: a0, oldLen: len(am), newAt: b0, newLen: len(bm) }];
	// longest common subsequence over the middle tokens
	const n = am.length, m = bm.length;
	const L: Uint32Array[] = [];
	for (let i = 0; i <= n; i++) L.push(new Uint32Array(m + 1));
	for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) L[i][j] = am[i] === bm[j] ? L[i + 1][j + 1] + 1 : Math.max(L[i + 1][j], L[i][j + 1]);
	const hunks: Hunk[] = [];
	let i = 0, j = 0, ao = a0, bo = b0;
	let cur: Hunk | null = null;
	const flush = () => { if (cur && (cur.oldLen || cur.newLen)) hunks.push(cur); cur = null; };
	while (i < n || j < m) {
		if (i < n && j < m && am[i] === bm[j]) { flush(); ao += am[i].length; bo += bm[j].length; i++; j++; continue; }
		if (!cur) cur = { oldAt: ao, oldLen: 0, newAt: bo, newLen: 0 };
		if (j < m && (i >= n || L[i][j + 1] >= L[i + 1][j])) { cur.newLen += bm[j].length; bo += bm[j].length; j++; }
		else { cur.oldLen += am[i].length; ao += am[i].length; i++; }
	}
	flush();
	return hunks.map((h) => refine(a, b, h));
}

/**
 * Hunks are found per token; a pure insertion or deletion inside a token (an image or symbol put
 * in the middle of a word) is narrowed to the characters actually added or removed, so the
 * rest of the word is not marked deleted and inserted again.
 */
function refine(a: string, b: string, h: Hunk): Hunk {
	const x = a.slice(h.oldAt, h.oldAt + h.oldLen), y = b.slice(h.newAt, h.newAt + h.newLen);
	let pre = 0;
	while (pre < x.length && pre < y.length && x[pre] === y[pre]) pre++;
	let suf = 0;
	while (suf < x.length - pre && suf < y.length - pre && x[x.length - 1 - suf] === y[y.length - 1 - suf]) suf++;
	if (x.length - pre - suf > 0 && y.length - pre - suf > 0) return h;
	return { oldAt: h.oldAt + pre, oldLen: x.length - pre - suf, newAt: h.newAt + pre, newLen: y.length - pre - suf };
}

/** Records the differences between the snapshot and the DOM as revisions. Returns the hunks applied. */
export function trackDiffs(ops: TrackOps, snaps: Map<HTMLElement, ParaSnap>): number {
	let n = 0;
	for (const [p, old] of snaps) {
		if (!p.isConnected) continue;
		const now = snapPara(ops.doc, p);
		if (now.text === old.text) continue;
		const hunks = diffText(old.text, now.text);
		for (const h of hunks.reverse()) {
			n++;
			// characters the hunk's two sides share at its edges are the same content; one already
			// marked deleted on both sides stays a deletion (wrapping it as inserted would undo the
			// deletion, putting it back as deleted would duplicate it)
			const ox = old.text.slice(h.oldAt, h.oldAt + h.oldLen), nx = now.text.slice(h.newAt, h.newAt + h.newLen);
			let pre = 0, suf = 0;
			while (pre < ox.length && pre < nx.length && ox[pre] === nx[pre]) pre++;
			while (suf < ox.length - pre && suf < nx.length - pre && ox[ox.length - 1 - suf] === nx[nx.length - 1 - suf]) suf++;
			const keptDel = (newK: number): boolean => {
				const i = newK - h.newAt;
				const oldK = i < pre ? h.oldAt + i : i >= nx.length - suf ? h.oldAt + ox.length - (nx.length - i) : -1;
				return oldK >= 0 && now.mask[newK] === "d" && old.mask[oldK] === "d";
			};
			const keptOld = (oldK: number): boolean => {
				const i = oldK - h.oldAt;
				const newK = i < pre ? h.newAt + i : i >= ox.length - suf ? h.newAt + nx.length - (ox.length - i) : -1;
				return newK >= 0 && now.mask[newK] === "d" && old.mask[oldK] === "d";
			};
			// new content is wrapped as inserted (our own insertions need nothing)
			for (let k = h.newAt; k < h.newAt + h.newLen; ) {
				if (now.mask[k] === "m" || keptDel(k)) { k++; continue; }
				let e = k;
				while (e < h.newAt + h.newLen && now.mask[e] !== "m" && !keptDel(e)) e++;
				ops.wrapInserted(p, k, e);
				k = e;
			}
			// what was removed, minus our own insertions; detached objects go back as they were;
			// each piece of text keeps the run (formatting, tracked formatting) it came from
			const parts: (string | HTMLElement)[] = [];
			const tpls: (HTMLElement | null)[] = [];
			let tpl: HTMLElement | null = null;
			for (let k = h.oldAt; k < h.oldAt + h.oldLen; k++) {
				if (old.mask[k] === "m" || keptOld(k)) continue;
				if (old.text[k] === OBJ) {
					const a = old.atoms.get(k);
					if (a && !a.isConnected && a.dataset.aid !== undefined) { parts.push(a); tpls.push(null); }
					continue;
				}
				if (typeof parts[parts.length - 1] === "string" && tpls[tpls.length - 1] === old.tpl[k]) parts[parts.length - 1] += old.text[k];
				else { parts.push(old.text[k]); tpls.push(old.tpl[k]); }
				tpl = tpl ?? old.tpl[k];
			}
			if (parts.length) ops.insertDeleted(p, h.newAt, parts, tpl, tpls);
		}
	}
	return n;
}
