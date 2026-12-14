/*
 * Paragraph and word level diff for comparing two versions of a document.
 * Paragraphs are aligned by LCS; replaced paragraphs that are still similar are paired and
 * diffed word by word. Chinese, Japanese and Korean characters count as one word each.
 */

export type Op = { op: "="; a: number; b: number } | { op: "-"; a: number } | { op: "+"; b: number };
export interface Seg { t: "=" | "-" | "+"; s: string }
export type Row =
	| { kind: "same"; text: string }
	| { kind: "insert"; text: string }
	| { kind: "delete"; text: string }
	| { kind: "change"; left: string; right: string; segs: Seg[] };
export interface DiffStats { insertedWords: number; deletedWords: number; insertedParas: number; deletedParas: number; changedParas: number; sameParas: number }
export interface DiffResult { rows: Row[]; stats: DiffStats }

const TOKEN = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]|[\p{L}\p{N}\p{M}_]+(?:['’.\-][\p{L}\p{N}\p{M}_]+)*|\s+|[^\s]/gu;
const WORDLIKE = /[\p{L}\p{N}]/u;

export function tokenize(s: string): string[] {
	return s.match(TOKEN) ?? [];
}
export const isWord = (t: string) => WORDLIKE.test(t);
export const countWords = (s: string) => tokenize(s).filter(isWord).length;

/** Longest common subsequence edit script. Falls back to delete-all/insert-all when too large. */
export function lcs<T>(a: T[], b: T[], eq: (x: T, y: T) => boolean = (x, y) => x === y, maxCells = 25_000_000): Op[] {
	let pre = 0;
	while (pre < a.length && pre < b.length && eq(a[pre], b[pre])) pre++;
	let suf = 0;
	while (suf < a.length - pre && suf < b.length - pre && eq(a[a.length - 1 - suf], b[b.length - 1 - suf])) suf++;
	const n = a.length - pre - suf, m = b.length - pre - suf;
	const ops: Op[] = [];
	for (let i = 0; i < pre; i++) ops.push({ op: "=", a: i, b: i });
	if (n && m && (n + 1) * (m + 1) <= maxCells) {
		// dp[i][j] = LCS of a[pre+i..] and b[pre+j..]
		const W = m + 1;
		const dp = new Uint32Array((n + 1) * W);
		for (let i = n - 1; i >= 0; i--) {
			for (let j = m - 1; j >= 0; j--) {
				dp[i * W + j] = eq(a[pre + i], b[pre + j]) ? dp[(i + 1) * W + j + 1] + 1 : Math.max(dp[(i + 1) * W + j], dp[i * W + j + 1]);
			}
		}
		let i = 0, j = 0;
		while (i < n && j < m) {
			if (eq(a[pre + i], b[pre + j])) { ops.push({ op: "=", a: pre + i, b: pre + j }); i++; j++; }
			else if (dp[(i + 1) * W + j] >= dp[i * W + j + 1]) { ops.push({ op: "-", a: pre + i }); i++; }
			else { ops.push({ op: "+", b: pre + j }); j++; }
		}
		for (; i < n; i++) ops.push({ op: "-", a: pre + i });
		for (; j < m; j++) ops.push({ op: "+", b: pre + j });
	} else {
		for (let i = 0; i < n; i++) ops.push({ op: "-", a: pre + i });
		for (let j = 0; j < m; j++) ops.push({ op: "+", b: pre + j });
	}
	for (let k = 0; k < suf; k++) ops.push({ op: "=", a: a.length - suf + k, b: b.length - suf + k });
	return ops;
}

/** Word level diff of two paragraphs, as merged segments. */
export function diffWords(a: string, b: string): Seg[] {
	const ta = tokenize(a), tb = tokenize(b);
	const ops = lcs(ta, tb, undefined, 4_000_000);
	const raw: Seg[] = ops.map((o) => (o.op === "=" ? { t: "=", s: ta[o.a] } : o.op === "-" ? { t: "-", s: ta[o.a] } : { t: "+", s: tb[o.b] }));
	// a lone space kept between two changes reads better as part of the change
	for (let i = 1; i < raw.length - 1; i++) {
		if (raw[i].t === "=" && /^\s+$/.test(raw[i].s) && raw[i - 1].t !== "=" && raw[i + 1].t !== "=") {
			const s = raw[i].s;
			raw.splice(i, 1, { t: "-", s }, { t: "+", s });
			i++;
		}
	}
	// merge runs: within a stretch of changes, all deletions first, then insertions
	const out: Seg[] = [];
	let del = "", ins = "";
	const flush = () => { if (del) out.push({ t: "-", s: del }); if (ins) out.push({ t: "+", s: ins }); del = ins = ""; };
	for (const s of raw) {
		if (s.t === "-") del += s.s;
		else if (s.t === "+") ins += s.s;
		else { flush(); const last = out[out.length - 1]; if (last && last.t === "=") last.s += s.s; else out.push({ t: "=", s: s.s }); }
	}
	flush();
	return out;
}

/** Similarity of two paragraphs in [0, 1], from the share of common words. */
export function similarity(a: string, b: string): number {
	const ta = tokenize(a).filter(isWord), tb = tokenize(b).filter(isWord);
	if (!ta.length && !tb.length) return 1;
	if (!ta.length || !tb.length) return 0;
	const common = lcs(ta, tb, undefined, 1_000_000).filter((o) => o.op === "=").length;
	return (2 * common) / (ta.length + tb.length);
}

const SIMILAR = 0.5;

export function diffParagraphs(a: string[], b: string[]): DiffResult {
	const ops = lcs(a, b);
	const rows: Row[] = [];
	const stats: DiffStats = { insertedWords: 0, deletedWords: 0, insertedParas: 0, deletedParas: 0, changedParas: 0, sameParas: 0 };
	let k = 0;
	while (k < ops.length) {
		const o = ops[k];
		if (o.op === "=") { rows.push({ kind: "same", text: a[o.a] }); stats.sameParas++; k++; continue; }
		// a block of changes
		const dels: number[] = [], ins: number[] = [];
		while (k < ops.length && ops[k].op !== "=") {
			const x = ops[k];
			if (x.op === "-") dels.push(x.a); else if (x.op === "+") ins.push(x.b);
			k++;
		}
		// pair deleted with inserted paragraphs that are still similar, keeping order
		const pairOf = new Map<number, number>();
		let from = 0;
		const exhaustive = dels.length * ins.length <= 400;
		for (let di = 0; di < dels.length; di++) {
			let best = -1, bestSim = SIMILAR;
			const end = exhaustive ? ins.length : Math.min(ins.length, from + 3);
			for (let ii = from; ii < end; ii++) {
				const sim = similarity(a[dels[di]], b[ins[ii]]);
				if (sim >= bestSim) { best = ii; bestSim = sim; if (sim === 1) break; }
			}
			if (best >= 0) { pairOf.set(di, best); from = best + 1; }
		}
		let ii = 0;
		for (let di = 0; di < dels.length; di++) {
			const p = pairOf.get(di);
			if (p === undefined) { pushDelete(rows, stats, a[dels[di]]); continue; }
			for (; ii < p; ii++) pushInsert(rows, stats, b[ins[ii]]);
			const segs = diffWords(a[dels[di]], b[ins[p]]);
			for (const s of segs) {
				if (s.t === "+") stats.insertedWords += countWords(s.s);
				else if (s.t === "-") stats.deletedWords += countWords(s.s);
			}
			rows.push({ kind: "change", left: a[dels[di]], right: b[ins[p]], segs });
			stats.changedParas++;
			ii = p + 1;
		}
		for (; ii < ins.length; ii++) pushInsert(rows, stats, b[ins[ii]]);
	}
	return { rows, stats };
}

function pushInsert(rows: Row[], st: DiffStats, text: string) { rows.push({ kind: "insert", text }); st.insertedParas++; st.insertedWords += countWords(text); }
function pushDelete(rows: Row[], st: DiffStats, text: string) { rows.push({ kind: "delete", text }); st.deletedParas++; st.deletedWords += countWords(text); }

export function hasChanges(r: DiffResult): boolean {
	return r.stats.insertedParas + r.stats.deletedParas + r.stats.changedParas > 0;
}
