/*
 * Minimal Compound File Binary ([MS-CFB]) reader and writer, pure TypeScript with no Node
 * APIs, so it runs in the Obsidian renderer. Used for password protected OOXML (the
 * EncryptionInfo / EncryptedPackage container) and for legacy Word 97 to 2003 .doc files.
 */

export const CFB_SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
const FREESECT = 0xffffffff, ENDOFCHAIN = 0xfffffffe, FATSECT = 0xfffffffd, DIFSECT = 0xfffffffc, NOSTREAM = 0xffffffff;

export interface CfbEntry {
	/** Path from the root storage, "/" separated, without the root name, e.g. "\u0006DataSpaces/Version". */
	path: string;
	name: string;
	type: "storage" | "stream" | "root";
	content: Uint8Array; // empty for storages
	clsid: Uint8Array; // 16 bytes
	state: number;
	created: Uint8Array; // 8 bytes FILETIME
	modified: Uint8Array;
}

export function isCfb(data: Uint8Array): boolean {
	return data.length >= 512 && CFB_SIGNATURE.every((b, i) => data[i] === b);
}

/** Parses a compound file. Returns entries in directory order (root first). */
export function readCfb(data: Uint8Array): CfbEntry[] {
	if (!isCfb(data)) throw new Error("Not a compound file");
	const dv = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const u32 = (o: number) => dv.getUint32(o, true);
	const shift = dv.getUint16(0x1e, true);
	const ssz = 1 << shift;
	const miniShift = dv.getUint16(0x20, true);
	const msz = 1 << miniShift;
	const nFat = u32(0x2c), firstDir = u32(0x30), cutoff = u32(0x38), firstMini = u32(0x3c), nMini = u32(0x40);
	let difat = u32(0x44), nDifat = u32(0x48);
	const sectorOff = (s: number) => (s + 1) * ssz;
	// FAT sector list from the header DIFAT and DIFAT chain
	const fatSecs: number[] = [];
	for (let i = 0; i < 109 && fatSecs.length < nFat; i++) fatSecs.push(u32(0x4c + i * 4));
	const per = ssz / 4;
	for (let guard = 0; difat !== ENDOFCHAIN && difat !== FREESECT && nDifat-- > 0 && guard < 1e6; guard++) {
		const o = sectorOff(difat);
		for (let i = 0; i < per - 1 && fatSecs.length < nFat; i++) fatSecs.push(u32(o + i * 4));
		difat = u32(o + (per - 1) * 4);
	}
	const fat = new Uint32Array(fatSecs.length * per);
	fatSecs.forEach((s, k) => { const o = sectorOff(s); for (let i = 0; i < per; i++) fat[k * per + i] = o + i * 4 + 4 <= data.length ? u32(o + i * 4) : FREESECT; });
	const chain = (start: number, table: Uint32Array): number[] => {
		const out: number[] = [];
		const seen = new Set<number>();
		for (let s = start; s !== ENDOFCHAIN && s < table.length; s = table[s]) {
			if (seen.has(s)) throw new Error("Corrupt compound file (FAT loop)");
			seen.add(s); out.push(s);
		}
		return out;
	};
	const readBig = (start: number, size: number | null): Uint8Array => {
		const secs = chain(start, fat);
		const out = new Uint8Array(secs.length * ssz);
		secs.forEach((s, i) => out.set(data.subarray(sectorOff(s), Math.min(data.length, sectorOff(s) + ssz)), i * ssz));
		return size === null ? out : out.subarray(0, size);
	};
	const dir = readBig(firstDir, null);
	const ddv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
	interface Raw { name: string; type: number; left: number; right: number; child: number; start: number; size: number; off: number }
	const raws: Raw[] = [];
	for (let off = 0; off + 128 <= dir.length; off += 128) {
		const nl = ddv.getUint16(off + 64, true);
		let name = "";
		for (let i = 0; i + 2 < nl && i < 64; i += 2) name += String.fromCharCode(ddv.getUint16(off + i, true));
		const lo = ddv.getUint32(off + 120, true), hi = ddv.getUint32(off + 124, true);
		raws.push({ name, type: dir[off + 66], left: ddv.getUint32(off + 68, true), right: ddv.getUint32(off + 72, true), child: ddv.getUint32(off + 76, true), start: ddv.getUint32(off + 116, true), size: shift === 9 ? lo : lo + hi * 0x100000000, off });
	}
	if (!raws.length || raws[0].type !== 5) throw new Error("Compound file has no root entry");
	const miniStream = readBig(raws[0].start, raws[0].size);
	const miniFat = new Uint32Array(nMini ? chain(firstMini, fat).length * per : 0);
	if (nMini) { const mf = readBig(firstMini, null); const mdv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength); for (let i = 0; i < miniFat.length; i++) miniFat[i] = mdv.getUint32(i * 4, true); }
	const readMini = (start: number, size: number): Uint8Array => {
		const secs = chain(start, miniFat);
		const out = new Uint8Array(secs.length * msz);
		secs.forEach((s, i) => out.set(miniStream.subarray(s * msz, s * msz + msz), i * msz));
		return out.subarray(0, size);
	};
	const out: CfbEntry[] = [];
	const visit = (id: number, prefix: string, depth: number) => {
		if (id === NOSTREAM || id >= raws.length || depth > 64) return;
		const r = raws[id];
		visit(r.left, prefix, depth + 1);
		const path = prefix + r.name;
		const entry = mkEntry(r, path);
		out.push(entry);
		if (r.type === 1) visit(r.child, path + "/", depth + 1);
		visit(r.right, prefix, depth + 1);
	};
	const mkEntry = (r: Raw, path: string): CfbEntry => {
		let content: Uint8Array = new Uint8Array(0);
		if (r.type === 2) content = r.size < cutoff ? readMini(r.start, r.size) : readBig(r.start, r.size);
		return {
			path, name: r.name, type: r.type === 5 ? "root" : r.type === 1 ? "storage" : "stream", content,
			clsid: dir.slice(r.off + 80, r.off + 96), state: ddv.getUint32(r.off + 96, true),
			created: dir.slice(r.off + 100, r.off + 108), modified: dir.slice(r.off + 108, r.off + 116),
		};
	};
	out.push(mkEntry(raws[0], ""));
	visit(raws[0].child, "", 0);
	return out;
}

export function cfbStream(entries: CfbEntry[], path: string): Uint8Array | null {
	const e = entries.find((x) => x.type === "stream" && x.path.toLowerCase() === path.toLowerCase());
	return e ? e.content : null;
}

/** Directory sibling order required by [MS-CFB]: shorter names first, then case insensitive compare. */
function cmpName(a: string, b: string): number {
	if (a.length !== b.length) return a.length - b.length;
	const A = a.toUpperCase(), B = b.toUpperCase();
	return A < B ? -1 : A > B ? 1 : 0;
}

export interface CfbWriteEntry { path: string; content?: Uint8Array; clsid?: Uint8Array; state?: number; created?: Uint8Array; modified?: Uint8Array; storage?: boolean }

/**
 * Writes a version 3 compound file (512 byte sectors). `entries` lists streams (and
 * optionally storages, to carry their CLSID); missing parent storages are created.
 * `root` may carry the root entry CLSID.
 */
export function writeCfb(entries: CfbWriteEntry[], root?: { clsid?: Uint8Array }): Uint8Array {
	interface Node { name: string; type: 1 | 2 | 5; content: Uint8Array; clsid?: Uint8Array; state?: number; created?: Uint8Array; modified?: Uint8Array; kids: Node[]; id: number; left: number; right: number; child: number; start: number; size: number }
	const mk = (name: string, type: 1 | 2 | 5): Node => ({ name, type, content: new Uint8Array(0), kids: [], id: 0, left: NOSTREAM, right: NOSTREAM, child: NOSTREAM, start: ENDOFCHAIN, size: 0 });
	const rootNode = mk("Root Entry", 5);
	rootNode.clsid = root?.clsid;
	const storages = new Map<string, Node>([["", rootNode]]);
	const ensure = (path: string): Node => {
		const got = storages.get(path);
		if (got) return got;
		const i = path.lastIndexOf("/");
		const parent = ensure(i < 0 ? "" : path.slice(0, i));
		const n = mk(path.slice(i + 1), 1);
		parent.kids.push(n);
		storages.set(path, n);
		return n;
	};
	for (const e of entries) {
		if (e.storage) { const s = ensure(e.path); s.clsid = e.clsid; s.state = e.state; s.created = e.created; s.modified = e.modified; continue; }
		const i = e.path.lastIndexOf("/");
		const parent = ensure(i < 0 ? "" : e.path.slice(0, i));
		const n = mk(e.path.slice(i + 1), 2);
		n.content = e.content ?? new Uint8Array(0);
		n.clsid = e.clsid; n.state = e.state; n.created = e.created; n.modified = e.modified;
		parent.kids.push(n);
	}
	// number the directory entries (root 0, then depth first) and build balanced sibling trees
	const all: Node[] = [];
	const number = (n: Node) => { n.id = all.length; all.push(n); n.kids.sort((a, b) => cmpName(a.name, b.name)); for (const k of n.kids) number(k); };
	number(rootNode);
	const tree = (kids: Node[]): number => {
		if (!kids.length) return NOSTREAM;
		const m = kids.length >> 1;
		const n = kids[m];
		n.left = tree(kids.slice(0, m));
		n.right = tree(kids.slice(m + 1));
		return n.id;
	};
	for (const n of all) if (n.type !== 2) n.child = tree(n.kids);
	// mini stream for small streams
	const SS = 512, MS = 64, CUTOFF = 4096;
	const small = all.filter((n) => n.type === 2 && n.content.length < CUTOFF && n.content.length > 0);
	const big = all.filter((n) => n.type === 2 && n.content.length >= CUTOFF);
	let miniUnits = 0;
	const miniFatList: number[] = [];
	for (const n of small) {
		const units = Math.ceil(n.content.length / MS);
		n.start = miniUnits; n.size = n.content.length;
		for (let i = 0; i < units; i++) miniFatList.push(i === units - 1 ? ENDOFCHAIN : miniUnits + i + 1);
		miniUnits += units;
	}
	for (const n of all) if (n.type === 2 && n.content.length === 0) { n.start = ENDOFCHAIN; n.size = 0; }
	const miniStreamBytes = miniUnits * MS;
	const ceil = (n: number) => Math.ceil(n / SS);
	const miniFatSecs = ceil(miniFatList.length * 4);
	const dirSecs = ceil(all.length * 128);
	const miniStreamSecs = ceil(miniStreamBytes);
	const bigSecs = big.reduce((s, n) => s + ceil(n.content.length), 0);
	const payload = miniFatSecs + dirSecs + miniStreamSecs + bigSecs;
	let fatSecs = 1, difatSecs = 0;
	for (;;) {
		difatSecs = fatSecs > 109 ? Math.ceil((fatSecs - 109) / 127) : 0;
		if (fatSecs * 128 >= payload + fatSecs + difatSecs) break;
		fatSecs++;
	}
	const total = fatSecs + difatSecs + payload;
	const fat = new Uint32Array(fatSecs * 128).fill(FREESECT);
	let next = 0;
	const fatIds: number[] = [];
	for (let i = 0; i < fatSecs; i++) { fat[next] = FATSECT; fatIds.push(next++); }
	const difatIds: number[] = [];
	for (let i = 0; i < difatSecs; i++) { fat[next] = DIFSECT; difatIds.push(next++); }
	const alloc = (count: number): number => {
		if (!count) return ENDOFCHAIN;
		const start = next;
		for (let i = 0; i < count; i++) fat[next + i] = i === count - 1 ? ENDOFCHAIN : next + i + 1;
		next += count;
		return start;
	};
	const miniFatStart = alloc(miniFatSecs);
	const dirStart = alloc(dirSecs);
	const miniStreamStart = alloc(miniStreamSecs);
	for (const n of big) { n.start = alloc(ceil(n.content.length)); n.size = n.content.length; }
	rootNode.start = miniStreamBytes ? miniStreamStart : ENDOFCHAIN;
	rootNode.size = miniStreamBytes;
	if (next !== total) throw new Error("CFB layout error");
	const out = new Uint8Array((total + 1) * SS);
	const dv = new DataView(out.buffer);
	const off = (s: number) => (s + 1) * SS;
	// header
	out.set(CFB_SIGNATURE, 0);
	dv.setUint16(0x18, 0x3e, true); dv.setUint16(0x1a, 3, true); dv.setUint16(0x1c, 0xfffe, true);
	dv.setUint16(0x1e, 9, true); dv.setUint16(0x20, 6, true);
	dv.setUint32(0x2c, fatSecs, true); dv.setUint32(0x30, dirStart, true); dv.setUint32(0x38, CUTOFF, true);
	dv.setUint32(0x3c, miniFatSecs ? miniFatStart : ENDOFCHAIN, true); dv.setUint32(0x40, miniFatSecs, true);
	dv.setUint32(0x44, difatSecs ? difatIds[0] : ENDOFCHAIN, true); dv.setUint32(0x48, difatSecs, true);
	for (let i = 0; i < 109; i++) dv.setUint32(0x4c + i * 4, i < fatIds.length ? fatIds[i] : FREESECT, true);
	// DIFAT sectors
	for (let d = 0; d < difatSecs; d++) {
		const o = off(difatIds[d]);
		for (let i = 0; i < 127; i++) { const k = 109 + d * 127 + i; dv.setUint32(o + i * 4, k < fatIds.length ? fatIds[k] : FREESECT, true); }
		dv.setUint32(o + 127 * 4, d + 1 < difatSecs ? difatIds[d + 1] : ENDOFCHAIN, true);
	}
	// FAT
	for (let i = 0; i < fatSecs; i++) for (let j = 0; j < 128; j++) dv.setUint32(off(fatIds[i]) + j * 4, fat[i * 128 + j], true);
	// mini FAT
	if (miniFatSecs) {
		const o = off(miniFatStart);
		for (let i = 0; i < miniFatSecs * 128; i++) dv.setUint32(o + i * 4, i < miniFatList.length ? miniFatList[i] : FREESECT, true);
	}
	// directory
	const dOff = off(dirStart);
	for (let i = 0; i < dirSecs * 4; i++) {
		const o = dOff + i * 128;
		const n = all[i];
		if (!n) { dv.setUint32(o + 68, NOSTREAM, true); dv.setUint32(o + 72, NOSTREAM, true); dv.setUint32(o + 76, NOSTREAM, true); continue; }
		const name = n.name.slice(0, 31);
		for (let k = 0; k < name.length; k++) dv.setUint16(o + k * 2, name.charCodeAt(k), true);
		dv.setUint16(o + 64, (name.length + 1) * 2, true);
		out[o + 66] = n.type; out[o + 67] = 1; // black
		dv.setUint32(o + 68, n.left, true); dv.setUint32(o + 72, n.right, true); dv.setUint32(o + 76, n.child, true);
		if (n.clsid && n.type !== 2) out.set(n.clsid.subarray(0, 16), o + 80);
		dv.setUint32(o + 96, n.state ?? 0, true);
		if (n.created && n.type !== 5) out.set(n.created.subarray(0, 8), o + 100);
		if (n.modified) out.set(n.modified.subarray(0, 8), o + 108);
		dv.setUint32(o + 116, n.type === 1 ? 0 : n.start, true);
		dv.setUint32(o + 120, n.type === 1 ? 0 : n.size, true);
	}
	// mini stream
	if (miniStreamBytes) { const o = off(miniStreamStart); for (const n of small) out.set(n.content, o + n.start * MS); }
	for (const n of big) {
		// big streams are allocated contiguously
		out.set(n.content, off(n.start));
	}
	return out;
}
