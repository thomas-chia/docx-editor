/*
 * Password protected OOXML ([MS-OFFCRYPTO]): an OLE compound file holding EncryptionInfo and
 * EncryptedPackage (the zip, encrypted). Reads Agile encryption (Word 2010 and later, AES
 * with SHA-1/256/384/512) and Standard encryption (Word 2007, AES-128/192/256 ECB with
 * SHA-1). Writes Agile AES-256 / SHA-512, the Word 2010+ default.
 *
 * Everything happens in memory. Hashing and AES come from @noble/hashes and @noble/ciphers
 * (audited, pure JS, synchronous), because the password key derivation iterates the hash
 * 50 000 to 100 000 times, far too many round trips for WebCrypto's async digest.
 */
import { sha1 } from "@noble/hashes/legacy.js";
import { sha256, sha384, sha512 } from "@noble/hashes/sha2.js";
import { hmac } from "@noble/hashes/hmac.js";
import { cbc, ecb } from "@noble/ciphers/aes.js";
import { CfbEntry, cfbStream, isCfb, readCfb, writeCfb } from "./cfb";

import type { CHash } from "@noble/hashes/utils.js";
type Hash = CHash;
const HASHES: Record<string, Hash> = { SHA1: sha1 as Hash, "SHA-1": sha1 as Hash, SHA256: sha256 as Hash, SHA384: sha384 as Hash, SHA512: sha512 as Hash };

const BLK_VERIFIER_INPUT = [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79];
const BLK_VERIFIER_VALUE = [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e];
const BLK_KEY = [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6];
const BLK_HMAC_KEY = [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6];
const BLK_HMAC_VALUE = [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33];
const SEGMENT = 4096;

export class WrongPasswordError extends Error {
	constructor() { super("The password is incorrect."); this.name = "WrongPasswordError"; }
}

function concat(...parts: (Uint8Array | number[])[]): Uint8Array {
	const n = parts.reduce((s, p) => s + p.length, 0);
	const out = new Uint8Array(n);
	let o = 0;
	for (const p of parts) { out.set(p, o); o += p.length; }
	return out;
}
const u32le = (n: number) => [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff];
function utf16le(s: string): Uint8Array {
	const out = new Uint8Array(s.length * 2);
	for (let i = 0; i < s.length; i++) { const c = s.charCodeAt(i); out[i * 2] = c & 0xff; out[i * 2 + 1] = c >> 8; }
	return out;
}
function b64dec(s: string): Uint8Array {
	const bin = atob(s.replace(/\s+/g, ""));
	const out = new Uint8Array(bin.length);
	for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
	return out;
}
function b64enc(u: Uint8Array): string {
	let s = "";
	for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode(...u.subarray(i, i + 0x8000));
	return btoa(s);
}
function random(n: number): Uint8Array {
	const out = new Uint8Array(n);
	globalThis.crypto.getRandomValues(out);
	return out;
}
/** Truncates, or pads with 0x36, to n bytes ([MS-OFFCRYPTO] 2.3.4.12). */
function fit(b: Uint8Array, n: number, pad = 0x36): Uint8Array {
	if (b.length >= n) return b.slice(0, n);
	const out = new Uint8Array(n).fill(pad);
	out.set(b);
	return out;
}
function padTo(b: Uint8Array, block: number): Uint8Array {
	const n = Math.ceil(b.length / block) * block || block;
	if (n === b.length) return b;
	const out = new Uint8Array(n);
	out.set(b);
	return out;
}
function equal(a: Uint8Array, b: Uint8Array): boolean {
	if (a.length !== b.length) return false;
	let d = 0;
	for (let i = 0; i < a.length; i++) d |= a[i] ^ b[i];
	return d === 0;
}
const cbcDec = (key: Uint8Array, iv: Uint8Array, data: Uint8Array) => cbc(key, iv, { disablePadding: true }).decrypt(data);
const cbcEnc = (key: Uint8Array, iv: Uint8Array, data: Uint8Array) => cbc(key, iv, { disablePadding: true }).encrypt(data);

// ------------------------------------------------------------ container detection

export type EncryptionKind = "agile" | "standard";

/** True when the bytes are an OLE compound file holding an encrypted OOXML package. */
export function isEncryptedOoxml(data: Uint8Array): boolean {
	if (!isCfb(data)) return false;
	try {
		const entries = readCfb(data);
		return !!cfbStream(entries, "EncryptionInfo") && !!cfbStream(entries, "EncryptedPackage");
	} catch { return false; }
}

interface AgileParams {
	kind: "agile";
	keyData: { salt: Uint8Array; blockSize: number; keyBits: number; hash: Hash };
	integrity: { key: Uint8Array; value: Uint8Array } | null;
	pw: { salt: Uint8Array; spin: number; blockSize: number; keyBits: number; hash: Hash; verifierInput: Uint8Array; verifierValue: Uint8Array; keyValue: Uint8Array };
}
interface StandardParams { kind: "standard"; keyBits: number; salt: Uint8Array; verifier: Uint8Array; verifierHash: Uint8Array }

function attrs(xml: string, tag: string): Record<string, string> | null {
	const m = new RegExp(`<(?:\\w+:)?${tag}\\b([^>]*)>`).exec(xml);
	if (!m) return null;
	const out: Record<string, string> = {};
	for (const a of m[1].matchAll(/([\w:]+)\s*=\s*"([^"]*)"/g)) out[a[1]] = a[2];
	return out;
}

function parseInfo(info: Uint8Array): AgileParams | StandardParams {
	const dv = new DataView(info.buffer, info.byteOffset, info.byteLength);
	const major = dv.getUint16(0, true), minor = dv.getUint16(2, true);
	if (major === 4 && minor === 4) {
		const xml = new TextDecoder("utf-8").decode(info.subarray(8));
		const kd = attrs(xml, "keyData"), di = attrs(xml, "dataIntegrity");
		const ek = /<(?:\w+:)?encryptedKey\b/.test(xml) ? attrs(xml, "encryptedKey") : null;
		if (!kd || !ek) throw new Error("This document uses a certificate or an unknown key encryptor; only password protection is supported.");
		const hash = (name: string) => { const h = HASHES[name.toUpperCase()]; if (!h) throw new Error("Unsupported hash algorithm " + name); return h; };
		for (const a of [kd, ek]) if ((a.cipherAlgorithm ?? "AES") !== "AES" || (a.cipherChaining ?? "ChainingModeCBC") !== "ChainingModeCBC") throw new Error("Unsupported cipher " + a.cipherAlgorithm + " " + a.cipherChaining);
		return {
			kind: "agile",
			keyData: { salt: b64dec(kd.saltValue), blockSize: +kd.blockSize || 16, keyBits: +kd.keyBits, hash: hash(kd.hashAlgorithm) },
			integrity: di ? { key: b64dec(di.encryptedHmacKey), value: b64dec(di.encryptedHmacValue) } : null,
			pw: {
				salt: b64dec(ek.saltValue), spin: +ek.spinCount, blockSize: +ek.blockSize || 16, keyBits: +ek.keyBits, hash: hash(ek.hashAlgorithm),
				verifierInput: b64dec(ek.encryptedVerifierHashInput), verifierValue: b64dec(ek.encryptedVerifierHashValue), keyValue: b64dec(ek.encryptedKeyValue),
			},
		};
	}
	if ((major === 2 || major === 3 || major === 4) && minor === 2) {
		const headerSize = dv.getUint32(8, true);
		const h = 12;
		const algId = dv.getUint32(h + 8, true);
		const keyBits = dv.getUint32(h + 16, true);
		if (algId !== 0x660e && algId !== 0x660f && algId !== 0x6610 && algId !== 0) throw new Error("This document uses RC4 encryption, which is not supported.");
		const v = h + headerSize;
		const saltSize = dv.getUint32(v, true);
		const salt = info.slice(v + 4, v + 4 + saltSize);
		const verifier = info.slice(v + 4 + saltSize, v + 20 + saltSize);
		const vhSize = dv.getUint32(v + 20 + saltSize, true);
		const verifierHash = info.slice(v + 24 + saltSize, v + 24 + saltSize + (vhSize > 20 ? vhSize : 32));
		return { kind: "standard", keyBits: keyBits || 128, salt, verifier, verifierHash };
	}
	throw new Error(`Unsupported encryption version ${major}.${minor}.`);
}

// ------------------------------------------------------------ key derivation

/** H(salt + password), then `spin` rounds of H(iterator + H). The expensive step. */
export function spinHash(hash: Hash, salt: Uint8Array, password: string, spin: number): Uint8Array {
	let h = hash(concat(salt, utf16le(password)));
	const buf = new Uint8Array(4 + h.length);
	for (let i = 0; i < spin; i++) {
		buf[0] = i & 0xff; buf[1] = (i >>> 8) & 0xff; buf[2] = (i >>> 16) & 0xff; buf[3] = (i >>> 24) & 0xff;
		buf.set(h, 4);
		h = hash(buf);
	}
	return h;
}

function agileKey(hash: Hash, spun: Uint8Array, block: number[], keyBits: number): Uint8Array {
	return fit(hash(concat(spun, block)), keyBits / 8);
}

function standardKey(salt: Uint8Array, password: string, keyBits: number): Uint8Array {
	const h = spinHash(sha1 as Hash, salt, password, 50000);
	const hf = sha1(concat(h, u32le(0)));
	const x = (c: number) => { const b = new Uint8Array(64).fill(c); for (let i = 0; i < hf.length; i++) b[i] ^= hf[i]; return sha1(b); };
	return concat(x(0x36), x(0x5c)).slice(0, keyBits / 8);
}

// ------------------------------------------------------------ decrypt

/**
 * What a later save needs to re-encrypt with the same password: the password key
 * encryptor salt and its spun hash (password equivalent, kept in memory only), plus the
 * other streams of the original container (DataSpaces), carried over unchanged.
 */
export interface EncryptionSession {
	sourceKind: EncryptionKind;
	pwSalt: Uint8Array | null;
	spun: Uint8Array | null;
	password: string | null; // only kept for Standard sources, until the first save derives an Agile key
	entries: CfbEntry[];
}

export function decryptOoxml(data: Uint8Array, password: string): { pkg: Uint8Array; session: EncryptionSession; integrityOk: boolean | null } {
	const entries = readCfb(data);
	const infoBytes = cfbStream(entries, "EncryptionInfo");
	const encPkg = cfbStream(entries, "EncryptedPackage");
	if (!infoBytes || !encPkg) throw new Error("Not an encrypted Office document.");
	const info = parseInfo(infoBytes);
	const size = new DataView(encPkg.buffer, encPkg.byteOffset, 8).getUint32(0, true) + new DataView(encPkg.buffer, encPkg.byteOffset, 8).getUint32(4, true) * 0x100000000;
	const body = encPkg.subarray(8);
	if (info.kind === "standard") {
		const key = standardKey(info.salt, password, info.keyBits);
		const dec = ecb(key, { disablePadding: true });
		const verifier = dec.decrypt(info.verifier);
		const vh = ecb(key, { disablePadding: true }).decrypt(info.verifierHash.subarray(0, Math.floor(info.verifierHash.length / 16) * 16));
		if (!equal(sha1(verifier), vh.subarray(0, 20))) throw new WrongPasswordError();
		const n = Math.floor(body.length / 16) * 16;
		const pkg = ecb(key, { disablePadding: true }).decrypt(body.subarray(0, n)).subarray(0, size);
		return { pkg, session: { sourceKind: "standard", pwSalt: null, spun: null, password, entries }, integrityOk: null };
	}
	const pw = info.pw;
	const spun = spinHash(pw.hash, pw.salt, password, pw.spin);
	const iv = fit(pw.salt, pw.blockSize);
	const vin = cbcDec(agileKey(pw.hash, spun, BLK_VERIFIER_INPUT, pw.keyBits), iv, pw.verifierInput);
	const vval = cbcDec(agileKey(pw.hash, spun, BLK_VERIFIER_VALUE, pw.keyBits), iv, pw.verifierValue);
	const want = pw.hash(vin.subarray(0, pw.salt.length));
	if (!equal(want, vval.subarray(0, want.length))) throw new WrongPasswordError();
	const secret = cbcDec(agileKey(pw.hash, spun, BLK_KEY, pw.keyBits), iv, pw.keyValue).subarray(0, info.keyData.keyBits / 8);
	const kd = info.keyData;
	const out = new Uint8Array(Math.ceil(body.length / 16) * 16);
	let o = 0;
	for (let i = 0, off = 0; off < body.length; i++, off += SEGMENT) {
		const seg = body.subarray(off, Math.min(body.length, off + SEGMENT));
		const segIv = fit(kd.hash(concat(kd.salt, u32le(i))), kd.blockSize);
		const plain = cbcDec(secret, segIv, seg.subarray(0, Math.floor(seg.length / 16) * 16));
		out.set(plain, o); o += plain.length;
	}
	let integrityOk: boolean | null = null;
	if (info.integrity) {
		try {
			const hk = cbcDec(secret, fit(kd.hash(concat(kd.salt, BLK_HMAC_KEY)), kd.blockSize), info.integrity.key).subarray(0, kd.hash.outputLen);
			const hv = cbcDec(secret, fit(kd.hash(concat(kd.salt, BLK_HMAC_VALUE)), kd.blockSize), info.integrity.value).subarray(0, kd.hash.outputLen);
			integrityOk = equal(hmac(kd.hash, hk, encPkg), hv);
		} catch { integrityOk = false; }
	}
	// keep the spun hash when the parameters match what we write, so saves need no key derivation
	const reuse = pw.hash === sha512 && pw.keyBits === 256 && pw.blockSize === 16 && pw.spin === 100000 && pw.salt.length === 16;
	return { pkg: out.subarray(0, size), session: { sourceKind: "agile", pwSalt: reuse ? pw.salt : null, spun: reuse ? spun : null, password: reuse ? null : password, entries }, integrityOk };
}

// ------------------------------------------------------------ encrypt (Agile AES-256 / SHA-512)

const DATASPACES: [string, string][] = [
	// The \u0006DataSpaces storage Word writes, used when the source container lacks it.
	["\u0006DataSpaces/Version", "PAAAAE0AaQBjAHIAbwBzAG8AZgB0AC4AQwBvAG4AdABhAGkAbgBlAHIALgBEAGEAdABhAFMAcABhAGMAZQBzAAEAAAABAAAAAQAAAA=="],
	["\u0006DataSpaces/DataSpaceMap", "CAAAAAEAAABoAAAAAQAAAAAAAAAgAAAARQBuAGMAcgB5AHAAdABlAGQAUABhAGMAawBhAGcAZQAyAAAAUwB0AHIAbwBuAGcARQBuAGMAcgB5AHAAdABpAG8AbgBEAGEAdABhAFMAcABhAGMAZQAAAA=="],
	["\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace", "CAAAAAEAAAAyAAAAUwB0AHIAbwBuAGcARQBuAGMAcgB5AHAAdABpAG8AbgBUAHIAYQBuAHMAZgBvAHIAbQAAAA=="],
	["\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary", "WAAAAAEAAABMAAAAewBGAEYAOQBBADMARgAwADMALQA1ADYARQBGAC0ANAA2ADEAMwAtAEIARABEADUALQA1AEEANAAxAEMAMQBEADAANwAyADQANgB9AE4AAABNAGkAYwByAG8AcwBvAGYAdAAuAEMAbwBuAHQAYQBpAG4AZQByAC4ARQBuAGMAcgB5AHAAdABpAG8AbgBUAHIAYQBuAHMAZgBvAHIAbQAAAAEAAAABAAAAAQAAAAAAAAAAAAAAAAAAAAQAAAA="],
];

/** Encrypts an OOXML zip into a compound file, with the password the session was opened with. */
export function encryptOoxml(pkg: Uint8Array, session: EncryptionSession): Uint8Array {
	if (!session.spun || !session.pwSalt) {
		// first save of a Standard (or non default Agile) source: derive an Agile key once
		session.pwSalt = random(16);
		session.spun = spinHash(sha512 as Hash, session.pwSalt, session.password ?? "", 100000);
		session.password = null;
	}
	const pwSalt = session.pwSalt, spun = session.spun;
	const secret = random(32), kdSalt = random(16);
	// package
	const enc = new Uint8Array(8 + Math.ceil(pkg.length / 16) * 16);
	new DataView(enc.buffer).setUint32(0, pkg.length % 0x100000000, true);
	new DataView(enc.buffer).setUint32(4, Math.floor(pkg.length / 0x100000000), true);
	for (let i = 0, off = 0; off < pkg.length; i++, off += SEGMENT) {
		const seg = padTo(pkg.subarray(off, Math.min(pkg.length, off + SEGMENT)), 16);
		enc.set(cbcEnc(secret, fit(sha512(concat(kdSalt, u32le(i))), 16), seg), 8 + off);
	}
	// data integrity
	const hmacKey = random(64);
	const hmacValue = hmac(sha512, hmacKey, enc);
	const encHmacKey = cbcEnc(secret, fit(sha512(concat(kdSalt, BLK_HMAC_KEY)), 16), hmacKey);
	const encHmacValue = cbcEnc(secret, fit(sha512(concat(kdSalt, BLK_HMAC_VALUE)), 16), hmacValue);
	// password key encryptor
	const verifier = random(16);
	const encVin = cbcEnc(agileKey(sha512 as Hash, spun, BLK_VERIFIER_INPUT, 256), pwSalt, verifier);
	const encVval = cbcEnc(agileKey(sha512 as Hash, spun, BLK_VERIFIER_VALUE, 256), pwSalt, sha512(verifier));
	const encKey = cbcEnc(agileKey(sha512 as Hash, spun, BLK_KEY, 256), pwSalt, secret);
	const common = `saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512"`;
	const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">`
		+ `<keyData ${common} saltValue="${b64enc(kdSalt)}"/>`
		+ `<dataIntegrity encryptedHmacKey="${b64enc(encHmacKey)}" encryptedHmacValue="${b64enc(encHmacValue)}"/>`
		+ `<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password"><p:encryptedKey spinCount="100000" ${common} saltValue="${b64enc(pwSalt)}" encryptedVerifierHashInput="${b64enc(encVin)}" encryptedVerifierHashValue="${b64enc(encVval)}" encryptedKeyValue="${b64enc(encKey)}"/></keyEncryptor></keyEncryptors></encryption>`;
	const info = concat([4, 0, 4, 0, 0x40, 0, 0, 0], new TextEncoder().encode(xml));
	// container: keep every other stream and storage of the original (DataSpaces and the like)
	const keep = session.entries.filter((e) => e.type !== "root" && !/^(EncryptionInfo|EncryptedPackage)$/i.test(e.path));
	const rootEntry = session.entries.find((e) => e.type === "root");
	const list = keep.map((e) => ({ path: e.path, content: e.content, clsid: e.clsid, state: e.state, created: e.created, modified: e.modified, storage: e.type === "storage" }));
	if (!keep.some((e) => e.path.startsWith("\u0006DataSpaces/"))) for (const [p, b] of DATASPACES) list.push({ path: p, content: b64dec(b), storage: false } as typeof list[number]);
	list.push({ path: "EncryptionInfo", content: info, storage: false } as typeof list[number]);
	list.push({ path: "EncryptedPackage", content: enc, storage: false } as typeof list[number]);
	return writeCfb(list, { clsid: rootEntry?.clsid });
}
