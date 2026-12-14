/*
 * Tracked changes: shared configuration, revision metadata and per document state.
 *
 * DOM representation (the body HTML is the edit state, so undo, redo and save follow it):
 *   span[data-tc=ins|del|moveFrom|moveTo][data-cid]  revision wrapper around run spans (w:ins, w:del, ...)
 *                                     data-tcm="1" marks a wrapper made in this editing session
 *   p[data-tpm=<json>]                paragraph mark revision (w:pPr/w:rPr/w:ins|w:del); "" = none
 *   p[data-tpc=<json>]                paragraph property change (w:pPrChange); "" = none, "reject" = restore old
 *   span[data-rid][data-tfc=<json>]   run property change (w:rPrChange); "" = none
 * The json carries {k: kind, a: author, d: date, m: 1 when made this session, o: overrides before the change}.
 */
import type { DocxDocument } from "../../engine";

export const trackConfig = {
	/** Author written into new revisions. The Obsidian plugin sets it from its settings. */
	author: "Thomas Chia",
};

export interface RevInfo { k: string; a: string; d: string; m?: 1; o?: Record<string, string>; i?: string }

export const WRAP_KINDS = ["ins", "del", "moveFrom", "moveTo"];
export const INS_KINDS = new Set(["ins", "moveTo"]);
export const DEL_KINDS = new Set(["del", "moveFrom"]);
/** Elements that are revisions and carry a w:id in the revision id space. */
export const REV_NAMES = ["ins", "del", "moveFrom", "moveTo", "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "trPrChange", "tcPrChange", "tblGridChange", "numberingChange", "cellIns", "cellDel", "cellMerge"];
/** Our own override keys (dataset names). */
export const KEY_MARK = "tpm", KEY_PCHANGE = "tpc", KEY_RCHANGE = "tfc";

export function nowIso(): string {
	return new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
}

export function revJson(info: RevInfo): string {
	const o: Record<string, unknown> = { k: info.k, a: info.a, d: info.d };
	if (info.m) o.m = 1;
	if (info.o) o.o = info.o;
	if (info.i) o.i = info.i;
	return JSON.stringify(o);
}

export function parseRev(v: string | undefined | null): RevInfo | null {
	if (!v || v[0] !== "{") return null;
	try {
		const o = JSON.parse(v);
		return o && typeof o.k === "string" ? (o as RevInfo) : null;
	} catch { return null; }
}

export function mine(k: string, o?: Record<string, string>): RevInfo {
	const r: RevInfo = { k, a: trackConfig.author || "Author", d: nowIso(), m: 1 };
	if (o) r.o = o;
	return r;
}

const VERB: Record<string, string> = {
	ins: "Inserted", del: "Deleted", moveFrom: "Moved away", moveTo: "Moved here",
	rPrChange: "Formatted", pPrChange: "Paragraph formatted",
};

export function tooltip(kind: string, author: string | null, date: string | null): string {
	let when = "";
	if (date) {
		const t = new Date(date);
		if (!isNaN(t.getTime())) when = t.toLocaleString(undefined, { day: "numeric", month: "short", year: "numeric", hour: "2-digit", minute: "2-digit" });
	}
	return `${VERB[kind] ?? "Changed"} by ${author || "unknown author"}${when ? ", " + when : ""}`;
}

export interface TrackState {
	/** Tracking on in the editor. */
	on: boolean;
	/** Value of w:trackRevisions in the file as last loaded or saved. */
	fileOn: boolean;
	/** Package path of the settings part, if the document has one. */
	settingsPath: string | null;
	/** Highest revision or annotation id seen so far. */
	maxId: number;
	/** Revision elements that came from the file (their ids are never renumbered). */
	originals: WeakSet<Element>;
	/** Stable ids for override generated revisions, keyed by their json. */
	idCache: Map<string, string>;
	/** Ids found in other parts (comments, notes, headers), kept out of the revision id space. */
	foreignIds: Set<string>;
	/**
	 * Paragraph property changes from the file, by id. Saving rewrites a paragraph's pPr in place,
	 * so the original change and the current properties are kept here to make accept, reject and
	 * undo of them correct across saves.
	 */
	pStash: Map<string, { change: Element; current: Element | null; state: "new" | "old" }>;
}

export function trackState(doc: DocxDocument): TrackState {
	let s = doc.ext.track as TrackState | undefined;
	if (!s) {
		s = { on: false, fileOn: false, settingsPath: null, maxId: 0, originals: new WeakSet(), idCache: new Map(), foreignIds: new Set(), pStash: new Map() };
		doc.ext.track = s;
	}
	return s;
}

export function nextId(doc: DocxDocument): string {
	const s = trackState(doc);
	s.maxId += 1;
	return String(s.maxId);
}
