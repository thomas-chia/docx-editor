/*
 * Compare view: renders a DiffResult inline or side by side, with counts, a filter for
 * changed paragraphs only, and next / previous change navigation. Plain DOM, no Obsidian.
 */
import { DiffResult, Row, Seg } from "./diff";

export interface CompareOptions {
	leftLabel: string;
	rightLabel: string;
	mode?: "inline" | "side";
	onlyChanges?: boolean;
	/** lines of unchanged context kept around changes when onlyChanges is on */
	context?: number;
}

export interface CompareView {
	root: HTMLElement;
	setMode(m: "inline" | "side"): void;
	setOnlyChanges(on: boolean): void;
	next(dir: 1 | -1): void;
}

const plural = (n: number, one: string, many = one + "s") => `${n} ${n === 1 ? one : many}`;

export function summary(r: DiffResult): string {
	const s = r.stats;
	if (!s.insertedParas && !s.deletedParas && !s.changedParas) return "No differences in the text.";
	const parts: string[] = [];
	parts.push(`${plural(s.insertedWords, "word")} added, ${plural(s.deletedWords, "word")} removed`);
	const p: string[] = [];
	if (s.changedParas) p.push(`${s.changedParas} changed`);
	if (s.insertedParas) p.push(`${s.insertedParas} added`);
	if (s.deletedParas) p.push(`${s.deletedParas} removed`);
	parts.push(`paragraphs: ${p.join(", ")}`);
	return parts.join("; ");
}

export function renderCompare(container: HTMLElement, result: DiffResult, opts: CompareOptions): CompareView {
	const d = container.ownerDocument;
	const el = <K extends keyof HTMLElementTagNameMap>(tag: K, cls?: string, text?: string) => {
		const e = d.createElement(tag);
		if (cls) e.className = cls;
		if (text !== undefined) e.textContent = text;
		return e;
	};
	let mode = opts.mode ?? "inline";
	let only = opts.onlyChanges ?? true;
	const ctx = opts.context ?? 1;
	let cursor = -1;

	const root = el("div", "docx-cmp");
	const head = el("div", "docx-cmp-head");
	const labels = el("div", "docx-cmp-labels");
	const l1 = el("span", "docx-cmp-label is-old"); l1.append(el("span", "docx-cmp-swatch"), d.createTextNode(opts.leftLabel));
	const l2 = el("span", "docx-cmp-label is-new"); l2.append(el("span", "docx-cmp-swatch"), d.createTextNode(opts.rightLabel));
	labels.append(l1, l2);
	const stats = el("div", "docx-cmp-stats", summary(result));
	const s = result.stats;
	stats.dataset.ins = String(s.insertedWords);
	stats.dataset.del = String(s.deletedWords);
	const controls = el("div", "docx-cmp-controls");
	const btn = (text: string, act: string, fn: () => void) => { const b = el("button", "docx-cmp-btn", text); b.dataset.act = act; b.addEventListener("click", (e) => { e.preventDefault(); fn(); }); controls.appendChild(b); return b; };
	const bInline = btn("Inline", "inline", () => setMode("inline"));
	const bSide = btn("Side by side", "side", () => setMode("side"));
	const onlyLabel = el("label", "docx-cmp-only");
	const onlyBox = el("input"); onlyBox.type = "checkbox"; onlyBox.checked = only; onlyBox.dataset.act = "only";
	onlyBox.addEventListener("change", () => setOnlyChanges(onlyBox.checked));
	onlyLabel.append(onlyBox, d.createTextNode(" Only changes"));
	controls.appendChild(onlyLabel);
	btn("Previous", "prev", () => next(-1));
	btn("Next", "next", () => next(1));
	head.append(labels, stats, controls);
	const note = el("div", "docx-cmp-note", "Compares the text only. Formatting changes are not shown.");
	const body = el("div", "docx-cmp-body");
	root.append(head, note, body);
	container.appendChild(root);

	const segs = (parent: HTMLElement, list: Seg[], side: "both" | "left" | "right") => {
		for (const sg of list) {
			if (sg.t === "=") parent.appendChild(d.createTextNode(sg.s));
			else if (sg.t === "-" && side !== "right") parent.appendChild(el("del", "docx-cmp-del", sg.s));
			else if (sg.t === "+" && side !== "left") parent.appendChild(el("ins", "docx-cmp-ins", sg.s));
		}
	};
	const rowEl = (r: Row, i: number): HTMLElement => {
		const row = el("div", "docx-cmp-row is-" + r.kind);
		row.dataset.i = String(i);
		if (mode === "inline") {
			const c = el("div", "docx-cmp-cell");
			if (r.kind === "change") segs(c, r.segs, "both");
			else if (r.kind === "insert") c.appendChild(el("ins", "docx-cmp-ins", r.text));
			else if (r.kind === "delete") c.appendChild(el("del", "docx-cmp-del", r.text));
			else c.textContent = r.text;
			row.appendChild(c);
		} else {
			const L = el("div", "docx-cmp-cell is-left"), R = el("div", "docx-cmp-cell is-right");
			if (r.kind === "change") { segs(L, r.segs, "left"); segs(R, r.segs, "right"); }
			else if (r.kind === "insert") { L.classList.add("is-empty"); R.appendChild(el("ins", "docx-cmp-ins", r.text)); }
			else if (r.kind === "delete") { L.appendChild(el("del", "docx-cmp-del", r.text)); R.classList.add("is-empty"); }
			else { L.textContent = r.text; R.textContent = r.text; }
			row.append(L, R);
		}
		return row;
	};

	const draw = () => {
		body.textContent = "";
		body.className = "docx-cmp-body is-" + mode;
		bInline.classList.toggle("is-active", mode === "inline");
		bSide.classList.toggle("is-active", mode === "side");
		const rows = result.rows;
		const keep = rows.map(() => !only);
		if (only) {
			rows.forEach((r, i) => {
				if (r.kind === "same") return;
				for (let k = Math.max(0, i - ctx); k <= Math.min(rows.length - 1, i + ctx); k++) keep[k] = true;
			});
		}
		let skipped: number[] = [];
		const flushSkip = () => {
			if (!skipped.length) return;
			const idx = skipped;
			const sk = el("div", "docx-cmp-skip", `${plural(idx.length, "unchanged paragraph")}`);
			sk.title = "Show";
			sk.addEventListener("click", () => {
				const frag = d.createDocumentFragment();
				for (const i of idx) frag.appendChild(rowEl(rows[i], i));
				sk.replaceWith(frag);
			});
			body.appendChild(sk);
			skipped = [];
		};
		rows.forEach((r, i) => {
			if (!keep[i]) { skipped.push(i); return; }
			flushSkip();
			body.appendChild(rowEl(r, i));
		});
		flushSkip();
		if (!rows.some((r) => r.kind !== "same")) body.appendChild(el("div", "docx-cmp-empty", "No differences in the text."));
		cursor = -1;
	};
	const setMode = (m: "inline" | "side") => { mode = m; draw(); };
	const setOnlyChanges = (on: boolean) => { only = on; onlyBox.checked = on; draw(); };
	const next = (dir: 1 | -1) => {
		const changed = Array.from(body.querySelectorAll<HTMLElement>(".docx-cmp-row:not(.is-same)"));
		if (!changed.length) return;
		cursor = cursor < 0 ? (dir > 0 ? 0 : changed.length - 1) : (cursor + dir + changed.length) % changed.length;
		changed.forEach((c, i) => c.classList.toggle("is-current", i === cursor));
		changed[cursor].scrollIntoView?.({ block: "center" });
	};
	draw();
	return { root, setMode, setOnlyChanges, next };
}
