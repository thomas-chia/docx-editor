/*
 * Word style ribbon for the editor toolbar: a tab strip (Home, Insert, Layout, Review, View)
 * over one row of controls. Toolbar groups declare where they belong when they are created,
 * `ed.group(cls, { tab: "insert", order: 30 })`; groups without a placement go to Home after
 * the others. Two slots sit outside the tabs and are always visible: "quick" (reading /
 * editing, save, undo, redo) and "status" (page count, saved state).
 *
 *   wide:     [quick] Home Insert Layout Review View ................ [status]
 *             [groups of the active tab, one row, scrolls sideways when the pane is narrow]
 *   compact:  [Home ▾][quick][groups of the active tab][status]   one scrolling row
 *             (narrow panes and phones)
 *
 * In reading mode only the View tab is offered and its row also shows every control of the
 * other tabs that works without editing (find, comments, backups, print...), View first.
 * The active tab is remembered in localStorage.
 */
import type { DocxEditor } from "./editor";

export type RibbonTab = "home" | "insert" | "layout" | "review" | "view";
export type RibbonSlot = RibbonTab | "quick" | "status";
export interface GroupPlacement {
	/** Tab (or always visible slot) the group belongs to. Default: "home". */
	tab?: RibbonSlot;
	/** Position inside the tab, low first. Default: 1000 (after the declared groups). */
	order?: number;
}

export const RIBBON_TABS: { id: RibbonTab; label: string }[] = [
	{ id: "home", label: "Home" },
	{ id: "insert", label: "Insert" },
	{ id: "layout", label: "Layout" },
	{ id: "review", label: "Review" },
	{ id: "view", label: "View" },
];
const STORE_KEY = "docx-editor-ribbon-tab";
/** Below this toolbar width the tab strip collapses into a tab picker on the single row. */
const COMPACT_BELOW = 560;

function stored(): RibbonTab | null {
	try {
		const v = globalThis.localStorage?.getItem(STORE_KEY);
		return RIBBON_TABS.some((t) => t.id === v) ? (v as RibbonTab) : null;
	} catch { return null; }
}

export class Ribbon {
	quick: HTMLElement;
	tabsEl: HTMLElement;
	tabBtn: Partial<Record<RibbonTab, HTMLButtonElement>> = {};
	picker: HTMLSelectElement;
	status: HTMLElement;
	body: HTMLElement;
	panels = {} as Record<RibbonTab, HTMLElement>;
	active: RibbonTab;
	ro: ResizeObserver | null = null;
	mo: MutationObserver | null = null;
	/** Arrows over the row's ends when it is wider than the pane (wide layout). */
	arrows: { left: HTMLButtonElement; right: HTMLButtonElement };

	constructor(public ed: DocxEditor) {
		const tb = ed.toolbar;
		const d = tb.ownerDocument;
		tb.classList.add("docx-ribbon");
		this.active = stored() ?? "home";
		const div = (cls: string, role?: string) => { const e = d.createElement("div"); e.className = cls; if (role) e.setAttribute("role", role); return e; };

		this.picker = d.createElement("select");
		this.picker.className = "docx-ribbon-picker dropdown";
		this.picker.title = "Toolbar tab";
		this.picker.setAttribute("aria-label", "Toolbar tab");
		for (const t of RIBBON_TABS) {
			const o = d.createElement("option");
			o.value = t.id; o.textContent = t.label;
			this.picker.appendChild(o);
		}
		this.picker.addEventListener("change", () => this.setTab(this.picker.value as RibbonTab));

		this.quick = div("docx-ribbon-quick");
		this.tabsEl = div("docx-ribbon-tabs", "tablist");
		this.tabsEl.setAttribute("aria-label", "Toolbar tabs");
		for (const t of RIBBON_TABS) {
			const b = d.createElement("button");
			b.type = "button";
			b.className = "docx-ribbon-tab";
			b.dataset.tab = t.id;
			b.textContent = t.label;
			b.setAttribute("role", "tab");
			b.addEventListener("mousedown", (e) => e.preventDefault()); // keep the text selection, as Word does
			b.addEventListener("click", (e) => { e.preventDefault(); this.setTab(t.id); });
			this.tabBtn[t.id] = b;
			this.tabsEl.appendChild(b);
		}
		this.tabsEl.addEventListener("keydown", (e) => {
			if (e.key !== "ArrowLeft" && e.key !== "ArrowRight") return;
			const shown = RIBBON_TABS.map((t) => t.id).filter((id) => this.tabBtn[id]!.offsetParent);
			const i = shown.indexOf(this.active);
			if (i < 0 || !shown.length) return;
			e.preventDefault();
			const next = shown[(i + (e.key === "ArrowRight" ? 1 : shown.length - 1)) % shown.length];
			this.setTab(next);
			this.tabBtn[next]!.focus();
		});
		this.status = div("docx-ribbon-status");
		this.body = div("docx-ribbon-body");
		for (const t of RIBBON_TABS) {
			const p = div("docx-ribbon-panel", "tabpanel");
			p.dataset.tab = t.id;
			p.setAttribute("aria-label", t.label);
			this.panels[t.id] = p;
			this.body.appendChild(p);
		}
		const arrow = (dir: "left" | "right") => {
			const b = d.createElement("button");
			b.type = "button";
			b.className = "docx-ribbon-scroll";
			b.dataset.dir = dir;
			b.tabIndex = -1;
			b.setAttribute("aria-hidden", "true");
			ed.hooks.setIcon(b, dir === "left" ? "chevron-left" : "chevron-right");
			b.addEventListener("mousedown", (e) => e.preventDefault());
			b.addEventListener("click", (e) => { e.preventDefault(); this.body.scrollBy({ left: (dir === "left" ? -0.6 : 0.6) * this.body.clientWidth, behavior: "smooth" }); });
			return b;
		};
		this.arrows = { left: arrow("left"), right: arrow("right") };
		tb.append(this.picker, this.quick, this.tabsEl, this.status, this.body, this.arrows.left, this.arrows.right);
		this.setTab(this.active, false);

		// a mouse wheel scrolls the row sideways; arrows show that more controls are off screen
		const wheel = (e: WheelEvent) => {
			const sc = tb.classList.contains("is-compact") ? tb : this.body;
			if (sc.scrollWidth <= sc.clientWidth + 1 || Math.abs(e.deltaX) >= Math.abs(e.deltaY)) return;
			e.preventDefault();
			sc.scrollLeft += e.deltaY;
		};
		tb.addEventListener("wheel", wheel, { passive: false });
		this.body.addEventListener("scroll", () => this.syncArrows(), { passive: true });
		if (typeof ResizeObserver !== "undefined") {
			this.ro = new ResizeObserver(() => this.measure());
			this.ro.observe(tb);
		}
		// editing / reading mode changes which controls show
		if (typeof MutationObserver !== "undefined") {
			this.mo = new MutationObserver(() => this.syncArrows());
			this.mo.observe(ed.root, { attributes: true, attributeFilter: ["class"] });
		}
	}

	syncArrows(): void {
		const b = this.body, { left, right } = this.arrows;
		const wide = !this.ed.toolbar.classList.contains("is-compact") && b.scrollWidth > b.clientWidth + 1;
		left.hidden = !wide || b.scrollLeft <= 1;
		right.hidden = !wide || b.scrollLeft + b.clientWidth >= b.scrollWidth - 1;
		if (wide) for (const a of [left, right]) { a.style.top = b.offsetTop + 1 + "px"; a.style.height = b.offsetHeight - 1 + "px"; }
	}

	/** Puts a toolbar group into its tab, keeping the tab's groups sorted by order. */
	add(g: HTMLElement, place: GroupPlacement = {}): void {
		const slot = place.tab ?? "home";
		const order = place.order ?? 1000;
		g.dataset.tab = slot;
		g.dataset.order = String(order);
		if (slot !== "quick" && slot !== "status") this.queueSync();
		const host = slot === "quick" ? this.quick : slot === "status" ? this.status : this.panels[slot] ?? this.panels.home;
		const after = Array.from(host.children).find((c) => c.classList.contains("docx-group") && Number((c as HTMLElement).dataset.order ?? 1000) > order);
		const statusText = slot === "status" && this.ed.statusEl?.parentElement === host ? this.ed.statusEl : null;
		host.insertBefore(g, after ?? statusText);
	}

	setTab(id: RibbonTab, remember = true): void {
		if (!this.panels[id]) id = "home";
		this.active = id;
		this.ed.toolbar.dataset.tab = id;
		for (const t of RIBBON_TABS) {
			const on = t.id === id;
			this.panels[t.id].classList.toggle("is-active", on);
			const b = this.tabBtn[t.id]!;
			b.classList.toggle("is-active", on);
			b.setAttribute("aria-selected", String(on));
			b.tabIndex = on ? 0 : -1;
		}
		this.picker.value = id;
		this.body.scrollLeft = 0;
		if (this.ed.toolbar.classList.contains("is-compact")) this.ed.toolbar.scrollLeft = 0;
		this.syncArrows();
		if (remember) try { globalThis.localStorage?.setItem(STORE_KEY, id); } catch { /* storage unavailable */ }
	}

	/** Shows the tab holding `el` (a toolbar control); true when the tab changed. */
	reveal(el: Element): boolean {
		const p = el.closest<HTMLElement>(".docx-ribbon-panel");
		const id = p?.dataset.tab as RibbonTab | undefined;
		if (!id || id === this.active || !this.ed.editing) return false;
		this.setTab(id);
		return true;
	}

	measure(): void {
		const tb = this.ed.toolbar;
		const w = tb.clientWidth;
		if (!w) return;
		tb.classList.toggle("is-compact", w < COMPACT_BELOW);
		this.syncArrows();
	}

	syncQueued = false;
	/** Groups arrive one by one while features attach: re-check the arrows once afterwards. */
	queueSync(): void {
		if (this.syncQueued) return;
		this.syncQueued = true;
		const run = () => { this.syncQueued = false; this.syncArrows(); };
		if (typeof requestAnimationFrame !== "undefined") requestAnimationFrame(run); else setTimeout(run, 0);
	}

	destroy(): void { this.ro?.disconnect(); this.ro = null; this.mo?.disconnect(); this.mo = null; }
}
