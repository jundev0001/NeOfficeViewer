import type {
	DocumentOutlineItem,
	DocumentSearchMatch,
	EmbedSubpathTarget,
	FormatRenderSession,
	SanitizationReport,
	ViewerThemeMode,
	WordLayoutMode,
} from "../../contracts/types";
import type { EmbeddedOoxmlFontFace } from "../../core/ooxml";
import {
	buildSnippet,
	clamp,
	highlightContainerMatches,
	makeBtn,
	makeEl,
	revokeBlobUrls,
	scrollIntoViewSafe,
	setAttrs,
	unwrapMarks,
} from "../../utils/dom";
import type { WordHeadingMeta } from "./docx-preprocessor";

const SCROLL_LOCK_MS = 350;
const normalizeHeadingText = (text: string): string => text.replace(/\s+/g, " ").trim().toLowerCase();

export interface WordSessionInit {
	rootEl: HTMLElement;
	stageEl: HTMLElement;
	contentEl: HTMLElement;
	outline: DocumentOutlineItem[];
	headings?: WordHeadingMeta[];
	markdown: string;
	sanitizationReport: SanitizationReport;
	layoutMode: WordLayoutMode;
	themeMode: ViewerThemeMode;
	blobUrls: string[];
	embeddedFontFaces?: readonly EmbeddedOoxmlFontFace[];
	onRelease?: () => void;
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
}

export class WordRenderSession implements FormatRenderSession {
	readonly family = "word" as const;
	readonly sanitizationReport: SanitizationReport;
	private readonly rootEl: HTMLElement;
	private readonly stageEl: HTMLElement;
	private readonly contentEl: HTMLElement;
	private readonly outline: DocumentOutlineItem[];
	private readonly markdown: string;
	private readonly blobUrls: string[];
	private readonly headingElements = new Map<string, HTMLElement>();
	private readonly tocButtons = new Map<string, HTMLButtonElement>();
	private readonly tocPanelEl: HTMLElement | null;
	private readonly tocToggleBtnEl: HTMLButtonElement | null;
	private readonly registeredFonts: FontFace[] = [];
	private onRelease: (() => void) | null;
	private scrollTargetEl: HTMLElement | null = null;
	private scrollListener: (() => void) | null = null;
	private scrollLockUntil = 0;
	private activeHeadingId: string | null = null;
	private tocOpen = false;
	private searchHighlights: HTMLElement[] = [];
	private destroyed = false;

	constructor(init: WordSessionInit) {
		this.rootEl = init.rootEl;
		this.stageEl = init.stageEl;
		this.contentEl = init.contentEl;
		this.outline = init.outline;
		this.markdown = init.markdown;
		this.sanitizationReport = init.sanitizationReport;
		this.blobUrls = init.blobUrls;
		this.onRelease = init.onRelease ?? null;

		this.registerEmbeddedFonts(init.embeddedFontFaces);
		this.bindHeadingElements(init.headings ?? []);
		const { panel, toggle } = this.buildCollapsibleToc();
		this.tocPanelEl = panel;
		this.tocToggleBtnEl = toggle;
		this.setLayoutMode(init.layoutMode);
		this.setThemeMode(init.themeMode);
		this.attachScrollTracking();
		init.onOutlineChange?.(this.getOutline());
	}

	private registerEmbeddedFonts(faces: readonly EmbeddedOoxmlFontFace[] | undefined): void {
		if (!faces || faces.length === 0) return;
		const fontSet = this.rootEl.ownerDocument?.fonts;
		if (typeof FontFace === "undefined" || !fontSet) return;
		for (const face of faces) {
			try {
				const ff = new FontFace(face.family, face.data, {
					weight: face.weight,
					style: face.style,
				});
				fontSet.add(ff);
				this.registeredFonts.push(ff);
				void ff.load().catch(() => {
					try {
						fontSet.delete(ff);
					} catch {
						// Ignore font cleanup errors.
					}
				});
			} catch {
				// Ignore invalid/unsupported FontFace registrations.
			}
		}
	}

	private bindHeadingElements(headings: WordHeadingMeta[]): void {
		for (const el of Array.from(this.contentEl.querySelectorAll<HTMLElement>("[data-heading-id]"))) {
			const id = el.getAttribute("data-heading-id");
			if (id) this.headingElements.set(id, el);
		}
		if (headings.length === 0) return;
		const candidates = Array.from(this.contentEl.querySelectorAll<HTMLElement>("h1, h2, h3, h4, h5, h6, p"));
		let searchStart = 0;
		for (const heading of headings) {
			if (this.headingElements.has(heading.id)) continue;
			const expected = normalizeHeadingText(heading.title);
			if (!expected) continue;
			for (let i = searchStart; i < candidates.length; i += 1) {
				const candidate = candidates[i];
				if (!candidate) continue;
				const text = normalizeHeadingText(candidate.textContent ?? "");
				if (text === expected || text.includes(expected)) {
					setAttrs(candidate, { "data-heading-id": heading.id, "data-heading-level": String(heading.level) });
					candidate.classList.add("ne-word-heading-anchor");
					this.headingElements.set(heading.id, candidate);
					searchStart = i + 1;
					break;
				}
			}
		}
	}

	private buildCollapsibleToc(): { panel: HTMLElement | null; toggle: HTMLButtonElement | null } {
		if (this.outline.length === 0) return { panel: null, toggle: null };
		const doc = this.rootEl.ownerDocument;
		const bar = makeEl(doc, "div", "ne-word-inline-toc-bar");
		const panel = makeEl(doc, "nav", "ne-word-toc-panel ne-word-toc-collapsed", undefined, { "aria-label": "Document outline" });
		const toggle = makeBtn(doc, "ne-word-toc-toggle", `Contents (${this.outline.length})`, () => {
			this.tocOpen = !this.tocOpen;
			toggle.setAttribute("aria-expanded", String(this.tocOpen));
			panel.classList.toggle("ne-word-toc-collapsed", !this.tocOpen);
		}, { "aria-expanded": "false" });
		const list = makeEl(doc, "ul", "ne-word-toc-list");
		for (const item of this.outline) {
			const li = makeEl(doc, "li", "ne-word-toc-li");
			const btn = makeBtn(doc, "ne-word-toc-item", item.title, () => this.navigateTo(item.target ?? { kind: "heading", heading: item.id }), { "data-toc-id": item.id });
			btn.style.setProperty("--ne-toc-depth", String(Math.max(0, item.level - 1)));
			this.tocButtons.set(item.id, btn);
			li.appendChild(btn);
			list.appendChild(li);
		}
		panel.appendChild(list);
		bar.append(toggle, panel);
		this.rootEl.insertBefore(bar, this.rootEl.firstChild);
		if (this.outline[0]) this.setActiveHeading(this.outline[0].id);
		return { panel, toggle };
	}

	private attachScrollTracking(): void {
		if (this.outline.length === 0) return;
		const scroller = this.rootEl.closest<HTMLElement>(".ne-office-viewport") ?? this.rootEl;
		this.scrollTargetEl = scroller;
		this.scrollListener = () => {
			if (this.destroyed || Date.now() < this.scrollLockUntil) return;
			const top = scroller.getBoundingClientRect().top;
			let candidateId: string | null = null;
			for (const item of this.outline) {
				const el = this.headingElements.get(item.id);
				if (!el) continue;
				if (el.getBoundingClientRect().top - top <= 48) candidateId = item.id;
				else break;
			}
			if (candidateId && candidateId !== this.activeHeadingId) this.setActiveHeading(candidateId);
		};
		scroller.addEventListener("scroll", this.scrollListener, { passive: true });
	}

	private setActiveHeading(id: string): void {
		this.activeHeadingId = id;
		for (const [btnId, btn] of this.tocButtons) {
			const active = btnId === id;
			btn.classList.toggle("is-active", active);
			setAttrs(btn, { "aria-current": active ? "true" : null });
		}
	}

	getActiveHeadingId(): string | null { return this.activeHeadingId; }
	isScrollLocked(): boolean { return Date.now() < this.scrollLockUntil; }
	getOutline(): DocumentOutlineItem[] { return this.outline.map((item) => ({ ...item })); }

	private getPageElements(): HTMLElement[] {
		const pages = Array.from(this.contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx"));
		if (pages.length > 0) return pages;
		const legacy = this.contentEl.querySelector<HTMLElement>("article.ne-legacy-doc");
		return legacy ? [legacy] : [this.contentEl];
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		if (this.destroyed) return false;
		if (target.kind === "heading") {
			const needle = target.heading.trim().toLowerCase();
			let matchedId: string | null = this.headingElements.has(target.heading) ? target.heading : null;
			let matchedEl: HTMLElement | null = matchedId ? (this.headingElements.get(matchedId) ?? null) : null;
			if (!matchedEl) {
				const found = this.outline.find((item) => {
					const tLower = item.title.trim().toLowerCase();
					return item.id.toLowerCase() === needle || tLower === needle || tLower.includes(needle);
				});
				if (found) { matchedId = found.id; matchedEl = this.headingElements.get(found.id) ?? null; }
			}
			if (!matchedEl) return false;
			this.scrollLockUntil = Date.now() + SCROLL_LOCK_MS;
			if (matchedId) this.setActiveHeading(matchedId);
			scrollIntoViewSafe(matchedEl);
			return true;
		}
		if (target.kind === "page") {
			const pageEl = this.getPageElements()[target.page - 1];
			if (!pageEl) return false;
			this.scrollLockUntil = Date.now() + SCROLL_LOCK_MS;
			scrollIntoViewSafe(pageEl);
			return true;
		}
		return false;
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.destroyed) return [];
		const matches: DocumentSearchMatch[] = [];
		this.searchHighlights = highlightContainerMatches(this.contentEl, trimmed, "ne-word-search-hit", "style, script, svg, .ne-math-widget", (mark, raw, pos) => {
			const idx = matches.length;
			matches.push({ id: `word-match-${idx}`, index: idx, locationLabel: `Match ${idx + 1}`, subpath: "#page=1", snippet: buildSnippet(raw, pos, trimmed.length, 32), element: mark });
		});
		return matches;
	}

	highlightMatch(matchIndex: number): void {
		this.searchHighlights.forEach((el, i) => {
			const active = i === matchIndex;
			el.classList.toggle("is-active", active);
			if (active) { this.scrollLockUntil = Date.now() + SCROLL_LOCK_MS; scrollIntoViewSafe(el); }
		});
	}
	clearSearch(): void { unwrapMarks(this.searchHighlights); this.searchHighlights = []; }
	setZoom(scale: number): void { this.stageEl.style.setProperty("--ne-word-zoom", String(clamp(Number(scale.toFixed(2)), 0.5, 3))); }
	private readonly savedSectionInlineStyles = new Map<HTMLElement, { width: string; minHeight: string; padding: string }>();

	setLayoutMode(mode: WordLayoutMode): void {
		this.rootEl.classList.toggle("ne-word-layout-page", mode === "page");
		this.rootEl.classList.toggle("ne-word-layout-continuous", mode === "continuous");
		this.rootEl.setAttribute("data-word-layout", mode);
		const sections = this.contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx");
		for (const sec of Array.from(sections)) {
			if (!this.savedSectionInlineStyles.has(sec)) {
				this.savedSectionInlineStyles.set(sec, {
					width: sec.style.width,
					minHeight: sec.style.minHeight,
					padding: sec.style.padding,
				});
			}
			const saved = this.savedSectionInlineStyles.get(sec);
			if (mode === "continuous") {
				sec.style.removeProperty("width");
				sec.style.removeProperty("min-height");
				sec.style.removeProperty("padding");
			} else if (saved) {
				if (saved.width) sec.style.setProperty("width", saved.width);
				else sec.style.removeProperty("width");
				if (saved.minHeight) sec.style.setProperty("min-height", saved.minHeight);
				else sec.style.removeProperty("min-height");
				if (saved.padding) sec.style.setProperty("padding", saved.padding);
				else sec.style.removeProperty("padding");
			}
		}
	}
	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
		this.rootEl.setAttribute("data-theme-mode", mode);
	}
	toMarkdown(): string { return this.markdown; }
	destroy(): void {
		if (this.destroyed) return;
		this.destroyed = true;
		try {
			this.clearSearch();
			if (this.scrollTargetEl && this.scrollListener) this.scrollTargetEl.removeEventListener("scroll", this.scrollListener);
			this.scrollListener = this.scrollTargetEl = null;
			const fontSet = this.rootEl.ownerDocument?.fonts;
			if (this.registeredFonts.length > 0 && fontSet) {
				for (const ff of this.registeredFonts) {
					try {
						fontSet.delete(ff);
					} catch {
						// Ignore font cleanup errors.
					}
				}
			}
			this.registeredFonts.length = 0;
			revokeBlobUrls(this.blobUrls);
			this.blobUrls.length = 0;
			this.tocPanelEl?.remove();
			this.tocToggleBtnEl?.remove();
			this.rootEl.remove();
		} finally {
			const release = this.onRelease;
			this.onRelease = null;
			release?.();
		}
	}
}
