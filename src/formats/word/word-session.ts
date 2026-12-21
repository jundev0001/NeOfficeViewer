import type {
	DocumentOutlineItem,
	DocumentSearchMatch,
	EmbedSubpathTarget,
	FormatRenderSession,
	SanitizationReport,
	ViewerThemeMode,
	WordLayoutMode,
} from "../../contracts/types";
import type { WordHeadingMeta } from "./docx-preprocessor";

const SCROLL_LOCK_DURATION_MS = 350;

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
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
}

function normalizeHeadingText(text: string): string {
	return text.replace(/\s+/g, " ").trim().toLowerCase();
}

function scrollElementIntoViewSafe(el: HTMLElement): void {
	if (typeof el.scrollIntoView === "function") {
		try {
			el.scrollIntoView({ behavior: "auto", block: "start" });
		} catch {
			el.scrollIntoView();
		}
	}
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

	private scrollTargetEl: HTMLElement | null = null;
	private scrollListener: (() => void) | null = null;
	private scrollLockUntil = 0;
	private activeHeadingId: string | null = null;
	private tocOpen = false;

	private searchHighlights: HTMLElement[] = [];
	private searchMatches: DocumentSearchMatch[] = [];
	private destroyed = false;

	constructor(init: WordSessionInit) {
		this.rootEl = init.rootEl;
		this.stageEl = init.stageEl;
		this.contentEl = init.contentEl;
		this.outline = init.outline;
		this.markdown = init.markdown;
		this.sanitizationReport = init.sanitizationReport;
		this.blobUrls = init.blobUrls;

		this.bindHeadingElements(init.headings ?? []);
		const { panel, toggle } = this.buildCollapsibleToc();
		this.tocPanelEl = panel;
		this.tocToggleBtnEl = toggle;

		this.setLayoutMode(init.layoutMode);
		this.setThemeMode(init.themeMode);
		this.attachScrollTracking();

		init.onOutlineChange?.(this.getOutline());
	}

	private bindHeadingElements(headings: WordHeadingMeta[]): void {
		// Legacy .doc already sets data-heading-id on h1..h6
		const preAnnotated = this.contentEl.querySelectorAll<HTMLElement>("[data-heading-id]");
		for (let i = 0; i < preAnnotated.length; i += 1) {
			const el = preAnnotated[i];
			if (!el) {
				continue;
			}
			const id = el.getAttribute("data-heading-id");
			if (id) {
				this.headingElements.set(id, el);
			}
		}

		if (headings.length === 0) {
			return;
		}

		// Match OOXML headings against rendered docx-preview paragraphs/headings in order
		const candidates = Array.from(
			this.contentEl.querySelectorAll<HTMLElement>("h1, h2, h3, h4, h5, h6, p")
		);
		let searchStart = 0;

		for (const heading of headings) {
			if (this.headingElements.has(heading.id)) {
				continue;
			}
			const expected = normalizeHeadingText(heading.title);
			if (!expected) {
				continue;
			}
			let matched: HTMLElement | null = null;
			for (let i = searchStart; i < candidates.length; i += 1) {
				const candidate = candidates[i];
				if (!candidate) {
					continue;
				}
				const candidateText = normalizeHeadingText(candidate.textContent ?? "");
				if (candidateText === expected || candidateText.includes(expected)) {
					matched = candidate;
					searchStart = i + 1;
					break;
				}
			}
			if (matched) {
				matched.setAttribute("data-heading-id", heading.id);
				matched.setAttribute("data-heading-level", String(heading.level));
				matched.classList.add("ne-word-heading-anchor");
				this.headingElements.set(heading.id, matched);
			}
		}
	}

	private buildCollapsibleToc(): {
		panel: HTMLElement | null;
		toggle: HTMLButtonElement | null;
	} {
		if (this.outline.length === 0) {
			return { panel: null, toggle: null };
		}

		const doc = this.rootEl.ownerDocument;
		const bar = doc.createElement("div");
		bar.classList.add("ne-word-inline-toc-bar");

		const toggleBtn = doc.createElement("button");
		toggleBtn.type = "button";
		toggleBtn.classList.add("ne-word-toc-toggle");
		toggleBtn.textContent = `Contents (${this.outline.length})`;
		toggleBtn.setAttribute("aria-expanded", "false");

		const panel = doc.createElement("nav");
		panel.classList.add("ne-word-toc-panel", "ne-word-toc-collapsed");
		panel.setAttribute("aria-label", "Document outline");

		const list = doc.createElement("ul");
		list.classList.add("ne-word-toc-list");

		for (const item of this.outline) {
			const li = doc.createElement("li");
			li.classList.add("ne-word-toc-li");
			const btn = doc.createElement("button");
			btn.type = "button";
			btn.classList.add("ne-word-toc-item");
			btn.setAttribute("data-toc-id", item.id);
			btn.style.setProperty("--ne-toc-depth", String(Math.max(0, item.level - 1)));
			btn.textContent = item.title;
			btn.addEventListener("click", () => {
				this.navigateTo(item.target ?? { kind: "heading", heading: item.id });
			});
			this.tocButtons.set(item.id, btn);
			li.appendChild(btn);
			list.appendChild(li);
		}

		panel.appendChild(list);

		toggleBtn.addEventListener("click", () => {
			this.tocOpen = !this.tocOpen;
			toggleBtn.setAttribute("aria-expanded", this.tocOpen ? "true" : "false");
			panel.classList.toggle("ne-word-toc-collapsed", !this.tocOpen);
		});

		bar.appendChild(toggleBtn);
		bar.appendChild(panel);
		this.rootEl.insertBefore(bar, this.rootEl.firstChild);

		const firstId = this.outline[0]?.id ?? null;
		if (firstId) {
			this.setActiveHeading(firstId);
		}

		return { panel, toggle: toggleBtn };
	}

	private attachScrollTracking(): void {
		if (this.outline.length === 0) {
			return;
		}
		const scrollContainer =
			this.rootEl.closest<HTMLElement>(".ne-office-viewport") ?? this.rootEl;
		this.scrollTargetEl = scrollContainer;

		const onScroll = (): void => {
			if (this.destroyed || Date.now() < this.scrollLockUntil) {
				return;
			}
			const containerTop = scrollContainer.getBoundingClientRect().top;
			let candidateId: string | null = null;
			for (const item of this.outline) {
				const el = this.headingElements.get(item.id);
				if (!el) {
					continue;
				}
				const rect = el.getBoundingClientRect();
				if (rect.top - containerTop <= 48) {
					candidateId = item.id;
				} else {
					break;
				}
			}
			if (candidateId && candidateId !== this.activeHeadingId) {
				this.setActiveHeading(candidateId);
			}
		};

		this.scrollListener = onScroll;
		scrollContainer.addEventListener("scroll", onScroll, { passive: true });
	}

	private setActiveHeading(id: string): void {
		this.activeHeadingId = id;
		for (const [btnId, btn] of this.tocButtons.entries()) {
			const isActive = btnId === id;
			btn.classList.toggle("is-active", isActive);
			if (isActive) {
				btn.setAttribute("aria-current", "true");
			} else {
				btn.removeAttribute("aria-current");
			}
		}
	}

	getActiveHeadingId(): string | null {
		return this.activeHeadingId;
	}

	isScrollLocked(): boolean {
		return Date.now() < this.scrollLockUntil;
	}

	getOutline(): DocumentOutlineItem[] {
		return this.outline.map((item) => ({ ...item }));
	}

	private getPageElements(): HTMLElement[] {
		const docxPages = Array.from(
			this.contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx")
		);
		if (docxPages.length > 0) {
			return docxPages;
		}
		const legacyArticle = this.contentEl.querySelector<HTMLElement>("article.ne-legacy-doc");
		if (legacyArticle) {
			return [legacyArticle];
		}
		return [this.contentEl];
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		if (this.destroyed) {
			return false;
		}

		if (target.kind === "heading") {
			const needle = target.heading.trim().toLowerCase();
			let matchedId: string | null = null;
			let matchedEl: HTMLElement | null = this.headingElements.get(target.heading) ?? null;

			if (matchedEl) {
				matchedId = target.heading;
			} else {
				for (const item of this.outline) {
					if (
						item.id.toLowerCase() === needle ||
						item.title.trim().toLowerCase() === needle ||
						item.title.trim().toLowerCase().includes(needle)
					) {
						matchedId = item.id;
						matchedEl = this.headingElements.get(item.id) ?? null;
						break;
					}
				}
			}

			if (!matchedEl) {
				return false;
			}

			this.scrollLockUntil = Date.now() + SCROLL_LOCK_DURATION_MS;
			if (matchedId) {
				this.setActiveHeading(matchedId);
			}
			scrollElementIntoViewSafe(matchedEl);
			return true;
		}

		if (target.kind === "page") {
			const pages = this.getPageElements();
			const pageEl = pages[target.page - 1];
			if (!pageEl) {
				return false;
			}
			this.scrollLockUntil = Date.now() + SCROLL_LOCK_DURATION_MS;
			scrollElementIntoViewSafe(pageEl);
			return true;
		}

		return false;
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.destroyed) {
			return [];
		}

		const doc = this.contentEl.ownerDocument;
		const needleLower = trimmed.toLowerCase();
		const walker = doc.createTreeWalker(this.contentEl, NodeFilter.SHOW_TEXT);
		const textNodes: Text[] = [];
		let node = walker.nextNode();
		while (node) {
			const parentEl = node.parentElement;
			const skip =
				!parentEl ||
				parentEl.closest("style, script, svg, .ne-math-widget") !== null;
			if (!skip && (node.nodeValue ?? "").toLowerCase().includes(needleLower)) {
				textNodes.push(node as Text);
			}
			node = walker.nextNode();
		}

		const matches: DocumentSearchMatch[] = [];
		const marks: HTMLElement[] = [];

		for (const textNode of textNodes) {
			const text = textNode.nodeValue ?? "";
			const lower = text.toLowerCase();
			let searchFrom = 0;
			let hitIdx = lower.indexOf(needleLower, searchFrom);
			if (hitIdx < 0) {
				continue;
			}

			const fragment = doc.createDocumentFragment();
			while (hitIdx >= 0) {
				if (hitIdx > searchFrom) {
					fragment.appendChild(doc.createTextNode(text.slice(searchFrom, hitIdx)));
				}
				const hitText = text.slice(hitIdx, hitIdx + trimmed.length);
				const mark = doc.createElement("mark");
				mark.classList.add("ne-word-search-hit");
				mark.textContent = hitText;
				fragment.appendChild(mark);
				marks.push(mark);

				const snippetStart = Math.max(0, hitIdx - 32);
				const snippetEnd = Math.min(text.length, hitIdx + trimmed.length + 32);
				const snippet = text.slice(snippetStart, snippetEnd).replace(/\s+/g, " ").trim();

				const matchIdx = matches.length;
				matches.push({
					id: `word-match-${matchIdx}`,
					index: matchIdx,
					locationLabel: `Match ${matchIdx + 1}`,
					subpath: "#page=1",
					snippet,
					element: mark,
				});

				searchFrom = hitIdx + trimmed.length;
				hitIdx = lower.indexOf(needleLower, searchFrom);
			}

			if (searchFrom < text.length) {
				fragment.appendChild(doc.createTextNode(text.slice(searchFrom)));
			}

			textNode.parentNode?.replaceChild(fragment, textNode);
		}

		this.searchHighlights = marks;
		this.searchMatches = matches;
		return matches;
	}

	highlightMatch(matchIndex: number): void {
		for (let i = 0; i < this.searchHighlights.length; i += 1) {
			const el = this.searchHighlights[i];
			if (!el) {
				continue;
			}
			const isActive = i === matchIndex;
			el.classList.toggle("is-active", isActive);
			if (isActive) {
				this.scrollLockUntil = Date.now() + SCROLL_LOCK_DURATION_MS;
				scrollElementIntoViewSafe(el);
			}
		}
	}

	clearSearch(): void {
		const parentsToNormalize = new Set<Node>();
		for (const mark of this.searchHighlights) {
			const parent = mark.parentNode;
			if (!parent) {
				continue;
			}
			const textNode = mark.ownerDocument.createTextNode(mark.textContent ?? "");
			parent.replaceChild(textNode, mark);
			parentsToNormalize.add(parent);
		}
		for (const parent of parentsToNormalize) {
			parent.normalize();
		}
		this.searchHighlights = [];
		this.searchMatches = [];
	}

	setZoom(scale: number): void {
		const clamped = Math.min(3, Math.max(0.5, Number(scale.toFixed(2))));
		this.stageEl.style.setProperty("--ne-word-zoom", String(clamped));
	}

	setLayoutMode(mode: WordLayoutMode): void {
		this.rootEl.classList.toggle("ne-word-layout-page", mode === "page");
		this.rootEl.classList.toggle("ne-word-layout-continuous", mode === "continuous");
		this.rootEl.setAttribute("data-word-layout", mode);
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
		this.rootEl.setAttribute("data-theme-mode", mode);
	}

	toMarkdown(): string {
		return this.markdown;
	}

	destroy(): void {
		if (this.destroyed) {
			return;
		}
		this.destroyed = true;
		this.clearSearch();

		if (this.scrollTargetEl && this.scrollListener) {
			this.scrollTargetEl.removeEventListener("scroll", this.scrollListener);
			this.scrollListener = null;
			this.scrollTargetEl = null;
		}

		for (const url of this.blobUrls) {
			if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
				try {
					URL.revokeObjectURL(url);
				} catch {
					// Ignore already-revoked URLs.
				}
			}
		}
		this.blobUrls.length = 0;

		if (this.tocPanelEl) {
			this.tocPanelEl.remove();
		}
		if (this.tocToggleBtnEl) {
			this.tocToggleBtnEl.remove();
		}
		this.rootEl.remove();
	}
}
