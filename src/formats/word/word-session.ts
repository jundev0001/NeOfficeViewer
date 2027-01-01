import type {
	DocumentOutlineItem,
	DocumentSearchMatch,
	EmbedSubpathTarget,
	FormatRenderSession,
	SanitizationReport,
	SessionLocationInfo,
	SessionQuoteExcerpt,
	ViewerThemeMode,
	WordLayoutMode,
} from "../../contracts/types";
import type { EmbeddedOoxmlFontFace } from "../../core/ooxml";
import { t } from "../../i18n";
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
import type { WordCommentItem, WordHeadingMeta } from "./docx-preprocessor";

const SCROLL_LOCK_MS = 350;
const MAX_QUOTE_LENGTH = 600;
const DOCUMENT_POSITION_FOLLOWING = 4;
const ISO_DATE_PREFIX_RE = /^(\d{4}-\d{2}-\d{2})(?:$|[T\s])/;
const normalizeHeadingText = (text: string): string => text.replace(/\s+/g, " ").trim().toLowerCase();
const normalizeAnchorSearchText = (text: string): string => text.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim().toLowerCase();

function formatCommentDate(rawDate: string): string {
	const trimmed = rawDate.trim();
	if (!trimmed) return "";
	const match = ISO_DATE_PREFIX_RE.exec(trimmed);
	return match?.[1] ?? trimmed;
}

function getSelectedTextWithin(rootEl: HTMLElement): string {
	const win = rootEl.ownerDocument.defaultView ?? (typeof window !== "undefined" ? window : null);
	if (!win || typeof win.getSelection !== "function") return "";
	const sel = win.getSelection();
	if (!sel || sel.isCollapsed || !sel.anchorNode || !rootEl.contains(sel.anchorNode)) return "";
	return sel.toString().replace(/\r\n?/g, "\n").trim();
}

function truncateExcerpt(text: string, maxLength = MAX_QUOTE_LENGTH): string {
	const cleaned = text.replace(/\r\n?/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
	if (cleaned.length <= maxLength) return cleaned;
	const limit = Math.max(1, maxLength - 1);
	const slice = cleaned.slice(0, limit);
	const lastBreak = Math.max(slice.lastIndexOf("\n"), slice.lastIndexOf(" "));
	const cut = lastBreak > limit * 0.6 ? slice.slice(0, lastBreak) : slice;
	return `${cut.trimEnd()}…`;
}

function extractNodeCleanText(node: Node, out: string[], skipDel = false): void {
	if (node.nodeType === 3) {
		if (node.nodeValue) out.push(node.nodeValue);
		return;
	}
	if (node.nodeType !== 1) return;
	const el = node as HTMLElement;
	const tag = el.tagName.toUpperCase();
	if (tag === "BR") {
		out.push(" ");
		return;
	}
	if (tag === "STYLE" || tag === "SCRIPT" || tag === "SVG") return;
	if (skipDel && tag === "DEL") return;
	if (el.classList.contains("ne-math-copy-badge")) return;
	if (el.classList.contains("ne-math-widget")) {
		const latex = el.getAttribute("data-latex")?.trim();
		if (latex) {
			const display = el.getAttribute("data-display") === "true";
			out.push(display ? `$$${latex}$$` : `$${latex}$`);
			return;
		}
	}
	for (let child = el.firstChild; child; child = child.nextSibling) {
		extractNodeCleanText(child, out, skipDel);
	}
}

function extractElementText(el: HTMLElement, skipDel = false): string {
	const parts: string[] = [];
	extractNodeCleanText(el, parts, skipDel);
	return parts.join("").replace(/\u00a0/g, " ").replace(/[ \t]+/g, " ").replace(/\s*\n\s*/g, " ").trim();
}

export interface WordSessionInit {
	rootEl: HTMLElement;
	stageEl: HTMLElement;
	contentEl: HTMLElement;
	fileName?: string;
	outline: DocumentOutlineItem[];
	headings?: WordHeadingMeta[];
	comments?: readonly WordCommentItem[];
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
	private readonly fileName: string;
	private readonly outline: DocumentOutlineItem[];
	private readonly comments: WordCommentItem[];
	private readonly markdown: string;
	private readonly blobUrls: string[];
	private readonly headingElements = new Map<string, HTMLElement>();
	private readonly tocButtons = new Map<string, HTMLButtonElement>();
	private readonly metaBarEl: HTMLElement | null;
	private readonly tocPanelEl: HTMLElement | null;
	private readonly tocToggleBtnEl: HTMLButtonElement | null;
	private readonly commentsPanelEl: HTMLElement | null;
	private readonly commentsToggleBtnEl: HTMLButtonElement | null;
	private readonly hasTrackedChanges: boolean;
	private readonly changesToggleBtnEl: HTMLButtonElement | null;
	private readonly registeredFonts: FontFace[] = [];
	private onRelease: (() => void) | null;
	private scrollTargetEl: HTMLElement | null = null;
	private scrollListener: (() => void) | null = null;
	private scrollLockUntil = 0;
	private activeHeadingId: string | null = null;
	private activeCommentAnchorEl: HTMLElement | null = null;
	private tocOpen = false;
	private commentsOpen = false;
	private showTrackedChanges = true;
	private searchHighlights: HTMLElement[] = [];
	private destroyed = false;

	constructor(init: WordSessionInit) {
		this.rootEl = init.rootEl;
		this.stageEl = init.stageEl;
		this.contentEl = init.contentEl;
		this.fileName = init.fileName?.trim() || "Document";
		this.outline = init.outline;
		this.comments = [...(init.comments ?? [])];
		this.markdown = init.markdown;
		this.sanitizationReport = init.sanitizationReport;
		this.blobUrls = init.blobUrls;
		this.onRelease = init.onRelease ?? null;

		this.registerEmbeddedFonts(init.embeddedFontFaces);
		this.bindHeadingElements(init.headings ?? []);
		this.hasTrackedChanges = this.contentEl.querySelector("ins, del") !== null;
		const { metaBar, tocPanel, tocToggle, commentsPanel, commentsToggle, changesToggle } = this.buildMetaBar();
		this.metaBarEl = metaBar;
		this.tocPanelEl = tocPanel;
		this.tocToggleBtnEl = tocToggle;
		this.commentsPanelEl = commentsPanel;
		this.commentsToggleBtnEl = commentsToggle;
		this.changesToggleBtnEl = changesToggle;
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

	private buildMetaBar(): {
		metaBar: HTMLElement | null;
		tocPanel: HTMLElement | null;
		tocToggle: HTMLButtonElement | null;
		commentsPanel: HTMLElement | null;
		commentsToggle: HTMLButtonElement | null;
		changesToggle: HTMLButtonElement | null;
	} {
		if (this.outline.length === 0 && this.comments.length === 0 && !this.hasTrackedChanges) {
			return {
				metaBar: null,
				tocPanel: null,
				tocToggle: null,
				commentsPanel: null,
				commentsToggle: null,
				changesToggle: null,
			};
		}
		const doc = this.rootEl.ownerDocument;
		const metaBar = makeEl(doc, "div", "ne-word-meta-bar");
		let tocPanel: HTMLElement | null = null;
		let tocToggle: HTMLButtonElement | null = null;
		let commentsPanel: HTMLElement | null = null;
		let commentsToggle: HTMLButtonElement | null = null;
		let changesToggle: HTMLButtonElement | null = null;

		if (this.outline.length > 0) {
			const bar = makeEl(doc, "div", "ne-word-inline-toc-bar");
			const panel = makeEl(doc, "nav", "ne-word-toc-panel ne-word-toc-collapsed", undefined, { "aria-label": t("word.outlineAria") });
			const toggle = makeBtn(doc, "ne-word-toc-toggle", t("word.contentsCount", { count: this.outline.length }), () => {
				this.tocOpen = !this.tocOpen;
				toggle.setAttribute("aria-expanded", String(this.tocOpen));
				bar.classList.toggle("is-open", this.tocOpen);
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
			metaBar.appendChild(bar);
			tocPanel = panel;
			tocToggle = toggle;
			if (this.outline[0]) this.setActiveHeading(this.outline[0].id);
		}

		if (this.comments.length > 0) {
			const bar = makeEl(doc, "div", "ne-word-comments-bar");
			const panel = makeEl(doc, "aside", "ne-word-comments-panel ne-word-comments-collapsed", undefined, { "aria-label": t("word.commentsAria") });
			const toggle = makeBtn(doc, "ne-word-comments-toggle", t("word.commentsCount", { count: this.comments.length }), () => {
				this.commentsOpen = !this.commentsOpen;
				toggle.setAttribute("aria-expanded", String(this.commentsOpen));
				bar.classList.toggle("is-open", this.commentsOpen);
				panel.classList.toggle("ne-word-comments-collapsed", !this.commentsOpen);
			}, { "aria-expanded": "false" });
			const list = makeEl(doc, "ul", "ne-word-comments-list");
			for (const comment of this.comments) {
				const itemEl = makeEl(doc, "li", "ne-word-comment-item", undefined, { "data-comment-id": comment.id });
				const headerEl = makeEl(doc, "div", "ne-word-comment-header");
				headerEl.appendChild(makeEl(doc, "span", "ne-word-comment-author", comment.author || "Anonymous"));
				const formattedDate = formatCommentDate(comment.date);
				if (formattedDate) {
					headerEl.appendChild(makeEl(doc, "span", "ne-word-comment-date", formattedDate));
				}
				itemEl.append(headerEl, makeEl(doc, "p", "ne-word-comment-text", comment.text));
				const anchorSnippet = comment.anchorText?.trim();
				if (anchorSnippet) {
					const jumpBtn = makeBtn(
						doc,
						"ne-word-comment-jump",
						`↗ ${truncateExcerpt(anchorSnippet, 72)}`,
						() => {
							this.jumpToComment(comment.id);
						},
						{
							"aria-label": t("word.commentJumpAria"),
							title: t("word.commentJumpAria"),
							"data-comment-id": comment.id,
						}
					);
					itemEl.appendChild(jumpBtn);
				}
				list.appendChild(itemEl);
			}
			panel.appendChild(list);
			bar.append(toggle, panel);
			metaBar.appendChild(bar);
			commentsPanel = panel;
			commentsToggle = toggle;
		}

		if (this.hasTrackedChanges) {
			const toggle = makeBtn(
				doc,
				"ne-word-changes-toggle is-active",
				t("word.trackedChanges"),
				() => {
					this.setShowTrackedChanges(!this.showTrackedChanges);
				},
				{
					"aria-label": t("word.trackedChangesAria"),
					"aria-pressed": "true",
				}
			);
			metaBar.appendChild(toggle);
			changesToggle = toggle;
		}

		this.rootEl.insertBefore(metaBar, this.rootEl.firstChild);
		return { metaBar, tocPanel, tocToggle, commentsPanel, commentsToggle, changesToggle };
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
	getComments(): WordCommentItem[] { return this.comments.map((item) => ({ ...item })); }
	isShowingTrackedChanges(): boolean { return this.showTrackedChanges; }

	setShowTrackedChanges(show: boolean): void {
		this.showTrackedChanges = Boolean(show);
		this.rootEl.classList.toggle("ne-word-final-view", !this.showTrackedChanges);
		if (this.changesToggleBtnEl) {
			this.changesToggleBtnEl.setAttribute("aria-pressed", String(this.showTrackedChanges));
			this.changesToggleBtnEl.classList.toggle("is-active", this.showTrackedChanges);
		}
	}

	private clearCommentAnchorHighlight(): void {
		if (this.activeCommentAnchorEl) {
			this.activeCommentAnchorEl.classList.remove("ne-word-comment-anchor-highlight");
			this.activeCommentAnchorEl = null;
		}
	}

	jumpToComment(commentId: string): boolean {
		if (this.destroyed) return false;
		const comment = this.comments.find((item) => item.id === commentId);
		const needle = comment?.anchorText ? normalizeAnchorSearchText(comment.anchorText) : "";
		if (!needle) return false;

		const candidates = Array.from(
			this.contentEl.querySelectorAll<HTMLElement>("p, li, td, th, h1, h2, h3, h4, h5, h6")
		);
		let exactMatch: HTMLElement | null = null;
		let partialMatch: HTMLElement | null = null;
		for (const el of candidates) {
			if (el.closest("style, script, svg")) continue;
			const textNoDel = normalizeAnchorSearchText(extractElementText(el, true));
			const textFull = normalizeAnchorSearchText(extractElementText(el, false));
			const isExact = textNoDel === needle || textFull === needle;
			const isPartial = !isExact && (textNoDel.includes(needle) || textFull.includes(needle));
			if (isExact) {
				if (!exactMatch || exactMatch.contains(el)) exactMatch = el;
			} else if (isPartial) {
				if (!partialMatch || partialMatch.contains(el)) partialMatch = el;
			}
		}

		const targetEl = exactMatch ?? partialMatch;
		if (!targetEl) return false;

		this.clearCommentAnchorHighlight();
		targetEl.classList.add("ne-word-comment-anchor-highlight");
		this.activeCommentAnchorEl = targetEl;
		this.scrollLockUntil = Date.now() + SCROLL_LOCK_MS;
		scrollIntoViewSafe(targetEl, { behavior: "auto", block: "center" });
		return true;
	}

	getCurrentLocation(): SessionLocationInfo | null {
		if (this.destroyed) return null;
		if (this.activeHeadingId) {
			const item = this.outline.find((entry) => entry.id === this.activeHeadingId);
			if (item) {
				const heading = item.subpath.replace(/^#/, "").trim() || item.id;
				return {
					target: item.target ?? { kind: "heading", heading },
					label: item.title,
				};
			}
		}
		return { target: { kind: "none" }, label: this.fileName };
	}

	private isHeadingBlock(el: HTMLElement): boolean {
		return el.hasAttribute("data-heading-id") || /^H[1-6]$/i.test(el.tagName);
	}

	private collectParagraphsFrom(blocks: readonly HTMLElement[], startIndex: number, stopAtHeading: boolean): string {
		const chunks: string[] = [];
		let totalLen = 0;
		for (let i = startIndex; i < blocks.length; i += 1) {
			const block = blocks[i];
			if (!block) continue;
			if (stopAtHeading && this.isHeadingBlock(block)) break;
			const text = extractElementText(block);
			if (!text) continue;
			if (chunks.length > 0 && totalLen >= 350 && totalLen + 2 + text.length > MAX_QUOTE_LENGTH) break;
			chunks.push(text);
			totalLen += (chunks.length > 1 ? 2 : 0) + text.length;
			if (totalLen >= MAX_QUOTE_LENGTH) break;
		}
		return truncateExcerpt(chunks.join("\n\n"), MAX_QUOTE_LENGTH);
	}

	getQuoteExcerpt(): SessionQuoteExcerpt | null {
		const loc = this.getCurrentLocation();
		if (!loc) return null;

		const selected = getSelectedTextWithin(this.contentEl);
		if (selected) {
			return { text: selected, target: loc.target, label: loc.label };
		}

		const blocks = Array.from(
			this.contentEl.querySelectorAll<HTMLElement>("h1, h2, h3, h4, h5, h6, [data-heading-id], p, li")
		).filter((el) => !el.closest("style, script, svg") && !(el.tagName === "LI" && el.querySelector("p")));

		let excerpt = "";
		const activeHeadingEl = this.activeHeadingId ? (this.headingElements.get(this.activeHeadingId) ?? null) : null;
		if (activeHeadingEl) {
			const headingIdx = blocks.indexOf(activeHeadingEl);
			if (headingIdx >= 0) {
				excerpt = this.collectParagraphsFrom(blocks, headingIdx + 1, true);
			} else {
				const followingIdx = blocks.findIndex(
					(b) => (activeHeadingEl.compareDocumentPosition(b) & DOCUMENT_POSITION_FOLLOWING) !== 0
				);
				if (followingIdx >= 0) {
					excerpt = this.collectParagraphsFrom(blocks, followingIdx, true);
				}
			}
			if (!excerpt) {
				excerpt = truncateExcerpt(extractElementText(activeHeadingEl), MAX_QUOTE_LENGTH);
			}
		}

		if (!excerpt) {
			const firstBodyIdx = blocks.findIndex((b) => !this.isHeadingBlock(b) && extractElementText(b).length > 0);
			excerpt = this.collectParagraphsFrom(blocks, firstBodyIdx >= 0 ? firstBodyIdx : 0, false);
		}
		if (!excerpt) {
			excerpt = truncateExcerpt(extractElementText(this.contentEl), MAX_QUOTE_LENGTH);
		}
		if (!excerpt) {
			excerpt = truncateExcerpt(this.markdown, MAX_QUOTE_LENGTH);
		}
		if (!excerpt) return null;

		return { text: excerpt, target: loc.target, label: loc.label };
	}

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
			this.clearCommentAnchorHighlight();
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
			this.commentsPanelEl?.remove();
			this.commentsToggleBtnEl?.remove();
			this.changesToggleBtnEl?.remove();
			this.metaBarEl?.remove();
			this.rootEl.remove();
		} finally {
			const release = this.onRelease;
			this.onRelease = null;
			release?.();
		}
	}
}
