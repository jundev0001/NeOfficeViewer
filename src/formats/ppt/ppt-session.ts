import { Notice } from "obsidian";
import {
	formatLocationLink,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRenderSession,
	type SanitizationReport,
	type ViewerThemeMode,
} from "../../contracts/types";
import { createMathWidget, preloadMathJax } from "../../core/math";
import { t } from "../../i18n";
import {
	PPT_MATH_MARKER_PREFIX,
	type LoadedPptDeck,
	type PptMathPlaceholder,
	type PptSlideModel,
} from "./pptx-loader";

const PPT_MARKER_PATTERN = /\u27E6NEOFFICE_PPT_MATH_(\d+)\u27E7/g;
const PROGRAMMATIC_LOCK_MS = 450;
const THUMB_SLOT_HEIGHT_PX = 104;
const THUMB_OVERSCAN = 4;

export interface PptSessionInit {
	containerEl: HTMLElement;
	filePath: string;
	deck: LoadedPptDeck;
	themeMode: ViewerThemeMode;
	enableMathClickCopy: boolean;
	embedRange?: { startIndex: number; endIndex: number };
	embedSingle?: boolean;
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
}

interface InternalPptSearchHit {
	match: DocumentSearchMatch;
	slideIndex: number;
	inSpeakerNotes: boolean;
	query: string;
}

async function copyTextSafe(text: string, noticeMessage?: string): Promise<boolean> {
	if (
		typeof navigator === "undefined" ||
		!navigator.clipboard ||
		typeof navigator.clipboard.writeText !== "function"
	) {
		return false;
	}
	try {
		await navigator.clipboard.writeText(text);
		if (noticeMessage) {
			try {
				new Notice(noticeMessage);
			} catch {
				// Ignore Notice errors in test environments.
			}
		}
		return true;
	} catch {
		return false;
	}
}

function hydrateFallbackMathMarkers(
	root: HTMLElement,
	placeholders: ReadonlyMap<number, PptMathPlaceholder>,
	enableMathClickCopy: boolean
): void {
	if (placeholders.size === 0) {
		return;
	}
	void preloadMathJax();
	const doc = root.ownerDocument;
	const walker = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT);
	const targets: Text[] = [];
	let node = walker.nextNode();
	while (node) {
		if (node.nodeValue && node.nodeValue.includes(PPT_MATH_MARKER_PREFIX)) {
			targets.push(node as Text);
		}
		node = walker.nextNode();
	}

	for (const textNode of targets) {
		const raw = textNode.nodeValue ?? "";
		PPT_MARKER_PATTERN.lastIndex = 0;
		let match = PPT_MARKER_PATTERN.exec(raw);
		if (!match) {
			continue;
		}
		const fragment = doc.createDocumentFragment();
		let lastIdx = 0;
		while (match) {
			if (match.index > lastIdx) {
				fragment.appendChild(doc.createTextNode(raw.slice(lastIdx, match.index)));
			}
			const id = Number.parseInt(match[1] ?? "-1", 10);
			const meta = placeholders.get(id);
			if (meta) {
				fragment.appendChild(
					createMathWidget({
						latex: meta.latex,
						// Inside positioned slide shapes, render inline so MathJax does not
						// inject full-width display margins that push lines out of bounds.
						display: false,
						enableClickCopy: enableMathClickCopy,
					})
				);
			} else {
				fragment.appendChild(doc.createTextNode(match[0]));
			}
			lastIdx = match.index + match[0].length;
			match = PPT_MARKER_PATTERN.exec(raw);
		}
		if (lastIdx < raw.length) {
			fragment.appendChild(doc.createTextNode(raw.slice(lastIdx)));
		}
		textNode.parentNode?.replaceChild(fragment, textNode);
	}
}

function clearElement(el: HTMLElement): void {
	while (el.firstChild) {
		el.removeChild(el.firstChild);
	}
}

export class PptRenderSession implements FormatRenderSession {
	readonly family = "ppt" as const;
	readonly sanitizationReport: SanitizationReport;

	private readonly filePath: string;
	private readonly deck: LoadedPptDeck;
	private readonly enableMathClickCopy: boolean;
	private readonly minSlideIndex: number;
	private readonly maxSlideIndex: number;
	private readonly isEmbedSingle: boolean;
	private readonly isEmbedRange: boolean;

	private readonly rootEl: HTMLElement;
	private readonly railEl: HTMLElement | null;
	private readonly railTrackEl: HTMLElement | null;
	private readonly slideViewportEl: HTMLElement;
	private readonly slideFrameEl: HTMLElement;
	private readonly slideCanvasEl: HTMLElement;
	private readonly equationsBarEl: HTMLElement;
	private readonly equationsListEl: HTMLElement;
	private readonly notesDrawerEl: HTMLElement;
	private readonly notesBodyEl: HTMLElement;
	private readonly notesCopyBtnEl: HTMLButtonElement;
	private readonly prevBtnEl: HTMLButtonElement | null;
	private readonly nextBtnEl: HTMLButtonElement | null;
	private readonly counterEl: HTMLElement | null;
	private readonly slideInputEl: HTMLInputElement | null;
	private readonly counterTotalEl: HTMLElement | null;
	private readonly railToggleBtnEl: HTMLButtonElement | null;
	private readonly equationsToggleBtnEl: HTMLButtonElement | null;
	private readonly notesToggleBtnEl: HTMLButtonElement | null;
	private readonly focusToggleBtnEl: HTMLButtonElement | null;
	private readonly focusFloatingBarEl: HTMLElement | null;
	private readonly focusPrevBtnEl: HTMLButtonElement | null;
	private readonly focusCounterEl: HTMLElement | null;
	private readonly focusNextBtnEl: HTMLButtonElement | null;

	private readonly outline: DocumentOutlineItem[];
	private readonly renderedThumbs = new Map<
		number,
		{ slotEl: HTMLElement; dispose: () => void }
	>();

	private currentSlideIndex: number;
	private activeSlideDispose: (() => void) | null = null;
	private railVisible = true;
	private equationsBarVisible = true;
	private speakerNotesVisible = false;
	private focusMode = false;
	private focusAncestorEl: HTMLElement | null = null;
	private fitScale = 1;
	private zoom = 1;
	private navVersion = 0;
	private programmaticLockUntil = 0;

	private searchHits: InternalPptSearchHit[] = [];
	private activeSearchMarks: HTMLElement[] = [];
	private keydownListener: ((evt: KeyboardEvent) => void) | null = null;
	private railScrollListener: (() => void) | null = null;
	private resizeObserver: ResizeObserver | null = null;
	private destroyed = false;

	constructor(init: PptSessionInit) {
		this.filePath = init.filePath;
		this.deck = init.deck;
		this.sanitizationReport = init.deck.sanitizationReport;
		this.enableMathClickCopy = init.enableMathClickCopy;
		this.isEmbedSingle = Boolean(init.embedSingle);
		this.isEmbedRange = Boolean(init.embedRange);

		const total = Math.max(0, init.deck.slides.length);
		if (init.embedRange && total > 0) {
			this.minSlideIndex = Math.max(0, Math.min(total - 1, init.embedRange.startIndex));
			this.maxSlideIndex = Math.max(
				this.minSlideIndex,
				Math.min(total - 1, init.embedRange.endIndex)
			);
		} else {
			this.minSlideIndex = 0;
			this.maxSlideIndex = Math.max(0, total - 1);
		}
		this.currentSlideIndex = this.minSlideIndex;

		this.outline = init.deck.slides.map((slide) => ({
			id: `slide-${slide.slideNumber}`,
			title: `${slide.slideNumber}. ${slide.title}`,
			level: 1,
			subpath: `#slide=${slide.slideNumber}`,
			target: { kind: "slide", slide: slide.slideNumber },
		}));

		const doc = init.containerEl.ownerDocument;
		clearElement(init.containerEl);

		this.rootEl = doc.createElement("div");
		this.rootEl.classList.add("ne-ppt-root");
		if (this.isEmbedSingle) {
			this.rootEl.classList.add("ne-ppt-embed-single");
		} else if (this.isEmbedRange) {
			this.rootEl.classList.add("ne-ppt-embed-range");
		}
		this.rootEl.tabIndex = 0;

		// Left virtualized thumbnail rail (omitted in compact embed modes)
		if (!this.isEmbedSingle && !this.isEmbedRange) {
			this.railEl = doc.createElement("aside");
			this.railEl.classList.add("ne-ppt-rail");
			this.railEl.setAttribute("aria-label", "Slide thumbnails");

			this.railTrackEl = doc.createElement("div");
			this.railTrackEl.classList.add("ne-ppt-rail-track");
			this.railTrackEl.style.setProperty(
				"--ne-ppt-rail-height",
				`${total * THUMB_SLOT_HEIGHT_PX}px`
			);
			this.railEl.appendChild(this.railTrackEl);
			this.rootEl.appendChild(this.railEl);
		} else {
			this.railEl = null;
			this.railTrackEl = null;
		}

		// Main slide stage column
		const stageAreaEl = doc.createElement("div");
		stageAreaEl.classList.add("ne-ppt-stage-area");

		if (!this.isEmbedSingle) {
			const navBar = doc.createElement("div");
			navBar.classList.add("ne-ppt-nav-bar");

			const navControls = doc.createElement("div");
			navControls.classList.add("ne-ppt-nav-group");

			this.prevBtnEl = doc.createElement("button");
			this.prevBtnEl.type = "button";
			this.prevBtnEl.classList.add("ne-ppt-btn", "ne-ppt-prev-btn");
			this.prevBtnEl.textContent = t("ppt.previous");
			this.prevBtnEl.setAttribute("aria-label", t("ppt.previousAria"));
			this.prevBtnEl.addEventListener("click", () => {
				this.stepSlide(-1);
			});

			this.counterEl = doc.createElement("span");
			this.counterEl.classList.add("ne-ppt-counter");

			const counterLabelEl = doc.createElement("span");
			counterLabelEl.classList.add("ne-ppt-counter-label");
			counterLabelEl.textContent = t("ppt.slideLabel");

			this.slideInputEl = doc.createElement("input");
			this.slideInputEl.type = "number";
			this.slideInputEl.classList.add("ne-ppt-slide-input");
			this.slideInputEl.min = String(total > 0 ? this.minSlideIndex + 1 : 0);
			this.slideInputEl.max = String(total > 0 ? this.maxSlideIndex + 1 : 0);
			this.slideInputEl.setAttribute("inputmode", "numeric");
			this.slideInputEl.setAttribute("aria-label", t("ppt.jumpAria"));
			this.slideInputEl.addEventListener("focus", () => {
				this.slideInputEl?.select();
			});
			this.slideInputEl.addEventListener("click", () => {
				this.slideInputEl?.select();
			});
			this.slideInputEl.addEventListener("keydown", (evt: KeyboardEvent) => {
				if (evt.key === "Enter") {
					evt.preventDefault();
					evt.stopPropagation();
					this.commitSlideInput();
					this.slideInputEl?.blur();
				} else if (evt.key === "Escape") {
					evt.preventDefault();
					evt.stopPropagation();
					if (this.slideInputEl) {
						this.slideInputEl.value = String(
							this.deck.slides.length > 0 ? this.currentSlideIndex + 1 : 0
						);
						this.slideInputEl.blur();
					}
				}
			});
			this.slideInputEl.addEventListener("change", () => {
				this.commitSlideInput();
			});
			this.slideInputEl.addEventListener("blur", () => {
				this.commitSlideInput();
			});

			this.counterTotalEl = doc.createElement("span");
			this.counterTotalEl.classList.add("ne-ppt-counter-total");

			this.counterEl.appendChild(counterLabelEl);
			this.counterEl.appendChild(this.slideInputEl);
			this.counterEl.appendChild(this.counterTotalEl);

			this.nextBtnEl = doc.createElement("button");
			this.nextBtnEl.type = "button";
			this.nextBtnEl.classList.add("ne-ppt-btn", "ne-ppt-next-btn");
			this.nextBtnEl.textContent = t("ppt.next");
			this.nextBtnEl.setAttribute("aria-label", t("ppt.nextAria"));
			this.nextBtnEl.addEventListener("click", () => {
				this.stepSlide(1);
			});

			navControls.appendChild(this.prevBtnEl);
			navControls.appendChild(this.counterEl);
			navControls.appendChild(this.nextBtnEl);
			navBar.appendChild(navControls);

			if (!this.isEmbedRange) {
				const actions = doc.createElement("div");
				actions.classList.add("ne-ppt-nav-group");

				this.railToggleBtnEl = doc.createElement("button");
				this.railToggleBtnEl.type = "button";
				this.railToggleBtnEl.classList.add("ne-ppt-btn", "ne-ppt-rail-toggle-btn", "is-active");
				this.railToggleBtnEl.textContent = t("ppt.thumbnails");
				this.railToggleBtnEl.setAttribute("aria-pressed", "true");
				this.railToggleBtnEl.setAttribute("aria-label", t("ppt.thumbnailsAria"));
				this.railToggleBtnEl.addEventListener("click", () => {
					this.toggleThumbnailsRail();
				});

				this.equationsToggleBtnEl = doc.createElement("button");
				this.equationsToggleBtnEl.type = "button";
				this.equationsToggleBtnEl.classList.add(
					"ne-ppt-btn",
					"ne-ppt-equations-toggle-btn",
					"is-active"
				);
				this.equationsToggleBtnEl.textContent = t("ppt.equations");
				this.equationsToggleBtnEl.setAttribute("aria-pressed", "true");
				this.equationsToggleBtnEl.setAttribute("aria-label", t("ppt.equationsAria"));
				this.equationsToggleBtnEl.addEventListener("click", () => {
					this.toggleEquationsBar();
				});

				this.notesToggleBtnEl = doc.createElement("button");
				this.notesToggleBtnEl.type = "button";
				this.notesToggleBtnEl.classList.add("ne-ppt-btn", "ne-ppt-notes-toggle-btn");
				this.notesToggleBtnEl.textContent = t("ppt.speakerNotes");
				this.notesToggleBtnEl.setAttribute("aria-pressed", "false");
				this.notesToggleBtnEl.addEventListener("click", () => {
					this.toggleSpeakerNotes(!this.speakerNotesVisible);
				});

				const copyLinkBtn = doc.createElement("button");
				copyLinkBtn.type = "button";
				copyLinkBtn.classList.add("ne-ppt-btn");
				copyLinkBtn.textContent = t("ppt.copySlideLink");
				copyLinkBtn.addEventListener("click", () => {
					const slideNum = this.currentSlideIndex + 1;
					const link = formatLocationLink(this.filePath, {
						kind: "slide",
						slide: slideNum,
					});
					void copyTextSafe(link, t("ppt.copiedSlideLink"));
				});

				this.focusToggleBtnEl = doc.createElement("button");
				this.focusToggleBtnEl.type = "button";
				this.focusToggleBtnEl.classList.add("ne-ppt-btn", "ne-ppt-focus-toggle-btn");
				this.focusToggleBtnEl.textContent = t("ppt.focus");
				this.focusToggleBtnEl.setAttribute("aria-pressed", "false");
				this.focusToggleBtnEl.setAttribute("aria-label", t("ppt.focusAria"));
				this.focusToggleBtnEl.addEventListener("click", () => {
					this.toggleFocusMode();
				});

				actions.appendChild(this.railToggleBtnEl);
				actions.appendChild(this.equationsToggleBtnEl);
				actions.appendChild(this.notesToggleBtnEl);
				actions.appendChild(copyLinkBtn);
				actions.appendChild(this.focusToggleBtnEl);
				navBar.appendChild(actions);
			} else {
				this.railToggleBtnEl = null;
				this.equationsToggleBtnEl = null;
				this.notesToggleBtnEl = null;
				this.focusToggleBtnEl = null;
			}

			stageAreaEl.appendChild(navBar);
		} else {
			this.prevBtnEl = null;
			this.nextBtnEl = null;
			this.counterEl = null;
			this.slideInputEl = null;
			this.counterTotalEl = null;
			this.railToggleBtnEl = null;
			this.equationsToggleBtnEl = null;
			this.notesToggleBtnEl = null;
			this.focusToggleBtnEl = null;
		}

		// Slide viewport & paper canvas
		const slideScrollWrap = doc.createElement("div");
		slideScrollWrap.classList.add("ne-ppt-slide-viewport");
		this.slideViewportEl = slideScrollWrap;

		this.slideFrameEl = doc.createElement("div");
		this.slideFrameEl.classList.add("ne-ppt-slide-frame", "ne-office-paper");
		this.slideFrameEl.style.setProperty("--ne-ppt-width", `${init.deck.width}px`);
		this.slideFrameEl.style.setProperty("--ne-ppt-height", `${init.deck.height}px`);
		this.slideFrameEl.style.setProperty("--ne-ppt-effective-scale", "1");

		this.slideCanvasEl = doc.createElement("div");
		this.slideCanvasEl.classList.add("ne-ppt-slide-canvas");
		this.slideFrameEl.appendChild(this.slideCanvasEl);
		slideScrollWrap.appendChild(this.slideFrameEl);
		stageAreaEl.appendChild(slideScrollWrap);

		// Interactive Slide Equations Bar (click to copy LaTeX)
		this.equationsBarEl = doc.createElement("section");
		this.equationsBarEl.classList.add("ne-ppt-equations-bar", "ne-ppt-hidden");
		this.equationsBarEl.setAttribute("aria-label", "Slide equations");

		const eqHeader = doc.createElement("div");
		eqHeader.classList.add("ne-ppt-equations-header");
		eqHeader.textContent = t("ppt.equationsHeader");
		this.equationsBarEl.appendChild(eqHeader);

		this.equationsListEl = doc.createElement("div");
		this.equationsListEl.classList.add("ne-ppt-equations-list");
		this.equationsBarEl.appendChild(this.equationsListEl);
		stageAreaEl.appendChild(this.equationsBarEl);

		// Collapsible Speaker Notes Drawer
		this.notesDrawerEl = doc.createElement("section");
		this.notesDrawerEl.classList.add("ne-ppt-notes-drawer", "ne-ppt-hidden");
		this.notesDrawerEl.setAttribute("aria-label", t("ppt.speakerNotes"));

		const notesHeader = doc.createElement("div");
		notesHeader.classList.add("ne-ppt-notes-header");
		const notesTitle = doc.createElement("span");
		notesTitle.classList.add("ne-ppt-notes-title");
		notesTitle.textContent = t("ppt.speakerNotes");

		this.notesCopyBtnEl = doc.createElement("button");
		this.notesCopyBtnEl.type = "button";
		this.notesCopyBtnEl.classList.add("ne-ppt-btn", "ne-ppt-notes-copy-btn");
		this.notesCopyBtnEl.textContent = t("ppt.copyNotesWithLink");
		this.notesCopyBtnEl.addEventListener("click", () => {
			const slide = this.getCurrentSlideModel();
			if (!slide || !slide.speakerNotes) {
				return;
			}
			const link = formatLocationLink(this.filePath, {
				kind: "slide",
				slide: slide.slideNumber,
			});
			void copyTextSafe(`${slide.speakerNotes}\n\n${link}`, t("ppt.copiedNotesWithLink"));
		});

		notesHeader.appendChild(notesTitle);
		notesHeader.appendChild(this.notesCopyBtnEl);

		this.notesBodyEl = doc.createElement("div");
		this.notesBodyEl.classList.add("ne-ppt-notes-body");

		this.notesDrawerEl.appendChild(notesHeader);
		this.notesDrawerEl.appendChild(this.notesBodyEl);
		stageAreaEl.appendChild(this.notesDrawerEl);

		this.rootEl.appendChild(stageAreaEl);

		if (!this.isEmbedSingle && !this.isEmbedRange) {
			this.focusFloatingBarEl = doc.createElement("div");
			this.focusFloatingBarEl.classList.add("ne-ppt-focus-floating-bar", "ne-ppt-hidden");
			this.focusFloatingBarEl.setAttribute("aria-label", t("ppt.focusControlsAria"));

			this.focusPrevBtnEl = doc.createElement("button");
			this.focusPrevBtnEl.type = "button";
			this.focusPrevBtnEl.classList.add("ne-ppt-btn", "ne-ppt-focus-prev-btn");
			this.focusPrevBtnEl.textContent = t("ppt.prevShort");
			this.focusPrevBtnEl.setAttribute("aria-label", t("ppt.previousAria"));
			this.focusPrevBtnEl.addEventListener("click", () => {
				this.stepSlide(-1);
			});

			this.focusCounterEl = doc.createElement("span");
			this.focusCounterEl.classList.add("ne-ppt-focus-counter");

			this.focusNextBtnEl = doc.createElement("button");
			this.focusNextBtnEl.type = "button";
			this.focusNextBtnEl.classList.add("ne-ppt-btn", "ne-ppt-focus-next-btn");
			this.focusNextBtnEl.textContent = t("ppt.next");
			this.focusNextBtnEl.setAttribute("aria-label", t("ppt.nextAria"));
			this.focusNextBtnEl.addEventListener("click", () => {
				this.stepSlide(1);
			});

			const focusExitBtnEl = doc.createElement("button");
			focusExitBtnEl.type = "button";
			focusExitBtnEl.classList.add("ne-ppt-btn", "ne-ppt-focus-exit-btn");
			focusExitBtnEl.textContent = t("ppt.exitFocus");
			focusExitBtnEl.setAttribute("aria-label", t("ppt.exitFocusAria"));
			focusExitBtnEl.addEventListener("click", () => {
				this.toggleFocusMode(false);
			});

			this.focusFloatingBarEl.appendChild(this.focusPrevBtnEl);
			this.focusFloatingBarEl.appendChild(this.focusCounterEl);
			this.focusFloatingBarEl.appendChild(this.focusNextBtnEl);
			this.focusFloatingBarEl.appendChild(focusExitBtnEl);
			this.rootEl.appendChild(this.focusFloatingBarEl);
		} else {
			this.focusFloatingBarEl = null;
			this.focusPrevBtnEl = null;
			this.focusCounterEl = null;
			this.focusNextBtnEl = null;
		}

		init.containerEl.appendChild(this.rootEl);

		this.setThemeMode(init.themeMode);
		this.bindKeyboardNavigation();
		this.bindThumbnailRailScroll();
		this.observeViewportResize();

		if (total > 0) {
			this.goToSlide(this.currentSlideIndex, false);
			this.renderVisibleThumbnails();
		} else {
			this.slideCanvasEl.textContent = "No slides found in this presentation.";
			this.updateNavigationChrome();
		}
		this.updateFitScale();

		init.onOutlineChange?.(this.getOutline());
	}

	private getCurrentSlideModel(): PptSlideModel | null {
		return this.deck.slides[this.currentSlideIndex] ?? null;
	}

	getCurrentSlideIndex(): number {
		return this.currentSlideIndex;
	}

	isProgrammaticScrollLocked(): boolean {
		return Date.now() < this.programmaticLockUntil;
	}

	private bindKeyboardNavigation(): void {
		if (this.isEmbedSingle) {
			return;
		}
		const onKeyDown = (evt: KeyboardEvent): void => {
			if (this.destroyed) {
				return;
			}
			const target = evt.target as HTMLElement | null;
			if (
				target &&
				(target.tagName === "INPUT" ||
					target.tagName === "TEXTAREA" ||
					target.isContentEditable)
			) {
				return;
			}

			if (evt.key === "ArrowRight" || evt.key === "PageDown") {
				evt.preventDefault();
				this.stepSlide(1);
			} else if (evt.key === "ArrowLeft" || evt.key === "PageUp") {
				evt.preventDefault();
				this.stepSlide(-1);
			} else if (evt.key === "Home") {
				evt.preventDefault();
				this.goToSlide(this.minSlideIndex, true);
			} else if (evt.key === "End") {
				evt.preventDefault();
				this.goToSlide(this.maxSlideIndex, true);
			} else if (evt.key === "Escape" && this.focusMode) {
				evt.preventDefault();
				this.toggleFocusMode(false);
			} else if (!evt.ctrlKey && !evt.metaKey && !evt.altKey) {
				const lowerKey = evt.key.toLowerCase();
				if (lowerKey === "g" && this.slideInputEl && !this.focusMode) {
					evt.preventDefault();
					this.slideInputEl.focus();
					this.slideInputEl.select();
				} else if (lowerKey === "t" && !this.isEmbedSingle && !this.isEmbedRange) {
					evt.preventDefault();
					this.toggleThumbnailsRail();
				} else if (lowerKey === "f" && !this.isEmbedSingle && !this.isEmbedRange) {
					evt.preventDefault();
					this.toggleFocusMode();
				}
			}
		};
		this.keydownListener = onKeyDown;
		this.rootEl.addEventListener("keydown", onKeyDown);
	}

	private bindThumbnailRailScroll(): void {
		if (!this.railEl) {
			return;
		}
		const onScroll = (): void => {
			if (this.destroyed) {
				return;
			}
			// Thumbnail rail scrolling ONLY refreshes virtualized thumbnail slots;
			// it NEVER mutates `currentSlideIndex` (prevents Office Reader Issue #3 bounce).
			this.renderVisibleThumbnails();
		};
		this.railScrollListener = onScroll;
		this.railEl.addEventListener("scroll", onScroll, { passive: true });
	}

	private renderVisibleThumbnails(): void {
		if (!this.railEl || !this.railTrackEl || this.destroyed) {
			return;
		}
		const total = this.deck.slides.length;
		if (total === 0) {
			return;
		}

		const viewportHeight = this.railEl.clientHeight || 600;
		const scrollTop = this.railEl.scrollTop || 0;
		const firstVisible = Math.max(
			0,
			Math.floor(scrollTop / THUMB_SLOT_HEIGHT_PX) - THUMB_OVERSCAN
		);
		const lastVisible = Math.min(
			total - 1,
			Math.ceil((scrollTop + viewportHeight) / THUMB_SLOT_HEIGHT_PX) + THUMB_OVERSCAN
		);

		// Dispose off-screen thumbnails outside the virtualized window
		for (const [idx, entry] of Array.from(this.renderedThumbs.entries())) {
			if (idx < firstVisible || idx > lastVisible) {
				entry.dispose();
				entry.slotEl.remove();
				this.renderedThumbs.delete(idx);
			}
		}

		const doc = this.railEl.ownerDocument;
		const thumbScale = Math.min(144 / Math.max(1, this.deck.width), 82 / Math.max(1, this.deck.height));

		for (let idx = firstVisible; idx <= lastVisible; idx += 1) {
			const existing = this.renderedThumbs.get(idx);
			if (existing) {
				existing.slotEl.classList.toggle("is-active", idx === this.currentSlideIndex);
				continue;
			}

			const slide = this.deck.slides[idx];
			if (!slide) {
				continue;
			}

			const slotEl = doc.createElement("button");
			slotEl.type = "button";
			slotEl.classList.add("ne-ppt-thumb-item");
			if (idx === this.currentSlideIndex) {
				slotEl.classList.add("is-active");
			}
			slotEl.setAttribute("data-slide-index", String(idx));
			slotEl.setAttribute("aria-label", `Slide ${slide.slideNumber}: ${slide.title}`);
			slotEl.style.setProperty("--ne-thumb-y", `${idx * THUMB_SLOT_HEIGHT_PX}px`);

			const numBadge = doc.createElement("span");
			numBadge.classList.add("ne-ppt-thumb-num");
			numBadge.textContent = String(slide.slideNumber);

			const previewBox = doc.createElement("div");
			previewBox.classList.add("ne-ppt-thumb-preview", "ne-office-paper");
			previewBox.style.setProperty("--ne-thumb-scale", String(thumbScale));
			previewBox.style.setProperty("--ne-ppt-width", `${this.deck.width}px`);
			previewBox.style.setProperty("--ne-ppt-height", `${this.deck.height}px`);

			const rendered = this.deck.renderSlideElement(idx, doc);
			const scaledInner = doc.createElement("div");
			scaledInner.classList.add("ne-ppt-thumb-canvas");
			scaledInner.appendChild(rendered.element);
			previewBox.appendChild(scaledInner);

			slotEl.appendChild(numBadge);
			slotEl.appendChild(previewBox);

			slotEl.addEventListener("click", () => {
				this.goToSlide(idx, true);
			});

			this.railTrackEl.appendChild(slotEl);
			this.renderedThumbs.set(idx, { slotEl, dispose: rendered.dispose });
		}
	}

	private ensureActiveThumbnailVisible(): void {
		if (!this.railEl) {
			return;
		}
		const itemTop = this.currentSlideIndex * THUMB_SLOT_HEIGHT_PX;
		const itemBottom = itemTop + THUMB_SLOT_HEIGHT_PX;
		const viewTop = this.railEl.scrollTop;
		const viewHeight = this.railEl.clientHeight || 600;
		const viewBottom = viewTop + viewHeight;

		if (itemTop < viewTop) {
			this.railEl.scrollTop = itemTop;
		} else if (itemBottom > viewBottom) {
			this.railEl.scrollTop = Math.max(0, itemBottom - viewHeight);
		}
	}

	stepSlide(delta: number): void {
		const target = Math.max(
			this.minSlideIndex,
			Math.min(this.maxSlideIndex, this.currentSlideIndex + delta)
		);
		this.goToSlide(target, true);
	}

	goToSlide(slideIndex: number, programmatic = true): boolean {
		if (this.destroyed || this.deck.slides.length === 0) {
			return false;
		}
		const clamped = Math.max(this.minSlideIndex, Math.min(this.maxSlideIndex, slideIndex));
		this.currentSlideIndex = clamped;
		this.navVersion += 1;
		const currentVersion = this.navVersion;

		if (programmatic) {
			this.programmaticLockUntil = Date.now() + PROGRAMMATIC_LOCK_MS;
		}

		this.clearActiveSlideSearchMarks();
		if (this.activeSlideDispose) {
			this.activeSlideDispose();
			this.activeSlideDispose = null;
		}

		const doc = this.slideCanvasEl.ownerDocument;
		clearElement(this.slideCanvasEl);

		const rendered = this.deck.renderSlideElement(clamped, doc, (targetIdx) => {
			this.goToSlide(targetIdx, true);
		});

		// Guard against stale async completion during rapid navigation
		if (currentVersion !== this.navVersion || this.destroyed) {
			rendered.dispose();
			return false;
		}

		const slideModel = this.deck.slides[clamped];
		if (slideModel) {
			hydrateFallbackMathMarkers(
				rendered.element,
				slideModel.mathPlaceholders,
				this.enableMathClickCopy
			);
		}

		this.slideCanvasEl.appendChild(rendered.element);
		this.slideCanvasEl.setAttribute("data-active-slide", String(clamped + 1));
		this.activeSlideDispose = rendered.dispose;

		this.updateNavigationChrome();
		this.updateEquationsBar(slideModel ?? null);
		this.updateSpeakerNotesDrawer(slideModel ?? null);

		if (this.railEl) {
			this.ensureActiveThumbnailVisible();
			this.renderVisibleThumbnails();
		}

		return true;
	}

	private commitSlideInput(): void {
		if (!this.slideInputEl || this.destroyed || this.deck.slides.length === 0) {
			return;
		}
		const raw = this.slideInputEl.value.trim();
		if (!raw) {
			this.slideInputEl.value = String(this.currentSlideIndex + 1);
			return;
		}
		const parsed = Number(raw);
		if (!Number.isFinite(parsed)) {
			this.slideInputEl.value = String(this.currentSlideIndex + 1);
			return;
		}
		const minSlide = this.minSlideIndex + 1;
		const maxSlide = this.maxSlideIndex + 1;
		const clamped = Math.max(minSlide, Math.min(maxSlide, Math.trunc(parsed)));
		this.slideInputEl.value = String(clamped);
		if (clamped - 1 !== this.currentSlideIndex) {
			this.goToSlide(clamped - 1, true);
		}
	}

	private updateNavigationChrome(): void {
		const total = this.deck.slides.length;
		const slideNumber = total > 0 ? this.currentSlideIndex + 1 : 0;

		if (this.slideInputEl) {
			this.slideInputEl.value = String(slideNumber);
			this.slideInputEl.min = String(total > 0 ? this.minSlideIndex + 1 : 0);
			this.slideInputEl.max = String(total > 0 ? this.maxSlideIndex + 1 : 0);
			this.slideInputEl.disabled = total === 0;
		}

		if (this.counterTotalEl) {
			if (this.isEmbedRange && total > 0) {
				this.counterTotalEl.textContent = `/ ${total} (${this.minSlideIndex + 1}–${this.maxSlideIndex + 1})`;
			} else {
				this.counterTotalEl.textContent = `/ ${total}`;
			}
		}

		if (this.focusCounterEl) {
			this.focusCounterEl.textContent = `${slideNumber} / ${total}`;
		}

		const atStart = total === 0 || this.currentSlideIndex <= this.minSlideIndex;
		const atEnd = total === 0 || this.currentSlideIndex >= this.maxSlideIndex;
		if (this.prevBtnEl) {
			this.prevBtnEl.disabled = atStart;
		}
		if (this.nextBtnEl) {
			this.nextBtnEl.disabled = atEnd;
		}
		if (this.focusPrevBtnEl) {
			this.focusPrevBtnEl.disabled = atStart;
		}
		if (this.focusNextBtnEl) {
			this.focusNextBtnEl.disabled = atEnd;
		}
	}

	private updateEquationsBar(slide: PptSlideModel | null): void {
		clearElement(this.equationsListEl);
		if (!this.equationsBarVisible || !slide || slide.equations.length === 0) {
			this.equationsBarEl.classList.add("ne-ppt-hidden");
			return;
		}

		this.equationsBarEl.classList.remove("ne-ppt-hidden");
		const doc = this.equationsListEl.ownerDocument;
		for (let i = 0; i < slide.equations.length; i += 1) {
			const eq = slide.equations[i];
			if (!eq) {
				continue;
			}
			const chipWrap = doc.createElement("div");
			chipWrap.classList.add("ne-ppt-equation-chip");
			const widget = createMathWidget({
				latex: eq.latex,
				display: false,
				enableClickCopy: this.enableMathClickCopy,
				tooltipText: "Click to copy LaTeX",
			});
			chipWrap.appendChild(widget);
			this.equationsListEl.appendChild(chipWrap);
		}
	}

	private updateSpeakerNotesDrawer(slide: PptSlideModel | null): void {
		clearElement(this.notesBodyEl);
		const notes = slide?.speakerNotes?.trim() ?? "";

		if (!notes) {
			const emptyEl = this.notesBodyEl.ownerDocument.createElement("p");
			emptyEl.classList.add("ne-ppt-notes-empty");
			emptyEl.textContent = t("ppt.noSpeakerNotes");
			this.notesBodyEl.appendChild(emptyEl);
			this.notesCopyBtnEl.disabled = true;
		} else {
			for (const line of notes.split("\n")) {
				const p = this.notesBodyEl.ownerDocument.createElement("p");
				p.textContent = line;
				this.notesBodyEl.appendChild(p);
			}
			this.notesCopyBtnEl.disabled = false;
		}

		this.notesDrawerEl.classList.toggle("ne-ppt-hidden", !this.speakerNotesVisible);
	}

	getOutline(): DocumentOutlineItem[] {
		return this.outline.map((item) => ({ ...item }));
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		if (this.destroyed) {
			return false;
		}
		if (target.kind === "slide") {
			return this.goToSlide(target.slide - 1, true);
		}
		if (target.kind === "slide-range") {
			return this.goToSlide(target.startSlide - 1, true);
		}
		return false;
	}

	private clearActiveSlideSearchMarks(): void {
		const parents = new Set<Node>();
		for (const mark of this.activeSearchMarks) {
			const parent = mark.parentNode;
			if (!parent) {
				continue;
			}
			parent.replaceChild(
				mark.ownerDocument.createTextNode(mark.textContent ?? ""),
				mark
			);
			parents.add(parent);
		}
		for (const parent of parents) {
			parent.normalize();
		}
		this.activeSearchMarks = [];
	}

	private highlightTextInContainer(container: HTMLElement, query: string): void {
		const needle = query.toLowerCase();
		const doc = container.ownerDocument;
		const walker = doc.createTreeWalker(container, NodeFilter.SHOW_TEXT);
		const matchingNodes: Text[] = [];
		let node = walker.nextNode();
		while (node) {
			const parent = node.parentElement;
			if (
				parent &&
				!parent.closest("style, script, math") &&
				(node.nodeValue ?? "").toLowerCase().includes(needle)
			) {
				matchingNodes.push(node as Text);
			}
			node = walker.nextNode();
		}

		for (const textNode of matchingNodes) {
			const text = textNode.nodeValue ?? "";
			const lower = text.toLowerCase();
			let from = 0;
			let pos = lower.indexOf(needle, from);
			if (pos < 0) {
				continue;
			}
			const frag = doc.createDocumentFragment();
			while (pos >= 0) {
				if (pos > from) {
					frag.appendChild(doc.createTextNode(text.slice(from, pos)));
				}
				const mark = doc.createElement("mark");
				mark.classList.add("ne-ppt-search-hit");
				mark.textContent = text.slice(pos, pos + query.length);
				frag.appendChild(mark);
				this.activeSearchMarks.push(mark);
				from = pos + query.length;
				pos = lower.indexOf(needle, from);
			}
			if (from < text.length) {
				frag.appendChild(doc.createTextNode(text.slice(from)));
			}
			textNode.parentNode?.replaceChild(frag, textNode);
		}
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.destroyed) {
			return [];
		}

		const needle = trimmed.toLowerCase();
		const hits: InternalPptSearchHit[] = [];

		for (const slide of this.deck.slides) {
			if (slide.index < this.minSlideIndex || slide.index > this.maxSlideIndex) {
				continue;
			}

			const bodyLower = slide.bodyText.toLowerCase();
			let pos = bodyLower.indexOf(needle);
			while (pos >= 0) {
				const start = Math.max(0, pos - 30);
				const end = Math.min(slide.bodyText.length, pos + trimmed.length + 30);
				const snippet = slide.bodyText.slice(start, end).replace(/\s+/g, " ").trim();
				const idx = hits.length;
				hits.push({
					slideIndex: slide.index,
					inSpeakerNotes: false,
					query: trimmed,
					match: {
						id: `ppt-match-${idx}`,
						index: idx,
						locationLabel: `Slide ${slide.slideNumber}`,
						subpath: `#slide=${slide.slideNumber}`,
						snippet,
					},
				});
				pos = bodyLower.indexOf(needle, pos + trimmed.length);
			}

			const notesLower = slide.speakerNotes.toLowerCase();
			let notesPos = notesLower.indexOf(needle);
			while (notesPos >= 0) {
				const start = Math.max(0, notesPos - 30);
				const end = Math.min(slide.speakerNotes.length, notesPos + trimmed.length + 30);
				const snippet = slide.speakerNotes.slice(start, end).replace(/\s+/g, " ").trim();
				const idx = hits.length;
				hits.push({
					slideIndex: slide.index,
					inSpeakerNotes: true,
					query: trimmed,
					match: {
						id: `ppt-match-${idx}`,
						index: idx,
						locationLabel: `Slide ${slide.slideNumber} (notes)`,
						subpath: `#slide=${slide.slideNumber}`,
						snippet,
					},
				});
				notesPos = notesLower.indexOf(needle, notesPos + trimmed.length);
			}
		}

		this.searchHits = hits;
		return hits.map((h) => h.match);
	}

	highlightMatch(matchIndex: number): void {
		const hit = this.searchHits[matchIndex];
		if (!hit || this.destroyed) {
			return;
		}
		this.goToSlide(hit.slideIndex, true);
		if (hit.inSpeakerNotes) {
			this.toggleSpeakerNotes(true);
			this.highlightTextInContainer(this.notesBodyEl, hit.query);
		} else {
			this.highlightTextInContainer(this.slideCanvasEl, hit.query);
		}
	}

	clearSearch(): void {
		this.clearActiveSlideSearchMarks();
		this.searchHits = [];
	}

	private observeViewportResize(): void {
		if (typeof ResizeObserver === "undefined") {
			return;
		}
		this.resizeObserver = new ResizeObserver(() => {
			this.updateFitScale();
		});
		this.resizeObserver.observe(this.slideViewportEl);
	}

	private updateFitScale(): void {
		const availW = Math.max(0, this.slideViewportEl.clientWidth - 20);
		const availH = Math.max(0, this.slideViewportEl.clientHeight - 20);
		const deckW = Math.max(1, this.deck.width);
		const deckH = Math.max(1, this.deck.height);
		if (!this.isEmbedSingle && !this.isEmbedRange && availW > 0 && availH > 0) {
			this.fitScale = Math.min(1, availW / deckW, availH / deckH);
		} else if (availW > 0) {
			this.fitScale = Math.min(1, availW / deckW);
		} else {
			this.fitScale = 1;
		}
		this.applyEffectiveScale();
	}

	private applyEffectiveScale(): void {
		const effective = Math.max(0.1, Number((this.fitScale * this.zoom).toFixed(4)));
		this.slideFrameEl.style.setProperty("--ne-ppt-effective-scale", String(effective));
	}

	setZoom(scale: number): void {
		const clamped = Math.min(3, Math.max(0.5, Number(scale.toFixed(2))));
		this.zoom = clamped;
		this.applyEffectiveScale();
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
		this.rootEl.setAttribute("data-theme-mode", mode);
	}

	private scheduleFitScale(): void {
		this.updateFitScale();
		const win =
			this.rootEl.ownerDocument.defaultView ??
			(typeof window !== "undefined" ? window : null);
		if (win && typeof win.requestAnimationFrame === "function") {
			win.requestAnimationFrame(() => {
				if (!this.destroyed) {
					this.updateFitScale();
				}
			});
		}
	}

	toggleThumbnailsRail(visible?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange || !this.railEl) {
			return;
		}
		const next = visible ?? !this.railVisible;
		this.railVisible = next;
		this.railEl.classList.toggle("ne-ppt-hidden", !next);
		this.railToggleBtnEl?.classList.toggle("is-active", next);
		this.railToggleBtnEl?.setAttribute("aria-pressed", String(next));
		if (next) {
			this.ensureActiveThumbnailVisible();
			this.renderVisibleThumbnails();
		}
		this.scheduleFitScale();
	}

	toggleEquationsBar(visible?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange) {
			return;
		}
		const next = visible ?? !this.equationsBarVisible;
		this.equationsBarVisible = next;
		this.equationsToggleBtnEl?.classList.toggle("is-active", next);
		this.equationsToggleBtnEl?.setAttribute("aria-pressed", String(next));
		this.updateEquationsBar(this.getCurrentSlideModel());
		this.scheduleFitScale();
	}

	toggleFocusMode(enabled?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange) {
			return;
		}
		const next = enabled ?? !this.focusMode;
		this.focusMode = next;
		this.rootEl.classList.toggle("ne-ppt-focus-mode", next);

		if (next) {
			const ancestor = this.rootEl.closest<HTMLElement>(
				".ne-office-viewer, .ne-office-view, .workspace-leaf-content"
			);
			if (this.focusAncestorEl && this.focusAncestorEl !== ancestor) {
				this.focusAncestorEl.classList.remove("ne-ppt-focus-mode");
			}
			this.focusAncestorEl = ancestor;
			this.focusAncestorEl?.classList.add("ne-ppt-focus-mode");
		} else {
			this.focusAncestorEl?.classList.remove("ne-ppt-focus-mode");
			this.focusAncestorEl = null;
		}

		this.focusFloatingBarEl?.classList.toggle("ne-ppt-hidden", !next);
		this.focusToggleBtnEl?.classList.toggle("is-active", next);
		this.focusToggleBtnEl?.setAttribute("aria-pressed", String(next));

		if (next) {
			try {
				this.rootEl.focus({ preventScroll: true });
			} catch {
				this.rootEl.focus();
			}
		}

		this.scheduleFitScale();
	}

	isThumbnailsRailVisible(): boolean {
		return this.railVisible;
	}

	isEquationsBarVisible(): boolean {
		return this.equationsBarVisible;
	}

	isFocusMode(): boolean {
		return this.focusMode;
	}

	toggleSpeakerNotes(visible: boolean): void {
		this.speakerNotesVisible = visible;
		this.notesDrawerEl.classList.toggle("ne-ppt-hidden", !visible);
		const toggleBtn = this.notesToggleBtnEl ?? this.rootEl.querySelector(".ne-ppt-notes-toggle-btn");
		toggleBtn?.classList.toggle("is-active", visible);
		toggleBtn?.setAttribute("aria-pressed", String(visible));
		this.scheduleFitScale();
	}

	toMarkdown(): string {
		const sections: string[] = [];
		for (const slide of this.deck.slides) {
			if (slide.index < this.minSlideIndex || slide.index > this.maxSlideIndex) {
				continue;
			}
			const lines: string[] = [`## Slide ${slide.slideNumber}: ${slide.title}`];
			if (slide.bodyText) {
				lines.push("", slide.bodyText);
			}
			if (slide.equations.length > 0) {
				lines.push("");
				for (const eq of slide.equations) {
					lines.push(`$$\n${eq.latex}\n$$`);
				}
			}
			if (slide.speakerNotes) {
				const quoted = slide.speakerNotes
					.split("\n")
					.map((line) => `> ${line}`)
					.join("\n");
				lines.push("", "> **Speaker notes:**", quoted);
			}
			sections.push(lines.join("\n"));
		}
		return sections.join("\n\n---\n\n");
	}

	destroy(): void {
		if (this.destroyed) {
			return;
		}
		this.destroyed = true;
		this.focusMode = false;
		this.rootEl.classList.remove("ne-ppt-focus-mode");
		if (this.focusAncestorEl) {
			this.focusAncestorEl.classList.remove("ne-ppt-focus-mode");
			this.focusAncestorEl = null;
		}
		this.clearSearch();

		if (this.keydownListener) {
			this.rootEl.removeEventListener("keydown", this.keydownListener);
			this.keydownListener = null;
		}
		if (this.railEl && this.railScrollListener) {
			this.railEl.removeEventListener("scroll", this.railScrollListener);
			this.railScrollListener = null;
		}
		if (this.resizeObserver) {
			this.resizeObserver.disconnect();
			this.resizeObserver = null;
		}

		if (this.activeSlideDispose) {
			this.activeSlideDispose();
			this.activeSlideDispose = null;
		}
		for (const thumb of this.renderedThumbs.values()) {
			thumb.dispose();
		}
		this.renderedThumbs.clear();
		this.deck.disposeDeck();
		this.rootEl.remove();
	}
}
