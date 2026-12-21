import type { HwpDocument } from "@rhwp/core";
import * as obsidian from "obsidian";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	FAMILY_EXTENSIONS,
	PasswordRequiredError,
	UnsupportedStructureError,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRenderContext,
	type FormatRendererAdapter,
	type FormatRendererCapabilities,
	type FormatRenderSession,
	type IndexedDocumentRecord,
	type IndexedDocumentSection,
	type OfficeExtension,
	type SanitizationReport,
	type ViewerThemeMode,
	type WordLayoutMode,
} from "../../contracts/types";
import { formatLatexForClipboard } from "../../core/math";
import { t } from "../../i18n";
import {
	extractEquationsByPage,
	isHwpDistributionDocument,
	type HwpExtractedEquation,
} from "./equation-extractor";
import {
	buildHwpOutline,
	extractHwpMarkdownFromDocument,
	extractHwpSearchSectionsFromDocument,
	getHwpPageDimensions,
	mountSanitizedHwpSvg,
	renderReflowedHwpPageHtml,
	type HwpPageDimensions,
} from "./hwp-content";
import { ensureRhwpInitialized } from "./rhwp-loader";

const PAGE_RANGE_SUBPATH_PATTERN = /^#?page\s*=\s*(\d+)\s*-\s*(\d+)$/i;
const PAGE_SINGLE_SUBPATH_PATTERN = /^#?page\s*=\s*(\d+)$/i;
const INITIAL_EAGER_PAGES_AHEAD = 2;
const COPIED_CHIP_DURATION_MS = 1500;

interface ObsidianNoticeRuntime {
	Notice?: new (message: string) => unknown;
}

interface InternalHwpSearchMatch {
	match: DocumentSearchMatch;
	pageIndex: number;
	occurrenceInPage: number;
}

type HwpZoomFitMode = "custom" | "fit-width" | "fit-page";

function getErrorMessage(error: unknown): string {
	if (error instanceof Error) {
		return error.message;
	}
	return typeof error === "string" ? error : String(error);
}

/**
 * Maps raw `@rhwp/core` constructor / `openWithPassword` exceptions into typed NeOfficeViewer errors.
 */
export function mapRhwpOpenError(error: unknown, hasPassword: boolean): Error {
	if (
		error instanceof PasswordRequiredError ||
		error instanceof UnsupportedStructureError ||
		error instanceof CorruptedDocumentError
	) {
		return error;
	}

	const message = getErrorMessage(error);
	const isIncorrectPassword =
		/비밀번호가\s*일치하지|wrong\s*password|invalid\s*password|incorrect\s*password/i.test(
			message
		);
	if (isIncorrectPassword) {
		return new PasswordRequiredError("hwp", "incorrect", message);
	}

	const isUnsupportedCrypto =
		/(?:지원하지\s*않.*(?:암호|drm)|unsupported.*encrypt|drm\s*문서|drm\s*protected)/i.test(
			message
		);
	if (isUnsupportedCrypto) {
		return new UnsupportedStructureError(message, "hwp", "unsupported-encryption");
	}

	const isPasswordRequired =
		/비밀번호가\s*필요|비밀번호|암호\s*문서|암호\s*오류|password\s*required|encrypted/i.test(
			message
		);
	if (isPasswordRequired) {
		return new PasswordRequiredError("hwp", hasPassword ? "incorrect" : "missing", message);
	}

	return new CorruptedDocumentError(message || "Failed to parse HWP/HWPX document.", "hwp", error);
}

async function openRhwpDocument(bytes: Uint8Array, password?: string): Promise<HwpDocument> {
	const rhwp = await ensureRhwpInitialized();
	const hasPassword = password !== undefined && password.length > 0;
	try {
		if (hasPassword) {
			return rhwp.HwpDocument.openWithPassword(bytes, password);
		}
		return new rhwp.HwpDocument(bytes);
	} catch (error) {
		throw mapRhwpOpenError(error, hasPassword);
	}
}

function clampPageIndex(pageOneBased: number, pageCount: number): number {
	if (pageCount <= 0) {
		return 0;
	}
	return Math.min(pageCount - 1, Math.max(0, pageOneBased - 1));
}

function normalizeSlug(text: string): string {
	return text
		.trim()
		.toLowerCase()
		.replace(/[^\p{L}\p{N}\s-]/gu, "")
		.replace(/\s+/g, "-")
		.replace(/-+/g, "-")
		.replace(/^-|-$/g, "");
}

/**
 * Resolves an `EmbedSubpathTarget` (including `#page=2` and `#page=1-3` ranges) into 0-based page indices.
 */
export function resolveHwpTargetPages(
	target: EmbedSubpathTarget | undefined,
	pageCount: number,
	outline: readonly DocumentOutlineItem[]
): number[] {
	if (pageCount <= 0 || !target || target.kind === "none") {
		return [];
	}

	if (target.kind === "page") {
		return [clampPageIndex(target.page, pageCount)];
	}

	const rawCandidates = [target.kind === "heading" ? target.heading : "", target.raw ?? ""];
	for (const candidate of rawCandidates) {
		const trimmed = candidate.trim();
		if (!trimmed) {
			continue;
		}
		const rangeMatch = PAGE_RANGE_SUBPATH_PATTERN.exec(trimmed);
		if (rangeMatch) {
			const first = Number.parseInt(rangeMatch[1] ?? "0", 10);
			const second = Number.parseInt(rangeMatch[2] ?? "0", 10);
			if (first >= 1 && second >= 1) {
				const startIdx = clampPageIndex(Math.min(first, second), pageCount);
				const endIdx = clampPageIndex(Math.max(first, second), pageCount);
				const pages: number[] = [];
				for (let p = startIdx; p <= endIdx; p += 1) {
					pages.push(p);
				}
				return pages;
			}
		}

		const singleMatch = PAGE_SINGLE_SUBPATH_PATTERN.exec(trimmed);
		if (singleMatch) {
			const pageNum = Number.parseInt(singleMatch[1] ?? "0", 10);
			if (pageNum >= 1) {
				return [clampPageIndex(pageNum, pageCount)];
			}
		}
	}

	if (target.kind === "heading") {
		const needle = target.heading.trim().toLowerCase();
		const needleSlug = normalizeSlug(target.heading);
		const matched = outline.find((item) => {
			if (item.id.toLowerCase() === needle) {
				return true;
			}
			const titleLower = item.title.toLowerCase();
			if (titleLower === needle || titleLower.includes(needle)) {
				return true;
			}
			return needleSlug.length > 0 && normalizeSlug(item.title) === needleSlug;
		});
		if (matched?.target?.kind === "page") {
			return [clampPageIndex(matched.target.page, pageCount)];
		}
	}

	return [];
}

async function copyTextToClipboard(text: string): Promise<boolean> {
	if (
		typeof navigator === "undefined" ||
		!navigator.clipboard ||
		typeof navigator.clipboard.writeText !== "function"
	) {
		return false;
	}
	try {
		await navigator.clipboard.writeText(text);
		return true;
	} catch {
		return false;
	}
}

function showLatexCopiedNotice(): void {
	const runtime = obsidian as unknown as ObsidianNoticeRuntime;
	if (typeof runtime.Notice === "function") {
		try {
			new runtime.Notice(t("toast.latexCopied"));
		} catch {
			// Ignore Notice failures in test/detached environments.
		}
	}
}

function safeScrollIntoView(el: HTMLElement): void {
	if (typeof el.scrollIntoView === "function") {
		try {
			el.scrollIntoView({ behavior: "smooth", block: "center" });
		} catch {
			// Ignore JSDOM or detached scrollIntoView errors.
		}
	}
}

function buildSnippet(text: string, matchStart: number, matchLen: number): string {
	const radius = 36;
	const start = Math.max(0, matchStart - radius);
	const end = Math.min(text.length, matchStart + matchLen + radius);
	const prefix = start > 0 ? "…" : "";
	const suffix = end < text.length ? "…" : "";
	return `${prefix}${text.slice(start, end).replace(/\s+/g, " ").trim()}${suffix}`;
}

function createEquationChipBar(
	ownerDoc: Document,
	equations: readonly HwpExtractedEquation[],
	enableClickCopy: boolean,
	activeTimers: Set<number>
): HTMLElement {
	const barEl = ownerDoc.createElement("div");
	barEl.className = "ne-hwp-equation-bar";
	barEl.setAttribute("role", "region");
	barEl.setAttribute("aria-label", "Page equations (LaTeX)");

	const titleEl = ownerDoc.createElement("span");
	titleEl.className = "ne-hwp-equation-bar-title";
	titleEl.textContent = "Page equations (LaTeX)";
	barEl.appendChild(titleEl);

	const listEl = ownerDoc.createElement("div");
	listEl.className = "ne-hwp-equation-chips";
	barEl.appendChild(listEl);

	for (let i = 0; i < equations.length; i += 1) {
		const eq = equations[i];
		if (!eq) {
			continue;
		}
		const chipEl = ownerDoc.createElement("button");
		chipEl.type = "button";
		chipEl.className = "ne-hwp-equation-chip";
		chipEl.setAttribute("data-equation-id", eq.id);
		chipEl.setAttribute("data-latex", eq.latex);
		chipEl.setAttribute("data-script", eq.script);
		chipEl.setAttribute("data-display", eq.display ? "true" : "false");

		const formattedClipboard = formatLatexForClipboard(eq.latex, eq.display);
		chipEl.setAttribute("aria-label", `Copy LaTeX: ${eq.latex}`);
		chipEl.setAttribute("title", enableClickCopy ? `Click to copy ${formattedClipboard}` : eq.latex);

		const codeEl = ownerDoc.createElement("code");
		codeEl.className = "ne-hwp-equation-chip-code";
		codeEl.textContent = eq.latex;
		chipEl.appendChild(codeEl);

		if (enableClickCopy) {
			const badgeEl = ownerDoc.createElement("span");
			badgeEl.className = "ne-hwp-equation-chip-action";
			badgeEl.textContent = "Copy";
			chipEl.appendChild(badgeEl);

			const onCopy = async (): Promise<void> => {
				const copied = await copyTextToClipboard(formattedClipboard);
				if (!copied) {
					return;
				}
				chipEl.classList.add("is-copied");
				badgeEl.textContent = "Copied";
				showLatexCopiedNotice();
				const hostWin = ownerDoc.defaultView ?? window;
				const timerId = hostWin.setTimeout(() => {
					activeTimers.delete(timerId);
					chipEl.classList.remove("is-copied");
					badgeEl.textContent = "Copy";
				}, COPIED_CHIP_DURATION_MS);
				activeTimers.add(timerId);
			};

			chipEl.addEventListener("click", (evt: Event) => {
				evt.stopPropagation();
				void onCopy();
			});
		} else {
			chipEl.disabled = true;
		}

		listEl.appendChild(chipEl);
	}

	return barEl;
}

function unwrapSearchMarks(rootEl: HTMLElement): void {
	const marks = Array.from(rootEl.querySelectorAll("mark.ne-hwp-search-mark"));
	for (const mark of marks) {
		const parent = mark.parentNode;
		if (!parent) {
			continue;
		}
		parent.replaceChild(rootEl.ownerDocument.createTextNode(mark.textContent ?? ""), mark);
		parent.normalize();
	}
}

function highlightTextMatchesInElement(
	containerEl: HTMLElement,
	queryLower: string,
	activeOccurrenceIndex: number | null
): HTMLElement | null {
	const ownerDoc = containerEl.ownerDocument;
	const textNodes: Text[] = [];
	const walker = ownerDoc.createTreeWalker(containerEl, NodeFilter.SHOW_TEXT);
	let current = walker.nextNode();
	while (current) {
		const parentEl = current.parentElement;
		if (
			parentEl &&
			!parentEl.closest(".ne-math-widget") &&
			!parentEl.closest(".ne-hwp-equation-bar") &&
			current.nodeValue &&
			current.nodeValue.trim().length > 0
		) {
			textNodes.push(current as Text);
		}
		current = walker.nextNode();
	}

	let occurrence = 0;
	let activeMarkEl: HTMLElement | null = null;
	const queryLen = queryLower.length;

	for (const textNode of textNodes) {
		const raw = textNode.nodeValue ?? "";
		const lower = raw.toLowerCase();
		let searchFrom = 0;
		let hitPos = lower.indexOf(queryLower, searchFrom);
		if (hitPos < 0) {
			continue;
		}

		const fragment = ownerDoc.createDocumentFragment();
		while (hitPos >= 0) {
			if (hitPos > searchFrom) {
				fragment.appendChild(ownerDoc.createTextNode(raw.slice(searchFrom, hitPos)));
			}
			const markEl = ownerDoc.createElement("mark");
			markEl.className = "ne-hwp-search-mark";
			if (activeOccurrenceIndex !== null && occurrence === activeOccurrenceIndex) {
				markEl.classList.add("is-active");
				activeMarkEl = markEl;
			}
			markEl.textContent = raw.slice(hitPos, hitPos + queryLen);
			fragment.appendChild(markEl);

			occurrence += 1;
			searchFrom = hitPos + queryLen;
			hitPos = lower.indexOf(queryLower, searchFrom);
		}
		if (searchFrom < raw.length) {
			fragment.appendChild(ownerDoc.createTextNode(raw.slice(searchFrom)));
		}
		textNode.parentNode?.replaceChild(fragment, textNode);
	}

	return activeMarkEl;
}

class HwpViewerSession implements FormatRenderSession {
	readonly family = "hwp" as const;
	readonly sanitizationReport: SanitizationReport;

	private doc: HwpDocument | null;
	private disposed = false;
	private readonly ownerDoc: Document;
	private readonly containerEl: HTMLElement;
	private readonly rootEl: HTMLElement;
	private readonly pagesHostEl: HTMLElement;
	private readonly pageInputEl: HTMLInputElement | null;
	private readonly pageTotalEl: HTMLElement | null;
	private readonly prevBtnEl: HTMLButtonElement | null;
	private readonly nextBtnEl: HTMLButtonElement | null;
	private readonly zoomLabelEl: HTMLElement | null;
	private readonly fitWidthBtnEl: HTMLButtonElement | null;
	private readonly fitPageBtnEl: HTMLButtonElement | null;

	private readonly pageCount: number;
	private readonly pageDimensions: readonly HwpPageDimensions[];
	private readonly equationsByPage: ReadonlyMap<number, readonly HwpExtractedEquation[]>;
	private readonly outline: readonly DocumentOutlineItem[];
	private readonly enableMathClickCopy: boolean;
	private readonly isEmbed: boolean;
	private readonly embedPageIndices: readonly number[];
	private readonly onSanitizationReport?: (report: SanitizationReport) => void;

	private layoutMode: WordLayoutMode;
	private themeMode: ViewerThemeMode;
	private zoom = 1;
	private zoomFitMode: HwpZoomFitMode = "fit-width";
	private currentPageIndex = 0;

	private readonly pageSlots = new Map<number, HTMLElement>();
	private readonly renderedPages = new Set<number>();
	private observer: IntersectionObserver | null = null;
	private readonly activeTimers = new Set<number>();

	private cachedSearchSections: IndexedDocumentSection[] | null = null;
	private activeSearchQuery = "";
	private searchMatches: InternalHwpSearchMatch[] = [];

	constructor(options: {
		doc: HwpDocument;
		context: FormatRenderContext;
		equationsByPage: Map<number, HwpExtractedEquation[]>;
		outline: DocumentOutlineItem[];
		isDistribution: boolean;
		isEmbed: boolean;
		embedPageIndices: number[];
	}) {
		this.doc = options.doc;
		this.containerEl = options.context.containerEl;
		this.ownerDoc = this.containerEl.ownerDocument;
		this.sanitizationReport = createEmptySanitizationReport();
		this.onSanitizationReport = options.context.onSanitizationReport;
		this.enableMathClickCopy = options.context.enableMathClickCopy;
		this.isEmbed = options.isEmbed;
		this.embedPageIndices = options.embedPageIndices;

		this.pageCount = Math.max(0, options.doc.pageCount());
		this.equationsByPage = options.equationsByPage;
		this.outline = options.outline;
		this.layoutMode = options.isEmbed ? "page" : options.context.wordLayout;
		this.themeMode = options.context.themeMode;

		const dims: HwpPageDimensions[] = [];
		for (let p = 0; p < this.pageCount; p += 1) {
			dims.push(getHwpPageDimensions(options.doc, p));
		}
		this.pageDimensions = dims;

		this.containerEl.replaceChildren();
		this.rootEl = this.ownerDoc.createElement("div");
		this.rootEl.className = this.isEmbed ? "ne-hwp-root ne-hwp-embed" : "ne-hwp-root";
		this.rootEl.setAttribute("data-hwp-page-count", String(this.pageCount));
		this.rootEl.setAttribute("data-hwp-layout", this.layoutMode);
		if (options.isDistribution) {
			this.rootEl.setAttribute("data-hwp-distribution", "true");
		}
		this.containerEl.appendChild(this.rootEl);

		if (!this.isEmbed) {
			const bar = this.buildControlsBar(options.context.extension, options.isDistribution);
			this.rootEl.appendChild(bar.barEl);
			this.pageInputEl = bar.pageInputEl;
			this.pageTotalEl = bar.pageTotalEl;
			this.prevBtnEl = bar.prevBtnEl;
			this.nextBtnEl = bar.nextBtnEl;
			this.zoomLabelEl = bar.zoomLabelEl;
			this.fitWidthBtnEl = bar.fitWidthBtnEl;
			this.fitPageBtnEl = bar.fitPageBtnEl;
		} else {
			this.pageInputEl = null;
			this.pageTotalEl = null;
			this.prevBtnEl = null;
			this.nextBtnEl = null;
			this.zoomLabelEl = null;
			this.fitWidthBtnEl = null;
			this.fitPageBtnEl = null;
		}

		this.pagesHostEl = this.ownerDoc.createElement("div");
		this.pagesHostEl.className = "ne-hwp-pages";
		this.rootEl.appendChild(this.pagesHostEl);

		this.applyThemeClass();
		this.applyZoomStyles();

		const initialPages = resolveHwpTargetPages(
			options.context.initialTarget,
			this.pageCount,
			this.outline
		);
		this.currentPageIndex = initialPages[0] ?? 0;

		this.rebuildLayout();
		this.updateControlsState();
	}

	private buildControlsBar(
		extension: OfficeExtension,
		isDistribution: boolean
	): {
		barEl: HTMLElement;
		pageInputEl: HTMLInputElement;
		pageTotalEl: HTMLElement;
		prevBtnEl: HTMLButtonElement;
		nextBtnEl: HTMLButtonElement;
		zoomLabelEl: HTMLElement;
		fitWidthBtnEl: HTMLButtonElement;
		fitPageBtnEl: HTMLButtonElement;
	} {
		const barEl = this.ownerDoc.createElement("div");
		barEl.className = "ne-hwp-subbar";

		// Page navigation group
		const navGroup = this.ownerDoc.createElement("div");
		navGroup.className = "ne-hwp-subbar-group";

		const prevBtnEl = this.ownerDoc.createElement("button");
		prevBtnEl.type = "button";
		prevBtnEl.className = "ne-office-btn ne-hwp-nav-btn";
		prevBtnEl.textContent = "Prev";
		prevBtnEl.setAttribute("aria-label", "Previous page");
		prevBtnEl.addEventListener("click", () => {
			if (this.currentPageIndex > 0) {
				this.jumpToPage(this.currentPageIndex - 1);
			}
		});
		navGroup.appendChild(prevBtnEl);

		const pagePrefix = this.ownerDoc.createElement("span");
		pagePrefix.className = "ne-hwp-page-label";
		pagePrefix.textContent = "Page";
		navGroup.appendChild(pagePrefix);

		const pageInputEl = this.ownerDoc.createElement("input");
		pageInputEl.type = "number";
		pageInputEl.className = "ne-hwp-page-input";
		pageInputEl.min = "1";
		pageInputEl.max = String(Math.max(1, this.pageCount));
		pageInputEl.value = "1";
		pageInputEl.setAttribute("aria-label", "Page number");
		pageInputEl.addEventListener("change", () => {
			const parsed = Number.parseInt(pageInputEl.value, 10);
			if (Number.isFinite(parsed) && parsed >= 1 && this.pageCount > 0) {
				this.jumpToPage(clampPageIndex(parsed, this.pageCount));
			} else {
				pageInputEl.value = String(this.currentPageIndex + 1);
			}
		});
		navGroup.appendChild(pageInputEl);

		const pageTotalEl = this.ownerDoc.createElement("span");
		pageTotalEl.className = "ne-hwp-page-total";
		pageTotalEl.textContent = `/ ${this.pageCount}`;
		navGroup.appendChild(pageTotalEl);

		const nextBtnEl = this.ownerDoc.createElement("button");
		nextBtnEl.type = "button";
		nextBtnEl.className = "ne-office-btn ne-hwp-nav-btn";
		nextBtnEl.textContent = "Next";
		nextBtnEl.setAttribute("aria-label", "Next page");
		nextBtnEl.addEventListener("click", () => {
			if (this.currentPageIndex + 1 < this.pageCount) {
				this.jumpToPage(this.currentPageIndex + 1);
			}
		});
		navGroup.appendChild(nextBtnEl);

		barEl.appendChild(navGroup);

		// Fit & zoom group
		const zoomGroup = this.ownerDoc.createElement("div");
		zoomGroup.className = "ne-hwp-subbar-group";

		const fitWidthBtnEl = this.ownerDoc.createElement("button");
		fitWidthBtnEl.type = "button";
		fitWidthBtnEl.className = "ne-office-btn ne-hwp-fit-btn is-active";
		fitWidthBtnEl.textContent = "Fit width";
		fitWidthBtnEl.addEventListener("click", () => {
			this.zoomFitMode = "fit-width";
			this.zoom = 1;
			this.applyZoomStyles();
			this.updateControlsState();
		});
		zoomGroup.appendChild(fitWidthBtnEl);

		const fitPageBtnEl = this.ownerDoc.createElement("button");
		fitPageBtnEl.type = "button";
		fitPageBtnEl.className = "ne-office-btn ne-hwp-fit-btn";
		fitPageBtnEl.textContent = "Fit page";
		fitPageBtnEl.addEventListener("click", () => {
			this.zoomFitMode = "fit-page";
			this.zoom = 1;
			this.applyZoomStyles();
			this.updateControlsState();
		});
		zoomGroup.appendChild(fitPageBtnEl);

		const zoomLabelEl = this.ownerDoc.createElement("span");
		zoomLabelEl.className = "ne-hwp-zoom-badge";
		zoomLabelEl.textContent = "100%";
		zoomGroup.appendChild(zoomLabelEl);

		const formatBadge = this.ownerDoc.createElement("span");
		formatBadge.className = "ne-hwp-meta-badge";
		formatBadge.textContent = extension.toUpperCase();
		zoomGroup.appendChild(formatBadge);

		if (isDistribution) {
			const distBadge = this.ownerDoc.createElement("span");
			distBadge.className = "ne-hwp-meta-badge ne-hwp-meta-badge--distribution";
			distBadge.textContent = "Distribution document";
			zoomGroup.appendChild(distBadge);
		}

		barEl.appendChild(zoomGroup);

		return {
			barEl,
			pageInputEl,
			pageTotalEl,
			prevBtnEl,
			nextBtnEl,
			zoomLabelEl,
			fitWidthBtnEl,
			fitPageBtnEl,
		};
	}

	private getDisplayedPageIndices(): number[] {
		if (this.isEmbed && this.embedPageIndices.length > 0) {
			return [...this.embedPageIndices];
		}
		if (this.isEmbed) {
			return this.pageCount > 0 ? [0] : [];
		}
		return Array.from({ length: this.pageCount }, (_unused, idx) => idx);
	}

	private disconnectObserver(): void {
		if (this.observer) {
			this.observer.disconnect();
			this.observer = null;
		}
	}

	private rebuildLayout(): void {
		this.disconnectObserver();
		this.pageSlots.clear();
		this.renderedPages.clear();
		this.pagesHostEl.replaceChildren();
		this.rootEl.setAttribute("data-hwp-layout", this.layoutMode);
		this.pagesHostEl.classList.toggle("ne-hwp-pages--page", this.layoutMode === "page");
		this.pagesHostEl.classList.toggle(
			"ne-hwp-pages--continuous",
			this.layoutMode === "continuous"
		);

		const pageIndices = this.getDisplayedPageIndices();
		if (pageIndices.length === 0) {
			const emptyEl = this.ownerDoc.createElement("div");
			emptyEl.className = "ne-office-state";
			emptyEl.textContent = "Empty Hangul document.";
			this.pagesHostEl.appendChild(emptyEl);
			return;
		}

		if (this.layoutMode === "page") {
			for (const pageIndex of pageIndices) {
				const dims = this.pageDimensions[pageIndex] ?? {
					width: 793.7,
					height: 1122.5,
					pageNumber: pageIndex + 1,
					sectionIndex: 0,
				};
				const cardEl = this.ownerDoc.createElement("article");
				cardEl.className = "ne-hwp-page-card";
				cardEl.setAttribute("data-page-index", String(pageIndex));
				cardEl.setAttribute("data-page-number", String(pageIndex + 1));

				const labelEl = this.ownerDoc.createElement("div");
				labelEl.className = "ne-hwp-page-card-header";
				labelEl.textContent = `Page ${pageIndex + 1} / ${this.pageCount}`;
				cardEl.appendChild(labelEl);

				const paperEl = this.ownerDoc.createElement("div");
				paperEl.className = "ne-office-paper ne-hwp-page-paper";
				paperEl.style.setProperty("--ne-hwp-page-width", `${dims.width}px`);
				paperEl.style.setProperty("--ne-hwp-page-ratio", `${dims.width} / ${dims.height}`);
				paperEl.setAttribute("data-rendered", "false");

				const placeholderEl = this.ownerDoc.createElement("div");
				placeholderEl.className = "ne-hwp-page-placeholder";
				placeholderEl.textContent = `Page ${pageIndex + 1}`;
				paperEl.appendChild(placeholderEl);

				cardEl.appendChild(paperEl);

				const pageEquations = this.equationsByPage.get(pageIndex) ?? [];
				if (pageEquations.length > 0) {
					cardEl.appendChild(
						createEquationChipBar(
							this.ownerDoc,
							pageEquations,
							this.enableMathClickCopy,
							this.activeTimers
						)
					);
				}

				this.pagesHostEl.appendChild(cardEl);
				this.pageSlots.set(pageIndex, cardEl);
			}
		} else {
			const continuousPaperEl = this.ownerDoc.createElement("div");
			continuousPaperEl.className = "ne-office-paper ne-hwp-continuous-paper";
			this.pagesHostEl.appendChild(continuousPaperEl);

			for (const pageIndex of pageIndices) {
				const slotEl = this.ownerDoc.createElement("div");
				slotEl.className = "ne-hwp-continuous-slot";
				slotEl.setAttribute("data-page-index", String(pageIndex));
				slotEl.setAttribute("data-page-number", String(pageIndex + 1));
				slotEl.setAttribute("data-rendered", "false");
				continuousPaperEl.appendChild(slotEl);
				this.pageSlots.set(pageIndex, slotEl);
			}
		}

		this.setupVirtualization(pageIndices);

		// Eagerly render the initial viewport window so visible pages paint immediately (including in JSDOM).
		const anchorPos = Math.max(0, pageIndices.indexOf(this.currentPageIndex));
		const eagerStart = Math.max(0, anchorPos - 1);
		const eagerEnd = Math.min(pageIndices.length - 1, anchorPos + INITIAL_EAGER_PAGES_AHEAD);
		for (let i = eagerStart; i <= eagerEnd; i += 1) {
			const pageIdx = pageIndices[i];
			if (pageIdx !== undefined) {
				this.ensurePageRendered(pageIdx);
			}
		}
	}

	private setupVirtualization(pageIndices: readonly number[]): void {
		if (typeof IntersectionObserver !== "function" || pageIndices.length === 0) {
			return;
		}
		try {
			this.observer = new IntersectionObserver(
				(entries) => {
					for (const entry of entries) {
						if (!entry.isIntersecting) {
							continue;
						}
						const rawIdx = (entry.target as HTMLElement).getAttribute("data-page-index");
						const pageIdx = rawIdx !== null ? Number.parseInt(rawIdx, 10) : Number.NaN;
						if (Number.isInteger(pageIdx) && pageIdx >= 0) {
							this.ensurePageRendered(pageIdx);
							if (entry.intersectionRatio >= 0.35 && !this.isEmbed) {
								this.currentPageIndex = pageIdx;
								this.updateControlsState();
							}
						}
					}
				},
				{
					rootMargin: "600px 0px",
					threshold: [0.01, 0.35],
				}
			);

			for (const pageIdx of pageIndices) {
				const slotEl = this.pageSlots.get(pageIdx);
				if (slotEl) {
					this.observer.observe(slotEl);
				}
			}
		} catch {
			this.observer = null;
		}
	}

	private ensurePageRendered(pageIndex: number): void {
		if (this.disposed || !this.doc || this.renderedPages.has(pageIndex)) {
			return;
		}
		const slotEl = this.pageSlots.get(pageIndex);
		if (!slotEl) {
			return;
		}

		this.renderedPages.add(pageIndex);

		if (this.layoutMode === "page") {
			const paperEl = slotEl.querySelector<HTMLElement>(".ne-hwp-page-paper");
			if (!paperEl) {
				return;
			}
			try {
				const rawSvg = this.doc.renderPageSvg(pageIndex);
				const mounted = mountSanitizedHwpSvg(rawSvg, this.ownerDoc);
				paperEl.replaceChildren();
				if (mounted.svgEl) {
					paperEl.appendChild(mounted.svgEl);
				} else {
					const fallbackEl = this.ownerDoc.createElement("div");
					fallbackEl.className = "ne-hwp-page-placeholder";
					fallbackEl.textContent = `Page ${pageIndex + 1}`;
					paperEl.appendChild(fallbackEl);
				}
				paperEl.setAttribute("data-rendered", "true");
				this.recordSanitization(mounted.svgsSanitized, mounted.externalRefsBlocked);
			} catch {
				paperEl.setAttribute("data-rendered", "error");
			}
		} else {
			try {
				const pageEquations = this.equationsByPage.get(pageIndex) ?? [];
				const reflowed = renderReflowedHwpPageHtml(
					this.doc,
					pageIndex,
					pageEquations,
					this.ownerDoc,
					this.enableMathClickCopy
				);
				slotEl.replaceChildren(reflowed.element);
				slotEl.setAttribute("data-rendered", "true");
				this.recordSanitization(0, reflowed.externalRefsBlocked);
			} catch {
				slotEl.setAttribute("data-rendered", "error");
			}
		}
	}

	private recordSanitization(svgsSanitized: number, externalRefsBlocked: number): void {
		if (svgsSanitized === 0 && externalRefsBlocked === 0) {
			return;
		}
		this.sanitizationReport.svgsSanitized += svgsSanitized;
		this.sanitizationReport.externalTrackingBlocked += externalRefsBlocked;
		this.onSanitizationReport?.({ ...this.sanitizationReport });
	}

	private applyThemeClass(): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", this.themeMode === "smart-dark");
	}

	private applyZoomStyles(): void {
		this.rootEl.style.setProperty("--ne-hwp-zoom", String(this.zoom));
		this.rootEl.classList.toggle("ne-hwp-fit-width", this.zoomFitMode === "fit-width");
		this.rootEl.classList.toggle("ne-hwp-fit-page", this.zoomFitMode === "fit-page");
	}

	private updateControlsState(): void {
		if (this.pageInputEl) {
			this.pageInputEl.value = String(this.currentPageIndex + 1);
		}
		if (this.pageTotalEl) {
			this.pageTotalEl.textContent = `/ ${this.pageCount}`;
		}
		if (this.prevBtnEl) {
			this.prevBtnEl.disabled = this.currentPageIndex <= 0;
		}
		if (this.nextBtnEl) {
			this.nextBtnEl.disabled = this.currentPageIndex + 1 >= this.pageCount;
		}
		if (this.zoomLabelEl) {
			this.zoomLabelEl.textContent = `${Math.round(this.zoom * 100)}%`;
		}
		if (this.fitWidthBtnEl) {
			this.fitWidthBtnEl.classList.toggle("is-active", this.zoomFitMode === "fit-width");
		}
		if (this.fitPageBtnEl) {
			this.fitPageBtnEl.classList.toggle("is-active", this.zoomFitMode === "fit-page");
		}
	}

	private jumpToPage(pageIndex: number): boolean {
		if (pageIndex < 0 || pageIndex >= this.pageCount) {
			return false;
		}
		this.currentPageIndex = pageIndex;
		this.ensurePageRendered(pageIndex);
		if (pageIndex + 1 < this.pageCount) {
			this.ensurePageRendered(pageIndex + 1);
		}
		const slotEl = this.pageSlots.get(pageIndex);
		if (slotEl) {
			safeScrollIntoView(slotEl);
		}
		this.updateControlsState();
		return true;
	}

	getOutline(): DocumentOutlineItem[] {
		return [...this.outline];
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		const pages = resolveHwpTargetPages(target, this.pageCount, this.outline);
		const first = pages[0];
		if (first === undefined) {
			return false;
		}
		return this.jumpToPage(first);
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.disposed || !this.doc) {
			return [];
		}

		this.activeSearchQuery = trimmed;
		const queryLower = trimmed.toLowerCase();

		if (!this.cachedSearchSections) {
			this.cachedSearchSections = extractHwpSearchSectionsFromDocument(
				this.doc,
				this.equationsByPage
			);
		}

		const results: InternalHwpSearchMatch[] = [];
		let globalIdx = 0;

		for (let pageIndex = 0; pageIndex < this.cachedSearchSections.length; pageIndex += 1) {
			const section = this.cachedSearchSections[pageIndex];
			if (!section || !section.text) {
				continue;
			}
			const lower = section.text.toLowerCase();
			let searchPos = 0;
			let occurrenceInPage = 0;
			let foundPos = lower.indexOf(queryLower, searchPos);

			while (foundPos >= 0) {
				const slotEl = this.pageSlots.get(pageIndex);
				if (slotEl) {
					slotEl.classList.add("ne-hwp-search-hit");
				}
				results.push({
					match: {
						id: `hwp-match-${globalIdx + 1}`,
						index: globalIdx,
						locationLabel: section.locationLabel,
						subpath: section.subpath,
						snippet: buildSnippet(section.text, foundPos, trimmed.length),
						element: slotEl,
					},
					pageIndex,
					occurrenceInPage,
				});
				globalIdx += 1;
				occurrenceInPage += 1;
				searchPos = foundPos + queryLower.length;
				foundPos = lower.indexOf(queryLower, searchPos);
			}
		}

		this.searchMatches = results;
		return results.map((entry) => entry.match);
	}

	highlightMatch(matchIndex: number): void {
		for (const slot of this.pageSlots.values()) {
			slot.classList.remove("ne-hwp-search-active");
			if (this.layoutMode === "continuous") {
				unwrapSearchMarks(slot);
			}
		}

		const target = this.searchMatches[matchIndex];
		if (!target || !this.activeSearchQuery) {
			return;
		}

		this.jumpToPage(target.pageIndex);
		const slotEl = this.pageSlots.get(target.pageIndex);
		if (!slotEl) {
			return;
		}
		slotEl.classList.add("ne-hwp-search-active");

		if (this.layoutMode === "continuous") {
			const activeMark = highlightTextMatchesInElement(
				slotEl,
				this.activeSearchQuery.toLowerCase(),
				target.occurrenceInPage
			);
			if (activeMark) {
				safeScrollIntoView(activeMark);
			}
		}
	}

	clearSearch(): void {
		this.activeSearchQuery = "";
		this.searchMatches = [];
		for (const slot of this.pageSlots.values()) {
			slot.classList.remove("ne-hwp-search-hit", "ne-hwp-search-active");
			unwrapSearchMarks(slot);
		}
	}

	setZoom(scale: number): void {
		const clamped = Math.min(3, Math.max(0.5, Number(scale.toFixed(2))));
		this.zoom = clamped;
		this.zoomFitMode = clamped === 1 ? "fit-width" : "custom";
		this.applyZoomStyles();
		this.updateControlsState();
	}

	setLayoutMode(mode: WordLayoutMode): void {
		if (this.isEmbed || this.layoutMode === mode) {
			return;
		}
		this.layoutMode = mode;
		const previousQuery = this.activeSearchQuery;
		this.rebuildLayout();
		this.jumpToPage(this.currentPageIndex);
		if (previousQuery) {
			const nextMatches = this.search(previousQuery);
			if (nextMatches.length > 0) {
				this.highlightMatch(0);
			}
		}
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.themeMode = mode;
		this.applyThemeClass();
	}

	toMarkdown(): string {
		if (this.disposed || !this.doc) {
			return "";
		}
		const targetPages = this.isEmbed ? this.getDisplayedPageIndices() : undefined;
		return extractHwpMarkdownFromDocument(this.doc, this.equationsByPage, targetPages);
	}

	isDisposed(): boolean {
		return this.disposed;
	}

	destroy(): void {
		if (this.disposed) {
			return;
		}
		this.disposed = true;
		this.disconnectObserver();

		const hostWin = this.ownerDoc.defaultView ?? window;
		for (const timerId of this.activeTimers) {
			hostWin.clearTimeout(timerId);
		}
		this.activeTimers.clear();

		this.pageSlots.clear();
		this.renderedPages.clear();
		this.searchMatches = [];
		this.cachedSearchSections = null;

		if (this.doc) {
			try {
				this.doc.free();
			} finally {
				this.doc = null;
			}
		}

		this.containerEl.replaceChildren();
	}
}

function getFileTitle(filePath: string): string {
	const normalized = filePath.replace(/\\/g, "/");
	const base = normalized.slice(normalized.lastIndexOf("/") + 1);
	const dot = base.lastIndexOf(".");
	return dot > 0 ? base.slice(0, dot) : base;
}

/**
 * Format adapter for Korean Hangul `.hwp` (HWP 5.0 / distribution docs) and `.hwpx` (OWPML)
 * powered by lazily initialized offline `@rhwp/core` WebAssembly.
 */
export class HwpFormatAdapter implements FormatRendererAdapter {
	readonly id = "hwp-rhwp";
	readonly family = "hwp" as const;
	readonly extensions: readonly OfficeExtension[] = FAMILY_EXTENSIONS.hwp;
	readonly capabilities: FormatRendererCapabilities = {
		supportsLayoutToggle: true,
		supportsSpeakerNotes: false,
		supportsOutline: true,
		supportsSearch: true,
		supportsMarkdownExport: true,
		supportsZoom: true,
	};

	async render(context: FormatRenderContext): Promise<FormatRenderSession> {
		const rawBytes = new Uint8Array(context.data);
		const doc = await openRhwpDocument(rawBytes, context.password);
		try {
			const equationsByPage = extractEquationsByPage(doc, rawBytes);
			const outline = buildHwpOutline(doc);
			const isDistribution = isHwpDistributionDocument(rawBytes);

			const session = new HwpViewerSession({
				doc,
				context,
				equationsByPage,
				outline,
				isDistribution,
				isEmbed: false,
				embedPageIndices: [],
			});
			context.onOutlineChange?.(outline);
			return session;
		} catch (error) {
			doc.free();
			throw error;
		}
	}

	async renderEmbed(
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	): Promise<FormatRenderSession> {
		const rawBytes = new Uint8Array(context.data);
		const doc = await openRhwpDocument(rawBytes, context.password);
		try {
			const pageCount = Math.max(0, doc.pageCount());
			const equationsByPage = extractEquationsByPage(doc, rawBytes);
			const outline = buildHwpOutline(doc);
			const resolvedPages = resolveHwpTargetPages(context.target, pageCount, outline);
			const embedPageIndices =
				resolvedPages.length > 0 ? resolvedPages : pageCount > 0 ? [0] : [];

			return new HwpViewerSession({
				doc,
				context: {
					...context,
					wordLayout: "page",
					initialTarget: context.target,
				},
				equationsByPage,
				outline,
				isDistribution: isHwpDistributionDocument(rawBytes),
				isEmbed: true,
				embedPageIndices,
			});
		} catch (error) {
			doc.free();
			throw error;
		}
	}

	async extractMarkdown(data: ArrayBuffer, password?: string): Promise<string> {
		const rawBytes = new Uint8Array(data);
		const doc = await openRhwpDocument(rawBytes, password);
		try {
			const equationsByPage = extractEquationsByPage(doc, rawBytes);
			return extractHwpMarkdownFromDocument(doc, equationsByPage);
		} finally {
			doc.free();
		}
	}

	async extractSearchSections(
		data: ArrayBuffer,
		password?: string
	): Promise<IndexedDocumentSection[]> {
		const rawBytes = new Uint8Array(data);
		const doc = await openRhwpDocument(rawBytes, password);
		try {
			const equationsByPage = extractEquationsByPage(doc, rawBytes);
			return extractHwpSearchSectionsFromDocument(doc, equationsByPage);
		} finally {
			doc.free();
		}
	}

	async extractIndexData(
		data: ArrayBuffer,
		filePath: string,
		_extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null> {
		const rawBytes = new Uint8Array(data);
		let doc: HwpDocument;
		try {
			doc = await openRhwpDocument(rawBytes);
		} catch (error) {
			if (error instanceof PasswordRequiredError) {
				// Skip password-protected Hangul files during unattended background indexing.
				return null;
			}
			throw error;
		}

		try {
			const equationsByPage = extractEquationsByPage(doc, rawBytes);
			const sections = extractHwpSearchSectionsFromDocument(doc, equationsByPage);
			return {
				path: filePath,
				mtime,
				size,
				family: "hwp",
				title: getFileTitle(filePath),
				sections,
			};
		} finally {
			doc.free();
		}
	}
}
