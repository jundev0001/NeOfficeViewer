import type { HwpDocument } from "@rhwp/core";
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
	type SessionLocationInfo,
	type SessionQuoteExcerpt,
	type ViewerThemeMode,
	type WordLayoutMode,
} from "../../contracts/types";
import { formatLatexForClipboard } from "../../core/math";
import { t } from "../../i18n";
import {
	buildSnippet,
	clamp,
	copyTextToClipboard,
	getFileTitle,
	highlightContainerMatches,
	makeBtn,
	makeEl,
	resolvePageSubpathIndices,
	scrollIntoViewSafe,
	setCssVars,
	showNotice,
	unwrapMarks,
} from "../../utils/dom";
import { getDomParser } from "../../utils/ooxml-helpers";
import { extractEquationsByPage, isHwpDistributionDocument, type HwpExtractedEquation } from "./equation-extractor";
import {
	buildHwpOutline,
	decodeRhwpJsonText,
	extractHwpMarkdownFromDocument,
	extractHwpSearchSectionsFromDocument,
	getHwpPageDimensions,
	mountSanitizedHwpSvg,
	renderReflowedHwpPageHtml,
	type HwpPageDimensions,
} from "./hwp-content";
import { ensureRhwpInitialized } from "./rhwp-loader";

const INITIAL_EAGER_AHEAD = 2;
const COPIED_CHIP_MS = 1500;
const MAX_QUOTE_LENGTH = 600;
const HWP_CACHE_KIND = "hwp-snapshot-v1" as const;
const HWP_CACHE_VERSION = 1 as const;
const HWP_CACHE_MAX_PAGES = 12;
const HWP_CACHE_EAGER_MAX_PAGES = 6;
const HWP_CACHE_MAX_BYTES = 8 * 1024 * 1024;
type HwpZoomFitMode = "custom" | "fit-width" | "fit-page";

export interface CachedHwpDocumentSnapshot {
	kind: typeof HWP_CACHE_KIND;
	version: typeof HWP_CACHE_VERSION;
	pageCount: number;
	pageDims: HwpPageDimensions[];
	outline: DocumentOutlineItem[];
	equationsByPage: Array<[number, HwpExtractedEquation[]]>;
	pageSvgs: string[];
	markdown: string;
	pageMarkdowns?: string[];
	searchSections?: IndexedDocumentSection[];
}

function isValidHwpPageDims(value: unknown): value is HwpPageDimensions {
	if (!value || typeof value !== "object") return false;
	const dims = value as Partial<HwpPageDimensions>;
	return (
		typeof dims.width === "number" &&
		Number.isFinite(dims.width) &&
		dims.width > 0 &&
		typeof dims.height === "number" &&
		Number.isFinite(dims.height) &&
		dims.height > 0 &&
		typeof dims.pageNumber === "number" &&
		typeof dims.sectionIndex === "number"
	);
}

function validateCachedHwpSnapshot(raw: unknown): CachedHwpDocumentSnapshot | null {
	if (!raw || typeof raw !== "object") return null;
	const rec = raw as Partial<CachedHwpDocumentSnapshot>;
	if (rec.kind !== HWP_CACHE_KIND || rec.version !== HWP_CACHE_VERSION) return null;
	if (typeof rec.pageCount !== "number" || !Number.isInteger(rec.pageCount) || rec.pageCount <= 0) return null;
	if (!Array.isArray(rec.pageSvgs) || rec.pageSvgs.length !== rec.pageCount) return null;
	if (!rec.pageSvgs.every((svg) => typeof svg === "string")) return null;
	if (!Array.isArray(rec.pageDims) || rec.pageDims.length !== rec.pageCount) return null;
	if (!rec.pageDims.every(isValidHwpPageDims)) return null;
	if (!Array.isArray(rec.outline)) return null;
	if (
		!Array.isArray(rec.equationsByPage) ||
		!rec.equationsByPage.every(
			(entry) => Array.isArray(entry) && entry.length === 2 && typeof entry[0] === "number" && Array.isArray(entry[1])
		)
	) {
		return null;
	}
	if (typeof rec.markdown !== "string") return null;
	if (
		rec.pageMarkdowns !== undefined &&
		(!Array.isArray(rec.pageMarkdowns) ||
			rec.pageMarkdowns.length !== rec.pageCount ||
			!rec.pageMarkdowns.every((md) => typeof md === "string"))
	) {
		return null;
	}
	if (
		rec.searchSections !== undefined &&
		(!Array.isArray(rec.searchSections) ||
			!rec.searchSections.every(
				(sec) =>
					sec !== null &&
					typeof sec === "object" &&
					typeof sec.locationLabel === "string" &&
					typeof sec.subpath === "string" &&
					typeof sec.text === "string"
			))
	) {
		return null;
	}
	return rec as CachedHwpDocumentSnapshot;
}

function extractSvgPlainText(rawSvg: string): string {
	try {
		const parsed = getDomParser().parseFromString(rawSvg, "image/svg+xml");
		return Array.from(parsed.getElementsByTagName("text"))
			.map((node) => (node.textContent ?? "").replace(/\s+/g, " ").trim())
			.filter(Boolean)
			.join("\n");
	} catch {
		return "";
	}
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

function extractHwpNodeText(node: Node, out: string[]): void {
	if (node.nodeType === 3) {
		if (node.nodeValue) out.push(node.nodeValue);
		return;
	}
	if (node.nodeType !== 1) return;
	const el = node as HTMLElement;
	const tag = el.tagName.toUpperCase();
	if (tag === "STYLE" || tag === "SCRIPT") return;
	if (
		el.classList.contains("ne-hwp-page-card-header") ||
		el.classList.contains("ne-hwp-page-placeholder") ||
		el.classList.contains("ne-hwp-equation-bar") ||
		el.classList.contains("ne-math-copy-badge")
	) {
		return;
	}
	if (el.classList.contains("ne-math-widget")) {
		const latex = el.getAttribute("data-latex")?.trim();
		if (latex) {
			const display = el.getAttribute("data-display") === "true";
			out.push(formatLatexForClipboard(latex, display));
			return;
		}
	}
	for (let child = el.firstChild; child; child = child.nextSibling) {
		extractHwpNodeText(child, out);
	}
	if (tag === "P" || tag === "TR" || tag === "DIV" || tag === "SECTION" || tag === "HEADER" || tag === "FOOTER") {
		out.push("\n");
	}
}

function extractHwpSlotDomText(slotEl: HTMLElement): string {
	const flowBody = slotEl.querySelector<HTMLElement>(".ne-hwp-flow-body");
	if (flowBody) {
		const parts: string[] = [];
		extractHwpNodeText(flowBody, parts);
		return parts.join("").replace(/\u00a0/g, " ").replace(/[ \t]+/g, " ").replace(/ *\n */g, "\n").trim();
	}
	const svgTextNodes = Array.from(slotEl.querySelectorAll(".ne-hwp-page-paper svg text"));
	if (svgTextNodes.length > 0) {
		return svgTextNodes
			.map((n) => (n.textContent ?? "").replace(/\s+/g, " ").trim())
			.filter(Boolean)
			.join("\n")
			.trim();
	}
	const parts: string[] = [];
	extractHwpNodeText(slotEl, parts);
	return parts.join("").replace(/\u00a0/g, " ").replace(/[ \t]+/g, " ").replace(/ *\n */g, "\n").trim();
}

interface InternalHwpSearchMatch {
	match: DocumentSearchMatch;
	pageIndex: number;
	occurrenceInPage: number;
}

export function mapRhwpOpenError(error: unknown, hasPassword: boolean): Error {
	if (error instanceof PasswordRequiredError || error instanceof UnsupportedStructureError || error instanceof CorruptedDocumentError) return error;
	const message = error instanceof Error ? error.message : typeof error === "string" ? error : String(error);
	if (/비밀번호가\s*일치하지|wrong\s*password|invalid\s*password|incorrect\s*password/i.test(message)) {
		return new PasswordRequiredError("hwp", "incorrect", message);
	}
	if (/(?:지원하지\s*않.*(?:암호|drm)|unsupported.*encrypt|drm\s*문서|drm\s*protected)/i.test(message)) {
		return new UnsupportedStructureError(message, "hwp", "unsupported-encryption");
	}
	if (/비밀번호가\s*필요|비밀번호|암호\s*문서|암호\s*오류|password\s*required|encrypted/i.test(message)) {
		return new PasswordRequiredError("hwp", hasPassword ? "incorrect" : "missing", message);
	}
	return new CorruptedDocumentError(message || "Failed to parse HWP/HWPX document.", "hwp", error);
}

async function openRhwpDocument(bytes: Uint8Array, password?: string): Promise<HwpDocument> {
	const rhwp = await ensureRhwpInitialized();
	const hasPassword = Boolean(password && password.length > 0);
	try {
		return hasPassword ? rhwp.HwpDocument.openWithPassword(bytes, password!) : new rhwp.HwpDocument(bytes);
	} catch (error) {
		throw mapRhwpOpenError(error, hasPassword);
	}
}

async function withHwpDoc<T>(data: ArrayBuffer, password: string | undefined, fn: (doc: HwpDocument, rawBytes: Uint8Array) => T): Promise<T> {
	const rawBytes = new Uint8Array(data);
	const doc = await openRhwpDocument(rawBytes, password);
	try {
		return fn(doc, rawBytes);
	} finally {
		doc.free();
	}
}

const normalizeSlug = (text: string): string =>
	text.trim().toLowerCase().replace(/[^\p{L}\p{N}\s-]/gu, "").replace(/\s+/g, "-").replace(/-+/g, "-").replace(/^-|-$/g, "");

export function resolveHwpTargetPages(
	target: EmbedSubpathTarget | undefined,
	pageCount: number,
	outline: readonly DocumentOutlineItem[]
): number[] {
	const direct = resolvePageSubpathIndices(target, pageCount);
	if (direct.length > 0 || pageCount <= 0 || target?.kind !== "heading") return direct;
	const needle = target.heading.trim().toLowerCase();
	const needleSlug = normalizeSlug(target.heading);
	const matched = outline.find((item) => {
		const lower = item.title.toLowerCase();
		return item.id.toLowerCase() === needle || lower === needle || lower.includes(needle) || (needleSlug.length > 0 && normalizeSlug(item.title) === needleSlug);
	});
	return matched?.target?.kind === "page" ? [clamp(matched.target.page - 1, 0, pageCount - 1)] : [];
}

function createEquationChipBar(
	ownerDoc: Document,
	equations: readonly HwpExtractedEquation[],
	enableClickCopy: boolean,
	activeTimers: Set<number>
): HTMLElement {
	const barEl = makeEl(ownerDoc, "div", "ne-hwp-equation-bar", undefined, { role: "region", "aria-label": t("hwp.equationsAria") });
	const listEl = makeEl(ownerDoc, "div", "ne-hwp-equation-chips");
	barEl.append(makeEl(ownerDoc, "span", "ne-hwp-equation-bar-title", t("hwp.equationsAria")), listEl);

	for (const eq of equations) {
		const formatted = formatLatexForClipboard(eq.latex, eq.display);
		const chipEl = makeEl(ownerDoc, "button", "ne-hwp-equation-chip", undefined, {
			"data-equation-id": eq.id,
			"data-latex": eq.latex,
			"data-script": eq.script,
			"data-display": String(eq.display),
			"aria-label": `Copy LaTeX: ${eq.latex}`,
			title: enableClickCopy ? `Click to copy ${formatted}` : eq.latex,
		});
		chipEl.type = "button";
		chipEl.appendChild(makeEl(ownerDoc, "code", "ne-hwp-equation-chip-code", eq.latex));
		if (enableClickCopy) {
			const badgeEl = makeEl(ownerDoc, "span", "ne-hwp-equation-chip-action", "Copy");
			chipEl.appendChild(badgeEl);
			chipEl.addEventListener("click", (evt: Event) => {
				evt.stopPropagation();
				void (async () => {
					if (!(await copyTextToClipboard(formatted))) return;
					chipEl.classList.add("is-copied");
					badgeEl.textContent = "Copied";
					showNotice(t("toast.latexCopied"));
					const tid = (ownerDoc.defaultView ?? window).setTimeout(() => {
						activeTimers.delete(tid);
						chipEl.classList.remove("is-copied");
						badgeEl.textContent = "Copy";
					}, COPIED_CHIP_MS);
					activeTimers.add(tid);
				})();
			});
		} else {
			chipEl.disabled = true;
		}
		listEl.appendChild(chipEl);
	}
	return barEl;
}

class HwpViewerSession implements FormatRenderSession {
	readonly family = "hwp" as const;
	readonly sanitizationReport: SanitizationReport = createEmptySanitizationReport();
	private doc: HwpDocument | null;
	private docPromise: Promise<HwpDocument> | null = null;
	private readonly rawBytes: Uint8Array | null;
	private readonly cachedPageSvgs: readonly string[] | null;
	private readonly cachedMarkdown: string | null;
	private readonly cachedPageMarkdowns: readonly string[] | null;
	private readonly renderedRawSvgs = new Map<number, string>();
	private readonly onAllPagesRendered?: (rawSvgs: string[], pageDims: HwpPageDimensions[]) => void;
	private allPagesNotified = false;
	private disposed = false;
	private layoutGeneration = 0;
	private readonly ownerDoc: Document;
	private readonly containerEl: HTMLElement;
	private readonly rootEl: HTMLElement;
	private readonly pagesHostEl: HTMLElement;
	private readonly pageInputEl: HTMLInputElement | null = null;
	private readonly pageTotalEl: HTMLElement | null = null;
	private readonly prevBtnEl: HTMLButtonElement | null = null;
	private readonly nextBtnEl: HTMLButtonElement | null = null;
	private readonly zoomLabelEl: HTMLElement | null = null;
	private readonly fitWidthBtnEl: HTMLButtonElement | null = null;
	private readonly fitPageBtnEl: HTMLButtonElement | null = null;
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
	private activeSearchMatchIndex = -1;
	private searchMatches: InternalHwpSearchMatch[] = [];

	constructor(options: {
		doc: HwpDocument | null;
		rawBytes?: Uint8Array;
		cachedSnapshot?: CachedHwpDocumentSnapshot;
		context: FormatRenderContext;
		equationsByPage: Map<number, HwpExtractedEquation[]>;
		outline: DocumentOutlineItem[];
		isDistribution: boolean;
		isEmbed: boolean;
		embedPageIndices: number[];
		onAllPagesRendered?: (rawSvgs: string[], pageDims: HwpPageDimensions[]) => void;
	}) {
		this.doc = options.doc;
		this.rawBytes = options.rawBytes ?? null;
		this.cachedPageSvgs = options.cachedSnapshot ? [...options.cachedSnapshot.pageSvgs] : null;
		this.cachedMarkdown = options.cachedSnapshot ? options.cachedSnapshot.markdown : null;
		this.cachedPageMarkdowns = options.cachedSnapshot?.pageMarkdowns ? [...options.cachedSnapshot.pageMarkdowns] : null;
		this.cachedSearchSections = options.cachedSnapshot?.searchSections
			? options.cachedSnapshot.searchSections.map((sec) => ({ ...sec }))
			: null;
		this.onAllPagesRendered = options.onAllPagesRendered;
		this.containerEl = options.context.containerEl;
		this.ownerDoc = this.containerEl.ownerDocument;
		this.onSanitizationReport = options.context.onSanitizationReport;
		this.enableMathClickCopy = options.context.enableMathClickCopy;
		this.isEmbed = options.isEmbed;
		this.embedPageIndices = options.embedPageIndices;
		this.pageCount = options.cachedSnapshot
			? options.cachedSnapshot.pageCount
			: Math.max(0, options.doc?.pageCount() ?? 0);
		this.equationsByPage = options.equationsByPage;
		this.outline = options.outline;
		this.layoutMode = options.isEmbed ? "page" : options.context.wordLayout;
		this.themeMode = options.context.themeMode;
		this.pageDimensions = options.cachedSnapshot
			? options.cachedSnapshot.pageDims.map((dims) => ({ ...dims }))
			: Array.from({ length: this.pageCount }, (_, p) => getHwpPageDimensions(options.doc!, p));

		this.containerEl.replaceChildren();
		this.rootEl = makeEl(this.ownerDoc, "div", this.isEmbed ? "ne-hwp-root ne-hwp-embed" : "ne-hwp-root", undefined, {
			"data-hwp-page-count": String(this.pageCount),
			"data-hwp-layout": this.layoutMode,
		});
		if (options.isDistribution) this.rootEl.setAttribute("data-hwp-distribution", "true");
		this.containerEl.appendChild(this.rootEl);

		if (!this.isEmbed) {
			const barEl = makeEl(this.ownerDoc, "div", "ne-hwp-subbar");
			const navGroup = makeEl(this.ownerDoc, "div", "ne-hwp-subbar-group");
			this.prevBtnEl = makeBtn(this.ownerDoc, "ne-office-btn ne-hwp-nav-btn", t("hwp.prev"), () => {
				if (this.currentPageIndex > 0) this.jumpToPage(this.currentPageIndex - 1);
			}, { "aria-label": t("hwp.prevAria") });
			const pageInput = makeEl(this.ownerDoc, "input", "ne-hwp-page-input", undefined, { "aria-label": t("hwp.pageNumberAria") });
			pageInput.type = "number";
			pageInput.min = "1";
			pageInput.max = String(Math.max(1, this.pageCount));
			pageInput.value = "1";
			pageInput.addEventListener("change", () => {
				const parsed = Number.parseInt(pageInput.value, 10);
				if (Number.isFinite(parsed) && parsed >= 1 && this.pageCount > 0) this.jumpToPage(clamp(parsed - 1, 0, this.pageCount - 1));
				else pageInput.value = String(this.currentPageIndex + 1);
			});
			this.pageInputEl = pageInput;
			this.pageTotalEl = makeEl(this.ownerDoc, "span", "ne-hwp-page-total", `/ ${this.pageCount}`);
			this.nextBtnEl = makeBtn(this.ownerDoc, "ne-office-btn ne-hwp-nav-btn", t("hwp.next"), () => {
				if (this.currentPageIndex + 1 < this.pageCount) this.jumpToPage(this.currentPageIndex + 1);
			}, { "aria-label": t("hwp.nextAria") });
			navGroup.append(this.prevBtnEl, makeEl(this.ownerDoc, "span", "ne-hwp-page-label", "Page"), pageInput, this.pageTotalEl, this.nextBtnEl);

			const zoomGroup = makeEl(this.ownerDoc, "div", "ne-hwp-subbar-group");
			const setFit = (mode: HwpZoomFitMode): void => {
				this.zoomFitMode = mode;
				this.zoom = 1;
				this.applyZoomStyles();
				this.updateControlsState();
			};
			this.fitWidthBtnEl = makeBtn(this.ownerDoc, "ne-office-btn ne-hwp-fit-btn is-active", t("hwp.fitWidth"), () => setFit("fit-width"));
			this.fitPageBtnEl = makeBtn(this.ownerDoc, "ne-office-btn ne-hwp-fit-btn", t("hwp.fitPage"), () => setFit("fit-page"));
			this.zoomLabelEl = makeEl(this.ownerDoc, "span", "ne-hwp-zoom-badge", "100%");
			zoomGroup.append(this.fitWidthBtnEl, this.fitPageBtnEl, this.zoomLabelEl, makeEl(this.ownerDoc, "span", "ne-hwp-meta-badge", options.context.extension.toUpperCase()));
			if (options.isDistribution) zoomGroup.appendChild(makeEl(this.ownerDoc, "span", "ne-hwp-meta-badge ne-hwp-meta-badge--distribution", "Distribution document"));
			barEl.append(navGroup, zoomGroup);
			this.rootEl.appendChild(barEl);
		}

		this.pagesHostEl = makeEl(this.ownerDoc, "div", "ne-hwp-pages");
		this.rootEl.appendChild(this.pagesHostEl);
		this.applyThemeClass();
		this.applyZoomStyles();
		this.currentPageIndex = resolveHwpTargetPages(options.context.initialTarget, this.pageCount, this.outline)[0] ?? 0;
		this.rebuildLayout();
		this.updateControlsState();
	}

	getRenderedRawSvg(pageIndex: number): string | undefined {
		return this.renderedRawSvgs.get(pageIndex);
	}

	getPageDimensionsSnapshot(): HwpPageDimensions[] {
		return this.pageDimensions.map((dims) => ({ ...dims }));
	}

	private ensureDoc(): Promise<HwpDocument> {
		if (this.doc) return Promise.resolve(this.doc);
		if (this.disposed) return Promise.reject(new Error("HWP session is disposed."));
		if (!this.rawBytes) return Promise.reject(new Error("HWP raw bytes unavailable."));
		if (this.docPromise) return this.docPromise;
		const bytes = this.rawBytes;
		const pending = openRhwpDocument(bytes)
			.then((opened) => {
				if (this.disposed) {
					try { opened.free(); } catch { /* ignore */ }
					throw new Error("HWP session disposed during lazy open.");
				}
				this.doc = opened;
				this.cachedSearchSections = null;
				return opened;
			})
			.finally(() => {
				if (this.docPromise === pending) this.docPromise = null;
			});
		this.docPromise = pending;
		return pending;
	}

	private maybeNotifyAllPagesRendered(): void {
		if (
			this.disposed ||
			this.allPagesNotified ||
			!this.onAllPagesRendered ||
			this.pageCount <= 0 ||
			this.renderedRawSvgs.size < this.pageCount
		) {
			return;
		}
		const svgs: string[] = [];
		for (let p = 0; p < this.pageCount; p += 1) {
			const svg = this.renderedRawSvgs.get(p);
			if (svg === undefined) return;
			svgs.push(svg);
		}
		this.allPagesNotified = true;
		this.onAllPagesRendered(svgs, this.getPageDimensionsSnapshot());
	}

	private getDisplayedPageIndices(): number[] {
		return this.isEmbed
			? (this.embedPageIndices.length > 0 ? [...this.embedPageIndices] : this.pageCount > 0 ? [0] : [])
			: Array.from({ length: this.pageCount }, (_, i) => i);
	}

	private rebuildLayout(): void {
		this.layoutGeneration += 1;
		this.observer?.disconnect();
		this.observer = null;
		this.pageSlots.clear();
		this.renderedPages.clear();
		this.pagesHostEl.replaceChildren();
		this.rootEl.setAttribute("data-hwp-layout", this.layoutMode);
		this.pagesHostEl.classList.toggle("ne-hwp-pages--page", this.layoutMode === "page");
		this.pagesHostEl.classList.toggle("ne-hwp-pages--continuous", this.layoutMode === "continuous");

		const pageIndices = this.getDisplayedPageIndices();
		if (pageIndices.length === 0) {
			this.pagesHostEl.appendChild(makeEl(this.ownerDoc, "div", "ne-office-state", "Empty Hangul document."));
			return;
		}

		if (this.layoutMode === "page") {
			for (const p of pageIndices) {
				const dims = this.pageDimensions[p] ?? { width: 793.7, height: 1122.5, pageNumber: p + 1, sectionIndex: 0 };
				const cardEl = makeEl(this.ownerDoc, "article", "ne-hwp-page-card", undefined, { "data-page-index": String(p), "data-page-number": String(p + 1) });
				const paperEl = makeEl(this.ownerDoc, "div", "ne-office-paper ne-hwp-page-paper", undefined, { "data-rendered": "false" });
				setCssVars(paperEl, { "--ne-hwp-page-width": `${dims.width}px`, "--ne-hwp-page-ratio": `${dims.width} / ${dims.height}` });
				paperEl.appendChild(makeEl(this.ownerDoc, "div", "ne-hwp-page-placeholder", `Page ${p + 1}`));
				cardEl.append(makeEl(this.ownerDoc, "div", "ne-hwp-page-card-header", `Page ${p + 1} / ${this.pageCount}`), paperEl);
				const eqs = this.equationsByPage.get(p) ?? [];
				if (eqs.length > 0) cardEl.appendChild(createEquationChipBar(this.ownerDoc, eqs, this.enableMathClickCopy, this.activeTimers));
				this.pagesHostEl.appendChild(cardEl);
				this.pageSlots.set(p, cardEl);
			}
		} else {
			const paper = makeEl(this.ownerDoc, "div", "ne-office-paper ne-hwp-continuous-paper");
			this.pagesHostEl.appendChild(paper);
			for (const p of pageIndices) {
				const slotEl = makeEl(this.ownerDoc, "div", "ne-hwp-continuous-slot", undefined, { "data-page-index": String(p), "data-page-number": String(p + 1), "data-rendered": "false" });
				paper.appendChild(slotEl);
				this.pageSlots.set(p, slotEl);
			}
		}

		if (typeof IntersectionObserver === "function") {
			try {
				this.observer = new IntersectionObserver((entries) => {
					for (const entry of entries) {
						if (!entry.isIntersecting) continue;
						const p = Number.parseInt((entry.target as HTMLElement).getAttribute("data-page-index") ?? "", 10);
						if (!Number.isInteger(p) || p < 0) continue;
						this.ensurePageRendered(p);
						if (entry.intersectionRatio >= 0.35 && !this.isEmbed) { this.currentPageIndex = p; this.updateControlsState(); }
					}
				}, { rootMargin: "600px 0px", threshold: [0.01, 0.35] });
				for (const p of pageIndices) { const slot = this.pageSlots.get(p); if (slot) this.observer.observe(slot); }
			} catch { this.observer = null; }
		}

		const anchor = Math.max(0, pageIndices.indexOf(this.currentPageIndex));
		for (let i = Math.max(0, anchor - 1); i <= Math.min(pageIndices.length - 1, anchor + INITIAL_EAGER_AHEAD); i += 1) {
			const p = pageIndices[i];
			if (p !== undefined) this.ensurePageRendered(p);
		}
	}

	private mountPageSvgIntoTarget(rawSvg: string, pageIndex: number, targetEl: HTMLElement): void {
		const mounted = mountSanitizedHwpSvg(rawSvg, this.ownerDoc);
		targetEl.replaceChildren(mounted.svgEl ?? makeEl(this.ownerDoc, "div", "ne-hwp-page-placeholder", `Page ${pageIndex + 1}`));
		this.recordSanitization(mounted.svgsSanitized, mounted.externalRefsBlocked);
		targetEl.setAttribute("data-rendered", "true");
	}

	private mountContinuousPageIntoTarget(doc: HwpDocument, pageIndex: number, targetEl: HTMLElement): void {
		const reflowed = renderReflowedHwpPageHtml(
			doc,
			pageIndex,
			this.equationsByPage.get(pageIndex) ?? [],
			this.ownerDoc,
			this.enableMathClickCopy
		);
		targetEl.replaceChildren(reflowed.element);
		this.recordSanitization(0, reflowed.externalRefsBlocked);
		targetEl.setAttribute("data-rendered", "true");
	}

	private async renderPageSvgAsync(pageIndex: number, targetEl: HTMLElement, generation: number): Promise<void> {
		try {
			const doc = await this.ensureDoc();
			if (this.disposed || this.layoutGeneration !== generation || this.layoutMode !== "page") return;
			const rawSvg = doc.renderPageSvg(pageIndex);
			if (this.pageCount <= HWP_CACHE_MAX_PAGES) {
				this.renderedRawSvgs.set(pageIndex, rawSvg);
			}
			this.mountPageSvgIntoTarget(rawSvg, pageIndex, targetEl);
			this.maybeNotifyAllPagesRendered();
		} catch {
			if (!this.disposed && this.layoutGeneration === generation) {
				targetEl.setAttribute("data-rendered", "error");
			}
		}
	}

	private async renderContinuousSlotAsync(pageIndex: number, targetEl: HTMLElement, generation: number): Promise<void> {
		try {
			const doc = await this.ensureDoc();
			if (this.disposed || this.layoutGeneration !== generation || this.layoutMode !== "continuous") return;
			this.mountContinuousPageIntoTarget(doc, pageIndex, targetEl);
			if (this.activeSearchQuery && this.activeSearchMatchIndex >= 0) {
				const activeTarget = this.searchMatches[this.activeSearchMatchIndex];
				if (activeTarget && activeTarget.pageIndex === pageIndex) {
					this.applyContinuousHighlightForSlot(targetEl, activeTarget.occurrenceInPage);
				}
			}
		} catch {
			if (!this.disposed && this.layoutGeneration === generation) {
				targetEl.setAttribute("data-rendered", "error");
			}
		}
	}

	private ensurePageRendered(pageIndex: number): void {
		if (this.disposed || this.renderedPages.has(pageIndex)) return;
		const slotEl = this.pageSlots.get(pageIndex);
		if (!slotEl) return;
		this.renderedPages.add(pageIndex);

		const targetEl = this.layoutMode === "page" ? slotEl.querySelector<HTMLElement>(".ne-hwp-page-paper") : slotEl;
		if (!targetEl) return;
		try {
			if (this.layoutMode === "page") {
				const cachedSvg = this.cachedPageSvgs?.[pageIndex] ?? this.renderedRawSvgs.get(pageIndex);
				if (cachedSvg !== undefined) {
					this.mountPageSvgIntoTarget(cachedSvg, pageIndex, targetEl);
					return;
				}
				if (this.doc) {
					const rawSvg = this.doc.renderPageSvg(pageIndex);
					if (this.pageCount <= HWP_CACHE_MAX_PAGES) {
						this.renderedRawSvgs.set(pageIndex, rawSvg);
					}
					this.mountPageSvgIntoTarget(rawSvg, pageIndex, targetEl);
					this.maybeNotifyAllPagesRendered();
					return;
				}
				void this.renderPageSvgAsync(pageIndex, targetEl, this.layoutGeneration);
			} else if (this.doc) {
				this.mountContinuousPageIntoTarget(this.doc, pageIndex, targetEl);
			} else {
				void this.renderContinuousSlotAsync(pageIndex, targetEl, this.layoutGeneration);
			}
		} catch {
			targetEl.setAttribute("data-rendered", "error");
		}
	}

	private recordSanitization(svgs: number, extRefs: number): void {
		if (svgs === 0 && extRefs === 0) return;
		this.sanitizationReport.svgsSanitized += svgs;
		this.sanitizationReport.externalTrackingBlocked += extRefs;
		this.onSanitizationReport?.({ ...this.sanitizationReport });
	}

	private applyThemeClass(): void { this.rootEl.classList.toggle("ne-office-smart-dark", this.themeMode === "smart-dark"); }
	private applyZoomStyles(): void {
		this.rootEl.style.setProperty("--ne-hwp-zoom", String(this.zoom));
		this.rootEl.classList.toggle("ne-hwp-fit-width", this.zoomFitMode === "fit-width");
		this.rootEl.classList.toggle("ne-hwp-fit-page", this.zoomFitMode === "fit-page");
	}
	private updateControlsState(): void {
		if (this.pageInputEl) this.pageInputEl.value = String(this.currentPageIndex + 1);
		if (this.pageTotalEl) this.pageTotalEl.textContent = `/ ${this.pageCount}`;
		if (this.prevBtnEl) this.prevBtnEl.disabled = this.currentPageIndex <= 0;
		if (this.nextBtnEl) this.nextBtnEl.disabled = this.currentPageIndex + 1 >= this.pageCount;
		if (this.zoomLabelEl) this.zoomLabelEl.textContent = `${Math.round(this.zoom * 100)}%`;
		this.fitWidthBtnEl?.classList.toggle("is-active", this.zoomFitMode === "fit-width");
		this.fitPageBtnEl?.classList.toggle("is-active", this.zoomFitMode === "fit-page");
	}

	private jumpToPage(pageIndex: number): boolean {
		if (pageIndex < 0 || pageIndex >= this.pageCount) return false;
		this.currentPageIndex = pageIndex;
		this.ensurePageRendered(pageIndex);
		if (pageIndex + 1 < this.pageCount) this.ensurePageRendered(pageIndex + 1);
		const slot = this.pageSlots.get(pageIndex);
		if (slot) scrollIntoViewSafe(slot, { behavior: "smooth", block: "center" });
		this.updateControlsState();
		return true;
	}

	getOutline(): DocumentOutlineItem[] { return [...this.outline]; }

	getCurrentLocation(): SessionLocationInfo | null {
		if (this.disposed || this.pageCount <= 0) return null;
		const page = clamp(this.currentPageIndex, 0, this.pageCount - 1) + 1;
		return {
			target: { kind: "page", page },
			label: `Page ${page}`,
		};
	}

	getQuoteExcerpt(): SessionQuoteExcerpt | null {
		const loc = this.getCurrentLocation();
		if (!loc) return null;

		const selected = getSelectedTextWithin(this.rootEl);
		if (selected) {
			return { text: selected, target: loc.target, label: loc.label };
		}

		const pageIndex = clamp(this.currentPageIndex, 0, this.pageCount - 1);
		let raw = "";
		if (this.doc) {
			try {
				raw = extractHwpMarkdownFromDocument(this.doc, this.equationsByPage, [pageIndex]);
			} catch {
				raw = "";
			}
			if (!raw) {
				try {
					raw = decodeRhwpJsonText(this.doc.getPageText(pageIndex)).trim();
				} catch {
					raw = "";
				}
				const eqs = this.equationsByPage.get(pageIndex) ?? [];
				if (eqs.length > 0) {
					const eqText = eqs.map((eq) => formatLatexForClipboard(eq.latex, eq.display)).join("\n");
					raw = raw ? `${raw}\n\n${eqText}` : eqText;
				}
			}
		}

		if (!raw && this.cachedPageMarkdowns?.[pageIndex]) {
			raw = this.cachedPageMarkdowns[pageIndex] ?? "";
		}

		if (!raw) {
			const slotEl = this.pageSlots.get(pageIndex);
			if (slotEl) raw = extractHwpSlotDomText(slotEl);
		}

		if (!raw && this.pageCount === 1 && this.cachedMarkdown) {
			raw = this.cachedMarkdown;
		}

		const excerpt = truncateExcerpt(raw, MAX_QUOTE_LENGTH);
		if (!excerpt) return null;
		return { text: excerpt, target: loc.target, label: loc.label };
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		const first = resolveHwpTargetPages(target, this.pageCount, this.outline)[0];
		return first !== undefined ? this.jumpToPage(first) : false;
	}

	private buildCachedSearchSections(): IndexedDocumentSection[] {
		return Array.from({ length: this.pageCount }, (_, p) => {
			const parts: string[] = [];
			const pageMd = this.cachedPageMarkdowns?.[p]?.trim();
			if (pageMd) {
				parts.push(pageMd);
			} else {
				const svg = this.cachedPageSvgs?.[p];
				if (svg) {
					const svgText = extractSvgPlainText(svg);
					if (svgText) parts.push(svgText);
				}
			}
			for (const eq of this.equationsByPage.get(p) ?? []) {
				if (eq.latex && !parts.some((chunk) => chunk.includes(eq.latex))) parts.push(eq.latex);
				if (eq.script && !parts.some((chunk) => chunk.includes(eq.script))) parts.push(eq.script);
			}
			if (parts.length === 0 && p === 0 && this.cachedMarkdown) {
				parts.push(this.cachedMarkdown);
			}
			return {
				locationLabel: `Page ${p + 1}`,
				subpath: `#page=${p + 1}`,
				text: parts.join("\n").trim(),
			};
		});
	}

	private applyContinuousHighlightForSlot(slotEl: HTMLElement, occurrenceInPage: number): void {
		unwrapMarks(slotEl.querySelectorAll<HTMLElement>("mark.ne-hwp-search-mark"));
		let activeMark: HTMLElement | null = null;
		highlightContainerMatches(slotEl, this.activeSearchQuery, "ne-hwp-search-mark", ".ne-math-widget, .ne-hwp-equation-bar", (mark, _raw, _pos, occ) => {
			if (occ === occurrenceInPage) { mark.classList.add("is-active"); activeMark = mark; }
		});
		if (activeMark) scrollIntoViewSafe(activeMark, { behavior: "smooth", block: "center" });
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.disposed) return [];
		if (!this.doc && !this.cachedSearchSections && !this.cachedPageSvgs && !this.cachedPageMarkdowns && !this.cachedMarkdown) return [];
		this.activeSearchQuery = trimmed;
		const qLower = trimmed.toLowerCase();
		this.cachedSearchSections ??= this.doc
			? extractHwpSearchSectionsFromDocument(this.doc, this.equationsByPage)
			: this.buildCachedSearchSections();
		const results: InternalHwpSearchMatch[] = [];
		this.cachedSearchSections.forEach((section, pageIndex) => {
			if (!section.text) return;
			const lower = section.text.toLowerCase();
			let occ = 0;
			for (let pos = lower.indexOf(qLower); pos >= 0; pos = lower.indexOf(qLower, pos + qLower.length)) {
				const slotEl = this.pageSlots.get(pageIndex);
				slotEl?.classList.add("ne-hwp-search-hit");
				const idx = results.length;
				results.push({
					match: { id: `hwp-match-${idx + 1}`, index: idx, locationLabel: section.locationLabel, subpath: section.subpath, snippet: buildSnippet(section.text, pos, trimmed.length, 36, true), element: slotEl },
					pageIndex,
					occurrenceInPage: occ++,
				});
			}
		});
		this.searchMatches = results;
		return results.map((r) => r.match);
	}

	highlightMatch(matchIndex: number): void {
		for (const slot of this.pageSlots.values()) {
			slot.classList.remove("ne-hwp-search-active");
			if (this.layoutMode === "continuous") unwrapMarks(slot.querySelectorAll<HTMLElement>("mark.ne-hwp-search-mark"));
		}
		const target = this.searchMatches[matchIndex];
		if (!target || !this.activeSearchQuery) {
			this.activeSearchMatchIndex = -1;
			return;
		}
		this.activeSearchMatchIndex = matchIndex;
		this.jumpToPage(target.pageIndex);
		const slotEl = this.pageSlots.get(target.pageIndex);
		if (!slotEl) return;
		slotEl.classList.add("ne-hwp-search-active");
		if (this.layoutMode === "continuous" && slotEl.getAttribute("data-rendered") === "true") {
			this.applyContinuousHighlightForSlot(slotEl, target.occurrenceInPage);
		}
	}

	clearSearch(): void {
		this.activeSearchQuery = "";
		this.activeSearchMatchIndex = -1;
		this.searchMatches = [];
		for (const slot of this.pageSlots.values()) {
			slot.classList.remove("ne-hwp-search-hit", "ne-hwp-search-active");
			unwrapMarks(slot.querySelectorAll<HTMLElement>("mark.ne-hwp-search-mark"));
		}
	}

	setZoom(scale: number): void {
		this.zoom = clamp(Number(scale.toFixed(2)), 0.5, 3);
		this.zoomFitMode = this.zoom === 1 ? "fit-width" : "custom";
		this.applyZoomStyles();
		this.updateControlsState();
	}
	getZoom(): number {
		return this.zoom;
	}
	prepareForPrint(): () => void {
		if (!this.disposed && !this.isEmbed) {
			const limit = Math.min(this.pageCount, 24);
			for (let p = 0; p < limit; p += 1) {
				this.ensurePageRendered(p);
			}
		}
		return () => {};
	}
	setLayoutMode(mode: WordLayoutMode): void {
		if (this.isEmbed || this.layoutMode === mode) return;
		this.layoutMode = mode;
		const prevQuery = this.activeSearchQuery;
		this.rebuildLayout();
		this.jumpToPage(this.currentPageIndex);
		if (prevQuery && this.search(prevQuery).length > 0) this.highlightMatch(0);
	}
	setThemeMode(mode: ViewerThemeMode): void { this.themeMode = mode; this.applyThemeClass(); }
	toMarkdown(): string {
		if (this.disposed) return "";
		if (this.doc) {
			return extractHwpMarkdownFromDocument(
				this.doc,
				this.equationsByPage,
				this.isEmbed ? this.getDisplayedPageIndices() : undefined
			);
		}
		if (this.isEmbed) {
			const pages = this.getDisplayedPageIndices();
			if (this.cachedPageMarkdowns) {
				return pages
					.map((p) => this.cachedPageMarkdowns?.[p] ?? "")
					.filter(Boolean)
					.join("\n\n")
					.trim();
			}
			if (this.pageCount === 1) return this.cachedMarkdown ?? "";
			return pages
				.map((p) => {
					const svg = this.cachedPageSvgs?.[p];
					return svg ? extractSvgPlainText(svg) : "";
				})
				.filter(Boolean)
				.join("\n\n")
				.trim();
		}
		return this.cachedMarkdown ?? "";
	}
	isDisposed(): boolean { return this.disposed; }

	destroy(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.layoutGeneration += 1;
		this.observer?.disconnect();
		this.observer = null;
		const hostWin = this.ownerDoc.defaultView ?? window;
		for (const id of this.activeTimers) hostWin.clearTimeout(id);
		this.activeTimers.clear();
		this.pageSlots.clear();
		this.renderedPages.clear();
		this.renderedRawSvgs.clear();
		this.searchMatches = [];
		this.cachedSearchSections = null;
		this.docPromise = null;
		if (this.doc) {
			try { this.doc.free(); } finally { this.doc = null; }
		}
		this.containerEl.replaceChildren();
	}
}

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

	private async persistSnapshotBestEffort(
		context: FormatRenderContext,
		doc: HwpDocument,
		pageCount: number,
		pageDims: HwpPageDimensions[],
		outline: DocumentOutlineItem[],
		equationsByPage: ReadonlyMap<number, HwpExtractedEquation[]>,
		pageSvgs: string[]
	): Promise<void> {
		const persistentCache = context.persistentCache;
		const fileMtime = context.fileMtime;
		const fileSize = context.fileSize;
		if (
			!persistentCache ||
			typeof fileMtime !== "number" ||
			typeof fileSize !== "number" ||
			pageCount <= 0 ||
			pageCount > HWP_CACHE_MAX_PAGES ||
			pageSvgs.length !== pageCount
		) {
			return;
		}
		try {
			let approxBytes = 0;
			for (const svg of pageSvgs) {
				approxBytes += svg.length * 2;
				if (approxBytes > HWP_CACHE_MAX_BYTES) return;
			}
			const pageMarkdowns: string[] = [];
			for (let p = 0; p < pageCount; p += 1) {
				const md = extractHwpMarkdownFromDocument(doc, equationsByPage, [p]);
				pageMarkdowns.push(md);
				approxBytes += md.length * 2;
				if (approxBytes > HWP_CACHE_MAX_BYTES) return;
			}
			const markdown = pageMarkdowns.filter(Boolean).join("\n\n").trim();
			approxBytes += markdown.length * 2;
			if (approxBytes > HWP_CACHE_MAX_BYTES) return;
			const searchSections = extractHwpSearchSectionsFromDocument(doc, equationsByPage);
			for (const sec of searchSections) {
				approxBytes += (sec.locationLabel.length + sec.subpath.length + sec.text.length) * 2;
				if (approxBytes > HWP_CACHE_MAX_BYTES) return;
			}

			const snapshot: CachedHwpDocumentSnapshot = {
				kind: HWP_CACHE_KIND,
				version: HWP_CACHE_VERSION,
				pageCount,
				pageDims,
				outline,
				equationsByPage: Array.from(equationsByPage.entries()),
				pageSvgs,
				markdown,
				pageMarkdowns,
				searchSections,
			};
			await persistentCache.setParsed(context.filePath, fileMtime, fileSize, snapshot, approxBytes);
		} catch {
			// Ignore persistent cache write failures.
		}
	}

	private async renderInternal(context: FormatRenderContext, isEmbed: boolean, target?: EmbedSubpathTarget): Promise<FormatRenderSession> {
		const rawBytes = new Uint8Array(context.data);
		const passwordUsed = context.password !== undefined;
		const persistentCache = context.persistentCache;
		const fileMtime = context.fileMtime;
		const fileSize = context.fileSize;
		const canPersist =
			!passwordUsed &&
			persistentCache !== undefined &&
			context.filePath.length > 0 &&
			typeof fileMtime === "number" &&
			Number.isFinite(fileMtime) &&
			typeof fileSize === "number" &&
			Number.isFinite(fileSize);

		if (canPersist) {
			try {
				const cachedRaw = await persistentCache.getParsed<CachedHwpDocumentSnapshot>(
					context.filePath,
					fileMtime,
					fileSize
				);
				const snapshot = validateCachedHwpSnapshot(cachedRaw);
				if (snapshot) {
					const resolved = isEmbed ? resolveHwpTargetPages(target, snapshot.pageCount, snapshot.outline) : [];
					const embedPageIndices = isEmbed ? (resolved.length > 0 ? resolved : [0]) : [];
					const hasAllTargetPages =
						!isEmbed || embedPageIndices.every((idx) => typeof snapshot.pageSvgs[idx] === "string");
					if (hasAllTargetPages) {
						const equationsByPage = new Map<number, HwpExtractedEquation[]>(
							snapshot.equationsByPage.map(([pageIdx, eqs]) => [pageIdx, eqs.map((eq) => ({ ...eq }))])
						);
						const outline = snapshot.outline.map((item) => ({ ...item }));
						const session = new HwpViewerSession({
							doc: null,
							rawBytes,
							cachedSnapshot: snapshot,
							context: isEmbed ? { ...context, wordLayout: "page", initialTarget: target } : context,
							equationsByPage,
							outline,
							isDistribution: isHwpDistributionDocument(rawBytes),
							isEmbed,
							embedPageIndices,
						});
						if (!isEmbed) context.onOutlineChange?.(outline);
						return session;
					}
				}
			} catch {
				// Ignore persistent cache read failures and fall back to WASM parsing.
			}
		}

		const doc = await openRhwpDocument(rawBytes, context.password);
		try {
			const outline = buildHwpOutline(doc);
			const pageCount = Math.max(0, doc.pageCount());
			const resolved = isEmbed ? resolveHwpTargetPages(target, pageCount, outline) : [];
			const equationsByPage = extractEquationsByPage(doc, rawBytes);
			const shouldCaptureLazily =
				canPersist && !passwordUsed && pageCount > HWP_CACHE_EAGER_MAX_PAGES && pageCount <= HWP_CACHE_MAX_PAGES;
			const session = new HwpViewerSession({
				doc,
				rawBytes,
				context: isEmbed ? { ...context, wordLayout: "page", initialTarget: target } : context,
				equationsByPage,
				outline,
				isDistribution: isHwpDistributionDocument(rawBytes),
				isEmbed,
				embedPageIndices: isEmbed ? (resolved.length > 0 ? resolved : pageCount > 0 ? [0] : []) : [],
				onAllPagesRendered: shouldCaptureLazily
					? (rawSvgs, pageDims) => {
						void this.persistSnapshotBestEffort(
							context,
							doc,
							pageCount,
							pageDims,
							outline,
							equationsByPage,
							rawSvgs
						);
					}
					: undefined,
			});

			if (canPersist && !passwordUsed && pageCount > 0 && pageCount <= HWP_CACHE_EAGER_MAX_PAGES) {
				try {
					const pageSvgs: string[] = [];
					let svgBytes = 0;
					let withinBudget = true;
					for (let p = 0; p < pageCount; p += 1) {
						const svg = session.getRenderedRawSvg(p) ?? doc.renderPageSvg(p);
						svgBytes += svg.length * 2;
						if (svgBytes > HWP_CACHE_MAX_BYTES) {
							withinBudget = false;
							break;
						}
						pageSvgs.push(svg);
					}
					if (withinBudget) {
						await this.persistSnapshotBestEffort(
							context,
							doc,
							pageCount,
							session.getPageDimensionsSnapshot(),
							outline,
							equationsByPage,
							pageSvgs
						);
					}
				} catch {
					// Ignore persistent cache capture failures.
				}
			}

			if (!isEmbed) context.onOutlineChange?.(outline);
			return session;
		} catch (error) {
			doc.free();
			throw error;
		}
	}

	render(context: FormatRenderContext): Promise<FormatRenderSession> {
		return this.renderInternal(context, false);
	}
	renderEmbed(context: FormatRenderContext & { target: EmbedSubpathTarget }): Promise<FormatRenderSession> {
		return this.renderInternal(context, true, context.target);
	}
	extractMarkdown(data: ArrayBuffer, password?: string): Promise<string> {
		return withHwpDoc(data, password, (doc, raw) => extractHwpMarkdownFromDocument(doc, extractEquationsByPage(doc, raw)));
	}
	extractSearchSections(data: ArrayBuffer, password?: string): Promise<IndexedDocumentSection[]> {
		return withHwpDoc(data, password, (doc, raw) => extractHwpSearchSectionsFromDocument(doc, extractEquationsByPage(doc, raw)));
	}
	async extractIndexData(data: ArrayBuffer, filePath: string, _ext: OfficeExtension, mtime: number, size: number): Promise<IndexedDocumentRecord | null> {
		try {
			return await withHwpDoc(data, undefined, (doc, raw) => ({
				path: filePath,
				mtime,
				size,
				family: "hwp" as const,
				title: getFileTitle(filePath),
				sections: extractHwpSearchSectionsFromDocument(doc, extractEquationsByPage(doc, raw)),
			}));
		} catch (error) {
			if (error instanceof PasswordRequiredError) return null;
			throw error;
		}
	}
}
