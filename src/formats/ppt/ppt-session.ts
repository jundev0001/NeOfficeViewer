import {
	formatLocationLink,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRenderSession,
	type SanitizationReport,
	type SessionLocationInfo,
	type SessionQuoteExcerpt,
	type ViewerThemeMode,
} from "../../contracts/types";
import { createMathWidget, preloadMathJax } from "../../core/math";
import { t } from "../../i18n";
import {
	buildSnippet,
	clamp,
	clearElement,
	copyTextToClipboard,
	highlightContainerMatches,
	makeBtn,
	makeEl,
	resolveSafeMediaBlobDataUrl,
	setCssVars,
	showNotice,
	unwrapMarks,
} from "../../utils/dom";
import { PPT_MATH_MARKER_PREFIX, type LoadedPptDeck, type PptMathPlaceholder, type PptSlideModel } from "./pptx-loader";

const PPT_MARKER_RE = /\u27E6NEOFFICE_PPT_MATH_(\d+)\u27E7/g;
const PROGRAMMATIC_LOCK_MS = 450;
const THUMB_SLOT_H = 104;
const THUMB_OVERSCAN = 4;
const THUMB_HYDRATE_BATCH_SIZE = 2;
const OVERVIEW_HYDRATE_BATCH_SIZE = 3;
const OVERVIEW_PREVIEW_MAX_W = 196;
const OVERVIEW_PREVIEW_MAX_H = 132;
const MAX_QUOTE_LENGTH = 600;
const MAX_PNG_EXPORT_WIDTH = 1920;
const SVG_NS = "http://www.w3.org/2000/svg";
const XHTML_NS = "http://www.w3.org/1999/xhtml";
const UNSAFE_URI_ATTRS = new Set(["href", "xlink:href", "src", "action", "formaction"]);
const DANGEROUS_URI_RE = /^(?:javascript|vbscript):/i;

function isDangerousUri(value: string): boolean {
	let cleaned = "";
	for (let i = 0; i < value.length; i += 1) {
		const code = value.charCodeAt(i);
		if (code > 32 && code !== 127) cleaned += value[i];
	}
	return DANGEROUS_URI_RE.test(cleaned);
}

function stripUnsafeNodesAndAttributes(root: Element): void {
	for (const el of Array.from(root.querySelectorAll("*"))) {
		if (el.localName.toLowerCase() === "script") {
			el.remove();
		}
	}
	const elements: Element[] = [root, ...Array.from(root.querySelectorAll("*"))];
	for (const el of elements) {
		for (const attr of Array.from(el.attributes)) {
			const lowerName = attr.name.toLowerCase();
			if (lowerName.startsWith("on") || (UNSAFE_URI_ATTRS.has(lowerName) && isDangerousUri(attr.value))) {
				el.removeAttribute(attr.name);
			}
		}
	}
}

function stripIllegalXmlControlChars(xml: string): string {
	let out = "";
	let last = 0;
	for (let i = 0; i < xml.length; i += 1) {
		const code = xml.charCodeAt(i);
		const illegal = code < 0x20 && code !== 0x09 && code !== 0x0a && code !== 0x0d;
		if (illegal) {
			if (i > last) out += xml.slice(last, i);
			last = i + 1;
		}
	}
	return last === 0 ? xml : out + xml.slice(last);
}

function serializeElementXml(el: Element): string {
	if (typeof XMLSerializer !== "undefined") {
		return new XMLSerializer().serializeToString(el);
	}
	return el.outerHTML;
}

function ensureSvgRootNamespace(svgMarkup: string): string {
	const openTagEnd = svgMarkup.indexOf(">");
	if (openTagEnd < 0) return svgMarkup;
	const openTag = svgMarkup.slice(0, openTagEnd + 1);
	const rest = svgMarkup.slice(openTagEnd + 1);
	if (/\bxmlns\s*=\s*["']http:\/\/www\.w3\.org\/2000\/svg["']/i.test(openTag)) {
		return svgMarkup;
	}
	if (/\bxmlns\s*=\s*["'][^"']*["']/i.test(openTag)) {
		return `${openTag.replace(/\bxmlns\s*=\s*["'][^"']*["']/i, `xmlns="${SVG_NS}"`)}${rest}`;
	}
	return `${openTag.replace(/^<svg\b/i, `<svg xmlns="${SVG_NS}"`)}${rest}`;
}

export function classifyPptTouchSwipe(
	dx: number,
	dy: number,
	elapsedMs: number,
	currentZoom: number
): -1 | 0 | 1 {
	if (
		!Number.isFinite(dx) ||
		!Number.isFinite(dy) ||
		!Number.isFinite(elapsedMs) ||
		!Number.isFinite(currentZoom)
	) {
		return 0;
	}
	if (currentZoom > 1.05 || elapsedMs > 600 || elapsedMs < 0) return 0;
	const absDx = Math.abs(dx);
	if (absDx < 48 || absDx <= Math.abs(dy) * 1.5) return 0;
	return dx < 0 ? 1 : -1;
}

const BLOB_CSS_URL_RE = /url\(\s*(["']?)(blob:[^\s"')]+)\1\s*\)/gi;

function imageElementToPngDataUrl(img: HTMLImageElement): string | null {
	const w = img.naturalWidth;
	const h = img.naturalHeight;
	if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) return null;
	try {
		const canvas = createEl("canvas");
		canvas.width = w;
		canvas.height = h;
		const ctx = canvas.getContext("2d");
		if (!ctx) return null;
		ctx.drawImage(img, 0, 0, w, h);
		const url = canvas.toDataURL("image/png");
		return url.startsWith("data:") ? url : null;
	} catch {
		return null;
	}
}

async function resolveBlobUrlOffline(
	url: string,
	liveImages: ReadonlyMap<string, HTMLImageElement>
): Promise<string | null> {
	const registered = resolveSafeMediaBlobDataUrl(url);
	if (registered) return registered;

	const live = liveImages.get(url);
	if (live && live.complete && live.naturalWidth > 0 && live.naturalHeight > 0) {
		const encoded = imageElementToPngDataUrl(live);
		if (encoded) return encoded;
	}

	if (typeof Image === "undefined") return null;
	return await new Promise<string | null>((resolve) => {
		const img = new Image();
		img.onload = () => resolve(imageElementToPngDataUrl(img));
		img.onerror = () => resolve(null);
		img.src = url;
	});
}

/**
 * Clones `slideEl`, inlines any `blob:` image or CSS `url(blob:...)` references into `data:` URLs
 * completely offline (without `fetch()` or `XMLHttpRequest`), and serializes to a self-contained SVG
 * safe for rendering through `<img>` -> `<canvas>` PNG export.
 */
export async function buildSlidePngSvg(
	slideEl: HTMLElement,
	width: number,
	height: number,
	blobResolver?: (url: string) => Promise<string | null>
): Promise<string> {
	const snapshot = slideEl.cloneNode(true) as HTMLElement;
	stripUnsafeNodesAndAttributes(snapshot);

	const liveImages = new Map<string, HTMLImageElement>();
	if (!blobResolver) {
		for (const img of Array.from(slideEl.querySelectorAll<HTMLImageElement>("img[src]"))) {
			const src = img.getAttribute("src") ?? "";
			if (src.startsWith("blob:") && !liveImages.has(src)) {
				liveImages.set(src, img);
			}
		}
	}

	const cache = new Map<string, Promise<string | null>>();
	const resolveBlob = (url: string): Promise<string | null> => {
		const cached = cache.get(url);
		if (cached) return cached;
		const promise = Promise.resolve(
			blobResolver ? blobResolver(url) : resolveBlobUrlOffline(url, liveImages)
		).catch(() => null);
		cache.set(url, promise);
		return promise;
	};

	const pending: Promise<void>[] = [];
	const elements: Element[] = [snapshot, ...Array.from(snapshot.querySelectorAll("*"))];
	for (const el of elements) {
		const tag = el.localName.toLowerCase();
		for (const attr of Array.from(el.attributes)) {
			const value = attr.value;
			if (!value.includes("blob:")) continue;
			const attrName = attr.name.toLowerCase();
			const attrLocal = attr.localName.toLowerCase();
			if ((tag === "img" && attrName === "src") || (tag === "image" && attrLocal === "href")) {
				if (value.startsWith("blob:")) {
					pending.push(
						resolveBlob(value).then((dataUrl) => {
							if (dataUrl) attr.value = dataUrl;
						})
					);
				}
			} else if (attrName === "style" || attrName === "fill" || attrName === "stroke") {
				const urls = Array.from(value.matchAll(BLOB_CSS_URL_RE), (match) => match[2] ?? "").filter(Boolean);
				if (urls.length === 0) continue;
				pending.push(
					Promise.all(urls.map(resolveBlob)).then((resolved) => {
						let idx = 0;
						attr.value = value.replace(BLOB_CSS_URL_RE, (full) => {
							const dataUrl = resolved[idx++];
							return dataUrl ? `url("${dataUrl}")` : full;
						});
					})
				);
			}
		}
	}

	if (pending.length > 0) {
		await Promise.all(pending);
	}
	return buildSlideForeignObjectSvg(snapshot, width, height);
}

export function buildSlideForeignObjectSvg(slideEl: HTMLElement, width: number, height: number): string {
	const safeWidth = Number.isFinite(width) && width > 0 ? Math.round(width) : 960;
	const safeHeight = Number.isFinite(height) && height > 0 ? Math.round(height) : 540;

	const legacySvgs = slideEl.querySelectorAll(".ne-ppt-legacy-svg");
	if (legacySvgs.length === 1 && legacySvgs[0] && legacySvgs[0].localName.toLowerCase() === "svg") {
		const svgClone = legacySvgs[0].cloneNode(true) as Element;
		stripUnsafeNodesAndAttributes(svgClone);
		svgClone.setAttribute("width", String(safeWidth));
		svgClone.setAttribute("height", String(safeHeight));
		if (!svgClone.hasAttribute("viewBox")) {
			svgClone.setAttribute("viewBox", `0 0 ${safeWidth} ${safeHeight}`);
		}
		return stripIllegalXmlControlChars(ensureSvgRootNamespace(serializeElementXml(svgClone)));
	}

	const clone = slideEl.cloneNode(true) as HTMLElement;
	stripUnsafeNodesAndAttributes(clone);
	const serialized = serializeElementXml(clone);
	const svg =
		`<svg xmlns="${SVG_NS}" width="${safeWidth}" height="${safeHeight}" viewBox="0 0 ${safeWidth} ${safeHeight}">` +
		`<foreignObject width="${safeWidth}" height="${safeHeight}">` +
		`<div xmlns="${XHTML_NS}" style="width:${safeWidth}px;height:${safeHeight}px;margin:0;padding:0;overflow:hidden;position:relative;background-color:#ffffff;">` +
		`${serialized}` +
		`</div>` +
		`</foreignObject>` +
		`</svg>`;
	return stripIllegalXmlControlChars(svg);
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

export interface PptSessionInit {
	containerEl: HTMLElement;
	filePath: string;
	deck: LoadedPptDeck;
	themeMode: ViewerThemeMode;
	enableMathClickCopy: boolean;
	embedRange?: { startIndex: number; endIndex: number };
	embedSingle?: boolean;
	initialRailVisible?: boolean;
	initialEquationsBarVisible?: boolean;
	onRailToggle?: (visible: boolean) => void;
	onEquationsBarToggle?: (visible: boolean) => void;
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
	onReleaseDeck?: () => void;
}

interface RenderedThumbEntry {
	slotEl: HTMLElement;
	previewBox: HTMLElement;
	hydrated: boolean;
	dispose: (() => void) | null;
}

interface OverviewCardEntry {
	slideIndex: number;
	cardEl: HTMLButtonElement;
	previewBox: HTMLElement;
	hydrated: boolean;
}

interface InternalPptSearchHit {
	match: DocumentSearchMatch;
	slideIndex: number;
	inSpeakerNotes: boolean;
	query: string;
}

function syncToggleBtn(btn: Element | null, active: boolean): void {
	if (!btn) return;
	btn.classList.toggle("is-active", active);
	btn.setAttribute("aria-pressed", String(active));
}

function hydrateFallbackMathMarkers(
	root: HTMLElement,
	placeholders: ReadonlyMap<number, PptMathPlaceholder>,
	enableMathClickCopy: boolean
): void {
	if (placeholders.size === 0) return;
	void preloadMathJax();
	const doc = root.ownerDocument;
	const walker = doc.createTreeWalker(root, NodeFilter.SHOW_TEXT);
	const targets: Text[] = [];
	for (let n = walker.nextNode(); n; n = walker.nextNode()) {
		if (n.nodeValue?.includes(PPT_MATH_MARKER_PREFIX)) targets.push(n as Text);
	}
	for (const textNode of targets) {
		const raw = textNode.nodeValue ?? "";
		PPT_MARKER_RE.lastIndex = 0;
		let m = PPT_MARKER_RE.exec(raw);
		if (!m) continue;
		const frag = createFragment();
		let last = 0;
		while (m) {
			if (m.index > last) frag.appendChild(doc.createTextNode(raw.slice(last, m.index)));
			const meta = placeholders.get(Number.parseInt(m[1] ?? "-1", 10));
			frag.appendChild(meta ? createMathWidget({ latex: meta.latex, display: false, enableClickCopy: enableMathClickCopy }) : doc.createTextNode(m[0]));
			last = m.index + m[0].length;
			m = PPT_MARKER_RE.exec(raw);
		}
		if (last < raw.length) frag.appendChild(doc.createTextNode(raw.slice(last)));
		textNode.parentNode?.replaceChild(frag, textNode);
	}
}

export class PptRenderSession implements FormatRenderSession {
	readonly family = "ppt" as const;
	readonly sanitizationReport: SanitizationReport;
	private readonly filePath: string;
	private readonly deck: LoadedPptDeck;
	private readonly enableMathClickCopy: boolean;
	private readonly onRailToggle?: (visible: boolean) => void;
	private readonly onEquationsBarToggle?: (visible: boolean) => void;
	private readonly onReleaseDeck?: () => void;
	private readonly minSlideIndex: number;
	private readonly maxSlideIndex: number;
	private readonly isEmbedSingle: boolean;
	private readonly isEmbedRange: boolean;
	private readonly rootEl: HTMLElement;
	private readonly railEl: HTMLElement | null = null;
	private readonly railTrackEl: HTMLElement | null = null;
	private readonly slideViewportEl: HTMLElement;
	private readonly slideFrameEl: HTMLElement;
	private readonly slideCanvasEl: HTMLElement;
	private readonly equationsBarEl: HTMLElement;
	private readonly equationsListEl: HTMLElement;
	private readonly notesDrawerEl: HTMLElement;
	private readonly notesBodyEl: HTMLElement;
	private readonly notesCopyBtnEl: HTMLButtonElement;
	private readonly prevBtnEl: HTMLButtonElement | null = null;
	private readonly nextBtnEl: HTMLButtonElement | null = null;
	private readonly slideInputEl: HTMLInputElement | null = null;
	private readonly counterTotalEl: HTMLElement | null = null;
	private readonly railToggleBtnEl: HTMLButtonElement | null = null;
	private readonly gridToggleBtnEl: HTMLButtonElement | null = null;
	private readonly equationsToggleBtnEl: HTMLButtonElement | null = null;
	private readonly notesToggleBtnEl: HTMLButtonElement | null = null;
	private readonly copyPngBtnEl: HTMLButtonElement | null = null;
	private readonly focusToggleBtnEl: HTMLButtonElement | null = null;
	private readonly fullscreenToggleBtnEl: HTMLButtonElement | null = null;
	private readonly focusFloatingBarEl: HTMLElement | null = null;
	private readonly focusPrevBtnEl: HTMLButtonElement | null = null;
	private readonly focusCounterEl: HTMLElement | null = null;
	private readonly focusNextBtnEl: HTMLButtonElement | null = null;
	private readonly focusFullscreenBtnEl: HTMLButtonElement | null = null;
	private readonly outline: DocumentOutlineItem[];
	private readonly renderedThumbs = new Map<number, RenderedThumbEntry>();
	private readonly pendingThumbQueue: number[] = [];
	private readonly pendingThumbSet = new Set<number>();
	private readonly overviewCards = new Map<number, OverviewCardEntry>();
	private readonly overviewDisposers: Array<() => void> = [];
	private readonly pendingOverviewQueue: number[] = [];
	private readonly pendingOverviewSet = new Set<number>();

	private currentSlideIndex: number;
	private activeSlideDispose: (() => void) | null = null;
	private thumbDrainRafId: number | null = null;
	private overviewOverlayEl: HTMLElement | null = null;
	private overviewGridEl: HTMLElement | null = null;
	private overviewCountEl: HTMLElement | null = null;
	private overviewDrainRafId: number | null = null;
	private overviewGridOpen = false;
	private railVisible = true;
	private equationsBarVisible = true;
	private speakerNotesVisible = false;
	private focusMode = false;
	private fullscreenActive = false;
	private focusAncestorEl: HTMLElement | null = null;
	private fitScale = 1;
	private zoom = 1;
	private navVersion = 0;
	private programmaticLockUntil = 0;
	private searchHits: InternalPptSearchHit[] = [];
	private activeSearchMarks: HTMLElement[] = [];
	private keydownListener: ((evt: KeyboardEvent) => void) | null = null;
	private wheelListener: ((evt: WheelEvent) => void) | null = null;
	private touchStartListener: ((evt: TouchEvent) => void) | null = null;
	private touchMoveListener: ((evt: TouchEvent) => void) | null = null;
	private touchEndListener: ((evt: TouchEvent) => void) | null = null;
	private touchCancelListener: ((evt: TouchEvent) => void) | null = null;
	private touchStartX: number | null = null;
	private touchStartY: number | null = null;
	private touchStartTime: number | null = null;
	private touchMulti = false;
	private pinchStartDist: number | null = null;
	private pinchStartZoom = 1;
	private railScrollListener: (() => void) | null = null;
	private fullscreenDoc: Document | null = null;
	private fullscreenChangeListener: (() => void) | null = null;
	private resizeObserver: ResizeObserver | null = null;
	private destroyed = false;

	constructor(init: PptSessionInit) {
		this.filePath = init.filePath;
		this.deck = init.deck;
		this.sanitizationReport = init.deck.sanitizationReport;
		this.enableMathClickCopy = init.enableMathClickCopy;
		this.onRailToggle = init.onRailToggle;
		this.onEquationsBarToggle = init.onEquationsBarToggle;
		this.onReleaseDeck = init.onReleaseDeck;
		this.railVisible = init.initialRailVisible ?? true;
		this.equationsBarVisible = init.initialEquationsBarVisible ?? true;
		this.isEmbedSingle = Boolean(init.embedSingle);
		this.isEmbedRange = Boolean(init.embedRange);

		const total = Math.max(0, init.deck.slides.length);
		this.minSlideIndex = init.embedRange && total > 0 ? clamp(init.embedRange.startIndex, 0, total - 1) : 0;
		this.maxSlideIndex = init.embedRange && total > 0 ? clamp(init.embedRange.endIndex, this.minSlideIndex, total - 1) : Math.max(0, total - 1);
		this.currentSlideIndex = this.minSlideIndex;
		this.outline = init.deck.slides.map((s) => ({
			id: `slide-${s.slideNumber}`,
			title: `${s.slideNumber}. ${s.title}`,
			level: 1,
			subpath: `#slide=${s.slideNumber}`,
			target: { kind: "slide", slide: s.slideNumber },
		}));

		const doc = init.containerEl.ownerDocument;
		clearElement(init.containerEl);
		const rootCls = this.isEmbedSingle ? "ne-ppt-root ne-ppt-embed-single" : this.isEmbedRange ? "ne-ppt-root ne-ppt-embed-range" : "ne-ppt-root";
		this.rootEl = makeEl(doc, "div", rootCls);
		this.rootEl.tabIndex = 0;

		const isFullViewer = !this.isEmbedSingle && !this.isEmbedRange;
		if (isFullViewer) {
			this.railEl = makeEl(
				doc,
				"aside",
				this.railVisible ? "ne-ppt-rail" : "ne-ppt-rail ne-ppt-hidden",
				undefined,
				{ "aria-label": t("ppt.thumbnails") }
			);
			this.railTrackEl = makeEl(doc, "div", "ne-ppt-rail-track");
			this.railTrackEl.style.setProperty("--ne-ppt-rail-height", `${total * THUMB_SLOT_H}px`);
			this.railEl.appendChild(this.railTrackEl);
			this.rootEl.appendChild(this.railEl);
		}

		const stageAreaEl = makeEl(doc, "div", "ne-ppt-stage-area");
		if (!this.isEmbedSingle) {
			const navBar = makeEl(doc, "div", "ne-ppt-nav-bar");
			const navControls = makeEl(doc, "div", "ne-ppt-nav-group");
			this.prevBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-prev-btn", t("ppt.previous"), () => this.stepSlide(-1), { "aria-label": t("ppt.previousAria") });
			const counterEl = makeEl(doc, "span", "ne-ppt-counter");
			const slideInput = makeEl(doc, "input", "ne-ppt-slide-input", undefined, { inputmode: "numeric", "aria-label": t("ppt.jumpAria") });
			slideInput.type = "number";
			slideInput.min = String(total > 0 ? this.minSlideIndex + 1 : 0);
			slideInput.max = String(total > 0 ? this.maxSlideIndex + 1 : 0);
			slideInput.addEventListener("focus", () => slideInput.select());
			slideInput.addEventListener("click", () => slideInput.select());
			slideInput.addEventListener("keydown", (evt: KeyboardEvent) => {
				if (evt.key !== "Enter" && evt.key !== "Escape") return;
				evt.preventDefault();
				evt.stopPropagation();
				if (evt.key === "Enter") this.commitSlideInput();
				else slideInput.value = String(this.deck.slides.length > 0 ? this.currentSlideIndex + 1 : 0);
				slideInput.blur();
			});
			slideInput.addEventListener("change", () => this.commitSlideInput());
			slideInput.addEventListener("blur", () => this.commitSlideInput());
			this.slideInputEl = slideInput;
			this.counterTotalEl = makeEl(doc, "span", "ne-ppt-counter-total");
			counterEl.append(makeEl(doc, "span", "ne-ppt-counter-label", t("ppt.slideLabel")), slideInput, this.counterTotalEl);
			this.nextBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-next-btn", t("ppt.next"), () => this.stepSlide(1), { "aria-label": t("ppt.nextAria") });
			navControls.append(this.prevBtnEl, counterEl, this.nextBtnEl);
			navBar.appendChild(navControls);

			if (isFullViewer) {
				const actions = makeEl(doc, "div", "ne-ppt-nav-group");
				this.railToggleBtnEl = makeBtn(
					doc,
					this.railVisible ? "ne-ppt-btn ne-ppt-rail-toggle-btn is-active" : "ne-ppt-btn ne-ppt-rail-toggle-btn",
					t("ppt.thumbnails"),
					() => this.toggleThumbnailsRail(),
					{ "aria-pressed": String(this.railVisible), "aria-label": t("ppt.thumbnailsAria") }
				);
				this.gridToggleBtnEl = makeBtn(
					doc,
					"ne-ppt-btn ne-ppt-grid-toggle-btn",
					t("ppt.overviewGrid"),
					() => this.toggleOverviewGrid(),
					{ "aria-pressed": "false", "aria-label": t("ppt.overviewGridAria") }
				);
				this.equationsToggleBtnEl = makeBtn(
					doc,
					this.equationsBarVisible ? "ne-ppt-btn ne-ppt-equations-toggle-btn is-active" : "ne-ppt-btn ne-ppt-equations-toggle-btn",
					t("ppt.equations"),
					() => this.toggleEquationsBar(),
					{ "aria-pressed": String(this.equationsBarVisible), "aria-label": t("ppt.equationsAria") }
				);
				this.notesToggleBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-notes-toggle-btn", t("ppt.speakerNotes"), () => this.toggleSpeakerNotes(!this.speakerNotesVisible), { "aria-pressed": "false" });
				const copyLinkBtn = makeBtn(doc, "ne-ppt-btn", t("ppt.copySlideLink"), () => {
					void copyTextToClipboard(formatLocationLink(this.filePath, { kind: "slide", slide: this.currentSlideIndex + 1 }), t("ppt.copiedSlideLink"));
				});
				this.copyPngBtnEl = makeBtn(
					doc,
					"ne-ppt-btn ne-ppt-copy-png-btn",
					t("ppt.copyPng"),
					() => {
						void this.copyActiveSlideAsPng();
					},
					{ "aria-label": t("ppt.copyPngAria") }
				);
				this.focusToggleBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-focus-toggle-btn", t("ppt.focus"), () => this.toggleFocusMode(), { "aria-pressed": "false", "aria-label": t("ppt.focusAria") });
				this.fullscreenToggleBtnEl = makeBtn(
					doc,
					"ne-ppt-btn ne-ppt-fullscreen-btn",
					t("ppt.fullscreen"),
					() => {
						void this.toggleFullscreen();
					},
					{ "aria-pressed": "false", "aria-label": t("ppt.fullscreenAria") }
				);
				actions.append(
					this.railToggleBtnEl,
					this.gridToggleBtnEl,
					this.equationsToggleBtnEl,
					this.notesToggleBtnEl,
					copyLinkBtn,
					this.copyPngBtnEl,
					this.focusToggleBtnEl,
					this.fullscreenToggleBtnEl
				);
				navBar.appendChild(actions);
			}
			stageAreaEl.appendChild(navBar);
		}

		this.slideViewportEl = makeEl(doc, "div", "ne-ppt-slide-viewport");
		this.slideFrameEl = makeEl(doc, "div", "ne-ppt-slide-frame ne-office-paper");
		setCssVars(this.slideFrameEl, { "--ne-ppt-width": `${init.deck.width}px`, "--ne-ppt-height": `${init.deck.height}px`, "--ne-ppt-effective-scale": "1" });
		this.slideCanvasEl = makeEl(doc, "div", "ne-ppt-slide-canvas");
		this.slideFrameEl.appendChild(this.slideCanvasEl);
		this.slideViewportEl.appendChild(this.slideFrameEl);

		this.equationsBarEl = makeEl(doc, "section", "ne-ppt-equations-bar ne-ppt-hidden", undefined, { "aria-label": t("ppt.equations") });
		this.equationsListEl = makeEl(doc, "div", "ne-ppt-equations-list");
		this.equationsBarEl.append(makeEl(doc, "div", "ne-ppt-equations-header", t("ppt.equationsHeader")), this.equationsListEl);

		this.notesDrawerEl = makeEl(doc, "section", "ne-ppt-notes-drawer ne-ppt-hidden", undefined, { "aria-label": t("ppt.speakerNotes") });
		const notesHeader = makeEl(doc, "div", "ne-ppt-notes-header");
		this.notesCopyBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-notes-copy-btn", t("ppt.copyNotesWithLink"), () => {
			const slide = this.getCurrentSlideModel();
			if (slide?.speakerNotes) {
				void copyTextToClipboard(`${slide.speakerNotes}\n\n${formatLocationLink(this.filePath, { kind: "slide", slide: slide.slideNumber })}`, t("ppt.copiedNotesWithLink"));
			}
		});
		notesHeader.append(makeEl(doc, "span", "ne-ppt-notes-title", t("ppt.speakerNotes")), this.notesCopyBtnEl);
		this.notesBodyEl = makeEl(doc, "div", "ne-ppt-notes-body");
		this.notesDrawerEl.append(notesHeader, this.notesBodyEl);
		stageAreaEl.append(this.slideViewportEl, this.equationsBarEl, this.notesDrawerEl);
		this.rootEl.appendChild(stageAreaEl);

		if (isFullViewer) {
			this.focusFloatingBarEl = makeEl(doc, "div", "ne-ppt-focus-floating-bar ne-ppt-hidden", undefined, { "aria-label": t("ppt.focusControlsAria") });
			this.focusPrevBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-focus-prev-btn", t("ppt.prevShort"), () => this.stepSlide(-1), { "aria-label": t("ppt.previousAria") });
			this.focusCounterEl = makeEl(doc, "span", "ne-ppt-focus-counter");
			this.focusNextBtnEl = makeBtn(doc, "ne-ppt-btn ne-ppt-focus-next-btn", t("ppt.next"), () => this.stepSlide(1), { "aria-label": t("ppt.nextAria") });
			this.focusFullscreenBtnEl = makeBtn(
				doc,
				"ne-ppt-btn ne-ppt-fullscreen-btn",
				t("ppt.fullscreen"),
				() => {
					void this.toggleFullscreen();
				},
				{ "aria-pressed": "false", "aria-label": t("ppt.fullscreenAria") }
			);
			const focusExitBtn = makeBtn(doc, "ne-ppt-btn ne-ppt-focus-exit-btn", t("ppt.exitFocus"), () => this.toggleFocusMode(false), { "aria-label": t("ppt.exitFocusAria") });
			this.focusFloatingBarEl.append(
				this.focusPrevBtnEl,
				this.focusCounterEl,
				this.focusNextBtnEl,
				this.focusFullscreenBtnEl,
				focusExitBtn
			);
			this.rootEl.appendChild(this.focusFloatingBarEl);
		}

		init.containerEl.appendChild(this.rootEl);
		this.setThemeMode(init.themeMode);
		this.bindEvents();
		if (total > 0) {
			this.goToSlide(this.currentSlideIndex, false);
			if (this.railVisible) this.renderVisibleThumbnails();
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

	private resetTouchState(): void {
		this.touchStartX = null;
		this.touchStartY = null;
		this.touchStartTime = null;
		this.touchMulti = false;
		this.pinchStartDist = null;
	}

	private bindEvents(): void {
		if (!this.isEmbedSingle) {
			this.keydownListener = (evt: KeyboardEvent) => {
				if (this.destroyed) return;
				const target = evt.target as HTMLElement | null;
				if (target && (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.isContentEditable)) return;
				if (evt.key === "ArrowRight" || evt.key === "PageDown") { evt.preventDefault(); this.stepSlide(1); }
				else if (evt.key === "ArrowLeft" || evt.key === "PageUp") { evt.preventDefault(); this.stepSlide(-1); }
				else if (evt.key === "Home") { evt.preventDefault(); this.goToSlide(this.minSlideIndex, true); }
				else if (evt.key === "End") { evt.preventDefault(); this.goToSlide(this.maxSlideIndex, true); }
				else if (evt.key === "Escape") {
					if (this.overviewGridOpen) { evt.preventDefault(); this.toggleOverviewGrid(false); }
					else if (this.focusMode) { evt.preventDefault(); this.toggleFocusMode(false); }
				}
				else if (!evt.ctrlKey && !evt.metaKey && !evt.altKey) {
					const k = evt.key.toLowerCase();
					if (k === "g") {
						if (evt.shiftKey && !this.isEmbedRange) { evt.preventDefault(); this.toggleOverviewGrid(); }
						else if (!evt.shiftKey && this.slideInputEl && !this.focusMode && !this.overviewGridOpen) { evt.preventDefault(); this.slideInputEl.focus(); this.slideInputEl.select(); }
					}
					else if (k === "t" && !evt.shiftKey && !this.isEmbedRange) { evt.preventDefault(); this.toggleThumbnailsRail(); }
					else if (k === "f" && !this.isEmbedRange) {
						evt.preventDefault();
						if (evt.shiftKey) void this.toggleFullscreen();
						else this.toggleFocusMode();
					}
				}
			};
			this.rootEl.addEventListener("keydown", this.keydownListener);
			this.wheelListener = (evt: WheelEvent) => {
				if (this.destroyed || (!evt.ctrlKey && !evt.metaKey)) return;
				evt.preventDefault();
				if (evt.deltaY === 0) return;
				this.setZoom(this.zoom + (evt.deltaY < 0 ? 0.1 : -0.1));
			};
			this.slideViewportEl.addEventListener("wheel", this.wheelListener, { passive: false });

			this.touchStartListener = (evt: TouchEvent) => {
				if (this.destroyed) return;
				if (evt.touches.length === 1) {
					const t0 = evt.touches[0];
					if (!t0) return;
					this.touchStartX = t0.clientX;
					this.touchStartY = t0.clientY;
					this.touchStartTime = Date.now();
					this.touchMulti = false;
					this.pinchStartDist = null;
				} else if (evt.touches.length === 2) {
					this.touchMulti = true;
					const t0 = evt.touches[0];
					const t1 = evt.touches[1];
					if (t0 && t1) {
						const dist = Math.hypot(t1.clientX - t0.clientX, t1.clientY - t0.clientY);
						if (this.pinchStartDist === null && dist >= 10) {
							this.pinchStartDist = dist;
							this.pinchStartZoom = this.zoom;
						}
					}
				} else if (evt.touches.length > 2) {
					this.touchMulti = true;
					this.pinchStartDist = null;
				}
			};
			this.touchMoveListener = (evt: TouchEvent) => {
				if (this.destroyed) return;
				if (evt.touches.length === 2) {
					this.touchMulti = true;
					const t0 = evt.touches[0];
					const t1 = evt.touches[1];
					if (!t0 || !t1) return;
					const dist = Math.hypot(t1.clientX - t0.clientX, t1.clientY - t0.clientY);
					if (this.pinchStartDist === null && dist >= 10) {
						this.pinchStartDist = dist;
						this.pinchStartZoom = this.zoom;
					}
					if (this.pinchStartDist !== null && Number.isFinite(dist)) {
						evt.preventDefault();
						this.setZoom(this.pinchStartZoom * (dist / this.pinchStartDist));
					}
				} else if (evt.touches.length > 2) {
					this.touchMulti = true;
					this.pinchStartDist = null;
				}
			};
			this.touchEndListener = (evt: TouchEvent) => {
				if (this.destroyed) return;
				if (evt.touches.length < 2) {
					this.pinchStartDist = null;
				}
				if (evt.touches.length === 0) {
					if (
						!this.touchMulti &&
						this.touchStartX !== null &&
						this.touchStartY !== null &&
						this.touchStartTime !== null
					) {
						const changed = evt.changedTouches[0];
						if (changed) {
							const dx = changed.clientX - this.touchStartX;
							const dy = changed.clientY - this.touchStartY;
							const elapsedMs = Date.now() - this.touchStartTime;
							const dir = classifyPptTouchSwipe(dx, dy, elapsedMs, this.zoom);
							if (dir !== 0) {
								this.stepSlide(dir);
							}
						}
					}
					this.resetTouchState();
				}
			};
			this.touchCancelListener = () => {
				if (this.destroyed) return;
				this.resetTouchState();
			};
			this.slideViewportEl.addEventListener("touchstart", this.touchStartListener, { passive: true });
			this.slideViewportEl.addEventListener("touchmove", this.touchMoveListener, { passive: false });
			this.slideViewportEl.addEventListener("touchend", this.touchEndListener, { passive: true });
			this.slideViewportEl.addEventListener("touchcancel", this.touchCancelListener, { passive: true });
		}
		if (!this.isEmbedSingle && !this.isEmbedRange) {
			const doc = this.rootEl.ownerDocument;
			this.fullscreenDoc = doc;
			this.fullscreenChangeListener = () => {
				if (!this.destroyed) this.syncFullscreenState();
			};
			doc.addEventListener("fullscreenchange", this.fullscreenChangeListener);
		}
		if (this.railEl) {
			// Rail scroll ONLY refreshes virtualized thumbnails; never mutates currentSlideIndex (Issue #3).
			this.railScrollListener = () => { if (!this.destroyed) this.renderVisibleThumbnails(); };
			this.railEl.addEventListener("scroll", this.railScrollListener, { passive: true });
		}
		if (typeof ResizeObserver !== "undefined") {
			this.resizeObserver = new ResizeObserver(() => this.updateFitScale());
			this.resizeObserver.observe(this.slideViewportEl);
		}
	}

	private getOwnerWindow(): Window | null {
		return this.rootEl.ownerDocument.defaultView ?? (typeof window !== "undefined" ? window : null);
	}

	private enqueueThumbnail(idx: number): void {
		if (this.pendingThumbSet.has(idx)) return;
		this.pendingThumbSet.add(idx);
		this.pendingThumbQueue.push(idx);
	}

	private hydrateThumbnail(idx: number): boolean {
		if (this.destroyed) return false;
		const entry = this.renderedThumbs.get(idx);
		if (!entry || entry.hydrated) {
			this.pendingThumbSet.delete(idx);
			return false;
		}
		const slide = this.deck.slides[idx];
		if (!slide) {
			this.pendingThumbSet.delete(idx);
			return false;
		}
		this.pendingThumbSet.delete(idx);
		const doc = entry.previewBox.ownerDocument;
		const rendered = this.deck.renderSlideElement(idx, doc);
		hydrateFallbackMathMarkers(rendered.element, slide.mathPlaceholders, false);
		const scaledInner = makeEl(doc, "div", "ne-ppt-thumb-canvas");
		scaledInner.appendChild(rendered.element);
		entry.previewBox.appendChild(scaledInner);
		entry.dispose = rendered.dispose;
		entry.hydrated = true;
		return true;
	}

	private drainThumbBatch(): void {
		if (this.destroyed || !this.railVisible) return;
		let hydratedCount = 0;
		while (hydratedCount < THUMB_HYDRATE_BATCH_SIZE && this.pendingThumbQueue.length > 0) {
			const idx = this.pendingThumbQueue.shift();
			if (idx === undefined) break;
			if (!this.pendingThumbSet.delete(idx)) continue;
			if (this.hydrateThumbnail(idx)) hydratedCount += 1;
		}
		if (this.pendingThumbQueue.length > 0 && !this.destroyed && this.railVisible) {
			this.scheduleThumbDrain();
		}
	}

	private scheduleThumbDrain(): void {
		if (this.destroyed || !this.railVisible || this.thumbDrainRafId !== null || this.pendingThumbQueue.length === 0) {
			return;
		}
		const win = this.getOwnerWindow();
		if (win && typeof win.requestAnimationFrame === "function") {
			this.thumbDrainRafId = win.requestAnimationFrame(() => {
				this.thumbDrainRafId = null;
				this.drainThumbBatch();
			});
		} else {
			this.flushPendingThumbnails();
		}
	}

	private cancelThumbDrain(): void {
		if (this.thumbDrainRafId === null) return;
		const id = this.thumbDrainRafId;
		this.thumbDrainRafId = null;
		const win = this.getOwnerWindow();
		if (win && typeof win.cancelAnimationFrame === "function") {
			win.cancelAnimationFrame(id);
		}
	}

	flushPendingThumbnails(): void {
		this.cancelThumbDrain();
		if (this.destroyed || !this.railVisible) return;
		while (this.pendingThumbQueue.length > 0) {
			const idx = this.pendingThumbQueue.shift();
			if (idx === undefined) break;
			if (!this.pendingThumbSet.delete(idx)) continue;
			this.hydrateThumbnail(idx);
		}
	}

	private renderVisibleThumbnails(): void {
		if (!this.railEl || !this.railTrackEl || !this.railVisible || this.destroyed || this.deck.slides.length === 0) return;
		const total = this.deck.slides.length;
		const scrollTop = this.railEl.scrollTop || 0;
		const first = Math.max(0, Math.floor(scrollTop / THUMB_SLOT_H) - THUMB_OVERSCAN);
		const last = Math.min(total - 1, Math.ceil((scrollTop + (this.railEl.clientHeight || 600)) / THUMB_SLOT_H) + THUMB_OVERSCAN);

		let evictedAny = false;
		for (const [idx, entry] of Array.from(this.renderedThumbs.entries())) {
			if (idx < first || idx > last) {
				entry.dispose?.();
				entry.slotEl.remove();
				this.renderedThumbs.delete(idx);
				this.pendingThumbSet.delete(idx);
				evictedAny = true;
			}
		}
		if (evictedAny && this.pendingThumbQueue.length > 0) {
			let write = 0;
			for (let i = 0; i < this.pendingThumbQueue.length; i += 1) {
				const qIdx = this.pendingThumbQueue[i];
				if (qIdx !== undefined && this.pendingThumbSet.has(qIdx)) {
					this.pendingThumbQueue[write] = qIdx;
					write += 1;
				}
			}
			this.pendingThumbQueue.length = write;
			if (write === 0) this.cancelThumbDrain();
		}

		const doc = this.railEl.ownerDocument;
		const thumbScale = Math.min(144 / Math.max(1, this.deck.width), 82 / Math.max(1, this.deck.height));
		for (let idx = first; idx <= last; idx += 1) {
			const existing = this.renderedThumbs.get(idx);
			if (existing) {
				existing.slotEl.classList.toggle("is-active", idx === this.currentSlideIndex);
				if (!existing.hydrated) {
					if (idx === this.currentSlideIndex) this.hydrateThumbnail(idx);
					else this.enqueueThumbnail(idx);
				}
				continue;
			}
			const slide = this.deck.slides[idx];
			if (!slide) continue;
			const slotEl = makeBtn(doc, idx === this.currentSlideIndex ? "ne-ppt-thumb-item is-active" : "ne-ppt-thumb-item", "", () => this.goToSlide(idx, true), {
				"data-slide-index": String(idx),
				"aria-label": `Slide ${slide.slideNumber}: ${slide.title}`,
			});
			slotEl.style.setProperty("--ne-thumb-y", `${idx * THUMB_SLOT_H}px`);
			const previewBox = makeEl(doc, "div", "ne-ppt-thumb-preview ne-office-paper");
			setCssVars(previewBox, { "--ne-thumb-scale": String(thumbScale), "--ne-ppt-width": `${this.deck.width}px`, "--ne-ppt-height": `${this.deck.height}px` });
			slotEl.append(makeEl(doc, "span", "ne-ppt-thumb-num", String(slide.slideNumber)), previewBox);
			this.railTrackEl.appendChild(slotEl);
			this.renderedThumbs.set(idx, { slotEl, previewBox, hydrated: false, dispose: null });
			if (idx === this.currentSlideIndex) {
				this.hydrateThumbnail(idx);
			} else {
				this.enqueueThumbnail(idx);
			}
		}

		if (this.pendingThumbQueue.length > 0) {
			this.scheduleThumbDrain();
		}
	}

	private ensureActiveThumbnailVisible(): void {
		if (!this.railEl) return;
		const itemTop = this.currentSlideIndex * THUMB_SLOT_H;
		const viewH = this.railEl.clientHeight || 600;
		if (itemTop < this.railEl.scrollTop) this.railEl.scrollTop = itemTop;
		else if (itemTop + THUMB_SLOT_H > this.railEl.scrollTop + viewH) this.railEl.scrollTop = Math.max(0, itemTop + THUMB_SLOT_H - viewH);
	}

	stepSlide(delta: number): void {
		this.goToSlide(clamp(this.currentSlideIndex + delta, this.minSlideIndex, this.maxSlideIndex), true);
	}

	goToSlide(slideIndex: number, programmatic = true): boolean {
		if (this.destroyed || this.deck.slides.length === 0 || Number.isNaN(slideIndex)) return false;
		const normalized = Number.isFinite(slideIndex)
			? Math.trunc(slideIndex)
			: slideIndex < 0 ? this.minSlideIndex : this.maxSlideIndex;
		const clamped = clamp(normalized, this.minSlideIndex, this.maxSlideIndex);
		this.currentSlideIndex = clamped;
		const version = ++this.navVersion;
		if (programmatic) this.programmaticLockUntil = Date.now() + PROGRAMMATIC_LOCK_MS;

		this.clearActiveSlideSearchMarks();
		this.activeSlideDispose?.();
		this.activeSlideDispose = null;

		const doc = this.slideCanvasEl.ownerDocument;
		clearElement(this.slideCanvasEl);
		const rendered = this.deck.renderSlideElement(clamped, doc, (tIdx) => this.goToSlide(tIdx, true));
		if (version !== this.navVersion || this.destroyed) { rendered.dispose(); return false; }

		const slideModel = this.deck.slides[clamped] ?? null;
		if (slideModel) hydrateFallbackMathMarkers(rendered.element, slideModel.mathPlaceholders, this.enableMathClickCopy);
		this.slideCanvasEl.appendChild(rendered.element);
		this.slideCanvasEl.setAttribute("data-active-slide", String(clamped + 1));
		this.activeSlideDispose = rendered.dispose;

		this.updateNavigationChrome();
		this.updateEquationsBar(slideModel);
		this.updateSpeakerNotesDrawer(slideModel);
		if (this.railEl && this.railVisible) { this.ensureActiveThumbnailVisible(); this.renderVisibleThumbnails(); }
		this.syncOverviewActiveCard();
		return true;
	}

	private commitSlideInput(): void {
		if (!this.slideInputEl || this.destroyed || this.deck.slides.length === 0) return;
		const raw = this.slideInputEl.value.trim();
		const parsed = raw ? Number(raw) : Number.NaN;
		if (!Number.isFinite(parsed)) { this.slideInputEl.value = String(this.currentSlideIndex + 1); return; }
		const clamped = clamp(Math.trunc(parsed), this.minSlideIndex + 1, this.maxSlideIndex + 1);
		this.slideInputEl.value = String(clamped);
		if (clamped - 1 !== this.currentSlideIndex) this.goToSlide(clamped - 1, true);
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
			this.counterTotalEl.textContent = this.isEmbedRange && total > 0 ? `/ ${total} (${this.minSlideIndex + 1}–${this.maxSlideIndex + 1})` : `/ ${total}`;
		}
		if (this.focusCounterEl) this.focusCounterEl.textContent = `${slideNumber} / ${total}`;
		const atStart = total === 0 || this.currentSlideIndex <= this.minSlideIndex;
		const atEnd = total === 0 || this.currentSlideIndex >= this.maxSlideIndex;
		if (this.prevBtnEl) this.prevBtnEl.disabled = atStart;
		if (this.nextBtnEl) this.nextBtnEl.disabled = atEnd;
		if (this.focusPrevBtnEl) this.focusPrevBtnEl.disabled = atStart;
		if (this.focusNextBtnEl) this.focusNextBtnEl.disabled = atEnd;
		if (this.copyPngBtnEl) this.copyPngBtnEl.disabled = total === 0;
		if (this.gridToggleBtnEl) this.gridToggleBtnEl.disabled = total === 0;
	}

	private updateEquationsBar(slide: PptSlideModel | null): void {
		clearElement(this.equationsListEl);
		if (!this.equationsBarVisible || !slide || slide.equations.length === 0) {
			this.equationsBarEl.classList.add("ne-ppt-hidden");
			return;
		}
		this.equationsBarEl.classList.remove("ne-ppt-hidden");
		const doc = this.equationsListEl.ownerDocument;
		for (const eq of slide.equations) {
			const chipWrap = makeEl(doc, "div", "ne-ppt-equation-chip");
			chipWrap.appendChild(createMathWidget({ latex: eq.latex, display: false, enableClickCopy: this.enableMathClickCopy, tooltipText: "Click to copy LaTeX" }));
			this.equationsListEl.appendChild(chipWrap);
		}
	}

	private updateSpeakerNotesDrawer(slide: PptSlideModel | null): void {
		clearElement(this.notesBodyEl);
		const notes = slide?.speakerNotes?.trim() ?? "";
		const doc = this.notesBodyEl.ownerDocument;
		if (!notes) this.notesBodyEl.appendChild(makeEl(doc, "p", "ne-ppt-notes-empty", t("ppt.noSpeakerNotes")));
		else for (const line of notes.split("\n")) this.notesBodyEl.appendChild(makeEl(doc, "p", undefined, line));
		this.notesCopyBtnEl.disabled = !notes;
		this.notesDrawerEl.classList.toggle("ne-ppt-hidden", !this.speakerNotesVisible);
	}

	getOutline(): DocumentOutlineItem[] {
		return this.outline.map((item) => ({ ...item }));
	}

	getCurrentLocation(): SessionLocationInfo | null {
		if (this.destroyed || this.deck.slides.length === 0) return null;
		const slide = this.currentSlideIndex + 1;
		return {
			target: { kind: "slide", slide },
			label: `Slide ${slide}`,
		};
	}

	getQuoteExcerpt(): SessionQuoteExcerpt | null {
		const loc = this.getCurrentLocation();
		const slide = this.getCurrentSlideModel();
		if (!loc || !slide) return null;

		const selected = getSelectedTextWithin(this.rootEl);
		if (selected) {
			return { text: selected, target: loc.target, label: loc.label };
		}

		const title = slide.title.trim();
		const body = slide.bodyText.trim();
		const eqLine = slide.equations
			.map((eq) => eq.latex.trim())
			.filter(Boolean)
			.map((latex) => `$${latex}$`)
			.join(" ");

		const textParts: string[] = [];
		if (title && (!body || !body.toLowerCase().startsWith(title.toLowerCase()))) {
			textParts.push(body || eqLine ? `**${title}**` : title);
		}
		if (body) textParts.push(body);

		let combined = textParts.join("\n\n").trim();
		if (eqLine) {
			if (!combined) {
				combined = eqLine;
			} else if (combined.length + 2 + eqLine.length <= MAX_QUOTE_LENGTH) {
				combined = `${combined}\n\n${eqLine}`;
			} else if (eqLine.length <= MAX_QUOTE_LENGTH - 80) {
				combined = `${truncateExcerpt(combined, MAX_QUOTE_LENGTH - eqLine.length - 2)}\n\n${eqLine}`;
			} else {
				combined = truncateExcerpt(`${combined}\n\n${eqLine}`, MAX_QUOTE_LENGTH);
			}
		}

		if (!combined && slide.speakerNotes.trim()) {
			combined = slide.speakerNotes.trim();
		}

		const excerpt = truncateExcerpt(combined, MAX_QUOTE_LENGTH);
		if (!excerpt) return null;
		return { text: excerpt, target: loc.target, label: loc.label };
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		if (this.destroyed) return false;
		if (target.kind === "slide") return this.goToSlide(target.slide - 1, true);
		return target.kind === "slide-range" ? this.goToSlide(target.startSlide - 1, true) : false;
	}

	private clearActiveSlideSearchMarks(): void {
		unwrapMarks(this.activeSearchMarks);
		this.activeSearchMarks = [];
	}

	search(query: string): DocumentSearchMatch[] {
		this.clearSearch();
		const trimmed = query.trim();
		if (!trimmed || this.destroyed) return [];
		const needle = trimmed.toLowerCase();
		const hits: InternalPptSearchHit[] = [];
		const scan = (slide: PptSlideModel, text: string, inSpeakerNotes: boolean): void => {
			const lower = text.toLowerCase();
			for (let pos = lower.indexOf(needle); pos >= 0; pos = lower.indexOf(needle, pos + trimmed.length)) {
				const idx = hits.length;
				hits.push({
					slideIndex: slide.index,
					inSpeakerNotes,
					query: trimmed,
					match: {
						id: `ppt-match-${idx}`,
						index: idx,
						locationLabel: inSpeakerNotes ? `Slide ${slide.slideNumber} (notes)` : `Slide ${slide.slideNumber}`,
						subpath: `#slide=${slide.slideNumber}`,
						snippet: buildSnippet(text, pos, trimmed.length, 30),
					},
				});
			}
		};
		for (const slide of this.deck.slides) {
			if (slide.index < this.minSlideIndex || slide.index > this.maxSlideIndex) continue;
			scan(slide, slide.bodyText, false);
			scan(slide, slide.speakerNotes, true);
		}
		this.searchHits = hits;
		return hits.map((h) => h.match);
	}

	highlightMatch(matchIndex: number): void {
		const hit = this.searchHits[matchIndex];
		if (!hit || this.destroyed) return;
		this.goToSlide(hit.slideIndex, true);
		const targetEl = hit.inSpeakerNotes ? (this.toggleSpeakerNotes(true), this.notesBodyEl) : this.slideCanvasEl;
		this.activeSearchMarks.push(...highlightContainerMatches(targetEl, hit.query, "ne-ppt-search-hit", "style, script, math"));
	}

	clearSearch(): void {
		this.clearActiveSlideSearchMarks();
		this.searchHits = [];
	}

	private updateFitScale(): void {
		const availW = Math.max(0, this.slideViewportEl.clientWidth - 20);
		const availH = Math.max(0, this.slideViewportEl.clientHeight - 20);
		const deckW = Math.max(1, this.deck.width);
		const deckH = Math.max(1, this.deck.height);
		// Auto-height embeds fit by width only so collapsed clientHeight never shrinks the slide.
		this.fitScale =
			!this.isEmbedSingle && !this.isEmbedRange && availW > 0 && availH > 0
				? Math.min(1, availW / deckW, availH / deckH)
				: availW > 0 ? Math.min(1, availW / deckW) : 1;
		this.slideFrameEl.style.setProperty("--ne-ppt-effective-scale", String(Math.max(0.1, Number((this.fitScale * this.zoom).toFixed(4)))));
	}

	private scheduleFitScale(): void {
		this.updateFitScale();
		const win = this.rootEl.ownerDocument.defaultView ?? (typeof window !== "undefined" ? window : null);
		win?.requestAnimationFrame?.(() => { if (!this.destroyed) this.updateFitScale(); });
	}

	setZoom(scale: number): void {
		this.zoom = clamp(Number(scale.toFixed(2)), 0.5, 3);
		this.updateFitScale();
	}

	getZoom(): number {
		return this.zoom;
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
		this.rootEl.setAttribute("data-theme-mode", mode);
	}

	toggleThumbnailsRail(visible?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange || !this.railEl) return;
		const next = visible ?? !this.railVisible;
		const changed = next !== this.railVisible;
		this.railVisible = next;
		this.railEl.classList.toggle("ne-ppt-hidden", !this.railVisible);
		syncToggleBtn(this.railToggleBtnEl, this.railVisible);
		if (this.railVisible) {
			this.ensureActiveThumbnailVisible();
			this.renderVisibleThumbnails();
		} else {
			this.cancelThumbDrain();
		}
		if (changed) this.onRailToggle?.(this.railVisible);
		this.scheduleFitScale();
	}

	toggleEquationsBar(visible?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange) return;
		const next = visible ?? !this.equationsBarVisible;
		const changed = next !== this.equationsBarVisible;
		this.equationsBarVisible = next;
		syncToggleBtn(this.equationsToggleBtnEl, this.equationsBarVisible);
		this.updateEquationsBar(this.getCurrentSlideModel());
		if (changed) this.onEquationsBarToggle?.(this.equationsBarVisible);
		this.scheduleFitScale();
	}

	toggleFocusMode(enabled?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange) return;
		const next = enabled ?? !this.focusMode;
		this.focusMode = next;
		this.rootEl.classList.toggle("ne-ppt-focus-mode", next);
		if (next) {
			const ancestor = this.rootEl.closest<HTMLElement>(".ne-office-viewer, .ne-office-view, .workspace-leaf-content");
			if (this.focusAncestorEl && this.focusAncestorEl !== ancestor) this.focusAncestorEl.classList.remove("ne-ppt-focus-mode");
			this.focusAncestorEl = ancestor;
			this.focusAncestorEl?.classList.add("ne-ppt-focus-mode");
			try { this.rootEl.focus({ preventScroll: true }); } catch { this.rootEl.focus(); }
		} else {
			this.focusAncestorEl?.classList.remove("ne-ppt-focus-mode");
			this.focusAncestorEl = null;
		}
		this.focusFloatingBarEl?.classList.toggle("ne-ppt-hidden", !next);
		syncToggleBtn(this.focusToggleBtnEl, next);
		this.scheduleFitScale();
	}

	isThumbnailsRailVisible(): boolean { return this.railVisible; }
	isEquationsBarVisible(): boolean { return this.equationsBarVisible; }
	isFocusMode(): boolean { return this.focusMode; }
	isFullscreen(): boolean { return this.fullscreenActive; }
	isOverviewGridOpen(): boolean { return this.overviewGridOpen; }

	toggleOverviewGrid(open?: boolean): void {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange) return;
		const next = open ?? !this.overviewGridOpen;
		if (next === this.overviewGridOpen) {
			syncToggleBtn(this.gridToggleBtnEl, this.overviewGridOpen);
			return;
		}
		if (next) {
			if (this.deck.slides.length === 0) return;
			this.openOverviewGrid();
		} else {
			this.closeOverviewGrid();
		}
	}

	private enqueueOverviewCard(idx: number): void {
		if (this.pendingOverviewSet.has(idx)) return;
		this.pendingOverviewSet.add(idx);
		this.pendingOverviewQueue.push(idx);
	}

	private hydrateOverviewCard(idx: number): boolean {
		if (this.destroyed || !this.overviewGridOpen) return false;
		const entry = this.overviewCards.get(idx);
		if (!entry || entry.hydrated) {
			this.pendingOverviewSet.delete(idx);
			return false;
		}
		const slide = this.deck.slides[idx];
		if (!slide) {
			this.pendingOverviewSet.delete(idx);
			return false;
		}
		this.pendingOverviewSet.delete(idx);
		const doc = entry.previewBox.ownerDocument;
		const rendered = this.deck.renderSlideElement(idx, doc);
		hydrateFallbackMathMarkers(rendered.element, slide.mathPlaceholders, false);
		const scaledInner = makeEl(doc, "div", "ne-ppt-overview-canvas");
		scaledInner.appendChild(rendered.element);
		entry.previewBox.appendChild(scaledInner);
		this.overviewDisposers.push(rendered.dispose);
		entry.hydrated = true;
		return true;
	}

	private drainOverviewBatch(): void {
		if (this.destroyed || !this.overviewGridOpen) return;
		let hydratedCount = 0;
		while (hydratedCount < OVERVIEW_HYDRATE_BATCH_SIZE && this.pendingOverviewQueue.length > 0) {
			const idx = this.pendingOverviewQueue.shift();
			if (idx === undefined) break;
			if (!this.pendingOverviewSet.delete(idx)) continue;
			if (this.hydrateOverviewCard(idx)) hydratedCount += 1;
		}
		if (this.pendingOverviewQueue.length > 0 && !this.destroyed && this.overviewGridOpen) {
			this.scheduleOverviewDrain();
		}
	}

	private scheduleOverviewDrain(): void {
		if (this.destroyed || !this.overviewGridOpen || this.overviewDrainRafId !== null || this.pendingOverviewQueue.length === 0) {
			return;
		}
		const win = this.getOwnerWindow();
		if (win && typeof win.requestAnimationFrame === "function") {
			this.overviewDrainRafId = win.requestAnimationFrame(() => {
				this.overviewDrainRafId = null;
				this.drainOverviewBatch();
			});
		} else {
			this.flushOverviewGrid();
		}
	}

	private cancelOverviewDrain(): void {
		if (this.overviewDrainRafId === null) return;
		const id = this.overviewDrainRafId;
		this.overviewDrainRafId = null;
		const win = this.getOwnerWindow();
		if (win && typeof win.cancelAnimationFrame === "function") {
			win.cancelAnimationFrame(id);
		}
	}

	flushOverviewGrid(): void {
		this.cancelOverviewDrain();
		if (this.destroyed || !this.overviewGridOpen) return;
		while (this.pendingOverviewQueue.length > 0) {
			const idx = this.pendingOverviewQueue.shift();
			if (idx === undefined) break;
			if (!this.pendingOverviewSet.delete(idx)) continue;
			this.hydrateOverviewCard(idx);
		}
	}

	private syncOverviewActiveCard(): void {
		if (!this.overviewGridOpen) return;
		for (const [idx, entry] of this.overviewCards.entries()) {
			const isActive = idx === this.currentSlideIndex;
			entry.cardEl.classList.toggle("is-active", isActive);
			if (isActive) entry.cardEl.setAttribute("aria-current", "true");
			else entry.cardEl.removeAttribute("aria-current");
		}
		if (this.overviewCountEl) {
			const slideCount = Math.max(0, this.maxSlideIndex - this.minSlideIndex + 1);
			this.overviewCountEl.textContent = `${this.currentSlideIndex + 1} / ${slideCount}`;
		}
	}

	private disposeOverviewContent(): void {
		this.cancelOverviewDrain();
		this.pendingOverviewQueue.length = 0;
		this.pendingOverviewSet.clear();
		for (const dispose of this.overviewDisposers) {
			try {
				dispose();
			} catch {
				// Ignore individual overview slide disposer failures during teardown.
			}
		}
		this.overviewDisposers.length = 0;
		this.overviewCards.clear();
		if (this.overviewGridEl) {
			clearElement(this.overviewGridEl);
		}
		if (this.overviewOverlayEl) {
			clearElement(this.overviewOverlayEl);
			this.overviewOverlayEl.remove();
			this.overviewOverlayEl = null;
		}
		this.overviewGridEl = null;
		this.overviewCountEl = null;
	}

	private openOverviewGrid(): void {
		this.disposeOverviewContent();
		this.overviewGridOpen = true;
		syncToggleBtn(this.gridToggleBtnEl, true);

		const doc = this.rootEl.ownerDocument;
		const slideCount = Math.max(0, this.maxSlideIndex - this.minSlideIndex + 1);
		const overlay = makeEl(doc, "div", "ne-ppt-overview-overlay", undefined, {
			role: "dialog",
			"aria-label": t("ppt.overviewGrid"),
			"aria-modal": "true",
		});
		const header = makeEl(doc, "div", "ne-ppt-overview-header");
		const heading = makeEl(doc, "div", "ne-ppt-overview-heading");
		const titleEl = makeEl(doc, "span", "ne-ppt-overview-title", t("ppt.overviewGrid"));
		const countEl = makeEl(doc, "span", "ne-ppt-overview-count", `${this.currentSlideIndex + 1} / ${slideCount}`);
		heading.append(titleEl, countEl);
		const closeBtn = makeBtn(
			doc,
			"ne-ppt-btn ne-ppt-overview-close-btn",
			t("ppt.closeGrid"),
			() => this.toggleOverviewGrid(false),
			{ "aria-label": t("ppt.closeGrid") }
		);
		header.append(heading, closeBtn);

		const grid = makeEl(doc, "div", "ne-ppt-overview-grid");
		overlay.append(header, grid);
		this.overviewOverlayEl = overlay;
		this.overviewGridEl = grid;
		this.overviewCountEl = countEl;

		const overviewScale = Math.min(
			OVERVIEW_PREVIEW_MAX_W / Math.max(1, this.deck.width),
			OVERVIEW_PREVIEW_MAX_H / Math.max(1, this.deck.height)
		);

		for (let idx = this.minSlideIndex; idx <= this.maxSlideIndex; idx += 1) {
			const slide = this.deck.slides[idx];
			if (!slide) continue;
			const isActive = idx === this.currentSlideIndex;
			const attrs: Record<string, string> = {
				"data-slide-index": String(idx),
				"aria-label": `${t("ppt.slideLabel")} ${slide.slideNumber}: ${slide.title}`,
			};
			if (isActive) attrs["aria-current"] = "true";
			const cardEl = makeBtn(
				doc,
				isActive ? "ne-ppt-overview-card is-active" : "ne-ppt-overview-card",
				"",
				() => {
					this.goToSlide(idx, true);
					this.toggleOverviewGrid(false);
				},
				attrs
			);
			const previewStage = makeEl(doc, "div", "ne-ppt-overview-preview-stage");
			const previewBox = makeEl(doc, "div", "ne-ppt-overview-preview ne-office-paper");
			setCssVars(previewBox, {
				"--ne-overview-scale": String(overviewScale),
				"--ne-ppt-width": `${this.deck.width}px`,
				"--ne-ppt-height": `${this.deck.height}px`,
			});
			previewStage.appendChild(previewBox);

			const metaEl = makeEl(doc, "div", "ne-ppt-overview-meta");
			metaEl.append(
				makeEl(doc, "span", "ne-ppt-overview-badge", String(slide.slideNumber)),
				makeEl(doc, "span", "ne-ppt-overview-card-title", slide.title)
			);
			cardEl.append(previewStage, metaEl);
			grid.appendChild(cardEl);

			this.overviewCards.set(idx, { slideIndex: idx, cardEl, previewBox, hydrated: false });
			if (isActive) {
				this.hydrateOverviewCard(idx);
			} else {
				this.enqueueOverviewCard(idx);
			}
		}

		this.rootEl.appendChild(overlay);
		if (this.pendingOverviewQueue.length > 0) {
			this.scheduleOverviewDrain();
		}

		const focusTarget = this.overviewCards.get(this.currentSlideIndex)?.cardEl ?? closeBtn;
		try {
			focusTarget.focus({ preventScroll: true });
		} catch {
			focusTarget.focus();
		}
	}

	private closeOverviewGrid(): void {
		const doc = this.rootEl.ownerDocument;
		const hadFocusInside = Boolean(
			this.overviewOverlayEl && doc.activeElement && this.overviewOverlayEl.contains(doc.activeElement)
		);
		this.overviewGridOpen = false;
		this.disposeOverviewContent();
		syncToggleBtn(this.gridToggleBtnEl, false);
		if (hadFocusInside && !this.destroyed) {
			const focusTarget = this.focusMode ? this.rootEl : (this.gridToggleBtnEl ?? this.rootEl);
			try {
				focusTarget.focus({ preventScroll: true });
			} catch {
				focusTarget.focus();
			}
		}
	}

	private syncFullscreenState(): void {
		if (this.destroyed) return;
		const doc = this.rootEl.ownerDocument;
		const active = doc.fullscreenElement === this.rootEl;
		this.fullscreenActive = active;
		this.rootEl.classList.toggle("ne-ppt-is-fullscreen", active);
		syncToggleBtn(this.fullscreenToggleBtnEl, active);
		syncToggleBtn(this.focusFullscreenBtnEl, active);
		this.scheduleFitScale();
	}

	async toggleFullscreen(enabled?: boolean): Promise<boolean> {
		if (this.destroyed || this.isEmbedSingle || this.isEmbedRange) return false;
		const doc = this.rootEl.ownerDocument;
		const currentlyFullscreen = doc.fullscreenElement === this.rootEl;
		const target = enabled ?? !currentlyFullscreen;
		if (target) {
			if (currentlyFullscreen) {
				this.syncFullscreenState();
				return true;
			}
			if (typeof this.rootEl.requestFullscreen !== "function") {
				showNotice(t("ppt.fullscreenUnsupported"));
				return false;
			}
			try {
				await this.rootEl.requestFullscreen();
				this.syncFullscreenState();
				return true;
			} catch {
				if (!this.destroyed) showNotice(t("ppt.fullscreenFailed"));
				return false;
			}
		}
		if (!currentlyFullscreen && !this.fullscreenActive) return false;
		if (typeof doc.exitFullscreen !== "function") {
			this.syncFullscreenState();
			return false;
		}
		try {
			await doc.exitFullscreen();
			this.syncFullscreenState();
			return true;
		} catch {
			this.syncFullscreenState();
			return false;
		}
	}

	private async loadSvgAsImage(svgMarkup: string): Promise<HTMLImageElement> {
		let objectUrl: string | null = null;
		let src: string;
		if (typeof Blob !== "undefined" && typeof URL !== "undefined" && typeof URL.createObjectURL === "function") {
			try {
				objectUrl = URL.createObjectURL(new Blob([svgMarkup], { type: "image/svg+xml;charset=utf-8" }));
				src = objectUrl;
			} catch {
				src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgMarkup)}`;
			}
		} else {
			src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgMarkup)}`;
		}

		try {
			return await new Promise<HTMLImageElement>((resolve, reject) => {
				const img = new Image();
				img.onload = () => resolve(img);
				img.onerror = () => reject(new Error("Failed to decode slide SVG image."));
				img.src = src;
			});
		} finally {
			if (objectUrl && typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
				try {
					URL.revokeObjectURL(objectUrl);
				} catch {
					// Ignore revoke failures.
				}
			}
		}
	}

	async copyActiveSlideAsPng(): Promise<boolean> {
		if (this.destroyed || this.deck.slides.length === 0) return false;
		if (
			typeof navigator === "undefined" ||
			!navigator.clipboard ||
			typeof navigator.clipboard.write !== "function" ||
			typeof ClipboardItem === "undefined"
		) {
			showNotice(t("ppt.copyPngUnsupported"));
			return false;
		}

		const baseWidth = Math.max(1, this.deck.width);
		const baseHeight = Math.max(1, this.deck.height);
		const win = this.getOwnerWindow();
		const rawDpr = win?.devicePixelRatio;
		const dpr = Math.min(2, typeof rawDpr === "number" && Number.isFinite(rawDpr) && rawDpr > 0 ? rawDpr : 1);
		const scale = baseWidth * dpr > MAX_PNG_EXPORT_WIDTH ? MAX_PNG_EXPORT_WIDTH / baseWidth : dpr;
		const targetWidth = Math.max(1, Math.round(baseWidth * scale));
		const targetHeight = Math.max(1, Math.round(baseHeight * scale));

		const copyBtn = this.copyPngBtnEl;
		if (copyBtn) copyBtn.disabled = true;

		try {
			const svgMarkup = await buildSlidePngSvg(this.slideCanvasEl, baseWidth, baseHeight);
			if (this.destroyed) return false;
			const canvas = createEl("canvas");
			canvas.width = targetWidth;
			canvas.height = targetHeight;

			let ctx: CanvasRenderingContext2D | null = null;
			try {
				ctx = canvas.getContext("2d");
			} catch {
				ctx = null;
			}
			if (!ctx) {
				showNotice(t("ppt.copyPngExportFailed"));
				return false;
			}

			const img = await this.loadSvgAsImage(svgMarkup);
			if (this.destroyed) return false;

			ctx.fillStyle = "#ffffff";
			ctx.fillRect(0, 0, targetWidth, targetHeight);
			ctx.drawImage(img, 0, 0, targetWidth, targetHeight);

			const blob = await new Promise<Blob | null>((resolve) => {
				if (typeof canvas.toBlob !== "function") {
					resolve(null);
					return;
				}
				try {
					canvas.toBlob((result) => resolve(result), "image/png");
				} catch {
					resolve(null);
				}
			});
			if (!blob || this.destroyed) {
				if (!this.destroyed) showNotice(t("ppt.copyPngExportFailed"));
				return false;
			}

			await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
			if (!this.destroyed) showNotice(t("ppt.copiedPng"));
			return true;
		} catch {
			if (!this.destroyed) showNotice(t("ppt.copyPngCopyFailed"));
			return false;
		} finally {
			if (copyBtn && !this.destroyed) {
				copyBtn.disabled = this.deck.slides.length === 0;
			}
		}
	}

	toggleSpeakerNotes(visible: boolean): void {
		this.speakerNotesVisible = visible;
		this.notesDrawerEl.classList.toggle("ne-ppt-hidden", !visible);
		syncToggleBtn(this.notesToggleBtnEl ?? this.rootEl.querySelector(".ne-ppt-notes-toggle-btn"), visible);
		this.scheduleFitScale();
	}

	toMarkdown(): string {
		const sections: string[] = [];
		for (const slide of this.deck.slides) {
			if (slide.index < this.minSlideIndex || slide.index > this.maxSlideIndex) continue;
			const lines: string[] = [`## Slide ${slide.slideNumber}: ${slide.title}`];
			if (slide.bodyText) lines.push("", slide.bodyText);
			if (slide.equations.length > 0) lines.push("", ...slide.equations.map((eq) => `$$\n${eq.latex}\n$$`));
			if (slide.speakerNotes) lines.push("", "> **Speaker notes:**", slide.speakerNotes.split("\n").map((l) => `> ${l}`).join("\n"));
			sections.push(lines.join("\n"));
		}
		return sections.join("\n\n---\n\n");
	}

	destroy(): void {
		if (this.destroyed) return;
		this.destroyed = true;
		this.overviewGridOpen = false;
		this.disposeOverviewContent();
		this.cancelThumbDrain();
		this.pendingThumbQueue.length = 0;
		this.pendingThumbSet.clear();
		this.focusMode = false;
		this.rootEl.classList.remove("ne-ppt-focus-mode");
		this.focusAncestorEl?.classList.remove("ne-ppt-focus-mode");
		this.focusAncestorEl = null;
		this.fullscreenActive = false;
		this.rootEl.classList.remove("ne-ppt-is-fullscreen");
		if (this.fullscreenDoc && this.fullscreenChangeListener) {
			this.fullscreenDoc.removeEventListener("fullscreenchange", this.fullscreenChangeListener);
		}
		const fsDoc = this.fullscreenDoc;
		this.fullscreenDoc = null;
		this.fullscreenChangeListener = null;
		if (fsDoc && fsDoc.fullscreenElement === this.rootEl && typeof fsDoc.exitFullscreen === "function") {
			try {
				void Promise.resolve(fsDoc.exitFullscreen()).catch(() => undefined);
			} catch {
				// Ignore fullscreen exit failures during teardown.
			}
		}
		this.clearSearch();
		if (this.keydownListener) this.rootEl.removeEventListener("keydown", this.keydownListener);
		if (this.wheelListener) this.slideViewportEl.removeEventListener("wheel", this.wheelListener);
		if (this.touchStartListener) this.slideViewportEl.removeEventListener("touchstart", this.touchStartListener);
		if (this.touchMoveListener) this.slideViewportEl.removeEventListener("touchmove", this.touchMoveListener);
		if (this.touchEndListener) this.slideViewportEl.removeEventListener("touchend", this.touchEndListener);
		if (this.touchCancelListener) this.slideViewportEl.removeEventListener("touchcancel", this.touchCancelListener);
		if (this.railEl && this.railScrollListener) this.railEl.removeEventListener("scroll", this.railScrollListener);
		this.keydownListener = this.wheelListener = this.railScrollListener = null;
		this.touchStartListener = this.touchMoveListener = this.touchEndListener = this.touchCancelListener = null;
		this.resetTouchState();
		this.resizeObserver?.disconnect();
		this.resizeObserver = null;
		this.activeSlideDispose?.();
		this.activeSlideDispose = null;
		for (const thumb of this.renderedThumbs.values()) thumb.dispose?.();
		this.renderedThumbs.clear();
		if (this.onReleaseDeck) this.onReleaseDeck();
		else this.deck.disposeDeck();
		this.rootEl.remove();
	}
}
