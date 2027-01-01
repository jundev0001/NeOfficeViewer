import type { SessionLocationInfo, SessionQuoteExcerpt } from "../../contracts/types";
import { t } from "../../i18n";
import { resolveSafeMediaBlobDataUrl, showNotice } from "../../utils/dom";
import type { PptSlideModel } from "./pptx-loader";

const MAX_QUOTE_LENGTH = 600;
const MAX_PNG_EXPORT_WIDTH = 1920;
const MIN_PINCH_TOUCH_DIST = 10;
const SVG_NS = "http://www.w3.org/2000/svg";
const XHTML_NS = "http://www.w3.org/1999/xhtml";
const UNSAFE_URI_ATTRS = new Set(["href", "xlink:href", "src", "action", "formaction"]);
const DANGEROUS_URI_RE = /^(?:javascript|vbscript):/i;
const BLOB_CSS_URL_RE = /url\(\s*(["']?)(blob:[^\s"')]+)\1\s*\)/gi;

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

async function loadSvgAsImage(svgMarkup: string): Promise<HTMLImageElement> {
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

export function isPngClipboardSupported(): boolean {
	return (
		typeof navigator !== "undefined" &&
		Boolean(navigator.clipboard) &&
		typeof navigator.clipboard.write === "function" &&
		typeof ClipboardItem !== "undefined"
	);
}

export interface SlidePngCopyOptions {
	slideEl: HTMLElement;
	width: number;
	height: number;
	devicePixelRatio?: number;
	isAborted: () => boolean;
}

export async function copySlideElementAsPng(options: SlidePngCopyOptions): Promise<boolean> {
	if (options.isAborted()) return false;
	if (!isPngClipboardSupported()) {
		showNotice(t("ppt.copyPngUnsupported"));
		return false;
	}

	const baseWidth = Math.max(1, options.width);
	const baseHeight = Math.max(1, options.height);
	const rawDpr = options.devicePixelRatio;
	const dpr = Math.min(2, typeof rawDpr === "number" && Number.isFinite(rawDpr) && rawDpr > 0 ? rawDpr : 1);
	const scale = baseWidth * dpr > MAX_PNG_EXPORT_WIDTH ? MAX_PNG_EXPORT_WIDTH / baseWidth : dpr;
	const targetWidth = Math.max(1, Math.round(baseWidth * scale));
	const targetHeight = Math.max(1, Math.round(baseHeight * scale));

	try {
		const svgMarkup = await buildSlidePngSvg(options.slideEl, baseWidth, baseHeight);
		if (options.isAborted()) return false;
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

		const img = await loadSvgAsImage(svgMarkup);
		if (options.isAborted()) return false;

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
		if (!blob || options.isAborted()) {
			if (!options.isAborted()) showNotice(t("ppt.copyPngExportFailed"));
			return false;
		}

		await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
		if (!options.isAborted()) showNotice(t("ppt.copiedPng"));
		return true;
	} catch {
		if (!options.isAborted()) showNotice(t("ppt.copyPngCopyFailed"));
		return false;
	}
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

export function computePinchTouchDistance(
	t0: Pick<Touch, "clientX" | "clientY">,
	t1: Pick<Touch, "clientX" | "clientY">
): number {
	return Math.hypot(t1.clientX - t0.clientX, t1.clientY - t0.clientY);
}

export function computePinchZoomScale(
	startZoom: number,
	startDist: number,
	currentDist: number
): number | null {
	if (!Number.isFinite(currentDist) || !Number.isFinite(startDist) || startDist <= 0) {
		return null;
	}
	return startZoom * (currentDist / startDist);
}

export interface PptTouchGestureBindingOptions {
	viewportEl: HTMLElement;
	isDestroyed: () => boolean;
	getZoom: () => number;
	setZoom: (scale: number) => void;
	stepSlide: (delta: -1 | 1) => void;
}

export interface PptTouchGestureHandle {
	reset(): void;
	dispose(): void;
}

export function bindPptTouchGestures(options: PptTouchGestureBindingOptions): PptTouchGestureHandle {
	let touchStartX: number | null = null;
	let touchStartY: number | null = null;
	let touchStartTime: number | null = null;
	let touchMulti = false;
	let pinchStartDist: number | null = null;
	let pinchStartZoom = 1;
	let disposed = false;

	const reset = (): void => {
		touchStartX = null;
		touchStartY = null;
		touchStartTime = null;
		touchMulti = false;
		pinchStartDist = null;
	};

	const onTouchStart = (evt: TouchEvent): void => {
		if (options.isDestroyed()) return;
		if (evt.touches.length === 1) {
			const t0 = evt.touches[0];
			if (!t0) return;
			touchStartX = t0.clientX;
			touchStartY = t0.clientY;
			touchStartTime = Date.now();
			touchMulti = false;
			pinchStartDist = null;
		} else if (evt.touches.length === 2) {
			touchMulti = true;
			const t0 = evt.touches[0];
			const t1 = evt.touches[1];
			if (t0 && t1) {
				const dist = computePinchTouchDistance(t0, t1);
				if (pinchStartDist === null && dist >= MIN_PINCH_TOUCH_DIST) {
					pinchStartDist = dist;
					pinchStartZoom = options.getZoom();
				}
			}
		} else if (evt.touches.length > 2) {
			touchMulti = true;
			pinchStartDist = null;
		}
	};

	const onTouchMove = (evt: TouchEvent): void => {
		if (options.isDestroyed()) return;
		if (evt.touches.length === 2) {
			touchMulti = true;
			const t0 = evt.touches[0];
			const t1 = evt.touches[1];
			if (!t0 || !t1) return;
			const dist = computePinchTouchDistance(t0, t1);
			if (pinchStartDist === null && dist >= MIN_PINCH_TOUCH_DIST) {
				pinchStartDist = dist;
				pinchStartZoom = options.getZoom();
			}
			if (pinchStartDist !== null) {
				const nextScale = computePinchZoomScale(pinchStartZoom, pinchStartDist, dist);
				if (nextScale !== null) {
					evt.preventDefault();
					options.setZoom(nextScale);
				}
			}
		} else if (evt.touches.length > 2) {
			touchMulti = true;
			pinchStartDist = null;
		}
	};

	const onTouchEnd = (evt: TouchEvent): void => {
		if (options.isDestroyed()) return;
		if (evt.touches.length < 2) {
			pinchStartDist = null;
		}
		if (evt.touches.length === 0) {
			if (!touchMulti && touchStartX !== null && touchStartY !== null && touchStartTime !== null) {
				const changed = evt.changedTouches[0];
				if (changed) {
					const dx = changed.clientX - touchStartX;
					const dy = changed.clientY - touchStartY;
					const elapsedMs = Date.now() - touchStartTime;
					const dir = classifyPptTouchSwipe(dx, dy, elapsedMs, options.getZoom());
					if (dir !== 0) {
						options.stepSlide(dir);
					}
				}
			}
			reset();
		}
	};

	const onTouchCancel = (): void => {
		if (options.isDestroyed()) return;
		reset();
	};

	options.viewportEl.addEventListener("touchstart", onTouchStart, { passive: true });
	options.viewportEl.addEventListener("touchmove", onTouchMove, { passive: false });
	options.viewportEl.addEventListener("touchend", onTouchEnd, { passive: true });
	options.viewportEl.addEventListener("touchcancel", onTouchCancel, { passive: true });

	return {
		reset,
		dispose() {
			if (disposed) return;
			disposed = true;
			options.viewportEl.removeEventListener("touchstart", onTouchStart);
			options.viewportEl.removeEventListener("touchmove", onTouchMove);
			options.viewportEl.removeEventListener("touchend", onTouchEnd);
			options.viewportEl.removeEventListener("touchcancel", onTouchCancel);
			reset();
		},
	};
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

export function buildSlideQuoteExcerpt(
	slide: PptSlideModel,
	loc: SessionLocationInfo,
	rootEl: HTMLElement
): SessionQuoteExcerpt | null {
	const selected = getSelectedTextWithin(rootEl);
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

export function exportPptSlidesToMarkdown(
	slides: readonly PptSlideModel[],
	minSlideIndex: number,
	maxSlideIndex: number
): string {
	const sections: string[] = [];
	for (const slide of slides) {
		if (slide.index < minSlideIndex || slide.index > maxSlideIndex) continue;
		const lines: string[] = [`## Slide ${slide.slideNumber}: ${slide.title}`];
		if (slide.bodyText) lines.push("", slide.bodyText);
		if (slide.equations.length > 0) lines.push("", ...slide.equations.map((eq) => `$$\n${eq.latex}\n$$`));
		if (slide.speakerNotes) {
			lines.push("", "> **Speaker notes:**", slide.speakerNotes.split("\n").map((l) => `> ${l}`).join("\n"));
		}
		sections.push(lines.join("\n"));
	}
	return sections.join("\n\n---\n\n");
}
