import {
	FAMILY_EXTENSIONS,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRenderContext,
	type FormatRendererAdapter,
	type FormatRendererCapabilities,
	type FormatRenderSession,
	type IndexedDocumentRecord,
	type OfficeExtension,
	type SessionLocationInfo,
	type SessionQuoteExcerpt,
	type ViewerThemeMode,
} from "../../contracts/types";
import { decodeTiffPages, rgbaToPngBytes, type TiffDecodedPage } from "../../core/media";
import { t } from "../../i18n";
import {
	clamp,
	createSafeMediaUrl,
	getFileTitle,
	makeBtn,
	makeEl,
	resolvePageSubpathIndices,
	revokeBlobUrls,
	setAttrs,
	setCssVars,
	showNotice,
	toExactArrayBuffer,
} from "../../utils/dom";

const MIN_ZOOM = 0.25;
const MAX_ZOOM = 4.0;
const ZOOM_STEP = 0.25;

export function formatTiffPageMetadata(page: TiffDecodedPage, totalPages: number): string {
	const parts = [`${page.width} × ${page.height} px`];
	if (page.dpiX !== undefined && page.dpiY !== undefined) {
		parts.push(Math.round(page.dpiX) === Math.round(page.dpiY) ? `${Math.round(page.dpiX)} DPI` : `${Math.round(page.dpiX)} × ${Math.round(page.dpiY)} DPI`);
	} else if (page.dpiX !== undefined || page.dpiY !== undefined) {
		parts.push(`${Math.round((page.dpiX ?? page.dpiY)!)} DPI`);
	}
	parts.push(totalPages === 1 ? "1 page" : `${totalPages} pages`);
	return parts.join(" · ");
}

export const resolveTiffTargetPages = (target: EmbedSubpathTarget | undefined, totalPages: number): number[] =>
	resolvePageSubpathIndices(target, totalPages, true);

export function classifyTiffTouchSwipe(
	dx: number,
	dy: number,
	elapsedMs: number,
	isFitOrUnzoomed: boolean
): -1 | 0 | 1 {
	if (
		!isFitOrUnzoomed ||
		!Number.isFinite(dx) ||
		!Number.isFinite(dy) ||
		!Number.isFinite(elapsedMs)
	) {
		return 0;
	}
	if (elapsedMs > 600 || elapsedMs < 0) return 0;
	const absDx = Math.abs(dx);
	if (absDx < 48 || absDx <= Math.abs(dy) * 1.5) return 0;
	return dx < 0 ? 1 : -1;
}

class TiffPngCache {
	private readonly pngBytes = new Map<number, Uint8Array>();
	private readonly urls = new Map<number, string>();
	private readonly objectUrls = new Set<string>();

	getPngBytes(page: TiffDecodedPage): Uint8Array {
		let bytes = this.pngBytes.get(page.pageIndex);
		if (!bytes) this.pngBytes.set(page.pageIndex, (bytes = rgbaToPngBytes(page.rgba, page.width, page.height)));
		return bytes;
	}
	getImageUrl(page: TiffDecodedPage): string {
		let url = this.urls.get(page.pageIndex);
		if (!url) this.urls.set(page.pageIndex, (url = createSafeMediaUrl(this.getPngBytes(page), "image/png", this.objectUrls)));
		return url;
	}
	dispose(): void {
		revokeBlobUrls(this.objectUrls);
		this.objectUrls.clear();
		this.urls.clear();
		this.pngBytes.clear();
	}
}

class TiffViewerSession implements FormatRenderSession {
	readonly family = "tiff" as const;
	private readonly containerEl: HTMLElement;
	private readonly fileName: string;
	private readonly filePath: string;
	private readonly pages: readonly TiffDecodedPage[];
	private readonly outline: readonly DocumentOutlineItem[];
	private readonly pngCache = new TiffPngCache();
	private readonly rootEl: HTMLElement;
	private readonly stageWrapEl: HTMLElement;
	private readonly paperEl: HTMLElement;
	private readonly imageEl: HTMLImageElement;
	private readonly metaBadgeEl: HTMLElement;
	private readonly prevBtnEl: HTMLButtonElement | null = null;
	private readonly nextBtnEl: HTMLButtonElement | null = null;
	private readonly pageInputEl: HTMLInputElement | null = null;
	private readonly pagerLabelEl: HTMLElement | null = null;
	private readonly thumbButtons: HTMLButtonElement[] = [];
	private readonly fitBtnEl: HTMLButtonElement;
	private readonly actualBtnEl: HTMLButtonElement;
	private readonly zoomOutBtnEl: HTMLButtonElement;
	private readonly zoomInBtnEl: HTMLButtonElement;
	private readonly zoomLabelEl: HTMLElement;
	private readonly flipHBtnEl: HTMLButtonElement;
	private readonly flipVBtnEl: HTMLButtonElement;
	private readonly darkModeBtnEl: HTMLButtonElement;
	private currentPageIndex = 0;
	private zoomMode: "fit" | "custom" = "fit";
	private zoom = 1;
	private rotationDeg = 0;
	private flipH = false;
	private flipV = false;
	private themeMode: ViewerThemeMode;
	private disposed = false;
	private touchStartX: number | null = null;
	private touchStartY: number | null = null;
	private touchStartTime: number | null = null;
	private touchMulti = false;
	private pinchStartDist: number | null = null;
	private pinchStartZoom = 1;
	private readonly onWheelHandler: (evt: WheelEvent) => void;
	private readonly onKeyDownHandler: (evt: KeyboardEvent) => void;
	private readonly onTouchStartHandler: (evt: TouchEvent) => void;
	private readonly onTouchMoveHandler: (evt: TouchEvent) => void;
	private readonly onTouchEndHandler: (evt: TouchEvent) => void;
	private readonly onTouchCancelHandler: () => void;

	constructor(pages: readonly TiffDecodedPage[], context: FormatRenderContext) {
		this.pages = pages;
		this.containerEl = context.containerEl;
		this.fileName = context.fileName;
		this.filePath = context.filePath;
		this.themeMode = context.themeMode;
		this.outline = pages.length > 1
			? pages.map((page, i) => ({ id: `page-${i + 1}`, title: `Page ${i + 1} (${page.width} × ${page.height})`, level: 1, subpath: `#page=${i + 1}`, target: { kind: "page", page: i + 1 } }))
			: [];
		this.currentPageIndex = resolveTiffTargetPages(context.initialTarget, pages.length)[0] ?? 0;

		const doc = this.containerEl.ownerDocument;
		this.containerEl.replaceChildren();
		this.rootEl = makeEl(doc, "div", "ne-tiff-root", undefined, { "data-page-count": String(pages.length) });
		this.rootEl.tabIndex = 0;
		this.containerEl.appendChild(this.rootEl);

		const controlsEl = makeEl(doc, "div", "ne-tiff-controls");
		this.rootEl.appendChild(controlsEl);
		if (pages.length > 1) {
			const pager = makeEl(doc, "div", "ne-tiff-controls-group ne-tiff-pager");
			this.prevBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-prev-btn", t("tiff.prev"), () => { if (this.currentPageIndex > 0) this.selectPage(this.currentPageIndex - 1); }, { "aria-label": t("tiff.prevAria") });
			const pageInput = makeEl(doc, "input", "ne-tiff-page-input", undefined, { inputmode: "numeric", "aria-label": t("tiff.pageNumberAria") });
			pageInput.type = "number";
			pageInput.min = "1";
			pageInput.max = String(pages.length);
			pageInput.value = String(this.currentPageIndex + 1);
			pageInput.addEventListener("focus", () => pageInput.select());
			pageInput.addEventListener("click", () => pageInput.select());
			pageInput.addEventListener("keydown", (evt: KeyboardEvent) => {
				if (evt.key !== "Enter" && evt.key !== "Escape") return;
				evt.preventDefault();
				evt.stopPropagation();
				if (evt.key === "Enter") this.commitPageInput();
				else pageInput.value = String(this.currentPageIndex + 1);
				pageInput.blur();
			});
			pageInput.addEventListener("change", () => this.commitPageInput());
			pageInput.addEventListener("blur", () => this.commitPageInput());
			this.pageInputEl = pageInput;
			this.pagerLabelEl = makeEl(doc, "span", "ne-tiff-page-indicator");
			this.nextBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-next-btn", t("tiff.next"), () => { if (this.currentPageIndex + 1 < this.pages.length) this.selectPage(this.currentPageIndex + 1); }, { "aria-label": t("tiff.nextAria") });
			pager.append(this.prevBtnEl, pageInput, this.pagerLabelEl, this.nextBtnEl);
			controlsEl.appendChild(pager);
		}

		const transformGroup = makeEl(doc, "div", "ne-tiff-controls-group");
		this.fitBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-fit-btn", t("tiff.fit"), () => { this.zoomMode = "fit"; this.zoom = 1; this.applyPresentation(); }, { "aria-label": t("tiff.fitAria") });
		this.actualBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-100-btn", "100%", () => { this.zoomMode = "custom"; this.zoom = 1; this.applyPresentation(); }, { "aria-label": t("tiff.actualSizeAria") });
		this.zoomOutBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-zoom-out-btn", "−", () => this.adjustZoom(-ZOOM_STEP), { "aria-label": t("toolbar.zoomOut") });
		this.zoomLabelEl = makeEl(doc, "span", "ne-tiff-zoom-label");
		this.zoomInBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-zoom-in-btn", "+", () => this.adjustZoom(ZOOM_STEP), { "aria-label": t("toolbar.zoomIn") });
		this.flipHBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-flip-h-btn", "⇄", () => this.toggleFlipH(), { "aria-label": t("tiff.flipHorizontalAria"), "aria-pressed": "false" });
		this.flipVBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-flip-v-btn", "⇅", () => this.toggleFlipV(), { "aria-label": t("tiff.flipVerticalAria"), "aria-pressed": "false" });
		transformGroup.append(
			this.fitBtnEl, this.actualBtnEl, this.zoomOutBtnEl, this.zoomLabelEl, this.zoomInBtnEl,
			makeBtn(doc, "ne-office-btn ne-tiff-rotate-left-btn", "-90°", () => this.rotateBy(-90), { "aria-label": t("tiff.rotateLeftAria") }),
			makeBtn(doc, "ne-office-btn ne-tiff-rotate-right-btn", "+90°", () => this.rotateBy(90), { "aria-label": t("tiff.rotateRightAria") }),
			this.flipHBtnEl, this.flipVBtnEl
		);
		controlsEl.appendChild(transformGroup);

		const metaGroup = makeEl(doc, "div", "ne-tiff-controls-group");
		this.metaBadgeEl = makeEl(doc, "span", "ne-tiff-meta-badge");
		this.darkModeBtnEl = makeBtn(doc, "ne-office-btn ne-tiff-dark-btn", t("toolbar.smartDarkMode"), () => this.setThemeMode(this.themeMode === "original" ? "smart-dark" : "original"), { "aria-label": t("command.toggleSmartDark") });
		metaGroup.append(
			this.metaBadgeEl,
			makeBtn(doc, "ne-office-btn ne-tiff-copy-png-btn", t("tiff.copyPageImage"), () => void this.copyCurrentPageAsPng(), { "aria-label": t("tiff.copyPageImageAria") }),
			this.darkModeBtnEl
		);
		controlsEl.appendChild(metaGroup);

		const workspaceEl = makeEl(doc, "div", "ne-tiff-workspace");
		this.rootEl.appendChild(workspaceEl);
		if (pages.length > 1) {
			const stripEl = makeEl(doc, "div", "ne-tiff-thumbnails", undefined, { role: "tablist", "aria-label": t("tiff.pagesAria") });
			pages.forEach((page, idx) => {
				const btn = makeBtn(doc, "ne-tiff-thumb", "", () => this.selectPage(idx), { role: "tab", "data-page-index": String(idx), "aria-label": `Page ${idx + 1}` });
				btn.append(makeEl(doc, "img", "ne-tiff-thumb-img", undefined, { src: this.pngCache.getImageUrl(page), alt: `${this.fileName} — Page ${idx + 1}` }), makeEl(doc, "span", "ne-tiff-thumb-label", String(idx + 1)));
				stripEl.appendChild(btn);
				this.thumbButtons.push(btn);
			});
			workspaceEl.appendChild(stripEl);
		}

		this.stageWrapEl = makeEl(doc, "div", "ne-tiff-stage");
		this.paperEl = makeEl(doc, "div", "ne-office-paper ne-tiff-paper");
		this.imageEl = makeEl(doc, "img", "ne-tiff-image");
		this.paperEl.appendChild(this.imageEl);
		this.stageWrapEl.appendChild(this.paperEl);
		workspaceEl.appendChild(this.stageWrapEl);

		this.onWheelHandler = (evt: WheelEvent) => {
			if (!evt.ctrlKey && !evt.metaKey) return;
			evt.preventDefault();
			this.adjustZoom(evt.deltaY < 0 ? ZOOM_STEP : -ZOOM_STEP);
		};
		this.stageWrapEl.addEventListener("wheel", this.onWheelHandler, { passive: false });
		this.onTouchStartHandler = (evt: TouchEvent) => {
			if (this.disposed) return;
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
		this.onTouchMoveHandler = (evt: TouchEvent) => {
			if (this.disposed) return;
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
					this.setCustomZoom(this.pinchStartZoom * (dist / this.pinchStartDist));
				}
			} else if (evt.touches.length > 2) {
				this.touchMulti = true;
				this.pinchStartDist = null;
			}
		};
		this.onTouchEndHandler = (evt: TouchEvent) => {
			if (this.disposed) return;
			if (evt.touches.length < 2) {
				this.pinchStartDist = null;
			}
			if (evt.touches.length === 0) {
				if (
					!this.touchMulti &&
					this.pages.length > 1 &&
					this.touchStartX !== null &&
					this.touchStartY !== null &&
					this.touchStartTime !== null
				) {
					const changed = evt.changedTouches[0];
					if (changed) {
						const dx = changed.clientX - this.touchStartX;
						const dy = changed.clientY - this.touchStartY;
						const elapsedMs = Date.now() - this.touchStartTime;
						const isFitOrUnzoomed = this.zoomMode === "fit" || this.zoom <= 1.05;
						const dir = classifyTiffTouchSwipe(dx, dy, elapsedMs, isFitOrUnzoomed);
						if (dir !== 0) {
							const nextIndex = this.currentPageIndex + dir;
							if (nextIndex >= 0 && nextIndex < this.pages.length) {
								this.selectPage(nextIndex);
							}
						}
					}
				}
				this.resetTouchState();
			}
		};
		this.onTouchCancelHandler = () => {
			if (this.disposed) return;
			this.resetTouchState();
		};
		this.stageWrapEl.addEventListener("touchstart", this.onTouchStartHandler, { passive: true });
		this.stageWrapEl.addEventListener("touchmove", this.onTouchMoveHandler, { passive: false });
		this.stageWrapEl.addEventListener("touchend", this.onTouchEndHandler, { passive: true });
		this.stageWrapEl.addEventListener("touchcancel", this.onTouchCancelHandler, { passive: true });
		this.onKeyDownHandler = (evt: KeyboardEvent) => {
			if (this.pages.length <= 1) return;
			const target = evt.target as HTMLElement | null;
			if (target && (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.isContentEditable)) return;
			if ((evt.key === "ArrowLeft" || evt.key === "PageUp") && this.currentPageIndex > 0) { evt.preventDefault(); this.selectPage(this.currentPageIndex - 1); }
			else if ((evt.key === "ArrowRight" || evt.key === "PageDown") && this.currentPageIndex + 1 < this.pages.length) { evt.preventDefault(); this.selectPage(this.currentPageIndex + 1); }
		};
		this.rootEl.addEventListener("keydown", this.onKeyDownHandler);
		this.applyThemeState();
		this.selectPage(this.currentPageIndex);
	}

	private selectPage(pageIndex: number): void {
		const page = this.pages[pageIndex];
		if (!page) return;
		this.currentPageIndex = pageIndex;
		const pageNum = pageIndex + 1;
		this.imageEl.src = this.pngCache.getImageUrl(page);
		const pageOfLabel = t("tiff.pageOf", { current: pageNum, total: this.pages.length });
		this.imageEl.alt = `${this.fileName} (${pageOfLabel})`;
		setAttrs(this.imageEl, { "data-page-index": String(pageIndex), "data-width": String(page.width), "data-height": String(page.height) });
		setAttrs(this.rootEl, {
			"data-current-page": String(pageNum),
			"data-width": String(page.width),
			"data-height": String(page.height),
			"data-dpi-x": page.dpiX !== undefined ? String(page.dpiX) : null,
			"data-dpi-y": page.dpiY !== undefined ? String(page.dpiY) : null,
		});
		this.metaBadgeEl.textContent = formatTiffPageMetadata(page, this.pages.length);
		if (this.pageInputEl) this.pageInputEl.value = String(pageNum);
		if (this.pagerLabelEl) this.pagerLabelEl.textContent = pageOfLabel;
		if (this.prevBtnEl) this.prevBtnEl.disabled = pageIndex <= 0;
		if (this.nextBtnEl) this.nextBtnEl.disabled = pageIndex + 1 >= this.pages.length;
		this.thumbButtons.forEach((btn, i) => {
			const active = i === pageIndex;
			btn.classList.toggle("is-active", active);
			setAttrs(btn, { "aria-selected": String(active), "aria-current": active ? "page" : null });
		});
		this.applyPresentation();
	}

	private commitPageInput(): void {
		if (!this.pageInputEl || this.disposed || this.pages.length === 0) return;
		const raw = this.pageInputEl.value.trim();
		const parsed = raw ? Number(raw) : Number.NaN;
		if (!Number.isFinite(parsed)) {
			this.pageInputEl.value = String(this.currentPageIndex + 1);
			return;
		}
		const clamped = clamp(Math.trunc(parsed), 1, this.pages.length);
		this.pageInputEl.value = String(clamped);
		if (clamped - 1 !== this.currentPageIndex) this.selectPage(clamped - 1);
	}

	private resetTouchState(): void {
		this.touchStartX = null;
		this.touchStartY = null;
		this.touchStartTime = null;
		this.touchMulti = false;
		this.pinchStartDist = null;
	}

	private setCustomZoom(scale: number): void {
		this.zoomMode = "custom";
		this.zoom = clamp(Number(scale.toFixed(2)), MIN_ZOOM, MAX_ZOOM);
		this.applyPresentation();
	}

	private adjustZoom(delta: number): void {
		this.setCustomZoom(this.zoom + delta);
	}
	private rotateBy(deltaDeg: number): void {
		this.rotationDeg = (((this.rotationDeg + deltaDeg) % 360) + 360) % 360;
		this.applyPresentation();
	}
	private toggleFlipH(): void {
		this.flipH = !this.flipH;
		this.applyPresentation();
	}
	private toggleFlipV(): void {
		this.flipV = !this.flipV;
		this.applyPresentation();
	}
	private applyPresentation(): void {
		const page = this.pages[this.currentPageIndex];
		setAttrs(this.rootEl, {
			"data-rotation": String(this.rotationDeg),
			"data-zoom": String(this.zoom),
			"data-flip-h": String(this.flipH),
			"data-flip-v": String(this.flipV),
		});
		this.rootEl.style.setProperty("--ne-tiff-zoom", String(this.zoom));
		this.rootEl.classList.toggle("ne-tiff-zoom-fit", this.zoomMode === "fit");
		this.rootEl.classList.toggle("ne-tiff-zoom-custom", this.zoomMode === "custom");
		this.paperEl.setAttribute("data-rotation", String(this.rotationDeg));
		setCssVars(this.imageEl, {
			"--ne-tiff-rotation": `${this.rotationDeg}deg`,
			"--ne-tiff-scale-x": this.flipH ? "-1" : "1",
			"--ne-tiff-scale-y": this.flipV ? "-1" : "1",
			...(page ? { "--ne-tiff-natural-w": `${page.width}px`, "--ne-tiff-natural-h": `${page.height}px`, "--ne-tiff-display-w": `${Math.round(page.width * this.zoom)}px`, "--ne-tiff-display-h": `${Math.round(page.height * this.zoom)}px` } : {}),
		});
		this.zoomLabelEl.textContent = this.zoomMode === "fit" ? t("tiff.fit") : `${Math.round(this.zoom * 100)}%`;
		this.fitBtnEl.classList.toggle("is-active", this.zoomMode === "fit");
		this.actualBtnEl.classList.toggle("is-active", this.zoomMode === "custom" && this.zoom === 1);
		this.zoomOutBtnEl.disabled = this.zoomMode === "custom" && this.zoom <= MIN_ZOOM;
		this.zoomInBtnEl.disabled = this.zoomMode === "custom" && this.zoom >= MAX_ZOOM;
		this.flipHBtnEl.classList.toggle("is-active", this.flipH);
		this.flipHBtnEl.setAttribute("aria-pressed", String(this.flipH));
		this.flipVBtnEl.classList.toggle("is-active", this.flipV);
		this.flipVBtnEl.setAttribute("aria-pressed", String(this.flipV));
	}
	private applyThemeState(): void {
		const isDark = this.themeMode === "smart-dark";
		this.rootEl.classList.toggle("ne-office-smart-dark", isDark);
		this.darkModeBtnEl.classList.toggle("is-active", isDark);
		this.darkModeBtnEl.textContent = isDark ? t("toolbar.originalColors") : t("toolbar.smartDarkMode");
	}
	private async copyCurrentPageAsPng(): Promise<void> {
		const page = this.pages[this.currentPageIndex];
		if (!page) return;
		if (typeof navigator === "undefined" || !navigator.clipboard || typeof navigator.clipboard.write !== "function" || typeof ClipboardItem !== "function") {
			showNotice(t("tiff.copyPageImageUnsupported"));
			return;
		}
		try {
			await navigator.clipboard.write([new ClipboardItem({ "image/png": new Blob([toExactArrayBuffer(this.pngCache.getPngBytes(page))], { type: "image/png" }) })]);
			showNotice(t("tiff.copiedPageImage"));
		} catch {
			showNotice(t("tiff.copyPageImageFailed"));
		}
	}

	getOutline(): DocumentOutlineItem[] { return [...this.outline]; }

	getCurrentLocation(): SessionLocationInfo | null {
		if (this.disposed || this.pages.length === 0) return null;
		const pageNum = this.currentPageIndex + 1;
		return {
			target: { kind: "page", page: pageNum },
			label: `Page ${pageNum}`,
		};
	}

	getQuoteExcerpt(): SessionQuoteExcerpt | null {
		const loc = this.getCurrentLocation();
		const page = this.pages[this.currentPageIndex];
		if (!loc || !page) return null;
		return {
			text: `TIFF image (${page.width}×${page.height} px, Page ${this.currentPageIndex + 1} / ${this.pages.length})`,
			target: loc.target,
			label: loc.label,
		};
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		const first = resolveTiffTargetPages(target, this.pages.length)[0];
		if (first === undefined) return false;
		this.selectPage(first);
		return true;
	}
	search(): DocumentSearchMatch[] { return []; }
	highlightMatch(): void {}
	clearSearch(): void {}
	setZoom(scale: number): void { this.zoom = clamp(Number(scale.toFixed(2)), MIN_ZOOM, MAX_ZOOM); this.zoomMode = this.zoom === 1 ? "fit" : "custom"; this.applyPresentation(); }
	getZoom(): number { return this.zoom; }
	setThemeMode(mode: ViewerThemeMode): void { this.themeMode = mode; this.applyThemeState(); }
	toMarkdown(): string {
		return [`![[${this.filePath}]]`, "", `- Pages: ${this.pages.length}`, ...this.pages.map((p) => `- Page ${p.pageIndex + 1}: ${formatTiffPageMetadata(p, this.pages.length)}`)].join("\n");
	}
	destroy(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.stageWrapEl.removeEventListener("wheel", this.onWheelHandler);
		this.stageWrapEl.removeEventListener("touchstart", this.onTouchStartHandler);
		this.stageWrapEl.removeEventListener("touchmove", this.onTouchMoveHandler);
		this.stageWrapEl.removeEventListener("touchend", this.onTouchEndHandler);
		this.stageWrapEl.removeEventListener("touchcancel", this.onTouchCancelHandler);
		this.rootEl.removeEventListener("keydown", this.onKeyDownHandler);
		this.resetTouchState();
		this.pngCache.dispose();
		this.containerEl.replaceChildren();
	}
}

class TiffEmbedSession implements FormatRenderSession {
	readonly family = "tiff" as const;
	private readonly containerEl: HTMLElement;
	private readonly filePath: string;
	private readonly pages: readonly TiffDecodedPage[];
	private readonly displayedIndices: readonly number[];
	private readonly pngCache = new TiffPngCache();
	private readonly rootEl: HTMLElement;
	private disposed = false;

	constructor(pages: readonly TiffDecodedPage[], context: FormatRenderContext & { target: EmbedSubpathTarget }) {
		this.containerEl = context.containerEl;
		this.filePath = context.filePath;
		this.pages = pages;
		const resolved = resolveTiffTargetPages(context.target, pages.length);
		this.displayedIndices = resolved.length > 0 ? resolved : pages.length > 0 ? [0] : [];
		const doc = this.containerEl.ownerDocument;
		this.containerEl.replaceChildren();
		this.rootEl = makeEl(doc, "div", "ne-tiff-root ne-tiff-embed", undefined, { "data-page-count": String(pages.length) });
		this.rootEl.classList.toggle("ne-office-smart-dark", context.themeMode === "smart-dark");
		this.containerEl.appendChild(this.rootEl);

		for (const idx of this.displayedIndices) {
			const page = pages[idx];
			if (!page) continue;
			const pageNum = idx + 1;
			const cardEl = makeEl(doc, "figure", "ne-office-paper ne-tiff-paper ne-tiff-embed-card", undefined, {
				"data-page-index": String(idx), "data-page-number": String(pageNum), "data-width": String(page.width), "data-height": String(page.height),
			});
			cardEl.append(
				makeEl(doc, "img", "ne-tiff-image ne-tiff-embed-image", undefined, { src: this.pngCache.getImageUrl(page), alt: `${context.fileName} (${t("tiff.pageOf", { current: pageNum, total: pages.length })})`, "data-width": String(page.width), "data-height": String(page.height) }),
				makeEl(doc, "figcaption", "ne-tiff-embed-caption", `${pages.length > 1 ? `Page ${pageNum} / ${pages.length} · ` : ""}${formatTiffPageMetadata(page, pages.length)}`)
			);
			this.rootEl.appendChild(cardEl);
		}
	}

	getOutline(): DocumentOutlineItem[] { return []; }

	getCurrentLocation(): SessionLocationInfo | null {
		if (this.disposed) return null;
		const first = this.displayedIndices[0];
		if (first === undefined) return null;
		const pageNum = first + 1;
		return {
			target: { kind: "page", page: pageNum },
			label: `Page ${pageNum}`,
		};
	}

	getQuoteExcerpt(): SessionQuoteExcerpt | null {
		const loc = this.getCurrentLocation();
		const first = this.displayedIndices[0];
		const page = first !== undefined ? this.pages[first] : undefined;
		if (!loc || first === undefined || !page) return null;
		return {
			text: `TIFF image (${page.width}×${page.height} px, Page ${first + 1} / ${this.pages.length})`,
			target: loc.target,
			label: loc.label,
		};
	}

	navigateTo(): boolean { return false; }
	search(): DocumentSearchMatch[] { return []; }
	highlightMatch(): void {}
	clearSearch(): void {}
	setThemeMode(mode: ViewerThemeMode): void { this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark"); }
	toMarkdown(): string {
		const first = this.displayedIndices[0];
		return `![[${this.filePath}${first !== undefined && this.pages.length > 1 ? `#page=${first + 1}` : ""}]]`;
	}
	destroy(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.pngCache.dispose();
		this.containerEl.replaceChildren();
	}
}

export class TiffFormatAdapter implements FormatRendererAdapter {
	readonly id = "tiff-utif2";
	readonly family = "tiff" as const;
	readonly extensions: readonly OfficeExtension[] = FAMILY_EXTENSIONS.tiff;
	readonly capabilities: FormatRendererCapabilities = {
		supportsLayoutToggle: false, supportsSpeakerNotes: false, supportsOutline: true, supportsSearch: false, supportsMarkdownExport: true, supportsZoom: true,
	};

	render(context: FormatRenderContext): Promise<FormatRenderSession> {
		const session = new TiffViewerSession(decodeTiffPages(new Uint8Array(context.data)), context);
		context.onOutlineChange?.(session.getOutline());
		return Promise.resolve(session);
	}
	renderEmbed(context: FormatRenderContext & { target: EmbedSubpathTarget }): Promise<FormatRenderSession> {
		return Promise.resolve(new TiffEmbedSession(decodeTiffPages(new Uint8Array(context.data)), context));
	}
	extractIndexData(data: ArrayBuffer, filePath: string, _ext: OfficeExtension, mtime: number, size: number): Promise<IndexedDocumentRecord | null> {
		const pages = decodeTiffPages(new Uint8Array(data));
		return Promise.resolve({
			path: filePath, mtime, size, family: "tiff", title: getFileTitle(filePath),
			sections: pages.map((page, i) => ({ locationLabel: `Page ${i + 1}`, subpath: `#page=${i + 1}`, text: formatTiffPageMetadata(page, pages.length) })),
		});
	}
}
