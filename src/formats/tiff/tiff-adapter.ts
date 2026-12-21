import * as obsidian from "obsidian";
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
	type ViewerThemeMode,
} from "../../contracts/types";
import { decodeTiffPages, rgbaToPngBytes, type TiffDecodedPage } from "../../core/media";

const MIN_TIFF_ZOOM = 0.25;
const MAX_TIFF_ZOOM = 4.0;
const ZOOM_STEP = 0.25;
const PAGE_RANGE_PATTERN = /^#?page\s*=\s*(\d+)\s*-\s*(\d+)$/i;
const PAGE_SINGLE_PATTERN = /^#?page\s*=\s*(\d+)$/i;
const PAGE_SLUG_PATTERN = /^page-(\d+)$/i;

type TiffZoomMode = "fit" | "custom";

interface ObsidianNoticeRuntime {
	Notice?: new (message: string) => unknown;
}

function bytesToBase64(bytes: Uint8Array): string {
	let binary = "";
	const chunkSize = 0x8000;
	for (let i = 0; i < bytes.byteLength; i += chunkSize) {
		const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.byteLength));
		let part = "";
		for (let j = 0; j < slice.byteLength; j += 1) {
			part += String.fromCharCode(slice[j] ?? 0);
		}
		binary += part;
	}
	return btoa(binary);
}

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function showNotice(message: string): void {
	const runtime = obsidian as unknown as ObsidianNoticeRuntime;
	if (typeof runtime.Notice === "function") {
		try {
			new runtime.Notice(message);
		} catch {
			// Ignore Notice failures outside Obsidian.
		}
	}
}

export function formatTiffPageMetadata(page: TiffDecodedPage, totalPages: number): string {
	const parts: string[] = [`${page.width} × ${page.height} px`];
	if (page.dpiX !== undefined && page.dpiY !== undefined) {
		const dpiLabel =
			Math.round(page.dpiX) === Math.round(page.dpiY)
				? `${Math.round(page.dpiX)} DPI`
				: `${Math.round(page.dpiX)} × ${Math.round(page.dpiY)} DPI`;
		parts.push(dpiLabel);
	} else if (page.dpiX !== undefined) {
		parts.push(`${Math.round(page.dpiX)} DPI`);
	} else if (page.dpiY !== undefined) {
		parts.push(`${Math.round(page.dpiY)} DPI`);
	}
	parts.push(totalPages === 1 ? "1 page" : `${totalPages} pages`);
	return parts.join(" · ");
}

function clampPageIndex(pageOneBased: number, totalPages: number): number {
	if (totalPages <= 0) {
		return 0;
	}
	return Math.min(totalPages - 1, Math.max(0, pageOneBased - 1));
}

export function resolveTiffTargetPages(
	target: EmbedSubpathTarget | undefined,
	totalPages: number
): number[] {
	if (totalPages <= 0 || !target || target.kind === "none") {
		return [];
	}

	if (target.kind === "page") {
		return [clampPageIndex(target.page, totalPages)];
	}

	const rawCandidates = [target.kind === "heading" ? target.heading : "", target.raw ?? ""];
	for (const candidate of rawCandidates) {
		const trimmed = candidate.trim();
		if (!trimmed) {
			continue;
		}
		const rangeMatch = PAGE_RANGE_PATTERN.exec(trimmed);
		if (rangeMatch) {
			const first = Number.parseInt(rangeMatch[1] ?? "0", 10);
			const second = Number.parseInt(rangeMatch[2] ?? "0", 10);
			if (first >= 1 && second >= 1) {
				const startIdx = clampPageIndex(Math.min(first, second), totalPages);
				const endIdx = clampPageIndex(Math.max(first, second), totalPages);
				const pages: number[] = [];
				for (let p = startIdx; p <= endIdx; p += 1) {
					pages.push(p);
				}
				return pages;
			}
		}

		const singleMatch = PAGE_SINGLE_PATTERN.exec(trimmed) ?? PAGE_SLUG_PATTERN.exec(trimmed);
		if (singleMatch) {
			const pageNum = Number.parseInt(singleMatch[1] ?? "0", 10);
			if (pageNum >= 1) {
				return [clampPageIndex(pageNum, totalPages)];
			}
		}
	}

	return [];
}

function buildTiffOutline(pages: readonly TiffDecodedPage[]): DocumentOutlineItem[] {
	if (pages.length <= 1) {
		return [];
	}
	return pages.map((page, index) => {
		const pageNum = index + 1;
		return {
			id: `page-${pageNum}`,
			title: `Page ${pageNum} (${page.width} × ${page.height})`,
			level: 1,
			subpath: `#page=${pageNum}`,
			target: { kind: "page", page: pageNum },
		};
	});
}

class TiffPngCache {
	private readonly pngBytesCache = new Map<number, Uint8Array>();
	private readonly urlCache = new Map<number, string>();
	private readonly objectUrls = new Set<string>();

	getPngBytes(page: TiffDecodedPage): Uint8Array {
		const existing = this.pngBytesCache.get(page.pageIndex);
		if (existing) {
			return existing;
		}
		const encoded = rgbaToPngBytes(page.rgba, page.width, page.height);
		this.pngBytesCache.set(page.pageIndex, encoded);
		return encoded;
	}

	getImageUrl(page: TiffDecodedPage): string {
		const existing = this.urlCache.get(page.pageIndex);
		if (existing) {
			return existing;
		}
		const pngBytes = this.getPngBytes(page);
		let url: string;
		if (typeof URL !== "undefined" && typeof URL.createObjectURL === "function") {
			try {
				const blob = new Blob([toExactArrayBuffer(pngBytes)], { type: "image/png" });
				url = URL.createObjectURL(blob);
				this.objectUrls.add(url);
			} catch {
				url = `data:image/png;base64,${bytesToBase64(pngBytes)}`;
			}
		} else {
			url = `data:image/png;base64,${bytesToBase64(pngBytes)}`;
		}
		this.urlCache.set(page.pageIndex, url);
		return url;
	}

	dispose(): void {
		if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
			for (const url of this.objectUrls) {
				try {
					URL.revokeObjectURL(url);
				} catch {
					// Ignore revoke errors in test environments.
				}
			}
		}
		this.objectUrls.clear();
		this.urlCache.clear();
		this.pngBytesCache.clear();
	}
}

class TiffViewerSession implements FormatRenderSession {
	readonly family = "tiff" as const;

	private readonly ownerDoc: Document;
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

	private readonly prevBtnEl: HTMLButtonElement | null;
	private readonly nextBtnEl: HTMLButtonElement | null;
	private readonly pagerLabelEl: HTMLElement | null;
	private readonly thumbButtons: HTMLButtonElement[] = [];

	private readonly fitBtnEl: HTMLButtonElement;
	private readonly actualBtnEl: HTMLButtonElement;
	private readonly zoomOutBtnEl: HTMLButtonElement;
	private readonly zoomInBtnEl: HTMLButtonElement;
	private readonly zoomLabelEl: HTMLElement;
	private readonly darkModeBtnEl: HTMLButtonElement;
	private readonly copyPngBtnEl: HTMLButtonElement;

	private currentPageIndex = 0;
	private zoomMode: TiffZoomMode = "fit";
	private zoom = 1;
	private rotationDeg = 0;
	private themeMode: ViewerThemeMode;
	private disposed = false;

	private readonly onWheelHandler: (evt: WheelEvent) => void;
	private readonly onKeyDownHandler: (evt: KeyboardEvent) => void;

	constructor(pages: readonly TiffDecodedPage[], context: FormatRenderContext) {
		this.pages = pages;
		this.containerEl = context.containerEl;
		this.ownerDoc = this.containerEl.ownerDocument;
		this.fileName = context.fileName;
		this.filePath = context.filePath;
		this.themeMode = context.themeMode;
		this.outline = buildTiffOutline(pages);

		const initialPages = resolveTiffTargetPages(context.initialTarget, pages.length);
		this.currentPageIndex = initialPages[0] ?? 0;

		this.containerEl.replaceChildren();
		this.rootEl = this.ownerDoc.createElement("div");
		this.rootEl.className = "ne-tiff-root";
		this.rootEl.tabIndex = 0;
		this.rootEl.setAttribute("data-page-count", String(pages.length));
		this.containerEl.appendChild(this.rootEl);

		// Controls bar
		const controlsEl = this.ownerDoc.createElement("div");
		controlsEl.className = "ne-tiff-controls";
		this.rootEl.appendChild(controlsEl);

		// Multi-page pager (shown automatically when pages.length > 1)
		if (pages.length > 1) {
			const pagerGroup = this.ownerDoc.createElement("div");
			pagerGroup.className = "ne-tiff-controls-group ne-tiff-pager";

			this.prevBtnEl = this.ownerDoc.createElement("button");
			this.prevBtnEl.type = "button";
			this.prevBtnEl.className = "ne-office-btn ne-tiff-prev-btn";
			this.prevBtnEl.textContent = "Prev";
			this.prevBtnEl.setAttribute("aria-label", "Previous page");
			this.prevBtnEl.addEventListener("click", () => {
				if (this.currentPageIndex > 0) {
					this.selectPage(this.currentPageIndex - 1);
				}
			});
			pagerGroup.appendChild(this.prevBtnEl);

			this.pagerLabelEl = this.ownerDoc.createElement("span");
			this.pagerLabelEl.className = "ne-tiff-page-indicator";
			pagerGroup.appendChild(this.pagerLabelEl);

			this.nextBtnEl = this.ownerDoc.createElement("button");
			this.nextBtnEl.type = "button";
			this.nextBtnEl.className = "ne-office-btn ne-tiff-next-btn";
			this.nextBtnEl.textContent = "Next";
			this.nextBtnEl.setAttribute("aria-label", "Next page");
			this.nextBtnEl.addEventListener("click", () => {
				if (this.currentPageIndex + 1 < this.pages.length) {
					this.selectPage(this.currentPageIndex + 1);
				}
			});
			pagerGroup.appendChild(this.nextBtnEl);

			controlsEl.appendChild(pagerGroup);
		} else {
			this.prevBtnEl = null;
			this.nextBtnEl = null;
			this.pagerLabelEl = null;
		}

		// Zoom & rotate group
		const transformGroup = this.ownerDoc.createElement("div");
		transformGroup.className = "ne-tiff-controls-group";

		this.fitBtnEl = this.ownerDoc.createElement("button");
		this.fitBtnEl.type = "button";
		this.fitBtnEl.className = "ne-office-btn ne-tiff-fit-btn";
		this.fitBtnEl.textContent = "Fit";
		this.fitBtnEl.setAttribute("aria-label", "Fit image to view");
		this.fitBtnEl.addEventListener("click", () => {
			this.zoomMode = "fit";
			this.zoom = 1;
			this.applyImagePresentation();
		});
		transformGroup.appendChild(this.fitBtnEl);

		this.actualBtnEl = this.ownerDoc.createElement("button");
		this.actualBtnEl.type = "button";
		this.actualBtnEl.className = "ne-office-btn ne-tiff-100-btn";
		this.actualBtnEl.textContent = "100%";
		this.actualBtnEl.setAttribute("aria-label", "Actual size");
		this.actualBtnEl.addEventListener("click", () => {
			this.zoomMode = "custom";
			this.zoom = 1;
			this.applyImagePresentation();
		});
		transformGroup.appendChild(this.actualBtnEl);

		this.zoomOutBtnEl = this.ownerDoc.createElement("button");
		this.zoomOutBtnEl.type = "button";
		this.zoomOutBtnEl.className = "ne-office-btn ne-tiff-zoom-out-btn";
		this.zoomOutBtnEl.textContent = "−";
		this.zoomOutBtnEl.setAttribute("aria-label", "Zoom out");
		this.zoomOutBtnEl.addEventListener("click", () => {
			this.adjustZoom(-ZOOM_STEP);
		});
		transformGroup.appendChild(this.zoomOutBtnEl);

		this.zoomLabelEl = this.ownerDoc.createElement("span");
		this.zoomLabelEl.className = "ne-tiff-zoom-label";
		transformGroup.appendChild(this.zoomLabelEl);

		this.zoomInBtnEl = this.ownerDoc.createElement("button");
		this.zoomInBtnEl.type = "button";
		this.zoomInBtnEl.className = "ne-office-btn ne-tiff-zoom-in-btn";
		this.zoomInBtnEl.textContent = "+";
		this.zoomInBtnEl.setAttribute("aria-label", "Zoom in");
		this.zoomInBtnEl.addEventListener("click", () => {
			this.adjustZoom(ZOOM_STEP);
		});
		transformGroup.appendChild(this.zoomInBtnEl);

		const rotateLeftBtn = this.ownerDoc.createElement("button");
		rotateLeftBtn.type = "button";
		rotateLeftBtn.className = "ne-office-btn ne-tiff-rotate-left-btn";
		rotateLeftBtn.textContent = "-90°";
		rotateLeftBtn.setAttribute("aria-label", "Rotate counterclockwise");
		rotateLeftBtn.addEventListener("click", () => {
			this.rotateBy(-90);
		});
		transformGroup.appendChild(rotateLeftBtn);

		const rotateRightBtn = this.ownerDoc.createElement("button");
		rotateRightBtn.type = "button";
		rotateRightBtn.className = "ne-office-btn ne-tiff-rotate-right-btn";
		rotateRightBtn.textContent = "+90°";
		rotateRightBtn.setAttribute("aria-label", "Rotate clockwise");
		rotateRightBtn.addEventListener("click", () => {
			this.rotateBy(90);
		});
		transformGroup.appendChild(rotateRightBtn);

		controlsEl.appendChild(transformGroup);

		// Metadata + actions group
		const metaActionsGroup = this.ownerDoc.createElement("div");
		metaActionsGroup.className = "ne-tiff-controls-group";

		this.metaBadgeEl = this.ownerDoc.createElement("span");
		this.metaBadgeEl.className = "ne-tiff-meta-badge";
		metaActionsGroup.appendChild(this.metaBadgeEl);

		this.copyPngBtnEl = this.ownerDoc.createElement("button");
		this.copyPngBtnEl.type = "button";
		this.copyPngBtnEl.className = "ne-office-btn ne-tiff-copy-png-btn";
		this.copyPngBtnEl.textContent = "Copy page image";
		this.copyPngBtnEl.setAttribute("aria-label", "Copy current page image");
		this.copyPngBtnEl.addEventListener("click", () => {
			void this.copyCurrentPageAsPng();
		});
		metaActionsGroup.appendChild(this.copyPngBtnEl);

		this.darkModeBtnEl = this.ownerDoc.createElement("button");
		this.darkModeBtnEl.type = "button";
		this.darkModeBtnEl.className = "ne-office-btn ne-tiff-dark-btn";
		this.darkModeBtnEl.textContent = "Smart dark mode";
		this.darkModeBtnEl.setAttribute("aria-label", "Toggle smart dark mode");
		this.darkModeBtnEl.addEventListener("click", () => {
			this.setThemeMode(this.themeMode === "original" ? "smart-dark" : "original");
		});
		metaActionsGroup.appendChild(this.darkModeBtnEl);

		controlsEl.appendChild(metaActionsGroup);

		// Main viewer body (optional thumbnail rail + image stage)
		const workspaceEl = this.ownerDoc.createElement("div");
		workspaceEl.className = "ne-tiff-workspace";
		this.rootEl.appendChild(workspaceEl);

		if (pages.length > 1) {
			const stripEl = this.ownerDoc.createElement("div");
			stripEl.className = "ne-tiff-thumbnails";
			stripEl.setAttribute("role", "tablist");
			stripEl.setAttribute("aria-label", "TIFF pages");

			for (let idx = 0; idx < pages.length; idx += 1) {
				const page = pages[idx];
				if (!page) {
					continue;
				}
				const thumbBtn = this.ownerDoc.createElement("button");
				thumbBtn.type = "button";
				thumbBtn.className = "ne-tiff-thumb";
				thumbBtn.setAttribute("role", "tab");
				thumbBtn.setAttribute("data-page-index", String(idx));
				thumbBtn.setAttribute("aria-label", `Page ${idx + 1}`);

				const thumbImg = this.ownerDoc.createElement("img");
				thumbImg.className = "ne-tiff-thumb-img";
				thumbImg.src = this.pngCache.getImageUrl(page);
				thumbImg.alt = `${this.fileName} — Page ${idx + 1}`;
				thumbBtn.appendChild(thumbImg);

				const thumbNum = this.ownerDoc.createElement("span");
				thumbNum.className = "ne-tiff-thumb-label";
				thumbNum.textContent = String(idx + 1);
				thumbBtn.appendChild(thumbNum);

				thumbBtn.addEventListener("click", () => {
					this.selectPage(idx);
				});

				stripEl.appendChild(thumbBtn);
				this.thumbButtons.push(thumbBtn);
			}

			workspaceEl.appendChild(stripEl);
		}

		this.stageWrapEl = this.ownerDoc.createElement("div");
		this.stageWrapEl.className = "ne-tiff-stage";
		workspaceEl.appendChild(this.stageWrapEl);

		this.paperEl = this.ownerDoc.createElement("div");
		this.paperEl.className = "ne-office-paper ne-tiff-paper";
		this.stageWrapEl.appendChild(this.paperEl);

		this.imageEl = this.ownerDoc.createElement("img");
		this.imageEl.className = "ne-tiff-image";
		this.paperEl.appendChild(this.imageEl);

		// Ctrl/Cmd + Wheel zoom
		this.onWheelHandler = (evt: WheelEvent) => {
			if (!evt.ctrlKey && !evt.metaKey) {
				return;
			}
			evt.preventDefault();
			const delta = evt.deltaY < 0 ? ZOOM_STEP : -ZOOM_STEP;
			this.adjustZoom(delta);
		};
		this.stageWrapEl.addEventListener("wheel", this.onWheelHandler, { passive: false });

		// Keyboard navigation across pages
		this.onKeyDownHandler = (evt: KeyboardEvent) => {
			if (this.pages.length <= 1) {
				return;
			}
			if (evt.key === "ArrowLeft" || evt.key === "PageUp") {
				if (this.currentPageIndex > 0) {
					evt.preventDefault();
					this.selectPage(this.currentPageIndex - 1);
				}
			} else if (evt.key === "ArrowRight" || evt.key === "PageDown") {
				if (this.currentPageIndex + 1 < this.pages.length) {
					evt.preventDefault();
					this.selectPage(this.currentPageIndex + 1);
				}
			}
		};
		this.rootEl.addEventListener("keydown", this.onKeyDownHandler);

		this.applyThemeState();
		this.selectPage(this.currentPageIndex);
	}

	private getCurrentPage(): TiffDecodedPage | undefined {
		return this.pages[this.currentPageIndex];
	}

	private selectPage(pageIndex: number): void {
		const page = this.pages[pageIndex];
		if (!page) {
			return;
		}
		this.currentPageIndex = pageIndex;
		const pageNum = pageIndex + 1;

		this.imageEl.src = this.pngCache.getImageUrl(page);
		this.imageEl.alt = `${this.fileName} (Page ${pageNum} of ${this.pages.length})`;
		this.imageEl.setAttribute("data-page-index", String(pageIndex));
		this.imageEl.setAttribute("data-width", String(page.width));
		this.imageEl.setAttribute("data-height", String(page.height));

		this.rootEl.setAttribute("data-current-page", String(pageNum));
		this.rootEl.setAttribute("data-width", String(page.width));
		this.rootEl.setAttribute("data-height", String(page.height));
		if (page.dpiX !== undefined) {
			this.rootEl.setAttribute("data-dpi-x", String(page.dpiX));
		} else {
			this.rootEl.removeAttribute("data-dpi-x");
		}
		if (page.dpiY !== undefined) {
			this.rootEl.setAttribute("data-dpi-y", String(page.dpiY));
		} else {
			this.rootEl.removeAttribute("data-dpi-y");
		}

		this.metaBadgeEl.textContent = formatTiffPageMetadata(page, this.pages.length);

		if (this.pagerLabelEl) {
			this.pagerLabelEl.textContent = `Page ${pageNum} of ${this.pages.length}`;
		}
		if (this.prevBtnEl) {
			this.prevBtnEl.disabled = pageIndex <= 0;
		}
		if (this.nextBtnEl) {
			this.nextBtnEl.disabled = pageIndex + 1 >= this.pages.length;
		}

		for (let i = 0; i < this.thumbButtons.length; i += 1) {
			const btn = this.thumbButtons[i];
			if (!btn) {
				continue;
			}
			const isActive = i === pageIndex;
			btn.classList.toggle("is-active", isActive);
			btn.setAttribute("aria-selected", isActive ? "true" : "false");
			if (isActive) {
				btn.setAttribute("aria-current", "page");
			} else {
				btn.removeAttribute("aria-current");
			}
		}

		this.applyImagePresentation();
	}

	private adjustZoom(delta: number): void {
		const nextZoom = Math.min(MAX_TIFF_ZOOM, Math.max(MIN_TIFF_ZOOM, Number((this.zoom + delta).toFixed(2))));
		this.zoomMode = "custom";
		this.zoom = nextZoom;
		this.applyImagePresentation();
	}

	private rotateBy(deltaDeg: number): void {
		this.rotationDeg = ((this.rotationDeg + deltaDeg) % 360 + 360) % 360;
		this.applyImagePresentation();
	}

	private applyImagePresentation(): void {
		const page = this.getCurrentPage();
		this.rootEl.setAttribute("data-rotation", String(this.rotationDeg));
		this.rootEl.classList.toggle("ne-tiff-zoom-fit", this.zoomMode === "fit");
		this.rootEl.classList.toggle("ne-tiff-zoom-custom", this.zoomMode === "custom");

		if (page) {
			const displayW = Math.round(page.width * this.zoom);
			const displayH = Math.round(page.height * this.zoom);
			this.imageEl.style.setProperty("--ne-tiff-natural-w", `${page.width}px`);
			this.imageEl.style.setProperty("--ne-tiff-natural-h", `${page.height}px`);
			this.imageEl.style.setProperty("--ne-tiff-display-w", `${displayW}px`);
			this.imageEl.style.setProperty("--ne-tiff-display-h", `${displayH}px`);
		}

		this.imageEl.style.setProperty("--ne-tiff-rotation", `${this.rotationDeg}deg`);
		this.rootEl.style.setProperty("--ne-tiff-zoom", String(this.zoom));
		this.rootEl.setAttribute("data-zoom", String(this.zoom));
		this.paperEl.setAttribute("data-rotation", String(this.rotationDeg));

		this.zoomLabelEl.textContent =
			this.zoomMode === "fit" ? "Fit" : `${Math.round(this.zoom * 100)}%`;
		this.fitBtnEl.classList.toggle("is-active", this.zoomMode === "fit");
		this.actualBtnEl.classList.toggle("is-active", this.zoomMode === "custom" && this.zoom === 1);
		this.zoomOutBtnEl.disabled = this.zoomMode === "custom" && this.zoom <= MIN_TIFF_ZOOM;
		this.zoomInBtnEl.disabled = this.zoomMode === "custom" && this.zoom >= MAX_TIFF_ZOOM;
	}

	private applyThemeState(): void {
		const isDark = this.themeMode === "smart-dark";
		this.rootEl.classList.toggle("ne-office-smart-dark", isDark);
		this.darkModeBtnEl.classList.toggle("is-active", isDark);
		this.darkModeBtnEl.textContent = isDark ? "Original colors" : "Smart dark mode";
	}

	private async copyCurrentPageAsPng(): Promise<void> {
		const page = this.getCurrentPage();
		if (!page) {
			return;
		}
		if (
			typeof navigator === "undefined" ||
			!navigator.clipboard ||
			typeof navigator.clipboard.write !== "function" ||
			typeof ClipboardItem !== "function"
		) {
			showNotice("Image clipboard copy is not supported in this environment.");
			return;
		}
		try {
			const pngBytes = this.pngCache.getPngBytes(page);
			const blob = new Blob([toExactArrayBuffer(pngBytes)], { type: "image/png" });
			await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
			showNotice("Copied current page image to clipboard.");
		} catch {
			showNotice("Could not copy current page image.");
		}
	}

	getOutline(): DocumentOutlineItem[] {
		return [...this.outline];
	}

	navigateTo(target: EmbedSubpathTarget): boolean {
		const resolved = resolveTiffTargetPages(target, this.pages.length);
		const first = resolved[0];
		if (first === undefined) {
			return false;
		}
		this.selectPage(first);
		return true;
	}

	search(_query: string): DocumentSearchMatch[] {
		return [];
	}

	highlightMatch(_matchIndex: number): void {
		// Raster TIFF images do not carry embedded text runs.
	}

	clearSearch(): void {
		// No search highlights to clear for raster TIFF images.
	}

	setZoom(scale: number): void {
		const clamped = Math.min(MAX_TIFF_ZOOM, Math.max(MIN_TIFF_ZOOM, Number(scale.toFixed(2))));
		this.zoom = clamped;
		this.zoomMode = clamped === 1 ? "fit" : "custom";
		this.applyImagePresentation();
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.themeMode = mode;
		this.applyThemeState();
	}

	toMarkdown(): string {
		const lines: string[] = [
			`![[${this.filePath}]]`,
			"",
			`- Pages: ${this.pages.length}`,
		];
		for (const page of this.pages) {
			lines.push(
				`- Page ${page.pageIndex + 1}: ${formatTiffPageMetadata(page, this.pages.length)}`
			);
		}
		return lines.join("\n");
	}

	destroy(): void {
		if (this.disposed) {
			return;
		}
		this.disposed = true;
		this.stageWrapEl.removeEventListener("wheel", this.onWheelHandler);
		this.rootEl.removeEventListener("keydown", this.onKeyDownHandler);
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

	constructor(
		pages: readonly TiffDecodedPage[],
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	) {
		this.containerEl = context.containerEl;
		this.filePath = context.filePath;
		this.pages = pages;

		const resolved = resolveTiffTargetPages(context.target, pages.length);
		this.displayedIndices = resolved.length > 0 ? resolved : pages.length > 0 ? [0] : [];

		const ownerDoc = this.containerEl.ownerDocument;
		this.containerEl.replaceChildren();

		this.rootEl = ownerDoc.createElement("div");
		this.rootEl.className = "ne-tiff-root ne-tiff-embed";
		this.rootEl.setAttribute("data-page-count", String(pages.length));
		this.rootEl.classList.toggle("ne-office-smart-dark", context.themeMode === "smart-dark");
		this.containerEl.appendChild(this.rootEl);

		for (const pageIndex of this.displayedIndices) {
			const page = pages[pageIndex];
			if (!page) {
				continue;
			}
			const pageNum = pageIndex + 1;

			const cardEl = ownerDoc.createElement("figure");
			cardEl.className = "ne-office-paper ne-tiff-paper ne-tiff-embed-card";
			cardEl.setAttribute("data-page-index", String(pageIndex));
			cardEl.setAttribute("data-page-number", String(pageNum));
			cardEl.setAttribute("data-width", String(page.width));
			cardEl.setAttribute("data-height", String(page.height));

			const imgEl = ownerDoc.createElement("img");
			imgEl.className = "ne-tiff-image ne-tiff-embed-image";
			imgEl.src = this.pngCache.getImageUrl(page);
			imgEl.alt = `${context.fileName} (Page ${pageNum} of ${pages.length})`;
			imgEl.setAttribute("data-width", String(page.width));
			imgEl.setAttribute("data-height", String(page.height));
			cardEl.appendChild(imgEl);

			const captionEl = ownerDoc.createElement("figcaption");
			captionEl.className = "ne-tiff-embed-caption";
			const pagePrefix = pages.length > 1 ? `Page ${pageNum} / ${pages.length} · ` : "";
			captionEl.textContent = `${pagePrefix}${formatTiffPageMetadata(page, pages.length)}`;
			cardEl.appendChild(captionEl);

			this.rootEl.appendChild(cardEl);
		}
	}

	getOutline(): DocumentOutlineItem[] {
		return [];
	}

	navigateTo(_target: EmbedSubpathTarget): boolean {
		return false;
	}

	search(_query: string): DocumentSearchMatch[] {
		return [];
	}

	highlightMatch(_matchIndex: number): void {
		// No text search in raster embed.
	}

	clearSearch(): void {
		// No text search in raster embed.
	}

	setThemeMode(mode: ViewerThemeMode): void {
		this.rootEl.classList.toggle("ne-office-smart-dark", mode === "smart-dark");
	}

	toMarkdown(): string {
		const firstIdx = this.displayedIndices[0];
		const suffix =
			firstIdx !== undefined && this.pages.length > 1 ? `#page=${firstIdx + 1}` : "";
		return `![[${this.filePath}${suffix}]]`;
	}

	destroy(): void {
		if (this.disposed) {
			return;
		}
		this.disposed = true;
		this.pngCache.dispose();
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
 * Standalone single-page and multi-page `.tif` / `.tiff` viewer adapter using `utif2`
 * and pure-TypeScript RGBA-to-PNG encoding.
 */
export class TiffFormatAdapter implements FormatRendererAdapter {
	readonly id = "tiff-utif2";
	readonly family = "tiff" as const;
	readonly extensions: readonly OfficeExtension[] = FAMILY_EXTENSIONS.tiff;
	readonly capabilities: FormatRendererCapabilities = {
		supportsLayoutToggle: false,
		supportsSpeakerNotes: false,
		supportsOutline: true,
		supportsSearch: false,
		supportsMarkdownExport: true,
		supportsZoom: true,
	};

	render(context: FormatRenderContext): Promise<FormatRenderSession> {
		const pages = decodeTiffPages(new Uint8Array(context.data));
		const session = new TiffViewerSession(pages, context);
		context.onOutlineChange?.(session.getOutline());
		return Promise.resolve(session);
	}

	renderEmbed(
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	): Promise<FormatRenderSession> {
		const pages = decodeTiffPages(new Uint8Array(context.data));
		return Promise.resolve(new TiffEmbedSession(pages, context));
	}

	extractIndexData(
		data: ArrayBuffer,
		filePath: string,
		_extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null> {
		const pages = decodeTiffPages(new Uint8Array(data));
		return Promise.resolve({
			path: filePath,
			mtime,
			size,
			family: "tiff",
			title: getFileTitle(filePath),
			sections: pages.map((page, index) => {
				const pageNum = index + 1;
				return {
					locationLabel: `Page ${pageNum}`,
					subpath: `#page=${pageNum}`,
					text: formatTiffPageMetadata(page, pages.length),
				};
			}),
		});
	}
}
