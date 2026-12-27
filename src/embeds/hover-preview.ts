import type { MarkdownView, TFile } from "obsidian";
import { isOfficeExtension } from "../contracts/types";
import { getEnabledExtensions } from "../settings";
import { clamp, setCssVars } from "../utils/dom";
import { parseOfficeEmbedLink } from "./embed-parser";
import { EmbedCardController, type EmbedHostContext } from "./embed-renderer";

const INTERNAL_LINK_SELECTOR = "a.internal-link, .cm-hmd-internal-link";
const EXTERNAL_SCHEME_RE = /^[a-z][a-z0-9+.-]*:/i;
const DEFAULT_OPEN_DELAY_MS = 180;
const DEFAULT_CLOSE_DELAY_MS = 150;
const POPOVER_MAX_WIDTH = 520;
const POPOVER_MAX_HEIGHT = 460;
const VIEWPORT_MARGIN = 12;
const ANCHOR_GAP = 8;

export interface ExtractedOfficeHoverTarget {
	linkPath: string;
	rawSubpath: string;
}

export interface HoverPreviewOptions {
	openDelayMs?: number;
	closeDelayMs?: number;
}

function asElement(target: EventTarget | null): Element | null {
	if (!target || typeof target !== "object") return null;
	const candidate = target as { nodeType?: unknown; closest?: unknown };
	return candidate.nodeType === 1 && typeof candidate.closest === "function"
		? (target as Element)
		: null;
}

function hasOfficeFileExtension(linkPath: string): boolean {
	if (!linkPath || EXTERNAL_SCHEME_RE.test(linkPath)) return false;
	const lastSlash = Math.max(linkPath.lastIndexOf("/"), linkPath.lastIndexOf("\\"));
	const baseName = lastSlash >= 0 ? linkPath.slice(lastSlash + 1) : linkPath;
	const lastDot = baseName.lastIndexOf(".");
	if (lastDot <= 0) return false;
	return isOfficeExtension(baseName.slice(lastDot + 1).toLowerCase());
}

function stripWikilinkBrackets(raw: string): string {
	const trimmed = raw.trim();
	if (trimmed.startsWith("![[") && trimmed.endsWith("]]")) {
		return trimmed.slice(3, -2).trim();
	}
	if (trimmed.startsWith("[[") && trimmed.endsWith("]]")) {
		return trimmed.slice(2, -2).trim();
	}
	return trimmed;
}

/**
 * Extracts a target vault linkpath and optional subpath from an Obsidian internal link element.
 * Returns null if the element is not an Office/Hangul internal link target.
 */
export function extractOfficeHoverTarget(el: Element): ExtractedOfficeHoverTarget | null {
	if (el.classList.contains("external-link")) return null;
	const linkEl =
		el.closest(INTERNAL_LINK_SELECTOR) ??
		(el.hasAttribute("data-href") || el.hasAttribute("href") ? el : null);
	if (!linkEl || linkEl.classList.contains("external-link")) return null;

	const rawAttr =
		linkEl.getAttribute("data-href")?.trim() ||
		linkEl.getAttribute("href")?.trim() ||
		linkEl.textContent?.trim() ||
		"";
	if (!rawAttr) return null;

	const parsed = parseOfficeEmbedLink(stripWikilinkBrackets(rawAttr));
	if (!parsed.linkpath || !hasOfficeFileExtension(parsed.linkpath)) {
		return null;
	}

	return {
		linkPath: parsed.linkpath,
		rawSubpath: parsed.subpath,
	};
}

function computePopoverPosition(
	linkEl: Element,
	clientX: number,
	clientY: number,
	doc: Document
): { x: number; y: number } {
	const win = doc.defaultView ?? (typeof window !== "undefined" ? window : null);
	const viewportWidth = win && win.innerWidth > 0 ? win.innerWidth : 1024;
	const viewportHeight = win && win.innerHeight > 0 ? win.innerHeight : 768;

	const popoverWidth = Math.min(POPOVER_MAX_WIDTH, Math.max(240, viewportWidth - VIEWPORT_MARGIN * 2));
	const popoverHeight = Math.min(POPOVER_MAX_HEIGHT, Math.max(200, viewportHeight - VIEWPORT_MARGIN * 2));

	const rect = linkEl.getBoundingClientRect();
	const hasRect = rect.width > 0 || rect.height > 0;
	const preferredX = hasRect ? rect.left : clientX + ANCHOR_GAP;
	const belowY = (hasRect ? rect.bottom : clientY) + ANCHOR_GAP;
	const aboveY = (hasRect ? rect.top : clientY) - popoverHeight - ANCHOR_GAP;

	const maxX = Math.max(VIEWPORT_MARGIN, viewportWidth - popoverWidth - VIEWPORT_MARGIN);
	const maxY = Math.max(VIEWPORT_MARGIN, viewportHeight - popoverHeight - VIEWPORT_MARGIN);

	const x = clamp(preferredX, VIEWPORT_MARGIN, maxX);
	const preferredY =
		belowY + popoverHeight + VIEWPORT_MARGIN <= viewportHeight || aboveY < VIEWPORT_MARGIN
			? belowY
			: aboveY;
	const y = clamp(preferredY, VIEWPORT_MARGIN, maxY);

	return { x: Math.round(x), y: Math.round(y) };
}

export class OfficeLinkHoverPreviewController {
	private readonly host: EmbedHostContext;
	private readonly doc: Document;
	private readonly openDelayMs: number;
	private readonly closeDelayMs: number;

	private openTimer: number | null = null;
	private closeTimer: number | null = null;
	private pendingLinkEl: Element | null = null;
	private activeLinkEl: Element | null = null;
	private activeTargetKey: string | null = null;
	private popoverEl: HTMLElement | null = null;
	private embedController: EmbedCardController | null = null;
	private destroyed = false;

	private readonly onMouseOverBound: (evt: MouseEvent) => void;
	private readonly onMouseOutBound: (evt: MouseEvent) => void;
	private readonly onKeyDownBound: (evt: KeyboardEvent) => void;

	constructor(host: EmbedHostContext, doc: Document = window.document, options?: HoverPreviewOptions) {
		this.host = host;
		this.doc = doc;
		this.openDelayMs = options?.openDelayMs ?? DEFAULT_OPEN_DELAY_MS;
		this.closeDelayMs = options?.closeDelayMs ?? DEFAULT_CLOSE_DELAY_MS;

		this.onMouseOverBound = (evt: MouseEvent) => this.handleMouseOver(evt);
		this.onMouseOutBound = (evt: MouseEvent) => this.handleMouseOut(evt);
		this.onKeyDownBound = (evt: KeyboardEvent) => this.handleKeyDown(evt);

		this.doc.addEventListener("mouseover", this.onMouseOverBound);
		this.doc.addEventListener("mouseout", this.onMouseOutBound);
		this.doc.addEventListener("keydown", this.onKeyDownBound);
	}

	isOpen(): boolean {
		return this.popoverEl !== null;
	}

	closePopover(): void {
		this.cancelCloseTimer();
		if (this.embedController) {
			try {
				this.embedController.destroy();
			} finally {
				this.embedController = null;
			}
		}
		if (this.popoverEl) {
			this.popoverEl.remove();
			this.popoverEl = null;
		}
		this.activeLinkEl = null;
		this.activeTargetKey = null;
	}

	destroy(): void {
		if (this.destroyed) return;
		this.destroyed = true;
		this.cancelOpenTimer();
		this.closePopover();
		this.doc.removeEventListener("mouseover", this.onMouseOverBound);
		this.doc.removeEventListener("mouseout", this.onMouseOutBound);
		this.doc.removeEventListener("keydown", this.onKeyDownBound);
	}

	private handleMouseOver(evt: MouseEvent): void {
		if (this.destroyed || !this.host.settings.enableHoverPreview) return;
		const targetEl = asElement(evt.target);
		if (!targetEl) return;

		if (this.popoverEl?.contains(targetEl)) {
			this.cancelCloseTimer();
			return;
		}

		const linkEl = targetEl.closest(INTERNAL_LINK_SELECTOR);
		if (!linkEl) return;

		if (this.popoverEl && this.activeLinkEl === linkEl) {
			this.cancelCloseTimer();
			return;
		}

		if (!(evt.ctrlKey || evt.metaKey)) return;

		const extracted = extractOfficeHoverTarget(linkEl);
		if (!extracted) return;

		const { workspace } = this.host.app;
		const owner = workspace.getLeavesOfType("markdown")
			.find(({ view }) => view.containerEl.contains(linkEl));
		const sourcePath = (owner?.view as MarkdownView | undefined)?.file?.path ?? workspace.getActiveFile()?.path ?? "";
		const file = this.host.app.metadataCache.getFirstLinkpathDest(extracted.linkPath, sourcePath);
		if (!file) return;

		const ext = file.extension.toLowerCase();
		if (!isOfficeExtension(ext)) return;
		if (!getEnabledExtensions(this.host.settings).includes(ext)) return;
		if (!this.host.registry.getAdapterForExtension(ext)) return;

		const targetKey = `${file.path}\u0000${extracted.rawSubpath}`;
		if (this.popoverEl && this.activeLinkEl === linkEl && this.activeTargetKey === targetKey) {
			this.cancelCloseTimer();
			return;
		}
		if (this.pendingLinkEl === linkEl && this.openTimer !== null) {
			return;
		}

		this.cancelOpenTimer();
		this.cancelCloseTimer();
		this.pendingLinkEl = linkEl;

		const clientX = evt.clientX;
		const clientY = evt.clientY;
		this.openTimer = window.setTimeout(() => {
			this.openTimer = null;
			this.pendingLinkEl = null;
			if (this.destroyed || !this.host.settings.enableHoverPreview || !linkEl.isConnected) {
				return;
			}
			this.openPopover(linkEl, file, sourcePath, extracted.rawSubpath, targetKey, clientX, clientY);
		}, this.openDelayMs);
	}

	private handleMouseOut(evt: MouseEvent): void {
		if (this.destroyed) return;
		const targetEl = asElement(evt.target);
		const relatedEl = asElement(evt.relatedTarget);

		if (
			this.pendingLinkEl &&
			targetEl &&
			this.pendingLinkEl.contains(targetEl) &&
			!(relatedEl && this.pendingLinkEl.contains(relatedEl))
		) {
			this.cancelOpenTimer();
		}

		if (!this.popoverEl) return;

		const movedIntoPopover = relatedEl !== null && this.popoverEl.contains(relatedEl);
		const movedIntoActiveLink =
			relatedEl !== null && this.activeLinkEl !== null && this.activeLinkEl.contains(relatedEl);
		if (movedIntoPopover || movedIntoActiveLink) {
			return;
		}

		const leftPopover = targetEl !== null && this.popoverEl.contains(targetEl);
		const leftActiveLink =
			targetEl !== null && this.activeLinkEl !== null && this.activeLinkEl.contains(targetEl);
		if (leftPopover || leftActiveLink) {
			this.scheduleClose();
		}
	}

	private handleKeyDown(evt: KeyboardEvent): void {
		if (this.destroyed || evt.key !== "Escape") return;
		this.cancelOpenTimer();
		if (this.popoverEl) {
			this.closePopover();
		}
	}

	private openPopover(
		linkEl: Element,
		file: TFile,
		sourcePath: string,
		rawSubpath: string,
		targetKey: string,
		clientX: number,
		clientY: number
	): void {
		if (!this.doc.body) return;
		this.closePopover();

		const popover = createDiv({
			cls: "ne-hover-preview-popover",
			attr: {
				role: "dialog",
				"data-file-path": file.path,
				"data-subpath": rawSubpath,
			},
		});
		if (popover.ownerDocument !== this.doc && typeof this.doc.adoptNode === "function") {
			this.doc.adoptNode(popover);
		}

		const { x, y } = computePopoverPosition(linkEl, clientX, clientY, this.doc);
		const cssProps = {
			"--ne-hover-x": `${x}px`,
			"--ne-hover-y": `${y}px`,
		};
		if (typeof popover.setCssProps === "function") {
			popover.setCssProps(cssProps);
		} else {
			setCssVars(popover, cssProps);
		}

		const controller = new EmbedCardController({
			host: this.host,
			file,
			sourcePath,
			rawSubpath,
			ownerDocument: this.doc,
			lazy: false,
		});
		controller.openBtnEl.addEventListener("click", () => this.closePopover());
		popover.appendChild(controller.cardEl);
		this.doc.body.appendChild(popover);

		this.popoverEl = popover;
		this.embedController = controller;
		this.activeLinkEl = linkEl;
		this.activeTargetKey = targetKey;
		controller.start();
	}

	private cancelOpenTimer(): void {
		if (this.openTimer !== null) {
			window.clearTimeout(this.openTimer);
			this.openTimer = null;
		}
		this.pendingLinkEl = null;
	}

	private scheduleClose(): void {
		this.cancelCloseTimer();
		this.closeTimer = window.setTimeout(() => {
			this.closeTimer = null;
			this.closePopover();
		}, this.closeDelayMs);
	}

	private cancelCloseTimer(): void {
		if (this.closeTimer !== null) {
			window.clearTimeout(this.closeTimer);
			this.closeTimer = null;
		}
	}
}
