import { setIcon, setTooltip } from "obsidian";
import {
	hasSanitizationActivity,
	type SanitizationReport,
	type ViewerThemeMode,
	type WordLayoutMode,
} from "../contracts/types";
import { t } from "../i18n";

export interface ViewerToolbarCallbacks {
	onToggleOutline: () => void;
	onChangeLayout: (mode: WordLayoutMode) => void;
	onToggleSpeakerNotes: () => void;
	onZoomIn: () => void;
	onZoomOut: () => void;
	onZoomFit: () => void;
	onSearchQuery: (query: string) => void;
	onSearchNext: () => void;
	onSearchPrev: () => void;
	onSearchClose: () => void;
	onToggleThemeMode: () => void;
	onCopyLocationLink?: (asEmbed: boolean) => void;
	onCopyCitedQuote?: () => void;
	onAppendQuoteToCompanion?: () => void;
	onCopyMarkdown: () => void;
	onCreateCompanionNote: (openSplit?: boolean) => void;
	onPrint?: () => void;
	onOpenDefaultApp: () => void;
}

export interface ViewerToolbarState {
	formatBadge: string;
	themeMode: ViewerThemeMode;
	layoutMode: WordLayoutMode;
	zoom: number;
	showLayoutToggle: boolean;
	showOutlineToggle: boolean;
	outlineVisible: boolean;
	showSpeakerNotesToggle: boolean;
	speakerNotesVisible: boolean;
	showMarkdownActions: boolean;
	sanitizationReport?: SanitizationReport | null;
	matchIndex: number;
	matchCount: number;
}

function buildSanitizationDetails(report: SanitizationReport): string {
	return [
		report.macrosStripped && "macros",
		report.activeXStripped && "ActiveX",
		report.externalTrackingBlocked > 0 && `${report.externalTrackingBlocked} remote link(s)`,
		report.svgsSanitized > 0 && `${report.svgsSanitized} SVG(s)`,
	]
		.filter((v): v is string => Boolean(v))
		.join(", ");
}

export class ViewerToolbar {
	readonly containerEl: HTMLElement;
	private readonly callbacks: ViewerToolbarCallbacks;
	private readonly formatBadgeEl: HTMLElement;
	private readonly sanitizedBadgeEl: HTMLElement;
	private readonly outlineBtnEl: HTMLButtonElement;
	private readonly pageViewBtnEl: HTMLButtonElement;
	private readonly continuousViewBtnEl: HTMLButtonElement;
	private readonly layoutGroupEl: HTMLElement;
	private readonly speakerNotesBtnEl: HTMLButtonElement;
	private readonly zoomLabelEl: HTMLElement;
	private readonly searchToggleBtnEl: HTMLButtonElement;
	private readonly searchBarEl: HTMLElement;
	private readonly searchInputEl: HTMLInputElement;
	private readonly searchCountEl: HTMLElement;
	private readonly searchPrevBtnEl: HTMLButtonElement;
	private readonly searchNextBtnEl: HTMLButtonElement;
	private readonly themeBtnEl: HTMLButtonElement;
	private readonly copyLocationLinkBtnEl: HTMLButtonElement;
	private readonly copyQuoteBtnEl: HTMLButtonElement;
	private readonly appendQuoteBtnEl: HTMLButtonElement;
	private readonly copyMarkdownBtnEl: HTMLButtonElement;
	private readonly companionNoteBtnEl: HTMLButtonElement;
	private readonly printBtnEl: HTMLButtonElement;
	private readonly overflowWrapEl: HTMLElement;
	private readonly overflowBtnEl: HTMLButtonElement;
	private readonly overflowMenuEl: HTMLElement;
	private readonly overflowCopyLocationItemEl: HTMLButtonElement;
	private readonly overflowCopyQuoteItemEl: HTMLButtonElement;
	private readonly overflowAppendQuoteItemEl: HTMLButtonElement;
	private readonly overflowCopyMarkdownItemEl: HTMLButtonElement;
	private readonly overflowCompanionNoteItemEl: HTMLButtonElement;
	private readonly overflowItems: HTMLButtonElement[] = [];
	private readonly onOverflowBtnKeyDown: (evt: KeyboardEvent) => void;
	private readonly onOverflowMenuKeyDown: (evt: KeyboardEvent) => void;
	private readonly onDocPointerDown: (evt: Event) => void;
	private readonly onDocKeyDown: (evt: KeyboardEvent) => void;
	private boundDoc: Document | null = null;
	private searchOpen = false;
	private overflowOpen = false;

	constructor(parentEl: HTMLElement, callbacks: ViewerToolbarCallbacks) {
		this.callbacks = callbacks;
		this.containerEl = parentEl.createDiv({ cls: "ne-office-toolbar" });
		const left = this.containerEl.createDiv({ cls: "ne-office-toolbar-group" });
		this.formatBadgeEl = left.createSpan({ cls: "ne-office-badge", text: "FILE" });
		this.sanitizedBadgeEl = left.createSpan({
			cls: "ne-office-badge ne-office-badge--sanitized ne-office-hidden",
		});
		this.outlineBtnEl = this.btn(left, "list", t("toolbar.outline"), callbacks.onToggleOutline);
		this.layoutGroupEl = left.createDiv({ cls: "ne-office-toolbar-group" });
		this.pageViewBtnEl = this.btn(this.layoutGroupEl, "file-text", t("toolbar.pageView"), () =>
			callbacks.onChangeLayout("page")
		);
		this.continuousViewBtnEl = this.btn(this.layoutGroupEl, "align-justify", t("toolbar.continuousView"), () =>
			callbacks.onChangeLayout("continuous")
		);
		this.speakerNotesBtnEl = this.btn(left, "sticky-note", t("toolbar.speakerNotes"), callbacks.onToggleSpeakerNotes);

		const center = this.containerEl.createDiv({ cls: "ne-office-toolbar-group" });
		this.btn(center, "zoom-out", t("toolbar.zoomOut"), callbacks.onZoomOut);
		this.zoomLabelEl = center.createSpan({ cls: "ne-office-zoom-label", text: "100%" });
		this.btn(center, "zoom-in", t("toolbar.zoomIn"), callbacks.onZoomIn);
		this.btn(center, "maximize-2", t("toolbar.zoomFit"), callbacks.onZoomFit);
		center.createSpan({ cls: "ne-office-divider" });
		this.searchToggleBtnEl = this.btn(center, "search", t("toolbar.searchToggle"), () =>
			this.searchOpen ? this.closeSearch() : this.openSearch()
		);

		this.searchBarEl = center.createDiv({ cls: "ne-office-search-bar ne-office-hidden" });
		this.searchInputEl = this.searchBarEl.createEl("input", {
			cls: "ne-office-search-input",
			attr: { type: "search", placeholder: t("toolbar.searchPlaceholder"), "aria-label": t("toolbar.searchToggle") },
		});
		this.searchCountEl = this.searchBarEl.createSpan({
			cls: "ne-office-search-count",
			text: t("toolbar.searchNoMatches"),
			attr: { "aria-live": "polite", "aria-atomic": "true" },
		});
		this.searchPrevBtnEl = this.btn(this.searchBarEl, "chevron-up", t("toolbar.searchPrevious"), callbacks.onSearchPrev);
		this.searchNextBtnEl = this.btn(this.searchBarEl, "chevron-down", t("toolbar.searchNext"), callbacks.onSearchNext);
		this.btn(this.searchBarEl, "x", t("toolbar.searchClose"), () => this.closeSearch());

		this.searchInputEl.addEventListener("input", () => callbacks.onSearchQuery(this.searchInputEl.value));
		this.searchInputEl.addEventListener("keydown", (evt: KeyboardEvent) => {
			if (evt.key === "Enter") {
				evt.preventDefault();
				(evt.shiftKey ? callbacks.onSearchPrev : callbacks.onSearchNext)();
			} else if (evt.key === "Escape") {
				evt.preventDefault();
				this.closeSearch();
			}
		});

		const right = this.containerEl.createDiv({ cls: "ne-office-toolbar-group" });
		this.themeBtnEl = this.btn(right, "moon", t("toolbar.smartDarkMode"), callbacks.onToggleThemeMode);
		const secondary = right.createDiv({ cls: "ne-office-toolbar-secondary" });
		this.copyLocationLinkBtnEl = this.btn(secondary, "link", t("toolbar.copyLocationLink"), (evt) =>
			callbacks.onCopyLocationLink?.(evt.shiftKey)
		);
		this.copyQuoteBtnEl = this.btn(secondary, "quote", t("toolbar.copyQuote"), () => callbacks.onCopyCitedQuote?.());
		this.appendQuoteBtnEl = this.btn(secondary, "bookmark-plus", t("toolbar.appendQuoteToCompanion"), () =>
			callbacks.onAppendQuoteToCompanion?.()
		);
		this.copyMarkdownBtnEl = this.btn(secondary, "clipboard-copy", t("toolbar.copyMarkdown"), callbacks.onCopyMarkdown);
		this.companionNoteBtnEl = this.btn(
			secondary,
			"file-plus-2",
			t("toolbar.createCompanionNote"),
			(evt) => callbacks.onCreateCompanionNote(evt.shiftKey)
		);
		this.printBtnEl = this.btn(secondary, "printer", t("toolbar.print"), () => callbacks.onPrint?.());
		this.btn(secondary, "external-link", t("toolbar.openInDefaultApp"), callbacks.onOpenDefaultApp);

		this.overflowWrapEl = right.createDiv({ cls: "ne-office-overflow-wrap" });
		this.overflowBtnEl = this.overflowWrapEl.createEl("button", {
			cls: "ne-office-btn ne-office-overflow-btn",
			attr: {
				type: "button",
				"aria-label": t("toolbar.moreActions"),
				"aria-haspopup": "menu",
				"aria-expanded": "false",
			},
		});
		setIcon(this.overflowBtnEl, "more-vertical");
		setTooltip(this.overflowBtnEl, t("toolbar.moreActions"));
		this.overflowBtnEl.addEventListener("click", () => {
			if (this.overflowOpen) this.closeOverflow();
			else this.openOverflow("first");
		});
		this.onOverflowBtnKeyDown = (evt: KeyboardEvent) => {
			if (evt.key === "ArrowDown") {
				evt.preventDefault();
				evt.stopPropagation();
				if (this.overflowOpen) this.focusOverflowItem("first");
				else this.openOverflow("first");
			} else if (evt.key === "ArrowUp") {
				evt.preventDefault();
				evt.stopPropagation();
				if (this.overflowOpen) this.focusOverflowItem("last");
				else this.openOverflow("last");
			} else if (evt.key === "Enter" || evt.key === " ") {
				evt.preventDefault();
				evt.stopPropagation();
				if (this.overflowOpen) this.closeOverflow(true);
				else this.openOverflow("first");
			} else if (this.overflowOpen && evt.key === "Escape") {
				evt.preventDefault();
				evt.stopPropagation();
				this.closeOverflow(true);
			} else if (this.overflowOpen && evt.key === "Tab") {
				this.closeOverflow(false);
			}
		};
		this.overflowBtnEl.addEventListener("keydown", this.onOverflowBtnKeyDown);

		this.overflowMenuEl = this.overflowWrapEl.createDiv({
			cls: "ne-office-overflow-menu ne-office-hidden",
			attr: { role: "menu" },
		});
		this.onOverflowMenuKeyDown = (evt: KeyboardEvent) => {
			this.handleOpenOverflowKeyDown(evt);
		};
		this.overflowMenuEl.addEventListener("keydown", this.onOverflowMenuKeyDown);
		this.overflowCopyLocationItemEl = this.overflowItem("link", t("toolbar.copyLocationLink"), (evt) =>
			callbacks.onCopyLocationLink?.(evt.shiftKey)
		);
		this.overflowCopyQuoteItemEl = this.overflowItem("quote", t("toolbar.copyQuote"), () =>
			callbacks.onCopyCitedQuote?.()
		);
		this.overflowAppendQuoteItemEl = this.overflowItem(
			"bookmark-plus",
			t("toolbar.appendQuoteToCompanion"),
			() => callbacks.onAppendQuoteToCompanion?.()
		);
		this.overflowCopyMarkdownItemEl = this.overflowItem(
			"clipboard-copy",
			t("toolbar.copyMarkdown"),
			callbacks.onCopyMarkdown
		);
		this.overflowCompanionNoteItemEl = this.overflowItem(
			"file-plus-2",
			t("toolbar.createCompanionNote"),
			(evt) => callbacks.onCreateCompanionNote(evt.shiftKey)
		);
		this.overflowItem("printer", t("toolbar.print"), () => callbacks.onPrint?.());
		this.overflowItem("external-link", t("toolbar.openInDefaultApp"), callbacks.onOpenDefaultApp);

		this.onDocPointerDown = (evt: Event) => {
			if (!this.overflowOpen) return;
			const target = evt.target as Node | null;
			if (target && this.overflowWrapEl.contains(target)) return;
			this.closeOverflow();
		};
		this.onDocKeyDown = (evt: KeyboardEvent) => {
			if (!this.overflowOpen) return;
			const target = evt.target as Node | null;
			if (evt.key === "Escape") {
				evt.preventDefault();
				evt.stopPropagation();
				this.closeOverflow(Boolean(target && this.overflowWrapEl.contains(target)));
				return;
			}
			if (target && this.overflowWrapEl.contains(target)) {
				this.handleOpenOverflowKeyDown(evt);
			}
		};
	}

	private overflowItem(
		iconId: string,
		label: string,
		onClick: (evt: MouseEvent) => void
	): HTMLButtonElement {
		const el = this.overflowMenuEl.createEl("button", {
			cls: "ne-office-overflow-item",
			attr: { type: "button", role: "menuitem", tabindex: "-1" },
		});
		const iconEl = el.createSpan({ cls: "ne-office-overflow-icon" });
		setIcon(iconEl, iconId);
		el.createSpan({ cls: "ne-office-overflow-label", text: label });
		el.addEventListener("click", (evt: MouseEvent) => {
			this.closeOverflow();
			onClick(evt);
		});
		this.overflowItems.push(el);
		return el;
	}

	private getVisibleOverflowItems(): HTMLButtonElement[] {
		return this.overflowItems.filter((item) => !item.classList.contains("ne-office-hidden"));
	}

	private focusOverflowItem(position: "first" | "last"): void {
		const items = this.getVisibleOverflowItems();
		if (items.length === 0) return;
		const target = position === "first" ? items[0] : items[items.length - 1];
		target?.focus();
	}

	private handleOpenOverflowKeyDown(evt: KeyboardEvent): void {
		if (!this.overflowOpen) return;
		if (evt.key === "Escape") {
			evt.preventDefault();
			evt.stopPropagation();
			this.closeOverflow(true);
			return;
		}
		if (evt.key === "Tab") {
			this.closeOverflow(false);
			return;
		}
		const items = this.getVisibleOverflowItems();
		if (items.length === 0) return;
		const active = this.containerEl.ownerDocument.activeElement;
		const currentIndex = items.findIndex((item) => item === active);

		if (evt.key === "ArrowDown") {
			evt.preventDefault();
			evt.stopPropagation();
			const nextIndex = currentIndex < 0 ? 0 : (currentIndex + 1) % items.length;
			items[nextIndex]?.focus();
		} else if (evt.key === "ArrowUp") {
			evt.preventDefault();
			evt.stopPropagation();
			const prevIndex = currentIndex < 0 ? items.length - 1 : (currentIndex - 1 + items.length) % items.length;
			items[prevIndex]?.focus();
		} else if (evt.key === "Home") {
			evt.preventDefault();
			evt.stopPropagation();
			items[0]?.focus();
		} else if (evt.key === "End") {
			evt.preventDefault();
			evt.stopPropagation();
			items[items.length - 1]?.focus();
		}
	}

	private bindOverflowDocListeners(): void {
		if (this.boundDoc) return;
		const doc = this.containerEl.ownerDocument;
		this.boundDoc = doc;
		doc.addEventListener("pointerdown", this.onDocPointerDown);
		doc.addEventListener("keydown", this.onDocKeyDown);
	}

	private unbindOverflowDocListeners(): void {
		if (!this.boundDoc) return;
		this.boundDoc.removeEventListener("pointerdown", this.onDocPointerDown);
		this.boundDoc.removeEventListener("keydown", this.onDocKeyDown);
		this.boundDoc = null;
	}

	private openOverflow(initialFocus: "first" | "last" | "none" = "none"): void {
		if (this.overflowOpen) return;
		this.overflowOpen = true;
		this.overflowMenuEl.removeClass("ne-office-hidden");
		this.overflowBtnEl.addClass("is-active");
		this.overflowBtnEl.setAttribute("aria-expanded", "true");
		this.bindOverflowDocListeners();
		if (initialFocus !== "none") {
			this.focusOverflowItem(initialFocus);
		}
	}

	closeOverflow(restoreFocus = false): void {
		this.overflowOpen = false;
		this.overflowMenuEl.addClass("ne-office-hidden");
		this.overflowBtnEl.removeClass("is-active");
		this.overflowBtnEl.setAttribute("aria-expanded", "false");
		this.unbindOverflowDocListeners();
		if (restoreFocus) {
			this.overflowBtnEl.focus();
		}
	}

	isOverflowOpen(): boolean {
		return this.overflowOpen;
	}

	private btn(parentEl: HTMLElement, iconId: string, label: string, onClick: (evt: MouseEvent) => void): HTMLButtonElement {
		const el = parentEl.createEl("button", {
			cls: "ne-office-btn",
			attr: { type: "button", "aria-label": label },
		});
		setIcon(el, iconId);
		setTooltip(el, label);
		el.addEventListener("click", onClick);
		return el;
	}

	openSearch(): void {
		this.closeOverflow(false);
		this.searchOpen = true;
		this.searchBarEl.removeClass("ne-office-hidden");
		this.searchToggleBtnEl.addClass("is-active");
		this.searchInputEl.focus();
		this.searchInputEl.select();
	}

	closeSearch(): void {
		this.searchOpen = false;
		this.searchBarEl.addClass("ne-office-hidden");
		this.searchToggleBtnEl.removeClass("is-active");
		this.searchInputEl.value = "";
		this.searchCountEl.setText(t("toolbar.searchNoMatches"));
		this.callbacks.onSearchClose();
	}

	isSearchOpen(): boolean {
		return this.searchOpen;
	}

	updateState(state: ViewerToolbarState): void {
		this.formatBadgeEl.setText(state.formatBadge);
		const report = state.sanitizationReport;
		if (hasSanitizationActivity(report) && report) {
			this.sanitizedBadgeEl.removeClass("ne-office-hidden");
			this.sanitizedBadgeEl.setText(
				report.macrosStripped ? t("toolbar.macrosStrippedBadge") : t("toolbar.sanitizedBadge")
			);
			setTooltip(this.sanitizedBadgeEl, t("toolbar.sanitizedTooltip", { details: buildSanitizationDetails(report) }));
		} else {
			this.sanitizedBadgeEl.addClass("ne-office-hidden");
		}

		this.outlineBtnEl.toggleClass("ne-office-hidden", !state.showOutlineToggle);
		this.outlineBtnEl.toggleClass("is-active", state.outlineVisible);
		this.layoutGroupEl.toggleClass("ne-office-hidden", !state.showLayoutToggle);
		this.pageViewBtnEl.toggleClass("is-active", state.layoutMode === "page");
		this.continuousViewBtnEl.toggleClass("is-active", state.layoutMode === "continuous");
		this.speakerNotesBtnEl.toggleClass("ne-office-hidden", !state.showSpeakerNotesToggle);
		this.speakerNotesBtnEl.toggleClass("is-active", state.speakerNotesVisible);
		this.zoomLabelEl.setText(`${Math.round(state.zoom * 100)}%`);

		const isSmartDark = state.themeMode === "smart-dark";
		const themeLabel = isSmartDark ? t("toolbar.originalColors") : t("toolbar.smartDarkMode");
		this.themeBtnEl.toggleClass("is-active", isSmartDark);
		this.themeBtnEl.setAttribute("aria-label", themeLabel);
		setIcon(this.themeBtnEl, isSmartDark ? "sun" : "moon");
		setTooltip(this.themeBtnEl, themeLabel);

		const hideMarkdown = !state.showMarkdownActions;
		this.copyLocationLinkBtnEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.copyQuoteBtnEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.appendQuoteBtnEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.copyMarkdownBtnEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.companionNoteBtnEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.overflowCopyLocationItemEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.overflowCopyQuoteItemEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.overflowAppendQuoteItemEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.overflowCopyMarkdownItemEl.toggleClass("ne-office-hidden", hideMarkdown);
		this.overflowCompanionNoteItemEl.toggleClass("ne-office-hidden", hideMarkdown);

		const hasMatches = state.matchCount > 0;
		this.searchCountEl.setText(hasMatches ? `${state.matchIndex + 1} / ${state.matchCount}` : t("toolbar.searchNoMatches"));
		this.searchPrevBtnEl.disabled = !hasMatches;
		this.searchNextBtnEl.disabled = !hasMatches;
	}

	destroy(): void {
		this.closeOverflow(false);
		this.overflowBtnEl.removeEventListener("keydown", this.onOverflowBtnKeyDown);
		this.overflowMenuEl.removeEventListener("keydown", this.onOverflowMenuKeyDown);
		this.containerEl.remove();
	}
}
