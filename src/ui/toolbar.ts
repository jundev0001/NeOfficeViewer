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
	onCopyMarkdown: () => void;
	onCreateCompanionNote: () => void;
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
	private readonly copyMarkdownBtnEl: HTMLButtonElement;
	private readonly companionNoteBtnEl: HTMLButtonElement;
	private searchOpen = false;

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
		this.copyLocationLinkBtnEl = this.btn(right, "link", t("toolbar.copyLocationLink"), (evt) =>
			callbacks.onCopyLocationLink?.(evt.shiftKey)
		);
		this.copyQuoteBtnEl = this.btn(right, "quote", t("toolbar.copyQuote"), () => callbacks.onCopyCitedQuote?.());
		this.copyMarkdownBtnEl = this.btn(right, "clipboard-copy", t("toolbar.copyMarkdown"), callbacks.onCopyMarkdown);
		this.companionNoteBtnEl = this.btn(
			right,
			"file-plus-2",
			t("toolbar.createCompanionNote"),
			callbacks.onCreateCompanionNote
		);
		this.btn(right, "external-link", t("toolbar.openInDefaultApp"), callbacks.onOpenDefaultApp);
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

		this.copyLocationLinkBtnEl.toggleClass("ne-office-hidden", !state.showMarkdownActions);
		this.copyQuoteBtnEl.toggleClass("ne-office-hidden", !state.showMarkdownActions);
		this.copyMarkdownBtnEl.toggleClass("ne-office-hidden", !state.showMarkdownActions);
		this.companionNoteBtnEl.toggleClass("ne-office-hidden", !state.showMarkdownActions);

		const hasMatches = state.matchCount > 0;
		this.searchCountEl.setText(hasMatches ? `${state.matchIndex + 1} / ${state.matchCount}` : t("toolbar.searchNoMatches"));
		this.searchPrevBtnEl.disabled = !hasMatches;
		this.searchNextBtnEl.disabled = !hasMatches;
	}

	destroy(): void {
		this.containerEl.remove();
	}
}
