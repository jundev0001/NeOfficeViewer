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
	const parts: string[] = [];
	if (report.macrosStripped) {
		parts.push("macros");
	}
	if (report.activeXStripped) {
		parts.push("ActiveX");
	}
	if (report.externalTrackingBlocked > 0) {
		parts.push(`${report.externalTrackingBlocked} remote link(s)`);
	}
	if (report.svgsSanitized > 0) {
		parts.push(`${report.svgsSanitized} SVG(s)`);
	}
	return parts.join(", ");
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

	private readonly zoomOutBtnEl: HTMLButtonElement;
	private readonly zoomLabelEl: HTMLElement;
	private readonly zoomInBtnEl: HTMLButtonElement;
	private readonly zoomFitBtnEl: HTMLButtonElement;

	private readonly searchToggleBtnEl: HTMLButtonElement;
	private readonly searchBarEl: HTMLElement;
	private readonly searchInputEl: HTMLInputElement;
	private readonly searchCountEl: HTMLElement;
	private readonly searchPrevBtnEl: HTMLButtonElement;
	private readonly searchNextBtnEl: HTMLButtonElement;
	private readonly searchCloseBtnEl: HTMLButtonElement;

	private readonly themeBtnEl: HTMLButtonElement;
	private readonly copyMarkdownBtnEl: HTMLButtonElement;
	private readonly companionNoteBtnEl: HTMLButtonElement;
	private readonly openDefaultBtnEl: HTMLButtonElement;

	private searchOpen = false;

	constructor(parentEl: HTMLElement, callbacks: ViewerToolbarCallbacks) {
		this.callbacks = callbacks;
		this.containerEl = parentEl.createDiv({ cls: "ne-office-toolbar" });

		// Left group: format badge, sanitization badge, outline, layout, speaker notes
		const leftGroup = this.containerEl.createDiv({ cls: "ne-office-toolbar-group" });

		this.formatBadgeEl = leftGroup.createSpan({ cls: "ne-office-badge", text: "FILE" });
		this.sanitizedBadgeEl = leftGroup.createSpan({
			cls: "ne-office-badge ne-office-badge--sanitized ne-office-hidden",
		});

		this.outlineBtnEl = this.createIconButton(leftGroup, "list", t("toolbar.outline"), () => {
			this.callbacks.onToggleOutline();
		});

		this.layoutGroupEl = leftGroup.createDiv({ cls: "ne-office-toolbar-group" });
		this.pageViewBtnEl = this.createIconButton(
			this.layoutGroupEl,
			"file-text",
			t("toolbar.pageView"),
			() => {
				this.callbacks.onChangeLayout("page");
			}
		);
		this.continuousViewBtnEl = this.createIconButton(
			this.layoutGroupEl,
			"align-justify",
			t("toolbar.continuousView"),
			() => {
				this.callbacks.onChangeLayout("continuous");
			}
		);

		this.speakerNotesBtnEl = this.createIconButton(
			leftGroup,
			"sticky-note",
			t("toolbar.speakerNotes"),
			() => {
				this.callbacks.onToggleSpeakerNotes();
			}
		);

		// Center group: zoom & search
		const centerGroup = this.containerEl.createDiv({ cls: "ne-office-toolbar-group" });

		this.zoomOutBtnEl = this.createIconButton(centerGroup, "zoom-out", t("toolbar.zoomOut"), () => {
			this.callbacks.onZoomOut();
		});
		this.zoomLabelEl = centerGroup.createSpan({ cls: "ne-office-zoom-label", text: "100%" });
		this.zoomInBtnEl = this.createIconButton(centerGroup, "zoom-in", t("toolbar.zoomIn"), () => {
			this.callbacks.onZoomIn();
		});
		this.zoomFitBtnEl = this.createIconButton(
			centerGroup,
			"maximize-2",
			t("toolbar.zoomFit"),
			() => {
				this.callbacks.onZoomFit();
			}
		);

		centerGroup.createSpan({ cls: "ne-office-divider" });

		this.searchToggleBtnEl = this.createIconButton(
			centerGroup,
			"search",
			t("toolbar.searchToggle"),
			() => {
				if (this.searchOpen) {
					this.closeSearch();
				} else {
					this.openSearch();
				}
			}
		);

		this.searchBarEl = centerGroup.createDiv({
			cls: "ne-office-search-bar ne-office-hidden",
		});
		this.searchInputEl = this.searchBarEl.createEl("input", {
			cls: "ne-office-search-input",
			attr: {
				type: "search",
				placeholder: t("toolbar.searchPlaceholder"),
				"aria-label": t("toolbar.searchToggle"),
			},
		});
		this.searchCountEl = this.searchBarEl.createSpan({
			cls: "ne-office-search-count",
			text: t("toolbar.searchNoMatches"),
		});
		this.searchPrevBtnEl = this.createIconButton(
			this.searchBarEl,
			"chevron-up",
			t("toolbar.searchPrevious"),
			() => {
				this.callbacks.onSearchPrev();
			}
		);
		this.searchNextBtnEl = this.createIconButton(
			this.searchBarEl,
			"chevron-down",
			t("toolbar.searchNext"),
			() => {
				this.callbacks.onSearchNext();
			}
		);
		this.searchCloseBtnEl = this.createIconButton(
			this.searchBarEl,
			"x",
			t("toolbar.searchClose"),
			() => {
				this.closeSearch();
			}
		);

		this.searchInputEl.addEventListener("input", () => {
			this.callbacks.onSearchQuery(this.searchInputEl.value);
		});
		this.searchInputEl.addEventListener("keydown", (evt: KeyboardEvent) => {
			if (evt.key === "Enter") {
				evt.preventDefault();
				if (evt.shiftKey) {
					this.callbacks.onSearchPrev();
				} else {
					this.callbacks.onSearchNext();
				}
			} else if (evt.key === "Escape") {
				evt.preventDefault();
				this.closeSearch();
			}
		});

		// Right group: theme toggle, Markdown export, companion note, open in default app
		const rightGroup = this.containerEl.createDiv({ cls: "ne-office-toolbar-group" });

		this.themeBtnEl = this.createIconButton(rightGroup, "moon", t("toolbar.smartDarkMode"), () => {
			this.callbacks.onToggleThemeMode();
		});
		this.copyMarkdownBtnEl = this.createIconButton(
			rightGroup,
			"clipboard-copy",
			t("toolbar.copyMarkdown"),
			() => {
				this.callbacks.onCopyMarkdown();
			}
		);
		this.companionNoteBtnEl = this.createIconButton(
			rightGroup,
			"file-plus-2",
			t("toolbar.createCompanionNote"),
			() => {
				this.callbacks.onCreateCompanionNote();
			}
		);
		this.openDefaultBtnEl = this.createIconButton(
			rightGroup,
			"external-link",
			t("toolbar.openInDefaultApp"),
			() => {
				this.callbacks.onOpenDefaultApp();
			}
		);
	}

	private createIconButton(
		parentEl: HTMLElement,
		iconId: string,
		label: string,
		onClick: () => void
	): HTMLButtonElement {
		const btn = parentEl.createEl("button", {
			cls: "ne-office-btn",
			attr: {
				type: "button",
				"aria-label": label,
			},
		});
		setIcon(btn, iconId);
		setTooltip(btn, label);
		btn.addEventListener("click", onClick);
		return btn;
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

		if (hasSanitizationActivity(state.sanitizationReport) && state.sanitizationReport) {
			this.sanitizedBadgeEl.removeClass("ne-office-hidden");
			const badgeLabel = state.sanitizationReport.macrosStripped
				? t("toolbar.macrosStrippedBadge")
				: t("toolbar.sanitizedBadge");
			this.sanitizedBadgeEl.setText(badgeLabel);
			const details = buildSanitizationDetails(state.sanitizationReport);
			setTooltip(this.sanitizedBadgeEl, t("toolbar.sanitizedTooltip", { details }));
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
		this.themeBtnEl.toggleClass("is-active", isSmartDark);
		const themeLabel = isSmartDark ? t("toolbar.originalColors") : t("toolbar.smartDarkMode");
		this.themeBtnEl.setAttribute("aria-label", themeLabel);
		setIcon(this.themeBtnEl, isSmartDark ? "sun" : "moon");
		setTooltip(this.themeBtnEl, themeLabel);

		this.copyMarkdownBtnEl.toggleClass("ne-office-hidden", !state.showMarkdownActions);
		this.companionNoteBtnEl.toggleClass("ne-office-hidden", !state.showMarkdownActions);

		if (state.matchCount > 0) {
			this.searchCountEl.setText(`${state.matchIndex + 1} / ${state.matchCount}`);
		} else {
			this.searchCountEl.setText(t("toolbar.searchNoMatches"));
		}

		const hasMatches = state.matchCount > 0;
		this.searchPrevBtnEl.disabled = !hasMatches;
		this.searchNextBtnEl.disabled = !hasMatches;
	}

	destroy(): void {
		this.containerEl.remove();
	}
}
