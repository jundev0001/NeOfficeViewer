import { FileView, Notice, Plugin, TFile, type Menu, type TAbstractFile, type WorkspaceLeaf } from "obsidian";
import {
	appendQuoteToCompanionNote,
	createOrOpenCompanionNote,
	exportDocumentToMarkdownClipboard,
	formatCitedQuoteCallout,
	type CompanionOpenMode,
} from "./companion/companion-note";
import {
	CorruptedDocumentError,
	formatEmbedSubpath,
	formatLocationLink,
	getFormatBadgeLabel,
	getFormatFamily,
	isOfficeExtension,
	parseEmbedSubpath,
	PasswordRequiredError,
	UnsupportedStructureError,
	type DocumentOutlineItem,
	type DocumentSearchMatch,
	type EmbedSubpathTarget,
	type FormatRendererAdapter,
	type FormatRenderSession,
	type OfficeExtension,
	type SanitizationReport,
	type SessionQuoteExcerpt,
	type ViewerThemeMode,
	type WordLayoutMode,
} from "./contracts/types";
import {
	createLivePreviewEmbedExtension,
	createOfficeEmbedPostProcessor,
	OfficeLinkHoverPreviewController,
} from "./embeds";
import { ExcelFormatAdapter } from "./formats/excel";
import { HwpFormatAdapter } from "./formats/hwp";
import { PptFormatAdapter } from "./formats/ppt";
import { TiffFormatAdapter } from "./formats/tiff";
import { WordFormatAdapter } from "./formats/word";
import { t } from "./i18n";
import { AdapterRegistry } from "./registry/adapter-registry";
import { VaultOfficeIndexer, VaultSearchModal } from "./search";
import {
	getEnabledExtensions,
	mergeSettings,
	NeOfficeSettingTab,
	type NeOfficeSettingsHost,
	type NeOfficeViewerSettings,
} from "./settings";
import { NeOfficeCacheStore } from "./storage/indexeddb-cache";
import { promptForDocumentPassword } from "./ui/password-modal";
import { ViewerShortcutsModal } from "./ui/shortcuts-modal";
import { ViewerToolbar } from "./ui/toolbar";
import {
	clearAllSharedDocumentCaches,
	invalidateSharedDocumentCachesByPath,
} from "./utils/document-cache";
import { clamp, copyTextToClipboard } from "./utils/dom";
import { getVaultCacheId, openFileWithDefaultApp } from "./utils/obsidian-bridge";

export const VIEW_TYPE_NE_OFFICE = "ne-office-viewer";
const ZOOM_STEP = 0.15;
const INITIAL_INDEX_DELAY_MS = 1500;

const formatByteSize = (bytes: number): string =>
	bytes < 1024 ? `${bytes} B` : bytes < 1048576 ? `${(bytes / 1024).toFixed(1)} KB` : `${(bytes / 1048576).toFixed(2)} MB`;

function isEditableEventTarget(target: EventTarget | null): boolean {
	if (!target || typeof target !== "object") return false;
	const el = target as {
		tagName?: unknown;
		isContentEditable?: unknown;
		getAttribute?: (name: string) => string | null;
	};
	if (el.isContentEditable === true) return true;
	const contentEditable = typeof el.getAttribute === "function" ? el.getAttribute("contenteditable") : null;
	if (contentEditable === "" || contentEditable === "true" || contentEditable === "plaintext-only") return true;
	const tag = typeof el.tagName === "string" ? el.tagName.toUpperCase() : "";
	return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT";
}

export class NeOfficeFileView extends FileView {
	private readonly plugin: NeOfficeViewerPlugin;
	private toolbar: ViewerToolbar | null = null;
	private outlineEl: HTMLElement | null = null;
	private outlineListEl: HTMLElement | null = null;
	private viewportEl: HTMLElement | null = null;
	private stageEl: HTMLElement | null = null;
	private session: FormatRenderSession | null = null;
	private currentAdapter: FormatRendererAdapter | null = null;
	private sanitizationReport: SanitizationReport | null = null;
	private outlineItems: DocumentOutlineItem[] = [];
	private searchMatches: DocumentSearchMatch[] = [];
	private activeMatchIndex = 0;
	private themeMode: ViewerThemeMode;
	private layoutMode: WordLayoutMode;
	private zoom = 1;
	private outlineVisible = false;
	private speakerNotesVisible = false;
	private pendingTarget: EmbedSubpathTarget | null = null;
	private pendingSubpath: string | null = null;
	private renderToken = 0;
	private loadedFilePath: string | null = null;
	private themeOverriddenForFile = false;

	constructor(leaf: WorkspaceLeaf, plugin: NeOfficeViewerPlugin) {
		super(leaf);
		this.plugin = plugin;
		this.themeMode = plugin.settings.defaultThemeMode;
		this.layoutMode = plugin.settings.defaultWordLayout;
	}

	override getViewType(): string {
		return VIEW_TYPE_NE_OFFICE;
	}

	override getDisplayText(): string {
		return this.file ? this.file.basename : t("view.emptyTitle");
	}

	override getIcon(): string {
		return "file-text";
	}

	override canAcceptExtension(extension: string): boolean {
		const ext = extension.trim().toLowerCase();
		return isOfficeExtension(ext) && getEnabledExtensions(this.plugin.settings).includes(ext);
	}

	override async onOpen(): Promise<void> {
		this.contentEl.empty();
		this.contentEl.addClass("ne-office-view");
		this.toolbar = new ViewerToolbar(this.contentEl, {
			onToggleOutline: () => this.toggleOutline(),
			onChangeLayout: (mode) => this.setLayoutMode(mode),
			onToggleSpeakerNotes: () => this.toggleSpeakerNotes(),
			onZoomIn: () => this.applyZoom(this.zoom + ZOOM_STEP, true),
			onZoomOut: () => this.applyZoom(this.zoom - ZOOM_STEP, true),
			onZoomFit: () => this.applyZoom(1, true),
			onSearchQuery: (query) => this.runSearch(query),
			onSearchNext: () => this.stepSearch(1),
			onSearchPrev: () => this.stepSearch(-1),
			onSearchClose: () => this.clearSearch(),
			onToggleThemeMode: () => this.toggleThemeMode(),
			onCopyLocationLink: (asEmbed) => void this.copyCurrentLocationLink(asEmbed),
			onCopyCitedQuote: () => void this.copyCurrentCitedQuote(),
			onAppendQuoteToCompanion: () => {
				void this.appendCurrentQuoteToCompanion();
			},
			onCopyMarkdown: () => void this.copyMarkdownToClipboard(),
			onCreateCompanionNote: (openSplit?: boolean) => {
				if (this.file) {
					void this.plugin.createCompanionNoteForFile(this.file, this.session, openSplit ? "split" : "tab");
				}
			},
			onPrint: () => {
				this.printDocument();
			},
			onOpenDefaultApp: () => void this.openCurrentFileInDefaultApp(),
		});

		const bodyEl = this.contentEl.createDiv({ cls: "ne-office-body" });
		this.outlineEl = bodyEl.createDiv({ cls: "ne-office-outline ne-office-hidden" });
		this.outlineEl.createDiv({ cls: "ne-office-outline-title", text: t("toolbar.outline") });
		this.outlineListEl = this.outlineEl.createEl("ul", { cls: "ne-office-outline-list" });
		this.viewportEl = bodyEl.createDiv({ cls: "ne-office-viewport" });
		this.stageEl = this.viewportEl.createDiv({ cls: "ne-office-stage" });
		this.applyViewportClasses();

		this.registerDomEvent(this.contentEl, "keydown", (evt: KeyboardEvent) => {
			if ((evt.ctrlKey || evt.metaKey) && evt.key.toLowerCase() === "f") {
				evt.preventDefault();
				this.toolbar?.openSearch();
				return;
			}
			if (evt.key === "?" && !evt.ctrlKey && !evt.metaKey && !evt.altKey && !isEditableEventTarget(evt.target)) {
				evt.preventDefault();
				new ViewerShortcutsModal(this.app).open();
			}
		});
		this.syncToolbar();
		await Promise.resolve();
	}

	override async onLoadFile(file: TFile): Promise<void> {
		const token = ++this.renderToken;
		const persistPromise = this.persistCurrentDocumentState();
		this.resetDocumentState(false);
		this.themeMode = this.plugin.settings.defaultThemeMode;
		this.zoom = 1;
		this.themeOverriddenForFile = false;
		if (!this.stageEl) await this.onOpen();
		await persistPromise;
		if (token !== this.renderToken) return;

		this.applyViewportClasses();
		this.renderStatusState(t("view.loading"));
		this.syncToolbar();

		const ext = file.extension.toLowerCase();
		if (!isOfficeExtension(ext)) {
			this.renderStatusState(t("view.errorUnsupportedTitle"), t("view.errorUnsupportedDesc"), true);
			return;
		}

		const family = getFormatFamily(ext) ?? undefined;
		if (!this.pendingSubpath) {
			this.pendingTarget = null;
		}
		if (this.plugin.settings.rememberDocumentState && this.plugin.cache) {
			const savedState = await this.plugin.cache.getDocState(file.path).catch(() => null);
			if (token !== this.renderToken) return;
			if (savedState) {
				if (savedState.themeMode === "original" || savedState.themeMode === "smart-dark") {
					this.themeMode = savedState.themeMode;
					this.themeOverriddenForFile = true;
				}
				if (
					typeof savedState.zoom === "number" &&
					Number.isFinite(savedState.zoom) &&
					savedState.zoom >= 0.25 &&
					savedState.zoom <= 4
				) {
					this.zoom = clamp(Number(savedState.zoom.toFixed(2)), 0.25, 4.0);
				}
				if (!this.pendingSubpath && savedState.subpath) {
					const restored = parseEmbedSubpath(savedState.subpath, family);
					if (restored.kind !== "none") {
						this.pendingTarget = restored;
					}
				}
			}
		}

		if (this.pendingSubpath) {
			const reparsed = parseEmbedSubpath(this.pendingSubpath, family);
			if (reparsed.kind !== "none") this.pendingTarget = reparsed;
		}
		this.applyViewportClasses();
		this.syncToolbar();

		const adapter = this.plugin.registry.getAdapterForExtension(ext);
		this.currentAdapter = adapter;
		if (!adapter) {
			this.renderStatusState(
				t("view.placeholderTitle"),
				t("view.placeholderDesc", { ext: ext.toUpperCase(), size: formatByteSize(file.stat.size) }),
				true
			);
			this.syncToolbar();
			return;
		}

		try {
			const data = await this.app.vault.readBinary(file);
			if (token !== this.renderToken) return;
			await this.renderWithAdapter(adapter, file, ext, data, token);
		} catch (error) {
			if (token === this.renderToken) this.renderError(error);
		}
	}

	override async onUnloadFile(_file: TFile): Promise<void> {
		this.renderToken += 1;
		const persistPromise = this.persistCurrentDocumentState();
		this.resetDocumentState(true);
		await persistPromise;
	}

	override async onClose(): Promise<void> {
		this.renderToken += 1;
		const persistPromise = this.persistCurrentDocumentState();
		this.resetDocumentState(true);
		this.toolbar?.destroy();
		this.toolbar = this.outlineEl = this.outlineListEl = this.viewportEl = this.stageEl = null;
		await persistPromise;
	}

	override setEphemeralState(state: unknown): void {
		super.setEphemeralState(state);
		const subpath = state && typeof state === "object" ? (state as { subpath?: unknown }).subpath : undefined;
		if (typeof subpath !== "string" || !subpath.trim()) return;
		const trimmed = subpath.trim();
		const target = parseEmbedSubpath(trimmed, this.file ? getFormatFamily(this.file.extension) ?? undefined : undefined);
		if (target.kind === "none") return;
		if (this.session) {
			this.pendingSubpath = this.pendingTarget = null;
			void this.session.navigateTo(target);
		} else {
			this.pendingSubpath = trimmed;
			this.pendingTarget = target;
		}
	}

	getActiveSession(): FormatRenderSession | null {
		return this.session;
	}

	getActiveFile(): TFile | null {
		return this.file;
	}

	toggleThemeMode(): void {
		this.themeMode = this.themeMode === "original" ? "smart-dark" : "original";
		this.themeOverriddenForFile = true;
		this.applyViewportClasses();
		this.session?.setThemeMode?.(this.themeMode);
		this.syncToolbar();
		void this.persistCurrentDocumentState();
	}

	setZoom(nextZoom: number): void {
		this.applyZoom(nextZoom, true);
	}

	async copyCurrentLocationLink(asEmbed = false): Promise<string | null> {
		if (!this.file) return null;
		const location = this.session?.getCurrentLocation?.() ?? null;
		const target: EmbedSubpathTarget = location?.target ?? { kind: "none" };
		const baseLink = formatLocationLink(this.file.path, target);
		const link = asEmbed ? `!${baseLink}` : baseLink;
		const copied = await copyTextToClipboard(link);
		if (!copied) return null;
		new Notice(t("toast.locationLinkCopied", { link }));
		return link;
	}

	async copyCurrentCitedQuote(): Promise<string | null> {
		if (!this.file) {
			new Notice(t("toast.quoteUnavailable"));
			return null;
		}
		const excerpt = this.resolveCurrentQuoteExcerpt();
		if (!excerpt) {
			new Notice(t("toast.quoteUnavailable"));
			return null;
		}
		const callout = formatCitedQuoteCallout({
			filePath: this.file.path,
			fileName: this.file.name,
			target: excerpt.target,
			label: excerpt.label,
			text: excerpt.text,
		});
		if (!callout) {
			new Notice(t("toast.quoteUnavailable"));
			return null;
		}
		const copied = await copyTextToClipboard(callout);
		if (!copied) {
			new Notice(t("toast.quoteUnavailable"));
			return null;
		}
		new Notice(t("toast.quoteCopied"));
		return callout;
	}

	async appendCurrentQuoteToCompanion(openMode: CompanionOpenMode = "none"): Promise<boolean> {
		if (!this.file || !this.session) {
			new Notice(t("toast.quoteUnavailable"));
			return false;
		}
		const quote = this.resolveCurrentQuoteExcerpt();
		if (!quote) {
			new Notice(t("toast.quoteUnavailable"));
			return false;
		}
		const res = await appendQuoteToCompanionNote(
			this.plugin,
			this.file,
			{
				filePath: this.file.path,
				fileName: this.file.name,
				target: quote.target,
				label: quote.label,
				text: quote.text,
			},
			{ activeSession: this.session, openMode }
		);
		return Boolean(res);
	}

	printDocument(): boolean {
		const win = this.contentEl.ownerDocument.defaultView ?? window;
		if (typeof (win as Partial<Window>).print !== "function") {
			new Notice(t("toast.printUnavailable"));
			return false;
		}
		const cleanup = this.session?.prepareForPrint?.();
		let cleanedUp = false;
		const runCleanup = (): void => {
			if (cleanedUp) return;
			cleanedUp = true;
			try {
				cleanup?.();
			} catch {
				// Ignore cleanup errors after printing.
			}
		};
		try {
			win.print();
		} finally {
			runCleanup();
		}
		return true;
	}

	private resolveCurrentQuoteExcerpt(): SessionQuoteExcerpt | null {
		let excerpt = this.session?.getQuoteExcerpt?.() ?? null;
		if (!excerpt || !excerpt.text.trim()) {
			const selectedText = this.getSelectedStageText();
			if (selectedText) {
				const location = this.session?.getCurrentLocation?.() ?? null;
				excerpt = {
					text: selectedText,
					target: location?.target ?? { kind: "none" },
					label: location?.label ?? "",
				};
			}
		}
		return excerpt && excerpt.text.trim() ? excerpt : null;
	}

	private persistCurrentDocumentState(): Promise<void> {
		if (!this.plugin.settings.rememberDocumentState || !this.loadedFilePath || !this.session) {
			return Promise.resolve();
		}
		const path = this.loadedFilePath;
		const loc = this.session.getCurrentLocation?.();
		const subpath = loc ? formatEmbedSubpath(loc.target) : "";
		const sessionZoom = this.session.getZoom?.();
		const zoom =
			typeof sessionZoom === "number" && Number.isFinite(sessionZoom)
				? clamp(Number(sessionZoom.toFixed(2)), 0.25, 4.0)
				: this.zoom;
		this.zoom = zoom;
		const themeMode = this.themeOverriddenForFile ? this.themeMode : undefined;
		return (
			this.plugin.cache?.setDocState({
				path,
				...(subpath ? { subpath } : {}),
				zoom,
				...(themeMode ? { themeMode } : {}),
			}) ?? Promise.resolve()
		).catch(() => undefined);
	}

	private getSelectedStageText(): string {
		if (!this.stageEl) return "";
		const selection = this.stageEl.ownerDocument.defaultView?.getSelection?.();
		if (!selection || selection.isCollapsed || selection.rangeCount === 0) return "";
		const anchor = selection.anchorNode;
		const focus = selection.focusNode;
		if (!anchor || !focus) return "";
		if (!this.stageEl.contains(anchor) || !this.stageEl.contains(focus)) return "";
		return selection.toString().trim();
	}

	private setLayoutMode(mode: WordLayoutMode): void {
		this.layoutMode = mode;
		this.applyViewportClasses();
		this.session?.setLayoutMode?.(mode);
		this.syncToolbar();
	}

	private toggleOutline(): void {
		this.outlineVisible = !this.outlineVisible;
		this.outlineEl?.toggleClass("ne-office-hidden", !this.outlineVisible || this.outlineItems.length === 0);
		this.syncToolbar();
	}

	private toggleSpeakerNotes(): void {
		this.speakerNotesVisible = !this.speakerNotesVisible;
		this.session?.toggleSpeakerNotes?.(this.speakerNotesVisible);
		this.syncToolbar();
	}

	private applyZoom(nextZoom: number, persist = true): void {
		this.zoom = clamp(Number(nextZoom.toFixed(2)), 0.25, 4.0);
		this.viewportEl?.setCssProps({ "--ne-office-zoom": String(this.zoom) });
		this.session?.setZoom?.(this.zoom);
		this.syncToolbar();
		if (persist) void this.persistCurrentDocumentState();
	}

	private applyViewportClasses(): void {
		if (!this.viewportEl) return;
		this.viewportEl.toggleClass("ne-office-smart-dark", this.themeMode === "smart-dark");
		this.viewportEl.toggleClass("ne-office-layout-page", this.layoutMode === "page");
		this.viewportEl.toggleClass("ne-office-layout-continuous", this.layoutMode === "continuous");
		this.viewportEl.setCssProps({ "--ne-office-zoom": String(this.zoom) });
	}

	private async renderWithAdapter(
		adapter: FormatRendererAdapter,
		file: TFile,
		extension: OfficeExtension,
		data: ArrayBuffer,
		token: number,
		initialPassword?: string
	): Promise<void> {
		if (!this.stageEl) return;
		this.viewportEl?.classList.toggle("ne-office-viewport--ppt", adapter.family === "ppt");
		this.stageEl.classList.toggle("ne-office-stage--ppt", adapter.family === "ppt");
		this.stageEl.classList.toggle("ne-office-stage--hwp", adapter.family === "hwp");
		this.stageEl.classList.toggle("ne-office-stage--tiff", adapter.family === "tiff");
		let password = initialPassword;
		let isRetry = false;

		while (true) {
			this.stageEl.empty();
			let cancelledInAdapter = false;
			try {
				const session = await adapter.render({
					containerEl: this.stageEl,
					filePath: file.path,
					fileName: file.name,
					extension,
					data,
					fileMtime: file.stat?.mtime,
					fileSize: file.stat?.size,
					persistentCache: this.plugin.cache,
					password,
					themeMode: this.themeMode,
					wordLayout: this.layoutMode,
					enableMathClickCopy: this.plugin.settings.enableMathClickCopy,
					initialPptRailVisible: this.plugin.settings.pptShowThumbnails,
					initialPptEquationsBarVisible: this.plugin.settings.pptShowEquationsBar,
					onPptRailToggle: (visible) => {
						this.plugin.settings.pptShowThumbnails = visible;
						void this.plugin.saveSettings();
					},
					onPptEquationsBarToggle: (visible) => {
						this.plugin.settings.pptShowEquationsBar = visible;
						void this.plugin.saveSettings();
					},
					initialTarget: this.pendingTarget ?? undefined,
					requestPassword: async (reason) => {
						const entered = await promptForDocumentPassword(this.app, {
							fileName: file.name,
							isRetry: isRetry || reason === "incorrect",
						});
						if (entered === null) cancelledInAdapter = true;
						return entered;
					},
					onOutlineChange: (items) => {
						if (token === this.renderToken) this.updateOutline(items);
					},
					onSanitizationReport: (report) => {
						if (token === this.renderToken) {
							this.sanitizationReport = report;
							this.syncToolbar();
						}
					},
				});

				if (token !== this.renderToken) {
					session.destroy();
					return;
				}
				this.session = session;
				this.loadedFilePath = file.path;
				if (session.sanitizationReport) this.sanitizationReport = session.sanitizationReport;
				this.updateOutline(session.getOutline());
				if (this.pendingTarget) {
					const target = this.pendingTarget;
					this.pendingTarget = this.pendingSubpath = null;
					await session.navigateTo(target);
				}
				if (token !== this.renderToken) return;
				if (this.zoom !== 1) {
					this.applyZoom(this.zoom, false);
				}
				this.syncToolbar();
				return;
			} catch (error) {
				if (token !== this.renderToken) return;
				if (!(error instanceof PasswordRequiredError)) throw error;
				if (error.reason === "unsupported-encryption") {
					this.renderStatusState(t("view.errorUnsupportedTitle"), error.message || t("view.errorUnsupportedDesc"), true);
					return;
				}
				if (cancelledInAdapter) {
					this.renderPasswordCancelledState(adapter, file, extension, data, token);
					return;
				}
				const entered = await promptForDocumentPassword(this.app, {
					fileName: file.name,
					isRetry: isRetry || error.reason === "incorrect",
				});
				if (token !== this.renderToken) return;
				if (entered === null) {
					this.renderPasswordCancelledState(adapter, file, extension, data, token);
					return;
				}
				password = entered;
				isRetry = true;
			}
		}
	}

	private renderPasswordCancelledState(
		adapter: FormatRendererAdapter,
		file: TFile,
		extension: OfficeExtension,
		data: ArrayBuffer,
		token: number
	): void {
		const actions = this.buildStateCard(t("view.passwordCancelledTitle"), t("view.passwordCancelledDesc"));
		if (!actions) return;
		const retryBtn = actions.createEl("button", { cls: "mod-cta", text: t("view.retryUnlock"), attr: { type: "button" } });
		retryBtn.addEventListener("click", () => {
			if (token !== this.renderToken) return;
			void this.renderWithAdapter(adapter, file, extension, data, token).catch((error: unknown) => {
				if (token === this.renderToken) this.renderError(error);
			});
		});
		const openBtn = actions.createEl("button", { text: t("toolbar.openInDefaultApp"), attr: { type: "button" } });
		openBtn.addEventListener("click", () => void this.openCurrentFileInDefaultApp());
	}

	private renderStatusState(title: string, desc?: string, showOpenDefault = false): void {
		const actions = this.buildStateCard(title, desc, showOpenDefault && Boolean(this.file));
		if (!actions) return;
		const openBtn = actions.createEl("button", {
			cls: "mod-cta",
			text: t("toolbar.openInDefaultApp"),
			attr: { type: "button" },
		});
		openBtn.addEventListener("click", () => void this.openCurrentFileInDefaultApp());
	}

	private buildStateCard(title: string, desc?: string, withActions = true): HTMLElement | null {
		if (!this.stageEl) return null;
		this.stageEl.empty();
		const card = this.stageEl.createDiv({ cls: "ne-office-state" });
		card.createEl("h3", { cls: "ne-office-state-title", text: title });
		if (desc) card.createEl("p", { cls: "ne-office-state-desc", text: desc });
		return withActions ? card.createDiv({ cls: "ne-office-state-actions" }) : null;
	}

	private renderError(error: unknown): void {
		if (error instanceof CorruptedDocumentError) {
			this.renderStatusState(t("view.errorCorruptedTitle"), error.message || t("view.errorCorruptedDesc"), true);
		} else if (error instanceof UnsupportedStructureError) {
			this.renderStatusState(t("view.errorUnsupportedTitle"), error.message || t("view.errorUnsupportedDesc"), true);
		} else {
			this.renderStatusState(t("view.errorGenericTitle"), error instanceof Error ? error.message : String(error), true);
		}
	}

	private updateOutline(items: DocumentOutlineItem[]): void {
		this.outlineItems = items;
		if (!this.outlineEl || !this.outlineListEl) return;
		this.outlineListEl.empty();
		if (items.length === 0) {
			this.outlineEl.addClass("ne-office-hidden");
			this.syncToolbar();
			return;
		}
		const family = this.file ? getFormatFamily(this.file.extension) ?? undefined : undefined;
		for (const item of items) {
			const btn = this.outlineListEl.createEl("li").createEl("button", {
				cls: "ne-office-outline-item",
				text: item.title,
				attr: { type: "button" },
			});
			btn.setCssProps({ "--ne-outline-depth": String(Math.max(0, item.level - 1)) });
			btn.addEventListener("click", () => void this.session?.navigateTo(item.target ?? parseEmbedSubpath(item.subpath, family)));
		}
		this.outlineEl.toggleClass("ne-office-hidden", !this.outlineVisible);
		this.syncToolbar();
	}

	private runSearch(query: string): void {
		if (!this.session) {
			this.searchMatches = [];
			this.activeMatchIndex = 0;
			this.syncToolbar();
			return;
		}
		const trimmed = query.trim();
		if (!trimmed) {
			this.clearSearch();
			return;
		}
		this.searchMatches = this.session.search(trimmed);
		this.activeMatchIndex = 0;
		if (this.searchMatches.length > 0) this.session.highlightMatch(0);
		this.syncToolbar();
	}

	private stepSearch(direction: 1 | -1): void {
		const total = this.searchMatches.length;
		if (!this.session || total === 0) return;
		this.activeMatchIndex = (this.activeMatchIndex + direction + total) % total;
		this.session.highlightMatch(this.activeMatchIndex);
		this.syncToolbar();
	}

	private clearSearch(): void {
		this.session?.clearSearch();
		this.searchMatches = [];
		this.activeMatchIndex = 0;
		this.syncToolbar();
	}

	private async copyMarkdownToClipboard(): Promise<void> {
		if (!this.file) {
			new Notice(t("toast.markdownUnavailable"));
			return;
		}
		await exportDocumentToMarkdownClipboard(this.plugin, this.file, this.session);
	}

	private async openCurrentFileInDefaultApp(): Promise<void> {
		if (this.file && !(await openFileWithDefaultApp(this.app, this.file.path))) {
			new Notice(t("toast.openDefaultAppFailed"));
		}
	}

	private syncToolbar(): void {
		if (!this.toolbar) return;
		const caps = this.currentAdapter?.capabilities;
		const family = this.file ? getFormatFamily(this.file.extension) : null;
		this.toolbar.updateState({
			formatBadge: this.file ? getFormatBadgeLabel(this.file.extension) : "FILE",
			themeMode: this.themeMode,
			layoutMode: this.layoutMode,
			zoom: this.zoom,
			showLayoutToggle: Boolean(caps?.supportsLayoutToggle ?? family === "word"),
			showOutlineToggle: this.outlineItems.length > 0,
			outlineVisible: this.outlineVisible,
			showSpeakerNotesToggle: Boolean(caps?.supportsSpeakerNotes),
			speakerNotesVisible: this.speakerNotesVisible,
			showMarkdownActions: Boolean(this.session && (caps?.supportsMarkdownExport ?? true)),
			sanitizationReport: this.sanitizationReport,
			matchIndex: this.activeMatchIndex,
			matchCount: this.searchMatches.length,
		});
	}

	private resetDocumentState(clearPending: boolean): void {
		this.destroySession();
		this.loadedFilePath = null;
		if (clearPending) {
			this.currentAdapter = this.pendingTarget = this.pendingSubpath = null;
		}
		this.sanitizationReport = null;
		this.outlineItems = [];
		this.searchMatches = [];
		this.activeMatchIndex = 0;
	}

	private destroySession(): void {
		if (!this.session) return;
		try {
			this.session.destroy();
		} finally {
			this.session = null;
		}
	}
}

function isVaultTFile(candidate: TAbstractFile | null | undefined): candidate is TFile {
	if (!candidate) return false;
	if (typeof TFile === "function" && candidate instanceof TFile) return true;
	const maybe = candidate as { extension?: unknown; basename?: unknown };
	return typeof maybe.extension === "string" && typeof maybe.basename === "string";
}

export default class NeOfficeViewerPlugin extends Plugin implements NeOfficeSettingsHost {
	settings: NeOfficeViewerSettings = mergeSettings(undefined);
	readonly registry = new AdapterRegistry();
	readonly registeredExtensions = new Set<OfficeExtension>();
	readonly skippedExtensions = new Set<OfficeExtension>();
	cache!: NeOfficeCacheStore;
	indexer!: VaultOfficeIndexer;
	private hoverPreview: OfficeLinkHoverPreviewController | null = null;
	private initialIndexTimer: number | null = null;
	private initialIndexIdleHandle: number | null = null;
	private unloaded = false;

	override async onload(): Promise<void> {
		this.unloaded = false;
		await this.loadSettings();
		this.cache = new NeOfficeCacheStore({ vaultId: getVaultCacheId(this.app) });
		this.registerBuiltInAdapters();
		this.indexer = new VaultOfficeIndexer(this);

		this.registerView(VIEW_TYPE_NE_OFFICE, (leaf) => new NeOfficeFileView(leaf, this));
		this.registerEnabledExtensions();
		this.registerMarkdownPostProcessor(createOfficeEmbedPostProcessor(this));
		this.registerEditorExtension(createLivePreviewEmbedExtension(this));
		this.hoverPreview?.destroy();
		this.hoverPreview = new OfficeLinkHoverPreviewController(this);
		this.addSettingTab(new NeOfficeSettingTab(this.app, this));
		this.addRibbonIcon("file-search", t("command.searchVault"), () => this.openVaultSearchModal());

		this.addCommand({ id: "search-office-documents", name: t("command.searchVault"), callback: () => this.openVaultSearchModal() });
		this.addFileCommand("create-companion-note", t("command.createCompanionNote"), (f, s) => this.createCompanionNoteForFile(f, s));
		this.addFileCommand("open-companion-note-split", t("command.openCompanionSplit"), (f, s) =>
			this.createCompanionNoteForFile(f, s, "split")
		);
		this.addFileCommand("export-to-markdown", t("command.exportToMarkdown"), (f, s) => this.exportFileToMarkdown(f, s));
		this.addCommand({
			id: "toggle-smart-dark-mode",
			name: t("command.toggleSmartDark"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView) return false;
				if (!checking) activeView.toggleThemeMode();
				return true;
			},
		});
		this.addCommand({
			id: "copy-location-link",
			name: t("command.copyLocationLink"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView?.getActiveFile()) return false;
				if (!checking) void activeView.copyCurrentLocationLink(false);
				return true;
			},
		});
		this.addCommand({
			id: "copy-embed-link",
			name: t("command.copyEmbedLink"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView?.getActiveFile()) return false;
				if (!checking) void activeView.copyCurrentLocationLink(true);
				return true;
			},
		});
		this.addCommand({
			id: "copy-cited-quote",
			name: t("command.copyCitedQuote"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView?.getActiveFile()) return false;
				if (!checking) void activeView.copyCurrentCitedQuote();
				return true;
			},
		});
		this.addCommand({
			id: "append-quote-to-companion",
			name: t("command.appendQuoteToCompanion"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView?.getActiveFile()) return false;
				if (!checking) void activeView.appendCurrentQuoteToCompanion("none");
				return true;
			},
		});
		this.addCommand({
			id: "print-office-document",
			name: t("command.printDocument"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView?.getActiveFile()) return false;
				if (!checking) activeView.printDocument();
				return true;
			},
		});
		this.addCommand({
			id: "clear-offline-cache",
			name: t("command.clearCache"),
			callback: () => void this.clearCache().then(() => new Notice(t("toast.cacheCleared"))),
		});
		this.addCommand({
			id: "show-viewer-shortcuts",
			name: t("command.showShortcuts"),
			callback: () => new ViewerShortcutsModal(this.app).open(),
		});

		this.registerEvent(
			this.app.workspace.on("file-menu", (menu: Menu, abstractFile: TAbstractFile) => {
				if (!this.isSupportedOfficeFile(abstractFile)) return;
				menu.addItem((item) =>
					item.setTitle(t("menu.createCompanionNote")).setIcon("file-plus-2").onClick(() => void this.createCompanionNoteForFile(abstractFile))
				);
				menu.addItem((item) =>
					item.setTitle(t("menu.exportToMarkdown")).setIcon("clipboard-copy").onClick(() => void this.exportFileToMarkdown(abstractFile))
				);
			})
		);

		this.registerEvent(
			this.app.vault.on("delete", (f) => {
				if (isVaultTFile(f)) {
					invalidateSharedDocumentCachesByPath(f.path);
					void this.indexer.handleFileDeleted(f.path);
				}
			})
		);
		this.registerEvent(
			this.app.vault.on("rename", (f, oldPath) => {
				if (isVaultTFile(f)) {
					invalidateSharedDocumentCachesByPath(oldPath);
					invalidateSharedDocumentCachesByPath(f.path);
					void this.indexer.handleFileRenamed(oldPath, f);
				}
			})
		);
		this.registerEvent(
			this.app.vault.on("modify", (f) => {
				if (isVaultTFile(f)) {
					invalidateSharedDocumentCachesByPath(f.path);
					this.indexer.handleFileChanged(f);
				}
			})
		);
		this.registerEvent(this.app.vault.on("create", (f) => { if (isVaultTFile(f)) this.indexer.handleFileChanged(f); }));

		if (this.settings.enableBackgroundSearchIndex && typeof this.app.workspace?.onLayoutReady === "function") {
			this.app.workspace.onLayoutReady(() => {
				this.scheduleInitialVaultIndex();
			});
		}
	}

	override onunload(): void {
		this.unloaded = true;
		this.hoverPreview?.destroy();
		this.hoverPreview = null;
		this.cancelInitialVaultIndex();
		clearAllSharedDocumentCaches();
		this.indexer?.dispose();
		this.cache?.close();
		this.registry.clear();
		this.registeredExtensions.clear();
		this.skippedExtensions.clear();
	}

	private scheduleInitialVaultIndex(): void {
		if (this.unloaded || !this.settings.enableBackgroundSearchIndex) return;
		this.cancelInitialVaultIndex();
		this.initialIndexTimer = window.setTimeout(() => {
			this.initialIndexTimer = null;
			if (this.unloaded || !this.settings.enableBackgroundSearchIndex) return;
			if (typeof window.requestIdleCallback === "function") {
				this.initialIndexIdleHandle = window.requestIdleCallback(
					() => {
						this.initialIndexIdleHandle = null;
						if (!this.unloaded && this.settings.enableBackgroundSearchIndex) {
							void this.indexer.syncVaultIndex();
						}
					},
					{ timeout: INITIAL_INDEX_DELAY_MS }
				);
			} else {
				void this.indexer.syncVaultIndex();
			}
		}, INITIAL_INDEX_DELAY_MS);
	}

	private cancelInitialVaultIndex(): void {
		if (this.initialIndexTimer !== null) {
			window.clearTimeout(this.initialIndexTimer);
			this.initialIndexTimer = null;
		}
		if (this.initialIndexIdleHandle !== null) {
			if (typeof window.cancelIdleCallback === "function") {
				window.cancelIdleCallback(this.initialIndexIdleHandle);
			}
			this.initialIndexIdleHandle = null;
		}
	}

	openVaultSearchModal(): VaultSearchModal {
		const modal = new VaultSearchModal(this.app, this.cache, this.indexer);
		modal.open();
		return modal;
	}

	private addFileCommand(
		id: string,
		name: string,
		run: (file: TFile, session: FormatRenderSession | null) => Promise<void>
	): void {
		this.addCommand({
			id,
			name,
			checkCallback: (checking) => {
				const resolved = this.resolveActiveSupportedFile();
				if (!resolved) return false;
				if (!checking) void run(resolved.file, resolved.session);
				return true;
			},
		});
	}

	private isSupportedOfficeFile(abstractFile: TAbstractFile | null | undefined): abstractFile is TFile {
		if (!isVaultTFile(abstractFile)) return false;
		const ext = abstractFile.extension.toLowerCase();
		return isOfficeExtension(ext) && getEnabledExtensions(this.settings).includes(ext) && this.registry.hasAdapterForExtension(ext);
	}

	private resolveActiveSupportedFile(): { file: TFile; session: FormatRenderSession | null } | null {
		const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
		const viewFile = activeView?.getActiveFile();
		if (activeView && viewFile && this.isSupportedOfficeFile(viewFile)) {
			return { file: viewFile, session: activeView.getActiveSession() };
		}
		const activeFile = this.app.workspace.getActiveFile();
		return activeFile && this.isSupportedOfficeFile(activeFile) ? { file: activeFile, session: null } : null;
	}

	async createCompanionNoteForFile(
		file: TFile,
		activeSession?: FormatRenderSession | null,
		openMode: CompanionOpenMode = "tab"
	): Promise<void> {
		await createOrOpenCompanionNote(this, file, { activeSession, openMode });
	}

	async exportFileToMarkdown(file: TFile, activeSession?: FormatRenderSession | null): Promise<void> {
		await exportDocumentToMarkdownClipboard(this, file, activeSession);
	}

	registerBuiltInAdapters(): void {
		for (const adapter of [
			new WordFormatAdapter(),
			new PptFormatAdapter(),
			new ExcelFormatAdapter(),
			new HwpFormatAdapter(),
			new TiffFormatAdapter(),
		]) {
			this.registerFormatAdapter(adapter);
		}
	}

	registerEnabledExtensions(): OfficeExtension[] {
		this.registeredExtensions.clear();
		this.skippedExtensions.clear();
		for (const ext of getEnabledExtensions(this.settings)) {
			try {
				this.registerExtensions([ext], VIEW_TYPE_NE_OFFICE);
				this.registeredExtensions.add(ext);
			} catch {
				this.skippedExtensions.add(ext);
			}
		}
		return Array.from(this.registeredExtensions);
	}

	registerFormatAdapter(adapter: FormatRendererAdapter): void {
		this.registry.registerFormatAdapter(adapter);
	}

	unregisterFormatAdapter(adapterId: string): void {
		this.registry.unregisterFormatAdapter(adapterId);
	}

	async loadSettings(): Promise<void> {
		this.settings = mergeSettings((await this.loadData()) as Partial<NeOfficeViewerSettings> | null);
	}

	async saveSettings(): Promise<void> {
		await this.saveData(this.settings);
	}

	async clearCache(): Promise<void> {
		clearAllSharedDocumentCaches();
		this.indexer?.clearSkippedCache();
		await this.cache?.clearAll();
	}
}
