import {
	FileView,
	Notice,
	Plugin,
	TFile,
	type Menu,
	type TAbstractFile,
	type WorkspaceLeaf,
} from "obsidian";
import {
	createOrOpenCompanionNote,
	exportDocumentToMarkdownClipboard,
} from "./companion/companion-note";
import {
	CorruptedDocumentError,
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
	type ViewerThemeMode,
	type WordLayoutMode,
} from "./contracts/types";
import {
	createLivePreviewEmbedExtension,
	createOfficeEmbedPostProcessor,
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
import { ViewerToolbar } from "./ui/toolbar";
import { getVaultCacheId, openFileWithDefaultApp } from "./utils/obsidian-bridge";

export const VIEW_TYPE_NE_OFFICE = "ne-office-viewer";

const MIN_ZOOM = 0.5;
const MAX_ZOOM = 3.0;
const ZOOM_STEP = 0.15;

interface EphemeralSubpathState {
	subpath?: unknown;
}

function formatByteSize(bytes: number): string {
	if (bytes < 1024) {
		return `${bytes} B`;
	}
	if (bytes < 1024 * 1024) {
		return `${(bytes / 1024).toFixed(1)} KB`;
	}
	return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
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
		const normalized = extension.trim().toLowerCase();
		if (!isOfficeExtension(normalized)) {
			return false;
		}
		return getEnabledExtensions(this.plugin.settings).includes(normalized);
	}

	override async onOpen(): Promise<void> {
		this.contentEl.empty();
		this.contentEl.addClass("ne-office-view");

		this.toolbar = new ViewerToolbar(this.contentEl, {
			onToggleOutline: () => this.toggleOutline(),
			onChangeLayout: (mode) => this.setLayoutMode(mode),
			onToggleSpeakerNotes: () => this.toggleSpeakerNotes(),
			onZoomIn: () => this.adjustZoom(ZOOM_STEP),
			onZoomOut: () => this.adjustZoom(-ZOOM_STEP),
			onZoomFit: () => this.setZoom(1),
			onSearchQuery: (query) => this.runSearch(query),
			onSearchNext: () => this.stepSearch(1),
			onSearchPrev: () => this.stepSearch(-1),
			onSearchClose: () => this.clearSearch(),
			onToggleThemeMode: () => this.toggleThemeMode(),
			onCopyMarkdown: () => {
				void this.copyMarkdownToClipboard();
			},
			onCreateCompanionNote: () => {
				void this.createCompanionNote();
			},
			onOpenDefaultApp: () => {
				void this.openCurrentFileInDefaultApp();
			},
		});

		const bodyEl = this.contentEl.createDiv({ cls: "ne-office-body" });

		this.outlineEl = bodyEl.createDiv({ cls: "ne-office-outline ne-office-hidden" });
		this.outlineEl.createDiv({
			cls: "ne-office-outline-title",
			text: t("toolbar.outline"),
		});
		this.outlineListEl = this.outlineEl.createEl("ul", { cls: "ne-office-outline-list" });

		this.viewportEl = bodyEl.createDiv({ cls: "ne-office-viewport" });
		this.stageEl = this.viewportEl.createDiv({ cls: "ne-office-stage" });

		this.applyViewportClasses();

		this.registerDomEvent(this.contentEl, "keydown", (evt: KeyboardEvent) => {
			if ((evt.ctrlKey || evt.metaKey) && evt.key.toLowerCase() === "f") {
				evt.preventDefault();
				this.toolbar?.openSearch();
			}
		});

		this.syncToolbar();
		await Promise.resolve();
	}

	override async onLoadFile(file: TFile): Promise<void> {
		const token = ++this.renderToken;
		this.destroySession();
		this.sanitizationReport = null;
		this.outlineItems = [];
		this.searchMatches = [];
		this.activeMatchIndex = 0;

		if (!this.stageEl) {
			await this.onOpen();
		}
		if (token !== this.renderToken) {
			return;
		}

		this.renderStatusState(t("view.loading"));
		this.syncToolbar();

		const ext = file.extension.toLowerCase();
		if (!isOfficeExtension(ext)) {
			this.renderStatusState(
				t("view.errorUnsupportedTitle"),
				t("view.errorUnsupportedDesc"),
				true
			);
			return;
		}

		if (this.pendingSubpath) {
			const resolvedFamily = getFormatFamily(ext) ?? undefined;
			const reparsed = parseEmbedSubpath(this.pendingSubpath, resolvedFamily);
			if (reparsed.kind !== "none") {
				this.pendingTarget = reparsed;
			}
		}

		const adapter = this.plugin.registry.getAdapterForExtension(ext);
		this.currentAdapter = adapter;

		if (!adapter) {
			this.renderStatusState(
				t("view.placeholderTitle"),
				t("view.placeholderDesc", {
					ext: ext.toUpperCase(),
					size: formatByteSize(file.stat.size),
				}),
				true
			);
			this.syncToolbar();
			return;
		}

		try {
			const data = await this.app.vault.readBinary(file);
			if (token !== this.renderToken) {
				return;
			}
			await this.renderWithAdapter(adapter, file, ext, data, token);
		} catch (error) {
			if (token !== this.renderToken) {
				return;
			}
			this.renderError(error);
		}
	}

	override onUnloadFile(_file: TFile): Promise<void> {
		this.renderToken += 1;
		this.destroySession();
		this.currentAdapter = null;
		this.sanitizationReport = null;
		this.outlineItems = [];
		this.searchMatches = [];
		this.activeMatchIndex = 0;
		this.pendingTarget = null;
		this.pendingSubpath = null;
		return Promise.resolve();
	}

	override async onClose(): Promise<void> {
		this.renderToken += 1;
		this.destroySession();
		this.toolbar?.destroy();
		this.toolbar = null;
		this.outlineEl = null;
		this.outlineListEl = null;
		this.viewportEl = null;
		this.stageEl = null;
		await Promise.resolve();
	}

	override setEphemeralState(state: unknown): void {
		super.setEphemeralState(state);
		if (!state || typeof state !== "object") {
			return;
		}
		const subpath = (state as EphemeralSubpathState).subpath;
		if (typeof subpath !== "string" || subpath.trim().length === 0) {
			return;
		}
		const trimmed = subpath.trim();
		const family = this.file ? getFormatFamily(this.file.extension) ?? undefined : undefined;
		const target = parseEmbedSubpath(trimmed, family);
		if (target.kind === "none") {
			return;
		}
		this.pendingSubpath = trimmed;
		this.pendingTarget = target;
		if (this.session) {
			this.pendingSubpath = null;
			this.pendingTarget = null;
			void this.session.navigateTo(target);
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
		this.applyViewportClasses();
		this.session?.setThemeMode?.(this.themeMode);
		this.syncToolbar();
	}

	private setLayoutMode(mode: WordLayoutMode): void {
		this.layoutMode = mode;
		this.applyViewportClasses();
		this.session?.setLayoutMode?.(mode);
		this.syncToolbar();
	}

	private toggleOutline(): void {
		this.outlineVisible = !this.outlineVisible;
		this.outlineEl?.toggleClass(
			"ne-office-hidden",
			!this.outlineVisible || this.outlineItems.length === 0
		);
		this.syncToolbar();
	}

	private toggleSpeakerNotes(): void {
		this.speakerNotesVisible = !this.speakerNotesVisible;
		this.session?.toggleSpeakerNotes?.(this.speakerNotesVisible);
		this.syncToolbar();
	}

	private adjustZoom(delta: number): void {
		this.setZoom(this.zoom + delta);
	}

	private setZoom(nextZoom: number): void {
		const clamped = Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, Number(nextZoom.toFixed(2))));
		this.zoom = clamped;
		this.viewportEl?.setCssProps({ "--ne-office-zoom": String(clamped) });
		this.session?.setZoom?.(clamped);
		this.syncToolbar();
	}

	private applyViewportClasses(): void {
		if (!this.viewportEl) {
			return;
		}
		this.viewportEl.toggleClass("ne-office-smart-dark", this.themeMode === "smart-dark");
		this.viewportEl.toggleClass("ne-office-layout-page", this.layoutMode === "page");
		this.viewportEl.toggleClass(
			"ne-office-layout-continuous",
			this.layoutMode === "continuous"
		);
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
		if (!this.stageEl) {
			return;
		}
		let password = initialPassword;
		let isRetry = false;

		while (true) {
			this.stageEl.empty();
			let passwordCancelledInAdapter = false;
			try {
				const targetToApply = this.pendingTarget ?? undefined;
				const session = await adapter.render({
					containerEl: this.stageEl,
					filePath: file.path,
					fileName: file.name,
					extension,
					data,
					password,
					themeMode: this.themeMode,
					wordLayout: this.layoutMode,
					enableMathClickCopy: this.plugin.settings.enableMathClickCopy,
					initialTarget: targetToApply,
					requestPassword: async (reason) => {
						const entered = await promptForDocumentPassword(this.app, {
							fileName: file.name,
							isRetry: isRetry || reason === "incorrect",
						});
						if (entered === null) {
							passwordCancelledInAdapter = true;
						}
						return entered;
					},
					onOutlineChange: (items) => {
						if (token === this.renderToken) {
							this.updateOutline(items);
						}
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
				if (session.sanitizationReport) {
					this.sanitizationReport = session.sanitizationReport;
				}
				this.updateOutline(session.getOutline());

				if (this.pendingTarget) {
					const target = this.pendingTarget;
					this.pendingTarget = null;
					this.pendingSubpath = null;
					await session.navigateTo(target);
				}

				this.syncToolbar();
				return;
			} catch (error) {
				if (token !== this.renderToken) {
					return;
				}
				if (error instanceof PasswordRequiredError) {
					if (error.reason === "unsupported-encryption") {
						this.renderStatusState(
							t("view.errorUnsupportedTitle"),
							error.message || t("view.errorUnsupportedDesc"),
							true
						);
						return;
					}
					if (passwordCancelledInAdapter) {
						this.renderPasswordCancelledState(adapter, file, extension, data, token);
						return;
					}
					const entered = await promptForDocumentPassword(this.app, {
						fileName: file.name,
						isRetry: isRetry || error.reason === "incorrect",
					});
					if (token !== this.renderToken) {
						return;
					}
					if (entered === null) {
						this.renderPasswordCancelledState(adapter, file, extension, data, token);
						return;
					}
					password = entered;
					isRetry = true;
					continue;
				}
				throw error;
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
		if (!this.stageEl) {
			return;
		}
		this.stageEl.empty();
		const card = this.stageEl.createDiv({ cls: "ne-office-state" });
		card.createEl("h3", {
			cls: "ne-office-state-title",
			text: t("view.passwordCancelledTitle"),
		});
		card.createEl("p", {
			cls: "ne-office-state-desc",
			text: t("view.passwordCancelledDesc"),
		});
		const actions = card.createDiv({ cls: "ne-office-state-actions" });
		const retryBtn = actions.createEl("button", {
			cls: "mod-cta",
			text: t("view.retryUnlock"),
			attr: { type: "button" },
		});
		retryBtn.addEventListener("click", () => {
			if (token !== this.renderToken) {
				return;
			}
			void this.renderWithAdapter(adapter, file, extension, data, token).catch((error: unknown) => {
				if (token === this.renderToken) {
					this.renderError(error);
				}
			});
		});
		const openBtn = actions.createEl("button", {
			text: t("toolbar.openInDefaultApp"),
			attr: { type: "button" },
		});
		openBtn.addEventListener("click", () => {
			void this.openCurrentFileInDefaultApp();
		});
	}

	private renderStatusState(title: string, desc?: string, showOpenDefault = false): void {
		if (!this.stageEl) {
			return;
		}
		this.stageEl.empty();
		const card = this.stageEl.createDiv({ cls: "ne-office-state" });
		card.createEl("h3", { cls: "ne-office-state-title", text: title });
		if (desc) {
			card.createEl("p", { cls: "ne-office-state-desc", text: desc });
		}
		if (showOpenDefault && this.file) {
			const actions = card.createDiv({ cls: "ne-office-state-actions" });
			const openBtn = actions.createEl("button", {
				cls: "mod-cta",
				text: t("toolbar.openInDefaultApp"),
				attr: { type: "button" },
			});
			openBtn.addEventListener("click", () => {
				void this.openCurrentFileInDefaultApp();
			});
		}
	}

	private renderError(error: unknown): void {
		if (error instanceof CorruptedDocumentError) {
			this.renderStatusState(
				t("view.errorCorruptedTitle"),
				error.message || t("view.errorCorruptedDesc"),
				true
			);
			return;
		}
		if (error instanceof UnsupportedStructureError) {
			this.renderStatusState(
				t("view.errorUnsupportedTitle"),
				error.message || t("view.errorUnsupportedDesc"),
				true
			);
			return;
		}
		const message = error instanceof Error ? error.message : String(error);
		this.renderStatusState(t("view.errorGenericTitle"), message, true);
	}

	private updateOutline(items: DocumentOutlineItem[]): void {
		this.outlineItems = items;
		if (!this.outlineEl || !this.outlineListEl) {
			return;
		}
		this.outlineListEl.empty();
		if (items.length === 0) {
			this.outlineEl.addClass("ne-office-hidden");
			this.syncToolbar();
			return;
		}
		const family = this.file ? getFormatFamily(this.file.extension) ?? undefined : undefined;
		for (const item of items) {
			const li = this.outlineListEl.createEl("li");
			const btn = li.createEl("button", {
				cls: "ne-office-outline-item",
				text: item.title,
				attr: { type: "button" },
			});
			btn.setCssProps({ "--ne-outline-depth": String(Math.max(0, item.level - 1)) });
			btn.addEventListener("click", () => {
				const target = item.target ?? parseEmbedSubpath(item.subpath, family);
				void this.session?.navigateTo(target);
			});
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
		if (this.searchMatches.length > 0) {
			this.session.highlightMatch(0);
		}
		this.syncToolbar();
	}

	private stepSearch(direction: 1 | -1): void {
		const total = this.searchMatches.length;
		if (!this.session || total === 0) {
			return;
		}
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

	private async createCompanionNote(): Promise<void> {
		if (!this.file) {
			return;
		}
		await createOrOpenCompanionNote(this.plugin, this.file, {
			activeSession: this.session,
		});
	}

	private async openCurrentFileInDefaultApp(): Promise<void> {
		if (!this.file) {
			return;
		}
		const opened = await openFileWithDefaultApp(this.app, this.file.path);
		if (!opened) {
			new Notice(t("toast.openDefaultAppFailed"));
		}
	}

	private syncToolbar(): void {
		if (!this.toolbar) {
			return;
		}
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

	private destroySession(): void {
		if (this.session) {
			try {
				this.session.destroy();
			} finally {
				this.session = null;
			}
		}
	}
}

function isVaultTFile(candidate: TAbstractFile | null | undefined): candidate is TFile {
	if (!candidate) {
		return false;
	}
	if (typeof TFile === "function" && candidate instanceof TFile) {
		return true;
	}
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

	override async onload(): Promise<void> {
		await this.loadSettings();

		this.cache = new NeOfficeCacheStore({
			vaultId: getVaultCacheId(this.app),
		});

		this.registerBuiltInAdapters();
		this.indexer = new VaultOfficeIndexer(this);

		this.registerView(VIEW_TYPE_NE_OFFICE, (leaf) => new NeOfficeFileView(leaf, this));
		this.registerEnabledExtensions();

		// Inline Markdown embeds: Reading View post-processor + CodeMirror 6 Live Preview extension.
		this.registerMarkdownPostProcessor(createOfficeEmbedPostProcessor(this));
		this.registerEditorExtension(createLivePreviewEmbedExtension(this));

		this.addSettingTab(new NeOfficeSettingTab(this.app, this));

		this.addRibbonIcon("file-search", t("command.searchVault"), () => {
			this.openVaultSearchModal();
		});

		this.addCommand({
			id: "search-office-documents",
			name: t("command.searchVault"),
			callback: () => {
				this.openVaultSearchModal();
			},
		});

		this.addCommand({
			id: "create-companion-note",
			name: t("command.createCompanionNote"),
			checkCallback: (checking) => {
				const resolved = this.resolveActiveSupportedFile();
				if (!resolved) {
					return false;
				}
				if (!checking) {
					void this.createCompanionNoteForFile(resolved.file, resolved.session);
				}
				return true;
			},
		});

		this.addCommand({
			id: "export-to-markdown",
			name: t("command.exportToMarkdown"),
			checkCallback: (checking) => {
				const resolved = this.resolveActiveSupportedFile();
				if (!resolved) {
					return false;
				}
				if (!checking) {
					void this.exportFileToMarkdown(resolved.file, resolved.session);
				}
				return true;
			},
		});

		this.addCommand({
			id: "toggle-smart-dark-mode",
			name: t("command.toggleSmartDark"),
			checkCallback: (checking) => {
				const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
				if (!activeView) {
					return false;
				}
				if (!checking) {
					activeView.toggleThemeMode();
				}
				return true;
			},
		});

		this.addCommand({
			id: "clear-offline-cache",
			name: t("command.clearCache"),
			callback: () => {
				void this.clearCache().then(() => {
					new Notice(t("toast.cacheCleared"));
				});
			},
		});

		// Strictly opt-in File Explorer context menu actions for supported Office, Hangul, and TIFF files.
		this.registerEvent(
			this.app.workspace.on("file-menu", (menu: Menu, abstractFile: TAbstractFile) => {
				if (!this.isSupportedOfficeFile(abstractFile)) {
					return;
				}
				menu.addItem((item) => {
					item
						.setTitle(t("menu.createCompanionNote"))
						.setIcon("file-plus-2")
						.onClick(() => {
							void this.createCompanionNoteForFile(abstractFile);
						});
				});
				menu.addItem((item) => {
					item
						.setTitle(t("menu.exportToMarkdown"))
						.setIcon("clipboard-copy")
						.onClick(() => {
							void this.exportFileToMarkdown(abstractFile);
						});
				});
			})
		);

		// Keep IndexedDB search index and parsed cache aligned with vault changes.
		this.registerEvent(
			this.app.vault.on("delete", (abstractFile: TAbstractFile) => {
				if (isVaultTFile(abstractFile)) {
					void this.indexer.handleFileDeleted(abstractFile.path);
				}
			})
		);
		this.registerEvent(
			this.app.vault.on("rename", (abstractFile: TAbstractFile, oldPath: string) => {
				if (isVaultTFile(abstractFile)) {
					void this.indexer.handleFileRenamed(oldPath, abstractFile);
				}
			})
		);
		this.registerEvent(
			this.app.vault.on("modify", (abstractFile: TAbstractFile) => {
				if (isVaultTFile(abstractFile)) {
					this.indexer.handleFileChanged(abstractFile);
				}
			})
		);
		this.registerEvent(
			this.app.vault.on("create", (abstractFile: TAbstractFile) => {
				if (isVaultTFile(abstractFile)) {
					this.indexer.handleFileChanged(abstractFile);
				}
			})
		);

		if (
			this.settings.enableBackgroundSearchIndex &&
			typeof this.app.workspace?.onLayoutReady === "function"
		) {
			this.app.workspace.onLayoutReady(() => {
				if (this.settings.enableBackgroundSearchIndex) {
					void this.indexer.syncVaultIndex();
				}
			});
		}
	}

	override onunload(): void {
		this.indexer?.dispose();
		this.cache?.close();
		this.registry.clear();
		this.registeredExtensions.clear();
		this.skippedExtensions.clear();
	}

	openVaultSearchModal(): VaultSearchModal {
		const modal = new VaultSearchModal(this.app, this.cache, this.indexer);
		modal.open();
		return modal;
	}

	private isSupportedOfficeFile(abstractFile: TAbstractFile | null | undefined): abstractFile is TFile {
		if (!isVaultTFile(abstractFile)) {
			return false;
		}
		const ext = abstractFile.extension.toLowerCase();
		if (!isOfficeExtension(ext)) {
			return false;
		}
		return (
			getEnabledExtensions(this.settings).includes(ext) &&
			this.registry.hasAdapterForExtension(ext)
		);
	}

	private resolveActiveSupportedFile(): {
		file: TFile;
		session: FormatRenderSession | null;
	} | null {
		const activeView = this.app.workspace.getActiveViewOfType(NeOfficeFileView);
		const viewFile = activeView?.getActiveFile();
		if (activeView && viewFile && this.isSupportedOfficeFile(viewFile)) {
			return { file: viewFile, session: activeView.getActiveSession() };
		}
		const activeFile = this.app.workspace.getActiveFile();
		if (activeFile && this.isSupportedOfficeFile(activeFile)) {
			return { file: activeFile, session: null };
		}
		return null;
	}

	async createCompanionNoteForFile(
		file: TFile,
		activeSession?: FormatRenderSession | null
	): Promise<void> {
		await createOrOpenCompanionNote(this, file, { activeSession });
	}

	async exportFileToMarkdown(
		file: TFile,
		activeSession?: FormatRenderSession | null
	): Promise<void> {
		await exportDocumentToMarkdownClipboard(this, file, activeSession);
	}

	registerBuiltInAdapters(): void {
		this.registerFormatAdapter(new WordFormatAdapter());
		this.registerFormatAdapter(new PptFormatAdapter());
		this.registerFormatAdapter(new ExcelFormatAdapter());
		this.registerFormatAdapter(new HwpFormatAdapter());
		this.registerFormatAdapter(new TiffFormatAdapter());
	}

	registerEnabledExtensions(): OfficeExtension[] {
		this.registeredExtensions.clear();
		this.skippedExtensions.clear();
		const enabledExtensions = getEnabledExtensions(this.settings);
		for (const ext of enabledExtensions) {
			try {
				this.registerExtensions([ext], VIEW_TYPE_NE_OFFICE);
				this.registeredExtensions.add(ext);
			} catch {
				// Another plugin already claimed this extension; keep loading all remaining extensions.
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
		const raw = (await this.loadData()) as Partial<NeOfficeViewerSettings> | null;
		this.settings = mergeSettings(raw);
	}

	async saveSettings(): Promise<void> {
		await this.saveData(this.settings);
	}

	async clearCache(): Promise<void> {
		this.indexer?.clearSkippedCache();
		await this.cache?.clearAll();
	}
}
