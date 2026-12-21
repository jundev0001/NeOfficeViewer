import {
	FileView,
	normalizePath,
	Notice,
	Plugin,
	type TFile,
	type WorkspaceLeaf,
} from "obsidian";
import {
	CorruptedDocumentError,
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
	type ViewerThemeMode,
	type WordLayoutMode,
} from "./contracts/types";
import { excelFormatAdapter } from "./formats/excel";
import { pptFormatAdapter } from "./formats/ppt";
import { wordFormatAdapter } from "./formats/word";
import { t } from "./i18n";
import { AdapterRegistry } from "./registry/adapter-registry";
import {
	getEnabledExtensions,
	mergeSettings,
	NeOfficeSettingTab,
	sanitizeCompanionNoteFolder,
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
		const family = this.file ? getFormatFamily(this.file.extension) ?? undefined : undefined;
		const target = parseEmbedSubpath(subpath, family);
		if (target.kind === "none") {
			return;
		}
		this.pendingTarget = target;
		if (this.session) {
			void this.session.navigateTo(target);
		}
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
			try {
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
					initialTarget: this.pendingTarget ?? undefined,
					requestPassword: (reason) =>
						promptForDocumentPassword(this.app, {
							fileName: file.name,
							isRetry: reason === "incorrect",
						}),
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
					await session.navigateTo(this.pendingTarget);
				}

				this.syncToolbar();
				return;
			} catch (error) {
				if (token !== this.renderToken) {
					return;
				}
				if (error instanceof PasswordRequiredError) {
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
		if (!this.session) {
			new Notice(t("toast.markdownUnavailable"));
			return;
		}
		const markdown = await this.session.toMarkdown();
		if (!markdown.trim()) {
			new Notice(t("toast.markdownUnavailable"));
			return;
		}
		await window.navigator.clipboard.writeText(markdown);
		new Notice(t("toast.markdownCopied"));
	}

	private async createCompanionNote(): Promise<void> {
		if (!this.file) {
			return;
		}
		try {
			const folderPref = sanitizeCompanionNoteFolder(
				this.plugin.settings.companionNoteFolder
			);
			const targetFolder = folderPref || this.file.parent?.path || "";
			const basePath = targetFolder
				? normalizePath(`${targetFolder}/${this.file.basename}.md`)
				: normalizePath(`${this.file.basename}.md`);

			if (targetFolder && !this.app.vault.getAbstractFileByPath(targetFolder)) {
				await this.app.vault.createFolder(targetFolder);
			}

			let notePath = basePath;
			let suffix = 1;
			while (this.app.vault.getAbstractFileByPath(notePath)) {
				notePath = targetFolder
					? normalizePath(`${targetFolder}/${this.file.basename} (${suffix}).md`)
					: normalizePath(`${this.file.basename} (${suffix}).md`);
				suffix += 1;
			}

			const sourceLink = formatLocationLink(this.file.path, { kind: "none" });
			const extracted = this.session ? (await this.session.toMarkdown()).trim() : "";
			const bodyLines = [
				`# ${this.file.basename}`,
				"",
				`Source: ${sourceLink}`,
				"",
			];
			if (extracted) {
				bodyLines.push(extracted, "");
			}

			const createdFile = await this.app.vault.create(notePath, bodyLines.join("\n"));
			new Notice(t("toast.companionNoteCreated", { path: createdFile.path }));
			await this.app.workspace.getLeaf(true).openFile(createdFile);
		} catch {
			new Notice(t("toast.companionNoteFailed"));
		}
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

export default class NeOfficeViewerPlugin extends Plugin implements NeOfficeSettingsHost {
	settings: NeOfficeViewerSettings = mergeSettings(undefined);
	readonly registry = new AdapterRegistry();
	cache!: NeOfficeCacheStore;

	override async onload(): Promise<void> {
		await this.loadSettings();

		this.registerFormatAdapter(wordFormatAdapter);
		this.registerFormatAdapter(pptFormatAdapter);
		this.registerFormatAdapter(excelFormatAdapter);

		this.cache = new NeOfficeCacheStore({
			vaultId: getVaultCacheId(this.app),
		});

		this.registerView(VIEW_TYPE_NE_OFFICE, (leaf) => new NeOfficeFileView(leaf, this));

		const enabledExtensions = getEnabledExtensions(this.settings);
		if (enabledExtensions.length > 0) {
			this.registerExtensions(enabledExtensions, VIEW_TYPE_NE_OFFICE);
		}

		this.addSettingTab(new NeOfficeSettingTab(this.app, this));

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
	}

	override onunload(): void {
		this.cache?.close();
		this.registry.clear();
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
		await this.cache?.clearAll();
	}
}
