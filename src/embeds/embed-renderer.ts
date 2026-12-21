import { setIcon, setTooltip, type App, type TFile } from "obsidian";
import {
	getFormatBadgeLabel,
	getFormatFamily,
	isOfficeExtension,
	PasswordRequiredError,
	type EmbedSubpathTarget,
	type FormatRenderSession,
	type OfficeExtension,
	type OfficeFormatFamily,
} from "../contracts/types";
import { t } from "../i18n";
import type { AdapterRegistry } from "../registry/adapter-registry";
import type { NeOfficeViewerSettings } from "../settings";
import {
	buildOpenLinkTarget,
	formatEmbedBadgeLabel,
	resolveDefaultEmbedTarget,
} from "./embed-parser";

export interface EmbedHostContext {
	readonly app: App;
	readonly registry: AdapterRegistry;
	readonly settings: NeOfficeViewerSettings;
}

export interface EmbedCardOptions {
	host: EmbedHostContext;
	file: TFile;
	sourcePath: string;
	rawSubpath: string;
	alias?: string;
	ownerDocument?: Document;
	lazy?: boolean;
}

/**
 * Shared inline embed card renderer used by both Reading View post-processor
 * and CodeMirror 6 Live Preview widgets.
 */
export class EmbedCardController {
	readonly cardEl: HTMLElement;
	readonly headerEl: HTMLElement;
	readonly subpathBadgeEl: HTMLElement;
	readonly openBtnEl: HTMLButtonElement;
	readonly bodyEl: HTMLElement;

	private readonly host: EmbedHostContext;
	private readonly file: TFile;
	private readonly sourcePath: string;
	private readonly rawSubpath: string;
	private readonly extension: OfficeExtension;
	private readonly family: OfficeFormatFamily;
	private readonly target: EmbedSubpathTarget;
	private readonly lazy: boolean;
	private readonly openTarget: string;

	private observer: IntersectionObserver | null = null;
	private session: FormatRenderSession | null = null;
	private hydratePromise: Promise<void> | null = null;
	private disposed = false;

	constructor(options: EmbedCardOptions) {
		const ext = options.file.extension.toLowerCase();
		if (!isOfficeExtension(ext)) {
			throw new Error(`Unsupported embed extension: ${options.file.extension}`);
		}
		const family = getFormatFamily(ext);
		if (!family) {
			throw new Error(`Unknown format family for extension: ${ext}`);
		}

		this.host = options.host;
		this.file = options.file;
		this.sourcePath = options.sourcePath;
		this.rawSubpath = options.rawSubpath;
		this.extension = ext;
		this.family = family;
		this.target = resolveDefaultEmbedTarget(options.rawSubpath, family);
		this.lazy = options.lazy ?? true;
		this.openTarget = buildOpenLinkTarget(options.file.path, this.target, options.rawSubpath);

		const ownerDoc = options.ownerDocument ?? window.document;

		this.cardEl = ownerDoc.createElement("div");
		this.cardEl.className = "ne-embed-card";
		if (options.host.settings.defaultThemeMode === "smart-dark") {
			this.cardEl.classList.add("ne-office-smart-dark");
		}
		this.cardEl.setAttribute("data-ne-office-embed", "true");
		this.cardEl.setAttribute("data-file-path", options.file.path);
		this.cardEl.setAttribute("data-subpath", this.rawSubpath);
		this.cardEl.setAttribute("data-format-family", this.family);
		this.cardEl.setAttribute("data-embed-state", "pending");

		// Compact header bar: format badge, filename, subpath badge, Open at location button
		this.headerEl = ownerDoc.createElement("div");
		this.headerEl.className = "ne-embed-header";

		const metaEl = ownerDoc.createElement("div");
		metaEl.className = "ne-embed-meta";

		const formatBadgeEl = ownerDoc.createElement("span");
		formatBadgeEl.className = "ne-office-badge ne-embed-format-badge";
		formatBadgeEl.textContent = getFormatBadgeLabel(ext);
		metaEl.appendChild(formatBadgeEl);

		const filenameEl = ownerDoc.createElement("span");
		filenameEl.className = "ne-embed-filename";
		const displayName = options.alias?.trim()
			? `${options.alias.trim()} (${options.file.name})`
			: options.file.name;
		filenameEl.textContent = displayName;
		filenameEl.setAttribute("title", options.file.path);
		metaEl.appendChild(filenameEl);

		this.subpathBadgeEl = ownerDoc.createElement("span");
		this.subpathBadgeEl.className = "ne-embed-subpath-badge";
		this.subpathBadgeEl.textContent = formatEmbedBadgeLabel(this.target, this.family);
		metaEl.appendChild(this.subpathBadgeEl);

		this.headerEl.appendChild(metaEl);

		this.openBtnEl = ownerDoc.createElement("button");
		this.openBtnEl.type = "button";
		this.openBtnEl.className = "ne-office-btn ne-embed-open-btn";
		const openLabel = t("embed.openAtLocation");
		this.openBtnEl.setAttribute("aria-label", openLabel);
		const iconSpan = ownerDoc.createElement("span");
		iconSpan.className = "ne-embed-open-icon";
		setIcon(iconSpan, "external-link");
		this.openBtnEl.appendChild(iconSpan);
		const textSpan = ownerDoc.createElement("span");
		textSpan.className = "ne-embed-open-label";
		textSpan.textContent = openLabel;
		this.openBtnEl.appendChild(textSpan);
		setTooltip(this.openBtnEl, openLabel);

		this.openBtnEl.addEventListener("click", (evt: MouseEvent) => {
			evt.preventDefault();
			evt.stopPropagation();
			void this.openAtLocation(evt.ctrlKey || evt.metaKey);
		});

		this.headerEl.appendChild(this.openBtnEl);
		this.cardEl.appendChild(this.headerEl);

		this.bodyEl = ownerDoc.createElement("div");
		this.bodyEl.className = "ne-embed-body";
		const placeholderEl = ownerDoc.createElement("div");
		placeholderEl.className = "ne-embed-placeholder";
		placeholderEl.textContent = t("embed.loading");
		this.bodyEl.appendChild(placeholderEl);
		this.cardEl.appendChild(this.bodyEl);
	}

	async openAtLocation(newLeaf = false): Promise<void> {
		await this.host.app.workspace.openLinkText(this.openTarget, this.sourcePath, newLeaf);
	}

	start(): void {
		if (this.disposed || this.hydratePromise) {
			return;
		}
		if (this.lazy && typeof IntersectionObserver === "function") {
			try {
				this.observer = new IntersectionObserver(
					(entries) => {
						for (const entry of entries) {
							if (entry.isIntersecting) {
								this.disconnectObserver();
								void this.hydrate();
								break;
							}
						}
					},
					{
						rootMargin: "250px 0px",
						threshold: 0.01,
					}
				);
				this.observer.observe(this.cardEl);
				return;
			} catch {
				this.observer = null;
			}
		}
		void this.hydrate();
	}

	hydrate(): Promise<void> {
		if (this.disposed) {
			return Promise.resolve();
		}
		if (this.hydratePromise) {
			return this.hydratePromise;
		}
		this.hydratePromise = this.performHydration();
		return this.hydratePromise;
	}

	private async performHydration(): Promise<void> {
		if (this.disposed) {
			return;
		}
		this.cardEl.setAttribute("data-embed-state", "loading");

		const adapter = this.host.registry.getAdapterForExtension(this.extension);
		if (!adapter) {
			this.renderInlineStatus(t("embed.error"), "error");
			return;
		}

		try {
			const data = await this.host.app.vault.readBinary(this.file);
			if (this.disposed) {
				return;
			}

			const mountHost = this.bodyEl.ownerDocument.createElement("div");
			mountHost.className = "ne-embed-content";

			const renderContext = {
				containerEl: mountHost,
				filePath: this.file.path,
				fileName: this.file.name,
				extension: this.extension,
				data,
				themeMode: this.host.settings.defaultThemeMode,
				wordLayout: "page" as const,
				enableMathClickCopy: this.host.settings.enableMathClickCopy,
				initialTarget: this.target,
				target: this.target,
			};

			const session = adapter.renderEmbed
				? await adapter.renderEmbed(renderContext)
				: await adapter.render(renderContext);

			if (this.disposed) {
				session.destroy();
				return;
			}

			this.session = session;
			this.bodyEl.replaceChildren(mountHost);
			this.cardEl.setAttribute("data-embed-state", "rendered");

			// Refine default Excel badge to the resolved sheet/range address when no subpath was specified.
			if (!this.rawSubpath.trim() && this.family === "excel") {
				const resolvedSubpath = session.getOutline()[0]?.subpath;
				if (resolvedSubpath) {
					this.subpathBadgeEl.textContent = resolvedSubpath;
				}
			}
		} catch (error) {
			if (this.disposed) {
				return;
			}
			if (error instanceof PasswordRequiredError) {
				this.renderInlineStatus(t("embed.locked"), "locked");
				return;
			}
			this.renderInlineStatus(t("embed.error"), "error");
		}
	}

	private renderInlineStatus(message: string, state: "locked" | "error"): void {
		this.cardEl.setAttribute("data-embed-state", state);
		const statusEl = this.bodyEl.ownerDocument.createElement("div");
		statusEl.className = `ne-embed-status ne-embed-status--${state}`;
		statusEl.textContent = message;
		this.bodyEl.replaceChildren(statusEl);
	}

	private disconnectObserver(): void {
		if (this.observer) {
			this.observer.disconnect();
			this.observer = null;
		}
	}

	destroy(): void {
		if (this.disposed) {
			return;
		}
		this.disposed = true;
		this.disconnectObserver();
		if (this.session) {
			try {
				this.session.destroy();
			} finally {
				this.session = null;
			}
		}
	}
}
