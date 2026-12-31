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
	type PersistentParsedCache,
} from "../contracts/types";
import { t } from "../i18n";
import type { AdapterRegistry } from "../registry/adapter-registry";
import type { NeOfficeViewerSettings } from "../settings";
import { makeBtn, makeEl } from "../utils/dom";
import { buildOpenLinkTarget, formatEmbedBadgeLabel, resolveDefaultEmbedTarget } from "./embed-parser";

export interface EmbedHostContext {
	readonly app: App;
	readonly registry: AdapterRegistry;
	readonly settings: NeOfficeViewerSettings;
	readonly cache?: PersistentParsedCache;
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
		if (!isOfficeExtension(ext)) throw new Error(`Unsupported embed extension: ${options.file.extension}`);
		const family = getFormatFamily(ext);
		if (!family) throw new Error(`Unknown format family for extension: ${ext}`);

		this.host = options.host;
		this.file = options.file;
		this.sourcePath = options.sourcePath;
		this.rawSubpath = options.rawSubpath;
		this.extension = ext;
		this.family = family;
		this.target = resolveDefaultEmbedTarget(options.rawSubpath, family);
		this.lazy = options.lazy ?? true;
		this.openTarget = buildOpenLinkTarget(options.file.path, this.target, options.rawSubpath);

		const doc = options.ownerDocument ?? window.document;
		this.cardEl = makeEl(
			doc,
			"div",
			options.host.settings.defaultThemeMode === "smart-dark" ? "ne-embed-card ne-office-smart-dark" : "ne-embed-card",
			undefined,
			{
				"data-ne-office-embed": "true",
				"data-file-path": options.file.path,
				"data-subpath": this.rawSubpath,
				"data-format-family": this.family,
				"data-embed-state": "pending",
			}
		);

		this.headerEl = makeEl(doc, "div", "ne-embed-header");
		const metaEl = makeEl(doc, "div", "ne-embed-meta");
		const displayName = options.alias?.trim() ? `${options.alias.trim()} (${options.file.name})` : options.file.name;
		this.subpathBadgeEl = makeEl(doc, "span", "ne-embed-subpath-badge", formatEmbedBadgeLabel(this.target, this.family));
		metaEl.append(
			makeEl(doc, "span", "ne-office-badge ne-embed-format-badge", getFormatBadgeLabel(ext)),
			makeEl(doc, "span", "ne-embed-filename", displayName, { title: options.file.path }),
			this.subpathBadgeEl
		);

		const openLabel = t("embed.openAtLocation");
		this.openBtnEl = makeBtn(
			doc,
			"ne-office-btn ne-embed-open-btn",
			"",
			(evt) => {
				evt.preventDefault();
				evt.stopPropagation();
				void this.openAtLocation(evt.ctrlKey || evt.metaKey);
			},
			{ "aria-label": openLabel }
		);
		const iconSpan = makeEl(doc, "span", "ne-embed-open-icon");
		setIcon(iconSpan, "external-link");
		this.openBtnEl.append(iconSpan, makeEl(doc, "span", "ne-embed-open-label", openLabel));
		setTooltip(this.openBtnEl, openLabel);

		this.headerEl.append(metaEl, this.openBtnEl);
		this.bodyEl = makeEl(doc, "div", "ne-embed-body");
		this.bodyEl.appendChild(makeEl(doc, "div", "ne-embed-placeholder", t("embed.loading")));
		this.cardEl.append(this.headerEl, this.bodyEl);
	}

	async openAtLocation(newLeaf = false): Promise<void> {
		await this.host.app.workspace.openLinkText(this.openTarget, this.sourcePath, newLeaf);
	}

	start(): void {
		if (this.disposed || this.hydratePromise) return;
		if (this.lazy && typeof IntersectionObserver === "function") {
			try {
				this.observer = new IntersectionObserver(
					(entries) => {
						if (entries.some((e) => e.isIntersecting)) {
							this.observer?.disconnect();
							this.observer = null;
							void this.hydrate();
						}
					},
					{ rootMargin: "250px 0px", threshold: 0.01 }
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
		if (this.disposed) return Promise.resolve();
		return (this.hydratePromise ??= this.performHydration());
	}

	private async performHydration(): Promise<void> {
		if (this.disposed) return;
		this.cardEl.setAttribute("data-embed-state", "loading");
		const adapter = this.host.registry.getAdapterForExtension(this.extension);
		if (!adapter) {
			this.renderInlineStatus(t("embed.error"), "error");
			return;
		}
		try {
			const data = await this.host.app.vault.readBinary(this.file);
			if (this.disposed) return;
			const mountHost = makeEl(this.bodyEl.ownerDocument, "div", "ne-embed-content");
			const ctx = {
				containerEl: mountHost,
				filePath: this.file.path,
				fileName: this.file.name,
				extension: this.extension,
				data,
				fileMtime: this.file.stat?.mtime,
				fileSize: this.file.stat?.size,
				persistentCache: this.host.cache,
				themeMode: this.host.settings.defaultThemeMode,
				wordLayout: "page" as const,
				enableMathClickCopy: this.host.settings.enableMathClickCopy,
				initialTarget: this.target,
				target: this.target,
			};
			const session = adapter.renderEmbed ? await adapter.renderEmbed(ctx) : await adapter.render(ctx);
			if (this.disposed) {
				session.destroy();
				return;
			}
			this.session = session;
			this.bodyEl.replaceChildren(mountHost);
			this.cardEl.setAttribute("data-embed-state", "rendered");
			if (!this.rawSubpath.trim() && this.family === "excel") {
				const resolved = session.getOutline()[0]?.subpath;
				if (resolved) this.subpathBadgeEl.textContent = resolved;
			}
		} catch (error) {
			if (this.disposed) return;
			this.renderInlineStatus(
				error instanceof PasswordRequiredError ? t("embed.locked") : t("embed.error"),
				error instanceof PasswordRequiredError ? "locked" : "error"
			);
		}
	}

	private renderInlineStatus(message: string, state: "locked" | "error"): void {
		this.cardEl.setAttribute("data-embed-state", state);
		this.bodyEl.replaceChildren(makeEl(this.bodyEl.ownerDocument, "div", `ne-embed-status ne-embed-status--${state}`, message));
	}

	destroy(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.observer?.disconnect();
		this.observer = null;
		if (this.session) {
			try {
				this.session.destroy();
			} finally {
				this.session = null;
			}
		}
	}
}
