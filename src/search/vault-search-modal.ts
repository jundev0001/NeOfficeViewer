import * as obsidian from "obsidian";
import { getFormatBadgeLabel, type OfficeFormatFamily, type SearchIndexHit } from "../contracts/types";
import { t, type TranslationKey } from "../i18n";
import { parseSearchQuery, type NeOfficeCacheStore } from "../storage/indexeddb-cache";
import { clamp, copyTextToClipboard, makeBtn, makeEl, scrollIntoViewSafe, showNotice } from "../utils/dom";
import type { VaultIndexProgress, VaultOfficeIndexer } from "./vault-indexer";

export interface VaultSearchModalOptions {
	debounceMs?: number;
	maxResults?: number;
	autoSyncOnOpen?: boolean;
}

interface ActiveMarkdownEditorView {
	editor?: {
		replaceSelection?: (replacement: string) => void;
	};
}

const FAMILY_FILTER_CHIPS: ReadonlyArray<{
	family: OfficeFormatFamily | null;
	dataFamily: string;
	labelKey: TranslationKey;
}> = [
	{ family: null, dataFamily: "all", labelKey: "vaultSearch.filterAll" },
	{ family: "word", dataFamily: "word", labelKey: "vaultSearch.filterWord" },
	{ family: "ppt", dataFamily: "ppt", labelKey: "vaultSearch.filterPpt" },
	{ family: "excel", dataFamily: "excel", labelKey: "vaultSearch.filterExcel" },
	{ family: "hwp", dataFamily: "hwp", labelKey: "vaultSearch.filterHwp" },
	{ family: "tiff", dataFamily: "tiff", labelKey: "vaultSearch.filterTiff" },
];

function appendHighlightedSnippet(containerEl: HTMLElement, snippet: string, terms: readonly string[]): void {
	if (!snippet) return;
	if (terms.length === 0) {
		containerEl.textContent = snippet;
		return;
	}
	const doc = containerEl.ownerDocument;
	const lower = snippet.toLowerCase();
	let cursor = 0;
	while (cursor < snippet.length) {
		let bestPos = -1;
		let bestLen = 0;
		for (const term of terms) {
			const idx = lower.indexOf(term, cursor);
			if (idx >= 0 && (bestPos < 0 || idx < bestPos || (idx === bestPos && term.length > bestLen))) {
				bestPos = idx;
				bestLen = term.length;
			}
		}
		if (bestPos < 0 || bestLen <= 0) {
			containerEl.appendChild(doc.createTextNode(snippet.slice(cursor)));
			break;
		}
		if (bestPos > cursor) containerEl.appendChild(doc.createTextNode(snippet.slice(cursor, bestPos)));
		containerEl.appendChild(makeEl(doc, "mark", "ne-vault-search-highlight", snippet.slice(bestPos, bestPos + bestLen)));
		cursor = bestPos + bestLen;
	}
}

export class VaultSearchModal extends obsidian.Modal {
	private readonly debounceMs: number;
	private readonly maxResults: number;
	private readonly autoSyncOnOpen: boolean;

	private inputEl: HTMLInputElement | null = null;
	private filterBarEl: HTMLElement | null = null;
	private statusEl: HTMLElement | null = null;
	private reindexBtnEl: HTMLButtonElement | null = null;
	private resultsEl: HTMLElement | null = null;

	private currentQuery = "";
	private activeFamily: OfficeFormatFamily | null = null;
	private hits: SearchIndexHit[] = [];
	private selectedIndex = 0;
	private debounceTimer: number | null = null;
	private queryToken = 0;
	private isOpen = false;

	constructor(
		app: obsidian.App,
		private readonly cache: NeOfficeCacheStore,
		private readonly indexer: VaultOfficeIndexer,
		options: VaultSearchModalOptions = {}
	) {
		super(app);
		this.debounceMs = options.debounceMs ?? 120;
		this.maxResults = options.maxResults ?? 50;
		this.autoSyncOnOpen = options.autoSyncOnOpen ?? true;
	}

	override onOpen(): void {
		this.isOpen = true;
		const doc = this.contentEl.ownerDocument;
		this.contentEl.replaceChildren();
		this.contentEl.classList.add("ne-vault-search-modal");
		this.titleEl.textContent = t("vaultSearch.title");

		const headerRow = makeEl(doc, "div", "ne-vault-search-input-row");
		const iconEl = makeEl(doc, "span", "ne-vault-search-icon");
		obsidian.setIcon(iconEl, "search");

		const inputEl = makeEl(doc, "input", "ne-vault-search-input", undefined, { "aria-label": t("vaultSearch.title") });
		inputEl.type = "search";
		inputEl.placeholder = t("vaultSearch.placeholder");
		inputEl.addEventListener("input", () => this.scheduleQuery(inputEl.value));
		inputEl.addEventListener("keydown", (evt: KeyboardEvent) => {
			if (evt.key === "ArrowDown" && this.hits.length > 0) {
				evt.preventDefault();
				this.setSelectedIndex((this.selectedIndex + 1) % this.hits.length);
			} else if (evt.key === "ArrowUp" && this.hits.length > 0) {
				evt.preventDefault();
				this.setSelectedIndex((this.selectedIndex - 1 + this.hits.length) % this.hits.length);
			} else if (evt.key === "Enter" && this.hits[this.selectedIndex]) {
				evt.preventDefault();
				if (evt.shiftKey) {
					void this.insertHitLink(this.hits[this.selectedIndex]!);
				} else {
					void this.openHit(this.hits[this.selectedIndex]!, evt.ctrlKey || evt.metaKey);
				}
			} else if (evt.key === "Escape") {
				evt.preventDefault();
				this.close();
			}
		});
		this.inputEl = inputEl;

		this.reindexBtnEl = makeBtn(doc, "ne-office-btn ne-vault-search-reindex-btn", t("vaultSearch.reindex"), () => {
			void this.runIndexSync(true);
		});
		headerRow.append(iconEl, inputEl, this.reindexBtnEl);

		const filterBar = makeEl(doc, "div", "ne-vault-search-filters", undefined, {
			role: "group",
			"aria-label": t("settings.sectionFormats"),
		});
		for (const chip of FAMILY_FILTER_CHIPS) {
			const isActive = this.activeFamily === chip.family;
			const chipBtn = makeBtn(
				doc,
				isActive ? "ne-vault-search-filter-chip is-active" : "ne-vault-search-filter-chip",
				t(chip.labelKey),
				() => {
					const nextFamily = chip.family === null || this.activeFamily === chip.family ? null : chip.family;
					if (nextFamily === this.activeFamily) return;
					this.activeFamily = nextFamily;
					this.updateFilterChipStates();
					if (this.debounceTimer !== null) {
						window.clearTimeout(this.debounceTimer);
						this.debounceTimer = null;
					}
					void this.executeQuery(this.inputEl?.value ?? this.currentQuery);
				},
				{
					"aria-pressed": String(isActive),
					"data-family": chip.dataFamily,
				}
			);
			filterBar.appendChild(chipBtn);
		}
		this.filterBarEl = filterBar;

		this.statusEl = makeEl(doc, "div", "ne-vault-search-status");
		this.resultsEl = makeEl(doc, "div", "ne-vault-search-results", undefined, { role: "listbox" });
		this.contentEl.append(headerRow, filterBar, this.statusEl, this.resultsEl);

		this.renderResults();
		void this.updateIndexedCountStatus();
		if (this.autoSyncOnOpen) void this.runIndexSync(false);
		window.setTimeout(() => {
			if (this.isOpen) this.inputEl?.focus();
		}, 0);
	}

	override onClose(): void {
		this.isOpen = false;
		if (this.debounceTimer !== null) {
			window.clearTimeout(this.debounceTimer);
			this.debounceTimer = null;
		}
		this.queryToken += 1;
		this.currentQuery = "";
		this.activeFamily = null;
		this.hits = [];
		this.selectedIndex = 0;
		this.inputEl = this.filterBarEl = this.statusEl = this.reindexBtnEl = this.resultsEl = null;
		this.contentEl.replaceChildren();
	}

	private updateFilterChipStates(): void {
		if (!this.filterBarEl) return;
		const activeKey = this.activeFamily ?? "all";
		this.filterBarEl.querySelectorAll<HTMLButtonElement>(".ne-vault-search-filter-chip").forEach((btn) => {
			const active = btn.getAttribute("data-family") === activeKey;
			btn.classList.toggle("is-active", active);
			btn.setAttribute("aria-pressed", String(active));
		});
	}

	private scheduleQuery(query: string): void {
		this.currentQuery = query;
		if (this.debounceTimer !== null) {
			window.clearTimeout(this.debounceTimer);
			this.debounceTimer = null;
		}
		if (this.debounceMs <= 0) {
			void this.executeQuery(query);
			return;
		}
		this.debounceTimer = window.setTimeout(() => {
			this.debounceTimer = null;
			void this.executeQuery(this.currentQuery);
		}, this.debounceMs);
	}

	async executeQuery(query: string): Promise<SearchIndexHit[]> {
		this.currentQuery = query;
		const token = ++this.queryToken;
		const trimmed = query.trim();
		if (!trimmed && this.activeFamily === null) {
			this.hits = [];
			this.selectedIndex = 0;
			this.renderResults();
			return [];
		}
		const results = await this.cache.querySearchIndex(trimmed, this.maxResults, {
			family: this.activeFamily,
		});
		if (!this.isOpen || token !== this.queryToken) return results;
		this.hits = results;
		this.selectedIndex = 0;
		this.renderResults();
		return results;
	}

	private async runIndexSync(forceReindex: boolean): Promise<void> {
		if (!this.isOpen) return;
		if (this.reindexBtnEl) this.reindexBtnEl.disabled = true;
		if (this.statusEl) this.statusEl.textContent = t("vaultSearch.indexing");
		try {
			await this.indexer.syncVaultIndex({
				forceReindex,
				onProgress: (p: VaultIndexProgress) => {
					if (this.isOpen && this.statusEl) {
						this.statusEl.textContent = t("vaultSearch.indexingProgress", { done: p.done, total: p.total });
					}
				},
			});
		} finally {
			if (this.isOpen) {
				if (this.reindexBtnEl) this.reindexBtnEl.disabled = false;
				await this.updateIndexedCountStatus();
				if (this.currentQuery.trim() || this.activeFamily !== null) {
					await this.executeQuery(this.currentQuery);
				}
			}
		}
	}

	private async updateIndexedCountStatus(): Promise<void> {
		if (!this.isOpen || !this.statusEl) return;
		const records = await this.cache.listIndexRecords();
		if (this.isOpen && this.statusEl) this.statusEl.textContent = t("vaultSearch.indexedCount", { count: records.length });
	}

	private setSelectedIndex(nextIndex: number): void {
		if (this.hits.length === 0) {
			this.selectedIndex = 0;
			return;
		}
		this.selectedIndex = clamp(nextIndex, 0, this.hits.length - 1);
		this.resultsEl?.querySelectorAll<HTMLElement>(".ne-vault-search-item").forEach((item, i) => {
			const selected = i === this.selectedIndex;
			item.classList.toggle("is-selected", selected);
			item.setAttribute("aria-selected", String(selected));
			if (selected) scrollIntoViewSafe(item, { block: "nearest" });
		});
	}

	private renderResults(): void {
		if (!this.resultsEl) return;
		const doc = this.resultsEl.ownerDocument;
		this.resultsEl.replaceChildren();
		const trimmed = this.currentQuery.trim();
		const hasActiveSearch = trimmed.length > 0 || this.activeFamily !== null;
		if (!hasActiveSearch || this.hits.length === 0) {
			this.resultsEl.appendChild(
				makeEl(doc, "div", "ne-vault-search-empty", t(hasActiveSearch ? "vaultSearch.noResults" : "vaultSearch.empty"))
			);
			return;
		}

		const parsed = parseSearchQuery(trimmed);
		const highlightTerms = Array.from(new Set([...parsed.phrases, ...parsed.terms]));
		const insertLabel = t("vaultSearch.insertLink");
		this.hits.forEach((hit, i) => {
			const selected = i === this.selectedIndex;
			const itemEl = makeEl(
				doc,
				"div",
				selected ? "ne-vault-search-item is-selected" : "ne-vault-search-item",
				undefined,
				{
					role: "option",
					tabindex: "-1",
					"data-hit-index": String(i),
					"data-hit-path": hit.path,
					"data-hit-subpath": hit.subpath,
					"aria-selected": String(selected),
				}
			);
			itemEl.addEventListener("click", (evt: MouseEvent) => {
				evt.preventDefault();
				void this.openHit(hit, evt.ctrlKey || evt.metaKey);
			});

			const topRow = makeEl(doc, "div", "ne-vault-search-item-header");
			topRow.append(
				makeEl(doc, "span", "ne-office-badge ne-vault-search-format-badge", getFormatBadgeLabel(hit.path)),
				makeEl(doc, "span", "ne-vault-search-item-title", hit.title)
			);
			if (hit.locationLabel) {
				topRow.appendChild(makeEl(doc, "span", "ne-vault-search-location-badge", hit.locationLabel));
			}

			const insertBtn = makeBtn(
				doc,
				"ne-office-btn ne-vault-search-insert-btn",
				"",
				(evt: MouseEvent) => {
					evt.preventDefault();
					evt.stopPropagation();
					void this.insertHitLink(hit);
				},
				{ "aria-label": insertLabel }
			);
			obsidian.setIcon(insertBtn, "link");
			obsidian.setTooltip(insertBtn, insertLabel);
			topRow.appendChild(insertBtn);

			itemEl.append(topRow, makeEl(doc, "div", "ne-vault-search-item-path", hit.path));

			if (hit.snippet) {
				const snippetEl = makeEl(doc, "div", "ne-vault-search-item-snippet");
				appendHighlightedSnippet(snippetEl, hit.snippet, highlightTerms);
				itemEl.appendChild(snippetEl);
			}
			itemEl.addEventListener("mouseenter", () => this.setSelectedIndex(i));
			this.resultsEl!.appendChild(itemEl);
		});
	}

	async insertHitLink(hit: SearchIndexHit): Promise<void> {
		const rawSub = hit.subpath.trim();
		const cleanedSub = rawSub.startsWith("#") ? rawSub.slice(1).trim() : rawSub;
		const sub = cleanedSub ? `#${cleanedSub}` : "";
		const link = `[[${hit.path}${sub}]]`;

		const runtime = obsidian as unknown as { MarkdownView?: typeof obsidian.MarkdownView };
		const mdViewCtor = runtime.MarkdownView;
		const workspace = this.app.workspace as unknown as {
			getActiveViewOfType?: (type: typeof obsidian.MarkdownView | undefined) => ActiveMarkdownEditorView | null;
		};
		let activeMdView: ActiveMarkdownEditorView | null = null;
		if (typeof workspace.getActiveViewOfType === "function") {
			try {
				activeMdView = workspace.getActiveViewOfType(mdViewCtor);
			} catch {
				activeMdView = null;
			}
		}

		this.close();
		if (activeMdView?.editor && typeof activeMdView.editor.replaceSelection === "function") {
			activeMdView.editor.replaceSelection(link);
			showNotice(t("toast.linkInserted", { link }));
			return;
		}
		await copyTextToClipboard(link, t("toast.locationLinkCopied", { link }));
	}

	async openHit(hit: SearchIndexHit, newLeaf = false): Promise<void> {
		const sub = hit.subpath.trim();
		const link = `${hit.path}${sub ? (sub.startsWith("#") ? sub : `#${sub}`) : ""}`;
		this.close();
		await this.app.workspace.openLinkText(link, "", newLeaf);
	}
}
