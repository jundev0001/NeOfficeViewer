import { Modal, setIcon, type App } from "obsidian";
import { getFormatBadgeLabel, type SearchIndexHit } from "../contracts/types";
import { t } from "../i18n";
import type { NeOfficeCacheStore } from "../storage/indexeddb-cache";
import { clamp, makeBtn, makeEl, scrollIntoViewSafe } from "../utils/dom";
import type { VaultIndexProgress, VaultOfficeIndexer } from "./vault-indexer";

export interface VaultSearchModalOptions {
	debounceMs?: number;
	maxResults?: number;
	autoSyncOnOpen?: boolean;
}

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

export class VaultSearchModal extends Modal {
	private readonly debounceMs: number;
	private readonly maxResults: number;
	private readonly autoSyncOnOpen: boolean;

	private inputEl: HTMLInputElement | null = null;
	private statusEl: HTMLElement | null = null;
	private reindexBtnEl: HTMLButtonElement | null = null;
	private resultsEl: HTMLElement | null = null;

	private currentQuery = "";
	private hits: SearchIndexHit[] = [];
	private selectedIndex = 0;
	private debounceTimer: number | null = null;
	private queryToken = 0;
	private isOpen = false;

	constructor(
		app: App,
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
		setIcon(iconEl, "search");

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
				void this.openHit(this.hits[this.selectedIndex]!, evt.ctrlKey || evt.metaKey);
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

		this.statusEl = makeEl(doc, "div", "ne-vault-search-status");
		this.resultsEl = makeEl(doc, "div", "ne-vault-search-results", undefined, { role: "listbox" });
		this.contentEl.append(headerRow, this.statusEl, this.resultsEl);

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
		this.hits = [];
		this.selectedIndex = 0;
		this.inputEl = this.statusEl = this.reindexBtnEl = this.resultsEl = null;
		this.contentEl.replaceChildren();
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
		if (!trimmed) {
			this.hits = [];
			this.selectedIndex = 0;
			this.renderResults();
			return [];
		}
		const results = await this.cache.querySearchIndex(trimmed, this.maxResults);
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
				if (this.currentQuery.trim()) await this.executeQuery(this.currentQuery);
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
		if (!trimmed || this.hits.length === 0) {
			this.resultsEl.appendChild(makeEl(doc, "div", "ne-vault-search-empty", t(trimmed ? "vaultSearch.noResults" : "vaultSearch.empty")));
			return;
		}

		const terms = Array.from(new Set(trimmed.toLowerCase().split(/\s+/).filter(Boolean)));
		this.hits.forEach((hit, i) => {
			const selected = i === this.selectedIndex;
			const itemBtn = makeBtn(
				doc,
				selected ? "ne-vault-search-item is-selected" : "ne-vault-search-item",
				"",
				(evt) => {
					evt.preventDefault();
					void this.openHit(hit, evt.ctrlKey || evt.metaKey);
				},
				{
					role: "option",
					"data-hit-index": String(i),
					"data-hit-path": hit.path,
					"data-hit-subpath": hit.subpath,
					"aria-selected": String(selected),
				}
			);
			const topRow = makeEl(doc, "div", "ne-vault-search-item-header");
			topRow.append(
				makeEl(doc, "span", "ne-office-badge ne-vault-search-format-badge", getFormatBadgeLabel(hit.path)),
				makeEl(doc, "span", "ne-vault-search-item-title", hit.title)
			);
			if (hit.locationLabel) topRow.appendChild(makeEl(doc, "span", "ne-vault-search-location-badge", hit.locationLabel));
			itemBtn.append(topRow, makeEl(doc, "div", "ne-vault-search-item-path", hit.path));

			if (hit.snippet) {
				const snippetEl = makeEl(doc, "div", "ne-vault-search-item-snippet");
				appendHighlightedSnippet(snippetEl, hit.snippet, terms);
				itemBtn.appendChild(snippetEl);
			}
			itemBtn.addEventListener("mouseenter", () => this.setSelectedIndex(i));
			this.resultsEl!.appendChild(itemBtn);
		});
	}

	async openHit(hit: SearchIndexHit, newLeaf = false): Promise<void> {
		const sub = hit.subpath.trim();
		const link = `${hit.path}${sub ? (sub.startsWith("#") ? sub : `#${sub}`) : ""}`;
		this.close();
		await this.app.workspace.openLinkText(link, "", newLeaf);
	}
}
