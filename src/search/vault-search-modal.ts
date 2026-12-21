import { Modal, setIcon, type App } from "obsidian";
import { getFormatBadgeLabel, type SearchIndexHit } from "../contracts/types";
import { t } from "../i18n";
import type { NeOfficeCacheStore } from "../storage/indexeddb-cache";
import type { VaultIndexProgress, VaultOfficeIndexer } from "./vault-indexer";

export interface VaultSearchModalOptions {
	debounceMs?: number;
	maxResults?: number;
	autoSyncOnOpen?: boolean;
}

const DEFAULT_DEBOUNCE_MS = 120;
const DEFAULT_MAX_RESULTS = 50;

function extractQueryTerms(query: string): string[] {
	return Array.from(
		new Set(
			query
				.trim()
				.toLowerCase()
				.split(/\s+/)
				.filter((term) => term.length > 0)
		)
	);
}

/**
 * Safely renders a snippet with `<mark>` highlights for matched terms using DOM nodes only (zero innerHTML).
 */
function appendHighlightedSnippet(
	containerEl: HTMLElement,
	snippet: string,
	terms: readonly string[]
): void {
	const ownerDoc = containerEl.ownerDocument;
	if (!snippet) {
		return;
	}
	if (terms.length === 0) {
		containerEl.textContent = snippet;
		return;
	}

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
			containerEl.appendChild(ownerDoc.createTextNode(snippet.slice(cursor)));
			break;
		}

		if (bestPos > cursor) {
			containerEl.appendChild(ownerDoc.createTextNode(snippet.slice(cursor, bestPos)));
		}

		const markEl = ownerDoc.createElement("mark");
		markEl.className = "ne-vault-search-highlight";
		markEl.textContent = snippet.slice(bestPos, bestPos + bestLen);
		containerEl.appendChild(markEl);

		cursor = bestPos + bestLen;
	}
}

export class VaultSearchModal extends Modal {
	private readonly cache: NeOfficeCacheStore;
	private readonly indexer: VaultOfficeIndexer;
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
		cache: NeOfficeCacheStore,
		indexer: VaultOfficeIndexer,
		options: VaultSearchModalOptions = {}
	) {
		super(app);
		this.cache = cache;
		this.indexer = indexer;
		this.debounceMs = options.debounceMs ?? DEFAULT_DEBOUNCE_MS;
		this.maxResults = options.maxResults ?? DEFAULT_MAX_RESULTS;
		this.autoSyncOnOpen = options.autoSyncOnOpen ?? true;
	}

	override onOpen(): void {
		this.isOpen = true;
		const { contentEl } = this;
		const ownerDoc = contentEl.ownerDocument;
		contentEl.replaceChildren();
		contentEl.classList.add("ne-vault-search-modal");

		this.titleEl.textContent = t("vaultSearch.title");

		const headerRow = ownerDoc.createElement("div");
		headerRow.className = "ne-vault-search-input-row";

		const iconEl = ownerDoc.createElement("span");
		iconEl.className = "ne-vault-search-icon";
		setIcon(iconEl, "search");
		headerRow.appendChild(iconEl);

		const inputEl = ownerDoc.createElement("input");
		inputEl.type = "search";
		inputEl.className = "ne-vault-search-input";
		inputEl.placeholder = t("vaultSearch.placeholder");
		inputEl.setAttribute("aria-label", t("vaultSearch.title"));
		headerRow.appendChild(inputEl);
		this.inputEl = inputEl;

		const reindexBtnEl = ownerDoc.createElement("button");
		reindexBtnEl.type = "button";
		reindexBtnEl.className = "ne-office-btn ne-vault-search-reindex-btn";
		reindexBtnEl.textContent = t("vaultSearch.reindex");
		reindexBtnEl.addEventListener("click", () => {
			void this.runIndexSync(true);
		});
		headerRow.appendChild(reindexBtnEl);
		this.reindexBtnEl = reindexBtnEl;

		contentEl.appendChild(headerRow);

		const statusEl = ownerDoc.createElement("div");
		statusEl.className = "ne-vault-search-status";
		contentEl.appendChild(statusEl);
		this.statusEl = statusEl;

		const resultsEl = ownerDoc.createElement("div");
		resultsEl.className = "ne-vault-search-results";
		resultsEl.setAttribute("role", "listbox");
		contentEl.appendChild(resultsEl);
		this.resultsEl = resultsEl;

		inputEl.addEventListener("input", () => {
			this.scheduleQuery(inputEl.value);
		});

		inputEl.addEventListener("keydown", (evt: KeyboardEvent) => {
			if (evt.key === "ArrowDown") {
				if (this.hits.length > 0) {
					evt.preventDefault();
					this.setSelectedIndex((this.selectedIndex + 1) % this.hits.length);
				}
			} else if (evt.key === "ArrowUp") {
				if (this.hits.length > 0) {
					evt.preventDefault();
					this.setSelectedIndex((this.selectedIndex - 1 + this.hits.length) % this.hits.length);
				}
			} else if (evt.key === "Enter") {
				const selected = this.hits[this.selectedIndex];
				if (selected) {
					evt.preventDefault();
					void this.openHit(selected, evt.ctrlKey || evt.metaKey);
				}
			} else if (evt.key === "Escape") {
				evt.preventDefault();
				this.close();
			}
		});

		this.renderResults();
		void this.updateIndexedCountStatus();

		if (this.autoSyncOnOpen) {
			void this.runIndexSync(false);
		}

		window.setTimeout(() => {
			if (this.isOpen) {
				this.inputEl?.focus();
			}
		}, 0);
	}

	override onClose(): void {
		this.isOpen = false;
		this.clearDebounceTimer();
		this.queryToken += 1;
		this.hits = [];
		this.selectedIndex = 0;
		this.inputEl = null;
		this.statusEl = null;
		this.reindexBtnEl = null;
		this.resultsEl = null;
		this.contentEl.replaceChildren();
	}

	private clearDebounceTimer(): void {
		if (this.debounceTimer !== null) {
			window.clearTimeout(this.debounceTimer);
			this.debounceTimer = null;
		}
	}

	private scheduleQuery(query: string): void {
		this.currentQuery = query;
		this.clearDebounceTimer();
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
		if (!this.isOpen || token !== this.queryToken) {
			return results;
		}

		this.hits = results;
		this.selectedIndex = 0;
		this.renderResults();
		return results;
	}

	private async runIndexSync(forceReindex: boolean): Promise<void> {
		if (!this.isOpen) {
			return;
		}
		if (this.reindexBtnEl) {
			this.reindexBtnEl.disabled = true;
		}
		if (this.statusEl) {
			this.statusEl.textContent = t("vaultSearch.indexing");
		}

		try {
			await this.indexer.syncVaultIndex({
				forceReindex,
				onProgress: (progress: VaultIndexProgress) => {
					if (!this.isOpen || !this.statusEl) {
						return;
					}
					this.statusEl.textContent = t("vaultSearch.indexingProgress", {
						done: progress.done,
						total: progress.total,
					});
				},
			});
		} finally {
			if (this.isOpen) {
				if (this.reindexBtnEl) {
					this.reindexBtnEl.disabled = false;
				}
				await this.updateIndexedCountStatus();
				if (this.currentQuery.trim()) {
					await this.executeQuery(this.currentQuery);
				}
			}
		}
	}

	private async updateIndexedCountStatus(): Promise<void> {
		if (!this.isOpen || !this.statusEl) {
			return;
		}
		const records = await this.cache.listIndexRecords();
		if (!this.isOpen || !this.statusEl) {
			return;
		}
		this.statusEl.textContent = t("vaultSearch.indexedCount", { count: records.length });
	}

	private setSelectedIndex(nextIndex: number): void {
		if (this.hits.length === 0) {
			this.selectedIndex = 0;
			return;
		}
		this.selectedIndex = Math.max(0, Math.min(this.hits.length - 1, nextIndex));
		if (!this.resultsEl) {
			return;
		}
		const items = this.resultsEl.querySelectorAll<HTMLElement>(".ne-vault-search-item");
		for (let i = 0; i < items.length; i += 1) {
			const item = items[i];
			if (!item) {
				continue;
			}
			const isSelected = i === this.selectedIndex;
			item.classList.toggle("is-selected", isSelected);
			item.setAttribute("aria-selected", isSelected ? "true" : "false");
			if (isSelected && typeof item.scrollIntoView === "function") {
				try {
					item.scrollIntoView({ block: "nearest" });
				} catch {
					// Ignore JSDOM scrollIntoView issues.
				}
			}
		}
	}

	private renderResults(): void {
		const resultsEl = this.resultsEl;
		if (!resultsEl) {
			return;
		}
		const ownerDoc = resultsEl.ownerDocument;
		resultsEl.replaceChildren();

		const trimmed = this.currentQuery.trim();
		if (!trimmed) {
			const emptyEl = ownerDoc.createElement("div");
			emptyEl.className = "ne-vault-search-empty";
			emptyEl.textContent = t("vaultSearch.empty");
			resultsEl.appendChild(emptyEl);
			return;
		}

		if (this.hits.length === 0) {
			const noResEl = ownerDoc.createElement("div");
			noResEl.className = "ne-vault-search-empty";
			noResEl.textContent = t("vaultSearch.noResults");
			resultsEl.appendChild(noResEl);
			return;
		}

		const terms = extractQueryTerms(trimmed);

		for (let i = 0; i < this.hits.length; i += 1) {
			const hit = this.hits[i];
			if (!hit) {
				continue;
			}
			const itemBtn = ownerDoc.createElement("button");
			itemBtn.type = "button";
			itemBtn.className = "ne-vault-search-item";
			itemBtn.setAttribute("role", "option");
			itemBtn.setAttribute("data-hit-index", String(i));
			itemBtn.setAttribute("data-hit-path", hit.path);
			itemBtn.setAttribute("data-hit-subpath", hit.subpath);
			if (i === this.selectedIndex) {
				itemBtn.classList.add("is-selected");
				itemBtn.setAttribute("aria-selected", "true");
			} else {
				itemBtn.setAttribute("aria-selected", "false");
			}

			const topRow = ownerDoc.createElement("div");
			topRow.className = "ne-vault-search-item-header";

			const formatBadge = ownerDoc.createElement("span");
			formatBadge.className = "ne-office-badge ne-vault-search-format-badge";
			formatBadge.textContent = getFormatBadgeLabel(hit.path);
			topRow.appendChild(formatBadge);

			const titleEl = ownerDoc.createElement("span");
			titleEl.className = "ne-vault-search-item-title";
			titleEl.textContent = hit.title;
			topRow.appendChild(titleEl);

			if (hit.locationLabel) {
				const locBadge = ownerDoc.createElement("span");
				locBadge.className = "ne-vault-search-location-badge";
				locBadge.textContent = hit.locationLabel;
				topRow.appendChild(locBadge);
			}

			itemBtn.appendChild(topRow);

			const pathEl = ownerDoc.createElement("div");
			pathEl.className = "ne-vault-search-item-path";
			pathEl.textContent = hit.path;
			itemBtn.appendChild(pathEl);

			if (hit.snippet) {
				const snippetEl = ownerDoc.createElement("div");
				snippetEl.className = "ne-vault-search-item-snippet";
				appendHighlightedSnippet(snippetEl, hit.snippet, terms);
				itemBtn.appendChild(snippetEl);
			}

			itemBtn.addEventListener("mouseenter", () => {
				this.setSelectedIndex(i);
			});
			itemBtn.addEventListener("click", (evt: MouseEvent) => {
				evt.preventDefault();
				void this.openHit(hit, evt.ctrlKey || evt.metaKey);
			});

			resultsEl.appendChild(itemBtn);
		}
	}

	async openHit(hit: SearchIndexHit, newLeaf = false): Promise<void> {
		const subpath = hit.subpath.trim();
		const normalizedSubpath =
			subpath.length > 0 ? (subpath.startsWith("#") ? subpath : `#${subpath}`) : "";
		const linkTarget = `${hit.path}${normalizedSubpath}`;
		this.close();
		await this.app.workspace.openLinkText(linkTarget, "", newLeaf);
	}
}
