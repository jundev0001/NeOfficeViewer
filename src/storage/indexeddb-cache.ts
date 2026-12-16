import type {
	IndexedDocumentRecord,
	SearchIndexHit,
} from "../contracts/types";

const DB_NAME_PREFIX = "ne-office-viewer";
const DB_VERSION = 1;
const STORE_PARSED_CACHE = "parsed_cache";
const STORE_SEARCH_INDEX = "search_index";

export const DEFAULT_MAX_CACHE_ENTRIES = 100;
export const DEFAULT_MAX_CACHE_BYTES = 50 * 1024 * 1024;

export interface ParsedCacheEntry<T = unknown> {
	key: string;
	path: string;
	mtime: number;
	size: number;
	byteLength: number;
	createdAt: number;
	accessedAt: number;
	payload: T;
}

export interface CacheStats {
	count: number;
	totalBytes: number;
}

export interface NeOfficeCacheStoreOptions {
	vaultId?: string;
	maxEntries?: number;
	maxTotalBytes?: number;
	forceMemory?: boolean;
}

export function buildParsedCacheKey(path: string, mtime: number, size: number): string {
	return `${path}::${mtime}::${size}`;
}

function estimatePayloadBytes(payload: unknown): number {
	if (payload instanceof ArrayBuffer) {
		return payload.byteLength;
	}
	if (ArrayBuffer.isView(payload)) {
		return payload.byteLength;
	}
	if (typeof payload === "string") {
		return payload.length * 2;
	}
	try {
		const serialized = JSON.stringify(payload);
		return serialized ? serialized.length * 2 : 64;
	} catch {
		return 1024;
	}
}

function tokenizeQuery(query: string): string[] {
	const cleaned = query.trim().toLowerCase();
	if (!cleaned) {
		return [];
	}
	const parts = cleaned.split(/\s+/).filter((token) => token.length > 0);
	return Array.from(new Set(parts));
}

function countOccurrences(haystack: string, needle: string): number {
	if (!needle) {
		return 0;
	}
	let count = 0;
	let pos = 0;
	while (true) {
		const found = haystack.indexOf(needle, pos);
		if (found < 0) {
			break;
		}
		count += 1;
		pos = found + needle.length;
	}
	return count;
}

function buildSnippet(text: string, terms: string[], maxLength = 150): string {
	const collapsed = text.replace(/\s+/g, " ").trim();
	if (!collapsed) {
		return "";
	}
	const lower = collapsed.toLowerCase();
	let firstIndex = -1;
	for (const term of terms) {
		const idx = lower.indexOf(term);
		if (idx >= 0 && (firstIndex < 0 || idx < firstIndex)) {
			firstIndex = idx;
		}
	}
	if (firstIndex < 0 || collapsed.length <= maxLength) {
		return collapsed.length <= maxLength
			? collapsed
			: `${collapsed.slice(0, maxLength - 1)}…`;
	}
	const contextBefore = Math.floor(maxLength * 0.35);
	const start = Math.max(0, firstIndex - contextBefore);
	const end = Math.min(collapsed.length, start + maxLength);
	const prefix = start > 0 ? "…" : "";
	const suffix = end < collapsed.length ? "…" : "";
	return `${prefix}${collapsed.slice(start, end).trim()}${suffix}`;
}

function getAvailableIndexedDB(): IDBFactory | null {
	try {
		if (typeof window !== "undefined" && window.indexedDB) {
			return window.indexedDB;
		}
	} catch {
		return null;
	}
	return null;
}

function idbRequestToPromise<T>(request: IDBRequest<T>): Promise<T> {
	return new Promise<T>((resolve, reject) => {
		request.onsuccess = () => resolve(request.result);
		request.onerror = () => reject(request.error ?? new Error("IndexedDB request failed."));
	});
}

function idbTransactionComplete(tx: IDBTransaction): Promise<void> {
	return new Promise<void>((resolve, reject) => {
		tx.oncomplete = () => resolve();
		tx.onerror = () => reject(tx.error ?? new Error("IndexedDB transaction failed."));
		tx.onabort = () => reject(tx.error ?? new Error("IndexedDB transaction aborted."));
	});
}

/**
 * Vault-scoped IndexedDB cache and search index store.
 * Falls back transparently to in-memory Maps when IndexedDB is unavailable (e.g. JSDOM tests).
 * Never writes cache files into the user's Obsidian vault.
 */
export class NeOfficeCacheStore {
	readonly dbName: string;
	private readonly maxEntries: number;
	private readonly maxTotalBytes: number;
	private readonly forceMemory: boolean;

	private dbPromise: Promise<IDBDatabase | null> | null = null;
	private dbInstance: IDBDatabase | null = null;

	private readonly memoryParsed = new Map<string, ParsedCacheEntry>();
	private readonly memorySearch = new Map<string, IndexedDocumentRecord>();
	private clockSequence = 0;

	constructor(options: NeOfficeCacheStoreOptions = {}) {
		const rawVaultId = (options.vaultId ?? "default").trim() || "default";
		const safeVaultId = rawVaultId.replace(/[^a-zA-Z0-9._-]/g, "_");
		this.dbName = `${DB_NAME_PREFIX}:${safeVaultId}`;
		this.maxEntries = Math.max(1, options.maxEntries ?? DEFAULT_MAX_CACHE_ENTRIES);
		this.maxTotalBytes = Math.max(1024, options.maxTotalBytes ?? DEFAULT_MAX_CACHE_BYTES);
		this.forceMemory = options.forceMemory ?? false;
	}

	private nextTimestamp(): number {
		const now = Date.now();
		this.clockSequence = now > this.clockSequence ? now : this.clockSequence + 1;
		return this.clockSequence;
	}

	private async openDatabase(): Promise<IDBDatabase | null> {
		if (this.forceMemory) {
			return null;
		}
		if (this.dbInstance) {
			return this.dbInstance;
		}
		if (this.dbPromise) {
			return this.dbPromise;
		}

		const idb = getAvailableIndexedDB();
		if (!idb) {
			return null;
		}

		this.dbPromise = new Promise<IDBDatabase | null>((resolve) => {
			try {
				const request = idb.open(this.dbName, DB_VERSION);
				request.onupgradeneeded = () => {
					const db = request.result;
					if (!db.objectStoreNames.contains(STORE_PARSED_CACHE)) {
						const parsedStore = db.createObjectStore(STORE_PARSED_CACHE, { keyPath: "key" });
						parsedStore.createIndex("by_accessedAt", "accessedAt", { unique: false });
						parsedStore.createIndex("by_path", "path", { unique: false });
					}
					if (!db.objectStoreNames.contains(STORE_SEARCH_INDEX)) {
						db.createObjectStore(STORE_SEARCH_INDEX, { keyPath: "path" });
					}
				};
				request.onsuccess = () => {
					this.dbInstance = request.result;
					this.dbInstance.onversionchange = () => {
						this.dbInstance?.close();
						this.dbInstance = null;
						this.dbPromise = null;
					};
					resolve(this.dbInstance);
				};
				request.onerror = () => {
					this.dbPromise = null;
					resolve(null);
				};
			} catch {
				this.dbPromise = null;
				resolve(null);
			}
		});

		return this.dbPromise;
	}

	async getParsed<T>(path: string, mtime: number, size: number): Promise<T | null> {
		const key = buildParsedCacheKey(path, mtime, size);
		const db = await this.openDatabase();
		if (!db) {
			const entry = this.memoryParsed.get(key);
			if (!entry) {
				return null;
			}
			entry.accessedAt = this.nextTimestamp();
			return entry.payload as T;
		}

		const tx = db.transaction(STORE_PARSED_CACHE, "readwrite");
		const store = tx.objectStore(STORE_PARSED_CACHE);
		const entry = (await idbRequestToPromise(store.get(key))) as ParsedCacheEntry<T> | undefined;
		if (!entry) {
			await idbTransactionComplete(tx);
			return null;
		}
		const updated: ParsedCacheEntry<T> = {
			...entry,
			accessedAt: this.nextTimestamp(),
		};
		store.put(updated);
		await idbTransactionComplete(tx);
		return entry.payload;
	}

	async setParsed<T>(
		path: string,
		mtime: number,
		size: number,
		payload: T,
		byteLength?: number
	): Promise<void> {
		const key = buildParsedCacheKey(path, mtime, size);
		const timestamp = this.nextTimestamp();
		const entry: ParsedCacheEntry<T> = {
			key,
			path,
			mtime,
			size,
			byteLength: Math.max(1, byteLength ?? estimatePayloadBytes(payload)),
			createdAt: timestamp,
			accessedAt: timestamp,
			payload,
		};

		const db = await this.openDatabase();
		if (!db) {
			this.memoryParsed.set(key, entry);
			this.evictMemoryLru();
			return;
		}

		const tx = db.transaction(STORE_PARSED_CACHE, "readwrite");
		const store = tx.objectStore(STORE_PARSED_CACHE);
		store.put(entry);

		const allEntries = (await idbRequestToPromise(store.getAll())) as ParsedCacheEntry[];
		const keysToDelete = this.computeEvictionKeys(allEntries);
		for (const victimKey of keysToDelete) {
			store.delete(victimKey);
		}
		await idbTransactionComplete(tx);
	}

	private computeEvictionKeys(entries: ParsedCacheEntry[]): string[] {
		let totalBytes = 0;
		for (const item of entries) {
			totalBytes += item.byteLength;
		}
		if (entries.length <= this.maxEntries && totalBytes <= this.maxTotalBytes) {
			return [];
		}

		const sortedOldestFirst = [...entries].sort((a, b) => a.accessedAt - b.accessedAt);
		const victims: string[] = [];
		let remainingCount = entries.length;
		let remainingBytes = totalBytes;

		for (const item of sortedOldestFirst) {
			if (remainingCount <= this.maxEntries && remainingBytes <= this.maxTotalBytes) {
				break;
			}
			// Never evict the single newest item if it alone exceeds maxTotalBytes.
			if (remainingCount <= 1) {
				break;
			}
			victims.push(item.key);
			remainingCount -= 1;
			remainingBytes -= item.byteLength;
		}
		return victims;
	}

	private evictMemoryLru(): void {
		const victims = this.computeEvictionKeys(Array.from(this.memoryParsed.values()));
		for (const key of victims) {
			this.memoryParsed.delete(key);
		}
	}

	async deleteParsedByPath(path: string): Promise<void> {
		const db = await this.openDatabase();
		if (!db) {
			for (const [key, entry] of this.memoryParsed.entries()) {
				if (entry.path === path) {
					this.memoryParsed.delete(key);
				}
			}
			return;
		}

		const tx = db.transaction(STORE_PARSED_CACHE, "readwrite");
		const store = tx.objectStore(STORE_PARSED_CACHE);
		const index = store.index("by_path");
		const keys = await idbRequestToPromise<IDBValidKey[]>(index.getAllKeys(path));
		for (const key of keys) {
			store.delete(key);
		}
		await idbTransactionComplete(tx);
	}

	async getParsedStats(): Promise<CacheStats> {
		const db = await this.openDatabase();
		if (!db) {
			let totalBytes = 0;
			for (const entry of this.memoryParsed.values()) {
				totalBytes += entry.byteLength;
			}
			return { count: this.memoryParsed.size, totalBytes };
		}

		const tx = db.transaction(STORE_PARSED_CACHE, "readonly");
		const store = tx.objectStore(STORE_PARSED_CACHE);
		const entries = (await idbRequestToPromise(store.getAll())) as ParsedCacheEntry[];
		await idbTransactionComplete(tx);

		let totalBytes = 0;
		for (const entry of entries) {
			totalBytes += entry.byteLength;
		}
		return { count: entries.length, totalBytes };
	}

	async clearParsed(): Promise<void> {
		this.memoryParsed.clear();
		const db = await this.openDatabase();
		if (!db) {
			return;
		}
		const tx = db.transaction(STORE_PARSED_CACHE, "readwrite");
		tx.objectStore(STORE_PARSED_CACHE).clear();
		await idbTransactionComplete(tx);
	}

	async putIndexRecord(record: IndexedDocumentRecord): Promise<void> {
		const db = await this.openDatabase();
		if (!db) {
			this.memorySearch.set(record.path, record);
			return;
		}
		const tx = db.transaction(STORE_SEARCH_INDEX, "readwrite");
		tx.objectStore(STORE_SEARCH_INDEX).put(record);
		await idbTransactionComplete(tx);
	}

	async getIndexRecord(path: string): Promise<IndexedDocumentRecord | null> {
		const db = await this.openDatabase();
		if (!db) {
			return this.memorySearch.get(path) ?? null;
		}
		const tx = db.transaction(STORE_SEARCH_INDEX, "readonly");
		const result = (await idbRequestToPromise(
			tx.objectStore(STORE_SEARCH_INDEX).get(path)
		)) as IndexedDocumentRecord | undefined;
		await idbTransactionComplete(tx);
		return result ?? null;
	}

	async deleteIndexRecord(path: string): Promise<void> {
		const db = await this.openDatabase();
		if (!db) {
			this.memorySearch.delete(path);
			return;
		}
		const tx = db.transaction(STORE_SEARCH_INDEX, "readwrite");
		tx.objectStore(STORE_SEARCH_INDEX).delete(path);
		await idbTransactionComplete(tx);
	}

	async listIndexRecords(): Promise<IndexedDocumentRecord[]> {
		const db = await this.openDatabase();
		if (!db) {
			return Array.from(this.memorySearch.values());
		}
		const tx = db.transaction(STORE_SEARCH_INDEX, "readonly");
		const records = (await idbRequestToPromise(
			tx.objectStore(STORE_SEARCH_INDEX).getAll()
		)) as IndexedDocumentRecord[];
		await idbTransactionComplete(tx);
		return records;
	}

	async clearSearchIndex(): Promise<void> {
		this.memorySearch.clear();
		const db = await this.openDatabase();
		if (!db) {
			return;
		}
		const tx = db.transaction(STORE_SEARCH_INDEX, "readwrite");
		tx.objectStore(STORE_SEARCH_INDEX).clear();
		await idbTransactionComplete(tx);
	}

	async clearAll(): Promise<void> {
		await this.clearParsed();
		await this.clearSearchIndex();
	}

	/**
	 * Performs fast tokenized substring + BM25-lite search across all indexed document sections.
	 * Works seamlessly with both whitespace-delimited languages (English) and agglutinative scripts (Korean).
	 */
	async querySearchIndex(query: string, limit = 50): Promise<SearchIndexHit[]> {
		const terms = tokenizeQuery(query);
		if (terms.length === 0 || limit <= 0) {
			return [];
		}

		const records = await this.listIndexRecords();
		if (records.length === 0) {
			return [];
		}

		interface FlatSection {
			record: IndexedDocumentRecord;
			locationLabel: string;
			subpath: string;
			text: string;
			lowerText: string;
			lowerTitle: string;
			length: number;
		}

		const flatSections: FlatSection[] = [];
		let totalLength = 0;

		for (const record of records) {
			const lowerTitle = record.title.toLowerCase();
			if (record.sections.length === 0) {
				flatSections.push({
					record,
					locationLabel: record.title,
					subpath: "",
					text: record.title,
					lowerText: lowerTitle,
					lowerTitle,
					length: Math.max(1, lowerTitle.length),
				});
				totalLength += Math.max(1, lowerTitle.length);
				continue;
			}
			for (const section of record.sections) {
				const lowerText = section.text.toLowerCase();
				const length = Math.max(1, lowerText.length);
				flatSections.push({
					record,
					locationLabel: section.locationLabel,
					subpath: section.subpath,
					text: section.text,
					lowerText,
					lowerTitle,
					length,
				});
				totalLength += length;
			}
		}

		const totalDocs = flatSections.length;
		const avgLength = totalLength / Math.max(1, totalDocs);
		const normalizedPhrase = query.trim().toLowerCase();

		// Compute document frequency per query term for BM25-lite IDF weighting.
		const docFreq = new Map<string, number>();
		for (const term of terms) {
			let df = 0;
			for (const sec of flatSections) {
				if (sec.lowerText.includes(term) || sec.lowerTitle.includes(term)) {
					df += 1;
				}
			}
			docFreq.set(term, df);
		}

		const k1 = 1.2;
		const b = 0.75;
		const hits: SearchIndexHit[] = [];

		for (const sec of flatSections) {
			let score = 0;
			let matchedTerms = 0;

			for (const term of terms) {
				const bodyTf = countOccurrences(sec.lowerText, term);
				const titleTf = countOccurrences(sec.lowerTitle, term);
				const combinedTf = bodyTf + titleTf * 2.5;
				if (combinedTf <= 0) {
					continue;
				}
				matchedTerms += 1;
				const df = docFreq.get(term) ?? 0;
				const idf = Math.log(1 + (totalDocs - df + 0.5) / (df + 0.5));
				const tfNorm =
					(combinedTf * (k1 + 1)) /
					(combinedTf + k1 * (1 - b + b * (sec.length / avgLength)));
				score += idf * tfNorm;
			}

			if (matchedTerms === 0) {
				continue;
			}

			// Boost multi-term coverage and exact phrase hits.
			const coverageRatio = matchedTerms / terms.length;
			score *= 0.5 + 0.5 * coverageRatio;

			if (terms.length > 1 && sec.lowerText.includes(normalizedPhrase)) {
				score += 1.5;
			}
			if (sec.lowerTitle.includes(normalizedPhrase)) {
				score += 2.0;
			}

			hits.push({
				path: sec.record.path,
				title: sec.record.title,
				family: sec.record.family,
				locationLabel: sec.locationLabel,
				subpath: sec.subpath,
				snippet: buildSnippet(sec.text, terms),
				score: Number(score.toFixed(4)),
			});
		}

		hits.sort((a, bHit) => {
			if (bHit.score !== a.score) {
				return bHit.score - a.score;
			}
			const pathCmp = a.path.localeCompare(bHit.path);
			if (pathCmp !== 0) {
				return pathCmp;
			}
			return a.locationLabel.localeCompare(bHit.locationLabel);
		});

		return hits.slice(0, limit);
	}

	close(): void {
		if (this.dbInstance) {
			this.dbInstance.close();
			this.dbInstance = null;
		}
		this.dbPromise = null;
	}
}
