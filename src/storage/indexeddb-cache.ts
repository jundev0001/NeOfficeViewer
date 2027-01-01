import {
	normalizeExtension,
	type IndexedDocumentRecord,
	type OfficeFormatFamily,
	type SearchIndexHit,
	type ViewerThemeMode,
} from "../contracts/types";

const DB_NAME_PREFIX = "ne-office-viewer";
const DB_VERSION = 2;
const STORE_PARSED = "parsed_cache";
const STORE_SEARCH = "search_index";
const STORE_DOC_STATE = "doc_state";

export const DEFAULT_MAX_CACHE_ENTRIES = 100;
export const DEFAULT_MAX_CACHE_BYTES = 50 * 1024 * 1024;
export const DEFAULT_MAX_DOC_STATE_ENTRIES = 500;

export interface StoredDocumentState {
	path: string;
	subpath?: string;
	zoom?: number;
	themeMode?: ViewerThemeMode;
	updatedAt: number;
}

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
export interface CacheStats { count: number; totalBytes: number }
export interface NeOfficeCacheStoreOptions {
	vaultId?: string;
	maxEntries?: number;
	maxTotalBytes?: number;
	maxDocStateEntries?: number;
	forceMemory?: boolean;
}
export interface SearchQueryOptions {
	family?: OfficeFormatFamily | null;
}
export interface ParsedSearchQuery {
	terms: string[];
	phrases: string[];
	excludeTerms: string[];
	familyFilter: OfficeFormatFamily | null;
	extFilters: string[];
	pathFilters: string[];
}

const SEARCH_FAMILY_ALIASES: ReadonlyMap<string, OfficeFormatFamily> = new Map([
	["word", "word"],
	["docx", "word"],
	["docm", "word"],
	["dotx", "word"],
	["dotm", "word"],
	["doc", "word"],
	["rtf", "word"],
	["odt", "word"],
	["ppt", "ppt"],
	["powerpoint", "ppt"],
	["pptx", "ppt"],
	["pptm", "ppt"],
	["ppsx", "ppt"],
	["potx", "ppt"],
	["potm", "ppt"],
	["odp", "ppt"],
	["excel", "excel"],
	["xlsx", "excel"],
	["xlsm", "excel"],
	["xltx", "excel"],
	["xltm", "excel"],
	["xls", "excel"],
	["csv", "excel"],
	["tsv", "excel"],
	["ods", "excel"],
	["hwp", "hwp"],
	["hwpx", "hwp"],
	["hangul", "hwp"],
	["tiff", "tiff"],
	["tif", "tiff"],
]);

function isWhitespaceChar(ch: string): boolean {
	return (
		ch === " " ||
		ch === "\t" ||
		ch === "\n" ||
		ch === "\r" ||
		ch === "\f" ||
		ch === "\v" ||
		ch === "\u00a0" ||
		ch === "\u3000"
	);
}

function readQuotedSpan(input: string, startIndex: number): { value: string; nextIndex: number } {
	let i = startIndex + 1;
	let out = "";
	while (i < input.length) {
		const ch = input[i]!;
		if (ch === "\\" && i + 1 < input.length && input[i + 1] === '"') {
			out += '"';
			i += 2;
			continue;
		}
		if (ch === '"') {
			return { value: out, nextIndex: i + 1 };
		}
		out += ch;
		i += 1;
	}
	return { value: out, nextIndex: i };
}

function readUnquotedSpan(input: string, startIndex: number): { value: string; nextIndex: number } {
	let i = startIndex;
	while (i < input.length && !isWhitespaceChar(input[i]!)) {
		i += 1;
	}
	return { value: input.slice(startIndex, i), nextIndex: i };
}

export function parseSearchQuery(rawQuery: string): ParsedSearchQuery {
	const terms: string[] = [];
	const phrases: string[] = [];
	const excludeTerms: string[] = [];
	const extFilters: string[] = [];
	const pathFilters: string[] = [];
	let familyFilter: OfficeFormatFamily | null = null;

	const seenTerms = new Set<string>();
	const seenPhrases = new Set<string>();
	const seenExcludes = new Set<string>();
	const seenExts = new Set<string>();
	const seenPaths = new Set<string>();

	const pushUnique = (target: string[], seen: Set<string>, raw: string): void => {
		const val = raw.trim().toLowerCase();
		if (!val || seen.has(val)) return;
		seen.add(val);
		target.push(val);
	};

	let i = 0;
	const len = rawQuery.length;
	while (i < len) {
		while (i < len && isWhitespaceChar(rawQuery[i]!)) i += 1;
		if (i >= len) break;

		const ch = rawQuery[i]!;
		if (ch === '"') {
			const span = readQuotedSpan(rawQuery, i);
			i = span.nextIndex;
			pushUnique(phrases, seenPhrases, span.value);
			continue;
		}

		if (ch === "-") {
			const nextCh = i + 1 < len ? rawQuery[i + 1]! : "";
			if (!nextCh || isWhitespaceChar(nextCh)) {
				i += 1;
				continue;
			}
			if (nextCh === '"') {
				const span = readQuotedSpan(rawQuery, i + 1);
				i = span.nextIndex;
				pushUnique(excludeTerms, seenExcludes, span.value);
				continue;
			}
			const span = readUnquotedSpan(rawQuery, i + 1);
			i = span.nextIndex;
			pushUnique(excludeTerms, seenExcludes, span.value);
			continue;
		}

		const prefix5 = rawQuery.slice(i, i + 5).toLowerCase();
		const prefix4 = prefix5.slice(0, 4);
		let matchedOp: "type" | "ext" | "path" | null = null;
		if (prefix5 === "type:") matchedOp = "type";
		else if (prefix4 === "ext:") matchedOp = "ext";
		else if (prefix5 === "path:") matchedOp = "path";

		if (matchedOp) {
			const valStart = i + matchedOp.length + 1;
			let rawVal = "";
			if (valStart < len && rawQuery[valStart] === '"') {
				const span = readQuotedSpan(rawQuery, valStart);
				rawVal = span.value;
				i = span.nextIndex;
			} else {
				const span = readUnquotedSpan(rawQuery, valStart);
				rawVal = span.value;
				i = span.nextIndex;
			}
			if (matchedOp === "type") {
				const normalized = rawVal.trim().toLowerCase().replace(/^\.+/, "");
				const mapped = SEARCH_FAMILY_ALIASES.get(normalized);
				if (mapped) familyFilter = mapped;
			} else if (matchedOp === "ext") {
				const normalized = rawVal.trim().toLowerCase().replace(/^\.+/, "");
				pushUnique(extFilters, seenExts, normalized);
			} else {
				pushUnique(pathFilters, seenPaths, rawVal.replace(/\\/g, "/"));
			}
			continue;
		}

		const span = readUnquotedSpan(rawQuery, i);
		i = span.nextIndex;
		pushUnique(terms, seenTerms, span.value);
	}

	return { terms, phrases, excludeTerms, familyFilter, extFilters, pathFilters };
}

export const buildParsedCacheKey = (path: string, mtime: number, size: number): string => `${path}::${mtime}::${size}`;

function estimatePayloadBytes(payload: unknown): number {
	if (payload instanceof ArrayBuffer || ArrayBuffer.isView(payload)) return payload.byteLength;
	if (typeof payload === "string") return payload.length * 2;
	try { return (JSON.stringify(payload)?.length ?? 32) * 2; } catch { return 1024; }
}

function countOccurrences(haystack: string, needle: string): number {
	if (!needle) return 0;
	let count = 0;
	for (let pos = haystack.indexOf(needle); pos >= 0; pos = haystack.indexOf(needle, pos + needle.length)) count += 1;
	return count;
}

function buildSearchSnippet(text: string, terms: string[], maxLen = 150): string {
	const collapsed = text.replace(/\s+/g, " ").trim();
	if (!collapsed) return "";
	const lower = collapsed.toLowerCase();
	let first = -1;
	for (const t of terms) {
		const idx = lower.indexOf(t);
		if (idx >= 0 && (first < 0 || idx < first)) first = idx;
	}
	if (first < 0 || collapsed.length <= maxLen) return collapsed.length <= maxLen ? collapsed : `${collapsed.slice(0, maxLen - 1)}…`;
	const start = Math.max(0, first - Math.floor(maxLen * 0.35));
	const end = Math.min(collapsed.length, start + maxLen);
	return `${start > 0 ? "…" : ""}${collapsed.slice(start, end).trim()}${end < collapsed.length ? "…" : ""}`;
}

const idbReq = <T>(req: IDBRequest<T>): Promise<T> =>
	new Promise((res, rej) => { req.onsuccess = () => res(req.result); req.onerror = () => rej(req.error ?? new Error("IndexedDB request failed.")); });

const idbTxDone = (tx: IDBTransaction): Promise<void> =>
	new Promise((res, rej) => {
		tx.oncomplete = () => res();
		tx.onerror = () => rej(tx.error ?? new Error("IndexedDB transaction failed."));
		tx.onabort = () => rej(tx.error ?? new Error("IndexedDB transaction aborted."));
	});

export class NeOfficeCacheStore {
	readonly dbName: string;
	private readonly maxEntries: number;
	private readonly maxTotalBytes: number;
	private readonly maxDocStateEntries: number;
	private readonly forceMemory: boolean;
	private dbPromise: Promise<IDBDatabase | null> | null = null;
	private dbInstance: IDBDatabase | null = null;
	private readonly memoryParsed = new Map<string, ParsedCacheEntry>();
	private readonly memorySearch = new Map<string, IndexedDocumentRecord>();
	private readonly memoryDocState = new Map<string, StoredDocumentState>();
	private searchRecordsCache: IndexedDocumentRecord[] | null = null;
	private searchCacheVersion = 0;
	private clockSeq = 0;

	private invalidateSearchRecordsCache(): void {
		this.searchRecordsCache = null;
		this.searchCacheVersion += 1;
	}

	constructor(options: NeOfficeCacheStoreOptions = {}) {
		this.dbName = `${DB_NAME_PREFIX}:${((options.vaultId ?? "default").trim() || "default").replace(/[^a-zA-Z0-9._-]/g, "_")}`;
		this.maxEntries = Math.max(1, options.maxEntries ?? DEFAULT_MAX_CACHE_ENTRIES);
		this.maxTotalBytes = Math.max(1024, options.maxTotalBytes ?? DEFAULT_MAX_CACHE_BYTES);
		this.maxDocStateEntries = Math.max(1, options.maxDocStateEntries ?? DEFAULT_MAX_DOC_STATE_ENTRIES);
		this.forceMemory = options.forceMemory ?? false;
	}

	private nextTimestamp(): number {
		const now = Date.now();
		return (this.clockSeq = now > this.clockSeq ? now : this.clockSeq + 1);
	}

	private async openDatabase(): Promise<IDBDatabase | null> {
		if (this.forceMemory) return null;
		if (this.dbInstance) return this.dbInstance;
		if (this.dbPromise) return this.dbPromise;
		let idb: IDBFactory | null = null;
		try { idb = typeof window !== "undefined" && window.indexedDB ? window.indexedDB : null; } catch { return null; }
		if (!idb) return null;

		this.dbPromise = new Promise<IDBDatabase | null>((resolve) => {
			try {
				const req = idb.open(this.dbName, DB_VERSION);
				req.onupgradeneeded = () => {
					const db = req.result;
					if (!db.objectStoreNames.contains(STORE_PARSED)) {
						const store = db.createObjectStore(STORE_PARSED, { keyPath: "key" });
						store.createIndex("by_accessedAt", "accessedAt", { unique: false });
						store.createIndex("by_path", "path", { unique: false });
					}
					if (!db.objectStoreNames.contains(STORE_SEARCH)) db.createObjectStore(STORE_SEARCH, { keyPath: "path" });
					if (!db.objectStoreNames.contains(STORE_DOC_STATE)) db.createObjectStore(STORE_DOC_STATE, { keyPath: "path" });
				};
				req.onsuccess = () => {
					this.dbInstance = req.result;
					this.dbInstance.onversionchange = () => {
						this.invalidateSearchRecordsCache();
						this.dbInstance?.close();
						this.dbInstance = this.dbPromise = null;
					};
					resolve(this.dbInstance);
				};
				req.onerror = () => { this.dbPromise = null; resolve(null); };
			} catch { this.dbPromise = null; resolve(null); }
		});
		return this.dbPromise;
	}

	private async runTx<T>(db: IDBDatabase, storeName: string, mode: IDBTransactionMode, fn: (store: IDBObjectStore) => Promise<T> | T): Promise<T> {
		const tx = db.transaction(storeName, mode);
		const result = await fn(tx.objectStore(storeName));
		await idbTxDone(tx);
		return result;
	}

	private computeEvictionKeys(entries: ParsedCacheEntry[]): string[] {
		let totalBytes = entries.reduce((sum, e) => sum + e.byteLength, 0);
		if (entries.length <= this.maxEntries && totalBytes <= this.maxTotalBytes) return [];
		const victims: string[] = [];
		let remaining = entries.length;
		for (const item of [...entries].sort((a, b) => a.accessedAt - b.accessedAt)) {
			if ((remaining <= this.maxEntries && totalBytes <= this.maxTotalBytes) || remaining <= 1) break;
			victims.push(item.key);
			remaining -= 1;
			totalBytes -= item.byteLength;
		}
		return victims;
	}

	async getParsed<T>(path: string, mtime: number, size: number): Promise<T | null> {
		const key = buildParsedCacheKey(path, mtime, size);
		const db = await this.openDatabase();
		if (!db) {
			const entry = this.memoryParsed.get(key);
			if (!entry) return null;
			entry.accessedAt = this.nextTimestamp();
			return entry.payload as T;
		}
		return this.runTx(db, STORE_PARSED, "readwrite", async (store) => {
			const entry = (await idbReq(store.get(key))) as ParsedCacheEntry<T> | undefined;
			if (!entry) return null;
			store.put({ ...entry, accessedAt: this.nextTimestamp() });
			return entry.payload;
		});
	}

	async setParsed<T>(path: string, mtime: number, size: number, payload: T, byteLength?: number): Promise<void> {
		const key = buildParsedCacheKey(path, mtime, size);
		const ts = this.nextTimestamp();
		const entry: ParsedCacheEntry<T> = { key, path, mtime, size, byteLength: Math.max(1, byteLength ?? estimatePayloadBytes(payload)), createdAt: ts, accessedAt: ts, payload };
		const db = await this.openDatabase();
		if (!db) {
			this.memoryParsed.set(key, entry);
			for (const v of this.computeEvictionKeys(Array.from(this.memoryParsed.values()))) this.memoryParsed.delete(v);
			return;
		}
		await this.runTx(db, STORE_PARSED, "readwrite", async (store) => {
			store.put(entry);
			for (const v of this.computeEvictionKeys((await idbReq(store.getAll())) as ParsedCacheEntry[])) store.delete(v);
		});
	}

	async deleteParsedByPath(path: string): Promise<void> {
		const db = await this.openDatabase();
		if (!db) { for (const [k, e] of this.memoryParsed) if (e.path === path) this.memoryParsed.delete(k); return; }
		await this.runTx(db, STORE_PARSED, "readwrite", async (store) => {
			for (const k of await idbReq<IDBValidKey[]>(store.index("by_path").getAllKeys(path))) store.delete(k);
		});
	}

	async getParsedStats(): Promise<CacheStats> {
		const db = await this.openDatabase();
		const entries = db ? await this.runTx(db, STORE_PARSED, "readonly", (s) => idbReq(s.getAll()) as Promise<ParsedCacheEntry[]>) : Array.from(this.memoryParsed.values());
		return { count: entries.length, totalBytes: entries.reduce((sum, e) => sum + e.byteLength, 0) };
	}

	async clearParsed(): Promise<void> {
		this.memoryParsed.clear();
		const db = await this.openDatabase();
		if (db) await this.runTx(db, STORE_PARSED, "readwrite", (s) => { s.clear(); });
	}
	async putIndexRecord(record: IndexedDocumentRecord): Promise<void> {
		this.invalidateSearchRecordsCache();
		const db = await this.openDatabase();
		if (!db) {
			this.memorySearch.set(record.path, record);
			return;
		}
		await this.runTx(db, STORE_SEARCH, "readwrite", (s) => { s.put(record); });
		this.invalidateSearchRecordsCache();
	}
	async getIndexRecord(path: string): Promise<IndexedDocumentRecord | null> {
		const db = await this.openDatabase();
		if (!db) return this.memorySearch.get(path) ?? null;
		return (await this.runTx(db, STORE_SEARCH, "readonly", (s) => idbReq(s.get(path)) as Promise<IndexedDocumentRecord | undefined>)) ?? null;
	}
	async deleteIndexRecord(path: string): Promise<void> {
		this.invalidateSearchRecordsCache();
		const db = await this.openDatabase();
		if (!db) {
			this.memorySearch.delete(path);
			return;
		}
		await this.runTx(db, STORE_SEARCH, "readwrite", (s) => { s.delete(path); });
		this.invalidateSearchRecordsCache();
	}
	async listIndexRecords(): Promise<IndexedDocumentRecord[]> {
		if (this.searchRecordsCache !== null) {
			return [...this.searchRecordsCache];
		}
		const version = this.searchCacheVersion;
		const db = await this.openDatabase();
		if (!db) {
			const snapshot = Array.from(this.memorySearch.values());
			if (this.searchCacheVersion === version) {
				this.searchRecordsCache = snapshot;
			}
			return [...snapshot];
		}
		const records = await this.runTx(
			db,
			STORE_SEARCH,
			"readonly",
			(s) => idbReq(s.getAll()) as Promise<IndexedDocumentRecord[]>
		);
		if (this.searchCacheVersion === version) {
			this.searchRecordsCache = records;
		}
		return [...records];
	}
	async clearSearchIndex(): Promise<void> {
		this.invalidateSearchRecordsCache();
		this.memorySearch.clear();
		const db = await this.openDatabase();
		if (db) {
			await this.runTx(db, STORE_SEARCH, "readwrite", (s) => { s.clear(); });
			this.invalidateSearchRecordsCache();
		}
	}
	private computeDocStateEvictionPaths(entries: StoredDocumentState[]): string[] {
		if (entries.length <= this.maxDocStateEntries) return [];
		const excess = entries.length - this.maxDocStateEntries;
		return [...entries]
			.sort((a, b) => a.updatedAt - b.updatedAt)
			.slice(0, excess)
			.map((item) => item.path);
	}

	async getDocState(path: string): Promise<StoredDocumentState | null> {
		const db = await this.openDatabase();
		if (!db) {
			const entry = this.memoryDocState.get(path);
			return entry ? { ...entry } : null;
		}
		return (
			(await this.runTx(
				db,
				STORE_DOC_STATE,
				"readonly",
				(s) => idbReq(s.get(path)) as Promise<StoredDocumentState | undefined>
			)) ?? null
		);
	}

	async setDocState(state: Omit<StoredDocumentState, "updatedAt"> & { updatedAt?: number }): Promise<void> {
		const entry: StoredDocumentState = {
			path: state.path,
			...(state.subpath !== undefined ? { subpath: state.subpath } : {}),
			...(state.zoom !== undefined ? { zoom: state.zoom } : {}),
			...(state.themeMode !== undefined ? { themeMode: state.themeMode } : {}),
			updatedAt: state.updatedAt ?? this.nextTimestamp(),
		};
		const db = await this.openDatabase();
		if (!db) {
			this.memoryDocState.set(entry.path, entry);
			for (const victim of this.computeDocStateEvictionPaths(Array.from(this.memoryDocState.values()))) {
				this.memoryDocState.delete(victim);
			}
			return;
		}
		await this.runTx(db, STORE_DOC_STATE, "readwrite", async (store) => {
			store.put(entry);
			const all = (await idbReq(store.getAll())) as StoredDocumentState[];
			for (const victim of this.computeDocStateEvictionPaths(all)) {
				store.delete(victim);
			}
		});
	}

	async deleteDocState(path: string): Promise<void> {
		this.memoryDocState.delete(path);
		const db = await this.openDatabase();
		if (!db) return;
		await this.runTx(db, STORE_DOC_STATE, "readwrite", (s) => { s.delete(path); });
	}

	async clearDocStates(): Promise<void> {
		this.memoryDocState.clear();
		const db = await this.openDatabase();
		if (db) await this.runTx(db, STORE_DOC_STATE, "readwrite", (s) => { s.clear(); });
	}

	async clearAll(): Promise<void> {
		this.invalidateSearchRecordsCache();
		await this.clearParsed();
		await this.clearSearchIndex();
		await this.clearDocStates();
	}

	async querySearchIndex(query: string, limit = 50, options?: SearchQueryOptions): Promise<SearchIndexHit[]> {
		if (limit <= 0) return [];
		const parsed = parseSearchQuery(query);
		const optionFamily = options?.family ?? null;
		if (optionFamily && parsed.familyFilter && optionFamily !== parsed.familyFilter) {
			return [];
		}
		const effectiveFamily = optionFamily ?? parsed.familyFilter;
		const hasAnyFilter = Boolean(effectiveFamily || parsed.extFilters.length > 0 || parsed.pathFilters.length > 0);
		const hasTextCriteria = parsed.terms.length > 0 || parsed.phrases.length > 0;
		if (!hasTextCriteria && !hasAnyFilter) return [];

		const allRecords = await this.listIndexRecords();
		if (allRecords.length === 0) return [];

		const filteredRecords: IndexedDocumentRecord[] = [];
		for (const record of allRecords) {
			if (effectiveFamily && record.family !== effectiveFamily) continue;
			if (parsed.extFilters.length > 0) {
				const fileExt = normalizeExtension(record.path);
				if (!parsed.extFilters.includes(fileExt)) continue;
			}
			if (parsed.pathFilters.length > 0) {
				const lowerPath = record.path.replace(/\\/g, "/").toLowerCase();
				if (!parsed.pathFilters.every((pf) => lowerPath.includes(pf))) continue;
			}
			filteredRecords.push(record);
		}
		if (filteredRecords.length === 0) return [];

		if (!hasTextCriteria && hasAnyFilter) {
			const hits: SearchIndexHit[] = [];
			for (const record of filteredRecords) {
				const lowerTitle = record.title.toLowerCase();
				const sections =
					record.sections.length > 0
						? record.sections
						: [{ locationLabel: record.title, subpath: "", text: record.title }];
				for (const sec of sections) {
					const lowerText = sec.text.toLowerCase();
					if (parsed.excludeTerms.some((ex) => lowerText.includes(ex) || lowerTitle.includes(ex))) {
						continue;
					}
					hits.push({
						path: record.path,
						title: record.title,
						family: record.family,
						locationLabel: sec.locationLabel,
						subpath: sec.subpath,
						snippet: buildSearchSnippet(sec.text, []),
						score: 1,
					});
					break;
				}
			}
			hits.sort((a, b) => b.score - a.score || a.path.localeCompare(b.path) || a.locationLabel.localeCompare(b.locationLabel));
			return hits.slice(0, limit);
		}

		const flat: Array<{ record: IndexedDocumentRecord; locationLabel: string; subpath: string; text: string; lowerText: string; lowerTitle: string; length: number }> = [];
		let totalLen = 0;
		for (const record of filteredRecords) {
			const lowerTitle = record.title.toLowerCase();
			for (const sec of record.sections.length > 0 ? record.sections : [{ locationLabel: record.title, subpath: "", text: record.title }]) {
				const lowerText = sec.text.toLowerCase();
				const length = Math.max(1, lowerText.length);
				flat.push({ record, locationLabel: sec.locationLabel, subpath: sec.subpath, text: sec.text, lowerText, lowerTitle, length });
				totalLen += length;
			}
		}

		const scoringTerms = Array.from(new Set([...parsed.terms, ...parsed.phrases]));
		const totalDocs = flat.length;
		const avgLen = totalLen / Math.max(1, totalDocs);
		const joinedTerms = parsed.terms.join(" ");
		const docFreq = new Map<string, number>(
			scoringTerms.map((term) => [term, flat.reduce((n, s) => n + (s.lowerText.includes(term) || s.lowerTitle.includes(term) ? 1 : 0), 0)])
		);

		const hits: SearchIndexHit[] = [];
		for (const sec of flat) {
			if (parsed.excludeTerms.some((ex) => sec.lowerText.includes(ex) || sec.lowerTitle.includes(ex))) {
				continue;
			}
			if (parsed.phrases.some((ph) => !sec.lowerText.includes(ph) && !sec.lowerTitle.includes(ph))) {
				continue;
			}
			let score = 0;
			let matched = 0;
			for (const term of scoringTerms) {
				const tf = countOccurrences(sec.lowerText, term) + countOccurrences(sec.lowerTitle, term) * 2.5;
				if (tf <= 0) continue;
				matched += 1;
				const df = docFreq.get(term) ?? 0;
				score += Math.log(1 + (totalDocs - df + 0.5) / (df + 0.5)) * ((tf * 2.2) / (tf + 1.2 * (0.25 + 0.75 * (sec.length / avgLen))));
			}
			if (matched === 0) continue;
			score *= 0.5 + 0.5 * (matched / scoringTerms.length);
			if (parsed.terms.length > 0) {
				if (parsed.terms.length > 1 && sec.lowerText.includes(joinedTerms)) score += 1.5;
				if (sec.lowerTitle.includes(joinedTerms)) score += 2.0;
			}
			for (const ph of parsed.phrases) {
				if (sec.lowerText.includes(ph)) score += 1.5;
				if (sec.lowerTitle.includes(ph)) score += 2.0;
			}
			hits.push({
				path: sec.record.path,
				title: sec.record.title,
				family: sec.record.family,
				locationLabel: sec.locationLabel,
				subpath: sec.subpath,
				snippet: buildSearchSnippet(sec.text, scoringTerms),
				score: Number(score.toFixed(4)),
			});
		}
		hits.sort((a, b) => b.score - a.score || a.path.localeCompare(b.path) || a.locationLabel.localeCompare(b.locationLabel));
		return hits.slice(0, limit);
	}

	close(): void {
		this.invalidateSearchRecordsCache();
		this.dbInstance?.close();
		this.dbInstance = this.dbPromise = null;
	}
}
