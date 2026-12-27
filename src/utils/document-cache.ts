/**
 * Bounded, reference-counted LRU cache for parsed Office documents.
 *
 * - Deduplicates concurrent loads (e.g. 10 inline embeds referencing the same PPTX/DOCX/XLSX).
 * - Never disposes an entry while any view or embed holds a live reference (`refCount > 0`).
 * - Evicts and disposes the least-recently-used idle entries when `maxIdleEntries` or `maxIdleBytes` is exceeded.
 * - Supports path-based invalidation (on vault modify/delete/rename) and full cleanup on unload.
 */

export interface CachedDocumentLease<T> {
	readonly value: T;
	readonly cacheHit: boolean;
	release: () => void;
}

export const DEFAULT_MAX_IDLE_BYTES = 96 * 1024 * 1024;

export interface SharedDocumentCacheOptions<T> {
	maxIdleEntries?: number;
	maxIdleBytes?: number;
	estimateBytes?: (value: T) => number;
	dispose?: (value: T) => void;
}

interface CacheEntry<T> {
	readonly key: string;
	readonly filePath: string;
	readonly value: T;
	readonly estimatedBytes: number;
	refCount: number;
	stale: boolean;
	lastReleasedAt: number;
}

interface CacheRegistryHandle {
	invalidateByPath: (filePath: string) => void;
	clear: () => void;
}

interface InflightRecord<T> {
	readonly filePath: string;
	readonly promise: Promise<T>;
	invalidated: boolean;
	staleEntry?: CacheEntry<T>;
}

const ALL_CACHES = new Set<CacheRegistryHandle>();

/**
 * Computes a fast, deterministic 64-bit FNV-1a content fingerprint (two 32-bit lanes)
 * plus exact byte length. Hashes all bytes up to 64 KiB and evenly-strided head/mid/tail
 * samples for larger buffers (<0.05 ms even on 40 MB decks).
 */
export function computeBufferFingerprint(input: ArrayBuffer | Uint8Array): string {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const len = bytes.byteLength;
	let h1 = 0x811c9dc5;
	let h2 = 0x9e3779b9;

	const mix = (b: number): void => {
		h1 ^= b;
		h1 = Math.imul(h1, 0x01000193) >>> 0;
		h2 ^= (b + 0x55) & 0xff;
		h2 = Math.imul(h2, 0x85ebca6b) >>> 0;
	};

	const mixRange = (start: number, end: number, step = 1): void => {
		for (let i = start; i < end; i += step) {
			mix(bytes[i] ?? 0);
		}
	};

	if (len <= 65_536) {
		mixRange(0, len, 1);
	} else {
		const edge = 8192;
		mixRange(0, edge, 1);
		const midStart = Math.max(edge, (len >>> 1) - 4096);
		mixRange(midStart, Math.min(len - edge, midStart + 8192), 1);
		mixRange(len - edge, len, 1);
		const stride = Math.max(1, Math.floor(len / 2048));
		mixRange(edge, len - edge, stride);
	}

	return `${len.toString(36)}:${h1.toString(36)}:${h2.toString(36)}`;
}

export function buildDocumentCacheKey(
	extension: string,
	filePath: string,
	data: ArrayBuffer | Uint8Array
): string {
	return `${extension.toLowerCase()}|${filePath}|${computeBufferFingerprint(data)}`;
}

export class SharedDocumentCache<T> {
	private readonly maxIdleEntries: number;
	private readonly maxIdleBytes: number;
	private readonly estimateBytesFn?: (value: T) => number;
	private readonly disposeFn?: (value: T) => void;
	private readonly entries = new Map<string, CacheEntry<T>>();
	private readonly inflight = new Map<string, InflightRecord<T>>();
	private readonly handle: CacheRegistryHandle;
	private seq = 0;

	constructor(options?: SharedDocumentCacheOptions<T>) {
		this.maxIdleEntries = Math.max(0, options?.maxIdleEntries ?? 3);
		const rawMaxBytes = options?.maxIdleBytes;
		this.maxIdleBytes =
			rawMaxBytes !== undefined && !Number.isNaN(rawMaxBytes)
				? Math.max(0, rawMaxBytes)
				: DEFAULT_MAX_IDLE_BYTES;
		this.estimateBytesFn = options?.estimateBytes;
		this.disposeFn = options?.dispose;
		this.handle = {
			invalidateByPath: (filePath: string) => this.invalidateByPath(filePath),
			clear: () => this.clear(),
		};
		ALL_CACHES.add(this.handle);
	}

	private resolveEstimatedBytes(value: T, estimatedBytes?: number): number {
		const computed = this.estimateBytesFn ? this.estimateBytesFn(value) : undefined;
		return Math.max(
			0,
			computed !== undefined && Number.isFinite(computed) ? Math.round(computed) : 0,
			estimatedBytes !== undefined && Number.isFinite(estimatedBytes) ? Math.round(estimatedBytes) : 0
		);
	}

	private safeDispose(value: T): void {
		try {
			this.disposeFn?.(value);
		} catch {
			/* ignore disposal errors */
		}
	}

	private evictIdleOverflow(): void {
		const idle: CacheEntry<T>[] = [];
		for (const entry of this.entries.values()) {
			if (entry.refCount <= 0) idle.push(entry);
		}
		idle.sort((a, b) => a.lastReleasedAt - b.lastReleasedAt);
		let idleBytes = idle.reduce((sum, entry) => sum + entry.estimatedBytes, 0);
		let idleCount = idle.length;
		if (idleCount <= this.maxIdleEntries && idleBytes <= this.maxIdleBytes) return;
		for (const victim of idle) {
			if (idleCount <= this.maxIdleEntries && idleBytes <= this.maxIdleBytes) break;
			this.entries.delete(victim.key);
			this.safeDispose(victim.value);
			idleCount -= 1;
			idleBytes -= victim.estimatedBytes;
		}
	}

	private createLease(entry: CacheEntry<T>, cacheHit: boolean): CachedDocumentLease<T> {
		entry.refCount += 1;
		let released = false;
		return {
			value: entry.value,
			cacheHit,
			release: () => {
				if (released) return;
				released = true;
				entry.refCount = Math.max(0, entry.refCount - 1);
				entry.lastReleasedAt = ++this.seq;
				if (entry.refCount === 0) {
					if (entry.stale) {
						if (this.entries.get(entry.key) === entry) {
							this.entries.delete(entry.key);
						}
						this.safeDispose(entry.value);
					} else if (this.maxIdleEntries === 0 || entry.estimatedBytes > this.maxIdleBytes) {
						if (this.entries.get(entry.key) === entry) {
							this.entries.delete(entry.key);
						}
						this.safeDispose(entry.value);
					} else {
						this.evictIdleOverflow();
					}
				}
			},
		};
	}

	/**
	 * Acquires a reference-counted lease for `key`.
	 * Pass `cacheable = false` (e.g. password-protected documents) to bypass the cache safely.
	 */
	async acquire(
		key: string,
		filePath: string,
		loader: () => Promise<T>,
		cacheable = true,
		estimatedBytes?: number
	): Promise<CachedDocumentLease<T>> {
		if (!cacheable) {
			const value = await loader();
			let released = false;
			return {
				value,
				cacheHit: false,
				release: () => {
					if (released) return;
					released = true;
					this.safeDispose(value);
				},
			};
		}

		const existing = this.entries.get(key);
		if (existing && !existing.stale) {
			return this.createLease(existing, true);
		}

		let pending = this.inflight.get(key);
		const joinedInflight = pending !== undefined && !pending.invalidated;
		if (!pending || pending.invalidated) {
			pending = { filePath, promise: loader(), invalidated: false };
			this.inflight.set(key, pending);
		}

		let value: T;
		try {
			value = await pending.promise;
		} catch (error) {
			if (this.inflight.get(key) === pending) {
				this.inflight.delete(key);
			}
			throw error;
		}
		if (this.inflight.get(key) === pending) {
			this.inflight.delete(key);
		}

		if (pending.invalidated) {
			if (!pending.staleEntry) {
				pending.staleEntry = {
					key,
					filePath,
					value,
					estimatedBytes: 0,
					refCount: 0,
					stale: true,
					lastReleasedAt: ++this.seq,
				};
			}
			return this.createLease(pending.staleEntry, false);
		}

		// Another concurrent waiter on the same in-flight promise may have registered the entry already.
		const raced = this.entries.get(key);
		if (raced && !raced.stale && raced.value === value) {
			return this.createLease(raced, true);
		}

		const entry: CacheEntry<T> = {
			key,
			filePath,
			value,
			estimatedBytes: this.resolveEstimatedBytes(value, estimatedBytes),
			refCount: 0,
			stale: false,
			lastReleasedAt: ++this.seq,
		};
		this.entries.set(key, entry);
		return this.createLease(entry, joinedInflight);
	}

	invalidateByPath(filePath: string): void {
		const norm = filePath.trim();
		if (!norm) return;
		for (const [key, rec] of Array.from(this.inflight.entries())) {
			if (rec.filePath === norm) {
				rec.invalidated = true;
				this.inflight.delete(key);
			}
		}
		for (const [key, entry] of Array.from(this.entries.entries())) {
			if (entry.filePath !== norm) continue;
			entry.stale = true;
			this.entries.delete(key);
			if (entry.refCount <= 0) {
				this.safeDispose(entry.value);
			}
		}
	}

	clear(): void {
		for (const rec of this.inflight.values()) {
			rec.invalidated = true;
		}
		this.inflight.clear();
		for (const [key, entry] of Array.from(this.entries.entries())) {
			entry.stale = true;
			this.entries.delete(key);
			if (entry.refCount <= 0) {
				this.safeDispose(entry.value);
			}
		}
	}

	get size(): number {
		return this.entries.size;
	}

	get idleBytes(): number {
		let total = 0;
		for (const entry of this.entries.values()) {
			if (entry.refCount <= 0) total += entry.estimatedBytes;
		}
		return total;
	}

	get totalBytes(): number {
		let total = 0;
		for (const entry of this.entries.values()) {
			total += entry.estimatedBytes;
		}
		return total;
	}
}

export function invalidateSharedDocumentCachesByPath(filePath: string): void {
	for (const cache of ALL_CACHES) {
		cache.invalidateByPath(filePath);
	}
}

export function clearAllSharedDocumentCaches(): void {
	for (const cache of ALL_CACHES) {
		cache.clear();
	}
}
