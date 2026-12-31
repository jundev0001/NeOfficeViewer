import type { App, TFile } from "obsidian";
import { isOfficeExtension, type IndexedDocumentRecord, type OfficeExtension } from "../contracts/types";
import type { AdapterRegistry } from "../registry/adapter-registry";
import {
	DEFAULT_MAX_INDEX_FILE_SIZE_MB,
	getEnabledExtensions,
	resolveMaxIndexFileSizeBytes,
	type NeOfficeViewerSettings,
} from "../settings";
import type { NeOfficeCacheStore } from "../storage/indexeddb-cache";

export const DEFAULT_INDEX_MAX_FILE_BYTES = DEFAULT_MAX_INDEX_FILE_SIZE_MB * 1024 * 1024;

interface SchedulerHost {
	scheduler?: {
		yield?: () => Promise<void>;
	};
}

export function yieldToMainThread(): Promise<void> {
	const host = typeof window !== "undefined" ? (window as Window & SchedulerHost) : undefined;
	const sched = host?.scheduler;
	if (typeof sched?.yield === "function") {
		return sched.yield();
	}
	return new Promise<void>((resolve) => {
		if (typeof window !== "undefined" && typeof window.setTimeout === "function") {
			window.setTimeout(resolve, 0);
		} else {
			resolve();
		}
	});
}

export interface VaultIndexerHost {
	readonly app: App;
	readonly registry: AdapterRegistry;
	readonly cache: NeOfficeCacheStore;
	readonly settings: NeOfficeViewerSettings;
}
export interface VaultIndexProgress {
	done: number;
	total: number;
	indexedCount: number;
	currentPath?: string;
}
export interface VaultIndexSyncSummary {
	totalFiles: number;
	indexedCount: number;
	skippedCachedCount: number;
	skippedFailedCount: number;
	skippedOversizedCount?: number;
	removedCount: number;
}
export interface VaultIndexSyncOptions {
	onProgress?: (progress: VaultIndexProgress) => void;
	forceReindex?: boolean;
	yieldBetweenFiles?: boolean;
	maxFileSizeBytes?: number;
}

const fileSig = (mtime: number, size: number): string => `${mtime}::${size}`;

export class VaultOfficeIndexer {
	private readonly skippedSignatures = new Map<string, string>();
	private readonly skippedOversizedLimits = new Map<string, { sig: string; limit: number }>();
	private activeSync: Promise<VaultIndexSyncSummary> | null = null;
	private disposed = false;

	constructor(private readonly host: VaultIndexerHost) {}

	isSyncing(): boolean {
		return this.activeSync !== null;
	}

	async syncVaultIndex(options: VaultIndexSyncOptions = {}): Promise<VaultIndexSyncSummary> {
		if (this.disposed) {
			return {
				totalFiles: 0,
				indexedCount: 0,
				skippedCachedCount: 0,
				skippedFailedCount: 0,
				skippedOversizedCount: 0,
				removedCount: 0,
			};
		}
		if (this.activeSync && !options.forceReindex) return this.activeSync;
		if (this.activeSync) await this.activeSync;

		const run = this.performSync(options).finally(() => {
			if (this.activeSync === run) this.activeSync = null;
		});
		this.activeSync = run;
		return run;
	}

	private async performSync(options: VaultIndexSyncOptions): Promise<VaultIndexSyncSummary> {
		const enabled = new Set(getEnabledExtensions(this.host.settings));
		const supported: Array<{ file: TFile; extension: OfficeExtension }> = [];
		const supportedPaths = new Set<string>();

		for (const file of this.host.app.vault.getFiles()) {
			const ext = file.extension.toLowerCase();
			if (!isOfficeExtension(ext) || !enabled.has(ext) || !this.host.registry.getAdapterForExtension(ext)?.extractIndexData) {
				continue;
			}
			supported.push({ file, extension: ext });
			supportedPaths.add(file.path);
		}

		const existingByPath = new Map<string, IndexedDocumentRecord>();
		let removedCount = 0;
		for (const rec of await this.host.cache.listIndexRecords()) {
			if (!supportedPaths.has(rec.path)) {
				await this.host.cache.deleteIndexRecord(rec.path);
				this.skippedSignatures.delete(rec.path);
				this.skippedOversizedLimits.delete(rec.path);
				removedCount += 1;
			} else {
				existingByPath.set(rec.path, rec);
			}
		}
		if (options.forceReindex) {
			this.skippedSignatures.clear();
			this.skippedOversizedLimits.clear();
		}

		const rawMaxFileSize = options.maxFileSizeBytes;
		const maxFileSizeBytes =
			rawMaxFileSize !== undefined && !Number.isNaN(rawMaxFileSize)
				? Math.max(0, rawMaxFileSize)
				: resolveMaxIndexFileSizeBytes(this.host.settings);

		const pending: Array<{ file: TFile; extension: OfficeExtension }> = [];
		let skippedCachedCount = 0;
		for (const entry of supported) {
			const mtime = entry.file.stat?.mtime ?? 0;
			const size = entry.file.stat?.size ?? 0;
			const sig = fileSig(mtime, size);
			const existing = existingByPath.get(entry.file.path);
			const oversizedSkip = this.skippedOversizedLimits.get(entry.file.path);
			const stillSkippedOversized =
				oversizedSkip !== undefined && oversizedSkip.sig === sig && maxFileSizeBytes <= oversizedSkip.limit;
			if (
				!options.forceReindex &&
				((existing && existing.mtime === mtime && existing.size === size) ||
					this.skippedSignatures.get(entry.file.path) === sig ||
					stillSkippedOversized)
			) {
				skippedCachedCount += 1;
				continue;
			}
			pending.push(entry);
		}

		let indexedCount = 0;
		let skippedFailedCount = 0;
		let skippedOversizedCount = 0;
		const shouldYield = options.yieldBetweenFiles ?? true;
		if (pending.length > 0) options.onProgress?.({ done: 0, total: pending.length, indexedCount: 0 });

		for (let i = 0; i < pending.length && !this.disposed; i += 1) {
			const entry = pending[i];
			if (!entry) continue;
			const { file, extension } = entry;
			const mtime = file.stat?.mtime ?? 0;
			const size = file.stat?.size ?? 0;
			const adapter = this.host.registry.getAdapterForExtension(extension);

			const purgeExistingRecord = async (): Promise<void> => {
				if (existingByPath.has(file.path)) {
					await this.host.cache.deleteIndexRecord(file.path);
					existingByPath.delete(file.path);
					removedCount += 1;
				}
			};

			if (size > maxFileSizeBytes) {
				await purgeExistingRecord();
				if (this.disposed) break;
				this.skippedSignatures.delete(file.path);
				this.skippedOversizedLimits.set(file.path, { sig: fileSig(mtime, size), limit: maxFileSizeBytes });
				skippedOversizedCount += 1;
				options.onProgress?.({ done: i + 1, total: pending.length, indexedCount, currentPath: file.path });
				if (shouldYield && i + 1 < pending.length) {
					await yieldToMainThread();
					if (this.disposed) break;
				}
				continue;
			}

			const markFailed = async (): Promise<void> => {
				await purgeExistingRecord();
				if (this.disposed) return;
				this.skippedOversizedLimits.delete(file.path);
				this.skippedSignatures.set(file.path, fileSig(mtime, size));
				skippedFailedCount += 1;
			};

			if (adapter?.extractIndexData) {
				try {
					const data = await this.host.app.vault.readBinary(file);
					if (this.disposed) break;
					if (shouldYield) {
						await yieldToMainThread();
						if (this.disposed) break;
					}
					const record = await adapter.extractIndexData(data, file.path, extension, mtime, size);
					if (this.disposed) break;
					if (record) {
						await this.host.cache.putIndexRecord(record);
						this.skippedSignatures.delete(file.path);
						this.skippedOversizedLimits.delete(file.path);
						indexedCount += 1;
						if (this.disposed) break;
					} else {
						await markFailed();
						if (this.disposed) break;
					}
				} catch {
					if (this.disposed) break;
					await markFailed();
					if (this.disposed) break;
				}
			}

			options.onProgress?.({ done: i + 1, total: pending.length, indexedCount, currentPath: file.path });
			if (shouldYield && i + 1 < pending.length) {
				await yieldToMainThread();
				if (this.disposed) break;
			}
		}

		return {
			totalFiles: supported.length,
			indexedCount,
			skippedCachedCount,
			skippedFailedCount,
			skippedOversizedCount,
			removedCount,
		};
	}

	async handleFileDeleted(path: string): Promise<void> {
		this.skippedSignatures.delete(path);
		this.skippedOversizedLimits.delete(path);
		await this.host.cache.deleteIndexRecord(path);
		await this.host.cache.deleteParsedByPath(path);
		await this.host.cache.deleteDocState(path);
	}

	async handleFileRenamed(oldPath: string, file: TFile): Promise<void> {
		this.skippedSignatures.delete(oldPath);
		this.skippedSignatures.delete(file.path);
		this.skippedOversizedLimits.delete(oldPath);
		this.skippedOversizedLimits.delete(file.path);
		await this.host.cache.deleteIndexRecord(oldPath);
		await this.host.cache.deleteParsedByPath(oldPath);
		await this.host.cache.deleteDocState(oldPath);
	}

	handleFileChanged(file: TFile): void {
		this.skippedSignatures.delete(file.path);
		this.skippedOversizedLimits.delete(file.path);
	}

	clearSkippedCache(): void {
		this.skippedSignatures.clear();
		this.skippedOversizedLimits.clear();
	}

	dispose(): void {
		this.disposed = true;
		this.skippedSignatures.clear();
		this.skippedOversizedLimits.clear();
	}
}
