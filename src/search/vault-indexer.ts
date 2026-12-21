import type { App, TFile } from "obsidian";
import {
	isOfficeExtension,
	type IndexedDocumentRecord,
	type OfficeExtension,
} from "../contracts/types";
import type { AdapterRegistry } from "../registry/adapter-registry";
import { getEnabledExtensions, type NeOfficeViewerSettings } from "../settings";
import type { NeOfficeCacheStore } from "../storage/indexeddb-cache";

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
	removedCount: number;
}

export interface VaultIndexSyncOptions {
	onProgress?: (progress: VaultIndexProgress) => void;
	forceReindex?: boolean;
	yieldBetweenFiles?: boolean;
}

function fileSignature(mtime: number, size: number): string {
	return `${mtime}::${size}`;
}

function yieldToEventLoop(): Promise<void> {
	return new Promise<void>((resolve) => {
		window.setTimeout(resolve, 0);
	});
}

/**
 * Incremental vault-wide Office & Hangul indexer backed purely by IndexedDB (`NeOfficeCacheStore`).
 * Never writes cache or index files into the user's Obsidian vault.
 */
export class VaultOfficeIndexer {
	private readonly host: VaultIndexerHost;
	private readonly skippedSignatures = new Map<string, string>();
	private activeSync: Promise<VaultIndexSyncSummary> | null = null;
	private disposed = false;

	constructor(host: VaultIndexerHost) {
		this.host = host;
	}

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
				removedCount: 0,
			};
		}

		if (this.activeSync && !options.forceReindex) {
			return this.activeSync;
		}
		if (this.activeSync && options.forceReindex) {
			await this.activeSync;
		}

		const run = this.performSync(options).finally(() => {
			if (this.activeSync === run) {
				this.activeSync = null;
			}
		});
		this.activeSync = run;
		return run;
	}

	private async performSync(options: VaultIndexSyncOptions): Promise<VaultIndexSyncSummary> {
		const enabledExtensions = new Set(getEnabledExtensions(this.host.settings));
		const allFiles = this.host.app.vault.getFiles();

		const supportedFiles: Array<{ file: TFile; extension: OfficeExtension }> = [];
		const currentSupportedPaths = new Set<string>();

		for (const file of allFiles) {
			const ext = file.extension.toLowerCase();
			if (!isOfficeExtension(ext) || !enabledExtensions.has(ext)) {
				continue;
			}
			const adapter = this.host.registry.getAdapterForExtension(ext);
			if (!adapter?.extractIndexData) {
				continue;
			}
			supportedFiles.push({ file, extension: ext });
			currentSupportedPaths.add(file.path);
		}

		const existingRecords = await this.host.cache.listIndexRecords();
		const existingByPath = new Map<string, IndexedDocumentRecord>();
		let removedCount = 0;

		for (const record of existingRecords) {
			if (!currentSupportedPaths.has(record.path)) {
				await this.host.cache.deleteIndexRecord(record.path);
				this.skippedSignatures.delete(record.path);
				removedCount += 1;
			} else {
				existingByPath.set(record.path, record);
			}
		}

		if (options.forceReindex) {
			this.skippedSignatures.clear();
		}

		const pending: Array<{ file: TFile; extension: OfficeExtension }> = [];
		let skippedCachedCount = 0;

		for (const entry of supportedFiles) {
			const { file } = entry;
			const mtime = file.stat?.mtime ?? 0;
			const size = file.stat?.size ?? 0;
			const existing = existingByPath.get(file.path);

			if (
				!options.forceReindex &&
				existing &&
				existing.mtime === mtime &&
				existing.size === size
			) {
				skippedCachedCount += 1;
				continue;
			}

			if (
				!options.forceReindex &&
				this.skippedSignatures.get(file.path) === fileSignature(mtime, size)
			) {
				skippedCachedCount += 1;
				continue;
			}

			pending.push(entry);
		}

		let indexedCount = 0;
		let skippedFailedCount = 0;
		const totalPending = pending.length;
		const shouldYield = options.yieldBetweenFiles ?? true;

		if (totalPending > 0) {
			options.onProgress?.({
				done: 0,
				total: totalPending,
				indexedCount: 0,
			});
		}

		for (let i = 0; i < totalPending; i += 1) {
			if (this.disposed) {
				break;
			}
			const entry = pending[i];
			if (!entry) {
				continue;
			}
			const { file, extension } = entry;
			const mtime = file.stat?.mtime ?? 0;
			const size = file.stat?.size ?? 0;
			const adapter = this.host.registry.getAdapterForExtension(extension);
			const hadExistingRecord = existingByPath.has(file.path);

			const removeStaleIndexRecord = async (): Promise<void> => {
				if (!hadExistingRecord) {
					return;
				}
				await this.host.cache.deleteIndexRecord(file.path);
				existingByPath.delete(file.path);
				removedCount += 1;
			};

			if (adapter?.extractIndexData) {
				try {
					const data = await this.host.app.vault.readBinary(file);
					if (this.disposed) {
						break;
					}
					const record = await adapter.extractIndexData(
						data,
						file.path,
						extension,
						mtime,
						size
					);
					if (this.disposed) {
						break;
					}
					if (record) {
						await this.host.cache.putIndexRecord(record);
						this.skippedSignatures.delete(file.path);
						indexedCount += 1;
					} else {
						await removeStaleIndexRecord();
						this.skippedSignatures.set(file.path, fileSignature(mtime, size));
						skippedFailedCount += 1;
					}
				} catch {
					if (this.disposed) {
						break;
					}
					// Cleanly skip password-protected, corrupted, or unreadable files during indexing,
					// and remove any stale search_index record from a previous readable version.
					await removeStaleIndexRecord();
					this.skippedSignatures.set(file.path, fileSignature(mtime, size));
					skippedFailedCount += 1;
				}
			}

			options.onProgress?.({
				done: i + 1,
				total: totalPending,
				indexedCount,
				currentPath: file.path,
			});

			if (shouldYield && i + 1 < totalPending) {
				await yieldToEventLoop();
			}
		}

		return {
			totalFiles: supportedFiles.length,
			indexedCount,
			skippedCachedCount,
			skippedFailedCount,
			removedCount,
		};
	}

	async handleFileDeleted(path: string): Promise<void> {
		this.skippedSignatures.delete(path);
		await this.host.cache.deleteIndexRecord(path);
		await this.host.cache.deleteParsedByPath(path);
	}

	async handleFileRenamed(oldPath: string, file: TFile): Promise<void> {
		this.skippedSignatures.delete(oldPath);
		this.skippedSignatures.delete(file.path);
		await this.host.cache.deleteIndexRecord(oldPath);
		await this.host.cache.deleteParsedByPath(oldPath);
	}

	handleFileChanged(file: TFile): void {
		this.skippedSignatures.delete(file.path);
	}

	clearSkippedCache(): void {
		this.skippedSignatures.clear();
	}

	dispose(): void {
		this.disposed = true;
		this.skippedSignatures.clear();
	}
}
