import type { App, TFile } from "obsidian";
import { isOfficeExtension, type IndexedDocumentRecord, type OfficeExtension } from "../contracts/types";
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

const fileSig = (mtime: number, size: number): string => `${mtime}::${size}`;

export class VaultOfficeIndexer {
	private readonly skippedSignatures = new Map<string, string>();
	private activeSync: Promise<VaultIndexSyncSummary> | null = null;
	private disposed = false;

	constructor(private readonly host: VaultIndexerHost) {}

	isSyncing(): boolean {
		return this.activeSync !== null;
	}

	async syncVaultIndex(options: VaultIndexSyncOptions = {}): Promise<VaultIndexSyncSummary> {
		if (this.disposed) {
			return { totalFiles: 0, indexedCount: 0, skippedCachedCount: 0, skippedFailedCount: 0, removedCount: 0 };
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
				removedCount += 1;
			} else {
				existingByPath.set(rec.path, rec);
			}
		}
		if (options.forceReindex) this.skippedSignatures.clear();

		const pending: Array<{ file: TFile; extension: OfficeExtension }> = [];
		let skippedCachedCount = 0;
		for (const entry of supported) {
			const mtime = entry.file.stat?.mtime ?? 0;
			const size = entry.file.stat?.size ?? 0;
			const existing = existingByPath.get(entry.file.path);
			if (
				!options.forceReindex &&
				((existing && existing.mtime === mtime && existing.size === size) ||
					this.skippedSignatures.get(entry.file.path) === fileSig(mtime, size))
			) {
				skippedCachedCount += 1;
				continue;
			}
			pending.push(entry);
		}

		let indexedCount = 0;
		let skippedFailedCount = 0;
		const shouldYield = options.yieldBetweenFiles ?? true;
		if (pending.length > 0) options.onProgress?.({ done: 0, total: pending.length, indexedCount: 0 });

		for (let i = 0; i < pending.length && !this.disposed; i += 1) {
			const { file, extension } = pending[i]!;
			const mtime = file.stat?.mtime ?? 0;
			const size = file.stat?.size ?? 0;
			const adapter = this.host.registry.getAdapterForExtension(extension);

			const markFailed = async (): Promise<void> => {
				if (existingByPath.has(file.path)) {
					await this.host.cache.deleteIndexRecord(file.path);
					existingByPath.delete(file.path);
					removedCount += 1;
				}
				this.skippedSignatures.set(file.path, fileSig(mtime, size));
				skippedFailedCount += 1;
			};

			if (adapter?.extractIndexData) {
				try {
					const data = await this.host.app.vault.readBinary(file);
					if (this.disposed) break;
					const record = await adapter.extractIndexData(data, file.path, extension, mtime, size);
					if (this.disposed) break;
					if (record) {
						await this.host.cache.putIndexRecord(record);
						this.skippedSignatures.delete(file.path);
						indexedCount += 1;
					} else {
						await markFailed();
					}
				} catch {
					if (this.disposed) break;
					await markFailed();
				}
			}

			options.onProgress?.({ done: i + 1, total: pending.length, indexedCount, currentPath: file.path });
			if (shouldYield && i + 1 < pending.length) {
				await new Promise<void>((r) => window.setTimeout(r, 0));
			}
		}

		return { totalFiles: supported.length, indexedCount, skippedCachedCount, skippedFailedCount, removedCount };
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
