import {
	normalizeExtension,
	type FormatRendererAdapter,
	type OfficeExtension,
} from "../contracts/types";

/**
 * Decoupled registry connecting Office file extensions to concrete format renderer adapters.
 * Format workers register adapters independently without modifying NeOfficeFileView internals.
 */
export class AdapterRegistry {
	private readonly adaptersById = new Map<string, FormatRendererAdapter>();
	private readonly adaptersByExt = new Map<OfficeExtension, FormatRendererAdapter>();

	registerFormatAdapter(adapter: FormatRendererAdapter): void {
		if (this.adaptersById.has(adapter.id)) {
			this.unregisterFormatAdapter(adapter.id);
		}
		this.adaptersById.set(adapter.id, adapter);
		for (const ext of adapter.extensions) {
			this.adaptersByExt.set(ext, adapter);
		}
	}

	unregisterFormatAdapter(adapterId: string): void {
		const existing = this.adaptersById.get(adapterId);
		if (!existing) {
			return;
		}
		this.adaptersById.delete(adapterId);
		for (const [ext, candidate] of this.adaptersByExt.entries()) {
			if (candidate.id === adapterId) {
				this.adaptersByExt.delete(ext);
			}
		}
	}

	getAdapterForExtension(extOrPath: string): FormatRendererAdapter | null {
		const normalized = normalizeExtension(extOrPath) as OfficeExtension;
		return this.adaptersByExt.get(normalized) ?? null;
	}

	getAdapterById(adapterId: string): FormatRendererAdapter | null {
		return this.adaptersById.get(adapterId) ?? null;
	}

	hasAdapterForExtension(extOrPath: string): boolean {
		return this.getAdapterForExtension(extOrPath) !== null;
	}

	getAllAdapters(): FormatRendererAdapter[] {
		return Array.from(this.adaptersById.values());
	}

	getRegisteredExtensions(): OfficeExtension[] {
		return Array.from(this.adaptersByExt.keys());
	}

	clear(): void {
		this.adaptersById.clear();
		this.adaptersByExt.clear();
	}
}
