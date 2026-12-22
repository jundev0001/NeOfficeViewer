import { normalizeExtension, type FormatRendererAdapter, type OfficeExtension } from "../contracts/types";

export class AdapterRegistry {
	private readonly adaptersById = new Map<string, FormatRendererAdapter>();
	private readonly adaptersByExt = new Map<OfficeExtension, FormatRendererAdapter>();

	registerFormatAdapter(adapter: FormatRendererAdapter): void {
		if (this.adaptersById.has(adapter.id)) this.unregisterFormatAdapter(adapter.id);
		this.adaptersById.set(adapter.id, adapter);
		for (const ext of adapter.extensions) this.adaptersByExt.set(ext, adapter);
	}

	unregisterFormatAdapter(adapterId: string): void {
		if (!this.adaptersById.delete(adapterId)) return;
		for (const [ext, candidate] of this.adaptersByExt.entries()) {
			if (candidate.id === adapterId) this.adaptersByExt.delete(ext);
		}
	}

	getAdapterForExtension(extOrPath: string): FormatRendererAdapter | null {
		return this.adaptersByExt.get(normalizeExtension(extOrPath) as OfficeExtension) ?? null;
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
