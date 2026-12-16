let currentLanguage = "en";
let supportedApiVersion = "1.16.0";

export function __setMockLanguage(lang: string): void {
	currentLanguage = lang;
}

export function __setMockApiVersion(version: string): void {
	supportedApiVersion = version;
}

export function getLanguage(): string {
	return currentLanguage;
}

export function requireApiVersion(version: string): boolean {
	const parse = (v: string): number[] => v.split(".").map((n) => Number.parseInt(n, 10) || 0);
	const a = parse(supportedApiVersion);
	const b = parse(version);
	const len = Math.max(a.length, b.length);
	for (let i = 0; i < len; i += 1) {
		const av = a[i] ?? 0;
		const bv = b[i] ?? 0;
		if (av > bv) {
			return true;
		}
		if (av < bv) {
			return false;
		}
	}
	return true;
}

export function normalizePath(path: string): string {
	return path
		.replace(/\\/g, "/")
		.replace(/\/+/g, "/")
		.replace(/^\/+/, "")
		.replace(/\/+$/, "");
}

export class Notice {
	readonly message: string;
	constructor(message: string) {
		this.message = message;
	}
}

export class Modal {
	app: unknown;
	contentEl: HTMLElement;
	titleEl: HTMLElement;

	constructor(app: unknown) {
		this.app = app;
		this.contentEl = activeDocument.createElement("div");
		this.titleEl = activeDocument.createElement("div");
	}

	open(): void {
		this.onOpen();
	}

	close(): void {
		this.onClose();
	}

	onOpen(): void {
		// Override in subclasses
	}

	onClose(): void {
		// Override in subclasses
	}
}

export class Plugin {
	app: unknown;
	manifest: unknown;

	constructor(app: unknown, manifest: unknown) {
		this.app = app;
		this.manifest = manifest;
	}
}

export class PluginSettingTab {
	app: unknown;
	plugin: unknown;
	containerEl: HTMLElement;

	constructor(app: unknown, plugin: unknown) {
		this.app = app;
		this.plugin = plugin;
		this.containerEl = activeDocument.createElement("div");
	}

	display(): void {
		// Override in subclasses
	}
}

export class FileView {
	app: unknown;
	leaf: unknown;
	file: unknown = null;
	contentEl: HTMLElement;

	constructor(leaf: unknown) {
		this.leaf = leaf;
		this.contentEl = activeDocument.createElement("div");
	}
}

export class Setting {
	constructor(_containerEl: HTMLElement) {
		// No-op in test mock
	}

	setName(_name: string): this {
		return this;
	}

	setDesc(_desc: string): this {
		return this;
	}

	setHeading(): this {
		return this;
	}
}

export function setIcon(_el: HTMLElement, _iconId: string): void {
	// No-op in test mock
}

export function setTooltip(_el: HTMLElement, _tooltip: string): void {
	// No-op in test mock
}
