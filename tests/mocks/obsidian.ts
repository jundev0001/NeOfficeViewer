import { StateField } from "@codemirror/state";

let currentLanguage = "en";
let supportedApiVersion = "1.16.0";

function getHostDocument(): Document {
	if (typeof activeDocument !== "undefined" && activeDocument) {
		return activeDocument;
	}
	return window.document;
}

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

export class TAbstractFile {
	path: string;
	name: string;
	parent: TFolder | null;

	constructor(path = "", parent: TFolder | null = null) {
		this.path = normalizePath(path);
		const parts = this.path.split("/");
		this.name = parts[parts.length - 1] ?? "";
		this.parent = parent;
	}
}

export class TFolder extends TAbstractFile {
	children: TAbstractFile[] = [];

	isRoot(): boolean {
		return this.path === "" || this.path === "/";
	}
}

export class TFile extends TAbstractFile {
	basename: string;
	extension: string;
	stat: { ctime: number; mtime: number; size: number };

	constructor(
		path = "",
		options?: {
			mtime?: number;
			ctime?: number;
			size?: number;
			parent?: TFolder | null;
		}
	) {
		const normalized = normalizePath(path);
		const slashIdx = normalized.lastIndexOf("/");
		const inferredParent =
			options?.parent !== undefined
				? options.parent
				: slashIdx > 0
					? new TFolder(normalized.slice(0, slashIdx))
					: new TFolder("");
		super(normalized, inferredParent);
		const dotIdx = this.name.lastIndexOf(".");
		if (dotIdx > 0) {
			this.basename = this.name.slice(0, dotIdx);
			this.extension = this.name.slice(dotIdx + 1);
		} else {
			this.basename = this.name;
			this.extension = "";
		}
		this.stat = {
			ctime: options?.ctime ?? options?.mtime ?? 0,
			mtime: options?.mtime ?? 0,
			size: options?.size ?? 0,
		};
	}
}

export class Notice {
	readonly message: string;
	constructor(message: string) {
		this.message = message;
	}
}

export class Component {
	private readonly children: Component[] = [];
	private loaded = false;

	load(): void {
		if (this.loaded) {
			return;
		}
		this.loaded = true;
		this.onload();
		for (const child of this.children) {
			child.load();
		}
	}

	onload(): void {
		// Override in subclasses
	}

	unload(): void {
		if (!this.loaded) {
			return;
		}
		this.loaded = false;
		for (const child of this.children) {
			child.unload();
		}
		this.children.length = 0;
		this.onunload();
	}

	onunload(): void {
		// Override in subclasses
	}

	addChild<T extends Component>(component: T): T {
		this.children.push(component);
		if (this.loaded) {
			component.load();
		}
		return component;
	}
}

export class MarkdownRenderChild extends Component {
	containerEl: HTMLElement;

	constructor(containerEl: HTMLElement) {
		super();
		this.containerEl = containerEl;
	}
}

export class MenuItem {
	title = "";
	icon = "";
	private clickHandler: (() => void) | null = null;

	setTitle(title: string): this {
		this.title = title;
		return this;
	}

	setIcon(icon: string): this {
		this.icon = icon;
		return this;
	}

	onClick(cb: () => void): this {
		this.clickHandler = cb;
		return this;
	}

	trigger(): void {
		this.clickHandler?.();
	}
}

export class Menu {
	readonly items: MenuItem[] = [];

	addItem(cb: (item: MenuItem) => void): this {
		const item = new MenuItem();
		cb(item);
		this.items.push(item);
		return this;
	}
}

export class Modal {
	app: unknown;
	contentEl: HTMLElement;
	titleEl: HTMLElement;

	constructor(app: unknown) {
		this.app = app;
		const doc = getHostDocument();
		this.contentEl = doc.createElement("div");
		this.titleEl = doc.createElement("div");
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
	private savedData: unknown = null;

	constructor(app: unknown, manifest: unknown) {
		this.app = app;
		this.manifest = manifest;
	}

	registerView(_type: string, _viewCreator: unknown): void {
		// Override or spy in tests
	}

	registerExtensions(_extensions: string[], _viewType: string): void {
		// Override or spy in tests
	}

	registerMarkdownPostProcessor(
		postProcessor: unknown,
		_sortOrder?: number
	): unknown {
		return postProcessor;
	}

	registerEditorExtension(_extension: unknown): void {
		// Override or spy in tests
	}

	registerEvent(_eventRef: unknown): void {
		// Override or spy in tests
	}

	addCommand(_command: unknown): unknown {
		return _command;
	}

	addRibbonIcon(_icon: string, _title: string, _callback: () => void): HTMLElement {
		return getHostDocument().createElement("div");
	}

	addSettingTab(_settingTab: unknown): void {
		// Override or spy in tests
	}

	loadData(): Promise<unknown> {
		return Promise.resolve(this.savedData);
	}

	saveData(data: unknown): Promise<void> {
		this.savedData = data;
		return Promise.resolve();
	}
}

export class PluginSettingTab {
	app: unknown;
	plugin: unknown;
	containerEl: HTMLElement;

	constructor(app: unknown, plugin: unknown) {
		this.app = app;
		this.plugin = plugin;
		this.containerEl = getHostDocument().createElement("div");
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
		this.contentEl = getHostDocument().createElement("div");
	}

	setEphemeralState(_state: unknown): void {
		// Override in subclasses
	}

	registerDomEvent<K extends keyof HTMLElementEventMap>(
		el: HTMLElement,
		type: K,
		callback: (evt: HTMLElementEventMap[K]) => void
	): void {
		el.addEventListener(type, callback as EventListener);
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

export const editorLivePreviewField = StateField.define<boolean>({
	create: () => true,
	update: (value) => value,
});

export const editorInfoField = StateField.define<{ file: TFile | null }>({
	create: () => ({ file: null }),
	update: (value) => value,
});
