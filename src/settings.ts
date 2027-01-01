import {
	type App,
	normalizePath,
	Notice,
	type Plugin,
	PluginSettingTab,
	requireApiVersion,
	Setting,
	type SettingDefinitionItem,
} from "obsidian";
import {
	FAMILY_EXTENSIONS,
	type OfficeExtension,
	type ViewerThemeMode,
	type WordLayoutMode,
} from "./contracts/types";
import { t, type TranslationKey } from "./i18n";

export const DEFAULT_MAX_INDEX_FILE_SIZE_MB = 40;
export const MAX_INDEX_FILE_SIZE_MB_LIMIT = 10240;

export interface NeOfficeViewerSettings {
	enableWord: boolean;
	enablePpt: boolean;
	enableExcel: boolean;
	enableHwp: boolean;
	enableTiff: boolean;
	enableCsvTsv: boolean;
	defaultThemeMode: ViewerThemeMode;
	defaultWordLayout: WordLayoutMode;
	enableMathClickCopy: boolean;
	enableHoverPreview: boolean;
	rememberDocumentState: boolean;
	enableBackgroundSearchIndex: boolean;
	maxIndexFileSizeMB: number;
	pptShowThumbnails: boolean;
	pptShowEquationsBar: boolean;
	companionNoteFolder: string;
}

export const DEFAULT_SETTINGS: Readonly<NeOfficeViewerSettings> = {
	enableWord: true,
	enablePpt: true,
	enableExcel: true,
	enableHwp: true,
	enableTiff: true,
	enableCsvTsv: true,
	defaultThemeMode: "original",
	defaultWordLayout: "page",
	enableMathClickCopy: true,
	enableHoverPreview: true,
	rememberDocumentState: true,
	enableBackgroundSearchIndex: true,
	maxIndexFileSizeMB: DEFAULT_MAX_INDEX_FILE_SIZE_MB,
	pptShowThumbnails: true,
	pptShowEquationsBar: true,
	companionNoteFolder: "",
};

type BooleanSettingKey =
	| "enableWord"
	| "enablePpt"
	| "enableExcel"
	| "enableCsvTsv"
	| "enableHwp"
	| "enableTiff"
	| "enableMathClickCopy"
	| "enableHoverPreview"
	| "rememberDocumentState"
	| "enableBackgroundSearchIndex";

type SettingKey = keyof NeOfficeViewerSettings;

const FORMAT_GROUPS: ReadonlyArray<readonly [BooleanSettingKey, readonly OfficeExtension[], TranslationKey, TranslationKey]> = [
	["enableWord", FAMILY_EXTENSIONS.word, "settings.enableWord.name", "settings.enableWord.desc"],
	["enablePpt", FAMILY_EXTENSIONS.ppt, "settings.enablePpt.name", "settings.enablePpt.desc"],
	["enableExcel", ["xlsx", "xlsm", "xltx", "xltm", "xls", "ods"], "settings.enableExcel.name", "settings.enableExcel.desc"],
	["enableCsvTsv", ["csv", "tsv"], "settings.enableCsvTsv.name", "settings.enableCsvTsv.desc"],
	["enableHwp", FAMILY_EXTENSIONS.hwp, "settings.enableHwp.name", "settings.enableHwp.desc"],
	["enableTiff", FAMILY_EXTENSIONS.tiff, "settings.enableTiff.name", "settings.enableTiff.desc"],
];

export function getEnabledExtensions(settings: NeOfficeViewerSettings): OfficeExtension[] {
	const extensions: OfficeExtension[] = [];
	for (const [key, list] of FORMAT_GROUPS) {
		if (settings[key]) extensions.push(...list);
	}
	return extensions;
}

export function sanitizeCompanionNoteFolder(rawFolder: string): string {
	const trimmed = rawFolder.trim();
	if (!trimmed) return "";
	const normalized = normalizePath(trimmed);
	return normalized === "/" || normalized === "." ? "" : normalized;
}

export function sanitizeMaxIndexFileSizeMB(raw: unknown): number {
	let parsed: number;
	if (typeof raw === "number") {
		parsed = raw;
	} else if (typeof raw === "string") {
		const trimmed = raw.trim();
		if (!trimmed) return DEFAULT_MAX_INDEX_FILE_SIZE_MB;
		parsed = Number(trimmed);
	} else {
		return DEFAULT_MAX_INDEX_FILE_SIZE_MB;
	}
	if (!Number.isFinite(parsed) || parsed < 0) return DEFAULT_MAX_INDEX_FILE_SIZE_MB;
	return Math.min(MAX_INDEX_FILE_SIZE_MB_LIMIT, Math.round(parsed));
}

export function resolveMaxIndexFileSizeBytes(
	settings: Pick<NeOfficeViewerSettings, "maxIndexFileSizeMB"> | null | undefined
): number {
	const mb = sanitizeMaxIndexFileSizeMB(settings?.maxIndexFileSizeMB);
	return mb === 0 ? Infinity : mb * 1024 * 1024;
}

export function mergeSettings(saved: Partial<NeOfficeViewerSettings> | null | undefined): NeOfficeViewerSettings {
	const merged: NeOfficeViewerSettings = { ...DEFAULT_SETTINGS, ...(saved ?? {}) };
	merged.defaultThemeMode = merged.defaultThemeMode === "smart-dark" ? "smart-dark" : "original";
	merged.defaultWordLayout = merged.defaultWordLayout === "continuous" ? "continuous" : "page";
	merged.rememberDocumentState =
		typeof merged.rememberDocumentState === "boolean"
			? merged.rememberDocumentState
			: DEFAULT_SETTINGS.rememberDocumentState;
	merged.maxIndexFileSizeMB = sanitizeMaxIndexFileSizeMB(merged.maxIndexFileSizeMB);
	merged.companionNoteFolder = sanitizeCompanionNoteFolder(merged.companionNoteFolder);
	return merged;
}

export interface NeOfficeSettingsHost extends Plugin {
	settings: NeOfficeViewerSettings;
	saveSettings(): Promise<void>;
	clearCache(): Promise<void>;
}

export class NeOfficeSettingTab extends PluginSettingTab {
	private readonly host: NeOfficeSettingsHost;

	constructor(app: App, plugin: NeOfficeSettingsHost) {
		super(app, plugin);
		this.host = plugin;
	}

	override getControlValue(key: string): unknown {
		return this.host.settings[key as SettingKey];
	}

	override async setControlValue(key: string, value: unknown): Promise<void> {
		const k = key as SettingKey;
		if (k === "defaultThemeMode") {
			this.host.settings.defaultThemeMode = value === "smart-dark" ? "smart-dark" : "original";
		} else if (k === "defaultWordLayout") {
			this.host.settings.defaultWordLayout = value === "continuous" ? "continuous" : "page";
		} else if (k === "maxIndexFileSizeMB") {
			this.host.settings.maxIndexFileSizeMB = sanitizeMaxIndexFileSizeMB(value);
		} else if (k === "companionNoteFolder") {
			this.host.settings.companionNoteFolder = sanitizeCompanionNoteFolder(typeof value === "string" ? value : "");
		} else {
			this.host.settings[k] = Boolean(value);
		}
		await this.host.saveSettings();
	}

	override getSettingDefinitions(): SettingDefinitionItem<SettingKey>[] {
		return [
			{
				type: "group",
				heading: t("settings.sectionFormats"),
				items: FORMAT_GROUPS.map(([key, , nameKey, descKey]) => ({
					name: t(nameKey),
					desc: t(descKey),
					control: { type: "toggle", key, defaultValue: true },
				})),
			},
			{
				type: "group",
				heading: t("settings.sectionDisplay"),
				items: [
					{
						name: t("settings.defaultThemeMode.name"),
						desc: t("settings.defaultThemeMode.desc"),
						control: {
							type: "dropdown",
							key: "defaultThemeMode",
							defaultValue: "original",
							options: {
								original: t("settings.defaultThemeMode.original"),
								"smart-dark": t("settings.defaultThemeMode.smartDark"),
							},
						},
					},
					{
						name: t("settings.defaultWordLayout.name"),
						desc: t("settings.defaultWordLayout.desc"),
						control: {
							type: "dropdown",
							key: "defaultWordLayout",
							defaultValue: "page",
							options: {
								page: t("settings.defaultWordLayout.page"),
								continuous: t("settings.defaultWordLayout.continuous"),
							},
						},
					},
					{
						name: t("settings.enableMathClickCopy.name"),
						desc: t("settings.enableMathClickCopy.desc"),
						control: { type: "toggle", key: "enableMathClickCopy", defaultValue: true },
					},
					{
						name: t("settings.enableHoverPreview.name"),
						desc: t("settings.enableHoverPreview.desc"),
						control: { type: "toggle", key: "enableHoverPreview", defaultValue: true },
					},
					{
						name: t("settings.rememberDocumentState.name"),
						desc: t("settings.rememberDocumentState.desc"),
						control: { type: "toggle", key: "rememberDocumentState", defaultValue: true },
					},
				],
			},
			{
				type: "group",
				heading: t("settings.sectionSearch"),
				items: [
					{
						name: t("settings.enableBackgroundSearchIndex.name"),
						desc: t("settings.enableBackgroundSearchIndex.desc"),
						control: { type: "toggle", key: "enableBackgroundSearchIndex", defaultValue: true },
					},
					{
						name: t("settings.maxIndexFileSizeMB.name"),
						desc: t("settings.maxIndexFileSizeMB.desc"),
						control: {
							type: "number",
							key: "maxIndexFileSizeMB",
							defaultValue: DEFAULT_MAX_INDEX_FILE_SIZE_MB,
							placeholder: t("settings.maxIndexFileSizeMB.placeholder"),
							min: 0,
							max: MAX_INDEX_FILE_SIZE_MB_LIMIT,
							step: 1,
							validate: (value) =>
								!Number.isFinite(value) || value < 0 || value > MAX_INDEX_FILE_SIZE_MB_LIMIT || !Number.isInteger(value)
									? t("settings.maxIndexFileSizeMB.invalid")
									: undefined,
						},
					},
					{
						name: t("settings.companionNoteFolder.name"),
						desc: t("settings.companionNoteFolder.desc"),
						control: {
							type: "text",
							key: "companionNoteFolder",
							defaultValue: "",
							placeholder: t("settings.companionNoteFolder.placeholder"),
						},
					},
				],
			},
			{
				type: "group",
				heading: t("settings.sectionStorage"),
				items: [
					{
						name: t("settings.clearCache.name"),
						desc: t("settings.clearCache.desc"),
						action: () => void this.handleClearCache(),
					},
				],
			},
		];
	}

	private async handleClearCache(): Promise<void> {
		await this.host.clearCache();
		new Notice(t("toast.cacheCleared"));
	}

	private addToggle(el: HTMLElement, key: BooleanSettingKey, nameKey: TranslationKey, descKey: TranslationKey): void {
		new Setting(el)
			.setName(t(nameKey))
			.setDesc(t(descKey))
			.addToggle((toggle) => toggle.setValue(this.host.settings[key]).onChange((v) => this.setControlValue(key, v)));
	}

	private addDropdown(
		el: HTMLElement,
		key: "defaultThemeMode" | "defaultWordLayout",
		nameKey: TranslationKey,
		descKey: TranslationKey,
		options: ReadonlyArray<readonly [string, TranslationKey]>
	): void {
		new Setting(el)
			.setName(t(nameKey))
			.setDesc(t(descKey))
			.addDropdown((dd) => {
				for (const [val, labelKey] of options) dd.addOption(val, t(labelKey));
				dd.setValue(this.host.settings[key]).onChange((v) => this.setControlValue(key, v));
			});
	}

	override display(): void {
		const { containerEl } = this;
		containerEl.empty();

		new Setting(containerEl).setName(t("settings.sectionFormats")).setHeading();
		for (const [key, , nameKey, descKey] of FORMAT_GROUPS) this.addToggle(containerEl, key, nameKey, descKey);

		new Setting(containerEl).setName(t("settings.sectionDisplay")).setHeading();
		this.addDropdown(containerEl, "defaultThemeMode", "settings.defaultThemeMode.name", "settings.defaultThemeMode.desc", [
			["original", "settings.defaultThemeMode.original"],
			["smart-dark", "settings.defaultThemeMode.smartDark"],
		]);
		this.addDropdown(containerEl, "defaultWordLayout", "settings.defaultWordLayout.name", "settings.defaultWordLayout.desc", [
			["page", "settings.defaultWordLayout.page"],
			["continuous", "settings.defaultWordLayout.continuous"],
		]);
		this.addToggle(containerEl, "enableMathClickCopy", "settings.enableMathClickCopy.name", "settings.enableMathClickCopy.desc");
		this.addToggle(containerEl, "enableHoverPreview", "settings.enableHoverPreview.name", "settings.enableHoverPreview.desc");
		this.addToggle(
			containerEl,
			"rememberDocumentState",
			"settings.rememberDocumentState.name",
			"settings.rememberDocumentState.desc"
		);

		new Setting(containerEl).setName(t("settings.sectionSearch")).setHeading();
		this.addToggle(
			containerEl,
			"enableBackgroundSearchIndex",
			"settings.enableBackgroundSearchIndex.name",
			"settings.enableBackgroundSearchIndex.desc"
		);
		new Setting(containerEl)
			.setName(t("settings.maxIndexFileSizeMB.name"))
			.setDesc(t("settings.maxIndexFileSizeMB.desc"))
			.addText((text) => {
				text
					.setPlaceholder(t("settings.maxIndexFileSizeMB.placeholder"))
					.setValue(String(this.host.settings.maxIndexFileSizeMB))
					.onChange((raw) => {
						const trimmed = raw.trim();
						if (!trimmed) return;
						const parsed = Number(trimmed);
						if (!Number.isFinite(parsed) || parsed < 0) return;
						void this.setControlValue("maxIndexFileSizeMB", parsed);
					});
				text.inputEl.type = "number";
				text.inputEl.min = "0";
				text.inputEl.max = String(MAX_INDEX_FILE_SIZE_MB_LIMIT);
				text.inputEl.step = "1";
				text.inputEl.addEventListener("blur", () => {
					text.setValue(String(this.host.settings.maxIndexFileSizeMB));
				});
			});
		new Setting(containerEl)
			.setName(t("settings.companionNoteFolder.name"))
			.setDesc(t("settings.companionNoteFolder.desc"))
			.addText((text) =>
				text
					.setPlaceholder(t("settings.companionNoteFolder.placeholder"))
					.setValue(this.host.settings.companionNoteFolder)
					.onChange((v) => this.setControlValue("companionNoteFolder", v))
			);

		new Setting(containerEl).setName(t("settings.sectionStorage")).setHeading();
		new Setting(containerEl)
			.setName(t("settings.clearCache.name"))
			.setDesc(t("settings.clearCache.desc"))
			.addButton((button) => {
				button.setButtonText(t("settings.clearCache.button")).onClick(() => void this.handleClearCache());
				if (requireApiVersion("1.13.0")) button.setDestructive();
				else button.buttonEl.addClass("mod-warning");
			});
	}
}
