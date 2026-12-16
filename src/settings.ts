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
import { t } from "./i18n";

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
	enableBackgroundSearchIndex: boolean;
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
	enableBackgroundSearchIndex: true,
	companionNoteFolder: "",
};

const EXCEL_WORKBOOK_EXTENSIONS: readonly OfficeExtension[] = [
	"xlsx",
	"xlsm",
	"xltx",
	"xltm",
	"xls",
];
const DELIMITED_TABLE_EXTENSIONS: readonly OfficeExtension[] = ["csv", "tsv"];

export function getEnabledExtensions(settings: NeOfficeViewerSettings): OfficeExtension[] {
	const extensions: OfficeExtension[] = [];
	if (settings.enableWord) {
		extensions.push(...FAMILY_EXTENSIONS.word);
	}
	if (settings.enablePpt) {
		extensions.push(...FAMILY_EXTENSIONS.ppt);
	}
	if (settings.enableExcel) {
		extensions.push(...EXCEL_WORKBOOK_EXTENSIONS);
	}
	if (settings.enableCsvTsv) {
		extensions.push(...DELIMITED_TABLE_EXTENSIONS);
	}
	if (settings.enableHwp) {
		extensions.push(...FAMILY_EXTENSIONS.hwp);
	}
	if (settings.enableTiff) {
		extensions.push(...FAMILY_EXTENSIONS.tiff);
	}
	return extensions;
}

export function sanitizeCompanionNoteFolder(rawFolder: string): string {
	const trimmed = rawFolder.trim();
	if (!trimmed) {
		return "";
	}
	const normalized = normalizePath(trimmed);
	return normalized === "/" || normalized === "." ? "" : normalized;
}

export function mergeSettings(
	saved: Partial<NeOfficeViewerSettings> | null | undefined
): NeOfficeViewerSettings {
	const merged: NeOfficeViewerSettings = {
		...DEFAULT_SETTINGS,
		...(saved ?? {}),
	};
	merged.defaultThemeMode =
		merged.defaultThemeMode === "smart-dark" ? "smart-dark" : "original";
	merged.defaultWordLayout =
		merged.defaultWordLayout === "continuous" ? "continuous" : "page";
	merged.companionNoteFolder = sanitizeCompanionNoteFolder(merged.companionNoteFolder);
	return merged;
}

export interface NeOfficeSettingsHost extends Plugin {
	settings: NeOfficeViewerSettings;
	saveSettings(): Promise<void>;
	clearCache(): Promise<void>;
}

type SettingKey = keyof NeOfficeViewerSettings;

export class NeOfficeSettingTab extends PluginSettingTab {
	private readonly host: NeOfficeSettingsHost;

	constructor(app: App, plugin: NeOfficeSettingsHost) {
		super(app, plugin);
		this.host = plugin;
	}

	override getControlValue(key: string): unknown {
		const typedKey = key as SettingKey;
		return this.host.settings[typedKey];
	}

	override async setControlValue(key: string, value: unknown): Promise<void> {
		const typedKey = key as SettingKey;
		switch (typedKey) {
			case "enableWord":
			case "enablePpt":
			case "enableExcel":
			case "enableHwp":
			case "enableTiff":
			case "enableCsvTsv":
			case "enableMathClickCopy":
			case "enableBackgroundSearchIndex":
				this.host.settings[typedKey] = Boolean(value);
				break;
			case "defaultThemeMode":
				this.host.settings.defaultThemeMode =
					value === "smart-dark" ? "smart-dark" : "original";
				break;
			case "defaultWordLayout":
				this.host.settings.defaultWordLayout =
					value === "continuous" ? "continuous" : "page";
				break;
			case "companionNoteFolder":
				this.host.settings.companionNoteFolder = sanitizeCompanionNoteFolder(
					typeof value === "string" ? value : ""
				);
				break;
		}
		await this.host.saveSettings();
	}

	override getSettingDefinitions(): SettingDefinitionItem<SettingKey>[] {
		return [
			{
				type: "group",
				heading: t("settings.sectionFormats"),
				items: [
					{
						name: t("settings.enableWord.name"),
						desc: t("settings.enableWord.desc"),
						control: { type: "toggle", key: "enableWord", defaultValue: true },
					},
					{
						name: t("settings.enablePpt.name"),
						desc: t("settings.enablePpt.desc"),
						control: { type: "toggle", key: "enablePpt", defaultValue: true },
					},
					{
						name: t("settings.enableExcel.name"),
						desc: t("settings.enableExcel.desc"),
						control: { type: "toggle", key: "enableExcel", defaultValue: true },
					},
					{
						name: t("settings.enableCsvTsv.name"),
						desc: t("settings.enableCsvTsv.desc"),
						control: { type: "toggle", key: "enableCsvTsv", defaultValue: true },
					},
					{
						name: t("settings.enableHwp.name"),
						desc: t("settings.enableHwp.desc"),
						control: { type: "toggle", key: "enableHwp", defaultValue: true },
					},
					{
						name: t("settings.enableTiff.name"),
						desc: t("settings.enableTiff.desc"),
						control: { type: "toggle", key: "enableTiff", defaultValue: true },
					},
				],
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
				],
			},
			{
				type: "group",
				heading: t("settings.sectionSearch"),
				items: [
					{
						name: t("settings.enableBackgroundSearchIndex.name"),
						desc: t("settings.enableBackgroundSearchIndex.desc"),
						control: {
							type: "toggle",
							key: "enableBackgroundSearchIndex",
							defaultValue: true,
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
						action: () => {
							void this.handleClearCache();
						},
					},
				],
			},
		];
	}

	private async handleClearCache(): Promise<void> {
		await this.host.clearCache();
		new Notice(t("toast.cacheCleared"));
	}

	override display(): void {
		const { containerEl } = this;
		containerEl.empty();

		new Setting(containerEl).setName(t("settings.sectionFormats")).setHeading();

		this.addFormatToggle(
			containerEl,
			"enableWord",
			t("settings.enableWord.name"),
			t("settings.enableWord.desc")
		);
		this.addFormatToggle(
			containerEl,
			"enablePpt",
			t("settings.enablePpt.name"),
			t("settings.enablePpt.desc")
		);
		this.addFormatToggle(
			containerEl,
			"enableExcel",
			t("settings.enableExcel.name"),
			t("settings.enableExcel.desc")
		);
		this.addFormatToggle(
			containerEl,
			"enableCsvTsv",
			t("settings.enableCsvTsv.name"),
			t("settings.enableCsvTsv.desc")
		);
		this.addFormatToggle(
			containerEl,
			"enableHwp",
			t("settings.enableHwp.name"),
			t("settings.enableHwp.desc")
		);
		this.addFormatToggle(
			containerEl,
			"enableTiff",
			t("settings.enableTiff.name"),
			t("settings.enableTiff.desc")
		);

		new Setting(containerEl).setName(t("settings.sectionDisplay")).setHeading();

		new Setting(containerEl)
			.setName(t("settings.defaultThemeMode.name"))
			.setDesc(t("settings.defaultThemeMode.desc"))
			.addDropdown((dropdown) => {
				dropdown
					.addOption("original", t("settings.defaultThemeMode.original"))
					.addOption("smart-dark", t("settings.defaultThemeMode.smartDark"))
					.setValue(this.host.settings.defaultThemeMode)
					.onChange(async (value) => {
						this.host.settings.defaultThemeMode =
							value === "smart-dark" ? "smart-dark" : "original";
						await this.host.saveSettings();
					});
			});

		new Setting(containerEl)
			.setName(t("settings.defaultWordLayout.name"))
			.setDesc(t("settings.defaultWordLayout.desc"))
			.addDropdown((dropdown) => {
				dropdown
					.addOption("page", t("settings.defaultWordLayout.page"))
					.addOption("continuous", t("settings.defaultWordLayout.continuous"))
					.setValue(this.host.settings.defaultWordLayout)
					.onChange(async (value) => {
						this.host.settings.defaultWordLayout =
							value === "continuous" ? "continuous" : "page";
						await this.host.saveSettings();
					});
			});

		new Setting(containerEl)
			.setName(t("settings.enableMathClickCopy.name"))
			.setDesc(t("settings.enableMathClickCopy.desc"))
			.addToggle((toggle) => {
				toggle
					.setValue(this.host.settings.enableMathClickCopy)
					.onChange(async (value) => {
						this.host.settings.enableMathClickCopy = value;
						await this.host.saveSettings();
					});
			});

		new Setting(containerEl).setName(t("settings.sectionSearch")).setHeading();

		new Setting(containerEl)
			.setName(t("settings.enableBackgroundSearchIndex.name"))
			.setDesc(t("settings.enableBackgroundSearchIndex.desc"))
			.addToggle((toggle) => {
				toggle
					.setValue(this.host.settings.enableBackgroundSearchIndex)
					.onChange(async (value) => {
						this.host.settings.enableBackgroundSearchIndex = value;
						await this.host.saveSettings();
					});
			});

		new Setting(containerEl)
			.setName(t("settings.companionNoteFolder.name"))
			.setDesc(t("settings.companionNoteFolder.desc"))
			.addText((text) => {
				text
					.setPlaceholder(t("settings.companionNoteFolder.placeholder"))
					.setValue(this.host.settings.companionNoteFolder)
					.onChange(async (value) => {
						this.host.settings.companionNoteFolder = sanitizeCompanionNoteFolder(value);
						await this.host.saveSettings();
					});
			});

		new Setting(containerEl).setName(t("settings.sectionStorage")).setHeading();

		new Setting(containerEl)
			.setName(t("settings.clearCache.name"))
			.setDesc(t("settings.clearCache.desc"))
			.addButton((button) => {
				button.setButtonText(t("settings.clearCache.button")).onClick(() => {
					void this.handleClearCache();
				});
				if (requireApiVersion("1.13.0")) {
					button.setDestructive();
				} else {
					button.buttonEl.addClass("mod-warning");
				}
			});
	}

	private addFormatToggle(
		containerEl: HTMLElement,
		key:
			| "enableWord"
			| "enablePpt"
			| "enableExcel"
			| "enableCsvTsv"
			| "enableHwp"
			| "enableTiff",
		name: string,
		desc: string
	): void {
		new Setting(containerEl)
			.setName(name)
			.setDesc(desc)
			.addToggle((toggle) => {
				toggle.setValue(this.host.settings[key]).onChange(async (value) => {
					this.host.settings[key] = value;
					await this.host.saveSettings();
				});
			});
	}
}
