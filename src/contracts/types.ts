export type OfficeFormatFamily = "word" | "ppt" | "excel" | "hwp" | "tiff";

export type WordExtension = "docx" | "docm" | "dotx" | "dotm" | "doc" | "rtf" | "odt";
export type PptExtension = "pptx" | "pptm" | "ppsx" | "potx" | "potm" | "ppt" | "odp";
export type ExcelExtension = "xlsx" | "xlsm" | "xltx" | "xltm" | "xls" | "ods" | "csv" | "tsv";
export type HwpExtension = "hwp" | "hwpx";
export type TiffExtension = "tif" | "tiff";

export type OfficeExtension =
	| WordExtension
	| PptExtension
	| ExcelExtension
	| HwpExtension
	| TiffExtension;

export type ViewerThemeMode = "original" | "smart-dark";
export type WordLayoutMode = "page" | "continuous";

export const FAMILY_EXTENSIONS: Readonly<Record<OfficeFormatFamily, readonly OfficeExtension[]>> = {
	word: ["docx", "docm", "dotx", "dotm", "doc", "rtf", "odt"],
	ppt: ["pptx", "pptm", "ppsx", "potx", "potm", "ppt", "odp"],
	excel: ["xlsx", "xlsm", "xltx", "xltm", "xls", "ods", "csv", "tsv"],
	hwp: ["hwp", "hwpx"],
	tiff: ["tif", "tiff"],
};

export const ALL_SUPPORTED_EXTENSIONS: readonly OfficeExtension[] = [
	...FAMILY_EXTENSIONS.word,
	...FAMILY_EXTENSIONS.ppt,
	...FAMILY_EXTENSIONS.excel,
	...FAMILY_EXTENSIONS.hwp,
	...FAMILY_EXTENSIONS.tiff,
];

const EXTENSION_TO_FAMILY: ReadonlyMap<OfficeExtension, OfficeFormatFamily> = new Map(
	(Object.entries(FAMILY_EXTENSIONS) as Array<[OfficeFormatFamily, readonly OfficeExtension[]]>).flatMap(
		([family, extensions]) => extensions.map((ext) => [ext, family] as const)
	)
);

const MACRO_ENABLED_EXTENSIONS: ReadonlySet<string> = new Set([
	"docm",
	"dotm",
	"pptm",
	"potm",
	"xlsm",
	"xltm",
]);

export function normalizeExtension(extOrPath: string): string {
	const trimmed = extOrPath.trim().toLowerCase();
	if (!trimmed) {
		return "";
	}
	const withoutQuery = trimmed.split(/[?#]/)[0] ?? "";
	const lastSlash = Math.max(withoutQuery.lastIndexOf("/"), withoutQuery.lastIndexOf("\\"));
	const baseName = lastSlash >= 0 ? withoutQuery.slice(lastSlash + 1) : withoutQuery;
	const lastDot = baseName.lastIndexOf(".");
	if (lastDot >= 0) {
		return baseName.slice(lastDot + 1);
	}
	return baseName;
}

export function isOfficeExtension(extOrPath: string): extOrPath is OfficeExtension {
	const normalized = normalizeExtension(extOrPath);
	return EXTENSION_TO_FAMILY.has(normalized as OfficeExtension);
}

export function getFormatFamily(extOrPath: string): OfficeFormatFamily | null {
	const normalized = normalizeExtension(extOrPath);
	return EXTENSION_TO_FAMILY.get(normalized as OfficeExtension) ?? null;
}

export function isMacroEnabledExtension(extOrPath: string): boolean {
	return MACRO_ENABLED_EXTENSIONS.has(normalizeExtension(extOrPath));
}

export function getFormatBadgeLabel(extOrPath: string): string {
	const normalized = normalizeExtension(extOrPath);
	return normalized ? normalized.toUpperCase() : "FILE";
}

export interface SanitizationReport {
	macrosStripped: boolean;
	activeXStripped: boolean;
	externalTrackingBlocked: number;
	svgsSanitized: number;
}

export function createEmptySanitizationReport(): SanitizationReport {
	return {
		macrosStripped: false,
		activeXStripped: false,
		externalTrackingBlocked: 0,
		svgsSanitized: 0,
	};
}

export function hasSanitizationActivity(report: SanitizationReport | undefined | null): boolean {
	if (!report) {
		return false;
	}
	return (
		report.macrosStripped ||
		report.activeXStripped ||
		report.externalTrackingBlocked > 0 ||
		report.svgsSanitized > 0
	);
}

export type EmbedSubpathTarget =
	| { kind: "none"; raw?: string }
	| { kind: "slide"; slide: number; raw?: string }
	| { kind: "slide-range"; startSlide: number; endSlide: number; raw?: string }
	| { kind: "sheet"; sheet: string; raw?: string }
	| { kind: "sheet-range"; sheet: string; range: string; raw?: string }
	| { kind: "page"; page: number; raw?: string }
	| { kind: "heading"; heading: string; raw?: string };

const SLIDE_SINGLE_PATTERN = /^slide\s*=\s*(\d+)$/i;
const SLIDE_RANGE_PATTERN = /^slide\s*=\s*(\d+)\s*-\s*(\d+)$/i;
const PAGE_SINGLE_PATTERN = /^page\s*=\s*(\d+)$/i;
const SHEET_PREFIX_PATTERN = /^sheet\s*=\s*(.+)$/i;
const SHEET_RANGE_PATTERN =
	/^(?:'((?:[^']|'')+)'|([^!]+))!\s*(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)$/;
const DEFAULT_SHEET_NAME_PATTERN = /^sheet\s*\d+$/i;

function unquoteSheetName(quoted: string): string {
	return quoted.replace(/''/g, "'").trim();
}

function formatSheetNameForRange(sheet: string): string {
	const needsQuotes = /[\s!'[\]]/.test(sheet);
	if (!needsQuotes) {
		return sheet;
	}
	return `'${sheet.replace(/'/g, "''")}'`;
}

/**
 * Parses an Obsidian subpath reference (with or without a leading `#`) into a structured target.
 * Examples:
 * - `#slide=3` -> `{ kind: "slide", slide: 3 }`
 * - `#slide=2-5` -> `{ kind: "slide-range", startSlide: 2, endSlide: 5 }`
 * - `#Sheet1` -> `{ kind: "sheet", sheet: "Sheet1" }`
 * - `#Sheet1!A1:F20` -> `{ kind: "sheet-range", sheet: "Sheet1", range: "A1:F20" }`
 * - `#page=2` -> `{ kind: "page", page: 2 }`
 * - `#heading-slug` -> `{ kind: "heading", heading: "heading-slug" }`
 */
export function parseEmbedSubpath(
	subpath: string,
	family?: OfficeFormatFamily
): EmbedSubpathTarget {
	const raw = subpath.trim();
	const stripped = raw.startsWith("#") ? raw.slice(1).trim() : raw;
	if (!stripped) {
		return { kind: "none", raw };
	}

	const slideRangeMatch = SLIDE_RANGE_PATTERN.exec(stripped);
	if (slideRangeMatch) {
		const first = Number.parseInt(slideRangeMatch[1] ?? "0", 10);
		const second = Number.parseInt(slideRangeMatch[2] ?? "0", 10);
		if (Number.isSafeInteger(first) && Number.isSafeInteger(second) && first >= 1 && second >= 1) {
			return {
				kind: "slide-range",
				startSlide: Math.min(first, second),
				endSlide: Math.max(first, second),
				raw,
			};
		}
	}

	const slideSingleMatch = SLIDE_SINGLE_PATTERN.exec(stripped);
	if (slideSingleMatch) {
		const slide = Number.parseInt(slideSingleMatch[1] ?? "0", 10);
		if (Number.isSafeInteger(slide) && slide >= 1) {
			return { kind: "slide", slide, raw };
		}
	}

	const pageMatch = PAGE_SINGLE_PATTERN.exec(stripped);
	if (pageMatch) {
		const page = Number.parseInt(pageMatch[1] ?? "0", 10);
		if (Number.isSafeInteger(page) && page >= 1) {
			return { kind: "page", page, raw };
		}
	}

	const sheetRangeMatch = SHEET_RANGE_PATTERN.exec(stripped);
	if (sheetRangeMatch) {
		const quotedSheet = sheetRangeMatch[1];
		const plainSheet = sheetRangeMatch[2];
		const sheet =
			quotedSheet !== undefined
				? unquoteSheetName(quotedSheet)
				: (plainSheet ?? "").trim();
		const range = (sheetRangeMatch[3] ?? "").toUpperCase();
		if (sheet && range) {
			return { kind: "sheet-range", sheet, range, raw };
		}
	}

	const sheetPrefixMatch = SHEET_PREFIX_PATTERN.exec(stripped);
	if (sheetPrefixMatch) {
		const sheet = (sheetPrefixMatch[1] ?? "").trim();
		if (sheet) {
			return { kind: "sheet", sheet, raw };
		}
	}

	if (family === "excel" || DEFAULT_SHEET_NAME_PATTERN.test(stripped)) {
		return { kind: "sheet", sheet: stripped, raw };
	}

	return { kind: "heading", heading: stripped, raw };
}

export function formatEmbedSubpath(target: EmbedSubpathTarget): string {
	switch (target.kind) {
		case "none":
			return "";
		case "slide":
			return `#slide=${target.slide}`;
		case "slide-range":
			return `#slide=${target.startSlide}-${target.endSlide}`;
		case "sheet":
			return `#${target.sheet}`;
		case "sheet-range":
			return `#${formatSheetNameForRange(target.sheet)}!${target.range.toUpperCase()}`;
		case "page":
			return `#page=${target.page}`;
		case "heading":
			return `#${target.heading}`;
	}
}

export function formatLocationLink(
	filePath: string,
	target: EmbedSubpathTarget,
	alias?: string
): string {
	const subpath = formatEmbedSubpath(target);
	const trimmedAlias = alias?.trim();
	if (trimmedAlias) {
		return `[[${filePath}${subpath}|${trimmedAlias}]]`;
	}
	return `[[${filePath}${subpath}]]`;
}

export interface DocumentOutlineItem {
	id: string;
	title: string;
	level: number;
	subpath: string;
	target?: EmbedSubpathTarget;
}

export interface DocumentSearchMatch {
	id: string;
	index: number;
	locationLabel: string;
	subpath: string;
	snippet: string;
	element?: HTMLElement;
}

export interface IndexedDocumentSection {
	locationLabel: string;
	subpath: string;
	text: string;
}

export interface IndexedDocumentRecord {
	path: string;
	mtime: number;
	size: number;
	family: OfficeFormatFamily;
	title: string;
	sections: IndexedDocumentSection[];
}

export interface SearchIndexHit {
	path: string;
	title: string;
	family: OfficeFormatFamily;
	locationLabel: string;
	subpath: string;
	snippet: string;
	score: number;
}

export interface PersistentParsedCache {
	getParsed<T>(path: string, mtime: number, size: number): Promise<T | null>;
	setParsed<T>(
		path: string,
		mtime: number,
		size: number,
		payload: T,
		byteLength?: number
	): Promise<void>;
}

export interface FormatRenderContext {
	containerEl: HTMLElement;
	filePath: string;
	fileName: string;
	extension: OfficeExtension;
	data: ArrayBuffer;
	fileMtime?: number;
	fileSize?: number;
	persistentCache?: PersistentParsedCache;
	password?: string;
	themeMode: ViewerThemeMode;
	wordLayout: WordLayoutMode;
	enableMathClickCopy: boolean;
	initialPptRailVisible?: boolean;
	initialPptEquationsBarVisible?: boolean;
	onPptRailToggle?: (visible: boolean) => void;
	onPptEquationsBarToggle?: (visible: boolean) => void;
	initialTarget?: EmbedSubpathTarget;
	requestPassword?: (reason?: string) => Promise<string | null>;
	onOutlineChange?: (items: DocumentOutlineItem[]) => void;
	onSanitizationReport?: (report: SanitizationReport) => void;
}

export interface SessionLocationInfo {
	target: EmbedSubpathTarget;
	label: string;
}

export interface SessionQuoteExcerpt {
	text: string;
	target: EmbedSubpathTarget;
	label: string;
}

export interface FormatRenderSession {
	readonly family: OfficeFormatFamily;
	readonly sanitizationReport?: SanitizationReport;
	getOutline(): DocumentOutlineItem[];
	getCurrentLocation?(): SessionLocationInfo | null;
	getQuoteExcerpt?(): SessionQuoteExcerpt | null;
	navigateTo(target: EmbedSubpathTarget): Promise<boolean> | boolean;
	search(query: string): DocumentSearchMatch[];
	highlightMatch(matchIndex: number): void;
	clearSearch(): void;
	setZoom?(scale: number): void;
	getZoom?(): number;
	prepareForPrint?(): () => void;
	setLayoutMode?(mode: WordLayoutMode): void;
	setThemeMode?(mode: ViewerThemeMode): void;
	toggleSpeakerNotes?(visible: boolean): void;
	toMarkdown(): Promise<string> | string;
	destroy(): void;
}

export interface FormatRendererCapabilities {
	supportsLayoutToggle?: boolean;
	supportsSpeakerNotes?: boolean;
	supportsOutline?: boolean;
	supportsSearch?: boolean;
	supportsMarkdownExport?: boolean;
	supportsZoom?: boolean;
}

export interface FormatRendererAdapter {
	readonly id: string;
	readonly family: OfficeFormatFamily;
	readonly extensions: readonly OfficeExtension[];
	readonly capabilities?: FormatRendererCapabilities;
	render(context: FormatRenderContext): Promise<FormatRenderSession>;
	extractIndexData?(
		data: ArrayBuffer,
		filePath: string,
		extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null>;
	renderEmbed?(
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	): Promise<FormatRenderSession>;
}

export type PasswordErrorReason = "missing" | "incorrect" | "unsupported-encryption" | "unknown";

export class PasswordRequiredError extends Error {
	readonly format: OfficeFormatFamily | OfficeExtension;
	readonly reason: PasswordErrorReason;

	constructor(
		format: OfficeFormatFamily | OfficeExtension,
		reason: PasswordErrorReason = "missing",
		message?: string
	) {
		super(message ?? `Password required to open ${format} document (${reason}).`);
		this.name = "PasswordRequiredError";
		this.format = format;
		this.reason = reason;
		Object.setPrototypeOf(this, new.target.prototype);
	}
}

export class UnsupportedStructureError extends Error {
	readonly format?: string;
	readonly detail?: string;

	constructor(message: string, format?: string, detail?: string) {
		super(message);
		this.name = "UnsupportedStructureError";
		this.format = format;
		this.detail = detail;
		Object.setPrototypeOf(this, new.target.prototype);
	}
}

export class CorruptedDocumentError extends Error {
	readonly format?: string;
	readonly causeError?: unknown;

	constructor(message: string, format?: string, causeError?: unknown) {
		super(message);
		this.name = "CorruptedDocumentError";
		this.format = format;
		this.causeError = causeError;
		Object.setPrototypeOf(this, new.target.prototype);
	}
}
