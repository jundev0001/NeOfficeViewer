import { getLanguage, requireApiVersion } from "obsidian";

export type LocaleCode = "en" | "ko";

const EN_STRINGS = {
	// Toolbar actions & labels
	"toolbar.pageView": "Page view",
	"toolbar.continuousView": "Continuous view",
	"toolbar.smartDarkMode": "Smart dark mode",
	"toolbar.originalColors": "Original colors",
	"toolbar.zoomIn": "Zoom in",
	"toolbar.zoomOut": "Zoom out",
	"toolbar.zoomFit": "Fit to width",
	"toolbar.searchPlaceholder": "Search in document...",
	"toolbar.searchToggle": "Find in document",
	"toolbar.searchPrevious": "Previous match",
	"toolbar.searchNext": "Next match",
	"toolbar.searchClose": "Close search",
	"toolbar.searchNoMatches": "0 / 0",
	"toolbar.outline": "Outline",
	"toolbar.speakerNotes": "Speaker notes",
	"toolbar.copyMarkdown": "Copy Markdown",
	"toolbar.createCompanionNote": "Create companion note",
	"toolbar.openInDefaultApp": "Open in default app",
	"toolbar.sanitizedBadge": "Sanitized",
	"toolbar.macrosStrippedBadge": "Macros stripped",
	"toolbar.sanitizedTooltip": "Active content sanitized: {details}",

	// Toast messages
	"toast.latexCopied": "Copied LaTeX to clipboard.",
	"toast.markdownCopied": "Copied Markdown to clipboard.",
	"toast.markdownUnavailable": "Markdown export is not available for this document.",
	"toast.companionNoteCreated": "Created companion note: {path}",
	"toast.companionNoteOpened": "Opened existing companion note: {path}",
	"toast.companionNoteFailed": "Could not create companion note.",
	"toast.openDefaultAppFailed": "Could not open file in default app.",
	"toast.cacheCleared": "Cleared offline cache and search index.",

	// Embeds (Reading View & Live Preview)
	"embed.openAtLocation": "Open at location",
	"embed.loading": "Loading preview...",
	"embed.locked": "Password-protected document. Open to unlock.",
	"embed.error": "Could not render preview.",
	"embed.firstSheet": "First sheet",

	// File explorer context menu
	"menu.createCompanionNote": "Create companion Markdown note",
	"menu.exportToMarkdown": "Export to Markdown",

	// Password modal
	"password.title": "Password required",
	"password.description": "Enter the password to open \"{name}\".",
	"password.incorrectDescription": "The password was incorrect. Try again for \"{name}\".",
	"password.placeholder": "Document password",
	"password.submit": "Unlock",
	"password.cancel": "Cancel",

	// Vault search modal
	"vaultSearch.title": "Search across Office and Hangul documents",
	"vaultSearch.placeholder": "Search Word, PowerPoint, Excel, and Hangul files...",
	"vaultSearch.empty": "Type keywords to search indexed Office and Hangul documents.",
	"vaultSearch.noResults": "No matching Office or Hangul documents found.",
	"vaultSearch.indexing": "Indexing documents in the background...",
	"vaultSearch.indexingProgress": "Indexing documents ({done} / {total})...",
	"vaultSearch.indexedCount": "{count} documents indexed",
	"vaultSearch.reindex": "Re-index",

	// Viewer states & errors
	"view.loading": "Loading document...",
	"view.emptyTitle": "No document loaded",
	"view.placeholderTitle": "Viewer engine not registered",
	"view.placeholderDesc": "No format renderer is registered for .{ext} ({size}) yet. You can still open this file in your default app.",
	"view.passwordCancelledTitle": "Protected document",
	"view.passwordCancelledDesc": "A password is required to view this document.",
	"view.retryUnlock": "Enter password",
	"view.errorCorruptedTitle": "Could not read document",
	"view.errorCorruptedDesc": "The file appears corrupted or incomplete.",
	"view.errorUnsupportedTitle": "Unsupported document structure",
	"view.errorUnsupportedDesc": "This file uses features that cannot be rendered offline.",
	"view.errorGenericTitle": "Failed to render document",
	"view.outlineEmpty": "No outline items",

	// Commands
	"command.toggleSmartDark": "Toggle smart dark mode",
	"command.clearCache": "Clear offline viewer cache",
	"command.searchVault": "Search across Office and Hangul documents",
	"command.createCompanionNote": "Create companion Markdown note",
	"command.exportToMarkdown": "Export to Markdown",

	// Settings headings & items (strictly sentence case)
	"settings.sectionFormats": "File formats",
	"settings.sectionDisplay": "Display and interaction",
	"settings.sectionSearch": "Search and companion notes",
	"settings.sectionStorage": "Offline storage",

	"settings.enableWord.name": "Word documents",
	"settings.enableWord.desc": "Handle DOCX, DOCM, DOTX, DOTM, and DOC files. Changing extensions takes effect after reloading Obsidian.",
	"settings.enablePpt.name": "PowerPoint presentations",
	"settings.enablePpt.desc": "Handle PPTX, PPTM, PPSX, POTX, POTM, and PPT files. Changing extensions takes effect after reloading Obsidian.",
	"settings.enableExcel.name": "Excel workbooks",
	"settings.enableExcel.desc": "Handle XLSX, XLSM, XLTX, XLTM, and XLS files. Changing extensions takes effect after reloading Obsidian.",
	"settings.enableCsvTsv.name": "CSV and TSV tables",
	"settings.enableCsvTsv.desc": "Handle CSV and TSV files as spreadsheets. Changing extensions takes effect after reloading Obsidian.",
	"settings.enableHwp.name": "Hangul documents",
	"settings.enableHwp.desc": "Handle HWP and HWPX files offline. Changing extensions takes effect after reloading Obsidian.",
	"settings.enableTiff.name": "TIFF images",
	"settings.enableTiff.desc": "Handle single-page and multi-page TIF and TIFF files. Changing extensions takes effect after reloading Obsidian.",

	"settings.defaultThemeMode.name": "Default document color mode",
	"settings.defaultThemeMode.desc": "Preserve original paper colors by default or invert document pages with smart dark mode.",
	"settings.defaultThemeMode.original": "Original colors",
	"settings.defaultThemeMode.smartDark": "Smart dark mode",

	"settings.defaultWordLayout.name": "Default Word layout",
	"settings.defaultWordLayout.desc": "Choose between paginated sheets or continuous scrolling for Word documents.",
	"settings.defaultWordLayout.page": "Page view",
	"settings.defaultWordLayout.continuous": "Continuous view",

	"settings.enableMathClickCopy.name": "Click math equations to copy LaTeX",
	"settings.enableMathClickCopy.desc": "Copy converted LaTeX source to the clipboard when clicking an equation.",

	"settings.enableBackgroundSearchIndex.name": "Background full-text search index",
	"settings.enableBackgroundSearchIndex.desc": "Index Office documents in browser IndexedDB without writing cache files into your vault.",

	"settings.companionNoteFolder.name": "Companion note folder",
	"settings.companionNoteFolder.desc": "Folder where manually created companion notes are saved. Leave empty to save beside the source file.",
	"settings.companionNoteFolder.placeholder": "Same folder as source file",

	"settings.clearCache.name": "Clear offline cache",
	"settings.clearCache.desc": "Remove cached document renders and the local search index from browser IndexedDB.",
	"settings.clearCache.button": "Clear cache",

	// PowerPoint viewer controls
	"ppt.previous": "Previous",
	"ppt.previousAria": "Previous slide",
	"ppt.prevShort": "Prev",
	"ppt.next": "Next",
	"ppt.nextAria": "Next slide",
	"ppt.slideLabel": "Slide",
	"ppt.jumpAria": "Jump to slide number",
	"ppt.thumbnails": "Thumbnails",
	"ppt.thumbnailsAria": "Toggle slide thumbnails",
	"ppt.equations": "Equations",
	"ppt.equationsAria": "Toggle slide equations",
	"ppt.equationsHeader": "Slide equations (click to copy LaTeX)",
	"ppt.speakerNotes": "Speaker notes",
	"ppt.copySlideLink": "Copy slide link",
	"ppt.copiedSlideLink": "Copied slide link.",
	"ppt.copyNotesWithLink": "Copy with slide link",
	"ppt.copiedNotesWithLink": "Copied speaker notes with link.",
	"ppt.noSpeakerNotes": "No speaker notes for this slide.",
	"ppt.focus": "Focus",
	"ppt.focusAria": "Toggle focus mode",
	"ppt.focusControlsAria": "Focus mode controls",
	"ppt.exitFocus": "Exit focus",
	"ppt.exitFocusAria": "Exit focus mode",
} as const;

export type TranslationKey = keyof typeof EN_STRINGS;

const KO_STRINGS: Record<TranslationKey, string> = {
	// Toolbar actions & labels
	"toolbar.pageView": "페이지 보기",
	"toolbar.continuousView": "연속 보기",
	"toolbar.smartDarkMode": "스마트 다크 모드",
	"toolbar.originalColors": "원본 색상",
	"toolbar.zoomIn": "확대",
	"toolbar.zoomOut": "축소",
	"toolbar.zoomFit": "너비 맞춤",
	"toolbar.searchPlaceholder": "문서 내 검색...",
	"toolbar.searchToggle": "문서 내 찾기",
	"toolbar.searchPrevious": "이전 일치 항목",
	"toolbar.searchNext": "다음 일치 항목",
	"toolbar.searchClose": "검색 닫기",
	"toolbar.searchNoMatches": "0 / 0",
	"toolbar.outline": "목차",
	"toolbar.speakerNotes": "발표자 노트",
	"toolbar.copyMarkdown": "마크다운 복사",
	"toolbar.createCompanionNote": "컴패니언 노트 생성",
	"toolbar.openInDefaultApp": "기본 앱으로 열기",
	"toolbar.sanitizedBadge": "안전 처리됨",
	"toolbar.macrosStrippedBadge": "매크로 제거됨",
	"toolbar.sanitizedTooltip": "활성 콘텐츠가 안전하게 처리되었습니다: {details}",

	// Toast messages
	"toast.latexCopied": "LaTeX 수식을 클립보드에 복사했습니다.",
	"toast.markdownCopied": "마크다운을 클립보드에 복사했습니다.",
	"toast.markdownUnavailable": "이 문서에서는 마크다운 내보내기를 지원하지 않습니다.",
	"toast.companionNoteCreated": "컴패니언 노트를 생성했습니다: {path}",
	"toast.companionNoteOpened": "기존 컴패니언 노트를 열었습니다: {path}",
	"toast.companionNoteFailed": "컴패니언 노트를 생성하지 못했습니다.",
	"toast.openDefaultAppFailed": "기본 앱으로 파일을 열지 못했습니다.",
	"toast.cacheCleared": "오프라인 캐시와 검색 인덱스를 삭제했습니다.",

	// Embeds (Reading View & Live Preview)
	"embed.openAtLocation": "해당 위치로 열기",
	"embed.loading": "미리보기 불러오는 중...",
	"embed.locked": "암호로 보호된 문서입니다. 열어서 잠금을 해제하세요.",
	"embed.error": "미리보기를 렌더링하지 못했습니다.",
	"embed.firstSheet": "첫 번째 시트",

	// File explorer context menu
	"menu.createCompanionNote": "컴패니언 마크다운 노트 생성",
	"menu.exportToMarkdown": "마크다운으로 내보내기",

	// Password modal
	"password.title": "비밀번호 필요",
	"password.description": "\"{name}\" 문서를 열려면 비밀번호를 입력하세요.",
	"password.incorrectDescription": "비밀번호가 올바르지 않습니다. \"{name}\"의 비밀번호를 다시 입력하세요.",
	"password.placeholder": "문서 비밀번호",
	"password.submit": "열기",
	"password.cancel": "취소",

	// Vault search modal
	"vaultSearch.title": "오피스 및 한글 문서 전체 검색",
	"vaultSearch.placeholder": "Word, PowerPoint, Excel, 한글 문서를 검색하세요...",
	"vaultSearch.empty": "검색어를 입력하면 색인된 오피스 및 한글 문서를 찾습니다.",
	"vaultSearch.noResults": "일치하는 오피스 또는 한글 문서가 없습니다.",
	"vaultSearch.indexing": "백그라운드에서 문서를 색인하는 중...",
	"vaultSearch.indexingProgress": "문서 색인 중 ({done} / {total})...",
	"vaultSearch.indexedCount": "{count}개 문서 색인됨",
	"vaultSearch.reindex": "다시 색인",

	// Viewer states & errors
	"view.loading": "문서를 불러오는 중...",
	"view.emptyTitle": "열린 문서가 없습니다",
	"view.placeholderTitle": "뷰어 엔진이 아직 등록되지 않았습니다",
	"view.placeholderDesc": ".{ext} ({size}) 형식의 렌더러가 아직 등록되지 않았습니다. 기본 앱으로 열어 확인할 수 있습니다.",
	"view.passwordCancelledTitle": "암호로 보호된 문서",
	"view.passwordCancelledDesc": "이 문서를 보려면 비밀번호가 필요합니다.",
	"view.retryUnlock": "비밀번호 입력",
	"view.errorCorruptedTitle": "문서를 읽을 수 없습니다",
	"view.errorCorruptedDesc": "파일이 손상되었거나 불완전합니다.",
	"view.errorUnsupportedTitle": "지원하지 않는 문서 구조",
	"view.errorUnsupportedDesc": "오프라인에서 렌더링할 수 없는 구조가 포함되어 있습니다.",
	"view.errorGenericTitle": "문서 렌더링 실패",
	"view.outlineEmpty": "목차 항목 없음",

	// Commands
	"command.toggleSmartDark": "스마트 다크 모드 전환",
	"command.clearCache": "오프라인 뷰어 캐시 삭제",
	"command.searchVault": "오피스 및 한글 문서 전체 검색",
	"command.createCompanionNote": "컴패니언 마크다운 노트 생성",
	"command.exportToMarkdown": "마크다운으로 내보내기",

	// Settings headings & items
	"settings.sectionFormats": "지원 파일 형식",
	"settings.sectionDisplay": "화면 및 상호작용",
	"settings.sectionSearch": "검색 및 컴패니언 노트",
	"settings.sectionStorage": "오프라인 저장소",

	"settings.enableWord.name": "Word 문서",
	"settings.enableWord.desc": "DOCX, DOCM, DOTX, DOTM, DOC 파일을 지원합니다. 확장자 등록 변경은 Obsidian 재시작 후 적용됩니다.",
	"settings.enablePpt.name": "PowerPoint 프레젠테이션",
	"settings.enablePpt.desc": "PPTX, PPTM, PPSX, POTX, POTM, PPT 파일을 지원합니다. 확장자 등록 변경은 Obsidian 재시작 후 적용됩니다.",
	"settings.enableExcel.name": "Excel 통합 문서",
	"settings.enableExcel.desc": "XLSX, XLSM, XLTX, XLTM, XLS 파일을 지원합니다. 확장자 등록 변경은 Obsidian 재시작 후 적용됩니다.",
	"settings.enableCsvTsv.name": "CSV 및 TSV 표",
	"settings.enableCsvTsv.desc": "CSV와 TSV 파일을 스프레드시트로 엽니다. 확장자 등록 변경은 Obsidian 재시작 후 적용됩니다.",
	"settings.enableHwp.name": "한글 문서",
	"settings.enableHwp.desc": "HWP 및 HWPX 파일을 오프라인으로 엽니다. 확장자 등록 변경은 Obsidian 재시작 후 적용됩니다.",
	"settings.enableTiff.name": "TIFF 이미지",
	"settings.enableTiff.desc": "단일 및 다중 페이지 TIF, TIFF 파일을 지원합니다. 확장자 등록 변경은 Obsidian 재시작 후 적용됩니다.",

	"settings.defaultThemeMode.name": "기본 문서 색상 모드",
	"settings.defaultThemeMode.desc": "기본적으로 원본 문서 색상을 유지하거나 스마트 다크 모드로 반전해 표시합니다.",
	"settings.defaultThemeMode.original": "원본 색상",
	"settings.defaultThemeMode.smartDark": "스마트 다크 모드",

	"settings.defaultWordLayout.name": "기본 Word 레이아웃",
	"settings.defaultWordLayout.desc": "Word 문서를 페이지 단위 또는 연속 스크롤 방식으로 표시합니다.",
	"settings.defaultWordLayout.page": "페이지 보기",
	"settings.defaultWordLayout.continuous": "연속 보기",

	"settings.enableMathClickCopy.name": "수식 클릭 시 LaTeX 복사",
	"settings.enableMathClickCopy.desc": "문서 내 수식을 클릭하면 변환된 LaTeX 코드를 클립보드에 복사합니다.",

	"settings.enableBackgroundSearchIndex.name": "백그라운드 전체 텍스트 검색 색인",
	"settings.enableBackgroundSearchIndex.desc": "볼트에 캐시 파일을 남기지 않고 브라우저 IndexedDB에 오피스 문서를 색인합니다.",

	"settings.companionNoteFolder.name": "컴패니언 노트 저장 폴더",
	"settings.companionNoteFolder.desc": "수동으로 생성한 컴패니언 노트를 저장할 폴더입니다. 비워 두면 원본 파일과 같은 폴더에 저장합니다.",
	"settings.companionNoteFolder.placeholder": "원본 파일과 같은 폴더",

	"settings.clearCache.name": "오프라인 캐시 삭제",
	"settings.clearCache.desc": "브라우저 IndexedDB에 저장된 문서 캐시와 로컬 검색 인덱스를 모두 삭제합니다.",
	"settings.clearCache.button": "캐시 삭제",

	// PowerPoint viewer controls
	"ppt.previous": "이전",
	"ppt.previousAria": "이전 슬라이드",
	"ppt.prevShort": "이전",
	"ppt.next": "다음",
	"ppt.nextAria": "다음 슬라이드",
	"ppt.slideLabel": "슬라이드",
	"ppt.jumpAria": "이동할 슬라이드 번호 입력",
	"ppt.thumbnails": "썸네일",
	"ppt.thumbnailsAria": "슬라이드 썸네일 표시 전환",
	"ppt.equations": "수식 바",
	"ppt.equationsAria": "하단 수식 바 표시 전환",
	"ppt.equationsHeader": "슬라이드 수식 (클릭하여 LaTeX 복사)",
	"ppt.speakerNotes": "발표자 노트",
	"ppt.copySlideLink": "슬라이드 링크 복사",
	"ppt.copiedSlideLink": "슬라이드 링크를 복사했습니다.",
	"ppt.copyNotesWithLink": "링크와 함께 복사",
	"ppt.copiedNotesWithLink": "발표자 노트와 슬라이드 링크를 복사했습니다.",
	"ppt.noSpeakerNotes": "이 슬라이드에는 발표자 노트가 없습니다.",
	"ppt.focus": "집중 모드",
	"ppt.focusAria": "집중 모드 전환",
	"ppt.focusControlsAria": "집중 모드 컨트롤",
	"ppt.exitFocus": "집중 종료",
	"ppt.exitFocusAria": "집중 모드 종료",
};

export const TRANSLATIONS: Readonly<Record<LocaleCode, Readonly<Record<TranslationKey, string>>>> = {
	en: EN_STRINGS,
	ko: KO_STRINGS,
};

function detectObsidianLanguage(): string {
	try {
		if (typeof requireApiVersion === "function" && requireApiVersion("1.8.7")) {
			const lang = getLanguage();
			if (typeof lang === "string" && lang.length > 0) {
				return lang;
			}
		}
	} catch {
		// Safe fallback for unit tests or pre-1.8.7 Obsidian hosts.
	}
	return "en";
}

export function resolveLocale(overrideLang?: string): LocaleCode {
	const raw = (overrideLang ?? detectObsidianLanguage()).trim().toLowerCase();
	if (raw.startsWith("ko")) {
		return "ko";
	}
	return "en";
}

export function t(
	key: TranslationKey,
	params?: Record<string, string | number>,
	locale?: LocaleCode
): string {
	const activeLocale = locale ?? resolveLocale();
	const template = TRANSLATIONS[activeLocale][key] ?? TRANSLATIONS.en[key];
	if (!params) {
		return template;
	}
	return template.replace(/\{(\w+)\}/g, (_match, token: string) => {
		const value = params[token];
		return value !== undefined ? String(value) : `{${token}}`;
	});
}
