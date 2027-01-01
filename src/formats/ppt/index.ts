import type {
	EmbedSubpathTarget,
	FormatRenderContext,
	FormatRendererAdapter,
	FormatRendererCapabilities,
	FormatRenderSession,
	IndexedDocumentRecord,
	IndexedDocumentSection,
	OfficeExtension,
	PptExtension,
} from "../../contracts/types";
import { detectOfficeEncryption } from "../../core/ooxml";
import {
	buildDocumentCacheKey,
	SharedDocumentCache,
	type CachedDocumentLease,
} from "../../utils/document-cache";
import { clamp, getFileTitle } from "../../utils/dom";
import { loadLegacyPptDeck } from "./legacy-ppt-loader";
import { loadOdpDeck } from "./odp-loader";
import { PptRenderSession } from "./ppt-session";
import { loadPptxDeck, type LoadedPptDeck } from "./pptx-loader";

const PPT_EXTENSIONS: readonly PptExtension[] = ["pptx", "pptm", "ppsx", "potx", "potm", "ppt", "odp"];

const pptDeckCache = new SharedDocumentCache<LoadedPptDeck>({
	maxIdleEntries: 3,
	maxIdleBytes: 96 * 1024 * 1024,
	dispose: (deck) => deck.disposeDeck(),
});

const loadDeckForExtension = (
	data: ArrayBuffer,
	extension: OfficeExtension,
	password?: string,
	requestPassword?: (reason?: string) => Promise<string | null>
): Promise<LoadedPptDeck> =>
	extension === "odp"
		? loadOdpDeck(data)
		: extension === "ppt"
			? loadLegacyPptDeck(data, { extension, password, requestPassword })
			: loadPptxDeck(data, { extension, password, requestPassword });

const acquireDeckLease = (context: FormatRenderContext): Promise<CachedDocumentLease<LoadedPptDeck>> => {
	const cacheable =
		context.password === undefined &&
		!detectOfficeEncryption(new Uint8Array(context.data)).isEncrypted;
	return pptDeckCache.acquire(
		buildDocumentCacheKey(context.extension, context.filePath, context.data),
		context.filePath,
		() => loadDeckForExtension(context.data, context.extension, context.password, context.requestPassword),
		cacheable,
		Math.max(context.data.byteLength * 2, 256 * 1024)
	);
};

export class PptFormatAdapter implements FormatRendererAdapter {
	readonly id = "ppt";
	readonly family = "ppt" as const;
	readonly extensions: readonly OfficeExtension[] = PPT_EXTENSIONS;
	readonly capabilities: FormatRendererCapabilities = {
		supportsLayoutToggle: false,
		supportsSpeakerNotes: true,
		supportsOutline: true,
		supportsSearch: true,
		supportsMarkdownExport: true,
		supportsZoom: true,
	};

	async render(context: FormatRenderContext): Promise<FormatRenderSession> {
		const lease = await acquireDeckLease(context);
		let session: PptRenderSession | null = null;
		try {
			const deck = lease.value;
			context.onSanitizationReport?.(deck.sanitizationReport);
			session = new PptRenderSession({
				containerEl: context.containerEl,
				filePath: context.filePath,
				deck,
				themeMode: context.themeMode,
				enableMathClickCopy: context.enableMathClickCopy,
				initialRailVisible: context.initialPptRailVisible,
				initialEquationsBarVisible: context.initialPptEquationsBarVisible,
				onRailToggle: context.onPptRailToggle,
				onEquationsBarToggle: context.onPptEquationsBarToggle,
				onOutlineChange: context.onOutlineChange,
				onReleaseDeck: () => lease.release(),
			});
			if (context.initialTarget && context.initialTarget.kind !== "none") {
				session.navigateTo(context.initialTarget);
			}
			return session;
		} catch (error) {
			try {
				session?.destroy();
			} finally {
				lease.release();
			}
			throw error;
		}
	}

	async renderEmbed(context: FormatRenderContext & { target: EmbedSubpathTarget }): Promise<FormatRenderSession> {
		const lease = await acquireDeckLease(context);
		try {
			const deck = lease.value;
			context.onSanitizationReport?.(deck.sanitizationReport);
			const total = Math.max(1, deck.slides.length);
			if (context.target.kind === "slide-range") {
				const startIndex = clamp(context.target.startSlide - 1, 0, total - 1);
				const endIndex = clamp(context.target.endSlide - 1, startIndex, total - 1);
				return new PptRenderSession({
					containerEl: context.containerEl,
					filePath: context.filePath,
					deck,
					themeMode: context.themeMode,
					enableMathClickCopy: context.enableMathClickCopy,
					embedRange: { startIndex, endIndex },
					onReleaseDeck: () => lease.release(),
				});
			}
			const slideIdx = context.target.kind === "slide" ? clamp(context.target.slide - 1, 0, total - 1) : 0;
			return new PptRenderSession({
				containerEl: context.containerEl,
				filePath: context.filePath,
				deck,
				themeMode: context.themeMode,
				enableMathClickCopy: context.enableMathClickCopy,
				embedSingle: true,
				embedRange: { startIndex: slideIdx, endIndex: slideIdx },
				onReleaseDeck: () => lease.release(),
			});
		} catch (error) {
			lease.release();
			throw error;
		}
	}

	async extractIndexData(
		data: ArrayBuffer,
		filePath: string,
		extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null> {
		let deck: LoadedPptDeck | null = null;
		try {
			deck = await loadDeckForExtension(data, extension);
			const sections: IndexedDocumentSection[] = deck.slides.map((slide) => ({
				locationLabel: `Slide ${slide.slideNumber}`,
				subpath: `#slide=${slide.slideNumber}`,
				text: [slide.title, slide.bodyText, ...slide.equations.map((e) => e.latex), slide.speakerNotes]
					.filter(Boolean)
					.join("\n")
					.trim(),
			}));
			return {
				path: filePath,
				mtime,
				size,
				family: "ppt",
				title: deck.slides[0]?.title || getFileTitle(filePath),
				sections,
			};
		} catch {
			return null;
		} finally {
			deck?.disposeDeck();
		}
	}
}

export const pptFormatAdapter = new PptFormatAdapter();

export { loadLegacyPptDeck } from "./legacy-ppt-loader";
export { loadOdpDeck } from "./odp-loader";
export { PptRenderSession, type PptSessionInit } from "./ppt-session";
export {
	decryptPptBytesIfNeeded,
	loadPptxDeck,
	patchUnsupportedPptxMathInSlideXml,
	PPT_MATH_MARKER_PREFIX,
	PPT_MATH_MARKER_SUFFIX,
	type LoadedPptDeck,
	type PptLoadOptions,
	type PptMathPlaceholder,
	type PptSlideModel,
} from "./pptx-loader";
