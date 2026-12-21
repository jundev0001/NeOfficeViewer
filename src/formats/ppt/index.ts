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
import { loadLegacyPptDeck } from "./legacy-ppt-loader";
import { PptRenderSession } from "./ppt-session";
import { loadPptxDeck, type LoadedPptDeck } from "./pptx-loader";

const PPT_EXTENSIONS: readonly PptExtension[] = [
	"pptx",
	"pptm",
	"ppsx",
	"potx",
	"potm",
	"ppt",
];

async function loadDeckForExtension(
	data: ArrayBuffer,
	extension: OfficeExtension,
	password?: string,
	requestPassword?: (reason?: string) => Promise<string | null>
): Promise<LoadedPptDeck> {
	if (extension === "ppt") {
		return loadLegacyPptDeck(data, { extension, password, requestPassword });
	}
	return loadPptxDeck(data, { extension, password, requestPassword });
}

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
		const deck = await loadDeckForExtension(
			context.data,
			context.extension,
			context.password,
			context.requestPassword
		);

		context.onSanitizationReport?.(deck.sanitizationReport);

		const session = new PptRenderSession({
			containerEl: context.containerEl,
			filePath: context.filePath,
			deck,
			themeMode: context.themeMode,
			enableMathClickCopy: context.enableMathClickCopy,
			onOutlineChange: context.onOutlineChange,
		});

		if (context.initialTarget && context.initialTarget.kind !== "none") {
			session.navigateTo(context.initialTarget);
		}

		return session;
	}

	async renderEmbed(
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	): Promise<FormatRenderSession> {
		const deck = await loadDeckForExtension(
			context.data,
			context.extension,
			context.password,
			context.requestPassword
		);

		context.onSanitizationReport?.(deck.sanitizationReport);

		const total = Math.max(1, deck.slides.length);
		if (context.target.kind === "slide-range") {
			const startIndex = Math.max(0, Math.min(total - 1, context.target.startSlide - 1));
			const endIndex = Math.max(
				startIndex,
				Math.min(total - 1, context.target.endSlide - 1)
			);
			return new PptRenderSession({
				containerEl: context.containerEl,
				filePath: context.filePath,
				deck,
				themeMode: context.themeMode,
				enableMathClickCopy: context.enableMathClickCopy,
				embedRange: { startIndex, endIndex },
			});
		}

		const slideIdx =
			context.target.kind === "slide"
				? Math.max(0, Math.min(total - 1, context.target.slide - 1))
				: 0;

		const session = new PptRenderSession({
			containerEl: context.containerEl,
			filePath: context.filePath,
			deck,
			themeMode: context.themeMode,
			enableMathClickCopy: context.enableMathClickCopy,
			embedSingle: true,
			embedRange: { startIndex: slideIdx, endIndex: slideIdx },
		});
		return session;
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
			const sections: IndexedDocumentSection[] = deck.slides.map((slide) => {
				const parts: string[] = [];
				if (slide.title) {
					parts.push(slide.title);
				}
				if (slide.bodyText) {
					parts.push(slide.bodyText);
				}
				for (const eq of slide.equations) {
					parts.push(eq.latex);
				}
				if (slide.speakerNotes) {
					parts.push(slide.speakerNotes);
				}
				return {
					locationLabel: `Slide ${slide.slideNumber}`,
					subpath: `#slide=${slide.slideNumber}`,
					text: parts.join("\n").trim(),
				};
			});

			const fileName = filePath.split("/").pop() ?? filePath;
			const title = deck.slides[0]?.title || fileName.replace(/\.[^.]+$/, "");
			return {
				path: filePath,
				mtime,
				size,
				family: "ppt",
				title,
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
