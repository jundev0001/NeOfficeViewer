export {
	buildOpenLinkTarget,
	findOfficeEmbedSpansInMarkdown,
	formatEmbedBadgeLabel,
	parseOfficeEmbedLink,
	resolveDefaultEmbedTarget,
	type OfficeEmbedSpan,
	type ParsedOfficeEmbedLink,
} from "./embed-parser";
export {
	EmbedCardController,
	type EmbedCardOptions,
	type EmbedHostContext,
} from "./embed-renderer";
export {
	extractOfficeHoverTarget,
	OfficeLinkHoverPreviewController,
	type ExtractedOfficeHoverTarget,
	type HoverPreviewOptions,
} from "./hover-preview";
export {
	buildLivePreviewEmbedDecorations,
	createLivePreviewEmbedExtension,
	NeOfficeEmbedWidget,
} from "./live-preview-embed";
export { createOfficeEmbedPostProcessor } from "./reading-embed";
