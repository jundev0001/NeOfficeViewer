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
	buildLivePreviewEmbedDecorations,
	createLivePreviewEmbedExtension,
	NeOfficeEmbedWidget,
} from "./live-preview-embed";
export { createOfficeEmbedPostProcessor } from "./reading-embed";
