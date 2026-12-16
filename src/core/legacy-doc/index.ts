export { FIB_FCLCB_INDEX, parseFib, type FcLcbPair, type LegacyDocFib } from "./fib";
export { parseLegacyDoc } from "./parser";
export { extractLegacyPicture } from "./pictures";
export {
	decodeCompressedWordBytes,
	mapFcRangeToCpRanges,
	parsePieceTable,
	type CpRange,
	type PieceTableResult,
	type TextPiece,
} from "./piece-table";
export {
	assignHeadingIdsAndBuildOutline,
	renderLegacyDocToDom,
	renderLegacyDocToMarkdown,
	renderLegacyDocToPlainText,
	runsToPlainText,
	slugifyHeading,
} from "./renderer";
export {
	extractFallbackBlocksFromBinary,
	isRtfDocument,
	parseRtfBlocks,
} from "./rtf-fallback";
export {
	applyChpxGrpprl,
	applyPapxGrpprl,
	parseBookmarks,
	parseChpxSpans,
	parseFontTable,
	parseFootnoteRanges,
	parsePapxSpans,
	parseStyleSheet,
	type CpStyledSpan,
	type FootnoteRange,
	type ParagraphProps,
	type StyleSheetEntry,
	type StyleSheetMap,
} from "./sprm-fkp";
export type {
	LegacyDocAlignment,
	LegacyDocBlock,
	LegacyDocBookmark,
	LegacyDocDocument,
	LegacyDocFootnote,
	LegacyDocHeaderFooter,
	LegacyDocHeadingBlock,
	LegacyDocImage,
	LegacyDocImageBlock,
	LegacyDocListBlock,
	LegacyDocListItem,
	LegacyDocPageBreakBlock,
	LegacyDocParagraphBlock,
	LegacyDocRenderOptions,
	LegacyDocRun,
	LegacyDocRunStyle,
	LegacyDocSourceKind,
	LegacyDocTableBlock,
	LegacyDocTableCell,
	LegacyDocTableRow,
} from "./types";
