import type { DocumentOutlineItem } from "../../contracts/types";

export type LegacyDocSourceKind = "ms-doc" | "rtf" | "fallback";

export type LegacyDocAlignment = "left" | "center" | "right" | "justify";

export interface LegacyDocImage {
	id: string;
	picLocation: number;
	data: Uint8Array;
	mimeType: string;
	ext: string;
	widthTwips?: number;
	heightTwips?: number;
	blipType?: number;
}

export interface LegacyDocRunStyle {
	bold?: boolean;
	italic?: boolean;
	strike?: boolean;
	underline?: boolean;
	underlineStyle?: number;
	script?: "sup" | "sub";
	fontSizePt?: number;
	color?: string;
	fontIndex?: number;
	fontName?: string;
	isSpecial?: boolean;
	picLocation?: number;
}

export interface LegacyDocRun {
	text: string;
	style: LegacyDocRunStyle;
	imageId?: string;
}

export interface LegacyDocParagraphBlock {
	kind: "paragraph";
	id?: string;
	alignment?: LegacyDocAlignment;
	indentLeftPt?: number;
	spaceBeforePt?: number;
	spaceAfterPt?: number;
	runs: LegacyDocRun[];
}

export interface LegacyDocHeadingBlock {
	kind: "heading";
	id: string;
	level: 1 | 2 | 3 | 4 | 5 | 6;
	alignment?: LegacyDocAlignment;
	runs: LegacyDocRun[];
}

export interface LegacyDocListItem {
	level: number;
	ordered: boolean;
	marker?: string;
	runs: LegacyDocRun[];
}

export interface LegacyDocListBlock {
	kind: "list";
	ordered: boolean;
	items: LegacyDocListItem[];
}

export interface LegacyDocTableCell {
	paragraphs: LegacyDocParagraphBlock[];
	isHeader?: boolean;
}

export interface LegacyDocTableRow {
	cells: LegacyDocTableCell[];
	isHeader?: boolean;
}

export interface LegacyDocTableBlock {
	kind: "table";
	rows: LegacyDocTableRow[];
}

export interface LegacyDocPageBreakBlock {
	kind: "page-break";
}

export interface LegacyDocImageBlock {
	kind: "image";
	image: LegacyDocImage;
	alt?: string;
}

export type LegacyDocBlock =
	| LegacyDocParagraphBlock
	| LegacyDocHeadingBlock
	| LegacyDocListBlock
	| LegacyDocTableBlock
	| LegacyDocPageBreakBlock
	| LegacyDocImageBlock;

export interface LegacyDocFootnote {
	index: number;
	cpRef?: number;
	text: string;
	runs: LegacyDocRun[];
}

export interface LegacyDocHeaderFooter {
	text: string;
	runs: LegacyDocRun[];
}

export interface LegacyDocBookmark {
	name: string;
	cpStart: number;
}

export interface LegacyDocRenderOptions {
	doc?: Document;
	showHeaders?: boolean;
	showFootnotes?: boolean;
	createObjectUrl?: (image: LegacyDocImage) => string;
	onImageRendered?: (imgEl: HTMLImageElement, image: LegacyDocImage) => void;
}

export interface LegacyDocDocument {
	readonly sourceKind: LegacyDocSourceKind;
	readonly blocks: LegacyDocBlock[];
	readonly footnotes: LegacyDocFootnote[];
	readonly headers: LegacyDocHeaderFooter[];
	readonly bookmarks: LegacyDocBookmark[];
	readonly images: LegacyDocImage[];
	readonly fonts: string[];
	readonly outline: DocumentOutlineItem[];
	toMarkdown(): string;
	toPlainText(): string;
	renderToDom(container: HTMLElement, options?: LegacyDocRenderOptions): void;
}
