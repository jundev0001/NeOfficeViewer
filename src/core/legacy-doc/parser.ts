import * as CFB from "cfb";
import { CorruptedDocumentError, PasswordRequiredError } from "../../contracts/types";
import { parseFib } from "./fib";
import { extractLegacyPicture } from "./pictures";
import { parsePieceTable } from "./piece-table";
import {
	assignHeadingIdsAndBuildOutline,
	renderLegacyDocToDom,
	renderLegacyDocToMarkdown,
	renderLegacyDocToPlainText,
} from "./renderer";
import {
	extractFallbackBlocksFromBinary,
	isRtfDocument,
	parseRtfBlocks,
} from "./rtf-fallback";
import {
	parseBookmarks,
	parseChpxSpans,
	parseFontTable,
	parseFootnoteRanges,
	parsePapxSpans,
	parseStyleSheet,
	type CpStyledSpan,
	type ParagraphProps,
	type StyleSheetMap,
} from "./sprm-fkp";
import type {
	LegacyDocBlock,
	LegacyDocBookmark,
	LegacyDocDocument,
	LegacyDocFootnote,
	LegacyDocHeaderFooter,
	LegacyDocImage,
	LegacyDocListItem,
	LegacyDocParagraphBlock,
	LegacyDocRenderOptions,
	LegacyDocRun,
	LegacyDocRunStyle,
	LegacyDocSourceKind,
	LegacyDocTableCell,
	LegacyDocTableRow,
} from "./types";

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
	if (input instanceof Uint8Array) {
		return input;
	}
	return new Uint8Array(input);
}

function toStreamBytes(content: CFB.CFB$Blob | undefined): Uint8Array | null {
	if (!content) {
		return null;
	}
	if (content instanceof Uint8Array) {
		return content;
	}
	return new Uint8Array(content);
}

function findCfbStream(container: CFB.CFB$Container, streamName: string): Uint8Array | null {
	const direct = CFB.find(container, `/${streamName}`) ?? CFB.find(container, streamName);
	if (direct) {
		return toStreamBytes(direct.content);
	}
	const targetLower = streamName.toLowerCase();
	for (let i = 0; i < container.FileIndex.length; i += 1) {
		const entry = container.FileIndex[i];
		if (entry && entry.name.toLowerCase() === targetLower) {
			return toStreamBytes(entry.content);
		}
	}
	return null;
}

function stylesMatch(a: LegacyDocRunStyle, b: LegacyDocRunStyle): boolean {
	return (
		Boolean(a.bold) === Boolean(b.bold) &&
		Boolean(a.italic) === Boolean(b.italic) &&
		Boolean(a.strike) === Boolean(b.strike) &&
		Boolean(a.underline) === Boolean(b.underline) &&
		a.script === b.script &&
		a.fontSizePt === b.fontSizePt &&
		a.color === b.color &&
		a.fontIndex === b.fontIndex
	);
}

function resolveStyleAtCp(
	cp: number,
	chpxSpans: readonly CpStyledSpan<LegacyDocRunStyle>[],
	fonts: readonly string[]
): LegacyDocRunStyle {
	let merged: LegacyDocRunStyle = {};
	for (const span of chpxSpans) {
		if (span.cpStart > cp) {
			break;
		}
		if (cp >= span.cpStart && cp < span.cpEnd) {
			merged = { ...merged, ...span.props };
		}
	}
	if (merged.fontIndex !== undefined && fonts[merged.fontIndex]) {
		merged.fontName = fonts[merged.fontIndex];
	}
	return merged;
}

function resolvePapxAtCp(
	cp: number,
	papxSpans: readonly CpStyledSpan<ParagraphProps>[]
): ParagraphProps | undefined {
	let resolved: ParagraphProps | undefined;
	for (const span of papxSpans) {
		if (span.cpStart > cp) {
			break;
		}
		if (cp >= span.cpStart && cp < span.cpEnd) {
			resolved = span.props;
		}
	}
	return resolved;
}

interface RawParagraphSegment {
	cpStart: number;
	cpEnd: number;
	terminator: string;
	props: ParagraphProps;
	runs: LegacyDocRun[];
	hasPageBreakBefore: boolean;
}

interface FieldFilterState {
	depth: number;
	inInstructionStack: boolean[];
}

function buildRunsForRange(
	fullText: string,
	cpStart: number,
	cpEnd: number,
	chpxSpans: readonly CpStyledSpan<LegacyDocRunStyle>[],
	fonts: readonly string[],
	dataStream: Uint8Array | null,
	images: LegacyDocImage[],
	imageByLoc: Map<number, LegacyDocImage>,
	fieldState: FieldFilterState
): LegacyDocRun[] {
	const runs: LegacyDocRun[] = [];

	for (let cp = cpStart; cp < cpEnd; cp += 1) {
		const code = fullText.charCodeAt(cp);

		// MS-DOC field control characters: 0x13 (begin), 0x14 (separator), 0x15 (end)
		if (code === 0x13) {
			fieldState.depth += 1;
			fieldState.inInstructionStack.push(true);
			continue;
		}
		if (code === 0x14) {
			if (fieldState.inInstructionStack.length > 0) {
				fieldState.inInstructionStack[fieldState.inInstructionStack.length - 1] = false;
			}
			continue;
		}
		if (code === 0x15) {
			if (fieldState.depth > 0) {
				fieldState.depth -= 1;
			}
			fieldState.inInstructionStack.pop();
			continue;
		}

		// Skip field instruction codes (e.g. HYPERLINK, TOC, MERGEFIELD) while keeping display text.
		if (fieldState.inInstructionStack.some((flag) => flag)) {
			continue;
		}

		// Embedded picture or inline object marker (0x01 with sprmCFSpec + sprmCPicLocation)
		if (code === 0x01) {
			const style = resolveStyleAtCp(cp, chpxSpans, fonts);
			if (style.isSpecial && style.picLocation !== undefined && dataStream) {
				let img = imageByLoc.get(style.picLocation);
				if (!img) {
					const imageId = `doc-img-${images.length + 1}`;
					const extracted = extractLegacyPicture(dataStream, style.picLocation, imageId);
					if (extracted) {
						img = extracted;
						images.push(extracted);
						imageByLoc.set(style.picLocation, extracted);
					}
				}
				if (img) {
					runs.push({ text: "", style, imageId: img.id });
				}
			}
			continue;
		}

		// Skip Word auto-footnote/annotation markers and stray binary control chars.
		if (
			code === 0x02 ||
			code === 0x05 ||
			code === 0x08 ||
			code === 0x0e ||
			code === 0x00
		) {
			continue;
		}

		let ch: string;
		if (code === 0x0b) {
			ch = "\n";
		} else if (code === 0x09) {
			ch = "\t";
		} else if (code === 0x1e) {
			ch = "-";
		} else if (code === 0x1f) {
			continue;
		} else if (code < 0x20) {
			continue;
		} else {
			ch = fullText.charAt(cp);
		}

		const style = resolveStyleAtCp(cp, chpxSpans, fonts);
		const last = runs[runs.length - 1];
		if (last && !last.imageId && stylesMatch(last.style, style)) {
			last.text += ch;
		} else {
			runs.push({ text: ch, style });
		}
	}

	return runs;
}

function resolveHeadingLevel(
	props: ParagraphProps,
	styleSheet: StyleSheetMap
): number | undefined {
	if (props.outlineLevel !== undefined && props.outlineLevel >= 1 && props.outlineLevel <= 9) {
		return props.outlineLevel;
	}
	const styleEntry = styleSheet.byIstd.get(props.istd);
	if (styleEntry?.headingLevel && styleEntry.headingLevel >= 1 && styleEntry.headingLevel <= 9) {
		return styleEntry.headingLevel;
	}
	if (props.istd >= 1 && props.istd <= 9) {
		return props.istd;
	}
	return undefined;
}

const BULLET_PREFIX_PATTERN = /^([•●○▪▫■□◆◇★☆\-*–—])\s+(.+)$/;
const ORDERED_PREFIX_PATTERN = /^(\d+[.)]|[a-zA-Z][.)])\s+(.+)$/;

function detectExplicitListMarker(
	runs: LegacyDocRun[]
): { ordered: boolean; marker: string; strippedRuns: LegacyDocRun[] } | null {
	const first = runs[0];
	if (!first || first.imageId) {
		return null;
	}
	const bulletMatch = BULLET_PREFIX_PATTERN.exec(first.text);
	if (bulletMatch?.[1] && bulletMatch[2]) {
		const stripped: LegacyDocRun[] = [
			{ ...first, text: bulletMatch[2] },
			...runs.slice(1),
		];
		return { ordered: false, marker: bulletMatch[1], strippedRuns: stripped };
	}
	const orderedMatch = ORDERED_PREFIX_PATTERN.exec(first.text);
	if (orderedMatch?.[1] && orderedMatch[2]) {
		const stripped: LegacyDocRun[] = [
			{ ...first, text: orderedMatch[2] },
			...runs.slice(1),
		];
		return { ordered: true, marker: orderedMatch[1], strippedRuns: stripped };
	}
	return null;
}

function assembleBlocks(
	segments: readonly RawParagraphSegment[],
	styleSheet: StyleSheetMap,
	images: readonly LegacyDocImage[]
): LegacyDocBlock[] {
	const imageById = new Map<string, LegacyDocImage>();
	for (const img of images) {
		imageById.set(img.id, img);
	}

	const blocks: LegacyDocBlock[] = [];
	let pendingTableRows: LegacyDocTableRow[] = [];
	let currentRowCells: LegacyDocTableCell[] = [];
	let currentCellParas: LegacyDocParagraphBlock[] = [];

	let pendingListItems: LegacyDocListItem[] = [];
	let pendingListOrdered = false;

	const flushList = (): void => {
		if (pendingListItems.length > 0) {
			blocks.push({
				kind: "list",
				ordered: pendingListOrdered,
				items: pendingListItems,
			});
			pendingListItems = [];
		}
	};

	const flushTable = (): void => {
		if (currentCellParas.length > 0) {
			currentRowCells.push({ paragraphs: currentCellParas });
			currentCellParas = [];
		}
		if (currentRowCells.length > 0) {
			pendingTableRows.push({
				cells: currentRowCells,
				isHeader: pendingTableRows.length === 0,
			});
			currentRowCells = [];
		}
		if (pendingTableRows.length > 0) {
			blocks.push({ kind: "table", rows: pendingTableRows });
			pendingTableRows = [];
		}
	};

	for (const seg of segments) {
		const isCellOrRowMark = seg.terminator === "\x07";
		const inTable = Boolean(
			seg.props.inTable || seg.props.innerTableCell || isCellOrRowMark
		);

		if (inTable) {
			flushList();
			const isRowEnd = Boolean(
				seg.props.isTableRowEnd ||
					seg.props.innerTableRowEnd ||
					(isCellOrRowMark &&
						seg.runs.every((r) => !r.imageId && r.text.trim().length === 0) &&
						currentRowCells.length > 0 &&
						currentCellParas.length === 0)
			);

			if (isRowEnd) {
				if (currentCellParas.length > 0) {
					currentRowCells.push({ paragraphs: currentCellParas });
					currentCellParas = [];
				}
				if (currentRowCells.length > 0) {
					pendingTableRows.push({
						cells: currentRowCells,
						isHeader: pendingTableRows.length === 0,
					});
					currentRowCells = [];
				}
				continue;
			}

			currentCellParas.push({
				kind: "paragraph",
				alignment: seg.props.alignment,
				runs: seg.runs.length > 0 ? seg.runs : [{ text: "", style: {} }],
			});

			if (isCellOrRowMark) {
				currentRowCells.push({ paragraphs: currentCellParas });
				currentCellParas = [];
			}
			continue;
		}

		flushTable();

		if (seg.hasPageBreakBefore) {
			flushList();
			blocks.push({ kind: "page-break" });
		}

		const isOnlyPageBreak =
			seg.terminator === "\x0c" &&
			seg.runs.every((r) => !r.imageId && r.text.trim().length === 0);
		if (isOnlyPageBreak) {
			flushList();
			blocks.push({ kind: "page-break" });
			continue;
		}

		const hasAnyContent = seg.runs.some(
			(r) => Boolean(r.imageId) || r.text.trim().length > 0
		);
		if (!hasAnyContent) {
			flushList();
			continue;
		}

		// Standalone image paragraph
		if (seg.runs.length === 1 && seg.runs[0]?.imageId) {
			const img = imageById.get(seg.runs[0].imageId);
			if (img) {
				flushList();
				blocks.push({ kind: "image", image: img, alt: img.id });
				if (seg.terminator === "\x0c") {
					blocks.push({ kind: "page-break" });
				}
				continue;
			}
		}

		// Heading check (sprmPOutLvl or STSH / built-in istd 1..9)
		const headingLevel = resolveHeadingLevel(seg.props, styleSheet);
		if (headingLevel !== undefined) {
			flushList();
			const clamped = Math.min(6, Math.max(1, headingLevel)) as 1 | 2 | 3 | 4 | 5 | 6;
			blocks.push({
				kind: "heading",
				id: "",
				level: clamped,
				alignment: seg.props.alignment,
				runs: seg.runs,
			});
			if (seg.terminator === "\x0c") {
				blocks.push({ kind: "page-break" });
			}
			continue;
		}

		// List check (Word list format override ilfo > 0 or explicit bullet/numbered marker)
		const isSprmList = (seg.props.listFormatId ?? 0) > 0;
		const markerInfo = detectExplicitListMarker(seg.runs);
		if (isSprmList || markerInfo) {
			const ordered = markerInfo ? markerInfo.ordered : false;
			const itemRuns = markerInfo ? markerInfo.strippedRuns : seg.runs;
			const level = seg.props.listLevel ?? 0;

			if (pendingListItems.length > 0 && pendingListOrdered !== ordered) {
				flushList();
			}
			pendingListOrdered = ordered;
			pendingListItems.push({
				level,
				ordered,
				marker: markerInfo?.marker,
				runs: itemRuns,
			});
			if (seg.terminator === "\x0c") {
				flushList();
				blocks.push({ kind: "page-break" });
			}
			continue;
		}

		flushList();
		blocks.push({
			kind: "paragraph",
			alignment: seg.props.alignment,
			indentLeftPt: seg.props.indentLeftPt,
			spaceBeforePt: seg.props.spaceBeforePt,
			spaceAfterPt: seg.props.spaceAfterPt,
			runs: seg.runs,
		});

		if (seg.terminator === "\x0c") {
			blocks.push({ kind: "page-break" });
		}
	}

	flushList();
	flushTable();
	return blocks;
}

function createDocumentObject(
	sourceKind: LegacyDocSourceKind,
	blocks: LegacyDocBlock[],
	footnotes: LegacyDocFootnote[],
	headers: LegacyDocHeaderFooter[],
	bookmarks: LegacyDocBookmark[],
	images: LegacyDocImage[],
	fonts: string[]
): LegacyDocDocument {
	const outline = assignHeadingIdsAndBuildOutline(blocks);

	const docObj: LegacyDocDocument = {
		sourceKind,
		blocks,
		footnotes,
		headers,
		bookmarks,
		images,
		fonts,
		outline,
		toMarkdown(): string {
			return renderLegacyDocToMarkdown(blocks, footnotes, images);
		},
		toPlainText(): string {
			return renderLegacyDocToPlainText(blocks, footnotes, headers);
		},
		renderToDom(container: HTMLElement, options?: LegacyDocRenderOptions): void {
			renderLegacyDocToDom(docObj, container, options);
		},
	};

	return docObj;
}

/**
 * Pure-browser MS-DOC (Word 97–2003 `.doc`) binary parser with RTF-as-`.doc` detection,
 * encryption detection (`PasswordRequiredError`), piece table decoding (CP1252 + UTF-16LE),
 * PAPX/CHPX FKP SPRM formatting, StyleSheet headings, tables, embedded pictures, footnotes,
 * headers, bookmarks, and graceful corrupted-stream fallback.
 */
export function parseLegacyDoc(input: ArrayBuffer | Uint8Array): LegacyDocDocument {
	const bytes = toUint8Array(input);
	if (bytes.byteLength === 0) {
		throw new CorruptedDocumentError("Empty legacy Word document.", "doc");
	}

	// 1. Detect RTF files saved with a `.doc` extension (very common in real-world exports).
	if (isRtfDocument(bytes)) {
		const rtfBlocks = parseRtfBlocks(bytes);
		return createDocumentObject("rtf", rtfBlocks, [], [], [], [], []);
	}

	// 2. Parse OLE2 Compound File Binary container using cfb@1.2.2 in pure browser array mode.
	let container: CFB.CFB$Container;
	try {
		container = CFB.read(bytes, { type: "array" });
	} catch (err) {
		throw new CorruptedDocumentError(
			"Input is neither a valid OLE2 Compound File Binary nor an RTF document.",
			"doc",
			err
		);
	}

	const wordStream = findCfbStream(container, "WordDocument");
	if (!wordStream) {
		throw new CorruptedDocumentError(
			"OLE2 container does not contain a WordDocument stream.",
			"doc"
		);
	}

	// 3. Parse FIB header & check encryption bit immediately.
	const fib = parseFib(wordStream);
	if (fib.fEncrypted) {
		throw new PasswordRequiredError("doc", "missing", "Encrypted legacy Word document");
	}

	// 4. Select Table stream (1Table vs 0Table via FibBase.fWhichTblStm bit 0x0200).
	const primaryTableName = fib.fWhichTblStm ? "1Table" : "0Table";
	const fallbackTableName = fib.fWhichTblStm ? "0Table" : "1Table";
	const tableStream =
		findCfbStream(container, primaryTableName) ??
		findCfbStream(container, fallbackTableName);
	const dataStream = findCfbStream(container, "Data");

	// 5. Parse Clx Piece Table; gracefully fall back to binary text scan if missing/corrupted.
	const pieceTable = tableStream
		? parsePieceTable(wordStream, tableStream, fib.clx)
		: null;

	if (!pieceTable) {
		const fallbackBlocks = extractFallbackBlocksFromBinary(wordStream);
		return createDocumentObject("fallback", fallbackBlocks, [], [], [], [], []);
	}

	const safeTable = tableStream ?? new Uint8Array(0);
	const styleSheet = parseStyleSheet(safeTable, fib.stshf);
	const fonts = parseFontTable(safeTable, fib.sttbfFfn);
	const bookmarks = parseBookmarks(safeTable, fib.sttbfBkmk, fib.plcfBkf);
	const chpxSpans = parseChpxSpans(wordStream, safeTable, fib.plcfBteChpx, pieceTable.pieces);
	const papxSpans = parsePapxSpans(wordStream, safeTable, fib.plcfBtePapx, pieceTable.pieces);

	const { fullText } = pieceTable;
	const mainTextEnd =
		fib.ccpText > 0 ? Math.min(fib.ccpText, fullText.length) : fullText.length;

	const images: LegacyDocImage[] = [];
	const imageByLoc = new Map<number, LegacyDocImage>();

	// 6. Segment main document body [0, mainTextEnd) into paragraphs, cells, and page breaks.
	const segments: RawParagraphSegment[] = [];
	const fieldState: FieldFilterState = { depth: 0, inInstructionStack: [] };
	let paraStart = 0;

	for (let cp = 0; cp < mainTextEnd; cp += 1) {
		const code = fullText.charCodeAt(cp);
		if (code === 0x0d || code === 0x07 || code === 0x0c) {
			const terminator = String.fromCharCode(code);
			// In MS-DOC, paragraph PAPX covers through the paragraph terminator CP.
			const props =
				resolvePapxAtCp(cp, papxSpans) ??
				resolvePapxAtCp(paraStart, papxSpans) ?? { istd: 0 };
			const runs = buildRunsForRange(
				fullText,
				paraStart,
				cp,
				chpxSpans,
				fonts,
				dataStream,
				images,
				imageByLoc,
				fieldState
			);
			segments.push({
				cpStart: paraStart,
				cpEnd: cp + 1,
				terminator,
				props,
				runs,
				hasPageBreakBefore: Boolean(props.pageBreakBefore),
			});
			paraStart = cp + 1;
		}
	}

	if (paraStart < mainTextEnd) {
		const props = resolvePapxAtCp(paraStart, papxSpans) ?? { istd: 0 };
		const runs = buildRunsForRange(
			fullText,
			paraStart,
			mainTextEnd,
			chpxSpans,
			fonts,
			dataStream,
			images,
			imageByLoc,
			fieldState
		);
		segments.push({
			cpStart: paraStart,
			cpEnd: mainTextEnd,
			terminator: "",
			props,
			runs,
			hasPageBreakBefore: Boolean(props.pageBreakBefore),
		});
	}

	const blocks = assembleBlocks(segments, styleSheet, images);

	// 7. Extract footnotes from [ccpText, ccpText + ccpFtn).
	const footnotes: LegacyDocFootnote[] = [];
	if (fib.ccpFtn > 0 && mainTextEnd < fullText.length) {
		const footnoteRanges = parseFootnoteRanges(
			safeTable,
			fib.plcfFndRef,
			fib.plcfFndTxt,
			mainTextEnd,
			fib.ccpFtn
		);
		const fnFieldState: FieldFilterState = { depth: 0, inInstructionStack: [] };

		if (footnoteRanges.length > 0) {
			for (const range of footnoteRanges) {
				const safeEnd = Math.min(range.cpTxtEnd, fullText.length);
				const runs = buildRunsForRange(
					fullText,
					range.cpTxtStart,
					safeEnd,
					chpxSpans,
					fonts,
					dataStream,
					images,
					imageByLoc,
					fnFieldState
				);
				const text = runs.map((r) => r.text).join("").trim();
				if (text.length > 0) {
					footnotes.push({
						index: range.index,
						cpRef: range.cpRef,
						text,
						runs,
					});
				}
			}
		} else {
			// Fallback: split footnote subdocument text by \r
			const fnEnd = Math.min(mainTextEnd + fib.ccpFtn, fullText.length);
			let fnStart = mainTextEnd;
			for (let cp = mainTextEnd; cp <= fnEnd; cp += 1) {
				if (cp === fnEnd || fullText.charCodeAt(cp) === 0x0d) {
					const runs = buildRunsForRange(
						fullText,
						fnStart,
						cp,
						chpxSpans,
						fonts,
						dataStream,
						images,
						imageByLoc,
						fnFieldState
					);
					const text = runs.map((r) => r.text).join("").trim();
					if (text.length > 0) {
						footnotes.push({
							index: footnotes.length + 1,
							text,
							runs,
						});
					}
					fnStart = cp + 1;
				}
			}
		}
	}

	// 8. Extract header/footer text from [ccpText + ccpFtn, ccpText + ccpFtn + ccpHdd).
	const headers: LegacyDocHeaderFooter[] = [];
	if (fib.ccpHdd > 0) {
		const hddBase = mainTextEnd + fib.ccpFtn;
		const hddEnd = Math.min(hddBase + fib.ccpHdd, fullText.length);
		if (hddBase < hddEnd) {
			const hdrFieldState: FieldFilterState = { depth: 0, inInstructionStack: [] };
			let hdrStart = hddBase;
			for (let cp = hddBase; cp <= hddEnd; cp += 1) {
				if (cp === hddEnd || fullText.charCodeAt(cp) === 0x0d) {
					const runs = buildRunsForRange(
						fullText,
						hdrStart,
						cp,
						chpxSpans,
						fonts,
						dataStream,
						images,
						imageByLoc,
						hdrFieldState
					);
					const text = runs.map((r) => r.text).join("").trim();
					if (text.length > 0) {
						headers.push({ text, runs });
					}
					hdrStart = cp + 1;
				}
			}
		}
	}

	return createDocumentObject(
		"ms-doc",
		blocks,
		footnotes,
		headers,
		bookmarks,
		images,
		fonts
	);
}
