import * as CFB from "cfb";
import { CorruptedDocumentError, PasswordRequiredError } from "../../contracts/types";
import { parseFib } from "./fib";
import { extractLegacyPicture } from "./pictures";
import { parsePieceTable } from "./piece-table";
import { assignHeadingIdsAndBuildOutline, renderLegacyDocToDom, renderLegacyDocToMarkdown, renderLegacyDocToPlainText } from "./renderer";
import { extractFallbackBlocksFromBinary, isRtfDocument, parseRtfBlocks } from "./rtf-fallback";
import {
	parseBookmarks, parseChpxSpans, parseFontTable, parseFootnoteRanges, parsePapxSpans, parseStyleSheet,
	type CpStyledSpan, type ParagraphProps, type StyleSheetMap,
} from "./sprm-fkp";
import type {
	LegacyDocBlock, LegacyDocBookmark, LegacyDocDocument, LegacyDocFootnote, LegacyDocHeaderFooter,
	LegacyDocImage, LegacyDocListItem, LegacyDocParagraphBlock, LegacyDocRenderOptions,
	LegacyDocRun, LegacyDocRunStyle, LegacyDocSourceKind, LegacyDocTableCell, LegacyDocTableRow,
} from "./types";

const toBytes = (c: CFB.CFB$Blob | undefined): Uint8Array | null =>
	!c ? null : c instanceof Uint8Array ? c : new Uint8Array(c);

function findStream(container: CFB.CFB$Container, name: string): Uint8Array | null {
	const direct = CFB.find(container, `/${name}`) ?? CFB.find(container, name);
	if (direct) return toBytes(direct.content);
	const lower = name.toLowerCase();
	const entry = container.FileIndex.find((e) => e.name.toLowerCase() === lower);
	return entry ? toBytes(entry.content) : null;
}

const sameStyle = (a: LegacyDocRunStyle, b: LegacyDocRunStyle): boolean =>
	Boolean(a.bold) === Boolean(b.bold) && Boolean(a.italic) === Boolean(b.italic) &&
	Boolean(a.strike) === Boolean(b.strike) && Boolean(a.underline) === Boolean(b.underline) &&
	a.script === b.script && a.fontSizePt === b.fontSizePt && a.color === b.color && a.fontIndex === b.fontIndex;

function styleAt(cp: number, spans: readonly CpStyledSpan<LegacyDocRunStyle>[], fonts: readonly string[]): LegacyDocRunStyle {
	let merged: LegacyDocRunStyle = {};
	for (const s of spans) {
		if (s.cpStart > cp) break;
		if (cp >= s.cpStart && cp < s.cpEnd) merged = { ...merged, ...s.props };
	}
	if (merged.fontIndex !== undefined && fonts[merged.fontIndex]) merged.fontName = fonts[merged.fontIndex];
	return merged;
}

function papxAt(cp: number, spans: readonly CpStyledSpan<ParagraphProps>[]): ParagraphProps | undefined {
	let out: ParagraphProps | undefined;
	for (const s of spans) { if (s.cpStart > cp) break; if (cp >= s.cpStart && cp < s.cpEnd) out = s.props; }
	return out;
}

interface RawSegment { cpStart: number; cpEnd: number; term: string; props: ParagraphProps; runs: LegacyDocRun[]; }
interface RunBuilderCtx {
	fullText: string; chpx: readonly CpStyledSpan<LegacyDocRunStyle>[]; fonts: readonly string[];
	dataStream: Uint8Array | null; images: LegacyDocImage[]; imgByLoc: Map<number, LegacyDocImage>;
}

function buildRuns(ctx: RunBuilderCtx, cpStart: number, cpEnd: number, fieldStack: boolean[]): LegacyDocRun[] {
	const runs: LegacyDocRun[] = [];
	for (let cp = cpStart; cp < cpEnd; cp += 1) {
		const code = ctx.fullText.charCodeAt(cp);
		if (code === 0x13) { fieldStack.push(true); continue; }
		if (code === 0x14) { if (fieldStack.length > 0) fieldStack[fieldStack.length - 1] = false; continue; }
		if (code === 0x15) { fieldStack.pop(); continue; }
		if (fieldStack.some(Boolean)) continue;

		if (code === 0x01) {
			const st = styleAt(cp, ctx.chpx, ctx.fonts);
			if (st.isSpecial && st.picLocation !== undefined && ctx.dataStream) {
				let img = ctx.imgByLoc.get(st.picLocation);
				if (!img) {
					const extracted = extractLegacyPicture(ctx.dataStream, st.picLocation, `doc-img-${ctx.images.length + 1}`);
					if (extracted) { img = extracted; ctx.images.push(extracted); ctx.imgByLoc.set(st.picLocation, extracted); }
				}
				if (img) runs.push({ text: "", style: st, imageId: img.id });
			}
			continue;
		}
		if (code === 0x00 || code === 0x02 || code === 0x05 || code === 0x08 || code === 0x0e || code === 0x1f) continue;
		const ch = code === 0x0b ? "\n" : code === 0x09 ? "\t" : code === 0x1e ? "-" : code < 0x20 ? "" : ctx.fullText.charAt(cp);
		if (!ch) continue;

		const st = styleAt(cp, ctx.chpx, ctx.fonts);
		const last = runs[runs.length - 1];
		if (last && !last.imageId && sameStyle(last.style, st)) last.text += ch;
		else runs.push({ text: ch, style: st });
	}
	return runs;
}

const BULLET_RE = /^([•●○▪▫■□◆◇★☆\-*–—])\s+(.+)$/;
const ORDERED_RE = /^(\d+[.)]|[a-zA-Z][.)])\s+(.+)$/;

function detectListMarker(runs: LegacyDocRun[]): { ordered: boolean; marker: string; stripped: LegacyDocRun[] } | null {
	const first = runs[0];
	if (!first || first.imageId) return null;
	const bm = BULLET_RE.exec(first.text);
	if (bm?.[1] && bm[2]) return { ordered: false, marker: bm[1], stripped: [{ ...first, text: bm[2] }, ...runs.slice(1)] };
	const om = ORDERED_RE.exec(first.text);
	if (om?.[1] && om[2]) return { ordered: true, marker: om[1], stripped: [{ ...first, text: om[2] }, ...runs.slice(1)] };
	return null;
}

function resolveHeading(props: ParagraphProps, stsh: StyleSheetMap): number | undefined {
	if (props.outlineLevel && props.outlineLevel >= 1 && props.outlineLevel <= 9) return props.outlineLevel;
	const entry = stsh.byIstd.get(props.istd);
	if (entry?.headingLevel && entry.headingLevel >= 1 && entry.headingLevel <= 9) return entry.headingLevel;
	return props.istd >= 1 && props.istd <= 9 ? props.istd : undefined;
}

function assembleBlocks(segments: readonly RawSegment[], stsh: StyleSheetMap, images: readonly LegacyDocImage[]): LegacyDocBlock[] {
	const imgMap = new Map(images.map((i) => [i.id, i]));
	const blocks: LegacyDocBlock[] = [];
	let rows: LegacyDocTableRow[] = [], cells: LegacyDocTableCell[] = [], cellParas: LegacyDocParagraphBlock[] = [];
	let listItems: LegacyDocListItem[] = [], listOrdered = false;

	const flushList = (): void => { if (listItems.length > 0) { blocks.push({ kind: "list", ordered: listOrdered, items: listItems }); listItems = []; } };
	const flushRow = (): void => {
		if (cellParas.length > 0) { cells.push({ paragraphs: cellParas }); cellParas = []; }
		if (cells.length > 0) { rows.push({ cells, isHeader: rows.length === 0 }); cells = []; }
	};
	const flushTable = (): void => { flushRow(); if (rows.length > 0) { blocks.push({ kind: "table", rows }); rows = []; } };

	for (const seg of segments) {
		const isCellMark = seg.term === "\x07";
		if (seg.props.inTable || seg.props.innerTableCell || isCellMark) {
			flushList();
			const isRowEnd = Boolean(
				seg.props.isTableRowEnd || seg.props.innerTableRowEnd ||
				(isCellMark && seg.runs.every((r) => !r.imageId && !r.text.trim()) && cells.length > 0 && cellParas.length === 0)
			);
			if (isRowEnd) { flushRow(); continue; }
			cellParas.push({ kind: "paragraph", alignment: seg.props.alignment, runs: seg.runs.length > 0 ? seg.runs : [{ text: "", style: {} }] });
			if (isCellMark) { cells.push({ paragraphs: cellParas }); cellParas = []; }
			continue;
		}
		flushTable();
		if (seg.props.pageBreakBefore) { flushList(); blocks.push({ kind: "page-break" }); }
		const hasContent = seg.runs.some((r) => Boolean(r.imageId) || r.text.trim().length > 0);
		if (!hasContent) {
			flushList();
			if (seg.term === "\x0c") blocks.push({ kind: "page-break" });
			continue;
		}

		const firstImg = seg.runs.length === 1 && seg.runs[0]?.imageId ? imgMap.get(seg.runs[0].imageId) : undefined;
		const hLvl = resolveHeading(seg.props, stsh);
		const marker = detectListMarker(seg.runs);
		if (firstImg) {
			flushList();
			blocks.push({ kind: "image", image: firstImg, alt: firstImg.id });
		} else if (hLvl !== undefined) {
			flushList();
			blocks.push({ kind: "heading", id: "", level: Math.min(6, Math.max(1, hLvl)) as 1 | 2 | 3 | 4 | 5 | 6, alignment: seg.props.alignment, runs: seg.runs });
		} else if ((seg.props.listFormatId ?? 0) > 0 || marker) {
			const ordered = marker ? marker.ordered : false;
			if (listItems.length > 0 && listOrdered !== ordered) flushList();
			listOrdered = ordered;
			listItems.push({ level: seg.props.listLevel ?? 0, ordered, marker: marker?.marker, runs: marker ? marker.stripped : seg.runs });
		} else {
			flushList();
			blocks.push({
				kind: "paragraph", alignment: seg.props.alignment, indentLeftPt: seg.props.indentLeftPt,
				spaceBeforePt: seg.props.spaceBeforePt, spaceAfterPt: seg.props.spaceAfterPt, runs: seg.runs,
			});
		}
		if (seg.term === "\x0c") { flushList(); blocks.push({ kind: "page-break" }); }
	}
	flushList();
	flushTable();
	return blocks;
}

function splitSubdocRuns(ctx: RunBuilderCtx, start: number, end: number): Array<{ text: string; runs: LegacyDocRun[] }> {
	const out: Array<{ text: string; runs: LegacyDocRun[] }> = [];
	const fieldStack: boolean[] = [];
	let segStart = start;
	for (let cp = start; cp <= end; cp += 1) {
		if (cp === end || ctx.fullText.charCodeAt(cp) === 0x0d) {
			const runs = buildRuns(ctx, segStart, cp, fieldStack);
			const text = runs.map((r) => r.text).join("").trim();
			if (text) out.push({ text, runs });
			segStart = cp + 1;
		}
	}
	return out;
}

function createDoc(
	sourceKind: LegacyDocSourceKind, blocks: LegacyDocBlock[], footnotes: LegacyDocFootnote[] = [],
	headers: LegacyDocHeaderFooter[] = [], bookmarks: LegacyDocBookmark[] = [],
	images: LegacyDocImage[] = [], fonts: string[] = []
): LegacyDocDocument {
	const outline = assignHeadingIdsAndBuildOutline(blocks);
	const docObj: LegacyDocDocument = {
		sourceKind, blocks, footnotes, headers, bookmarks, images, fonts, outline,
		toMarkdown: () => renderLegacyDocToMarkdown(blocks, footnotes, images),
		toPlainText: () => renderLegacyDocToPlainText(blocks, footnotes, headers),
		renderToDom: (container: HTMLElement, options?: LegacyDocRenderOptions) => renderLegacyDocToDom(docObj, container, options),
	};
	return docObj;
}

export function parseLegacyDoc(input: ArrayBuffer | Uint8Array): LegacyDocDocument {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	if (bytes.byteLength === 0) throw new CorruptedDocumentError("Empty legacy Word document.", "doc");
	if (isRtfDocument(bytes)) return createDoc("rtf", parseRtfBlocks(bytes));

	let container: CFB.CFB$Container;
	try { container = CFB.read(bytes, { type: "array" }); }
	catch (err) { throw new CorruptedDocumentError("Input is neither a valid OLE2 Compound File Binary nor an RTF document.", "doc", err); }

	const wordStream = findStream(container, "WordDocument");
	if (!wordStream) throw new CorruptedDocumentError("OLE2 container does not contain a WordDocument stream.", "doc");

	const fib = parseFib(wordStream);
	if (fib.fEncrypted) throw new PasswordRequiredError("doc", "missing", "Encrypted legacy Word document");

	const tableStream = findStream(container, fib.fWhichTblStm ? "1Table" : "0Table") ?? findStream(container, fib.fWhichTblStm ? "0Table" : "1Table");
	const dataStream = findStream(container, "Data");
	const pieceTable = tableStream ? parsePieceTable(wordStream, tableStream, fib.clx) : null;
	if (!pieceTable) return createDoc("fallback", extractFallbackBlocksFromBinary(wordStream));

	const safeTable = tableStream ?? new Uint8Array(0);
	const styleSheet = parseStyleSheet(safeTable, fib.stshf);
	const fonts = parseFontTable(safeTable, fib.sttbfFfn);
	const bookmarks = parseBookmarks(safeTable, fib.sttbfBkmk, fib.plcfBkf);
	const chpx = parseChpxSpans(wordStream, safeTable, fib.plcfBteChpx, pieceTable.pieces);
	const papx = parsePapxSpans(wordStream, safeTable, fib.plcfBtePapx, pieceTable.pieces);

	const { fullText } = pieceTable;
	const mainEnd = fib.ccpText > 0 ? Math.min(fib.ccpText, fullText.length) : fullText.length;
	const images: LegacyDocImage[] = [];
	const ctx: RunBuilderCtx = { fullText, chpx, fonts, dataStream, images, imgByLoc: new Map() };

	const segments: RawSegment[] = [];
	const fieldStack: boolean[] = [];
	let paraStart = 0;
	for (let cp = 0; cp < mainEnd; cp += 1) {
		const code = fullText.charCodeAt(cp);
		if (code === 0x0d || code === 0x07 || code === 0x0c) {
			const props = papxAt(cp, papx) ?? papxAt(paraStart, papx) ?? { istd: 0 };
			segments.push({ cpStart: paraStart, cpEnd: cp + 1, term: String.fromCharCode(code), props, runs: buildRuns(ctx, paraStart, cp, fieldStack) });
			paraStart = cp + 1;
		}
	}
	if (paraStart < mainEnd) {
		segments.push({ cpStart: paraStart, cpEnd: mainEnd, term: "", props: papxAt(paraStart, papx) ?? { istd: 0 }, runs: buildRuns(ctx, paraStart, mainEnd, fieldStack) });
	}
	const blocks = assembleBlocks(segments, styleSheet, images);

	const footnotes: LegacyDocFootnote[] = [];
	if (fib.ccpFtn > 0 && mainEnd < fullText.length) {
		const ranges = parseFootnoteRanges(safeTable, fib.plcfFndRef, fib.plcfFndTxt, mainEnd, fib.ccpFtn);
		if (ranges.length > 0) {
			const fnFields: boolean[] = [];
			for (const r of ranges) {
				const runs = buildRuns(ctx, r.cpTxtStart, Math.min(r.cpTxtEnd, fullText.length), fnFields);
				const text = runs.map((x) => x.text).join("").trim();
				if (text) footnotes.push({ index: r.index, cpRef: r.cpRef, text, runs });
			}
		} else {
			for (const item of splitSubdocRuns(ctx, mainEnd, Math.min(mainEnd + fib.ccpFtn, fullText.length))) {
				footnotes.push({ index: footnotes.length + 1, ...item });
			}
		}
	}

	const hddBase = mainEnd + fib.ccpFtn;
	const headers: LegacyDocHeaderFooter[] = fib.ccpHdd > 0 && hddBase < Math.min(hddBase + fib.ccpHdd, fullText.length)
		? splitSubdocRuns(ctx, hddBase, Math.min(hddBase + fib.ccpHdd, fullText.length))
		: [];

	return createDoc("ms-doc", blocks, footnotes, headers, bookmarks, images, fonts);
}
