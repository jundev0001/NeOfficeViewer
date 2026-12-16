import type { FcLcbPair } from "./fib";
import { mapFcRangeToCpRanges, type TextPiece } from "./piece-table";
import type {
	LegacyDocAlignment,
	LegacyDocBookmark,
	LegacyDocRunStyle,
} from "./types";

export interface ParagraphProps {
	istd: number;
	alignment?: LegacyDocAlignment;
	outlineLevel?: number;
	indentLeftPt?: number;
	spaceBeforePt?: number;
	spaceAfterPt?: number;
	listLevel?: number;
	listFormatId?: number;
	inTable?: boolean;
	isTableRowEnd?: boolean;
	innerTableCell?: boolean;
	innerTableRowEnd?: boolean;
	tableDepth?: number;
	pageBreakBefore?: boolean;
}

export interface CpStyledSpan<T> {
	cpStart: number;
	cpEnd: number;
	props: T;
}

export interface StyleSheetEntry {
	istd: number;
	name: string;
	headingLevel?: number;
}

export interface StyleSheetMap {
	byIstd: Map<number, StyleSheetEntry>;
}

/**
 * Legacy Word 16-color palette (`sprmCIco` 0x2A42).
 */
const WORD_ICO_COLORS: Readonly<Record<number, string>> = {
	1: "#000000",
	2: "#0000ff",
	3: "#00ffff",
	4: "#00ff00",
	5: "#ff00ff",
	6: "#ff0000",
	7: "#ffff00",
	8: "#ffffff",
	9: "#000080",
	10: "#008080",
	11: "#008000",
	12: "#800080",
	13: "#800000",
	14: "#808000",
	15: "#808080",
	16: "#c0c0c0",
};

const utf16LeDecoder = new TextDecoder("utf-16le");

function toHexByte(value: number): string {
	return (value & 0xff).toString(16).padStart(2, "0");
}

function getSprmOperandSize(sprm: number, data: Uint8Array, operandOffset: number): number {
	const spra = (sprm >>> 13) & 0x07;
	switch (spra) {
		case 0:
		case 1:
			return 1;
		case 2:
		case 4:
		case 5:
			return 2;
		case 3:
			return 4;
		case 7:
			return 3;
		case 6: {
			// Variable length operand
			if (sprm === 0xd608) {
				// sprmTDefTable: 2-byte cb + 1
				if (operandOffset + 2 > data.byteLength) {
					return data.byteLength - operandOffset;
				}
				const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
				return view.getUint16(operandOffset, true) + 1;
			}
			if (operandOffset >= data.byteLength) {
				return 0;
			}
			const cb = data[operandOffset] ?? 0;
			if (sprm === 0xc615 && cb === 255) {
				// sprmPChgTabs extended layout
				if (operandOffset + 2 >= data.byteLength) {
					return data.byteLength - operandOffset;
				}
				const itbdDelMax = data[operandOffset + 1] ?? 0;
				const addPos = operandOffset + 2 + itbdDelMax * 4;
				const itbdAddMax = data[addPos] ?? 0;
				return 2 + itbdDelMax * 4 + 1 + itbdAddMax * 3;
			}
			return 1 + cb;
		}
		default:
			return 1;
	}
}

function decodeToggleByte(operand: number, inherited?: boolean): boolean {
	if (operand === 0) {
		return false;
	}
	if (operand === 1) {
		return true;
	}
	if (operand === 0x80) {
		return Boolean(inherited);
	}
	if (operand === 0x81) {
		return !inherited;
	}
	return (operand & 0x01) !== 0;
}

/**
 * Applies a CHPX `grpprl` byte array to a `LegacyDocRunStyle` object.
 */
export function applyChpxGrpprl(
	grpprl: Uint8Array,
	base: LegacyDocRunStyle = {}
): LegacyDocRunStyle {
	const style: LegacyDocRunStyle = { ...base };
	const view = new DataView(grpprl.buffer, grpprl.byteOffset, grpprl.byteLength);
	let offset = 0;

	while (offset + 2 <= grpprl.byteLength) {
		const sprm = view.getUint16(offset, true);
		const operandOffset = offset + 2;
		const operandSize = getSprmOperandSize(sprm, grpprl, operandOffset);
		if (operandOffset + operandSize > grpprl.byteLength) {
			break;
		}

		switch (sprm) {
			case 0x0835: // sprmCFBold
				style.bold = decodeToggleByte(grpprl[operandOffset] ?? 0, style.bold);
				break;
			case 0x0836: // sprmCFItalic
				style.italic = decodeToggleByte(grpprl[operandOffset] ?? 0, style.italic);
				break;
			case 0x0837: // sprmCFStrike
			case 0x2a53: // sprmCFDStrike
				style.strike = decodeToggleByte(grpprl[operandOffset] ?? 0, style.strike);
				break;
			case 0x2a3e: { // sprmCKul
				const kul = grpprl[operandOffset] ?? 0;
				style.underlineStyle = kul;
				style.underline = kul !== 0;
				break;
			}
			case 0x2a48: { // sprmCIss
				const iss = grpprl[operandOffset] ?? 0;
				if (iss === 1) {
					style.script = "sup";
				} else if (iss === 2) {
					style.script = "sub";
				} else {
					delete style.script;
				}
				break;
			}
			case 0x4a43: { // sprmCHps (half-points)
				const hps = view.getUint16(operandOffset, true);
				if (hps > 0 && hps <= 3276) {
					style.fontSizePt = hps / 2;
				}
				break;
			}
			case 0x6870: { // sprmCCv (COLORREF: R, G, B, 0x00 or 0xFF=auto)
				const r = grpprl[operandOffset] ?? 0;
				const g = grpprl[operandOffset + 1] ?? 0;
				const b = grpprl[operandOffset + 2] ?? 0;
				const flag = grpprl[operandOffset + 3] ?? 0;
				if (flag !== 0xff) {
					style.color = `#${toHexByte(r)}${toHexByte(g)}${toHexByte(b)}`;
				}
				break;
			}
			case 0x2a42: { // sprmCIco (legacy 16-color index)
				const ico = grpprl[operandOffset] ?? 0;
				const mapped = WORD_ICO_COLORS[ico];
				if (mapped) {
					style.color = mapped;
				}
				break;
			}
			case 0x4a4f: // sprmCRgFtc0 (ASCII font)
			case 0x4a50: // sprmCRgFtc1 (East Asian font)
			case 0x4a51: // sprmCRgFtc2 (Non-FE font)
				style.fontIndex = view.getUint16(operandOffset, true);
				break;
			case 0x0855: // sprmCFSpec (special character: 0x01 picture/object, etc.)
				style.isSpecial = (grpprl[operandOffset] ?? 0) !== 0;
				break;
			case 0x6a03: // sprmCPicLocation (offset in Data stream)
				style.picLocation = view.getUint32(operandOffset, true);
				break;
			default:
				break;
		}

		offset = operandOffset + operandSize;
	}

	return style;
}

function mapJustification(jc: number): LegacyDocAlignment {
	switch (jc) {
		case 1:
			return "center";
		case 2:
			return "right";
		case 3:
		case 4:
			return "justify";
		default:
			return "left";
	}
}

/**
 * Applies a PAPX `grpprl` byte array to a `ParagraphProps` object.
 */
export function applyPapxGrpprl(
	grpprl: Uint8Array,
	istd: number,
	base?: Partial<ParagraphProps>
): ParagraphProps {
	const props: ParagraphProps = {
		istd,
		...base,
	};
	const view = new DataView(grpprl.buffer, grpprl.byteOffset, grpprl.byteLength);
	let offset = 0;

	while (offset + 2 <= grpprl.byteLength) {
		const sprm = view.getUint16(offset, true);
		const operandOffset = offset + 2;
		const operandSize = getSprmOperandSize(sprm, grpprl, operandOffset);
		if (operandOffset + operandSize > grpprl.byteLength) {
			break;
		}

		switch (sprm) {
			case 0x2403: // sprmPJc80
			case 0x2461: // sprmPJc
				props.alignment = mapJustification(grpprl[operandOffset] ?? 0);
				break;
			case 0x2640: { // sprmPOutLvl (0..8 => Heading 1..9, 9 => body text)
				const lvl = grpprl[operandOffset] ?? 9;
				if (lvl <= 8) {
					props.outlineLevel = lvl + 1;
				} else {
					delete props.outlineLevel;
				}
				break;
			}
			case 0x840f: // sprmPDxaLeft80
			case 0x845e: { // sprmPDxaLeft
				const twips = view.getInt16(operandOffset, true);
				props.indentLeftPt = Math.max(0, Math.round((twips / 20) * 10) / 10);
				break;
			}
			case 0xa413: { // sprmPDyaBefore
				const twips = view.getUint16(operandOffset, true);
				props.spaceBeforePt = Math.round((twips / 20) * 10) / 10;
				break;
			}
			case 0xa414: { // sprmPDyaAfter
				const twips = view.getUint16(operandOffset, true);
				props.spaceAfterPt = Math.round((twips / 20) * 10) / 10;
				break;
			}
			case 0x260a: // sprmPIlvl
				props.listLevel = grpprl[operandOffset] ?? 0;
				break;
			case 0x460b: // sprmPIlfo
				props.listFormatId = view.getUint16(operandOffset, true);
				break;
			case 0x2416: // sprmPFInTable
				props.inTable = (grpprl[operandOffset] ?? 0) !== 0;
				break;
			case 0x2417: // sprmPFTtp
				props.isTableRowEnd = (grpprl[operandOffset] ?? 0) !== 0;
				break;
			case 0x244b: // sprmPFInnerTableCell
				props.innerTableCell = (grpprl[operandOffset] ?? 0) !== 0;
				break;
			case 0x244c: // sprmPFInnerTtp
				props.innerTableRowEnd = (grpprl[operandOffset] ?? 0) !== 0;
				break;
			case 0x6649: { // sprmPItap (table nesting depth)
				const depth = view.getUint32(operandOffset, true);
				props.tableDepth = depth;
				if (depth > 0) {
					props.inTable = true;
				}
				break;
			}
			case 0x2407: // sprmPFPageBreakBefore
				props.pageBreakBefore = (grpprl[operandOffset] ?? 0) !== 0;
				break;
			default:
				break;
		}

		offset = operandOffset + operandSize;
	}

	return props;
}

function readBinTablePages(
	tableStream: Uint8Array,
	pair: FcLcbPair
): number[] {
	if (pair.lcb < 12 || pair.fc + pair.lcb > tableStream.byteLength) {
		return [];
	}
	const view = new DataView(
		tableStream.buffer,
		tableStream.byteOffset,
		tableStream.byteLength
	);
	// PlcBte layout: (n + 1) * 4-byte FC + n * 4-byte PnBte
	const n = Math.floor((pair.lcb - 4) / 8);
	if (n <= 0) {
		return [];
	}

	const pages: number[] = [];
	const pnStart = pair.fc + (n + 1) * 4;
	for (let i = 0; i < n; i += 1) {
		const pnOffset = pnStart + i * 4;
		if (pnOffset + 4 > tableStream.byteLength) {
			break;
		}
		const pnRaw = view.getUint32(pnOffset, true);
		const pageNumber = pnRaw & 0x3fffff;
		pages.push(pageNumber);
	}
	return pages;
}

/**
 * Parses all CHPX 512-byte FKP pages referenced by `PlcfBteChpx` into CP-indexed style spans.
 */
export function parseChpxSpans(
	wordStream: Uint8Array,
	tableStream: Uint8Array,
	pair: FcLcbPair,
	pieces: readonly TextPiece[]
): CpStyledSpan<LegacyDocRunStyle>[] {
	const pages = readBinTablePages(tableStream, pair);
	if (pages.length === 0) {
		return [];
	}

	const wordView = new DataView(
		wordStream.buffer,
		wordStream.byteOffset,
		wordStream.byteLength
	);
	const spans: CpStyledSpan<LegacyDocRunStyle>[] = [];

	for (const pn of pages) {
		const pageOffset = pn * 512;
		if (pageOffset + 512 > wordStream.byteLength) {
			continue;
		}
		const crun = wordStream[pageOffset + 511] ?? 0;
		if (crun === 0 || (crun + 1) * 4 + crun > 511) {
			continue;
		}

		const rgbStart = pageOffset + (crun + 1) * 4;
		for (let i = 0; i < crun; i += 1) {
			const fcStart = wordView.getUint32(pageOffset + i * 4, true);
			const fcEnd = wordView.getUint32(pageOffset + (i + 1) * 4, true);
			const bOffset = wordStream[rgbStart + i] ?? 0;
			if (bOffset === 0 || fcEnd <= fcStart) {
				continue;
			}

			const chpxOffset = pageOffset + bOffset * 2;
			if (chpxOffset >= pageOffset + 511) {
				continue;
			}
			const cb = wordStream[chpxOffset] ?? 0;
			if (cb === 0 || chpxOffset + 1 + cb > pageOffset + 512) {
				continue;
			}
			const grpprl = wordStream.subarray(chpxOffset + 1, chpxOffset + 1 + cb);
			const style = applyChpxGrpprl(grpprl);

			const cpRanges = mapFcRangeToCpRanges(pieces, fcStart, fcEnd);
			for (const range of cpRanges) {
				spans.push({
					cpStart: range.cpStart,
					cpEnd: range.cpEnd,
					props: style,
				});
			}
		}
	}

	spans.sort((a, b) => a.cpStart - b.cpStart || a.cpEnd - b.cpEnd);
	return spans;
}

/**
 * Parses all PAPX 512-byte FKP pages referenced by `PlcfBtePapx` into CP-indexed paragraph spans.
 */
export function parsePapxSpans(
	wordStream: Uint8Array,
	tableStream: Uint8Array,
	pair: FcLcbPair,
	pieces: readonly TextPiece[]
): CpStyledSpan<ParagraphProps>[] {
	const pages = readBinTablePages(tableStream, pair);
	if (pages.length === 0) {
		return [];
	}

	const wordView = new DataView(
		wordStream.buffer,
		wordStream.byteOffset,
		wordStream.byteLength
	);
	const spans: CpStyledSpan<ParagraphProps>[] = [];

	for (const pn of pages) {
		const pageOffset = pn * 512;
		if (pageOffset + 512 > wordStream.byteLength) {
			continue;
		}
		const cpara = wordStream[pageOffset + 511] ?? 0;
		if (cpara === 0 || (cpara + 1) * 4 + cpara * 13 > 511) {
			continue;
		}

		const rgbxStart = pageOffset + (cpara + 1) * 4;
		for (let i = 0; i < cpara; i += 1) {
			const fcStart = wordView.getUint32(pageOffset + i * 4, true);
			const fcEnd = wordView.getUint32(pageOffset + (i + 1) * 4, true);
			const bxOffset = rgbxStart + i * 13;
			const bOffset = wordStream[bxOffset] ?? 0;
			if (fcEnd <= fcStart) {
				continue;
			}

			let props: ParagraphProps = { istd: 0 };
			if (bOffset !== 0) {
				const papxOffset = pageOffset + bOffset * 2;
				if (papxOffset + 2 <= pageOffset + 511) {
					const cb = wordStream[papxOffset] ?? 0;
					let grpprlInPapxStart: number;
					let grpprlInPapxLen: number;
					if (cb === 0) {
						const cb2 = wordStream[papxOffset + 1] ?? 0;
						grpprlInPapxStart = papxOffset + 2;
						grpprlInPapxLen = cb2 * 2;
					} else {
						grpprlInPapxStart = papxOffset + 1;
						grpprlInPapxLen = cb * 2 - 1;
					}

					if (
						grpprlInPapxLen >= 2 &&
						grpprlInPapxStart + grpprlInPapxLen <= pageOffset + 512
					) {
						const istd = wordView.getUint16(grpprlInPapxStart, true);
						const sprmStart = grpprlInPapxStart + 2;
						const sprmEnd = grpprlInPapxStart + grpprlInPapxLen;
						const grpprl = wordStream.subarray(sprmStart, sprmEnd);
						props = applyPapxGrpprl(grpprl, istd);
					}
				}
			}

			const cpRanges = mapFcRangeToCpRanges(pieces, fcStart, fcEnd);
			for (const range of cpRanges) {
				spans.push({
					cpStart: range.cpStart,
					cpEnd: range.cpEnd,
					props,
				});
			}
		}
	}

	spans.sort((a, b) => a.cpStart - b.cpStart || a.cpEnd - b.cpEnd);
	return spans;
}

function detectHeadingLevelFromStyleName(name: string): number | undefined {
	const enMatch = /^heading\s*([1-9])$/i.exec(name.trim());
	if (enMatch?.[1]) {
		return Number.parseInt(enMatch[1], 10);
	}
	const koMatch = /^제목\s*([1-9])$/.exec(name.trim());
	if (koMatch?.[1]) {
		return Number.parseInt(koMatch[1], 10);
	}
	if (/^title$/i.test(name.trim())) {
		return 1;
	}
	return undefined;
}

/**
 * Parses the MS-DOC StyleSheet (`STSH`) from `fcStshf`/`lcbStshf` and pre-populates
 * Word's reserved built-in heading `istd` values (1..9 -> Heading 1..9).
 */
export function parseStyleSheet(
	tableStream: Uint8Array,
	stshfPair: FcLcbPair
): StyleSheetMap {
	const byIstd = new Map<number, StyleSheetEntry>();

	// Per [MS-DOC], istd 1..9 are reserved for built-in Heading 1..9 styles.
	for (let lvl = 1; lvl <= 9; lvl += 1) {
		byIstd.set(lvl, {
			istd: lvl,
			name: `Heading ${lvl}`,
			headingLevel: lvl,
		});
	}

	if (stshfPair.lcb < 10 || stshfPair.fc + stshfPair.lcb > tableStream.byteLength) {
		return { byIstd };
	}

	const view = new DataView(
		tableStream.buffer,
		tableStream.byteOffset,
		tableStream.byteLength
	);
	let pos = stshfPair.fc;
	const end = stshfPair.fc + stshfPair.lcb;

	const cbStshi = view.getUint16(pos, true);
	pos += 2;
	if (cbStshi < 4 || pos + cbStshi > end) {
		return { byIstd };
	}

	const cstd = view.getUint16(pos, true);
	const cbStdBaseInFile = view.getUint16(pos + 2, true);
	pos += cbStshi;

	for (let istd = 0; istd < cstd && pos + 2 <= end; istd += 1) {
		const cbStd = view.getUint16(pos, true);
		pos += 2;
		const stdStart = pos;
		const stdEnd = stdStart + cbStd;
		if (cbStd === 0 || stdEnd > end) {
			pos = Math.min(end, stdEnd);
			continue;
		}

		// Skip StdfBase (cbStdBaseInFile bytes) to reach xstzName (Unicode length-prefixed string).
		const namePos = stdStart + cbStdBaseInFile;
		if (namePos + 2 <= stdEnd) {
			const cch = view.getUint16(namePos, true);
			const strBytesStart = namePos + 2;
			const strBytesEnd = strBytesStart + cch * 2;
			if (cch > 0 && strBytesEnd <= stdEnd) {
				const rawName = utf16LeDecoder
					.decode(tableStream.subarray(strBytesStart, strBytesEnd))
					.replace(/\0+$/g, "")
					.trim();
				if (rawName.length > 0) {
					const existing = byIstd.get(istd);
					const detected = detectHeadingLevelFromStyleName(rawName);
					byIstd.set(istd, {
						istd,
						name: rawName,
						headingLevel: detected ?? existing?.headingLevel,
					});
				}
			}
		}

		pos = stdEnd;
	}

	return { byIstd };
}

/**
 * Parses `SttbfFfn` font family table (`fcSttbfFfn` / `lcbSttbfFfn`).
 */
export function parseFontTable(
	tableStream: Uint8Array,
	pair: FcLcbPair
): string[] {
	if (pair.lcb < 4 || pair.fc + pair.lcb > tableStream.byteLength) {
		return [];
	}

	const view = new DataView(
		tableStream.buffer,
		tableStream.byteOffset,
		tableStream.byteLength
	);
	let pos = pair.fc;
	const end = pair.fc + pair.lcb;

	const firstWord = view.getUint16(pos, true);
	let count: number;
	if (firstWord === 0xffff) {
		// Extended Sttbf header
		if (pos + 6 > end) {
			return [];
		}
		count = view.getUint16(pos + 2, true);
		pos += 6;
	} else {
		count = firstWord;
		pos += 4;
	}

	const fonts: string[] = [];
	for (let i = 0; i < count && pos < end; i += 1) {
		const cbFfnM1 = tableStream[pos] ?? 0;
		const entryEnd = pos + 1 + cbFfnM1;
		if (cbFfnM1 < 40 || entryEnd > end) {
			break;
		}

		// In FFN, xszFfn starts at offset 40 (1 byte cbFfnM1 + 39 bytes metrics/PANOSE/FONTSIG).
		const nameStart = pos + 40;
		let nameEnd = nameStart;
		while (nameEnd + 1 < entryEnd) {
			if ((tableStream[nameEnd] ?? 0) === 0 && (tableStream[nameEnd + 1] ?? 0) === 0) {
				break;
			}
			nameEnd += 2;
		}
		if (nameEnd > nameStart) {
			const fontName = utf16LeDecoder
				.decode(tableStream.subarray(nameStart, nameEnd))
				.trim();
			if (fontName.length > 0) {
				fonts.push(fontName);
			}
		}

		pos = entryEnd;
	}

	return fonts;
}

/**
 * Parses `SttbfBkmk` bookmark names and `PlcfBkf` bookmark start CPs.
 */
export function parseBookmarks(
	tableStream: Uint8Array,
	sttbfBkmk: FcLcbPair,
	plcfBkf: FcLcbPair
): LegacyDocBookmark[] {
	if (
		sttbfBkmk.lcb < 6 ||
		sttbfBkmk.fc + sttbfBkmk.lcb > tableStream.byteLength ||
		plcfBkf.lcb < 8 ||
		plcfBkf.fc + plcfBkf.lcb > tableStream.byteLength
	) {
		return [];
	}

	const view = new DataView(
		tableStream.buffer,
		tableStream.byteOffset,
		tableStream.byteLength
	);

	// Read SttbfBkmk strings
	let pos = sttbfBkmk.fc;
	const end = sttbfBkmk.fc + sttbfBkmk.lcb;
	const isExtended = view.getUint16(pos, true) === 0xffff;
	const cData = isExtended ? view.getUint16(pos + 2, true) : view.getUint16(pos, true);
	const cbExtra = isExtended ? view.getUint16(pos + 4, true) : view.getUint16(pos + 2, true);
	pos += isExtended ? 6 : 4;

	const names: string[] = [];
	for (let i = 0; i < cData && pos < end; i += 1) {
		if (isExtended) {
			if (pos + 2 > end) {
				break;
			}
			const cch = view.getUint16(pos, true);
			pos += 2;
			const byteLen = cch * 2;
			if (pos + byteLen > end) {
				break;
			}
			names.push(utf16LeDecoder.decode(tableStream.subarray(pos, pos + byteLen)).trim());
			pos += byteLen + cbExtra;
		} else {
			const cch = tableStream[pos] ?? 0;
			pos += 1;
			if (pos + cch > end) {
				break;
			}
			let str = "";
			for (let j = 0; j < cch; j += 1) {
				str += String.fromCharCode(tableStream[pos + j] ?? 0);
			}
			names.push(str.trim());
			pos += cch + cbExtra;
		}
	}

	// PlcfBkf has (n + 1) * 4-byte CP + n * 4-byte FBKF => n = (lcb - 4) / 8
	const bkfCount = Math.floor((plcfBkf.lcb - 4) / 8);
	const count = Math.min(names.length, bkfCount);
	const bookmarks: LegacyDocBookmark[] = [];
	for (let i = 0; i < count; i += 1) {
		const name = names[i];
		if (!name) {
			continue;
		}
		const cpStart = view.getUint32(plcfBkf.fc + i * 4, true);
		bookmarks.push({ name, cpStart });
	}
	return bookmarks;
}

export interface FootnoteRange {
	index: number;
	cpRef?: number;
	cpTxtStart: number;
	cpTxtEnd: number;
}

/**
 * Parses `PlcfFndRef` and `PlcfFndTxt` footnote boundary tables.
 */
export function parseFootnoteRanges(
	tableStream: Uint8Array,
	plcfFndRef: FcLcbPair,
	plcfFndTxt: FcLcbPair,
	footnoteBaseCp: number,
	ccpFtn: number
): FootnoteRange[] {
	if (ccpFtn <= 0) {
		return [];
	}
	if (plcfFndTxt.lcb < 8 || plcfFndTxt.fc + plcfFndTxt.lcb > tableStream.byteLength) {
		return [];
	}

	const view = new DataView(
		tableStream.buffer,
		tableStream.byteOffset,
		tableStream.byteLength
	);

	// PlcfFndTxt is a PLCF with 0-byte payload elements: (n + 1) 4-byte CPs
	const cpCount = Math.floor(plcfFndTxt.lcb / 4);
	if (cpCount < 2) {
		return [];
	}

	const refCps: number[] = [];
	if (plcfFndRef.lcb >= 6 && plcfFndRef.fc + plcfFndRef.lcb <= tableStream.byteLength) {
		// PlcfFndRef: (n + 1) * 4-byte CP + n * 2-byte FRD => n = (lcb - 4) / 6
		const refCount = Math.floor((plcfFndRef.lcb - 4) / 6);
		for (let i = 0; i < refCount; i += 1) {
			refCps.push(view.getUint32(plcfFndRef.fc + i * 4, true));
		}
	}

	const ranges: FootnoteRange[] = [];
	// The last CP pair in PlcfFndTxt is typically the trailing end-of-subdocument sentinel.
	for (let i = 0; i < cpCount - 1; i += 1) {
		const relStart = view.getUint32(plcfFndTxt.fc + i * 4, true);
		const relEnd = view.getUint32(plcfFndTxt.fc + (i + 1) * 4, true);
		if (relEnd <= relStart || relStart >= ccpFtn) {
			continue;
		}
		const cpTxtStart = footnoteBaseCp + relStart;
		const cpTxtEnd = footnoteBaseCp + Math.min(relEnd, ccpFtn);
		if (cpTxtEnd > cpTxtStart) {
			ranges.push({
				index: ranges.length + 1,
				cpRef: refCps[i],
				cpTxtStart,
				cpTxtEnd,
			});
		}
	}

	return ranges;
}
