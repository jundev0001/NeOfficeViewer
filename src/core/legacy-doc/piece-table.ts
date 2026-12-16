import type { FcLcbPair } from "./fib";

export interface TextPiece {
	cpStart: number;
	cpEnd: number;
	fcStart: number;
	fcEnd: number;
	isCompressed: boolean;
	prm: number;
	text: string;
}

export interface PieceTableResult {
	pieces: TextPiece[];
	fullText: string;
	totalChars: number;
}

/**
 * Windows-1252 / MS-Word compressed 8-bit control byte mapping for 0x80..0x9F.
 * Bytes 0x00..0x7F and 0xA0..0xFF map 1:1 to Unicode code points U+0000..U+007F and U+00A0..U+00FF.
 */
const CP1252_HIGH_CONTROL: Readonly<Record<number, number>> = {
	0x80: 0x20ac, // €
	0x81: 0x0081,
	0x82: 0x201a, // ‚
	0x83: 0x0192, // ƒ
	0x84: 0x201e, // „
	0x85: 0x2026, // …
	0x86: 0x2020, // †
	0x87: 0x2021, // ‡
	0x88: 0x02c6, // ˆ
	0x89: 0x2030, // ‰
	0x8a: 0x0160, // Š
	0x8b: 0x2039, // ‹
	0x8c: 0x0152, // Œ
	0x8d: 0x008d,
	0x8e: 0x017d, // Ž
	0x8f: 0x008f,
	0x90: 0x0090,
	0x91: 0x2018, // ‘
	0x92: 0x2019, // ’
	0x93: 0x201c, // “
	0x94: 0x201d, // ”
	0x95: 0x2022, // •
	0x96: 0x2013, // –
	0x97: 0x2014, // —
	0x98: 0x02dc, // ˜
	0x99: 0x2122, // ™
	0x9a: 0x0161, // š
	0x9b: 0x203a, // ›
	0x9c: 0x0153, // œ
	0x9d: 0x009d,
	0x9e: 0x017e, // ž
	0x9f: 0x0178, // Ÿ
};

const utf16LeDecoder = new TextDecoder("utf-16le");

/**
 * Decodes an MS-Word compressed 8-bit piece using CP1252 + Word 0x82..0x9F mapping.
 */
export function decodeCompressedWordBytes(bytes: Uint8Array): string {
	const chars = new Array<string>(bytes.length);
	for (let i = 0; i < bytes.length; i += 1) {
		const b = bytes[i] ?? 0;
		if (b >= 0x80 && b <= 0x9f) {
			const mapped = CP1252_HIGH_CONTROL[b] ?? b;
			chars[i] = String.fromCharCode(mapped);
		} else {
			chars[i] = String.fromCharCode(b);
		}
	}
	return chars.join("");
}

/**
 * Parses the MS-DOC `Clx` structure (`Prc` 0x01 records + `Pcdt` 0x02 Piece Table)
 * from the Table stream and decodes all text pieces from `WordDocument`.
 */
export function parsePieceTable(
	wordStream: Uint8Array,
	tableStream: Uint8Array,
	clxPair: FcLcbPair
): PieceTableResult | null {
	if (clxPair.lcb <= 0 || clxPair.fc + clxPair.lcb > tableStream.byteLength) {
		return null;
	}

	const tableView = new DataView(
		tableStream.buffer,
		tableStream.byteOffset,
		tableStream.byteLength
	);

	let pos = clxPair.fc;
	const end = clxPair.fc + clxPair.lcb;

	// Skip zero or more Prc (0x01) records until we hit Pcdt (0x02).
	while (pos < end) {
		const clxt = tableStream[pos];
		if (clxt === 0x01) {
			if (pos + 3 > end) {
				return null;
			}
			const cbGrpprl = tableView.getUint16(pos + 1, true);
			pos += 3 + cbGrpprl;
		} else if (clxt === 0x02) {
			break;
		} else {
			return null;
		}
	}

	if (pos + 5 > end || tableStream[pos] !== 0x02) {
		return null;
	}

	const pcdtLcb = tableView.getUint32(pos + 1, true);
	const plcPcdStart = pos + 5;
	if (pcdtLcb < 16 || plcPcdStart + pcdtLcb > tableStream.byteLength) {
		return null;
	}

	// PlcPcd layout: (n + 1) * 4-byte CP values followed by n * 8-byte Pcd descriptors.
	if ((pcdtLcb - 4) % 12 !== 0) {
		return null;
	}
	const pieceCount = Math.floor((pcdtLcb - 4) / 12);
	if (pieceCount <= 0) {
		return null;
	}

	const cps: number[] = [];
	for (let i = 0; i <= pieceCount; i += 1) {
		cps.push(tableView.getUint32(plcPcdStart + i * 4, true));
	}

	const pcdArrayStart = plcPcdStart + (pieceCount + 1) * 4;
	const pieces: TextPiece[] = [];
	const textChunks: string[] = [];

	for (let i = 0; i < pieceCount; i += 1) {
		const cpStart = cps[i] ?? 0;
		const cpEnd = cps[i + 1] ?? cpStart;
		const charCount = cpEnd - cpStart;
		if (charCount <= 0) {
			continue;
		}

		const pcdOffset = pcdArrayStart + i * 8;
		if (pcdOffset + 8 > tableStream.byteLength) {
			break;
		}

		// Pcd: [0..1] flags, [2..5] FcCompressed, [6..7] Prm
		const fcCompressed = tableView.getUint32(pcdOffset + 2, true);
		const prm = tableView.getUint16(pcdOffset + 6, true);
		const isCompressed = (fcCompressed & 0x40000000) !== 0;
		const fcValue = fcCompressed & 0x3fffffff;

		let byteOffset: number;
		let byteLength: number;
		let decoded: string;

		if (isCompressed) {
			byteOffset = fcValue >>> 1;
			byteLength = charCount;
			if (byteOffset >= wordStream.byteLength) {
				decoded = " ".repeat(charCount);
			} else {
				const sliceEnd = Math.min(byteOffset + byteLength, wordStream.byteLength);
				decoded = decodeCompressedWordBytes(wordStream.subarray(byteOffset, sliceEnd));
				if (decoded.length < charCount) {
					decoded += " ".repeat(charCount - decoded.length);
				}
			}
		} else {
			byteOffset = fcValue;
			byteLength = charCount * 2;
			if (byteOffset >= wordStream.byteLength) {
				decoded = " ".repeat(charCount);
			} else {
				const sliceEnd = Math.min(byteOffset + byteLength, wordStream.byteLength);
				const evenEnd = byteOffset + Math.floor((sliceEnd - byteOffset) / 2) * 2;
				decoded = utf16LeDecoder.decode(wordStream.subarray(byteOffset, evenEnd));
				if (decoded.length < charCount) {
					decoded += " ".repeat(charCount - decoded.length);
				}
			}
		}

		pieces.push({
			cpStart,
			cpEnd,
			fcStart: byteOffset,
			fcEnd: byteOffset + byteLength,
			isCompressed,
			prm,
			text: decoded,
		});
		textChunks.push(decoded);
	}

	if (pieces.length === 0) {
		return null;
	}

	const fullText = textChunks.join("");
	return {
		pieces,
		fullText,
		totalChars: fullText.length,
	};
}

export interface CpRange {
	cpStart: number;
	cpEnd: number;
}

/**
 * Translates a `WordDocument` byte-offset interval `[fcStart, fcEnd)` into all overlapping
 * document character-position intervals `[cpStart, cpEnd)`.
 */
export function mapFcRangeToCpRanges(
	pieces: readonly TextPiece[],
	fcStart: number,
	fcEnd: number
): CpRange[] {
	if (fcEnd <= fcStart) {
		return [];
	}

	const ranges: CpRange[] = [];
	for (const piece of pieces) {
		const ovStart = Math.max(fcStart, piece.fcStart);
		const ovEnd = Math.min(fcEnd, piece.fcEnd);
		if (ovStart >= ovEnd) {
			continue;
		}

		const bytesPerChar = piece.isCompressed ? 1 : 2;
		const relStartChars = Math.floor((ovStart - piece.fcStart) / bytesPerChar);
		const relEndChars = Math.ceil((ovEnd - piece.fcStart) / bytesPerChar);
		const cpStart = Math.min(piece.cpEnd, piece.cpStart + relStartChars);
		const cpEnd = Math.min(piece.cpEnd, piece.cpStart + relEndChars);
		if (cpEnd > cpStart) {
			ranges.push({ cpStart, cpEnd });
		}
	}
	return ranges;
}
