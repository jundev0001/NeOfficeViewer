import type { FcLcbPair } from "./fib";

export interface TextPiece {
	cpStart: number; cpEnd: number; fcStart: number; fcEnd: number;
	isCompressed: boolean; prm: number; text: string;
}
export interface PieceTableResult { pieces: TextPiece[]; fullText: string; totalChars: number; }
export interface CpRange { cpStart: number; cpEnd: number; }

// Windows-1252 high-control code points for bytes 0x80..0x9F
const CP1252_HIGH = [
	0x20ac, 0x0081, 0x201a, 0x0192, 0x201e, 0x2026, 0x2020, 0x2021,
	0x02c6, 0x2030, 0x0160, 0x2039, 0x0152, 0x008d, 0x017d, 0x008f,
	0x0090, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014,
	0x02dc, 0x2122, 0x0161, 0x203a, 0x0153, 0x009d, 0x017e, 0x0178,
];

const utf16LeDecoder = new TextDecoder("utf-16le");

export function decodeCompressedWordBytes(bytes: Uint8Array): string {
	const chars = new Array<string>(bytes.length);
	for (let i = 0; i < bytes.length; i += 1) {
		const b = bytes[i] ?? 0;
		chars[i] = String.fromCharCode(b >= 0x80 && b <= 0x9f ? (CP1252_HIGH[b - 0x80] ?? b) : b);
	}
	return chars.join("");
}

export function parsePieceTable(
	wordStream: Uint8Array,
	tableStream: Uint8Array,
	clxPair: FcLcbPair
): PieceTableResult | null {
	if (clxPair.lcb <= 0 || clxPair.fc + clxPair.lcb > tableStream.byteLength) return null;
	const view = new DataView(tableStream.buffer, tableStream.byteOffset, tableStream.byteLength);
	let pos = clxPair.fc;
	const end = clxPair.fc + clxPair.lcb;

	while (pos < end) {
		const clxt = tableStream[pos];
		if (clxt === 0x01) {
			if (pos + 3 > end) return null;
			pos += 3 + view.getUint16(pos + 1, true);
		} else if (clxt === 0x02) break;
		else return null;
	}
	if (pos + 5 > end || tableStream[pos] !== 0x02) return null;

	const pcdtLcb = view.getUint32(pos + 1, true);
	const plcStart = pos + 5;
	if (pcdtLcb < 16 || plcStart + pcdtLcb > tableStream.byteLength || (pcdtLcb - 4) % 12 !== 0) return null;
	const pieceCount = Math.floor((pcdtLcb - 4) / 12);
	if (pieceCount <= 0) return null;

	const cps = Array.from({ length: pieceCount + 1 }, (_, i) => view.getUint32(plcStart + i * 4, true));
	const pcdStart = plcStart + (pieceCount + 1) * 4;
	const pieces: TextPiece[] = [];
	const chunks: string[] = [];

	for (let i = 0; i < pieceCount; i += 1) {
		const cpStart = cps[i] ?? 0, cpEnd = cps[i + 1] ?? cpStart, charCount = cpEnd - cpStart;
		if (charCount <= 0) continue;
		const pcdOff = pcdStart + i * 8;
		if (pcdOff + 8 > tableStream.byteLength) break;

		const fcEnc = view.getUint32(pcdOff + 2, true);
		const prm = view.getUint16(pcdOff + 6, true);
		const isCompressed = (fcEnc & 0x40000000) !== 0;
		const fcVal = fcEnc & 0x3fffffff;
		const byteOffset = isCompressed ? fcVal >>> 1 : fcVal;
		const byteLength = isCompressed ? charCount : charCount * 2;

		let decoded: string;
		if (byteOffset >= wordStream.byteLength) {
			decoded = " ".repeat(charCount);
		} else {
			const sliceEnd = Math.min(byteOffset + byteLength, wordStream.byteLength);
			decoded = isCompressed
				? decodeCompressedWordBytes(wordStream.subarray(byteOffset, sliceEnd))
				: utf16LeDecoder.decode(wordStream.subarray(byteOffset, byteOffset + ((sliceEnd - byteOffset) & ~1)));
			if (decoded.length < charCount) decoded += " ".repeat(charCount - decoded.length);
		}

		pieces.push({ cpStart, cpEnd, fcStart: byteOffset, fcEnd: byteOffset + byteLength, isCompressed, prm, text: decoded });
		chunks.push(decoded);
	}
	if (pieces.length === 0) return null;
	const fullText = chunks.join("");
	return { pieces, fullText, totalChars: fullText.length };
}

export function mapFcRangeToCpRanges(pieces: readonly TextPiece[], fcStart: number, fcEnd: number): CpRange[] {
	if (fcEnd <= fcStart) return [];
	const ranges: CpRange[] = [];
	for (const p of pieces) {
		const ovStart = Math.max(fcStart, p.fcStart), ovEnd = Math.min(fcEnd, p.fcEnd);
		if (ovStart >= ovEnd) continue;
		const bpc = p.isCompressed ? 1 : 2;
		const cpStart = Math.min(p.cpEnd, p.cpStart + Math.floor((ovStart - p.fcStart) / bpc));
		const cpEnd = Math.min(p.cpEnd, p.cpStart + Math.ceil((ovEnd - p.fcStart) / bpc));
		if (cpEnd > cpStart) ranges.push({ cpStart, cpEnd });
	}
	return ranges;
}
