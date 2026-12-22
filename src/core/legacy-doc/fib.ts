import { CorruptedDocumentError } from "../../contracts/types";

export interface FcLcbPair { fc: number; lcb: number; }

export interface LegacyDocFib {
	wIdent: number; nFib: number; flags: number;
	fDot: boolean; fComplex: boolean; fHasPic: boolean; fEncrypted: boolean; fWhichTblStm: boolean; fObfuscated: boolean;
	lKey: number;
	ccpText: number; ccpFtn: number; ccpHdd: number; ccpAtn: number; ccpEdn: number; ccpTxbx: number; ccpHdrTxbx: number;
	stshf: FcLcbPair; plcfFndRef: FcLcbPair; plcfFndTxt: FcLcbPair; plcfHdd: FcLcbPair;
	plcfBteChpx: FcLcbPair; plcfBtePapx: FcLcbPair; sttbfFfn: FcLcbPair; sttbfBkmk: FcLcbPair;
	plcfBkf: FcLcbPair; plcfBkl: FcLcbPair; clx: FcLcbPair; plcfEndRef: FcLcbPair; plcfEndTxt: FcLcbPair;
}

export const FIB_FCLCB_INDEX = {
	STSHF_ORIG: 0, STSHF: 1, PLCF_FND_REF: 2, PLCF_FND_TXT: 3, PLCF_HDD: 11,
	PLCF_BTE_CHPX: 12, PLCF_BTE_PAPX: 13, STTBF_FFN: 15, STTBF_BKMK: 21,
	PLCF_BKF: 22, PLCF_BKL: 23, CLX: 33, PLCF_END_REF: 46, PLCF_END_TXT: 47,
} as const;

const EMPTY_PAIR: FcLcbPair = { fc: 0, lcb: 0 };

export function parseFib(wordStream: Uint8Array): LegacyDocFib {
	if (wordStream.byteLength < 32) {
		throw new CorruptedDocumentError("WordDocument stream is too short to contain a valid FIB header.", "doc");
	}
	const view = new DataView(wordStream.buffer, wordStream.byteOffset, wordStream.byteLength);
	const flags = view.getUint16(0x000a, true);

	let cursor = 0x0020;
	const csw = cursor + 2 <= wordStream.byteLength ? view.getUint16(cursor, true) : 0;
	if (cursor + 2 <= wordStream.byteLength) cursor += 2;
	cursor += csw * 2;

	let cslw = 0, rgLwOff = cursor;
	if (cursor + 2 <= wordStream.byteLength) {
		cslw = view.getUint16(cursor, true);
		rgLwOff = cursor + 2;
		cursor = rgLwOff + cslw * 4;
	}
	let cbRgFcLcb = 0, rgFcOff = cursor;
	if (cursor + 2 <= wordStream.byteLength) {
		cbRgFcLcb = view.getUint16(cursor, true);
		rgFcOff = cursor + 2;
	}

	const lw = (idx: number): number => {
		const off = rgLwOff + idx * 4;
		if (idx < 0 || idx >= cslw || off + 4 > view.byteLength) return 0;
		const v = view.getInt32(off, true);
		return v > 0 ? v : 0;
	};
	const pair = (idx: number): FcLcbPair => {
		const off = rgFcOff + idx * 8;
		return idx >= 0 && idx < cbRgFcLcb && off + 8 <= view.byteLength
			? { fc: view.getUint32(off, true), lcb: view.getUint32(off + 4, true) }
			: EMPTY_PAIR;
	};

	const I = FIB_FCLCB_INDEX;
	return {
		wIdent: view.getUint16(0x0000, true), nFib: view.getUint16(0x0002, true), flags,
		fDot: (flags & 0x0001) !== 0, fComplex: (flags & 0x0004) !== 0, fHasPic: (flags & 0x0008) !== 0,
		fEncrypted: (flags & 0x0100) !== 0, fWhichTblStm: (flags & 0x0200) !== 0, fObfuscated: (flags & 0x8000) !== 0,
		lKey: view.getUint32(0x000e, true),
		ccpText: lw(3), ccpFtn: lw(4), ccpHdd: lw(5), ccpAtn: lw(7), ccpEdn: lw(8), ccpTxbx: lw(9), ccpHdrTxbx: lw(10),
		stshf: pair(I.STSHF), plcfFndRef: pair(I.PLCF_FND_REF), plcfFndTxt: pair(I.PLCF_FND_TXT),
		plcfHdd: pair(I.PLCF_HDD), plcfBteChpx: pair(I.PLCF_BTE_CHPX), plcfBtePapx: pair(I.PLCF_BTE_PAPX),
		sttbfFfn: pair(I.STTBF_FFN), sttbfBkmk: pair(I.STTBF_BKMK), plcfBkf: pair(I.PLCF_BKF),
		plcfBkl: pair(I.PLCF_BKL), clx: pair(I.CLX), plcfEndRef: pair(I.PLCF_END_REF), plcfEndTxt: pair(I.PLCF_END_TXT),
	};
}
