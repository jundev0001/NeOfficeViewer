import { CorruptedDocumentError } from "../../contracts/types";

export interface FcLcbPair {
	fc: number;
	lcb: number;
}

export interface LegacyDocFib {
	wIdent: number;
	nFib: number;
	flags: number;
	fDot: boolean;
	fComplex: boolean;
	fHasPic: boolean;
	fEncrypted: boolean;
	fWhichTblStm: boolean;
	fObfuscated: boolean;
	lKey: number;
	ccpText: number;
	ccpFtn: number;
	ccpHdd: number;
	ccpAtn: number;
	ccpEdn: number;
	ccpTxbx: number;
	ccpHdrTxbx: number;
	stshf: FcLcbPair;
	plcfFndRef: FcLcbPair;
	plcfFndTxt: FcLcbPair;
	plcfHdd: FcLcbPair;
	plcfBteChpx: FcLcbPair;
	plcfBtePapx: FcLcbPair;
	sttbfFfn: FcLcbPair;
	sttbfBkmk: FcLcbPair;
	plcfBkf: FcLcbPair;
	plcfBkl: FcLcbPair;
	clx: FcLcbPair;
	plcfEndRef: FcLcbPair;
	plcfEndTxt: FcLcbPair;
}

/**
 * Standard [MS-DOC] FibRgFcLcb97 pair indices (each entry is 8 bytes: uint32 fc, uint32 lcb).
 */
export const FIB_FCLCB_INDEX = {
	STSHF_ORIG: 0,
	STSHF: 1,
	PLCF_FND_REF: 2,
	PLCF_FND_TXT: 3,
	PLCF_HDD: 11,
	PLCF_BTE_CHPX: 12,
	PLCF_BTE_PAPX: 13,
	STTBF_FFN: 15,
	STTBF_BKMK: 21,
	PLCF_BKF: 22,
	PLCF_BKL: 23,
	CLX: 33,
	PLCF_END_REF: 46,
	PLCF_END_TXT: 47,
} as const;

const EMPTY_PAIR: FcLcbPair = { fc: 0, lcb: 0 };

function readFcLcb(
	view: DataView,
	baseOffset: number,
	count: number,
	index: number
): FcLcbPair {
	if (index < 0 || index >= count) {
		return EMPTY_PAIR;
	}
	const offset = baseOffset + index * 8;
	if (offset + 8 > view.byteLength) {
		return EMPTY_PAIR;
	}
	return {
		fc: view.getUint32(offset, true),
		lcb: view.getUint32(offset + 4, true),
	};
}

function readRgLw(view: DataView, baseOffset: number, count: number, index: number): number {
	if (index < 0 || index >= count) {
		return 0;
	}
	const offset = baseOffset + index * 4;
	if (offset + 4 > view.byteLength) {
		return 0;
	}
	const val = view.getInt32(offset, true);
	return val > 0 ? val : 0;
}

/**
 * Parses the MS-DOC File Information Block (FIB) from the start of the `WordDocument` stream.
 */
export function parseFib(wordStream: Uint8Array): LegacyDocFib {
	if (wordStream.byteLength < 32) {
		throw new CorruptedDocumentError(
			"WordDocument stream is too short to contain a valid FIB header.",
			"doc"
		);
	}

	const view = new DataView(
		wordStream.buffer,
		wordStream.byteOffset,
		wordStream.byteLength
	);

	const wIdent = view.getUint16(0x0000, true);
	const nFib = view.getUint16(0x0002, true);
	const flags = view.getUint16(0x000a, true);
	const lKey = view.getUint32(0x000e, true);

	const fDot = (flags & 0x0001) !== 0;
	const fComplex = (flags & 0x0004) !== 0;
	const fHasPic = (flags & 0x0008) !== 0;
	const fEncrypted = (flags & 0x0100) !== 0;
	const fWhichTblStm = (flags & 0x0200) !== 0;
	const fObfuscated = (flags & 0x8000) !== 0;

	// FibBase is 32 bytes (0x0000..0x001F).
	let cursor = 0x0020;

	let csw = 0;
	if (cursor + 2 <= wordStream.byteLength) {
		csw = view.getUint16(cursor, true);
		cursor += 2;
	}
	// Advance past FibRgW97 (normally 14 * 2 = 28 bytes).
	cursor += csw * 2;

	let cslw = 0;
	let rgLwOffset = cursor;
	if (cursor + 2 <= wordStream.byteLength) {
		cslw = view.getUint16(cursor, true);
		cursor += 2;
		rgLwOffset = cursor;
		cursor += cslw * 4;
	}

	let cbRgFcLcb = 0;
	let rgFcLcbOffset = cursor;
	if (cursor + 2 <= wordStream.byteLength) {
		cbRgFcLcb = view.getUint16(cursor, true);
		cursor += 2;
		rgFcLcbOffset = cursor;
	}

	const ccpText = readRgLw(view, rgLwOffset, cslw, 3);
	const ccpFtn = readRgLw(view, rgLwOffset, cslw, 4);
	const ccpHdd = readRgLw(view, rgLwOffset, cslw, 5);
	const ccpAtn = readRgLw(view, rgLwOffset, cslw, 7);
	const ccpEdn = readRgLw(view, rgLwOffset, cslw, 8);
	const ccpTxbx = readRgLw(view, rgLwOffset, cslw, 9);
	const ccpHdrTxbx = readRgLw(view, rgLwOffset, cslw, 10);

	return {
		wIdent,
		nFib,
		flags,
		fDot,
		fComplex,
		fHasPic,
		fEncrypted,
		fWhichTblStm,
		fObfuscated,
		lKey,
		ccpText,
		ccpFtn,
		ccpHdd,
		ccpAtn,
		ccpEdn,
		ccpTxbx,
		ccpHdrTxbx,
		stshf: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.STSHF),
		plcfFndRef: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_FND_REF),
		plcfFndTxt: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_FND_TXT),
		plcfHdd: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_HDD),
		plcfBteChpx: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_BTE_CHPX),
		plcfBtePapx: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_BTE_PAPX),
		sttbfFfn: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.STTBF_FFN),
		sttbfBkmk: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.STTBF_BKMK),
		plcfBkf: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_BKF),
		plcfBkl: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_BKL),
		clx: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.CLX),
		plcfEndRef: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_END_REF),
		plcfEndTxt: readFcLcb(view, rgFcLcbOffset, cbRgFcLcb, FIB_FCLCB_INDEX.PLCF_END_TXT),
	};
}
