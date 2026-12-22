const FILE_HDR = 14;
const VALID_HDR_SIZES = new Set([12, 40, 52, 56, 64, 108, 124]);
const VALID_BPP = new Set([0, 1, 2, 4, 8, 16, 24, 32]);

export interface DibHeaderInfo {
	headerSize: number; width: number; height: number; planes: number;
	bitCount: number; compression: number; paletteEntries: number; pixelDataOffsetInDib: number;
}

export const isBmpBuffer = (b: Uint8Array): boolean => b.byteLength >= FILE_HDR && b[0] === 0x42 && b[1] === 0x4d;

export function parseDibHeader(b: Uint8Array): DibHeaderInfo | null {
	if (b.byteLength < 12) return null;
	const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
	const headerSize = v.getUint32(0, true);
	if (!VALID_HDR_SIZES.has(headerSize) || headerSize > b.byteLength) return null;

	if (headerSize === 12) {
		const [width, height, planes, bitCount] = [v.getUint16(4, true), v.getUint16(6, true), v.getUint16(8, true), v.getUint16(10, true)];
		if (planes !== 1 || !width || !height || !bitCount || !VALID_BPP.has(bitCount)) return null;
		const paletteEntries = bitCount <= 8 ? 1 << bitCount : 0;
		return { headerSize, width, height, planes, bitCount, compression: 0, paletteEntries, pixelDataOffsetInDib: Math.min(12 + paletteEntries * 3, b.byteLength) };
	}

	const width = v.getInt32(4, true);
	const height = Math.abs(v.getInt32(8, true));
	const planes = v.getUint16(12, true);
	const bitCount = v.getUint16(14, true);
	const compression = v.getUint32(16, true);
	const clrUsed = v.getUint32(32, true);
	if (planes !== 1 || width <= 0 || height <= 0 || width > 100_000 || height > 100_000 || !VALID_BPP.has(bitCount)) {
		return null;
	}
	const extraMasks = headerSize === 40 ? (compression === 3 ? 12 : compression === 6 ? 16 : 0) : 0;
	const paletteEntries = clrUsed > 0 ? clrUsed : bitCount > 0 && bitCount <= 8 ? 1 << bitCount : 0;
	const rawOff = headerSize + extraMasks + paletteEntries * 4;
	return {
		headerSize, width, height, planes, bitCount, compression, paletteEntries,
		pixelDataOffsetInDib: rawOff <= b.byteLength ? rawOff : Math.min(headerSize + extraMasks, b.byteLength),
	};
}

export const isDibBuffer = (b: Uint8Array): boolean => !isBmpBuffer(b) && parseDibHeader(b) !== null;

/** Prepends a valid 14-byte BITMAPFILEHEADER ("BM") to headerless Windows DIB buffers. */
export function ensureBmpHeader(dibOrBmp: Uint8Array): Uint8Array {
	if (isBmpBuffer(dibOrBmp)) return dibOrBmp;
	const hdr = parseDibHeader(dibOrBmp);
	if (!hdr) return dibOrBmp;
	const total = FILE_HDR + dibOrBmp.byteLength;
	const bmp = new Uint8Array(total);
	const v = new DataView(bmp.buffer);
	bmp[0] = 0x42; bmp[1] = 0x4d;
	v.setUint32(2, total >>> 0, true);
	v.setUint32(10, (FILE_HDR + hdr.pixelDataOffsetInDib) >>> 0, true);
	bmp.set(dibOrBmp, FILE_HDR);
	return bmp;
}
